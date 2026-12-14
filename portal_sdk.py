"""CK Workspace（intranet-portal）官方子工具整合 SDK（單檔免額外依賴）。

未來新建任何 Flask 子工具，只需把本檔案複製到新專案並初始化 `PortalIntegration`，
即可從第一天自動完全符合 `PLUGIN_CONTRACT.md` v2.1 所有規範：

- 僅監聽 127.0.0.1:<Port>，優先讀取統籌頁注入的 `PORTAL_APP_PORT`
- Waitress 3.x 正確設定 `clear_untrusted_proxy_headers=False`（不清除轉發標頭）
- 動態快取載入 `portal_secret.key`（支援 `INTRANET_DATA_DIR` 與 `.autostart_data_dir`）
- 嚴格先驗證 Portal SSO、再做 `:80`/`:443` 正規化的 CSRF 同源檢查（支援 `X-Portal-Host` 與 `X-Forwarded-Host`）
- 自動註冊 `/health` 與 `/api/health`（無萬用 CORS、含 busy/queue/sso_configured）
- 內建 `report_audit()`、`report_error()`、`fetch_output_targets()`
- 自動捕捉未預期 500 與 403 CSRF 攔截並回報至後台「系統維護 → 錯誤診斷紀錄」
"""

from __future__ import annotations

import hmac
import ipaddress
import json
import logging
import os
import signal
import threading
import traceback
import urllib.parse
import urllib.request
from pathlib import Path
from typing import Any, Callable

from flask import Flask, Response, jsonify, request
from werkzeug.exceptions import HTTPException

_LOGGER = logging.getLogger(__name__)
_LOOPBACK_STRINGS = frozenset({"127.0.0.1", "::1", "::ffff:127.0.0.1"})


def is_loopback_ip(addr: str | None) -> bool:
    """Return True only when remote_addr is a local loopback address."""
    raw = (addr or "").strip()
    if not raw:
        return False
    if raw.lower() in _LOOPBACK_STRINGS:
        return True
    try:
        ip = ipaddress.ip_address(raw)
    except ValueError:
        return False
    if isinstance(ip, ipaddress.IPv6Address) and ip.ipv4_mapped is not None:
        return ip.ipv4_mapped.is_loopback
    return ip.is_loopback


def normalize_host_for_scheme(netloc: str, scheme: str) -> str:
    """Strip implicit default ports (:80 for http, :443 for https) and lowercase host."""
    host = (netloc or "").strip().lower()
    sch = (scheme or "").strip().lower()
    if sch == "http" and host.endswith(":80"):
        return host[:-3]
    if sch == "https" and host.endswith(":443"):
        return host[:-4]
    return host


def resolve_intranet_data_dir(app_root: Path | None = None) -> Path | None:
    """Discover INTRANET_DATA_DIR consistently across sibling CK Workspace sub-tools."""
    env_dir = os.environ.get("INTRANET_DATA_DIR", "").strip()
    if env_dir:
        return Path(env_dir).resolve()
    root = (app_root or Path.cwd()).resolve()
    for portal_rel in (
        Path("..") / "intranet-portal",
        Path("..") / "intranet-portal-main",
        Path("..") / "intranet-portal-main" / "intranet-portal-main",
        Path("..") / ".." / "intranet-portal",
        Path("..") / ".." / "intranet-portal-main" / "intranet-portal-main",
    ):
        portal_dir = (root / portal_rel).resolve()
        marker = portal_dir / ".autostart_data_dir"
        if marker.is_file():
            try:
                lines = marker.read_text(encoding="utf-8-sig").strip().splitlines()
                if lines and lines[0].strip():
                    cand = Path(lines[0].strip()).resolve()
                    if cand.is_dir():
                        return cand
            except OSError:
                pass
        fallback_dir = portal_dir / "portal_data"
        if fallback_dir.is_dir():
            return fallback_dir.resolve()
    if os.name == "nt":
        win_dir = Path(r"C:\IntranetData")
        if win_dir.is_dir():
            return win_dir
    return None


class PortalSecretLoader:
    """Dynamically load and stat-cache `portal_secret.key` with sibling auto-discovery."""

    def __init__(self, app_root: Path | None = None, explicit_secret: str | None = None) -> None:
        self._app_root = (app_root or Path.cwd()).resolve()
        self._explicit = explicit_secret.strip() if explicit_secret is not None else None
        self._lock = threading.Lock()
        self._cached_path: Path | None = None
        self._cached_sig: tuple[int, int, int] | None = None
        self._cached_value: str = ""

    def _candidate_paths(self) -> list[Path]:
        candidates: list[Path] = []
        data_root = os.environ.get("INTRANET_DATA_DIR", "").strip()
        if data_root:
            candidates.append(Path(data_root) / "portal_secret.key")
        for portal_rel in (
            Path("..") / "intranet-portal",
            Path("..") / "intranet-portal-main",
            Path("..") / "intranet-portal-main" / "intranet-portal-main",
            Path("..") / ".." / "intranet-portal",
            Path("..") / ".." / "intranet-portal-main" / "intranet-portal-main",
        ):
            portal_dir = (self._app_root / portal_rel).resolve()
            marker = portal_dir / ".autostart_data_dir"
            if marker.is_file():
                try:
                    lines = marker.read_text(encoding="utf-8-sig").strip().splitlines()
                    if lines and lines[0].strip():
                        candidates.append(Path(lines[0].strip()) / "portal_secret.key")
                except OSError:
                    pass
            candidates.append(portal_dir / "portal_data" / "portal_secret.key")
        if os.name == "nt":
            candidates.append(Path(r"C:\IntranetData\portal_secret.key"))
        return candidates

    def get_with_source(self) -> tuple[str, str]:
        if self._explicit is not None:
            return self._explicit, "explicit"
        env_secret = os.environ.get("PORTAL_SHARED_SECRET", "").strip()
        if env_secret:
            return env_secret, "env:PORTAL_SHARED_SECRET"

        seen: set[Path] = set()
        for key_file in self._candidate_paths():
            if key_file in seen:
                continue
            seen.add(key_file)
            try:
                st = key_file.stat()
            except OSError:
                continue
            if not key_file.is_file():
                continue
            sig = (st.st_mtime_ns, st.st_size, st.st_ino)
            with self._lock:
                if self._cached_path == key_file and self._cached_sig == sig and self._cached_value:
                    return self._cached_value, str(key_file)
            try:
                val = key_file.read_text(encoding="utf-8").strip()
            except OSError:
                continue
            if val:
                with self._lock:
                    self._cached_path = key_file
                    self._cached_sig = sig
                    self._cached_value = val
                return val, str(key_file)

        with self._lock:
            self._cached_path = None
            self._cached_sig = None
            self._cached_value = ""
        return "", ""

    def get(self) -> str:
        return self.get_with_source()[0]


class PortalIntegration:
    """Drop-in CK Workspace integration for Flask sub-apps."""

    def __init__(
        self,
        app: Flask,
        *,
        app_id: str,
        app_name: str,
        version: str = "v1.0",
        app_root: Path | None = None,
        admin_prefixes: tuple[str, ...] = (),
        health_provider: Callable[[], dict[str, Any]] | None = None,
        portal_secret: str | None = None,
        portal_internal_url: str | None = None,
        enforce_portal_when_configured: bool = True,
        register_health: bool = True,
        register_error_handlers: bool = True,
    ) -> None:
        self.app = app
        self.app_id = app_id.strip()
        self.app_name = app_name.strip()
        self.version = version.strip()
        self.admin_prefixes = tuple(admin_prefixes)
        self.health_provider = health_provider
        self.enforce_portal_when_configured = enforce_portal_when_configured
        self.secret_loader = PortalSecretLoader(app_root=app_root, explicit_secret=portal_secret)
        self._explicit_internal_url = portal_internal_url.strip().rstrip("/") if portal_internal_url else None

        app.before_request(self._before_request_guard)
        if register_health:
            app.add_url_rule("/health", "portal_sdk_health", self._health_view, methods=["GET"])
            app.add_url_rule("/api/health", "portal_sdk_api_health", self._health_view, methods=["GET"])
        if register_error_handlers:
            app.register_error_handler(Exception, self._handle_unexpected_error)

    @property
    def portal_internal_url(self) -> str:
        if self._explicit_internal_url:
            return self._explicit_internal_url
        return os.environ.get("PORTAL_INTERNAL_URL", "http://127.0.0.1:80").strip().rstrip("/")

    def is_portal_verified(self) -> bool:
        if not is_loopback_ip(request.remote_addr):
            return False
        secret = self.secret_loader.get()
        if not secret:
            return False
        provided = (request.headers.get("X-Portal-Secret") or "").strip()
        return bool(provided and hmac.compare_digest(provided, secret))

    def current_identity(self) -> tuple[str, str, str]:
        """Return (username, role, client_ip) verified from CK Workspace headers."""
        remote_ip = (request.remote_addr or "").strip()
        if self.is_portal_verified():
            client_ip = (
                (request.headers.get("X-Portal-Client-IP") or "").strip()
                or (request.headers.get("X-Forwarded-For") or remote_ip).split(",", 1)[0].strip()
                or remote_ip
            )
            username = (request.headers.get("X-Portal-User") or "").strip()
            role = "admin" if (request.headers.get("X-Portal-Role") or "").strip() == "admin" else "user"
            return username, role, client_ip
        if not self.secret_loader.get():
            role = "admin" if is_loopback_ip(remote_ip) else "user"
            return "", role, remote_ip
        return "", "user", remote_ip

    def wants_json(self) -> bool:
        if request.is_json or request.path.startswith("/api/") or "/api/" in request.path:
            return True
        if (request.headers.get("X-Requested-With") or "").strip().lower() in {"fetch", "xmlhttprequest"}:
            return True
        accept = (request.headers.get("Accept") or "").lower()
        return "application/json" in accept and "text/html" not in accept

    def format_request_diagnostics(self, extra: dict[str, Any] | None = None) -> str:
        _secret, secret_source = self.secret_loader.get_with_source()
        username, role, client_ip = self.current_identity()
        lines = [
            f"App / Version : {self.app_name} ({self.app_id}) {self.version}",
            f"Method / Path : {request.method} {request.full_path.rstrip('?')}",
            f"Host / Remote : {request.host or '(empty)'} / remote_addr={request.remote_addr or ''}",
            f"Client IP     : {client_ip or '(unknown)'}",
            f"Portal SSO    : verified={self.is_portal_verified()} user={username or '(none)'} role={role} secret_source={secret_source or '(not found)'}",
            f"INTRANET_DATA : {os.environ.get('INTRANET_DATA_DIR', '') or '(unset)'}",
            f"Origin        : {request.headers.get('Origin') if 'Origin' in request.headers else '(absent)'}",
            f"Referer       : {request.headers.get('Referer') if 'Referer' in request.headers else '(absent)'}",
            f"Sec-Fetch-Site: {request.headers.get('Sec-Fetch-Site') or '(absent)'}",
            f"X-Portal-Host : {request.headers.get('X-Portal-Host') or '(absent)'}",
            f"X-Fwd-Host    : {request.headers.get('X-Forwarded-Host') or '(absent)'}",
            f"X-Fwd-Proto   : {request.headers.get('X-Forwarded-Proto') or '(absent)'}",
            f"X-Fwd-Prefix  : {request.headers.get('X-Forwarded-Prefix') or '(absent)'}",
            f"User-Agent    : {(request.headers.get('User-Agent') or '(absent)')[:180]}",
        ]
        if extra:
            lines.append("")
            for k, v in extra.items():
                if v is None or v == "":
                    continue
                lines.append(f"{k}: {v}")
        return "\n".join(lines)

    # ── Internal Portal APIs ──────────────────────────────────────────────────

    def _post_audit_worker(self, url: str, secret: str, body: bytes) -> None:
        req = urllib.request.Request(
            f"{url}/api/internal/audit",
            data=body,
            method="POST",
            headers={
                "X-Portal-Secret": secret,
                "Content-Type": "application/json; charset=utf-8",
            },
        )
        try:
            with urllib.request.urlopen(req, timeout=2.5):
                pass
        except Exception as exc:  # noqa: BLE001
            _LOGGER.warning("Portal audit report failed (%s): %s", url, exc)

    def report_audit(
        self,
        *,
        action: str = "generate",
        status: str = "success",
        source_name: str = "",
        summary: str = "",
        output_target: str = "",
        error_message: str = "",
        elapsed_s: float = 0.0,
        username: str | None = None,
        client_ip: str | None = None,
    ) -> None:
        """Report a task event asynchronously to CK Workspace's unified audit log."""
        secret = self.secret_loader.get()
        portal_url = self.portal_internal_url
        if not secret or not portal_url:
            return
        if username is None or client_ip is None:
            try:
                cur_user, _role, cur_ip = self.current_identity()
            except RuntimeError:
                cur_user, cur_ip = "", ""
            if username is None:
                username = cur_user
            if client_ip is None:
                client_ip = cur_ip
        payload = {
            "username": username or "",
            "client_ip": client_ip or "",
            "app_id": self.app_id,
            "app_name": self.app_name,
            "action": action,
            "source_name": source_name,
            "status": status,
            "elapsed_s": round(float(elapsed_s or 0.0), 1),
            "summary": summary,
            "output_target": output_target,
            "error_message": error_message,
        }
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        threading.Thread(
            target=self._post_audit_worker,
            args=(portal_url, secret, body),
            daemon=True,
        ).start()

    def report_error(
        self,
        *,
        status_code: int,
        summary: str,
        detail: str = "",
        username: str | None = None,
        client_ip: str | None = None,
        method: str | None = None,
        path: str | None = None,
    ) -> str:
        """Report a diagnostic error to CK Workspace and return `ERR-...` when reachable."""
        secret = self.secret_loader.get()
        portal_url = self.portal_internal_url
        if not secret or not portal_url:
            return ""
        if username is None or client_ip is None:
            try:
                cur_user, _role, cur_ip = self.current_identity()
            except RuntimeError:
                cur_user, cur_ip = "", ""
            if username is None:
                username = cur_user
            if client_ip is None:
                client_ip = cur_ip
        try:
            req_method = method or request.method
            req_path = path or request.full_path.rstrip("?")
        except RuntimeError:
            req_method = method or "POST"
            req_path = path or "/"
        payload = {
            "app_id": self.app_id,
            "app_name": self.app_name,
            "username": username or "",
            "client_ip": client_ip or "",
            "method": req_method,
            "path": req_path,
            "status_code": int(status_code or 500),
            "summary": summary,
            "detail": detail,
        }
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        req = urllib.request.Request(
            f"{portal_url}/api/internal/error",
            data=body,
            method="POST",
            headers={
                "X-Portal-Secret": secret,
                "Content-Type": "application/json; charset=utf-8",
            },
        )
        try:
            with urllib.request.urlopen(req, timeout=1.5) as resp:
                parsed = json.loads(resp.read(4096).decode("utf-8", errors="replace"))
                if isinstance(parsed, dict):
                    return str(parsed.get("error_code") or "").strip()
        except Exception as exc:  # noqa: BLE001
            _LOGGER.warning("Portal error report failed (%s): %s", portal_url, exc)
        return ""

    def fetch_output_targets(self) -> list[dict[str, Any]]:
        """Fetch admin-configured shared output targets for this app from CK Workspace."""
        secret = self.secret_loader.get()
        portal_url = self.portal_internal_url
        if not secret or not portal_url:
            return []
        qs = urllib.parse.urlencode({"app_id": self.app_id})
        req = urllib.request.Request(
            f"{portal_url}/api/internal/output-targets?{qs}",
            method="GET",
            headers={"X-Portal-Secret": secret},
        )
        try:
            with urllib.request.urlopen(req, timeout=2.0) as resp:
                parsed = json.loads(resp.read(65536).decode("utf-8", errors="replace"))
                targets = parsed.get("targets") if isinstance(parsed, dict) else None
                return targets if isinstance(targets, list) else []
        except Exception as exc:  # noqa: BLE001
            _LOGGER.warning("Portal output-targets fetch failed (%s): %s", portal_url, exc)
            return []

    def fetch_portal_users(self) -> list[dict[str, Any]]:
        """Fetch non-sensitive user summaries from CK Workspace for app-level collaboration permissions."""
        secret = self.secret_loader.get()
        portal_url = self.portal_internal_url
        if not secret or not portal_url:
            return []
        req = urllib.request.Request(
            f"{portal_url}/api/internal/users",
            method="GET",
            headers={"X-Portal-Secret": secret},
        )
        try:
            with urllib.request.urlopen(req, timeout=2.0) as resp:
                parsed = json.loads(resp.read(131072).decode("utf-8", errors="replace"))
                users = parsed.get("users") if isinstance(parsed, dict) else None
                return users if isinstance(users, list) else []
        except Exception as exc:  # noqa: BLE001
            _LOGGER.warning("Portal users fetch failed (%s): %s", portal_url, exc)
            return []

    def _post_work_event_worker(self, url: str, secret: str, body: bytes) -> dict[str, Any] | None:
        req = urllib.request.Request(
            f"{url}/api/internal/work-events",
            data=body,
            method="POST",
            headers={
                "X-Portal-Secret": secret,
                "Content-Type": "application/json; charset=utf-8",
            },
        )
        try:
            with urllib.request.urlopen(req, timeout=2.5) as resp:
                parsed = json.loads(resp.read(131072).decode("utf-8", errors="replace"))
                return parsed if isinstance(parsed, dict) else {"ok": True}
        except Exception as exc:  # noqa: BLE001
            _LOGGER.warning("Portal work-event report failed (%s): %s", url, exc)
            return None

    def report_work_event(
        self,
        event: dict[str, Any],
        *,
        async_send: bool = True,
        username: str | None = None,
        client_ip: str | None = None,
    ) -> dict[str, Any] | None:
        """Send a structured workflow state event to Work Tracer via CK Workspace internal router."""
        secret = self.secret_loader.get()
        portal_url = self.portal_internal_url
        if not secret or not portal_url or not isinstance(event, dict):
            return None
        if username is None or client_ip is None:
            try:
                cur_user, _role, cur_ip = self.current_identity()
            except RuntimeError:
                cur_user, cur_ip = "", ""
            if username is None:
                username = cur_user
            if client_ip is None:
                client_ip = cur_ip
        payload = dict(event)
        payload.setdefault("source_app", self.app_id)
        payload.setdefault("source_app_name", self.app_name)
        payload.setdefault("actor", username or "")
        payload.setdefault("client_ip", client_ip or "")
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        if async_send:
            threading.Thread(
                target=self._post_work_event_worker,
                args=(portal_url, secret, body),
                daemon=True,
            ).start()
            return None
        return self._post_work_event_worker(portal_url, secret, body)

    def resolve_intranet_data_dir(self) -> Path | None:
        """Discover shared INTRANET_DATA_DIR consistently across sibling CK Workspace sub-tools."""
        return resolve_intranet_data_dir(self.secret_loader._app_root)

    # ── Security Guards & Standard Routes ─────────────────────────────────────

    def _reject_csrf(self, reason: str, allowed_hosts: set[str]) -> tuple[Response, int]:
        username, _role, client_ip = self.current_identity()
        detail = self.format_request_diagnostics(
            {
                "來源層": f"{self.app_id} (CSRF 同源檢查)",
                "拒絕原因": reason,
                "允許的主機清單": ", ".join(sorted(allowed_hosts)) or "(empty)",
            }
        )
        _LOGGER.warning(
            "CSRF rejected on %s %s (app=%s user=%s ip=%s reason=%s)",
            request.method,
            request.path,
            self.app_id,
            username,
            client_ip,
            reason,
        )
        error_code = self.report_error(
            status_code=403,
            summary=f"跨來源請求被拒絕：{reason}",
            detail=detail,
            username=username,
            client_ip=client_ip,
        )
        self.report_audit(
            action="csrf_rejected",
            status="error",
            summary=f"跨來源請求被拒絕（{reason}）" + (f" [{error_code}]" if error_code else ""),
            error_message=reason,
            username=username,
            client_ip=client_ip,
        )
        msg = (
            f"跨來源請求已被拒絕（錯誤編號：{error_code}）。"
            if error_code
            else "跨來源請求已被拒絕。"
        )
        payload: dict[str, Any] = {"ok": False, "error": msg}
        if error_code:
            payload["error_code"] = error_code
        resp = jsonify(payload)
        if error_code:
            resp.headers["X-Portal-Error-Code"] = error_code
        return resp, 403

    def _reject_sso(
        self,
        *,
        msg: str,
        summary: str,
        reason: str,
        secret_source: str,
        force_json: bool = False,
    ) -> Response | tuple[Response, int]:
        detail = self.format_request_diagnostics(
            {
                "來源層": f"{self.app_id} (Portal SSO 驗證)",
                "拒絕原因": reason,
                "金鑰來源": secret_source or "(none)",
            }
        )
        _LOGGER.warning(
            "Portal SSO rejected on %s %s (app=%s secret_source=%s reason=%s)",
            request.method,
            request.path,
            self.app_id,
            secret_source or "(none)",
            reason,
        )
        error_code = self.report_error(
            status_code=403,
            summary=summary,
            detail=detail,
            username="",
            client_ip=(request.remote_addr or "").strip(),
        )
        if force_json or self.wants_json():
            payload: dict[str, Any] = {"ok": False, "error": msg}
            if error_code:
                payload["error_code"] = error_code
            resp = jsonify(payload)
            if error_code:
                resp.headers["X-Portal-Error-Code"] = error_code
            return resp, 403
        html_msg = f"{msg}（錯誤編號：{error_code}）" if error_code else msg
        resp = Response(
            f"<!DOCTYPE html><html lang='zh-Hant'><meta charset='utf-8'>"
            f"<title>403 Forbidden</title><body><p>{html_msg}</p></body></html>",
            status=403,
            mimetype="text/html; charset=utf-8",
        )
        if error_code:
            resp.headers["X-Portal-Error-Code"] = error_code
        return resp

    def _before_request_guard(self) -> Response | tuple[Response, int] | None:
        if request.path in {"/health", "/api/health"} or request.path.startswith("/static/"):
            return None

        # 1. Portal SSO verification FIRST (never mask SSO errors as CSRF)
        secret, secret_source = self.secret_loader.get_with_source()
        verified = self.is_portal_verified()
        if "X-Portal-Secret" in request.headers and is_loopback_ip(request.remote_addr) and not verified:
            msg = (
                f"{self.app_name} 尚未載入 CK Workspace SSO 金鑰（找不到 portal_secret.key），請確認由統籌頁「服務管理」啟動或檢查 INTRANET_DATA_DIR。"
                if not secret
                else "CK Workspace SSO 金鑰驗證失敗，請確認 portal_secret.key 設定是否與統籌頁一致。"
            )
            reason = "未載入 portal_secret.key" if not secret else f"X-Portal-Secret 與 {secret_source} 不一致"
            return self._reject_sso(
                msg=msg,
                summary=f"Portal SSO 金鑰驗證失敗：{reason}",
                reason=reason,
                secret_source=secret_source,
                force_json=True,
            )

        if self.enforce_portal_when_configured and secret and not verified:
            return self._reject_sso(
                msg="請透過 CK Workspace 內網統籌入口存取此工具。",
                summary="未經 CK Workspace 統籌入口直接存取（缺少有效 X-Portal-Secret）",
                reason="直接連線缺少有效 X-Portal-Secret",
                secret_source=secret_source,
                force_json=False,
            )

        # 2. CSRF origin/referer verification with :80/:443 normalization
        if request.method in {"POST", "PUT", "PATCH", "DELETE"}:
            if (request.headers.get("Sec-Fetch-Site") or "").strip().lower() == "cross-site":
                return self._reject_csrf("Sec-Fetch-Site=cross-site", set())

            allowed_raw: set[str] = set()
            if request.host:
                allowed_raw.add(request.host.strip().lower())
            if verified:
                for hdr_name in ("X-Portal-Host", "X-Forwarded-Host"):
                    val = (request.headers.get(hdr_name) or "").split(",", 1)[0].strip().lower()
                    if val:
                        allowed_raw.add(val)

            if "Origin" in request.headers:
                origin_val = (request.headers.get("Origin") or "").strip()
                if not origin_val or origin_val.lower() == "null":
                    return self._reject_csrf(f"Origin={origin_val or '(empty)'}", allowed_raw)
                parsed = urllib.parse.urlsplit(origin_val)
                if parsed.scheme.lower() not in {"http", "https"} or not parsed.netloc:
                    return self._reject_csrf(f"Origin 格式無效（{origin_val}）", allowed_raw)
                allowed_norm = {normalize_host_for_scheme(h, parsed.scheme) for h in allowed_raw}
                if normalize_host_for_scheme(parsed.netloc, parsed.scheme) not in allowed_norm:
                    return self._reject_csrf(
                        f"Origin 主機不符（origin={parsed.netloc} vs allowed={sorted(allowed_norm)}）",
                        allowed_norm,
                    )
            elif "Referer" in request.headers:
                referer_val = (request.headers.get("Referer") or "").strip()
                parsed = urllib.parse.urlsplit(referer_val)
                if parsed.scheme.lower() not in {"http", "https"} or not parsed.netloc:
                    return self._reject_csrf(f"Referer 格式無效（{referer_val}）", allowed_raw)
                allowed_norm = {normalize_host_for_scheme(h, parsed.scheme) for h in allowed_raw}
                if normalize_host_for_scheme(parsed.netloc, parsed.scheme) not in allowed_norm:
                    return self._reject_csrf(
                        f"Referer 主機不符（referer={parsed.netloc} vs allowed={sorted(allowed_norm)}）",
                        allowed_norm,
                    )

        # 3. Role-based admin prefix lock
        if self.admin_prefixes:
            _user, role, _ip = self.current_identity()
            if role != "admin" and any(
                request.path == p or request.path.startswith(p.rstrip("/") + "/")
                for p in self.admin_prefixes
            ):
                return jsonify({"ok": False, "error": "僅管理員可使用此功能。"}), 403

        return None

    def _health_view(self) -> Response:
        extra = self.health_provider() if self.health_provider else {}
        payload: dict[str, Any] = {
            "status": "ok",
            "app": self.app_id,
            "name": self.app_name,
            "version": self.version,
            "busy": False,
            "queue_pending": 0,
            "sso_configured": bool(self.secret_loader.get()),
        }
        if isinstance(extra, dict):
            payload.update(extra)
        resp = jsonify(payload)
        resp.headers["Cache-Control"] = "no-store"
        return resp

    def _handle_unexpected_error(self, exc: Exception) -> Response | tuple[Response, int]:
        if isinstance(exc, HTTPException):
            return exc
        tb_text = traceback.format_exc()
        username, _role, client_ip = self.current_identity()
        _LOGGER.exception("Unhandled error on %s %s (app=%s user=%s ip=%s)", request.method, request.path, self.app_id, username, client_ip)
        detail = self.format_request_diagnostics({"Traceback": "\n" + tb_text})
        error_code = self.report_error(
            status_code=500,
            summary=f"{type(exc).__name__}: {exc}",
            detail=detail,
            username=username,
            client_ip=client_ip,
        )
        msg = (
            f"{self.app_name} 發生未預期錯誤，請將錯誤編號提供給管理員：{error_code}"
            if error_code
            else f"{self.app_name} 發生未預期錯誤，請稍後再試或聯絡管理員。"
        )
        if self.wants_json():
            body: dict[str, Any] = {"ok": False, "error": msg}
            if error_code:
                body["error_code"] = error_code
            resp = jsonify(body)
            if error_code:
                resp.headers["X-Portal-Error-Code"] = error_code
            return resp, 500
        resp = Response(
            f"<!DOCTYPE html><html lang='zh-Hant'><meta charset='utf-8'>"
            f"<title>500 Internal Server Error</title><body><p>{msg}</p></body></html>",
            status=500,
            mimetype="text/html; charset=utf-8",
        )
        if error_code:
            resp.headers["X-Portal-Error-Code"] = error_code
        return resp

    # ── Safe Server Launcher ──────────────────────────────────────────────────

    @staticmethod
    def resolve_port(default_port: int, custom_env: str = "") -> int:
        """Resolve listen port: PORTAL_APP_PORT > custom_env > default_port."""
        for key in ("PORTAL_APP_PORT", custom_env):
            if not key:
                continue
            raw = os.environ.get(key, "").strip()
            if raw.isdigit():
                return int(raw)
        return int(default_port)

    def serve(self, host: str = "127.0.0.1", port: int = 8769, threads: int = 8) -> None:
        """Run the Flask app with Waitress 3.x configured safely for CK Workspace."""
        if hasattr(signal, "SIGTERM") and threading.current_thread() is threading.main_thread():
            def _handle_sigterm(_signum: int, _frame: Any) -> None:
                raise KeyboardInterrupt

            try:
                signal.signal(signal.SIGTERM, _handle_sigterm)
            except (ValueError, OSError):
                pass
        try:
            import waitress  # type: ignore
        except ImportError:
            try:
                self.app.run(host=host, port=port, debug=False, threaded=True, use_reloader=False)
            except KeyboardInterrupt:
                pass
            return
        try:
            waitress.serve(
                self.app,
                host=host,
                port=port,
                threads=threads,
                clear_untrusted_proxy_headers=False,
            )
        except KeyboardInterrupt:
            pass
