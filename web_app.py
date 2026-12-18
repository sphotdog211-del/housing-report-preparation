#!/usr/bin/env python3
"""Internal LAN web server for Housing Report Preparation (Form 3 Routine).

Complies with intranet-portal PLUGIN_CONTRACT.md:
- Listens on 127.0.0.1:8768 by default (reverse-proxied at /apps/housing-report-preparation/)
- Exempt GET /health endpoint
- Relative frontend routes (./static/..., ./api/...)
- Trusted X-Portal-Secret / X-Portal-User / X-Portal-Role headers
- Single-worker queue + single-folder content-aware overwrite protection
"""

from __future__ import annotations

import json
import os
import queue
import re
import threading
import time
import traceback
import uuid
import zipfile
from datetime import date, datetime
from pathlib import Path
from typing import Any

from flask import Flask, Response, jsonify, render_template, request, send_file

from data_sources import (
    EstateRegistry,
    collect_tram_pdfs_multi,
    find_latest_excel,
    find_latest_excels_multi,
    find_tram_estate_dirs,
    list_recent_attendance_dates,
    load_attendance_for_date,
    load_referrals_and_estates_multi,
    load_tram_tree_data_multi,
    lookup_tram_tree,
    normalize_tree_id,
    resolve_completion_report_dir,
    scan_photo_folder,
    split_paths,
)
from docx_builder import (
    build_form3_docx,
    build_output_filename,
    inspect_existing_docx,
)
from pdf_plan import extract_location_plans, get_ocr_status, set_ocr_cache_dir
from portal_sdk import PortalIntegration
from referral_verifier import (
    CompletedReferralStore,
    ReferralCaseFolderIndex,
    evaluate_tree_referrals,
)

APP_DIR = Path(__file__).resolve().parent
APP_ID = "housing-report-preparation"
APP_NAME = "Form 3 Routine Report"
APP_VERSION = "v2.6"
DEFAULT_PORT = 8768
DEFAULT_TEMPLATE_PATH = APP_DIR / "templates_docx" / "TSC_Form_03_Blank_Template.docx"


def _resolve_data_dir() -> Path:
    env_dir = os.environ.get("INTRANET_DATA_DIR", "").strip()
    if env_dir:
        d = Path(env_dir) / "shared" / APP_ID
        d.mkdir(parents=True, exist_ok=True)
        return d
    d = APP_DIR / "web_data"
    d.mkdir(parents=True, exist_ok=True)
    return d


def _resolve_housing_cards_dir(explicit: Path | None = None) -> Path | None:
    if explicit is not None:
        return explicit.resolve()
    custom = os.environ.get("HOUSING_CARDS_DIR", "").strip()
    if custom:
        return Path(custom).resolve()
    env_dir = os.environ.get("INTRANET_DATA_DIR", "").strip()
    if env_dir:
        return (Path(env_dir) / "housing_cards").resolve()
    return None


def _save_routine_housing_card(
    cards_dir: Path,
    *,
    docx_bytes: bytes,
    download_name: str,
    estate_english: str,
    estate_chinese: str,
    estate_prefix: str,
    estate_region: str = "",
    work_date: date,
    tree_rows: list[dict[str, str]],
    saved_server_path: str,
    output_mode: str = "flat",
    output_root: str = "",
    photo_root: str,
    username: str,
) -> str:
    """Atomically save a Routine Form 3 draft card for 1-click import into Completion Report Module."""
    slug = re.sub(r"[^A-Z0-9]+", "", (estate_prefix or estate_english).strip().upper())[:18] or "ESTATE"
    canonical = f"ROUTINE_{work_date.strftime('%Y%m%d')}_{slug}"
    card_dir = cards_dir / canonical
    card_dir.mkdir(parents=True, exist_ok=True)

    draft_tmp = card_dir / f".form3_draft.{uuid.uuid4().hex[:8]}.tmp"
    draft_dest = card_dir / "form3_draft.docx"
    try:
        draft_tmp.write_bytes(docx_bytes)
        os.replace(draft_tmp, draft_dest)
    except Exception:
        draft_tmp.unlink(missing_ok=True)
        raise

    meta = {
        "card_type": "routine",
        "canonical_order_no": canonical,
        "display_order_no": f"Routine {work_date.strftime('%Y-%m-%d')} {estate_prefix or estate_english}".strip(),
        "file_no": "",
        "case_no": "",
        "contract_no": "",
        "estate_en": estate_english.strip(),
        "estate_zh": estate_chinese.strip(),
        "estate_prefix": estate_prefix.strip(),
        "estate_region": estate_region.strip().upper(),
        "work_date": work_date.isoformat(),
        "source_filename": download_name,
        "draft_docx": "form3_draft.docx",
        "saved_server_path": saved_server_path,
        "output_mode": output_mode,
        "output_root": output_root,
        "photo_root": photo_root,
        "trees": [
            {
                "tree_id": str(t.get("tree_id") or "").strip(),
                "species": str(t.get("species") or "").strip(),
                "work_label": "Routine Tree Maintenance",
            }
            for t in tree_rows
            if str(t.get("tree_id") or "").strip()
        ],
        "submitted_by": username,
        "updated_at": _now_str(),
        "source_app": APP_ID,
    }
    meta_tmp = card_dir / f".card.{uuid.uuid4().hex[:8]}.tmp"
    meta_dest = card_dir / "card.json"
    try:
        meta_tmp.write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(meta_tmp, meta_dest)
    except Exception:
        meta_tmp.unlink(missing_ok=True)
        raise
    return canonical


def _now_str() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _file_meta(path: Path | None) -> dict[str, Any]:
    if not path or not path.is_file():
        return {"found": False, "name": "", "path": "", "mtime": ""}
    try:
        mtime = datetime.fromtimestamp(path.stat().st_mtime).strftime("%Y-%m-%d %H:%M")
    except OSError:
        mtime = ""
    return {"found": True, "name": path.name, "path": str(path), "mtime": mtime}


def _next_versioned_path(output_dir: Path, filename: str) -> Path:
    stem = Path(filename).stem
    suffix = Path(filename).suffix
    v = 2
    while True:
        cand = output_dir / f"{stem}_v{v}{suffix}"
        if not cand.exists():
            return cand
        v += 1


def create_app(
    data_dir: Path | None = None,
    template_path: Path | None = None,
    *,
    portal_secret: str | None = None,
    portal_internal_url: str | None = None,
    housing_cards_dir: Path | None = None,
) -> Flask:
    app = Flask(
        __name__,
        template_folder=str(APP_DIR / "templates"),
        static_folder=str(APP_DIR / "static"),
    )
    app.config["MAX_CONTENT_LENGTH"] = 20 * 1024 * 1024  # 20 MB

    store_dir = data_dir or _resolve_data_dir()
    store_dir.mkdir(parents=True, exist_ok=True)
    resolved_housing_cards = _resolve_housing_cards_dir(housing_cards_dir)
    set_ocr_cache_dir(store_dir / "ocr_cache")
    jobs_dir = store_dir / "jobs"
    jobs_dir.mkdir(parents=True, exist_ok=True)
    settings_file = store_dir / "settings.json"
    history_file = store_dir / "history.json"
    tpl_path = template_path or DEFAULT_TEMPLATE_PATH
    completed_store = CompletedReferralStore(store_dir)
    app.extensions["completed_referral_store"] = completed_store

    state_lock = threading.Lock()
    job_queue: queue.Queue[str] = queue.Queue()
    jobs: dict[str, dict[str, Any]] = {}
    worker_busy = {"busy": False}

    portal = PortalIntegration(
        app,
        app_id=APP_ID,
        app_name=APP_NAME,
        version=APP_VERSION,
        app_root=APP_DIR,
        health_provider=lambda: {"busy": worker_busy["busy"], "queue_pending": job_queue.qsize()},
        portal_secret=portal_secret,
        portal_internal_url=portal_internal_url,
    )
    app.extensions["portal_integration"] = portal

    @app.before_request
    def _reject_non_object_json_body():
        if request.method in {"POST", "PUT", "PATCH", "DELETE"} and request.is_json:
            raw = request.get_json(silent=True)
            if raw is not None and not isinstance(raw, dict):
                return jsonify({"ok": False, "error": "請求內容必須為 JSON 物件。"}), 400
        return None

    default_settings = {
        "referral_path": "",
        "referral_case_roots": "",
        "attendance_path": "",
        "tram_root": "",
        "photo_root": "",
        "output_dir": "",
        "output_mode": "flat",
    }

    def _normalize_output_mode(val: str) -> str:
        v = (val or "").strip().lower()
        return "hierarchy" if v == "hierarchy" else "flat"

    def load_settings() -> dict[str, str]:
        with state_lock:
            if settings_file.is_file():
                try:
                    data = json.loads(settings_file.read_text(encoding="utf-8"))
                    merged = dict(default_settings)
                    for k in default_settings:
                        if isinstance(data.get(k), str):
                            merged[k] = data[k].strip()
                    merged["output_mode"] = _normalize_output_mode(merged.get("output_mode", "flat"))
                    return merged
                except Exception:
                    pass
            return dict(default_settings)

    def save_settings(new_cfg: dict[str, str]) -> dict[str, str]:
        if not isinstance(new_cfg, dict):
            raise ValueError("設定內容必須為 JSON 物件。")
        merged = load_settings()
        for k in default_settings:
            if k in new_cfg and isinstance(new_cfg[k], str):
                merged[k] = new_cfg[k].strip()
        merged["output_mode"] = _normalize_output_mode(merged.get("output_mode", "flat"))
        with state_lock:
            settings_file.write_text(
                json.dumps(merged, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
        return merged

    def load_history() -> dict[str, dict[str, Any]]:
        with state_lock:
            if history_file.is_file():
                try:
                    data = json.loads(history_file.read_text(encoding="utf-8"))
                    if isinstance(data, dict):
                        return data
                except Exception:
                    pass
            return {}

    def record_history(key: str, entry: dict[str, Any]) -> None:
        with state_lock:
            hist = {}
            if history_file.is_file():
                try:
                    hist = json.loads(history_file.read_text(encoding="utf-8"))
                except Exception:
                    hist = {}
            hist[key] = entry
            history_file.write_text(
                json.dumps(hist, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )

    def _current_user() -> tuple[str, str]:
        user, role, _ip = portal.current_identity()
        return (user or ("local" if not portal.secret_loader.get() else "anonymous")), role

    def _process_job(job_id: str) -> None:
        with state_lock:
            job = jobs.get(job_id)
            if not job:
                return
            job["status"] = "running"
            job["progress"] = "正在初始化生成任務…"
            job["started_at"] = _now_str()
            worker_busy["busy"] = True

        def _set_progress(msg: str) -> None:
            with state_lock:
                job["progress"] = msg

        t0 = time.time()
        try:
            cfg = load_settings()
            work_date = datetime.strptime(job["date"], "%Y-%m-%d").date()
            tram_roots_raw = cfg["tram_root"]
            output_root = Path(cfg["output_dir"]) if (job.get("save_to_server") and cfg["output_dir"]) else None
            output_mode = cfg.get("output_mode", "flat")
            output_dir_cache: dict[str, list[Path]] = {}
            job_out_dir = jobs_dir / job_id
            job_out_dir.mkdir(parents=True, exist_ok=True)

            results: list[dict[str, Any]] = []
            total_estates = len(job["estates"])
            for est_idx, est_req in enumerate(job["estates"], 1):
                estate_eng = est_req["estate_english"].strip()
                estate_chi = est_req.get("estate_chinese", "").strip()
                estate_prefix = est_req.get("estate_prefix", "").strip().upper()
                estate_region = est_req.get("estate_region", "").strip().upper()
                tree_ids = [normalize_tree_id(t) for t in est_req.get("tree_ids", []) if t.strip()]
                save_mode = est_req.get("save_mode", "normal")  # "normal" | "new_version"
                est_tag = f"[{est_idx}/{total_estates}] {estate_eng}"

                if not tree_ids:
                    results.append(
                        {
                            "estate_english": estate_eng,
                            "status": "skipped",
                            "message": "未選擇任何樹木",
                        }
                    )
                    continue

                filename = build_output_filename(estate_eng, work_date)
                server_dest: Path | None = None
                overwrite_note = ""
                out_res = resolve_completion_report_dir(
                    output_root,
                    work_date,
                    estate_english=estate_eng,
                    estate_chinese=estate_chi,
                    estate_prefix=estate_prefix,
                    region=estate_region,
                    mode=output_mode,
                    create_if_missing=False,
                    dir_cache=output_dir_cache,
                )
                resolved_out_dir = out_res.target_dir
                if out_res.region_folder and not estate_region:
                    estate_region = out_res.region_folder

                if resolved_out_dir:
                    existing = inspect_existing_docx(resolved_out_dir, filename)
                    if existing.status == "locked":
                        results.append(
                            {
                                "estate_english": estate_eng,
                                "filename": filename,
                                "status": "blocked",
                                "message": existing.reason,
                            }
                        )
                        continue
                    elif existing.status == "edited":
                        if save_mode == "new_version":
                            server_dest = _next_versioned_path(resolved_out_dir, filename)
                            overwrite_note = f"原檔已人工編輯受保護，已另存為 {server_dest.name}"
                        else:
                            results.append(
                                {
                                    "estate_english": estate_eng,
                                    "filename": filename,
                                    "status": "blocked",
                                    "message": existing.reason,
                                }
                            )
                            continue
                    elif existing.status == "draft":
                        if save_mode == "new_version":
                            server_dest = _next_versioned_path(resolved_out_dir, filename)
                            overwrite_note = f"原草稿已保留，另存為 {server_dest.name}"
                        else:
                            results.append(
                                {
                                    "estate_english": estate_eng,
                                    "filename": filename,
                                    "status": "skipped",
                                    "message": "資料夾已有草稿（預設略過，可選擇「另存新版本」）",
                                }
                            )
                            continue
                    else:
                        server_dest = resolved_out_dir / filename
                        if out_res.status == "clone_from_prev" and out_res.source_month:
                            overwrite_note = f"已參考 {out_res.source_month} 自動建立資料夾：{out_res.relative_path}"
                        elif out_res.status == "new_fallback" and out_res.relative_path:
                            overwrite_note = f"已自動建立新資料夾：{out_res.relative_path}"

                # Load TRAM tree data & PDF plans across all configured TRAM roots (priority order)
                t_est0 = time.time()
                _set_progress(f"{est_tag}：正在讀取 TRAM 樹木資料與圖則清單…")
                tram_dirs = find_tram_estate_dirs(
                    tram_roots_raw,
                    estate_prefix,
                    estate_english=estate_eng,
                    estate_chinese=estate_chi,
                )
                tram_trees = load_tram_tree_data_multi(tram_dirs) if tram_dirs else {}
                pdf_paths = collect_tram_pdfs_multi(tram_dirs) if tram_dirs else []

                tree_rows: list[dict[str, str]] = []
                missing_in_tram: list[str] = []
                tram_verified_ids: list[str] = []
                for tid in tree_ids:
                    info = lookup_tram_tree(tram_trees, tid)
                    if info:
                        tree_rows.append(info)
                        canonical_tid = (info.get("tree_id") or tid).strip() or tid
                        if canonical_tid not in tram_verified_ids:
                            tram_verified_ids.append(canonical_tid)
                    else:
                        missing_in_tram.append(tid)
                        tree_rows.append(
                            {
                                "tree_id": tid,
                                "species": "",
                                "dbh": "",
                                "height": "",
                                "crown_spread": "",
                            }
                        )

                # If TRAM Excel(s) loaded for this estate, skip trees absent from all TRAM Excels
                # (they will not exist on the TRAM PDF either, saving futile OCR scans & false PDF warnings).
                pdf_target_ids = tram_verified_ids if tram_trees else list(tree_ids)

                t_plan0 = time.time()
                plan_res = extract_location_plans(
                    pdf_paths,
                    pdf_target_ids,
                    progress_cb=lambda m, _tag=est_tag: _set_progress(f"{_tag}：{m}"),
                )
                t_plan_s = round(time.time() - t_plan0, 2)
                diagnostics: list[str] = []
                if tram_dirs:
                    diagnostics.append(
                        f"TRAM資料夾：{', '.join(d.name for d in tram_dirs)}（PDF {len(pdf_paths)} 份）"
                    )
                else:
                    diagnostics.append(f"找不到 TRAM 屋邨資料夾（代號={estate_prefix or '無'}）")
                if tram_trees and missing_in_tram:
                    diagnostics.append(f"TRAM Excel 無紀錄已跳過圖則定位：{', '.join(missing_in_tram)}")
                diagnostics.extend(plan_res.diagnostics)

                # Always build into job_out_dir for browser download
                download_name = server_dest.name if server_dest else filename
                local_out = job_out_dir / download_name
                _set_progress(f"{est_tag}：正在組裝 Word 報告（{download_name}）…")
                build_form3_docx(
                    template_path=tpl_path,
                    output_path=local_out,
                    estate_english=estate_eng,
                    work_date=work_date,
                    trees=tree_rows,
                    plan_crops=plan_res.crops,
                )

                saved_server_path = ""
                if server_dest is not None:
                    server_dest.parent.mkdir(parents=True, exist_ok=True)
                    tmp_s = server_dest.with_suffix(".docx.tmp")
                    tmp_s.write_bytes(local_out.read_bytes())
                    os.replace(tmp_s, server_dest)
                    saved_server_path = str(server_dest)

                housing_card_key = ""
                if resolved_housing_cards is not None:
                    try:
                        housing_card_key = _save_routine_housing_card(
                            resolved_housing_cards,
                            docx_bytes=local_out.read_bytes(),
                            download_name=download_name,
                            estate_english=estate_eng,
                            estate_chinese=estate_chi,
                            estate_prefix=estate_prefix,
                            estate_region=estate_region,
                            work_date=work_date,
                            tree_rows=tree_rows,
                            saved_server_path=saved_server_path,
                            output_mode=output_mode,
                            output_root=cfg.get("output_dir", ""),
                            photo_root=cfg.get("photo_root", ""),
                            username=job["username"],
                        )
                    except Exception as card_exc:
                        print(f"[generate] routine housing card save skipped: {card_exc}", flush=True)

                # Emit routine_template_created to Work Tracer (creates/updates Routine Form 3 sub-page record as 待完成 & notifies responsible colleagues)
                work_tracer_order_id = None
                work_tracer_status = ""
                work_tracer_notified: list[str] = []
                try:
                    est_slug = re.sub(r"[^A-Z0-9]+", "", (estate_prefix or estate_eng).strip().upper())[:18] or "ESTATE"
                    event_card_key = housing_card_key or f"ROUTINE_{work_date.strftime('%Y%m%d')}_{est_slug}"
                    wt_res = portal.report_work_event(
                        {
                            "event_type": "routine_template_created",
                            "workflow_type": "housing_routine",
                            "card_key": event_card_key,
                            "order_no": event_card_key,
                            "display_order_no": f"Routine {work_date.strftime('%Y-%m-%d')} {estate_prefix or estate_eng}".strip(),
                            "estate_en": estate_eng,
                            "estate_zh": estate_chi,
                            "estate_prefix": estate_prefix,
                            "estate_region": estate_region,
                            "work_date": work_date.isoformat(),
                            "template_filename": download_name,
                            "saved_server_path": saved_server_path,
                            "photo_root": cfg.get("photo_root", ""),
                            "trees": [
                                {
                                    "tree_id": str(t.get("tree_id") or "").strip(),
                                    "species": str(t.get("species") or "").strip(),
                                    "work_label": "Routine Tree Maintenance",
                                }
                                for t in tree_rows
                                if str(t.get("tree_id") or "").strip()
                            ],
                        },
                        async_send=False,
                        username=job["username"],
                        client_ip=job.get("client_ip", ""),
                    )
                    if isinstance(wt_res, dict) and wt_res.get("ok"):
                        wt_order = wt_res.get("order") or {}
                        work_tracer_order_id = wt_order.get("id")
                        work_tracer_status = str(wt_order.get("status_label") or "待完成")
                        work_tracer_notified = list(wt_res.get("notified_users") or [])
                except Exception as wt_exc:
                    print(f"[generate] routine work-tracer sync skipped: {wt_exc}", flush=True)

                t_est_s = round(time.time() - t_est0, 2)
                print(
                    f"[generate] {estate_eng} trees={len(tree_rows)} crops={len(plan_res.crops)} "
                    f"missing_pdf={len(plan_res.missing_trees)} plan_s={t_plan_s}s total_s={t_est_s}s",
                    flush=True,
                )

                hist_key = f"{job['date']}|{estate_eng}"
                record_history(
                    hist_key,
                    {
                        "username": job["username"],
                        "timestamp": _now_str(),
                        "filename": download_name,
                        "tree_count": len(tree_rows),
                        "saved_server_path": saved_server_path,
                    },
                )

                results.append(
                    {
                        "estate_english": estate_eng,
                        "filename": download_name,
                        "status": "success",
                        "tree_count": len(tree_rows),
                        "plan_crops": len(plan_res.crops),
                        "missing_in_tram": missing_in_tram,
                        "missing_in_pdf": plan_res.missing_trees,
                        "pdf_diagnostics": diagnostics,
                        "saved_server_path": saved_server_path,
                        "output_resolution": out_res.to_dict(),
                        "housing_card_key": housing_card_key,
                        "work_tracer_order_id": work_tracer_order_id,
                        "work_tracer_status": work_tracer_status,
                        "work_tracer_notified": work_tracer_notified,
                        "note": overwrite_note,
                    }
                )

            elapsed = round(time.time() - t0, 2)
            ok_count = sum(1 for r in results if r["status"] == "success")
            with state_lock:
                job["results"] = results
                job["status"] = "done"
                job["progress"] = ""
                job["finished_at"] = _now_str()
                job["elapsed_s"] = elapsed

            portal.report_audit(
                username=job["username"],
                client_ip=job.get("client_ip", ""),
                action="generate",
                source_name=f"{job['date']} ({len(job['estates'])} estates)",
                status="success" if ok_count > 0 else "info",
                elapsed_s=elapsed,
                summary=f"日期 {job['date']}・成功生成 {ok_count}/{len(results)} 份 Form 3",
                output_target=cfg.get("output_dir", "") if job.get("save_to_server") else "browser_download",
            )
        except Exception as exc:
            tb_text = traceback.format_exc()
            error_code = portal.report_error(
                status_code=500,
                summary=f"Form 3 任務失敗（{job.get('date', '')}）：{type(exc).__name__}: {exc}",
                detail=f"Job ID: {job_id}\nDate: {job.get('date', '')}\n\nTraceback:\n{tb_text}",
                username=job.get("username", ""),
                client_ip=job.get("client_ip", ""),
                method="POST",
                path="/api/generate",
            )
            portal.report_audit(
                username=job.get("username", ""),
                client_ip=job.get("client_ip", ""),
                action="generate",
                source_name=f"{job.get('date', '')} ({len(job.get('estates', []))} estates)",
                status="error",
                elapsed_s=round(time.time() - t0, 2),
                summary=f"Form 3 生成失敗：{exc}" + (f" [{error_code}]" if error_code else ""),
                error_message=str(exc),
            )
            with state_lock:
                job["status"] = "error"
                job["progress"] = ""
                job["error"] = f"{exc}" + (f"（錯誤編號：{error_code}）" if error_code else "")
                if error_code:
                    job["error_code"] = error_code
                job["finished_at"] = _now_str()
        finally:
            with state_lock:
                worker_busy["busy"] = False

    def _worker_loop() -> None:
        while True:
            jid = job_queue.get()
            try:
                _process_job(jid)
            finally:
                job_queue.task_done()

    threading.Thread(target=_worker_loop, daemon=True).start()

    # ── Routes ────────────────────────────────────────────────────────────────

    @app.get("/")
    def index():
        user, role = _current_user()
        return render_template("index.html", username=user, role=role, version=APP_VERSION)

    @app.get("/api/status")
    def api_status():
        user, role = _current_user()
        cfg = load_settings()
        ref_files = find_latest_excels_multi(cfg["referral_path"], keyword="referral")
        att_file = find_latest_excel(cfg["attendance_path"], keyword="attendance") or find_latest_excel(cfg["attendance_path"])
        recent_dates = list_recent_attendance_dates(att_file) if att_file else []

        tram_roots = split_paths(cfg["tram_root"])
        tram_ok_list = [p for p in tram_roots if Path(p).is_dir()]
        ref_case_roots = split_paths(cfg["referral_case_roots"])
        ref_case_ok_list = [p for p in ref_case_roots if Path(p).is_dir()]

        return jsonify(
            {
                "username": user,
                "role": role,
                "version": APP_VERSION,
                "settings": cfg,
                "sources": {
                    "referral": _file_meta(ref_files[0]) if ref_files else _file_meta(None),
                    "referrals": [_file_meta(f) for f in ref_files],
                    "referral_case_roots_total": len(ref_case_roots),
                    "referral_case_roots_ok": len(ref_case_ok_list),
                    "completed_referrals_count": completed_store.count(),
                    "attendance": _file_meta(att_file),
                    "tram_root_ok": len(tram_ok_list) > 0,
                    "tram_roots_total": len(tram_roots),
                    "tram_roots_ok": len(tram_ok_list),
                    "photo_root_ok": bool(cfg["photo_root"] and Path(cfg["photo_root"]).is_dir()),
                    "output_dir_ok": bool(cfg["output_dir"] and Path(cfg["output_dir"]).is_dir()),
                    "ocr": get_ocr_status(),
                },
                "recent_dates": recent_dates,
            }
        )

    @app.post("/api/settings")
    def api_save_settings():
        _, role = _current_user()
        if role != "admin":
            return jsonify({"error": "只有管理員可以修改內網路徑設定"}), 403
        payload = request.get_json(silent=True) or {}
        saved = save_settings(payload)
        return jsonify({"ok": True, "settings": saved})

    @app.get("/api/inspect")
    def api_inspect():
        user, _role = _current_user()
        date_str = (request.args.get("date") or "").strip()
        if not date_str:
            return jsonify({"error": "請選擇工作日期（YYYY-MM-DD）"}), 400
        try:
            target_date = datetime.strptime(date_str, "%Y-%m-%d").date()
        except ValueError:
            return jsonify({"error": "日期格式錯誤，請使用 YYYY-MM-DD"}), 400

        t_start = time.monotonic()
        cfg = load_settings()
        ref_files = find_latest_excels_multi(cfg["referral_path"], keyword="referral")
        att_file = find_latest_excel(cfg["attendance_path"], keyword="attendance") or find_latest_excel(cfg["attendance_path"])
        if not att_file:
            return jsonify({"error": "尚未設定或找不到每日工作 Excel（ALL attendance GA.xlsx）"}), 400

        t_ref0 = time.monotonic()
        referrals_by_tree, registry = load_referrals_and_estates_multi(ref_files)
        t_ref_s = time.monotonic() - t_ref0

        ref_folder_index = ReferralCaseFolderIndex(cfg["referral_case_roots"])

        t_att0 = time.monotonic()
        attendance = load_attendance_for_date(att_file, target_date)
        t_att_s = time.monotonic() - t_att0

        tram_roots_raw = cfg["tram_root"]
        photo_root = Path(cfg["photo_root"]) if cfg["photo_root"] else None
        output_dir = Path(cfg["output_dir"]) if cfg["output_dir"] else None
        output_mode = cfg.get("output_mode", "flat")
        output_dir_cache: dict[str, list[Path]] = {}
        history = load_history()

        verify_stats = {
            "word_roots_ok": len(ref_folder_index.valid_roots),
            "ignored_via_excel": 0,
            "ignored_via_cache": 0,
            "ignored_via_word": 0,
            "newly_recorded": 0,
        }
        word_deadline = time.monotonic() + 20.0
        t_photo_s = 0.0
        t_tram_s = 0.0
        t_word_s = 0.0

        estates_out: list[dict[str, Any]] = []
        for raw_estate, items in attendance.items():
            sample_tid = next((it.tree_id for it in items if it.tree_id), "")
            est_info = registry.lookup(raw_estate, sample_tid)
            estate_eng = est_info.english_name if est_info else raw_estate
            estate_chi = est_info.chinese_name if est_info else ""
            estate_region = est_info.region.strip().upper() if (est_info and est_info.region) else ""
            estate_prefix = (
                est_info.prefix
                if est_info
                else (sample_tid.split("-", 1)[0].upper() if "-" in sample_tid else "")
            )

            # Pre-scan photo folder to get staff_done_mark & KSxxxx refs
            pure_pruning_ids = [it.tree_id for it in items if it.is_pure_pruning and it.tree_id]
            tp0 = time.monotonic()
            photo_check = scan_photo_folder(photo_root, target_date, estate_chi, pure_pruning_ids)
            t_photo_s += time.monotonic() - tp0

            # Load TRAM tree data & PDF availability across all configured TRAM roots (priority order)
            tt0 = time.monotonic()
            tram_dirs = find_tram_estate_dirs(
                tram_roots_raw,
                estate_prefix,
                estate_english=estate_eng,
                estate_chinese=estate_chi,
            )
            tram_trees = load_tram_tree_data_multi(tram_dirs) if tram_dirs else {}
            pdf_paths = collect_tram_pdfs_multi(tram_dirs) if tram_dirs else []
            pdf_files = [p.name for p in pdf_paths]
            t_tram_s += time.monotonic() - tt0

            classified_trees: list[dict[str, Any]] = []
            routine_count = 0
            for it in items:
                tid = it.tree_id
                ref_matches = (
                    (referrals_by_tree.get(tid) or referrals_by_tree.get(tid.replace("/", "")) or [])
                    if tid
                    else []
                )
                photo_ks = photo_check.photo_ks_refs.get(tid, "") or photo_check.photo_ks_refs.get(tid.replace("/", ""), "")
                tram_info = lookup_tram_tree(tram_trees, tid) if tid else None
                ignored_refs: list[dict[str, Any]] = []

                if not it.is_pure_pruning:
                    category = "non_routine"
                    reason = it.non_routine_reason
                    default_selected = False
                else:
                    tw0 = time.monotonic()
                    eval_res = evaluate_tree_referrals(
                        tree_id=tid,
                        ref_matches=ref_matches,
                        target_date=target_date,
                        folder_index=ref_folder_index,
                        store=completed_store,
                        detected_by=user,
                        deadline=word_deadline,
                    )
                    t_word_s += time.monotonic() - tw0
                    ignored_refs = eval_res.ignored_referrals
                    verify_stats["newly_recorded"] += eval_res.newly_recorded_count
                    for ig in ignored_refs:
                        src = ig.get("source", "")
                        if src in ("excel", "excel_na", "excel_submitted", "future_referral", "excel_no_mitigation"):
                            verify_stats["ignored_via_excel"] += 1
                        elif src == "cache":
                            verify_stats["ignored_via_cache"] += 1
                        elif src in ("word_after_photo", "word_no_mitigation"):
                            verify_stats["ignored_via_word"] += 1

                    if eval_res.active_referrals or photo_ks:
                        category = "referral"
                        parts = []
                        if eval_res.active_referrals:
                            latest_ref = eval_res.active_referrals[-1]
                            ref_tag = latest_ref.case_no or latest_ref.item_no
                            if latest_ref.item_no and latest_ref.case_no:
                                ref_tag = f"{latest_ref.item_no} / {latest_ref.case_no}"
                            parts.append(f"Referral: {ref_tag} ({latest_ref.date_of_referral})")
                        if photo_ks:
                            parts.append(f"相片資料夾標記 {photo_ks}")
                        if eval_res.uncertain_notes:
                            parts.extend(eval_res.uncertain_notes)
                        reason = "；".join(parts)
                        default_selected = False
                    else:
                        category = "routine"
                        if ignored_refs:
                            ig_summary = "、".join(
                                f"{ig['label']}（{ig['reason']}）" for ig in ignored_refs
                            )
                            reason = f"Routine 修剪（已自動忽略 Referral：{ig_summary}）"
                        else:
                            reason = "Routine 修剪"
                        default_selected = True
                        routine_count += 1

                classified_trees.append(
                    {
                        "tree_id": tid,
                        "raw_text": it.raw_text,
                        "category": category,
                        "reason": reason,
                        "note": it.note,
                        "selected": default_selected,
                        "in_tram": tram_info is not None,
                        "tram_source": tram_info.get("tram_source", "") if tram_info else "",
                        "species": tram_info["species"] if tram_info else "",
                        "dbh": tram_info["dbh"] if tram_info else "",
                        "height": tram_info["height"] if tram_info else "",
                        "crown_spread": tram_info["crown_spread"] if tram_info else "",
                        "referrals": [r.to_dict() for r in ref_matches],
                        "ignored_referrals": ignored_refs,
                    }
                )

            filename = build_output_filename(estate_eng, target_date)
            out_res = resolve_completion_report_dir(
                output_dir,
                target_date,
                estate_english=estate_eng,
                estate_chinese=estate_chi,
                estate_prefix=estate_prefix,
                region=estate_region,
                mode=output_mode,
                create_if_missing=False,
                dir_cache=output_dir_cache,
            )
            existing = inspect_existing_docx(out_res.target_dir, filename)
            hist_entry = history.get(f"{date_str}|{estate_eng}")

            # Default estate checkbox: checked only if has routine trees, not already existing/protected, and no staff_done_mark
            estate_default_checked = (
                routine_count > 0
                and existing.status == "new"
                and not photo_check.staff_done_mark
            )

            estates_out.append(
                {
                    "estate_english": estate_eng,
                    "estate_chinese": estate_chi,
                    "estate_prefix": estate_prefix,
                    "estate_region": out_res.region_folder or estate_region,
                    "raw_estate_name": raw_estate,
                    "output_filename": filename,
                    "output_resolution": out_res.to_dict(),
                    "routine_count": routine_count,
                    "total_count": len(classified_trees),
                    "default_checked": estate_default_checked,
                    "tram_found": len(tram_dirs) > 0,
                    "tram_sources": [d.parent.name for d in tram_dirs],
                    "tram_tree_count": len(tram_trees),
                    "pdf_files": pdf_files,
                    "photo_check": photo_check.to_dict(),
                    "existing_file": existing.to_dict(),
                    "last_generated": hist_entry,
                    "trees": classified_trees,
                }
            )

        t_total_s = time.monotonic() - t_start
        timings = {
            "total_s": round(t_total_s, 2),
            "referral_excel_s": round(t_ref_s, 2),
            "attendance_s": round(t_att_s, 2),
            "photo_s": round(t_photo_s, 2),
            "tram_s": round(t_tram_s, 2),
            "word_verify_s": round(t_word_s, 2),
        }
        print(
            f"[inspect] {date_str} estates={len(estates_out)} total={timings['total_s']}s "
            f"(ref_xlsx={timings['referral_excel_s']}s, att={timings['attendance_s']}s, "
            f"tram={timings['tram_s']}s, photo={timings['photo_s']}s, word={timings['word_verify_s']}s)",
            flush=True,
        )

        return jsonify(
            {
                "date": date_str,
                "referral_file": _file_meta(ref_files[0]) if ref_files else _file_meta(None),
                "referral_files": [_file_meta(f) for f in ref_files],
                "attendance_file": _file_meta(att_file),
                "referral_verification": {
                    **verify_stats,
                    "total_cached_count": completed_store.count(),
                },
                "timings": timings,
                "estates": estates_out,
            }
        )

    # ── Completed Referral Registry (View: all staff; Manage/Backup/Restore: admin) ──

    @app.get("/api/completed-referrals")
    def api_list_completed_referrals():
        _user, role = _current_user()
        q = (request.args.get("q") or "").strip()
        entries = completed_store.list_entries(query=q)
        backups = completed_store.list_backups() if role == "admin" else []
        return jsonify(
            {
                "role": role,
                "total": completed_store.count(),
                "filtered_count": len(entries),
                "entries": entries,
                "backups": backups,
            }
        )

    @app.delete("/api/completed-referrals/<path:entry_key>")
    def api_delete_completed_referral(entry_key: str):
        user, role, client_ip = portal.current_identity()
        user = user or ("local" if not portal.secret_loader.get() else "anonymous")
        if role != "admin":
            return jsonify({"error": "只有管理員可以刪除已完工 Referral 紀錄"}), 403
        deleted, backup_name = completed_store.delete_entry(entry_key, actor=user)
        if not deleted:
            return jsonify({"error": f"找不到紀錄：{entry_key}"}), 404
        portal.report_audit(
            username=user,
            client_ip=client_ip,
            action="completed_referral_delete",
            source_name=entry_key,
            status="info",
            elapsed_s=0.0,
            summary=f"刪除已完工 Referral 紀錄 {entry_key}（已自動備份：{backup_name}）",
        )
        return jsonify(
            {
                "ok": True,
                "deleted_key": entry_key.upper(),
                "auto_backup": backup_name,
                "total": completed_store.count(),
            }
        )

    @app.post("/api/completed-referrals/clear")
    def api_clear_completed_referrals():
        user, role, client_ip = portal.current_identity()
        user = user or ("local" if not portal.secret_loader.get() else "anonymous")
        if role != "admin":
            return jsonify({"error": "只有管理員可以清空已完工 Referral 名單"}), 403
        removed, backup_name = completed_store.clear_all(actor=user)
        if removed > 0:
            portal.report_audit(
                username=user,
                client_ip=client_ip,
                action="completed_referral_clear",
                source_name=f"{removed} entries",
                status="info",
                elapsed_s=0.0,
                summary=f"清空 {removed} 筆已完工 Referral 名單（已自動備份：{backup_name}）",
            )
        return jsonify(
            {
                "ok": True,
                "removed": removed,
                "auto_backup": backup_name,
                "total": completed_store.count(),
            }
        )

    @app.get("/api/completed-referrals/export")
    def api_export_completed_referrals():
        user, role = _current_user()
        if role != "admin":
            return jsonify({"error": "只有管理員可以下載名單備份"}), 403
        payload = completed_store.export_payload(actor=user)
        body = json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8")
        fname = f"completed_referrals_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json"
        return Response(
            body,
            mimetype="application/json; charset=utf-8",
            headers={"Content-Disposition": f'attachment; filename="{fname}"'},
        )

    @app.post("/api/completed-referrals/import")
    def api_import_completed_referrals():
        user, role, client_ip = portal.current_identity()
        user = user or ("local" if not portal.secret_loader.get() else "anonymous")
        if role != "admin":
            return jsonify({"error": "只有管理員可以匯入還原名單備份"}), 403

        mode = "merge"
        source_label = "json_upload"
        backup_payload: Any = None

        if request.files and "file" in request.files:
            up = request.files["file"]
            mode = (request.form.get("mode") or "merge").strip().lower()
            source_label = Path(up.filename or "backup.json").name
            if not source_label.lower().endswith(".json"):
                return jsonify({"error": "請上傳 .json 格式的備份檔"}), 400
            raw_bytes = up.read()
            try:
                backup_payload = json.loads(raw_bytes.decode("utf-8-sig"))
            except (UnicodeDecodeError, json.JSONDecodeError):
                return jsonify({"error": "備份檔不是有效的 JSON 格式，請確認檔案未損毀且為 UTF-8 編碼的 .json 檔。"}), 400
        else:
            body = request.get_json(silent=True)
            if not isinstance(body, dict):
                return jsonify({"error": "請提供有效的備份 JSON 內容"}), 400
            mode = str(body.get("mode") or "merge").strip().lower()
            backup_payload = body.get("data") if isinstance(body.get("data"), dict) else body

        try:
            result = completed_store.restore_from_payload(
                backup_payload,
                mode=mode,
                actor=user,
                source_label=source_label,
            )
        except ValueError as exc:
            return jsonify({"error": str(exc)}), 400

        portal.report_audit(
            username=user,
            client_ip=client_ip,
            action="completed_referral_import",
            source_name=source_label,
            status="success",
            elapsed_s=0.0,
            summary=f"匯入還原名單（模式：{mode}・讀入 {result['incoming_count']} 筆・現有 {result['total_count']} 筆）",
        )
        return jsonify({"ok": True, **result})

    @app.get("/api/completed-referrals/backups")
    def api_list_completed_referral_backups():
        _user, role = _current_user()
        if role != "admin":
            return jsonify({"error": "只有管理員可以檢視伺服器備份清單"}), 403
        return jsonify({"backups": completed_store.list_backups()})

    @app.post("/api/completed-referrals/backups")
    def api_create_completed_referral_backup():
        user, role, client_ip = portal.current_identity()
        user = user or ("local" if not portal.secret_loader.get() else "anonymous")
        if role != "admin":
            return jsonify({"error": "只有管理員可以建立伺服器備份"}), 403
        payload = request.get_json(silent=True) or {}
        reason = str(payload.get("reason") or "manual").strip() or "manual"
        meta = completed_store.create_backup(reason=reason, actor=user)
        portal.report_audit(
            username=user,
            client_ip=client_ip,
            action="completed_referral_backup",
            source_name=meta["filename"],
            status="success",
            elapsed_s=0.0,
            summary=f"建立已完工 Referral 名單備份：{meta['filename']}（{meta['count']} 筆）",
        )
        return jsonify({"ok": True, "backup": meta, "backups": completed_store.list_backups()})

    @app.get("/api/completed-referrals/backups/<path:filename>/download")
    def api_download_completed_referral_backup(filename: str):
        _user, role = _current_user()
        if role != "admin":
            return jsonify({"error": "只有管理員可以下載伺服器備份"}), 403
        bpath = completed_store.get_backup_path(filename)
        if not bpath:
            return jsonify({"error": "找不到指定的備份檔"}), 404
        return send_file(bpath, as_attachment=True, download_name=bpath.name)

    @app.post("/api/completed-referrals/backups/<path:filename>/restore")
    def api_restore_completed_referral_backup(filename: str):
        user, role, client_ip = portal.current_identity()
        user = user or ("local" if not portal.secret_loader.get() else "anonymous")
        if role != "admin":
            return jsonify({"error": "只有管理員可以還原名單備份"}), 403
        payload = request.get_json(silent=True) or {}
        mode = str(payload.get("mode") or "merge").strip().lower()
        try:
            result = completed_store.restore_from_backup_file(filename, mode=mode, actor=user)
        except FileNotFoundError as exc:
            return jsonify({"error": str(exc)}), 404
        except ValueError as exc:
            return jsonify({"error": str(exc)}), 400
        portal.report_audit(
            username=user,
            client_ip=client_ip,
            action="completed_referral_restore",
            source_name=filename,
            status="success",
            elapsed_s=0.0,
            summary=f"從伺服器備份還原名單：{filename}（模式：{mode}・現有 {result['total_count']} 筆）",
        )
        return jsonify({"ok": True, **result})

    @app.post("/api/generate")
    def api_generate():
        user, _role, client_ip = portal.current_identity()
        user = user or ("local" if not portal.secret_loader.get() else "anonymous")
        payload = request.get_json(silent=True) or {}
        date_str = (payload.get("date") or "").strip()
        estates = payload.get("estates") or []
        save_to_server = bool(payload.get("save_to_server", True))

        if not date_str or not estates:
            return jsonify({"error": "請選擇日期與至少一個屋邨"}), 400
        try:
            datetime.strptime(date_str, "%Y-%m-%d")
        except ValueError:
            return jsonify({"error": "日期格式錯誤"}), 400

        job_id = uuid.uuid4().hex[:12]
        job = {
            "job_id": job_id,
            "date": date_str,
            "username": user,
            "client_ip": client_ip,
            "save_to_server": save_to_server,
            "estates": estates,
            "status": "queued",
            "progress": "排隊等候執行中…",
            "created_at": _now_str(),
            "results": [],
        }
        with state_lock:
            jobs[job_id] = job
        job_queue.put(job_id)
        return jsonify({"job_id": job_id, "status": "queued"})

    @app.get("/api/jobs/<job_id>")
    def api_job_status(job_id: str):
        with state_lock:
            job = jobs.get(job_id)
            if not job:
                return jsonify({"error": "找不到任務"}), 404
            snapshot = dict(job)
        return jsonify(snapshot)

    @app.get("/api/jobs/<job_id>/download/<path:filename>")
    def api_download_one(job_id: str, filename: str):
        safe = Path(filename).name
        target = jobs_dir / job_id / safe
        if not target.is_file():
            return jsonify({"error": "找不到檔案"}), 404
        return send_file(target, as_attachment=True, download_name=safe)

    @app.get("/api/jobs/<job_id>/download-zip")
    def api_download_zip(job_id: str):
        jdir = jobs_dir / job_id
        if not jdir.is_dir():
            return jsonify({"error": "找不到任務檔案"}), 404
        docx_files = sorted(jdir.glob("*.docx"))
        if not docx_files:
            return jsonify({"error": "此任務沒有可下載的 Word 檔"}), 404
        zip_path = jdir / f"Form3_Routine_{job_id}.zip"
        with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for f in docx_files:
                zf.write(f, arcname=f.name)
        return send_file(zip_path, as_attachment=True, download_name=zip_path.name)

    return app


if __name__ == "__main__":
    host = os.environ.get("HOST", "127.0.0.1").strip() or "127.0.0.1"
    port = PortalIntegration.resolve_port(default_port=DEFAULT_PORT, custom_env="PORT")
    app = create_app()
    print(f"Form 3 Routine Report server running on http://{host}:{port}/", flush=True)
    app.extensions["portal_integration"].serve(host=host, port=port, threads=4)
