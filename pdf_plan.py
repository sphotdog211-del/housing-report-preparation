"""AutoCAD Tree Survey Plan PDF locator & cropper.

Locates target Tree IDs in estate PDF plans using a 3-layer automatic pipeline:
1. AutoCAD SHX PDF annotations (page.annots()) & native PDF vector text
   (page.get_text('words')) — instant & exact when embedded.
2. CAD Optional Content Group (OCG) layer isolation (e.g. 'AIR-TUC-TREE NUMBER',
   'Tree Text') so base-map buildings/roads/icons vanish during OCR without
   affecting the final full-map crop.
3. Deep-learning RapidOCR (PaddleOCR PP-OCRv4 ONNX — 100% offline, CPU-ready,
   no external executable required) with high-resolution adaptive tiling and
   leader-line/missing-hyphen token recovery, falling back to Tesseract CLI if
   RapidOCR is not installed.

Handles:
- Estate prefix omission ('T0061' for 'CSWE-T0061'), slash variants ('H/PMG' <-> 'HPMG'),
  and zero-padding differences ('HAHQ-T014' for 'HAHQ-T0014')
- Filtering out tiny Key Plan inset duplicates in favour of main-map labels
- Multiple PDF sheets per estate (e.g. CO_AutoCAD-CO-TSP01.pdf, TSP02.pdf, A1.pdf)
- Diameter-bounded, label-size-aware spatial clustering (prevents giant estates
  like So Uk from chaining into one unreadable estate-wide crop)
- Crisp 2200px rendering with annots=False (so yellow PDF comment icons never appear)
"""

from __future__ import annotations

import contextlib
import hashlib
import io
import json
import math
import os
import re
import shutil
import subprocess
import tempfile
import threading
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable, Iterator

import pymupdf
from PIL import Image, ImageChops, ImageOps

try:
    import numpy as np
except ImportError:  # pragma: no cover
    np = None  # type: ignore[assignment]

SUFFIX_RE = re.compile(r"(?:^|-)([A-Z])0*(\d+)\b", re.IGNORECASE)
LIKELY_TREE_LABEL_RE = re.compile(r"^(?:[A-Z][A-Z0-9/]{0,7}-[A-Z]\d{2,5}|[TA]\d{3,5})$", re.IGNORECASE)
OCR_WHITELIST_CHARS = "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789/-"
OCR_WHITELIST_CFG = f"--psm 11 -c tessedit_char_whitelist={OCR_WHITELIST_CHARS}"
_WIN_CREATE_NO_WINDOW = 0x08000000

_RAPIDOCR_LOCK = threading.Lock()
_RAPIDOCR_ENGINE: Any = None
_RAPIDOCR_BACKEND: str = ""  # "rapidocr_v3" | "rapidocr_onnxruntime" | ""
_RAPIDOCR_IMPORT_CHECKED = False
_RAPIDOCR_IMPORT_OK = False
_OCR_CACHE_DIR: Path | None = None

OCG_TREE_TEXT_KEYWORDS = ("number", "no", "text", "label", "id", "tag", "num", "樹號", "樹牌")
OCG_EXCLUDE_KEYWORDS = ("$0$", "boundary", "brounday", "title", "bmap", "base", "border", "frame")


def set_ocr_cache_dir(cache_dir: Path | None) -> None:
    """Configure a persistent directory for caching PDF OCR results across restarts."""
    global _OCR_CACHE_DIR
    if cache_dir is not None:
        cache_dir.mkdir(parents=True, exist_ok=True)
    _OCR_CACHE_DIR = cache_dir


# ── OCR Engine Discovery (RapidOCR Primary + Tesseract Fallback) ─────────────


def _detect_rapidocr_backend() -> str:
    """Detect whether modern 'rapidocr' (v3, PP-OCRv6) or legacy 'rapidocr_onnxruntime' (PP-OCRv4) is usable."""
    global _RAPIDOCR_IMPORT_CHECKED, _RAPIDOCR_IMPORT_OK, _RAPIDOCR_BACKEND
    if not _RAPIDOCR_IMPORT_CHECKED:
        with _RAPIDOCR_LOCK:
            if not _RAPIDOCR_IMPORT_CHECKED:
                backend = ""
                if np is not None:
                    try:
                        import onnxruntime  # noqa: F401
                        from rapidocr import RapidOCR as _R3  # noqa: F401

                        backend = "rapidocr_v3"
                    except Exception:
                        try:
                            import rapidocr_onnxruntime  # noqa: F401

                            backend = "rapidocr_onnxruntime"
                        except Exception:
                            backend = ""
                _RAPIDOCR_BACKEND = backend
                _RAPIDOCR_IMPORT_OK = bool(backend)
                _RAPIDOCR_IMPORT_CHECKED = True
    return _RAPIDOCR_BACKEND


def _is_rapidocr_available() -> bool:
    """Return True if rapidocr (+ onnxruntime) or rapidocr_onnxruntime is importable."""
    return bool(_detect_rapidocr_backend())


def _get_rapidocr() -> Any:
    """Return a cached thread-safe RapidOCR instance tuned for CAD plans (supports v3 PP-OCRv6 & legacy v1 PP-OCRv4)."""
    global _RAPIDOCR_ENGINE
    backend = _detect_rapidocr_backend()
    if not backend:
        return None
    if _RAPIDOCR_ENGINE is None:
        with _RAPIDOCR_LOCK:
            if _RAPIDOCR_ENGINE is None:
                if backend == "rapidocr_v3":
                    from rapidocr import RapidOCR

                    _RAPIDOCR_ENGINE = RapidOCR(
                        params={
                            "Global.use_cls": False,
                            "Global.log_level": "error",
                            "Det.limit_side_len": 1280,
                            "Det.limit_type": "max",
                            "Det.thresh": 0.25,
                            "Det.box_thresh": 0.40,
                            "Det.unclip_ratio": 1.8,
                            "EngineConfig.onnxruntime.enable_cpu_mem_arena": True,
                        }
                    )
                else:
                    from rapidocr_onnxruntime import RapidOCR

                    _RAPIDOCR_ENGINE = RapidOCR(
                        det_limit_side_len=1280,
                        det_limit_type="max",
                        det_db_thresh=0.25,
                        det_db_box_thresh=0.40,
                        det_db_unclip_ratio=1.8,
                        use_angle_cls=False,
                    )
    return _RAPIDOCR_ENGINE


def _invoke_rapidocr(engine: Any, arr: Any) -> list[tuple[Any, str, float]]:
    """Invoke either rapidocr v3 (RapidOCROutput) or legacy rapidocr_onnxruntime (list, elapse) uniformly."""
    raw = engine(arr)
    if raw is None:
        return []
    # Modern rapidocr v3 returns a RapidOCROutput object with .boxes, .txts, .scores
    if hasattr(raw, "boxes") and hasattr(raw, "txts"):
        boxes = raw.boxes
        txts = raw.txts or ()
        scores = raw.scores or ()
        if boxes is None or len(txts) == 0:
            return []
        items: list[tuple[Any, str, float]] = []
        for idx, txt in enumerate(txts):
            if idx >= len(boxes):
                break
            sc = float(scores[idx]) if idx < len(scores) and scores[idx] is not None else 1.0
            items.append((boxes[idx], str(txt or ""), sc))
        return items
    # Legacy rapidocr_onnxruntime returns (result_list, elapse_list)
    if isinstance(raw, tuple) and len(raw) >= 1:
        res = raw[0] or []
        return [(box, str(txt or ""), float(score) if score is not None else 1.0) for box, txt, score in res]
    return []


def _tesseract_off_path() -> list[Path]:
    """Common Windows install locations checked after env vars and PATH."""
    candidates: list[Path] = []
    seen: set[str] = set()

    def add_path(path: Path) -> None:
        key = os.path.normcase(os.path.normpath(str(path)))
        if key not in seen:
            seen.add(key)
            candidates.append(path)

    def add_under(root: str, *parts: str) -> None:
        root = root.strip()
        if not root:
            return
        add_path(Path(root, *parts))

    local_appdata = os.environ.get("LOCALAPPDATA", "")
    # UB-Mannheim per-user default: %LOCALAPPDATA%\Programs\Tesseract-OCR\tesseract.exe
    add_under(local_appdata, "Programs", "Tesseract-OCR", "tesseract.exe")
    add_under(local_appdata, "Tesseract-OCR", "tesseract.exe")
    # Native 64-bit Program Files, then x86 fallback
    add_under(os.environ.get("ProgramW6432", "") or os.environ.get("ProgramFiles", ""), "Tesseract-OCR", "tesseract.exe")
    add_under(os.environ.get("ProgramFiles", ""), "Tesseract-OCR", "tesseract.exe")
    add_under(os.environ.get("ProgramFiles(x86)", ""), "Tesseract-OCR", "tesseract.exe")
    if os.name == "nt":
        add_path(Path(r"C:\Program Files\Tesseract-OCR\tesseract.exe"))
        add_path(Path(r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe"))
    # Scoop / Chocolatey package managers on Windows
    add_under(os.environ.get("USERPROFILE", ""), "scoop", "apps", "tesseract", "current", "tesseract.exe")
    add_under(os.environ.get("ChocolateyInstall", ""), "bin", "tesseract.exe")
    return candidates


def _find_tesseract_bin() -> tuple[str | None, bool]:
    """Return (tesseract_executable_path, is_off_path) if installed, else (None, False)."""
    for env_key in ("TESSERACT_CMD", "TESSERACT_PATH"):
        raw = (os.environ.get(env_key) or "").strip().strip('"')
        if raw and Path(raw).is_file():
            return str(Path(raw)), True
    cmd = shutil.which("tesseract")
    if cmd:
        return cmd, False
    for cand in _tesseract_off_path():
        if cand.is_file():
            return str(cand), True
    return None, False


def _parse_tesseract_tsv(tsv_text: str) -> dict[str, list[Any]]:
    """Parse Tesseract TSV output into {text, left, top, width, height} lists."""
    required = ("text", "left", "top", "width", "height")
    out: dict[str, list[Any]] = {k: [] for k in required}
    lines = (tsv_text or "").splitlines()
    if not lines:
        return out
    header = [col.strip() for col in lines[0].split("\t")]
    col_idx = {name: idx for idx, name in enumerate(header)}
    if not all(k in col_idx for k in required):
        return out
    for line in lines[1:]:
        parts = line.split("\t")
        if len(parts) < len(header):
            parts.extend([""] * (len(header) - len(parts)))
        try:
            left = int(float(parts[col_idx["left"]]))
            top = int(float(parts[col_idx["top"]]))
            width = int(float(parts[col_idx["width"]]))
            height = int(float(parts[col_idx["height"]]))
        except ValueError:
            continue
        out["text"].append(parts[col_idx["text"]])
        out["left"].append(left)
        out["top"].append(top)
        out["width"].append(width)
        out["height"].append(height)
    return out


def _run_tesseract_tsv(img: Image.Image, cmd: str, off_path: bool) -> dict[str, list[Any]]:
    """Run Tesseract CLI directly in TSV mode (no pytesseract wrapper dependency)."""
    env = os.environ.copy()
    if off_path and not (env.get("TESSDATA_PREFIX") and Path(env["TESSDATA_PREFIX"]).is_dir()):
        tessdata = Path(cmd).parent / "tessdata"
        if tessdata.is_dir():
            env["TESSDATA_PREFIX"] = str(tessdata)

    popen_extra: dict[str, Any] = {}
    if os.name == "nt":
        popen_extra["creationflags"] = getattr(subprocess, "CREATE_NO_WINDOW", _WIN_CREATE_NO_WINDOW)

    with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tmp:
        tmp_path = Path(tmp.name)
    try:
        img.save(tmp_path, format="PNG")
        proc = subprocess.run(
            [
                cmd,
                str(tmp_path),
                "stdout",
                "--psm",
                "11",
                "-c",
                f"tessedit_char_whitelist={OCR_WHITELIST_CHARS}",
                "tsv",
            ],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            env=env,
            timeout=60,
            check=False,
            **popen_extra,
        )
    finally:
        try:
            tmp_path.unlink(missing_ok=True)
        except OSError:
            pass

    if proc.returncode != 0:
        return {"text": [], "left": [], "top": [], "width": [], "height": []}
    return _parse_tesseract_tsv(proc.stdout)


def get_ocr_status() -> dict[str, object]:
    """Return diagnostic status of the available OCR engine (RapidOCR preferred over Tesseract)."""
    import sys

    if _is_rapidocr_available():
        backend = _detect_rapidocr_backend()
        label = "RapidOCR (PP-OCRv6)" if backend == "rapidocr_v3" else "RapidOCR (PP-OCRv4)"
        return {
            "available": True,
            "engine": "rapidocr",
            "path": f"{backend} ({label})",
            "reason": f"{label} 已就緒",
        }
    cmd, _ = _find_tesseract_bin()
    if cmd:
        reason = (
            "Tesseract 備援中（目前為 Python 3.15，建議用 Python 3.12–3.14 建立 .venv 以啟用 RapidOCR）"
            if sys.version_info >= (3, 15)
            else "已就緒"
        )
        return {
            "available": True,
            "engine": "tesseract",
            "path": cmd,
            "reason": reason,
        }
    return {
        "available": False,
        "engine": "none",
        "reason": "尚未安裝 RapidOCR（rapidocr + onnxruntime，支援 Python 3.11–3.14）或 Tesseract OCR 程式",
    }


# ── Token Normalization & Matching ───────────────────────────────────────────


def _fix_ocr_digits(digits: str) -> str:
    return (
        digits.replace("O", "0")
        .replace("Q", "0")
        .replace("D", "0")
        .replace("I", "1")
        .replace("L", "1")
        .replace("S", "5")
        .replace("B", "8")
    )


def _normalize_ocr_tree_token(raw: str) -> str:
    """Fix common OCR confusions, wall-line-occluded 'T', missing hyphens, and leader-line stubs on CAD tree IDs.

    Examples:
    - 'STA-0006'    -> 'STA-T0006'  ('T' covered by building/boundary line)
    - 'STA|0006'    -> 'STA-T0006'  (wall line read as pipe/space)
    - 'T0O07'       -> 'T0007'
    - 'CO-10023'    -> 'CO-T0023'
    - 'HAHQT034'    -> 'HAHQ-T034'  (missing hyphen)
    - 'C-CO-T0025'  -> 'CO-T0025'   (leader-line stub on left)
    - 'HAHQ-T031-'  -> 'HAHQ-T031'  (leader-line stub on right)
    """
    cleaned = re.sub(r"[\s_|:\\.,;~]+", "-", (raw or "").strip().upper())
    s = re.sub(r"[^A-Z0-9/\-]", "", cleaned)
    s = re.sub(r"-{2,}", "-", s).strip("-")
    if not s:
        return ""

    # Collapse hyphen between T/A and tree digits (e.g. 'T-0201' -> 'T0201', 'KNM-T-0201' -> 'KNM-T0201')
    s = re.sub(r"(^|-)([TA])-(\d{2,5})$", r"\1\2\3", s)

    # Strip spurious 1-char leader-line stub before an estate prefix (e.g. 'C-CO-T0025' -> 'CO-T0025', 'C-STA-0006' -> 'STA-0006')
    if s.count("-") >= 2:
        parts = [p for p in s.split("-") if p]
        if (
            len(parts) >= 3
            and len(parts[-2]) >= 2
            and re.match(r"^(?:[TA1IL7/][0-9OILSBQD]{2,5}|[0-9OILSBQD]{3,5})[A-Z]?$", parts[-1])
        ):
            s = f"{parts[-2]}-{parts[-1]}"

    # 1. Hyphenated form: PREFIX-T0023 (tolerates T misread as 1/I/L/7// due to crossing CAD line)
    m = re.match(r"^([A-Z0-9/]{1,7}-)([TA1IL7/])([0-9OILSBQD]{2,5})[A-Z]?$", s)
    if m:
        prefix, letter, digits = m.groups()
        if letter in ("L", "7", "/") and len(digits) >= 3:
            letter = "T"
        elif letter in ("1", "I") and (
            len(digits) >= 4 or (len(digits) == 3 and digits[0] in ("0", "O", "Q", "D"))
        ):
            letter = "T"
        if letter in ("T", "A"):
            return f"{prefix}{letter}{_fix_ocr_digits(digits)}"

    # 2. Wall-line occluded 'T' with hyphen: STA-0006 -> STA-T0006, KNM-0201 -> KNM-T0201, H/PMG-0007 -> H/PMG-T0007
    m_occ = re.match(r"^([A-Z][A-Z0-9/]{1,6})-([0-9OILSBQD]{3,5})[A-Z]?$", s)
    if m_occ:
        prefix, digits = m_occ.groups()
        return f"{prefix}-T{_fix_ocr_digits(digits)}"

    # 3. Missing-hyphen form from deep OCR: HAHQT034 -> HAHQ-T034, STA0006 -> STA-T0006
    if "-" not in s:
        m_nh = re.match(r"^([A-Z][A-Z0-9/]{1,6})(T)([0-9OILSBQD]{3,5})[A-Z]?$", s)
        if m_nh:
            prefix, letter, digits = m_nh.groups()
            return f"{prefix}-{letter}{_fix_ocr_digits(digits)}"
        m_nh_occ = re.match(r"^([A-Z]{2,5})(0[0-9OILSBQD]{2,4})$", s)
        if m_nh_occ:
            prefix, digits = m_nh_occ.groups()
            return f"{prefix}-T{_fix_ocr_digits(digits)}"

    # 4. Prefixless form: T0061, T0O07, TQ144
    m2 = re.match(r"^([TA])([0-9OILSBQD]{2,5})$", s)
    if m2:
        letter, digits = m2.groups()
        return f"{letter}{_fix_ocr_digits(digits)}"

    return s


def _ocr_cache_path(pdf_path: Path, page_index: int, engine_tag: str = "v3") -> Path:
    cache_dir = _OCR_CACHE_DIR or (Path(tempfile.gettempdir()) / "form3_ocr_cache")
    cache_dir.mkdir(parents=True, exist_ok=True)
    try:
        st = pdf_path.stat()
        sig = f"{pdf_path.resolve()}|{st.st_size}|{int(st.st_mtime)}|{page_index}|{engine_tag}"
    except OSError:
        sig = f"{pdf_path}|{page_index}|{engine_tag}"
    h = hashlib.sha1(sig.encode("utf-8", errors="ignore")).hexdigest()[:16]
    return cache_dir / f"ocr_{h}.json"


# ── CAD OCG Layer Isolation & Image Preprocessing ────────────────────────────


def _find_tree_label_ocg_indices(doc: pymupdf.Document) -> list[int]:
    """Identify AutoCAD OCG UI layer numbers dedicated to Tree ID text labels."""
    try:
        ui_configs = doc.layer_ui_configs()
    except Exception:
        return []
    if not ui_configs or len(ui_configs) < 2:
        return []

    matched: list[int] = []
    for item in ui_configs:
        text = (item.get("text") or "").strip()
        if not text:
            continue
        low = text.lower()
        if any(ex in low for ex in OCG_EXCLUDE_KEYWORDS):
            continue
        has_tree = "tree" in low or "樹" in low
        has_label = any(kw in low for kw in OCG_TREE_TEXT_KEYWORDS)
        if has_tree and has_label:
            matched.append(int(item["number"]))
    return matched


@contextlib.contextmanager
def _isolate_ocg_layers(doc: pymupdf.Document, keep_ui_numbers: list[int]) -> Iterator[bool]:
    """Temporarily turn ON only keep_ui_numbers OCG layers, restoring all layers on exit."""
    if not keep_ui_numbers:
        yield False
        return
    try:
        ui_configs = doc.layer_ui_configs()
    except Exception:
        yield False
        return
    if not ui_configs:
        yield False
        return

    original_states = [(int(item["number"]), 0 if item.get("on", 1) else 2) for item in ui_configs]
    keep_set = set(keep_ui_numbers)
    try:
        for num, _ in original_states:
            doc.set_layer_ui_config(num, 0 if num in keep_set else 2)
        yield True
    finally:
        for num, orig_action in original_states:
            try:
                doc.set_layer_ui_config(num, orig_action)
            except Exception:
                pass


def _clean_cad_tile_image(pix: pymupdf.Pixmap, *, mode: str = "cad_dark") -> Image.Image:
    """Preprocess a rendered CAD map tile for Tesseract OCR using fast C-level Pillow ops.

    - 'cad_dark': strips RGB(128,128,128) CAD base walls, bright green tree icons, and
      red/green boundary lines, leaving pure-black text on pure white background.
    - 'autocontrast': fallback grayscale autocontrast for colored/low-contrast scanned maps.
    """
    if pix.n == 3:
        img_rgb = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    else:
        img_rgb = Image.open(io.BytesIO(pix.tobytes("png"))).convert("RGB")

    if mode != "cad_dark":
        return ImageOps.autocontrast(img_rgb.convert("L"))

    # Base-map CAD walls are typically RGB(128,128,128); keep < 95 so pure-black text survives cleanly
    dark_thresh = 95
    chroma_max = 40
    r, g, b = img_rgb.split()
    mx = ImageChops.lighter(ImageChops.lighter(r, g), b)
    mn = ImageChops.darker(ImageChops.darker(r, g), b)
    chroma = ImageChops.subtract(mx, mn)
    mask_dark = mx.point(lambda v: 255 if v < dark_thresh else 0)
    mask_neutral = chroma.point(lambda v: 255 if v < chroma_max else 0)
    keep = ImageChops.darker(mask_dark, mask_neutral)
    gray = img_rgb.convert("L").point(
        lambda v: 0 if v < 55 else (255 if v >= dark_thresh else int((v - 55) * 255 // (dark_thresh - 55)))
    )
    white = Image.new("L", img_rgb.size, 255)
    return Image.composite(gray, white, keep)


# ── Tiled OCR Passes (RapidOCR Primary + Tesseract Fallback) ─────────────────


def _merge_dedup_labels(
    existing: list[tuple[str, pymupdf.Rect]],
    incoming: list[tuple[str, pymupdf.Rect]],
) -> list[tuple[str, pymupdf.Rect]]:
    """Merge label lists while deduplicating identical tokens within 12pt."""
    merged = list(existing)
    seen: list[tuple[str, float, float]] = [
        (t, (r.x0 + r.x1) / 2.0, (r.y0 + r.y1) / 2.0) for t, r in merged
    ]
    for txt, rect in incoming:
        cx = (rect.x0 + rect.x1) / 2.0
        cy = (rect.y0 + rect.y1) / 2.0
        dup = False
        for stxt, scx, scy in seen:
            if stxt == txt and abs(cx - scx) < 12.0 and abs(cy - scy) < 12.0:
                dup = True
                break
        if not dup:
            seen.append((txt, cx, cy))
            merged.append((txt, rect))
    return merged


def _ordered_tile_coords(rows: int, cols: int) -> list[tuple[int, int]]:
    """Order regional tiles from central Main Map outward, scanning rightmost Title-Block/Key-Plan strip last."""
    is_landscape = cols >= rows
    center_r = (rows - 1) / 2.0
    center_c = (cols - 2) / 2.0 if (is_landscape and cols >= 4) else (cols - 1) / 2.0
    coords = [(r, c) for r in range(rows) for c in range(cols)]
    coords.sort(
        key=lambda rc: (
            1 if (is_landscape and cols >= 4 and rc[1] == cols - 1) else 0,
            round(abs(rc[0] - center_r) + abs(rc[1] - center_c) * 0.85, 4),
            rc[0],
            rc[1],
        )
    )
    return coords


def _all_targets_found_on_main_map(
    targets: list[str] | None,
    labels: list[tuple[str, pymupdf.Rect]],
) -> bool:
    """Return True when all non-empty targets match main-map-sized labels (ignoring tiny Key Plan inset boxes)."""
    if not targets or not labels:
        return False
    main_labels = [(t, r) for t, r in labels if max(r.width, r.height) >= 9.5]
    if not main_labels:
        return False
    return all(_match_tree_in_labels(tid, main_labels, allow_fuzzy_prefix=True) is not None for tid in targets)


def _extract_region_labels_from_rapidocr(
    res: list[tuple[Any, str, float]],
    clip: pymupdf.Rect,
    scale: float,
) -> list[tuple[str, pymupdf.Rect]]:
    """Convert raw RapidOCR tile detections into PDF-space tree labels, rejoining fragments split by CAD lines.

    When a thick black building outline or road kerb cuts vertically/diagonally across a Tree ID (e.g.
    `STA-T0195` split into `'STA-T01'` + `'195'`, or `KNM-T0201` split into `'KNM-'` + `'0201'`), this
    rejoins horizontally adjacent/overlapping fragments on the same baseline and suppresses the truncated
    left half so `'STA-T01'` cannot masquerade as a false `STA-T0001`.
    """
    parsed: list[dict[str, Any]] = []
    for box, raw_txt, score in res:
        sc = float(score) if score is not None else 1.0
        if sc < 0.38:
            continue
        txt = str(raw_txt or "").strip()
        if not txt:
            continue
        xs = [float(pt[0]) for pt in box]
        ys = [float(pt[1]) for pt in box]
        if not xs or not ys:
            continue
        x0, x1 = min(xs), max(xs)
        y0, y1 = min(ys), max(ys)
        if x1 <= x0 or y1 <= y0:
            continue
        parsed.append(
            {
                "txt": txt,
                "x0": x0,
                "y0": y0,
                "x1": x1,
                "y1": y1,
                "cx": (x0 + x1) / 2.0,
                "cy": (y0 + y1) / 2.0,
                "h": y1 - y0,
            }
        )

    suppressed_indices: set[int] = set()
    joined_items: list[tuple[str, pymupdf.Rect]] = []

    # Check horizontal pairs on the same text baseline that were split by a crossing CAD wall/road line
    short_idxs = [
        idx
        for idx, it in enumerate(parsed)
        if len(it["txt"]) <= 12 and re.search(r"[A-Za-z0-9]", it["txt"])
    ]
    for i in short_idxs:
        a = parsed[i]
        for j in short_idxs:
            if i == j:
                continue
            b = parsed[j]
            if a["cx"] >= b["cx"]:
                continue
            max_h = max(a["h"], b["h"], 1.0)
            min_h = min(a["h"], b["h"])
            if min_h / max_h < 0.45:
                continue
            if abs(a["cy"] - b["cy"]) > 0.55 * max_h:
                continue
            gap = b["x0"] - a["x1"]
            if gap < -0.65 * max_h or gap > 1.15 * max_h:
                continue

            left = a["txt"].strip()
            right = b["txt"].strip()
            # Never glue two separate already-complete prefixed Tree IDs sitting side by side (e.g. STA-T0002 + STA-T0004)
            right_norm = _normalize_ocr_tree_token(right)
            if "-" in right_norm and _is_likely_tree_label(right_norm):
                continue

            cands: list[str] = [f"{left}{right}"]
            # Overlap-deduplicated join when detection boxes slightly overlap across the shared character
            # (e.g. 'STA-T01' [x1=95] + '195' [x0=87] -> 'STA-T0195')
            if gap < 0.15 * max_h:
                if len(left) >= 1 and len(right) >= 2 and left[-1].upper() == right[0].upper():
                    cands.insert(0, f"{left}{right[1:]}")
                if len(left) >= 2 and len(right) >= 3 and left[-2:].upper() == right[:2].upper():
                    cands.insert(0, f"{left}{right[2:]}")
            if re.match(r"^[A-Za-z/]{2,6}$", left) and re.match(r"^[TtAa0-9]", right):
                cands.append(f"{left}-{right}")

            ux0 = clip.x0 + min(a["x0"], b["x0"]) / scale
            uy0 = clip.y0 + min(a["y0"], b["y0"]) / scale
            ux1 = clip.x0 + max(a["x1"], b["x1"]) / scale
            uy1 = clip.y0 + max(a["y1"], b["y1"]) / scale
            urect = pymupdf.Rect(ux0, uy0, ux1, uy1)

            matched_valid = False
            seen_cands: set[str] = set()
            for raw_cand in cands:
                if len(raw_cand) > 13:
                    continue
                norm_c = _normalize_ocr_tree_token(raw_cand)
                if norm_c and norm_c not in seen_cands and _is_likely_tree_label(norm_c):
                    seen_cands.add(norm_c)
                    joined_items.append((norm_c, urect))
                    matched_valid = True

            # If right fragment is a pure-digit continuation (e.g. '195' right after 'STA-T01'),
            # suppress the truncated left fragment 'STA-T01' so it never misfires as 'STA-T0001'.
            if matched_valid and re.match(r"^[0-9OILSBQD]{1,4}$", right.upper()):
                suppressed_indices.add(i)

    region_items: list[tuple[str, pymupdf.Rect]] = []
    for idx, it in enumerate(parsed):
        if idx in suppressed_indices:
            continue
        norm_txt = _normalize_ocr_tree_token(it["txt"])
        if not SUFFIX_RE.search(norm_txt):
            continue
        px0 = clip.x0 + it["x0"] / scale
        py0 = clip.y0 + it["y0"] / scale
        px1 = clip.x0 + it["x1"] / scale
        py1 = clip.y0 + it["y1"] / scale
        region_items.append((norm_txt, pymupdf.Rect(px0, py0, px1, py1)))

    region_items.extend(joined_items)
    return region_items


def _run_rapidocr_tiled_pass(
    page: pymupdf.Page,
    engine: Any,
    *,
    target_long_edge: float = 5200.0,
    cols_land: int = 4,
    rows_land: int = 3,
    overlap: float = 0.10,
    tile_progress_cb: Callable[[int, int], None] | None = None,
    tiles_out: dict[str, list[tuple[str, pymupdf.Rect]]] | None = None,
    stop_targets: list[str] | None = None,
) -> list[tuple[str, pymupdf.Rect]]:
    """Run regional high-resolution RapidOCR across a CAD map page (4x3 = 12 regions, main-map center first).

    Supports incremental per-region caching (`tiles_out`) and region-level early stopping (`stop_targets`)
    so pages stop scanning the moment all remaining target Tree IDs are located.
    """
    if np is None:
        return []
    prect = page.rect
    scale = min(max(target_long_edge / max(prect.width, prect.height, 1.0), 3.6), 7.0)
    cols = cols_land if prect.width >= prect.height else rows_land
    rows = rows_land if prect.width >= prect.height else cols_land
    total_tiles = rows * cols
    tile_order = _ordered_tile_coords(rows, cols)

    tile_w = prect.width / cols
    tile_h = prect.height / rows

    found: list[tuple[str, pymupdf.Rect]] = []
    seen_boxes: list[tuple[str, float, float]] = []

    def _absorb(items: list[tuple[str, pymupdf.Rect]]) -> None:
        for norm_txt, rect in items:
            cx = (rect.x0 + rect.x1) / 2.0
            cy = (rect.y0 + rect.y1) / 2.0
            dup = False
            for stxt, scx, scy in seen_boxes:
                if stxt == norm_txt and abs(cx - scx) < 12.0 and abs(cy - scy) < 12.0:
                    dup = True
                    break
            if not dup:
                seen_boxes.append((norm_txt, cx, cy))
                found.append((norm_txt, rect))

    # Seed with any regions already cached from earlier runs on this PDF
    if tiles_out:
        for r_i, c_i in tile_order:
            cached_region = tiles_out.get(f"{r_i}_{c_i}")
            if cached_region:
                _absorb(cached_region)
        if _all_targets_found_on_main_map(stop_targets, found) or len(tiles_out) >= total_tiles:
            return found

    visited_count = len(tiles_out) if tiles_out is not None else 0

    for r_i, c_i in tile_order:
        tkey = f"{r_i}_{c_i}"
        if tiles_out is not None and tkey in tiles_out:
            continue

        visited_count += 1
        if tile_progress_cb is not None:
            try:
                tile_progress_cb(visited_count, total_tiles)
            except Exception:
                pass

        x0 = max(prect.x0, prect.x0 + c_i * tile_w - tile_w * overlap)
        y0 = max(prect.y0, prect.y0 + r_i * tile_h - tile_h * overlap)
        x1 = min(prect.x1, prect.x0 + (c_i + 1) * tile_w + tile_w * overlap)
        y1 = min(prect.y1, prect.y0 + (r_i + 1) * tile_h + tile_h * overlap)
        clip = pymupdf.Rect(x0, y0, x1, y1)

        pix = page.get_pixmap(clip=clip, matrix=pymupdf.Matrix(scale, scale), annots=False, alpha=False)
        arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)

        # Fast blank-region skip (<1ms when OCG tree-number layer is isolated)
        if int(np.count_nonzero(arr < 235)) < 40:
            if tiles_out is not None:
                tiles_out[tkey] = []
            continue

        try:
            res = _invoke_rapidocr(engine, arr)
        except Exception:
            continue
        if not res:
            if tiles_out is not None:
                tiles_out[tkey] = []
            continue

        region_items = _extract_region_labels_from_rapidocr(res, clip, scale)

        if tiles_out is not None:
            tiles_out[tkey] = region_items
        _absorb(region_items)

        # Region-level early stop: stop scanning remaining regions once all target trees are located!
        if _all_targets_found_on_main_map(stop_targets, found):
            break

    return found


def _run_tiled_ocr_pass(
    page: pymupdf.Page,
    cmd: str,
    off_path: bool,
    *,
    mode: str,
    tile_progress_cb: Callable[[int, int], None] | None = None,
    stop_targets: list[str] | None = None,
) -> list[tuple[str, pymupdf.Rect]]:
    """Tesseract CLI regional OCR fallback pass (main-map center first, with region-level early stop)."""
    prect = page.rect
    # Render at high resolution so tiny CAD tree labels (~6-9pt) become ~25-40px tall
    scale = min(max(4800.0 / max(prect.width, prect.height, 1.0), 3.0), 5.0)
    cols = 4 if prect.width >= prect.height else 3
    rows = 3 if prect.width >= prect.height else 4
    total_tiles = rows * cols
    tile_order = _ordered_tile_coords(rows, cols)
    overlap = 0.10

    tile_w = prect.width / cols
    tile_h = prect.height / rows

    found: list[tuple[str, pymupdf.Rect]] = []
    seen_boxes: list[tuple[str, float, float]] = []
    tile_idx = 0

    for r_i, c_i in tile_order:
        tile_idx += 1
        if tile_progress_cb is not None:
            try:
                tile_progress_cb(tile_idx, total_tiles)
            except Exception:
                pass

        x0 = max(prect.x0, prect.x0 + c_i * tile_w - tile_w * overlap)
        y0 = max(prect.y0, prect.y0 + r_i * tile_h - tile_h * overlap)
        x1 = min(prect.x1, prect.x0 + (c_i + 1) * tile_w + tile_w * overlap)
        y1 = min(prect.y1, prect.y0 + (r_i + 1) * tile_h + tile_h * overlap)
        clip = pymupdf.Rect(x0, y0, x1, y1)

        pix = page.get_pixmap(clip=clip, matrix=pymupdf.Matrix(scale, scale), annots=False, alpha=False)
        img = _clean_cad_tile_image(pix, mode=mode)

        try:
            data = _run_tesseract_tsv(img, cmd, off_path)
        except Exception:
            continue

        n = len(data.get("text", []))
        for i in range(n):
            raw_txt = (data["text"][i] or "").strip()
            if not raw_txt:
                continue
            norm_txt = _normalize_ocr_tree_token(raw_txt)
            if not SUFFIX_RE.search(norm_txt):
                continue
            left = float(data["left"][i])
            top = float(data["top"][i])
            w = float(data["width"][i])
            h = float(data["height"][i])
            if w <= 0 or h <= 0:
                continue

            # Map tile pixel coords back to PDF page points
            px0 = clip.x0 + left / scale
            py0 = clip.y0 + top / scale
            px1 = clip.x0 + (left + w) / scale
            py1 = clip.y0 + (top + h) / scale
            cx = (px0 + px1) / 2.0
            cy = (py0 + py1) / 2.0

            # Deduplicate detections in overlapping tile margins
            dup = False
            for stxt, scx, scy in seen_boxes:
                if stxt == norm_txt and abs(cx - scx) < 12.0 and abs(cy - scy) < 12.0:
                    dup = True
                    break
            if not dup:
                seen_boxes.append((norm_txt, cx, cy))
                found.append((norm_txt, pymupdf.Rect(px0, py0, px1, py1)))

        if _all_targets_found_on_main_map(stop_targets, found):
            break
    return found


def _extract_page_labels_ocr(
    pdf_path: Path,
    page: pymupdf.Page,
    page_index: int,
    *,
    target_tree_ids: list[str] | None = None,
    tile_progress_cb: Callable[[int, int], None] | None = None,
) -> list[tuple[str, pymupdf.Rect]]:
    """Run regional CAD-aware OCR (OCG layer isolation + RapidOCR, or Tesseract fallback).

    Uses incremental per-region disk caching + main-map-first region ordering + mid-page early stop:
    as soon as the requested `target_tree_ids` are located in the first few regions, remaining regions
    are skipped immediately, and any future query for other regions resumes seamlessly from the cache.
    """
    use_rapid = _is_rapidocr_available()
    engine_tag = "v5_rapid" if use_rapid else "v5_tess"
    cache_file = _ocr_cache_path(pdf_path, page_index, engine_tag=engine_tag)

    cached_mode = ""
    cached_tiles: dict[str, list[tuple[str, pymupdf.Rect]]] = {}

    if cache_file.is_file():
        try:
            cached = json.loads(cache_file.read_text(encoding="utf-8"))
            if isinstance(cached, list) and len(cached) > 0:
                return [(item["t"], pymupdf.Rect(*item["r"])) for item in cached]
            if isinstance(cached, dict):
                if isinstance(cached.get("tiles"), dict) and cached["tiles"]:
                    cached_mode = str(cached.get("mode") or "")
                    total_expected = int(cached.get("total_tiles") or 12)
                    is_complete = bool(cached.get("complete")) or len(cached["tiles"]) >= total_expected
                    cached_labels: list[tuple[str, pymupdf.Rect]] = []
                    for k, raw_list in cached["tiles"].items():
                        if isinstance(raw_list, list):
                            tlist = [(it["t"], pymupdf.Rect(*it["r"])) for it in raw_list]
                            cached_tiles[str(k)] = tlist
                            cached_labels = _merge_dedup_labels(cached_labels, tlist)
                    if cached_labels and (
                        is_complete or _all_targets_found_on_main_map(target_tree_ids, cached_labels)
                    ):
                        return cached_labels
                elif isinstance(cached.get("items"), list) and len(cached["items"]) > 0:
                    return [(item["t"], pymupdf.Rect(*item["r"])) for item in cached["items"]]
        except Exception:
            cached_mode = ""
            cached_tiles = {}

    doc = page.parent
    ocg_keep = _find_tree_label_ocg_indices(doc) if doc is not None else []
    found: list[tuple[str, pymupdf.Rect]] = []
    active_mode = ""
    active_tiles: dict[str, list[tuple[str, pymupdf.Rect]]] = {}
    total_tiles = 12

    if use_rapid:
        engine = _get_rapidocr()
        if engine is None:
            return []

        # Pass 1 (Fastest & cleanest): If CAD PDF has dedicated Tree Number / Tree Text OCG layer(s),
        # scan ONLY that isolated layer region-by-region (blank regions skip in <1ms; early-stops on match).
        if ocg_keep and doc is not None and cached_mode != "full":
            ocg_tiles = dict(cached_tiles) if cached_mode == "ocg" else {}
            with _isolate_ocg_layers(doc, ocg_keep) as isolated:
                if isolated:
                    found = _run_rapidocr_tiled_pass(
                        page,
                        engine,
                        target_long_edge=5200.0,
                        cols_land=4,
                        rows_land=3,
                        tile_progress_cb=tile_progress_cb,
                        tiles_out=ocg_tiles,
                        stop_targets=target_tree_ids,
                    )
            likely_cnt = sum(1 for t, _ in found if _is_likely_tree_label(t))
            if _all_targets_found_on_main_map(target_tree_ids, found) or likely_cnt >= 8:
                active_mode = "ocg"
                active_tiles = ocg_tiles

        # Pass 2 (Fallback ONLY if PDF had no OCG tree-number layer, or all 12 OCG regions were empty):
        if not active_mode:
            full_tiles = dict(cached_tiles) if cached_mode == "full" else {}
            full_pass = _run_rapidocr_tiled_pass(
                page,
                engine,
                target_long_edge=5200.0,
                cols_land=4,
                rows_land=3,
                tile_progress_cb=tile_progress_cb,
                tiles_out=full_tiles,
                stop_targets=target_tree_ids,
            )
            found = _merge_dedup_labels(found, full_pass)
            active_mode = "full"
            active_tiles = full_tiles
    else:
        cmd, off_path = _find_tesseract_bin()
        if cmd is None:
            return []

        if ocg_keep and doc is not None:
            with _isolate_ocg_layers(doc, ocg_keep) as isolated:
                if isolated:
                    found = _run_tiled_ocr_pass(
                        page,
                        cmd,
                        off_path,
                        mode="autocontrast",
                        tile_progress_cb=tile_progress_cb,
                        stop_targets=target_tree_ids,
                    )

        if not any(_is_likely_tree_label(t) for t, _ in found):
            dark_pass = _run_tiled_ocr_pass(
                page,
                cmd,
                off_path,
                mode="cad_dark",
                tile_progress_cb=tile_progress_cb,
                stop_targets=target_tree_ids,
            )
            found = _merge_dedup_labels(found, dark_pass)

        if not any(_is_likely_tree_label(t) for t, _ in found):
            fallback = _run_tiled_ocr_pass(
                page,
                cmd,
                off_path,
                mode="autocontrast",
                tile_progress_cb=tile_progress_cb,
                stop_targets=target_tree_ids,
            )
            if len(fallback) > len(found):
                found = fallback

    # Only cache non-empty results so transient OCR errors never poison future runs
    if found:
        try:
            if active_tiles:
                payload: Any = {
                    "mode": active_mode,
                    "total_tiles": total_tiles,
                    "complete": len(active_tiles) >= total_tiles,
                    "tiles": {
                        k: [
                            {"t": t, "r": [round(r.x0, 2), round(r.y0, 2), round(r.x1, 2), round(r.y1, 2)]}
                            for t, r in v
                        ]
                        for k, v in active_tiles.items()
                    },
                }
            else:
                payload = [{"t": t, "r": [r.x0, r.y0, r.x1, r.y1]} for t, r in found]
            cache_file.write_text(
                json.dumps(payload, ensure_ascii=False),
                encoding="utf-8",
            )
        except OSError:
            pass

    return found


def _canonical_suffix(text: str) -> tuple[str, int] | None:
    """Extract normalized (letter, number) e.g. 'HAHQ-T014' -> ('T', 14), 'C0-T0020' -> ('T', 20), 'T0061' -> ('T', 61)."""
    s = (text or "").strip().upper()
    s = re.sub(r"\s+", "", s).strip("-")
    if not s:
        return None
    tail = s.rsplit("-", 1)[-1] if "-" in s else s
    m = re.match(r"^([A-Z])0*(\d+)$", tail)
    if m:
        return (m.group(1), int(m.group(2)))
    m2 = SUFFIX_RE.search(s)
    if not m2:
        return None
    return (m2.group(1).upper(), int(m2.group(2)))


def _extract_prefix(text: str) -> str:
    s = (text or "").strip().upper().strip("-")
    if "-" in s:
        head = s.rsplit("-", 1)[0].strip()
        if "-" in head:
            head = head.rsplit("-", 1)[-1].strip()
        return head
    return ""


def _is_likely_tree_label(text: str) -> bool:
    """Return True for genuine tree ID tags (e.g. STA-T0006, H/PMG-T0007, T0061), False for title-block tokens like A1/P1."""
    s = re.sub(r"\s+", "", (text or "").strip()).strip("-")
    if not s:
        return False
    return bool(LIKELY_TREE_LABEL_RE.match(s))


@dataclass
class TreePoint:
    tree_id: str
    x_frac: float  # center X (0.0 .. 1.0) within cropped image
    y_frac: float  # center Y (0.0 .. 1.0) within cropped image
    x0_frac: float = 0.0  # left edge of Tree ID label box (0.0 .. 1.0)
    y0_frac: float = 0.0  # top edge of Tree ID label box (0.0 .. 1.0)
    x1_frac: float = 0.0  # right edge of Tree ID label box (0.0 .. 1.0)
    y1_frac: float = 0.0  # bottom edge of Tree ID label box (0.0 .. 1.0)


@dataclass
class PlanCrop:
    png_bytes: bytes
    width_px: int
    height_px: int
    source_pdf: str
    page_index: int
    tree_points: list[TreePoint] = field(default_factory=list)


@dataclass
class PlanExtractionResult:
    crops: list[PlanCrop] = field(default_factory=list)
    missing_trees: list[str] = field(default_factory=list)
    matched_trees: list[str] = field(default_factory=list)
    diagnostics: list[str] = field(default_factory=list)


NON_PLAN_FILENAME_KEYWORDS = (
    "export_report",
    "inventory",
    "form1",
    "form 1",
    "form_1",
    "formone",
    "form2",
    "form 2",
    "form_2",
    "formtwo",
    "record",
    "summary",
    "photo",
    "checklist",
)

PLAN_FILENAME_KEYWORDS = (
    "plan",
    "tsp",
    "autocad",
    "cad",
    "survey",
    "suvey",  # common typo in HAHQ_Tree Suvey Plan
    "layout",
    "map",
    "location",
    "drawing",
    "dwg",
)


def _is_non_plan_pdf_name(pdf_path: Path) -> bool:
    name_l = pdf_path.name.lower()
    if any(kw in name_l for kw in PLAN_FILENAME_KEYWORDS):
        return False
    return any(kw in name_l for kw in NON_PLAN_FILENAME_KEYWORDS)


def _is_table_report_page(page: pymupdf.Page) -> bool:
    """Detect exported Tree Inventory Record / Form 1 / Form 2 table PDFs (not CAD maps)."""
    text_l = (page.get_text("text") or "").lower()
    if "tree inventory record" in text_l:
        return True
    if "aggregated dbh" in text_l and "crown spread" in text_l:
        return True
    if "print date:" in text_l and "contract no./region name:" in text_l:
        return True
    return False


def _is_vertical_table_column(hits: dict[str, pymupdf.Rect]) -> bool:
    """Detect when matched tree IDs are stacked in a single vertical table column rather than a 2D map."""
    if len(hits) < 4:
        return False
    xs = [(r.x0 + r.x1) / 2.0 for r in hits.values()]
    ys = [(r.y0 + r.y1) / 2.0 for r in hits.values()]
    x_span = max(xs) - min(xs)
    y_span = max(ys) - min(ys)
    return x_span < 20.0 and y_span > 80.0


def _collect_vector_word_labels(page: pymupdf.Page) -> list[tuple[str, pymupdf.Rect]]:
    """Extract tree labels from selectable PDF text words, rejoining split hyphenated tokens on the same line."""
    raw_words = page.get_text("words") or []
    labels: list[tuple[str, pymupdf.Rect]] = []
    for idx, w in enumerate(raw_words):
        txt = (w[4] or "").strip()
        if not txt:
            continue
        rect = pymupdf.Rect(w[0], w[1], w[2], w[3])
        if SUFFIX_RE.search(txt):
            labels.append((txt, rect))
        # Rejoin split tokens like 'STA-' + 'T0006' or 'H/PMG' + '-T0007'
        if idx + 1 < len(raw_words):
            nxt = raw_words[idx + 1]
            nxt_txt = (nxt[4] or "").strip()
            same_line = len(w) >= 7 and len(nxt) >= 7 and w[5] == nxt[5] and w[6] == nxt[6]
            if same_line and nxt_txt and (txt.endswith("-") or nxt_txt.startswith("-")):
                joined = f"{txt}{nxt_txt}"
                if SUFFIX_RE.search(joined):
                    labels.append((joined, rect | pymupdf.Rect(nxt[0], nxt[1], nxt[2], nxt[3])))
    return labels


def _extract_page_labels_with_meta(
    pdf_path: Path,
    page: pymupdf.Page,
    page_index: int,
    target_tree_ids: list[str] | None = None,
    *,
    allow_ocr: bool = True,
    tile_progress_cb: Callable[[int, int], None] | None = None,
) -> tuple[list[tuple[str, pymupdf.Rect]], bool, bool, dict[str, int | bool]]:
    """Extract (label_text, rect) from AutoCAD SHX annotations, vector words, or OCR fallback.

    Returns (labels, has_shx_annots, used_ocr, stats).
    When allow_ocr=False, performs only the instant (<0.05s) SHX + vector text check
    and sets stats['needs_ocr']=True if the page lacks dense native tree labels.
    """
    targets = target_tree_ids or []

    # 1. AutoCAD SHX annotations (gold standard for CAD Tree Survey Plans)
    shx_labels: list[tuple[str, pymupdf.Rect]] = []
    for annot in page.annots() or []:
        content = (annot.info.get("content") or "").strip()
        if content and SUFFIX_RE.search(content):
            shx_labels.append((content, pymupdf.Rect(annot.rect)))
    shx_likely = sum(1 for t, _ in shx_labels if _is_likely_tree_label(t))
    shx_all_hit = bool(targets) and all(_match_tree_in_labels(tid, shx_labels) is not None for tid in targets)
    if shx_all_hit or shx_likely >= 20:
        return (
            shx_labels,
            True,
            False,
            {"shx": len(shx_labels), "text": 0, "ocr": 0, "ocr_ran": False, "needs_ocr": False},
        )

    # 2. Regular PDF text words (if CAD map uses TrueType text instead of SHX)
    text_labels = _collect_vector_word_labels(page)
    text_likely = sum(1 for t, _ in text_labels if _is_likely_tree_label(t))
    text_all_hit = bool(targets) and all(_match_tree_in_labels(tid, text_labels) is not None for tid in targets)
    if text_all_hit or text_likely >= 20:
        return (
            text_labels,
            False,
            False,
            {"shx": len(shx_labels), "text": len(text_labels), "ocr": 0, "ocr_ran": False, "needs_ocr": False},
        )

    if not allow_ocr:
        return (
            shx_labels + text_labels,
            False,
            False,
            {"shx": len(shx_labels), "text": len(text_labels), "ocr": 0, "ocr_ran": False, "needs_ocr": True},
        )

    # 3. Fast single-pass CAD-aware OCR fallback (OCG isolation + RapidOCR / Tesseract fallback)
    try:
        ocr_labels = _extract_page_labels_ocr(
            pdf_path,
            page,
            page_index,
            target_tree_ids=targets,
            tile_progress_cb=tile_progress_cb,
        )
    except TypeError:
        # Compatibility for monkeypatched 3-arg stubs in tests
        ocr_labels = _extract_page_labels_ocr(pdf_path, page, page_index)
    combined = shx_labels + text_labels + ocr_labels
    return (
        combined,
        False,
        True,
        {"shx": len(shx_labels), "text": len(text_labels), "ocr": len(ocr_labels), "ocr_ran": True, "needs_ocr": False},
    )


def _extract_page_labels(
    pdf_path: Path,
    page: pymupdf.Page,
    page_index: int,
) -> tuple[list[tuple[str, pymupdf.Rect]], bool]:
    """Backwards-compatible wrapper returning (labels, has_shx_annots)."""
    labels, has_shx, _, _ = _extract_page_labels_with_meta(pdf_path, page, page_index)
    return labels, has_shx


def _norm_prefix_for_match(prefix: str) -> str:
    return (
        (prefix or "")
        .strip()
        .upper()
        .replace("/", "")
        .replace("0", "O")
        .replace("Q", "O")
        .replace("1", "I")
    )


def _is_one_char_subseq(shorter: str, longer: str) -> bool:
    """Return True if shorter (len>=2) equals longer with exactly 1 character removed (e.g. 'KM' <-> 'KNM')."""
    if len(longer) - len(shorter) != 1 or len(shorter) < 2:
        return False
    return any(longer[:i] + longer[i + 1 :] == shorter for i in range(len(longer)))


def _prefixes_compatible(target_prefix: str, label_prefix: str, *, allow_fuzzy: bool = False) -> bool:
    if not target_prefix or not label_prefix:
        return False
    tp_clean = target_prefix.strip().upper().replace("/", "")
    lp_clean = label_prefix.strip().upper().replace("/", "")
    if tp_clean == lp_clean:
        return True
    # Handle H/PMG <-> HPMG <-> PMG and H/HC <-> HHC <-> HC
    if tp_clean.startswith("H") and tp_clean[1:] == lp_clean:
        return True
    if lp_clean.startswith("H") and lp_clean[1:] == tp_clean:
        return True
    # Handle 2-vs-3 char estate code & trailing 'E' (Estate) variants on the estate's CAD drawing
    # (e.g. KM <-> KNM, KME <-> KNM, CSW <-> CSWE, ST <-> STA)
    tp_base = tp_clean[:-1] if len(tp_clean) >= 3 and tp_clean.endswith("E") else tp_clean
    lp_base = lp_clean[:-1] if len(lp_clean) >= 3 and lp_clean.endswith("E") else lp_clean
    if tp_base == lp_base:
        return True
    for a, b in ((tp_clean, lp_clean), (tp_base, lp_base)):
        if a and b and a[0] == b[0] and (_is_one_char_subseq(a, b) or _is_one_char_subseq(b, a)):
            return True
    tp_ocr = _norm_prefix_for_match(target_prefix)
    lp_ocr = _norm_prefix_for_match(label_prefix)
    if tp_ocr == lp_ocr:
        return True
    if allow_fuzzy and len(tp_ocr) >= 2 and len(lp_ocr) >= 2:
        # Never conflate North/South directional suffixes (e.g. LWN vs LWS)
        if {tp_clean[-1], lp_clean[-1]} == {"N", "S"}:
            return False
        if lp_ocr in tp_ocr or tp_ocr in lp_ocr:
            return True
        if _is_one_char_subseq(lp_ocr, tp_ocr) or _is_one_char_subseq(tp_ocr, lp_ocr):
            return True
        if len(tp_ocr) == len(lp_ocr) and sum(a != b for a, b in zip(tp_ocr, lp_ocr)) <= 1:
            return True
    return False


def _pick_largest_rect(rects: list[pymupdf.Rect]) -> pymupdf.Rect | None:
    """When a tree appears in both the Main Map and a tiny Key Plan inset, pick the larger Main Map rect."""
    if not rects:
        return None
    if len(rects) == 1:
        return rects[0]
    return max(rects, key=lambda r: max(r.width, 0.1) * max(r.height, 0.1))


def _match_tree_in_labels(
    target_tree_id: str,
    labels: list[tuple[str, pymupdf.Rect]],
    *,
    allow_fuzzy_prefix: bool = False,
) -> pymupdf.Rect | None:
    """Find best matching main-map label rect for target_tree_id on a page."""
    target_norm = target_tree_id.strip().upper()
    target_prefix = _extract_prefix(target_norm)
    target_suf = _canonical_suffix(target_norm)
    if target_suf is None:
        return None

    # Pass 1: exact string match (prefer larger rect over tiny Key Plan inset duplicate)
    exact_hits = [rect for txt, rect in labels if txt.strip().upper() == target_norm]
    if exact_hits:
        return _pick_largest_rect(exact_hits)

    # Pass 2: exact/slash-normalized prefix + canonical suffix (handles HAHQ-T014 vs HAHQ-T0014, H/PMG vs HPMG)
    if target_prefix:
        p2_hits = [
            rect
            for txt, rect in labels
            if _canonical_suffix(txt) == target_suf
            and _prefixes_compatible(target_prefix, _extract_prefix(txt), allow_fuzzy=False)
        ]
        if p2_hits:
            return _pick_largest_rect(p2_hits)

    # Pass 3: prefixless label matching canonical suffix (handles T0061 for CSWE-T0061)
    p3_hits = [
        rect
        for txt, rect in labels
        if not _extract_prefix(txt) and _canonical_suffix(txt) == target_suf
    ]
    if p3_hits:
        return _pick_largest_rect(p3_hits)

    # Pass 4 (OCR only): tolerate 1-char OCR prefix confusion (e.g. HAHO-T014 / HAQ-T014) when suffix matches uniquely
    if allow_fuzzy_prefix and target_prefix:
        fuzzy_hits = [
            rect
            for txt, rect in labels
            if _canonical_suffix(txt) == target_suf
            and _prefixes_compatible(target_prefix, _extract_prefix(txt), allow_fuzzy=True)
        ]
        if fuzzy_hits:
            # Allow multiple hits only if they represent main-map + key-plan of the same tree
            return _pick_largest_rect(fuzzy_hits)

    return None


# ── Diameter-Bounded, Label-Size-Aware Clustering & Cropping ─────────────────


def _estimate_label_height_pt(items: list[tuple[str, pymupdf.Rect]]) -> float:
    """Estimate typical label character height (in PDF points) among matched trees."""
    heights = sorted(
        min(max(r.width, 0.5), max(r.height, 0.5))
        for _, r in items
        if r.width > 0 and r.height > 0
    )
    if not heights:
        return 8.0
    return max(2.5, min(heights[len(heights) // 2], 18.0))


def _readable_span_limits(
    items: list[tuple[str, pymupdf.Rect]],
    page_rect: pymupdf.Rect,
) -> tuple[float, float, float]:
    """Compute label-anchored (max_span_w, max_span_h, max_gap_dist) so Tree IDs print large & sharp in Word.

    Crucially anchors limits to `med_h` (character height in PDF pt) rather than a `page_rect.width` floor,
    so large A1 (`2384x1684 pt`) sheets like KNM / SMG zoom in 2x tighter than A3 (`1191x842 pt`) sheets
    and keep the exact same bold readable font size across the 6.69-inch Word table column.
    """
    med_h = _estimate_label_height_pt(items)
    max_span_w = min(page_rect.width * 0.13, max(med_h * 15.5, 85.0))
    max_span_h = min(page_rect.height * 0.15, max(med_h * 12.0, 68.0))
    max_gap_dist = min(max_span_w * 0.62, max(med_h * 9.5, 56.0))
    return max_span_w, max_span_h, max_gap_dist


def _rect_center_xy(r: pymupdf.Rect) -> tuple[float, float]:
    return ((r.x0 + r.x1) / 2.0, (r.y0 + r.y1) / 2.0)


def _cluster_internal_max_nn(cluster: list[tuple[str, pymupdf.Rect]]) -> float:
    """Return the maximum nearest-neighbor distance among members of a multi-tree cluster."""
    if len(cluster) <= 1:
        return 0.0
    centers = [_rect_center_xy(r) for _, r in cluster]
    worst_nn = 0.0
    for i, (xi, yi) in enumerate(centers):
        nn = min(math.hypot(xi - xj, yi - yj) for j, (xj, yj) in enumerate(centers) if j != i)
        if nn > worst_nn:
            worst_nn = nn
    return worst_nn


def _cluster_pair_gap(
    ca: list[tuple[str, pymupdf.Rect]],
    cb: list[tuple[str, pymupdf.Rect]],
) -> float:
    """Minimum center-to-center distance between any tree in `ca` and any tree in `cb`."""
    best = float("inf")
    for _, ra in ca:
        ax, ay = _rect_center_xy(ra)
        for _, rb in cb:
            bx, by = _rect_center_xy(rb)
            d = math.hypot(ax - bx, ay - by)
            if d < best:
                best = d
    return best


def _can_merge_clusters(
    ca: list[tuple[str, pymupdf.Rect]],
    cb: list[tuple[str, pymupdf.Rect]],
    *,
    d_gap: float,
    max_span_w: float,
    max_span_h: float,
    max_gap_dist: float,
    med_h: float,
) -> bool:
    """Return True if merging `ca` and `cb` keeps the combined group compact without absorbing distant outliers."""
    if d_gap > max_gap_dist:
        return False
    merged = ca + cb
    span_w = max(r.x1 for _, r in merged) - min(r.x0 for _, r in merged)
    span_h = max(r.y1 for _, r in merged) - min(r.y0 for _, r in merged)
    if span_w > max_span_w or span_h > max_span_h:
        return False

    # Outlier protection (e.g. KNM-T0237 vs tight group KNM-T0201..T0204):
    # Do not ruin a tightly-packed cluster's zoom level just to swallow a distant outlier!
    min_outlier_floor = max(med_h * 5.0, 40.0)
    if len(ca) >= 2 and len(cb) == 1:
        if d_gap > max(_cluster_internal_max_nn(ca) * 2.35, min_outlier_floor):
            return False
    elif len(cb) >= 2 and len(ca) == 1:
        if d_gap > max(_cluster_internal_max_nn(cb) * 2.35, min_outlier_floor):
            return False
    elif len(ca) >= 2 and len(cb) >= 2:
        tighter_nn = min(_cluster_internal_max_nn(ca), _cluster_internal_max_nn(cb))
        if d_gap > max(tighter_nn * 2.2, min_outlier_floor):
            return False
    return True


def _cluster_points(
    items: list[tuple[str, pymupdf.Rect]],
    page_rect: pymupdf.Rect,
) -> list[list[tuple[str, pymupdf.Rect]]]:
    """Partition trees into natural, high-zoom regional clusters using Closest-Pair Agglomerative Clustering.

    Unlike greedy left-to-right seeding (which could steal SMG-T0017 & T0178 into Map 1 and leave adjacent
    SMG-T0016 orphaned in Map 2), bottom-up closest-pair merging binds tight local neighbors (`T0016, T0017,
    T0178`) together FIRST, isolates distant outliers (`KNM-T0237`), and polishes border assignments so every
    Location Plan zooms in as tightly as possible.
    """
    if len(items) <= 1:
        return [items] if items else []

    med_h = _estimate_label_height_pt(items)
    max_span_w, max_span_h, max_gap_dist = _readable_span_limits(items, page_rect)

    indexed = sorted(
        items,
        key=lambda kv: ((kv[1].x0 + kv[1].x1) / 2.0, (kv[1].y0 + kv[1].y1) / 2.0),
    )
    clusters: list[list[tuple[str, pymupdf.Rect]]] = [[it] for it in indexed]

    # Stage 1: Bottom-up closest-pair agglomerative merging
    while len(clusters) > 1:
        best_pair: tuple[int, int] | None = None
        best_score: tuple[float, float] = (float("inf"), float("inf"))
        n_cl = len(clusters)
        for i in range(n_cl):
            for j in range(i + 1, n_cl):
                d_gap = _cluster_pair_gap(clusters[i], clusters[j])
                if not _can_merge_clusters(
                    clusters[i],
                    clusters[j],
                    d_gap=d_gap,
                    max_span_w=max_span_w,
                    max_span_h=max_span_h,
                    max_gap_dist=max_gap_dist,
                    med_h=med_h,
                ):
                    continue
                merged = clusters[i] + clusters[j]
                diag = math.hypot(
                    max(r.x1 for _, r in merged) - min(r.x0 for _, r in merged),
                    max(r.y1 for _, r in merged) - min(r.y0 for _, r in merged),
                )
                score = (round(d_gap, 3), round(diag, 3))
                if score < best_score:
                    best_score = score
                    best_pair = (i, j)
        if best_pair is None:
            break
        bi, bj = best_pair
        clusters[bi] = clusters[bi] + clusters[bj]
        clusters.pop(bj)

    # Stage 2: Border-tree reassignment refinement (ensures border trees sit with their true closest neighbors)
    for _pass in range(8):
        moved = False
        for ci in range(len(clusters)):
            if len(clusters[ci]) < 2:
                continue
            for m_idx, item in enumerate(list(clusters[ci])):
                rest_ci = clusters[ci][:m_idx] + clusters[ci][m_idx + 1 :]
                ix, iy = _rect_center_xy(item[1])
                d_stay = min(math.hypot(ix - _rect_center_xy(r)[0], iy - _rect_center_xy(r)[1]) for _, r in rest_ci)
                best_cj = -1
                best_d_move = d_stay * 0.85
                for cj in range(len(clusters)):
                    if cj == ci:
                        continue
                    d_move = _cluster_pair_gap([item], clusters[cj])
                    if d_move < best_d_move and _can_merge_clusters(
                        [item],
                        clusters[cj],
                        d_gap=d_move,
                        max_span_w=max_span_w,
                        max_span_h=max_span_h,
                        max_gap_dist=max_gap_dist,
                        med_h=med_h,
                    ):
                        best_d_move = d_move
                        best_cj = cj
                if best_cj >= 0:
                    clusters[ci] = rest_ci
                    clusters[best_cj].append(item)
                    moved = True
                    break
            if moved:
                break
        if not moved:
            break

    clusters = [c for c in clusters if c]
    # Order clusters top-to-bottom, left-to-right
    clusters.sort(key=lambda c: (min(r.y0 for _, r in c), min(r.x0 for _, r in c)))
    return clusters


def _compute_crop_rect(
    cluster: list[tuple[str, pymupdf.Rect]],
    page_rect: pymupdf.Rect,
) -> pymupdf.Rect:
    """Compute a high-magnification regional crop rect anchored to label font size so Tree IDs stay large."""
    min_x = min(r.x0 for _, r in cluster)
    max_x = max(r.x1 for _, r in cluster)
    min_y = min(r.y0 for _, r in cluster)
    max_y = max(r.y1 for _, r in cluster)

    span_w = max_x - min_x
    span_h = max_y - min_y
    med_h = _estimate_label_height_pt(cluster)

    # Anchor minimum crop window to label character height (`med_h * 12.5`) rather than page width,
    # so large A1 maps zoom right in on the immediate building block instead of zooming out!
    min_crop_w = min(page_rect.width * 0.125, max(med_h * 12.5, 96.0))
    min_crop_h = min(page_rect.height * 0.115, max(med_h * 9.2, 70.0))

    pad_x = max(span_w * 0.18, med_h * 3.4, 20.0)
    pad_right = pad_x + max(med_h * 2.6, 14.0)
    pad_y = max(span_h * 0.20, med_h * 3.0, 16.0)

    x0 = min_x - pad_x
    x1 = max_x + pad_right
    y0 = min_y - pad_y
    y1 = max_y + pad_y

    # Enforce minimum size
    if (x1 - x0) < min_crop_w:
        cx = (x0 + x1) / 2.0
        x0 = cx - min_crop_w / 2.0
        x1 = cx + min_crop_w / 2.0
    if (y1 - y0) < min_crop_h:
        cy = (y0 + y1) / 2.0
        y0 = cy - min_crop_h / 2.0
        y1 = cy + min_crop_h / 2.0

    # Keep comfortable ~4:3 to ~2:1 landscape proportions (matching human Form 3 crops ~1.36:1 - 1.85:1)
    cur_w = x1 - x0
    cur_h = y1 - y0
    if cur_w / max(cur_h, 1.0) < 1.28:
        target_w = cur_h * 1.36
        cx = (x0 + x1) / 2.0
        x0 = cx - target_w / 2.0
        x1 = cx + target_w / 2.0
    elif cur_w / max(cur_h, 1.0) > 2.20:
        target_h = cur_w / 1.90
        cy = (y0 + y1) / 2.0
        y0 = cy - target_h / 2.0
        y1 = cy + target_h / 2.0

    # Clamp inside page bounds while preserving size where possible
    if x0 < page_rect.x0:
        shift = page_rect.x0 - x0
        x0 += shift
        x1 = min(page_rect.x1, x1 + shift)
    if x1 > page_rect.x1:
        shift = x1 - page_rect.x1
        x1 -= shift
        x0 = max(page_rect.x0, x0 - shift)
    if y0 < page_rect.y0:
        shift = page_rect.y0 - y0
        y0 += shift
        y1 = min(page_rect.y1, y1 + shift)
    if y1 > page_rect.y1:
        shift = y1 - page_rect.y1
        y1 -= shift
        y0 = max(page_rect.y0, y0 - shift)

    return pymupdf.Rect(
        max(page_rect.x0, x0),
        max(page_rect.y0, y0),
        min(page_rect.x1, x1),
        min(page_rect.y1, y1),
    )


OVERVIEW_SHEET_RE = re.compile(
    r"(?:[-_\s]A1(?:\.PDF|$)|(?:TSP|PLAN|SHEET|DWG|MAP)[-_ ]*00(?:\D|$)|[-_\s]00\.PDF$|KEY[-_ ]?PLAN|INDEX[-_ ]?PLAN)",
    re.IGNORECASE,
)
_MAX_INMEM_PDF_BYTES = 64 * 1024 * 1024  # Buffer PDFs <= 64 MB in RAM to avoid repeated SMB tile seeks


def _is_overview_pdf_name(name: str) -> bool:
    """Return True for Key Plan / Master Overview sheets (e.g. KNM_TSP00.pdf, CO-A1.pdf) so detail sheets scan first."""
    return bool(OVERVIEW_SHEET_RE.search(name or ""))


def extract_location_plans(
    pdf_paths: list[Path],
    target_tree_ids: list[str],
    target_width_px: int = 2200,
    *,
    progress_cb: Callable[[str], None] | None = None,
) -> PlanExtractionResult:
    """Locate target trees across one or more estate PDFs and render crisp PNG crops."""
    result = PlanExtractionResult()
    if not target_tree_ids:
        return result
    if not pdf_paths:
        result.missing_trees = list(target_tree_ids)
        result.diagnostics.append("TRAM 屋邨資料夾內未找到任何 PDF")
        return result

    def _emit_progress(msg: str) -> None:
        if progress_cb is not None:
            try:
                progress_cb(msg)
            except Exception:
                pass

    ocr_status = get_ocr_status()
    ocr_ready = bool(ocr_status.get("available"))
    ocr_engine_label = "RapidOCR" if ocr_status.get("engine") == "rapidocr" else "OCR"

    # Filter out obvious non-map report/inventory PDFs by filename
    candidate_pdfs: list[Path] = []
    skipped_by_name: list[str] = []
    for p in pdf_paths:
        if not p.is_file():
            continue
        if _is_non_plan_pdf_name(p):
            skipped_by_name.append(p.name)
            continue
        candidate_pdfs.append(p)

    if skipped_by_name:
        result.diagnostics.append(f"依檔名略過非圖則：{', '.join(skipped_by_name[:4])}")
    if not candidate_pdfs:
        result.missing_trees = list(target_tree_ids)
        result.diagnostics.append("無可掃描之圖則 PDF")
        return result

    # Preserve parent directory priority order (e.g. TRAM 2024 before TRAM 2023),
    # prefer filenames containing plan/CAD keywords, and prefer detail sheets (TSP01/02) over overview (TSP00/A1).
    dir_order: dict[str, int] = {}
    for p in candidate_pdfs:
        pkey = str(p.parent)
        if pkey not in dir_order:
            dir_order[pkey] = len(dir_order)

    def _pdf_priority(p: Path) -> tuple[int, int, int, str]:
        name_l = p.name.lower()
        name_u = p.name.upper()
        not_named_plan = 0 if any(kw in name_l for kw in PLAN_FILENAME_KEYWORDS) else 1
        is_overview = 1 if _is_overview_pdf_name(p.name) else 0
        return (dir_order.get(str(p.parent), 999), not_named_plan, is_overview, name_u)

    sorted_pdfs = sorted(candidate_pdfs, key=_pdf_priority)

    # Read each PDF into RAM once (<= 64 MB) so SMB network shares do not suffer tile-by-tile random seeks
    pdf_bytes_cache: dict[Path, bytes] = {}

    def _open_pdf_fast(pdf_path: Path) -> pymupdf.Document:
        raw = pdf_bytes_cache.get(pdf_path)
        if raw is None:
            try:
                if pdf_path.stat().st_size <= _MAX_INMEM_PDF_BYTES:
                    raw = pdf_path.read_bytes()
                    pdf_bytes_cache[pdf_path] = raw
            except OSError:
                raw = None
        if raw is not None:
            return pymupdf.open(stream=raw, filetype="pdf")
        return pymupdf.open(pdf_path)

    pdf_meta: dict[Path, dict[str, Any]] = {
        p: {
            "open_error": None,
            "page_count": 0,
            "table_pages": 0,
            "shx": 0,
            "text": 0,
            "ocr": 0,
            "ocr_ran": False,
            "ocr_skipped_early": False,
            "matched": 0,
            "sample_tokens": [],
        }
        for p in sorted_pdfs
    }

    def _record_samples(meta: dict[str, Any], labels: list[tuple[str, pymupdf.Rect]]) -> None:
        existing: list[str] = meta["sample_tokens"]
        if len(existing) >= 4:
            return
        for txt, _ in labels:
            clean = txt.strip()
            if _is_likely_tree_label(clean) and clean not in existing:
                existing.append(clean)
                if len(existing) >= 4:
                    break

    # Keyed by (pdf_path, page_idx) -> (page_rect, {tree_id: rect}, has_shx)
    page_hits_map: dict[tuple[Path, int], tuple[pymupdf.Rect, dict[str, pymupdf.Rect], bool]] = {}
    remaining_to_find: set[str] = set(target_tree_ids)
    ocr_queue: list[tuple[Path, int]] = []

    # ── Phase 1: Instant (<0.05s) SHX & Vector Text Check Across All Candidate PDFs ──
    _emit_progress(f"正在快速檢查 {len(sorted_pdfs)} 份圖則的內嵌樹號標註…")
    for pdf_path in sorted_pdfs:
        meta = pdf_meta[pdf_path]
        try:
            doc = _open_pdf_fast(pdf_path)
        except Exception as exc:
            meta["open_error"] = str(exc)
            continue
        try:
            meta["page_count"] = len(doc)
            for pno, page in enumerate(doc):
                if _is_table_report_page(page):
                    meta["table_pages"] += 1
                    continue
                labels, has_shx, _, stats = _extract_page_labels_with_meta(
                    pdf_path,
                    page,
                    pno,
                    target_tree_ids=target_tree_ids,
                    allow_ocr=False,
                )
                meta["shx"] += int(stats.get("shx", 0))
                meta["text"] += int(stats.get("text", 0))

                if labels:
                    hits: dict[str, pymupdf.Rect] = {}
                    for tid in target_tree_ids:
                        rect = _match_tree_in_labels(tid, labels, allow_fuzzy_prefix=False)
                        if rect is not None:
                            hits[tid] = rect
                    if hits:
                        if not has_shx and _is_vertical_table_column(hits):
                            meta["table_pages"] += 1
                            continue
                        meta["matched"] += len(hits)
                        page_hits_map[(pdf_path, pno)] = (pymupdf.Rect(page.rect), hits, has_shx)
                        remaining_to_find -= set(hits.keys())
                    else:
                        _record_samples(meta, labels)

                if stats.get("needs_ocr"):
                    ocr_queue.append((pdf_path, pno))
        finally:
            doc.close()

    # ── Phase 2: On-Demand CAD OCG + RapidOCR / Tesseract Pass (With Early Stop) ──
    for pdf_path, pno in ocr_queue:
        meta = pdf_meta[pdf_path]
        if not remaining_to_find:
            meta["ocr_skipped_early"] = True
            continue
        try:
            doc = _open_pdf_fast(pdf_path)
        except Exception as exc:
            meta["open_error"] = str(exc)
            continue
        try:
            page = doc[pno]
            _emit_progress(
                f"正在掃描圖則 {pdf_path.name}（第 {pno + 1} 頁，尚餘 {len(remaining_to_find)} 棵樹待定位）…"
            )

            def _on_tile(ti: int, tt: int, _fname: str = pdf_path.name, _pno: int = pno) -> None:
                _emit_progress(
                    f"正在 OCR 掃描 {_fname}（第 {_pno + 1} 頁，區塊 {ti}/{tt}，首次掃描後永久快取）…"
                )

            labels, has_shx, used_ocr, stats = _extract_page_labels_with_meta(
                pdf_path,
                page,
                pno,
                target_tree_ids=sorted(remaining_to_find),
                allow_ocr=True,
                tile_progress_cb=_on_tile,
            )
            meta["ocr"] += int(stats.get("ocr", 0))
            if stats.get("ocr_ran"):
                meta["ocr_ran"] = True
            if not labels:
                continue

            hits = {}
            for tid in target_tree_ids:
                rect = _match_tree_in_labels(tid, labels, allow_fuzzy_prefix=used_ocr)
                if rect is not None:
                    hits[tid] = rect

            if not hits:
                _record_samples(meta, labels)
                continue
            if not has_shx and _is_vertical_table_column(hits):
                meta["table_pages"] += 1
                continue

            prev_entry = page_hits_map.get((pdf_path, pno))
            if prev_entry is not None:
                prev_rect, prev_hits, prev_shx = prev_entry
                merged_hits = {**hits, **prev_hits}
                meta["matched"] += max(0, len(merged_hits) - len(prev_hits))
                page_hits_map[(pdf_path, pno)] = (prev_rect, merged_hits, prev_shx or has_shx)
                remaining_to_find -= set(merged_hits.keys())
            else:
                meta["matched"] += len(hits)
                page_hits_map[(pdf_path, pno)] = (pymupdf.Rect(page.rect), hits, has_shx)
                remaining_to_find -= set(hits.keys())
        finally:
            doc.close()

    # Assemble per-PDF diagnostics in deterministic priority order
    for pdf_path in sorted_pdfs:
        meta = pdf_meta[pdf_path]
        if meta["open_error"]:
            result.diagnostics.append(f"{pdf_path.name}：無法開啟（{meta['open_error']}）")
            continue
        pcount = int(meta["page_count"])
        if pcount > 0 and int(meta["table_pages"]) == pcount:
            result.diagnostics.append(f"{pdf_path.name}：略過清單表格頁（{pcount}頁）")
            continue
        if meta["ocr_ran"]:
            ocr_note = "OCR未安裝" if not ocr_ready else f"{ocr_engine_label}={meta['ocr']}"
        elif meta["ocr_skipped_early"]:
            ocr_note = "已集齊樹號略過OCR"
        else:
            ocr_note = "OCR未觸發" if (meta["shx"] or meta["text"]) else "OCR未執行"
        sample_str = (
            f"、樣本={','.join(meta['sample_tokens'][:4])}"
            if meta["matched"] == 0 and meta["sample_tokens"]
            else ""
        )
        result.diagnostics.append(
            f"{pdf_path.name}（{pcount}頁）：SHX={meta['shx']}、文字={meta['text']}、{ocr_note}、命中={meta['matched']}{sample_str}"
        )

    # Maintain priority ordering while preferring AutoCAD SHX pages over plain text/OCR pages
    page_hits: list[tuple[Path, int, pymupdf.Rect, dict[str, pymupdf.Rect], bool]] = []
    for pdf_path in sorted_pdfs:
        for pno in range(int(pdf_meta[pdf_path]["page_count"])):
            entry = page_hits_map.get((pdf_path, pno))
            if entry is not None:
                page_hits.append((pdf_path, pno, entry[0], entry[1], entry[2]))
    page_hits.sort(key=lambda item: (0 if item[4] else 1))

    # Greedy set cover: pick pages that cover the most uncovered trees (tie-broken by priority)
    remaining = set(target_tree_ids)
    chosen_pages: list[tuple[Path, int, pymupdf.Rect, dict[str, pymupdf.Rect]]] = []
    while remaining and page_hits:
        best_idx = -1
        best_score = (-1, -1)
        for idx, (_, _, _, hits, has_shx) in enumerate(page_hits):
            cnt = len(remaining.intersection(hits.keys()))
            if cnt == 0:
                continue
            score = (1 if has_shx else 0, cnt)
            if score > best_score:
                best_score = score
                best_idx = idx
        if best_idx < 0:
            break
        pdf_p, pno, prect, hits, _ = page_hits.pop(best_idx)
        assigned = {tid: hits[tid] for tid in target_tree_ids if tid in remaining and tid in hits}
        chosen_pages.append((pdf_p, pno, prect, assigned))
        remaining -= set(assigned.keys())

    # Render crisp crops for each chosen page (directly from RAM buffer when cached)
    if chosen_pages:
        _emit_progress(
            f"已定位 {len(target_tree_ids) - len(remaining)}/{len(target_tree_ids)} 棵樹，正在裁切高清 Location Plan…"
        )
    for pdf_p, pno, prect, assigned in chosen_pages:
        items = list(assigned.items())
        clusters = _cluster_points(items, prect)
        doc = _open_pdf_fast(pdf_p)
        try:
            page = doc[pno]
            for cluster in clusters:
                crop_rect = _compute_crop_rect(cluster, prect)
                scale = min(max(target_width_px / max(crop_rect.width, 1.0), 2.5), 20.0)
                mat = pymupdf.Matrix(scale, scale)
                pix = page.get_pixmap(clip=crop_rect, matrix=mat, annots=False, alpha=False)
                png_bytes = pix.tobytes("png")

                points: list[TreePoint] = []
                cw = max(crop_rect.width, 1.0)
                ch = max(crop_rect.height, 1.0)
                for tid, rect in cluster:
                    cx = (rect.x0 + rect.x1) / 2.0
                    cy = (rect.y0 + rect.y1) / 2.0
                    xf = (cx - crop_rect.x0) / cw
                    yf = (cy - crop_rect.y0) / ch
                    x0f = min(max((rect.x0 - crop_rect.x0) / cw, 0.0), 1.0)
                    y0f = min(max((rect.y0 - crop_rect.y0) / ch, 0.0), 1.0)
                    x1f = min(max((rect.x1 - crop_rect.x0) / cw, 0.0), 1.0)
                    y1f = min(max((rect.y1 - crop_rect.y0) / ch, 0.0), 1.0)
                    points.append(
                        TreePoint(
                            tree_id=tid,
                            x_frac=min(max(xf, 0.02), 0.98),
                            y_frac=min(max(yf, 0.02), 0.98),
                            x0_frac=x0f,
                            y0_frac=y0f,
                            x1_frac=x1f,
                            y1_frac=y1f,
                        )
                    )
                    if tid not in result.matched_trees:
                        result.matched_trees.append(tid)

                result.crops.append(
                    PlanCrop(
                        png_bytes=png_bytes,
                        width_px=pix.width,
                        height_px=pix.height,
                        source_pdf=pdf_p.name,
                        page_index=pno,
                        tree_points=points,
                    )
                )
        finally:
            doc.close()

    result.missing_trees = [t for t in target_tree_ids if t not in set(result.matched_trees)]
    return result
