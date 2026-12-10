"""AutoCAD Tree Survey Plan PDF locator & cropper.

Locates target Tree IDs in estate PDF plans using:
1. AutoCAD SHX PDF annotations (page.annots()), which store exact text & bounding
   boxes for SHX CAD labels (e.g., 'CO-T0006', 'T0061', 'HAHQ-T014').
2. Standard PDF vector text (page.get_text('words')) as fallback.

Handles:
- Estate prefix omission ('T0061' for 'CSWE-T0061')
- Zero-padding differences ('HAHQ-T014' for 'HAHQ-T0014')
- Multiple PDF sheets per estate (e.g. CO_AutoCAD-CO-TSP01.pdf, TSP02.pdf, A1.pdf)
- Automatic spatial clustering into 1 or more readable crops
- Crisp rendering with annots=False (so yellow PDF comment icons never appear)
"""

from __future__ import annotations

import hashlib
import io
import json
import math
import os
import re
import shutil
import subprocess
import tempfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import pymupdf
from PIL import Image, ImageChops, ImageOps

SUFFIX_RE = re.compile(r"(?:^|-)([A-Z])0*(\d+)\b", re.IGNORECASE)
LIKELY_TREE_LABEL_RE = re.compile(r"^(?:[A-Z][A-Z0-9/]{0,7}-[A-Z]\d{2,5}|[TA]\d{2,5})$", re.IGNORECASE)
OCR_WHITELIST_CHARS = "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789/-"
OCR_WHITELIST_CFG = f"--psm 11 -c tessedit_char_whitelist={OCR_WHITELIST_CHARS}"
_WIN_CREATE_NO_WINDOW = 0x08000000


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
    """Return diagnostic status of the Tesseract OCR binary."""
    cmd, _ = _find_tesseract_bin()
    if not cmd:
        return {"available": False, "reason": "本機尚未安裝 Tesseract OCR 程式（tesseract.exe）"}
    return {"available": True, "path": cmd, "reason": "已就緒"}


def _normalize_ocr_tree_token(raw: str) -> str:
    """Fix common OCR digit/letter confusions inside tree numbers (e.g. T0O07 -> T0007, CO-10023 -> CO-T0023)."""
    s = re.sub(r"[^A-Za-z0-9/\-]", "", (raw or "").upper()).strip("-")
    if not s:
        return ""
    m = re.match(r"^([A-Z0-9/]{1,7}-)([TA1I])([0-9OILSBQD]{2,5})[A-Z]?$", s)
    if m:
        prefix, letter, digits = m.groups()
        if letter in ("1", "I") and len(digits) >= 3 and digits[0] in ("0", "O", "Q", "D"):
            letter = "T"
        if letter in ("T", "A"):
            digits_fixed = (
                digits.replace("O", "0")
                .replace("Q", "0")
                .replace("D", "0")
                .replace("I", "1")
                .replace("L", "1")
                .replace("S", "5")
                .replace("B", "8")
            )
            return f"{prefix}{letter}{digits_fixed}"
    m2 = re.match(r"^([TA])([0-9OILSBQD]{2,5})$", s)
    if m2:
        letter, digits = m2.groups()
        digits_fixed = (
            digits.replace("O", "0")
            .replace("Q", "0")
            .replace("D", "0")
            .replace("I", "1")
            .replace("L", "1")
            .replace("S", "5")
            .replace("B", "8")
        )
        return f"{letter}{digits_fixed}"
    return s


def _ocr_cache_path(pdf_path: Path, page_index: int) -> Path:
    cache_dir = Path(tempfile.gettempdir()) / "form3_ocr_cache"
    cache_dir.mkdir(parents=True, exist_ok=True)
    try:
        st = pdf_path.stat()
        sig = f"{pdf_path.resolve()}|{st.st_size}|{int(st.st_mtime)}|{page_index}|v2"
    except OSError:
        sig = f"{pdf_path}|{page_index}|v2"
    h = hashlib.sha1(sig.encode("utf-8", errors="ignore")).hexdigest()[:16]
    return cache_dir / f"ocr_{h}.json"


def _clean_cad_tile_image(pix: pymupdf.Pixmap, *, mode: str = "cad_dark") -> Image.Image:
    """Preprocess a rendered CAD map tile for Tesseract OCR using fast C-level Pillow ops.

    - 'cad_dark': strips bright green tree icons, red/green boundary lines, and light gray CAD base walls,
      leaving crisp dark neutral text on pure white background.
    - 'autocontrast': fallback grayscale autocontrast for colored/low-contrast scanned maps.
    """
    if pix.n == 3:
        img_rgb = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    else:
        img_rgb = Image.open(io.BytesIO(pix.tobytes("png"))).convert("RGB")

    if mode != "cad_dark":
        return ImageOps.autocontrast(img_rgb.convert("L"))

    dark_thresh = 148
    chroma_max = 45
    r, g, b = img_rgb.split()
    mx = ImageChops.lighter(ImageChops.lighter(r, g), b)
    mn = ImageChops.darker(ImageChops.darker(r, g), b)
    chroma = ImageChops.subtract(mx, mn)
    mask_dark = mx.point(lambda v: 255 if v < dark_thresh else 0)
    mask_neutral = chroma.point(lambda v: 255 if v < chroma_max else 0)
    keep = ImageChops.darker(mask_dark, mask_neutral)
    gray = img_rgb.convert("L").point(
        lambda v: 0 if v < 100 else (255 if v >= dark_thresh else int((v - 100) * 255 // (dark_thresh - 100)))
    )
    white = Image.new("L", img_rgb.size, 255)
    return Image.composite(gray, white, keep)


def _run_tiled_ocr_pass(
    page: pymupdf.Page,
    cmd: str,
    off_path: bool,
    *,
    mode: str,
) -> list[tuple[str, pymupdf.Rect]]:
    prect = page.rect
    # Render at high resolution so tiny CAD tree labels (~6-9pt) become ~25-40px tall
    scale = min(max(4800.0 / max(prect.width, prect.height, 1.0), 3.0), 5.0)
    cols = 4 if prect.width >= prect.height else 3
    rows = 3 if prect.width >= prect.height else 4
    overlap = 0.12

    tile_w = prect.width / cols
    tile_h = prect.height / rows

    found: list[tuple[str, pymupdf.Rect]] = []
    seen_boxes: list[tuple[str, float, float]] = []

    for r_i in range(rows):
        for c_i in range(cols):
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
    return found


def _extract_page_labels_ocr(pdf_path: Path, page: pymupdf.Page, page_index: int) -> list[tuple[str, pymupdf.Rect]]:
    """Run tiled high-resolution Tesseract OCR on a CAD map PDF page (cached on disk when non-empty)."""
    cache_file = _ocr_cache_path(pdf_path, page_index)
    if cache_file.is_file():
        try:
            cached = json.loads(cache_file.read_text(encoding="utf-8"))
            if isinstance(cached, list) and len(cached) > 0:
                return [(item["t"], pymupdf.Rect(*item["r"])) for item in cached]
        except Exception:
            pass

    cmd, off_path = _find_tesseract_bin()
    if cmd is None:
        return []

    found = _run_tiled_ocr_pass(page, cmd, off_path, mode="cad_dark")
    # Fallback to grayscale autocontrast if dark-neutral filter found no tree labels (e.g. colored/scanned plans)
    if not any(_is_likely_tree_label(t) for t, _ in found):
        fallback = _run_tiled_ocr_pass(page, cmd, off_path, mode="autocontrast")
        if len(fallback) > len(found):
            found = fallback

    # Only cache non-empty results so transient OCR errors never poison future runs
    if found:
        try:
            cache_file.write_text(
                json.dumps(
                    [{"t": t, "r": [r.x0, r.y0, r.x1, r.y1]} for t, r in found],
                    ensure_ascii=False,
                ),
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
    s = (text or "").strip().upper()
    if "-" in s:
        return s.split("-", 1)[0].strip()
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
    x_frac: float  # 0.0 (left) .. 1.0 (right) within cropped image
    y_frac: float  # 0.0 (top)  .. 1.0 (bottom) within cropped image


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
) -> tuple[list[tuple[str, pymupdf.Rect]], bool, bool, dict[str, int | bool]]:
    """Extract (label_text, rect) from AutoCAD SHX annotations, vector words, or OCR fallback.

    Returns (labels, has_shx_annots, used_ocr, stats).
    Crucially, title-block text tokens like 'A1'/'P1'/'R0' no longer short-circuit OCR fallback.
    """
    targets = target_tree_ids or []

    # 1. AutoCAD SHX annotations (gold standard for CAD Tree Survey Plans)
    shx_labels: list[tuple[str, pymupdf.Rect]] = []
    for annot in page.annots() or []:
        content = (annot.info.get("content") or "").strip()
        if content and SUFFIX_RE.search(content):
            shx_labels.append((content, pymupdf.Rect(annot.rect)))
    shx_likely = sum(1 for t, _ in shx_labels if _is_likely_tree_label(t))
    shx_target_hit = any(_match_tree_in_labels(tid, shx_labels) is not None for tid in targets)
    if shx_likely >= 3 or shx_target_hit:
        return shx_labels, True, False, {"shx": len(shx_labels), "text": 0, "ocr": 0, "ocr_ran": False}

    # 2. Regular PDF text words (if CAD map uses TrueType text instead of SHX)
    text_labels = _collect_vector_word_labels(page)
    text_likely = sum(1 for t, _ in text_labels if _is_likely_tree_label(t))
    text_target_hit = any(_match_tree_in_labels(tid, text_labels) is not None for tid in targets)
    if text_likely >= 3 or text_target_hit:
        return text_labels, False, False, {"shx": len(shx_labels), "text": len(text_labels), "ocr": 0, "ocr_ran": False}

    # 3. Tiled high-resolution Tesseract OCR fallback (for stroked CAD vector text or scanned maps)
    ocr_labels = _extract_page_labels_ocr(pdf_path, page, page_index)
    combined = ocr_labels + shx_labels + text_labels
    return (
        combined,
        False,
        True,
        {"shx": len(shx_labels), "text": len(text_labels), "ocr": len(ocr_labels), "ocr_ran": True},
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
    tp_ocr = _norm_prefix_for_match(target_prefix)
    lp_ocr = _norm_prefix_for_match(label_prefix)
    if tp_ocr == lp_ocr:
        return True
    if allow_fuzzy and len(tp_ocr) >= 2 and len(lp_ocr) >= 2:
        if lp_ocr in tp_ocr or tp_ocr in lp_ocr:
            return True
        if len(tp_ocr) == len(lp_ocr) and sum(a != b for a, b in zip(tp_ocr, lp_ocr)) <= 1:
            return True
    return False


def _match_tree_in_labels(
    target_tree_id: str,
    labels: list[tuple[str, pymupdf.Rect]],
    *,
    allow_fuzzy_prefix: bool = False,
) -> pymupdf.Rect | None:
    """Find best matching label rect for target_tree_id on a page."""
    target_norm = target_tree_id.strip().upper()
    target_prefix = _extract_prefix(target_norm)
    target_suf = _canonical_suffix(target_norm)
    if target_suf is None:
        return None

    # Pass 1: exact string match
    for txt, rect in labels:
        if txt.strip().upper() == target_norm:
            return rect

    # Pass 2: exact/slash-normalized prefix + canonical suffix (handles HAHQ-T014 vs HAHQ-T0014, H/PMG vs HPMG)
    if target_prefix:
        for txt, rect in labels:
            if _canonical_suffix(txt) == target_suf and _prefixes_compatible(
                target_prefix, _extract_prefix(txt), allow_fuzzy=False
            ):
                return rect

    # Pass 3: prefixless label matching canonical suffix (handles T0061 for CSWE-T0061)
    for txt, rect in labels:
        if not _extract_prefix(txt) and _canonical_suffix(txt) == target_suf:
            return rect

    # Pass 4 (OCR only): tolerate 1-char OCR prefix confusion (e.g. HAHO-T014 / HAQ-T014) when suffix matches uniquely
    if allow_fuzzy_prefix and target_prefix:
        fuzzy_hits = [
            rect
            for txt, rect in labels
            if _canonical_suffix(txt) == target_suf
            and _prefixes_compatible(target_prefix, _extract_prefix(txt), allow_fuzzy=True)
        ]
        if len(fuzzy_hits) == 1:
            return fuzzy_hits[0]

    return None


def _cluster_points(
    items: list[tuple[str, pymupdf.Rect]],
    page_rect: pymupdf.Rect,
) -> list[list[tuple[str, pymupdf.Rect]]]:
    """Group tree rects into 1 or more spatial clusters so crops remain readable."""
    if len(items) <= 1:
        return [items] if items else []

    # Check if all trees already fit comfortably in a single view
    xs = [r.x0 for _, r in items] + [r.x1 for _, r in items]
    ys = [r.y0 for _, r in items] + [r.y1 for _, r in items]
    span_w = max(xs) - min(xs)
    span_h = max(ys) - min(ys)
    if span_w <= page_rect.width * 0.48 and span_h <= page_rect.height * 0.48:
        return [items]

    # Connected-components clustering with distance threshold ~26% of page diagonal
    diag = math.hypot(page_rect.width, page_rect.height)
    thresh = diag * 0.26

    centers = [((r.x0 + r.x1) / 2.0, (r.y0 + r.y1) / 2.0) for _, r in items]
    n = len(items)
    visited = [False] * n
    clusters: list[list[tuple[str, pymupdf.Rect]]] = []

    for i in range(n):
        if visited[i]:
            continue
        comp_idx = [i]
        visited[i] = True
        queue = [i]
        while queue:
            u = queue.pop(0)
            ux, uy = centers[u]
            for v in range(n):
                if visited[v]:
                    continue
                vx, vy = centers[v]
                if math.hypot(ux - vx, uy - vy) <= thresh:
                    visited[v] = True
                    comp_idx.append(v)
                    queue.append(v)
        clusters.append([items[k] for k in comp_idx])

    # Order clusters left-to-right, top-to-bottom
    clusters.sort(key=lambda c: (min(r.y0 for _, r in c), min(r.x0 for _, r in c)))
    return clusters


def _compute_crop_rect(
    cluster: list[tuple[str, pymupdf.Rect]],
    page_rect: pymupdf.Rect,
) -> pymupdf.Rect:
    """Compute a nicely padded landscape crop rect around a cluster of trees."""
    min_x = min(r.x0 for _, r in cluster)
    max_x = max(r.x1 for _, r in cluster)
    min_y = min(r.y0 for _, r in cluster)
    max_y = max(r.y1 for _, r in cluster)

    span_w = max_x - min_x
    span_h = max_y - min_y

    # Generous padding so surrounding buildings/roads are visible
    min_crop_w = max(page_rect.width * 0.22, 220.0)
    min_crop_h = max(page_rect.height * 0.18, 130.0)

    pad_x = max(span_w * 0.30, 65.0)
    pad_y = max(span_h * 0.35, 50.0)

    x0 = min_x - pad_x
    x1 = max_x + pad_x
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

    # Gently normalize aspect ratio toward ~1.75:1 (landscape) so it fits the Form 3 table cleanly
    cur_w = x1 - x0
    cur_h = y1 - y0
    if cur_w / max(cur_h, 1.0) < 1.35:
        target_w = cur_h * 1.55
        cx = (x0 + x1) / 2.0
        x0 = cx - target_w / 2.0
        x1 = cx + target_w / 2.0
    elif cur_w / max(cur_h, 1.0) > 2.4:
        target_h = cur_w / 2.1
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


def extract_location_plans(
    pdf_paths: list[Path],
    target_tree_ids: list[str],
    target_width_px: int = 1500,
) -> PlanExtractionResult:
    """Locate target trees across one or more estate PDFs and render clean PNG crops."""
    result = PlanExtractionResult()
    if not target_tree_ids:
        return result
    if not pdf_paths:
        result.missing_trees = list(target_tree_ids)
        result.diagnostics.append("TRAM 屋邨資料夾內未找到任何 PDF")
        return result

    ocr_ready = bool(_find_tesseract_bin()[0])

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
    # prefer filenames containing plan/CAD keywords, and prefer detail sheets (TSP01) over overview (A1).
    dir_order: dict[str, int] = {}
    for p in candidate_pdfs:
        pkey = str(p.parent)
        if pkey not in dir_order:
            dir_order[pkey] = len(dir_order)

    def _pdf_priority(p: Path) -> tuple[int, int, int, str]:
        name_l = p.name.lower()
        name_u = p.name.upper()
        not_named_plan = 0 if any(kw in name_l for kw in PLAN_FILENAME_KEYWORDS) else 1
        is_overview = 1 if ("-A1" in name_u or "_A1" in name_u) else 0
        return (dir_order.get(str(p.parent), 999), not_named_plan, is_overview, name_u)

    sorted_pdfs = sorted(candidate_pdfs, key=_pdf_priority)

    # Map each (pdf_path, page_idx, has_shx) -> {tree_id: rect}
    page_hits: list[tuple[Path, int, pymupdf.Rect, dict[str, pymupdf.Rect], bool]] = []
    for pdf_path in sorted_pdfs:
        try:
            doc = pymupdf.open(pdf_path)
        except Exception as exc:
            result.diagnostics.append(f"{pdf_path.name}：無法開啟（{exc}）")
            continue
        try:
            table_pages = 0
            pdf_shx = 0
            pdf_text = 0
            pdf_ocr = 0
            pdf_ocr_ran = False
            pdf_matched = 0
            for pno, page in enumerate(doc):
                if _is_table_report_page(page):
                    table_pages += 1
                    continue
                labels, has_shx, used_ocr, stats = _extract_page_labels_with_meta(
                    pdf_path, page, pno, target_tree_ids=target_tree_ids
                )
                pdf_shx += int(stats.get("shx", 0))
                pdf_text += int(stats.get("text", 0))
                pdf_ocr += int(stats.get("ocr", 0))
                if stats.get("ocr_ran"):
                    pdf_ocr_ran = True
                if not labels:
                    continue
                hits: dict[str, pymupdf.Rect] = {}
                for tid in target_tree_ids:
                    rect = _match_tree_in_labels(tid, labels, allow_fuzzy_prefix=used_ocr)
                    if rect is not None:
                        hits[tid] = rect
                if not hits:
                    continue
                # Guard against unmarked table PDFs where all tree IDs sit in a single vertical column
                if not has_shx and _is_vertical_table_column(hits):
                    table_pages += 1
                    continue
                pdf_matched += len(hits)
                page_hits.append((pdf_path, pno, pymupdf.Rect(page.rect), hits, has_shx))

            if len(doc) > 0 and table_pages == len(doc):
                result.diagnostics.append(f"{pdf_path.name}：略過清單表格頁（{len(doc)}頁）")
            else:
                ocr_note = f"OCR={pdf_ocr}" if pdf_ocr_ran else ("OCR未觸發" if (pdf_shx or pdf_text) else "OCR未執行")
                if pdf_ocr_ran and not ocr_ready:
                    ocr_note = "OCR未安裝"
                result.diagnostics.append(
                    f"{pdf_path.name}（{len(doc)}頁）：SHX={pdf_shx}、文字={pdf_text}、{ocr_note}、命中={pdf_matched}"
                )
        finally:
            doc.close()

    # Prefer pages with AutoCAD SHX annotations over plain text pages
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

    # Render crops for each chosen page
    for pdf_p, pno, prect, assigned in chosen_pages:
        items = list(assigned.items())
        clusters = _cluster_points(items, prect)
        doc = pymupdf.open(pdf_p)
        try:
            page = doc[pno]
            for cluster in clusters:
                crop_rect = _compute_crop_rect(cluster, prect)
                scale = min(max(target_width_px / max(crop_rect.width, 1.0), 2.0), 6.0)
                mat = pymupdf.Matrix(scale, scale)
                pix = page.get_pixmap(clip=crop_rect, matrix=mat, annots=False, alpha=False)
                png_bytes = pix.tobytes("png")

                points: list[TreePoint] = []
                for tid, rect in cluster:
                    cx = (rect.x0 + rect.x1) / 2.0
                    cy = (rect.y0 + rect.y1) / 2.0
                    xf = (cx - crop_rect.x0) / max(crop_rect.width, 1.0)
                    yf = (cy - crop_rect.y0) / max(crop_rect.height, 1.0)
                    points.append(
                        TreePoint(
                            tree_id=tid,
                            x_frac=min(max(xf, 0.02), 0.98),
                            y_frac=min(max(yf, 0.02), 0.98),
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
