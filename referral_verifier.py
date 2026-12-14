"""Referral completion verification via Word (.docx) After photos + persistent registry.

Provides a 3-layer check for Referral records matched from Referral SummaryTable Excel:
1. Excel layer: Actual Completion Date / Submitted Completion Report Form 03.
2. Persistent cache layer: completed_referrals.json (shared across staff, auto-updated).
3. Word document layer: locates the case folder(s) under configured #Referral List roots
   by Item No. (or Case No. fallback), reads ONLY word/document.xml (never decompressing
   large media files), and checks whether the target Tree ID row in the
   'Photos showing the Mitigations' table already contains an 'After' photo.

Date safety rule (prevents double-reporting when backfilling past dates):
- A completed referral is ignored ONLY when its completion date (or Word mtime date if
  no completion date text was filled) is strictly BEFORE the queried work date.
- If completed ON the queried work date (or after it), the referral remains active so
  that day's pruning is NOT erroneously also emitted into a Routine Completion Report.

Includes thread-safe atomic persistence, automatic pre-mutation server backups,
and admin-only backup/restore management.
"""

from __future__ import annotations

import json
import os
import re
import threading
import time
import zipfile
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Any

from lxml import etree

from data_sources import (
    TREE_ID_RE,
    ReferralRecord,
    _norm_key,
    normalize_item_no,
    normalize_tree_id,
    split_paths,
)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
V_NS = "urn:schemas-microsoft-com:vml"

XML_NS = {
    "w": W_NS,
    "a": A_NS,
    "pic": PIC_NS,
    "v": V_NS,
}

# Extracts DD/MM/YYYY or YYYY-MM-DD even when repeated back-to-back like '12/11/202612/11/2026'
DATE_TOKEN_RE = re.compile(
    r"(?<!\d)("
    r"\d{1,2}[/\-.]\d{1,2}[/\-.](?:19|20)\d{2}"
    r"|(?:19|20)\d{2}[/\-.]\d{1,2}[/\-.]\d{1,2}"
    r")"
)
LEADING_ITEM_RE = re.compile(r"^\s*([A-Z]{0,4}\d{1,6})(?:[\s\-_\(\.\u3000]|$)", re.IGNORECASE)
COMPLETION_PATH_HINTS = ("finish", "complet", "after", "final", "完工", "完成")
BACKUP_FILENAME_RE = re.compile(r"^[A-Za-z0-9_.\-]+\.json$")


def _now_str() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _timestamp_slug() -> str:
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def parse_date_flexible(raw: str) -> date | None:
    """Parse common DD/MM/YYYY, YYYY-MM-DD, YYYY/MM/DD date strings."""
    s = (raw or "").strip()
    if not s:
        return None
    for fmt in (
        "%Y-%m-%d",
        "%d/%m/%Y",
        "%Y/%m/%d",
        "%d-%m-%Y",
        "%d.%m.%Y",
        "%Y.%m.%d",
        "%Y%m%d",
    ):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    for token in DATE_TOKEN_RE.findall(s):
        for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%Y/%m/%d", "%d-%m-%Y", "%d.%m.%Y", "%Y.%m.%d"):
            try:
                return datetime.strptime(token, fmt).date()
            except ValueError:
                continue
    return None


def format_date_dmy(d: date | None) -> str:
    return d.strftime("%d/%m/%Y") if d else ""


def _item_lookup_keys(item_no: str) -> list[str]:
    """Return canonical lookup keys for an Item No. (e.g. '0502' -> ['0502', '502'])."""
    norm = normalize_item_no(item_no)
    if not norm:
        return []
    keys = [norm]
    if norm.isdigit():
        stripped = str(int(norm))
        if stripped not in keys:
            keys.append(stripped)
    else:
        m = re.fullmatch(r"([A-Z]+)0*(\d+)", norm)
        if m:
            compact = f"{m.group(1)}{int(m.group(2))}"
            if compact not in keys:
                keys.append(compact)
    return keys


def make_referral_entry_key(item_no: str, case_no: str, tree_id: str) -> str:
    """Build stable key '<REF_ID>|<TREE_ID>' identifying one tree inside one Referral."""
    tid = normalize_tree_id(tree_id)
    ref_id = normalize_item_no(item_no) or (case_no or "").strip().upper()
    if not ref_id or not tid:
        return ""
    return f"{ref_id}|{tid}"


def _atomic_write_json(path: Path, payload: dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    raw = json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8")
    tmp = path.with_name(f".{path.name}.{os.getpid()}.{threading.get_ident()}.tmp")
    tmp.write_bytes(raw)
    last_err: OSError | None = None
    for attempt in range(5):
        try:
            os.replace(tmp, path)
            return
        except OSError as exc:
            last_err = exc
            time.sleep(0.05 * (attempt + 1))
    tmp.unlink(missing_ok=True)
    if last_err is not None:
        raise last_err


# ── Mitigation Actionability Classifier (aligned with Housing Work Order) ────


def _work_phrases(mitigation: str) -> list[str]:
    """Map an English mitigation to frontline contractor work phrases (from Housing Work Order)."""
    low = re.sub(r"\s+", " ", (mitigation or "").lower()).strip()
    if not low:
        return []
    found: list[tuple[int, str]] = []

    def add(pos: int, phrase: str) -> None:
        if pos < 0 or any(item == phrase for _pos, item in found):
            return
        found.append((pos, phrase))

    def earliest(*needles: str) -> int:
        positions = [low.find(needle) for needle in needles if needle in low]
        return min(positions) if positions else -1

    staking_pos = earliest("staking removal", "removal of tree staking", "remove the staking")
    if staking_pos < 0:
        staking_match = re.search(r"\b(?:removal\s+of|remove)\b[^,.;]{0,30}\bstaking\b", low)
        if staking_match is not None:
            staking_pos = staking_match.start()
    add(staking_pos, "拆威也")
    add(
        earliest(
            "lowering the tree stump",
            "lowering tree stump",
            "lower the tree stump",
            "lower tree stump",
        ),
        "批平樹頭",
    )
    for match in re.finditer(r"stump", low):
        window = low[max(0, match.start() - 40) : match.start()]
        if re.search(r"exclud|except|without|\bno\b", window):
            continue
        # "lower tree stump" is 批平樹頭, not 起樹頭.
        if re.search(r"lower(?:ing)?(?:\s+the)?\s+tree\s+$", window):
            continue
        add(match.start(), "起樹頭")
        break
    including_stump = re.search(r"including\s+(?:the\s+)?(?:tree\s+)?stump", low) is not None
    excluding_stump = re.search(r"exclud\w*\s+(?:the\s+)?(?:tree\s+)?stump", low) is not None
    for match in re.finditer(r"tree removal", low):
        window = low[max(0, match.start() - 24) : match.end() + 48]
        if "staking" in window:
            continue
        if excluding_stump and not including_stump:
            add(match.start(), "斬")
            add(match.end(), "不用起樹頭")
        else:
            add(match.start(), "斬樹")
        break
    add(earliest("pruning", "crown cleaning", "crown reduction"), "修")
    add(earliest("pesticide", "fungicide", "chemical", "application"), "噴藥")
    add(earliest("tree tape", "wrapping"), "包皺紋膠紙")
    add(earliest("soil refill"), "填泥")
    add(earliest("re-staking", "re-installation"), "扶")
    add(earliest("handpicking", "larvae", "pupa"), "除蟲")
    found.sort(key=lambda item: item[0])
    return [phrase for _pos, phrase in found]


def is_no_mitigation_required(mitigation: str) -> bool:
    """Return True when a tree's mitigation cell requires no frontline contractor work.

    Mirrors Housing Work Order (`workorder.py::_no_mitigation`):
    - "no mitigation" (e.g. "No mitigation measure is required")
    - "by PSA" / "by EMO" (carried out by PSA/EMO, not frontline contractor)
    - "monitor" / "monitoring" / "laboratory analysis" / "lab analysis" / "refer to"
      when no frontline contractor work phrase is present in the same cell.
    """
    low = re.sub(r"\s+", " ", (mitigation or "").lower()).strip()
    if not low:
        return False
    if "no mitigation" in low:
        return True
    if re.search(r"\bby\s+(?:psa|emo)\b", low):
        return True
    if re.search(r"\bmonitor(?:ing)?\b|\blaboratory\s+analysis\b|\blab\s+analysis\b|\brefer\s+to\b", low):
        return not _work_phrases(mitigation)
    return False


def is_excel_recommendation_no_mitigation(recommendation: str) -> bool:
    """Conservative Excel-level check for Recommendation cells that may cover multiple trees."""
    raw = (recommendation or "").strip()
    if not raw or not is_no_mitigation_required(raw):
        return False
    low = re.sub(r"\s+", " ", raw.lower()).strip()
    if re.search(r"\bby\s+(?:psa|emo)\b", low):
        # Guard against multi-tree Excel rows like "T001: Tree pruning; T002: Tree removal by PSA"
        clauses = [c.strip() for c in re.split(r"[;\n]+", raw) if c.strip()]
        if len(clauses) > 1:
            for clause in clauses:
                if _work_phrases(clause) and not is_no_mitigation_required(clause):
                    return False
    return True


def _short_mitigation(text: str, limit: int = 60) -> str:
    compact = re.sub(r"\s+", " ", (text or "")).strip()
    if len(compact) <= limit:
        return compact
    return compact[: limit - 1].rstrip() + "…"


# ── Fast Word (.docx) After-Photo & Mitigation Inspector ─────────────────────


def _cell_text(tc: etree._Element) -> str:
    return "".join(tc.xpath(".//w:t/text()", namespaces=XML_NS)).strip()


def _cell_text_multiline(tc: etree._Element) -> str:
    """Extract cell text preserving paragraph breaks as newlines so words never glue together."""
    paras: list[str] = []
    for p in tc.xpath("w:p", namespaces=XML_NS):
        txt = "".join(p.xpath(".//w:t/text()", namespaces=XML_NS)).strip()
        if txt:
            paras.append(txt)
    if paras:
        return "\n".join(paras)
    return _cell_text(tc)


def _cell_has_image(tc: etree._Element) -> bool:
    if tc.xpath(".//a:blip | .//v:imagedata | .//pic:pic", namespaces=XML_NS):
        return True
    return False


def _row_cells_by_col(tr: etree._Element) -> dict[int, etree._Element]:
    """Map logical grid column index -> <w:tc>, accounting for w:gridSpan."""
    cols: dict[int, etree._Element] = {}
    col_idx = 0
    for tc in tr.xpath("w:tc", namespaces=XML_NS):
        span = 1
        gs = tc.xpath("w:tcPr/w:gridSpan/@w:val", namespaces=XML_NS)
        if gs:
            try:
                span = max(1, int(gs[0]))
            except ValueError:
                span = 1
        for offset in range(span):
            cols[col_idx + offset] = tc
        col_idx += span
    return cols


def inspect_referral_docx(docx_path: Path) -> dict[str, dict[str, Any]]:
    """Inspect a Referral Form 03 .docx for trees with After photos or non-actionable mitigations.

    Reads ONLY 'word/document.xml' from the zip archive so even 70+ MB image-heavy
    documents are inspected in milliseconds without decompressing photos.

    Returns a dict keyed by normalized Tree ID. Each entry is either:
    - After-photo completion (`has_after_photo=True`, `no_mitigation=False`), or
    - Non-contractor / no-mitigation item (`has_after_photo=False`, `no_mitigation=True`),
      such as "Keep close monitoring", "Refer to ...", "No mitigation measure is required",
      or work carried out "by PSA" / "by EMO".
    """
    if not docx_path.is_file():
        return {}

    try:
        st = docx_path.stat()
        mtime_dt = datetime.fromtimestamp(st.st_mtime)
        doc_mtime = mtime_dt.strftime("%Y-%m-%d %H:%M:%S")
        doc_mtime_date = mtime_dt.strftime("%Y-%m-%d")
    except OSError:
        doc_mtime = ""
        doc_mtime_date = ""

    try:
        with zipfile.ZipFile(docx_path, "r") as zf:
            if "word/document.xml" not in zf.namelist():
                return {}
            xml_bytes = zf.read("word/document.xml")
    except (OSError, zipfile.BadZipFile, KeyError):
        return {}

    try:
        root = etree.fromstring(xml_bytes)
    except etree.XMLSyntaxError:
        return {}

    tables = root.xpath(".//w:tbl", namespaces=XML_NS)

    # Pass 1: Extract Summary Table 'Date of Completion' and 'Proposed mitigation measures' per Tree ID.
    summary_dates: dict[str, str] = {}
    summary_mitigations: dict[str, list[str]] = {}
    last_summary_hdr: dict[str, int | None] | None = None

    def _row_unique_cells(col_map: dict[int, etree._Element]) -> list[tuple[int, etree._Element, str]]:
        unique: list[tuple[int, etree._Element, str]] = []
        seen: set[int] = set()
        for c, tc in col_map.items():
            if id(tc) in seen:
                continue
            seen.add(id(tc))
            unique.append((c, tc, re.sub(r"\s+", " ", _cell_text(tc).lower())))
        return unique

    def _is_before_after_header(unique_cells: list[tuple[int, etree._Element, str]]) -> bool:
        b_cell = next(((c, tc) for c, tc, tx in unique_cells if "before" in tx and len(tx) <= 40), None)
        if b_cell is None:
            return False
        a_cell = next(
            ((c, tc) for c, tc, tx in unique_cells if "after" in tx and len(tx) <= 40 and tc is not b_cell[1]),
            None,
        )
        return a_cell is not None

    for tbl in tables:
        rows = tbl.xpath("w:tr", namespaces=XML_NS)
        if not rows:
            continue

        hdr_map: dict[str, int | None] | None = None
        start_row_idx = 0
        has_before_after = False

        for r_idx, tr in enumerate(rows):
            col_map = _row_cells_by_col(tr)
            unique_cells = _row_unique_cells(col_map)
            if _is_before_after_header(unique_cells):
                has_before_after = True
                break
            t_cell = next(((c, tc) for c, tc, tx in unique_cells if "tree id" in tx or "tree no" in tx), None)
            d_cell = next(
                ((c, tc) for c, tc, tx in unique_cells if "completion" in tx and (t_cell is None or tc is not t_cell[1])),
                None,
            )
            m_cell = next(
                (
                    (c, tc)
                    for c, tc, tx in unique_cells
                    if ("mitigation" in tx or "recommendation" in tx)
                    and "photos showing" not in tx
                    and (t_cell is None or tc is not t_cell[1])
                    and (d_cell is None or tc is not d_cell[1])
                ),
                None,
            )
            if t_cell is not None and (d_cell is not None or m_cell is not None):
                hdr_map = {
                    "tree": t_cell[0],
                    "date": d_cell[0] if d_cell is not None else None,
                    "mitigation": m_cell[0] if m_cell is not None else None,
                }
                last_summary_hdr = hdr_map
                start_row_idx = r_idx + 1
                break

        if has_before_after:
            continue

        # Handle split Summary Table continuation on next page (no repeated header row)
        if hdr_map is None and last_summary_hdr is not None:
            t_col = last_summary_hdr["tree"]
            if t_col is not None:
                req_cols = [c for c in last_summary_hdr.values() if c is not None]
                max_req = max(req_cols) if req_cols else 0
                is_cont = False
                for tr in rows:
                    col_map = _row_cells_by_col(tr)
                    if len(col_map) <= max_req:
                        continue
                    tc_t = col_map.get(t_col)
                    if tc_t is not None and TREE_ID_RE.search(_cell_text(tc_t)):
                        is_cont = True
                        break
                if is_cont:
                    hdr_map = last_summary_hdr
                    start_row_idx = 0

        if hdr_map is None or hdr_map["tree"] is None:
            continue

        t_col = hdr_map["tree"]
        d_col = hdr_map["date"]
        m_col = hdr_map["mitigation"]
        for tr in rows[start_row_idx:]:
            col_map = _row_cells_by_col(tr)
            tc_tree = col_map.get(t_col)
            if tc_tree is None:
                continue
            found_tids = [normalize_tree_id(m) for m in TREE_ID_RE.findall(_cell_text(tc_tree))]
            if not found_tids:
                continue
            if d_col is not None:
                tc_date = col_map.get(d_col)
                if tc_date is not None:
                    d_parsed = parse_date_flexible(_cell_text(tc_date))
                    if d_parsed:
                        for tid in found_tids:
                            summary_dates.setdefault(tid, d_parsed.isoformat())
            if m_col is not None:
                tc_mit = col_map.get(m_col)
                if tc_mit is not None:
                    mit_text = _cell_text_multiline(tc_mit)
                    if mit_text:
                        for tid in found_tids:
                            summary_mitigations.setdefault(tid, []).append(mit_text)

    # Pass 2: Inspect 'Photos showing the Mitigations' table(s) for After photos.
    completed: dict[str, dict[str, Any]] = {}
    for tbl in tables:
        rows = tbl.xpath("w:tr", namespaces=XML_NS)
        header_row_idx = -1
        tree_col = 0
        after_col: int | None = None
        date_col: int | None = None

        for r_idx, tr in enumerate(rows):
            col_map = _row_cells_by_col(tr)
            unique_cells = _row_unique_cells(col_map)

            # Require distinct cells for 'Before' and 'After' so merged instruction rows
            # like "...the difference before and after the remedial action..." are skipped.
            before_cell = next(((c, tc) for c, tc, tx in unique_cells if "before" in tx and len(tx) <= 40), None)
            after_cell = next(
                (
                    (c, tc)
                    for c, tc, tx in unique_cells
                    if "after" in tx and len(tx) <= 40 and (before_cell is None or tc is not before_cell[1])
                ),
                None,
            )
            if before_cell is not None and after_cell is not None:
                header_row_idx = r_idx
                t_c = next((c for c, tc, tx in unique_cells if "tree" in tx and tc not in (before_cell[1], after_cell[1])), None)
                if t_c is not None:
                    tree_col = t_c
                after_col = after_cell[0]
                date_col = next(
                    (
                        c
                        for c, tc, tx in unique_cells
                        if ("completion" in tx or "date" in tx) and tc not in (before_cell[1], after_cell[1])
                    ),
                    None,
                )
                break

        if header_row_idx < 0 or after_col is None:
            continue

        current_tree_ids: list[str] = []
        for tr in rows[header_row_idx + 1 :]:
            col_map = _row_cells_by_col(tr)
            tc_tree = col_map.get(tree_col)
            tc_after = col_map.get(after_col)
            tc_date = col_map.get(date_col) if date_col is not None else None

            row_tree_ids: list[str] = []
            if tc_tree is not None:
                found = [normalize_tree_id(m) for m in TREE_ID_RE.findall(_cell_text(tc_tree))]
                if found:
                    row_tree_ids = list(dict.fromkeys(found))
                    current_tree_ids = row_tree_ids
            if not row_tree_ids:
                # Vertically merged continuation row for the same Tree ID(s)
                row_tree_ids = current_tree_ids

            if not row_tree_ids or tc_after is None:
                continue

            if not _cell_has_image(tc_after):
                continue

            # Confirmed After photo! Now extract best completion date.
            comp_date: date | None = None
            if tc_date is not None:
                comp_date = parse_date_flexible(_cell_text(tc_date))
            if comp_date is None:
                comp_date = parse_date_flexible(_cell_text(tc_after))

            for tid in row_tree_ids:
                comp_iso = comp_date.isoformat() if comp_date else summary_dates.get(tid, "")
                existing = completed.get(tid)
                # Keep entry; prefer the one with a concrete completion_date
                if existing is None or (not existing["completion_date"] and comp_iso):
                    completed[tid] = {
                        "tree_id": tid,
                        "has_after_photo": True,
                        "no_mitigation": False,
                        "mitigation": "; ".join(dict.fromkeys(p.strip() for p in summary_mitigations.get(tid, []) if p.strip())),
                        "completion_date": comp_iso,
                        "doc_name": docx_path.name,
                        "doc_path": str(docx_path),
                        "doc_mtime": doc_mtime,
                        "doc_mtime_date": doc_mtime_date,
                    }

    # Pass 3: Flag trees whose Summary Table mitigation requires no frontline contractor work
    # (e.g. Keep close monitoring / Refer to ... / No mitigation / by PSA / by EMO).
    for tid, mit_parts in summary_mitigations.items():
        if tid in completed:
            continue
        combined_mit = "; ".join(dict.fromkeys(p.strip() for p in mit_parts if p.strip()))
        if combined_mit and is_no_mitigation_required(combined_mit):
            completed[tid] = {
                "tree_id": tid,
                "has_after_photo": False,
                "no_mitigation": True,
                "mitigation": combined_mit,
                "completion_date": "",
                "doc_name": docx_path.name,
                "doc_path": str(docx_path),
                "doc_mtime": doc_mtime,
                "doc_mtime_date": doc_mtime_date,
            }

    return completed


# ── Referral Case Folder Indexer (#Referral List) ────────────────────────────


_REF_ROOT_SCAN_LOCK = threading.Lock()
_REF_ROOT_SCAN_CACHE: dict[str, tuple[float, int, list[tuple[str, bool, Path]]]] = {}
_REF_ROOT_TTL_S = 60.0
_SKIP_DOCX_SUBDIRS = ("photo", "photos", "image", "images", "pic", "pics", "相片", "照片", "backup", "old")


def _scan_ref_root_entries(root: Path) -> list[tuple[str, bool, Path]]:
    """Scan one '#Referral List' root using os.scandir() (zero per-item stat() calls) with 60s TTL cache."""
    try:
        st = root.stat()
        root_mtime = st.st_mtime_ns
        root_key = str(root.resolve())
    except OSError:
        return []

    now = time.monotonic()
    with _REF_ROOT_SCAN_LOCK:
        cached = _REF_ROOT_SCAN_CACHE.get(root_key)
        if cached is not None:
            ts, old_mtime, items = cached
            if old_mtime == root_mtime and (now - ts) < _REF_ROOT_TTL_S:
                return items

    items: list[tuple[str, bool, Path]] = []
    try:
        with os.scandir(root) as it:
            for entry in it:
                name = entry.name.strip()
                if not name or name.startswith(".") or name.startswith("~$"):
                    continue
                try:
                    is_dir = entry.is_dir(follow_symlinks=False)
                    is_file = entry.is_file(follow_symlinks=False)
                except OSError:
                    continue
                if is_dir:
                    items.append((name, True, Path(entry.path)))
                elif is_file and name.lower().endswith(".docx"):
                    items.append((name, False, Path(entry.path)))
    except OSError:
        return []

    with _REF_ROOT_SCAN_LOCK:
        if len(_REF_ROOT_SCAN_CACHE) > 16:
            _REF_ROOT_SCAN_CACHE.clear()
        _REF_ROOT_SCAN_CACHE[root_key] = (now, root_mtime, items)
    return items


def _collect_docx_in_dir(case_dir: Path, max_depth: int = 3) -> list[Path]:
    """Collect non-temp .docx files under case_dir (up to max_depth) using os.scandir(), prioritizing finished reports."""
    found: list[tuple[Path, float]] = []
    queue: list[tuple[Path, int]] = [(case_dir, 0)]
    while queue:
        cur, depth = queue.pop(0)
        try:
            with os.scandir(cur) as it:
                entries = list(it)
        except OSError:
            continue
        for entry in entries:
            name = entry.name
            if name.startswith(".") or name.startswith("~$"):
                continue
            try:
                is_file = entry.is_file(follow_symlinks=False)
                is_dir = entry.is_dir(follow_symlinks=False)
            except OSError:
                continue
            if is_file and name.lower().endswith(".docx"):
                try:
                    mtime = entry.stat(follow_symlinks=False).st_mtime
                except OSError:
                    mtime = 0.0
                found.append((Path(entry.path), mtime))
            elif is_dir and depth + 1 < max_depth:
                low = name.lower()
                if not any(kw == low or kw in low for kw in _SKIP_DOCX_SUBDIRS):
                    queue.append((Path(entry.path), depth + 1))

    def _sort_key(item: tuple[Path, float]) -> tuple[int, float]:
        p, mtime = item
        low = str(p).lower()
        hint_score = 1 if any(h in low for h in COMPLETION_PATH_HINTS) else 0
        return (hint_score, mtime)

    found.sort(key=_sort_key, reverse=True)
    return [p for p, _ in found]


class ReferralCaseFolderIndex:
    """Lazy, cached index of one or more '#Referral List' root directories."""

    def __init__(self, roots_raw: str = ""):
        self.roots: list[Path] = [Path(p) for p in split_paths(roots_raw)]
        self.valid_roots: list[Path] = [r for r in self.roots if r.is_dir()]
        self._dirs_by_item: dict[str, list[Path]] = {}
        self._files_by_item: dict[str, list[Path]] = {}
        self._all_dirs: list[tuple[str, str, Path]] = []  # (upper_name, norm_name, path)
        self._all_direct_docx: list[tuple[str, Path]] = []  # (upper_name, path)
        self._doc_scan_cache: dict[str, dict[str, dict[str, Any]]] = {}
        self._built: bool = False

    @property
    def has_roots(self) -> bool:
        return len(self.valid_roots) > 0

    def _ensure_built(self) -> None:
        if self._built:
            return
        self._built = True
        for root in self.valid_roots:
            for name, is_dir, p in _scan_ref_root_entries(root):
                upper = name.upper()
                if is_dir:
                    self._all_dirs.append((upper, _norm_key(name), p))
                    m = LEADING_ITEM_RE.match(name)
                    if m:
                        for k in _item_lookup_keys(m.group(1)):
                            self._dirs_by_item.setdefault(k, []).append(p)
                else:
                    self._all_direct_docx.append((upper, p))
                    m = LEADING_ITEM_RE.match(p.stem)
                    if m:
                        for k in _item_lookup_keys(m.group(1)):
                            self._files_by_item.setdefault(k, []).append(p)

    def find_candidate_docx_files(self, rec: ReferralRecord) -> list[Path]:
        """Locate candidate .docx files for a ReferralRecord using Item No. (and Case No. fallback)."""
        if not self.valid_roots:
            return []
        self._ensure_built()

        matched_dirs: list[Path] = []
        matched_files: list[Path] = []
        seen_dirs: set[str] = set()
        seen_files: set[str] = set()

        def _add_dir(p: Path) -> None:
            k = str(p)
            if k not in seen_dirs:
                seen_dirs.add(k)
                matched_dirs.append(p)

        def _add_file(p: Path) -> None:
            k = str(p)
            if k not in seen_files:
                seen_files.add(k)
                matched_files.append(p)

        item_keys = _item_lookup_keys(rec.item_no)
        for ik in item_keys:
            for d in self._dirs_by_item.get(ik, []):
                _add_dir(d)
            for f in self._files_by_item.get(ik, []):
                _add_file(f)

        # Standalone token fallback in folder/file name if item_no didn't appear at the start
        if not matched_dirs and not matched_files and item_keys:
            for ik in item_keys:
                if len(ik) < 3:
                    continue
                pat = re.compile(rf"(?:^|[^A-Z0-9]){re.escape(ik)}(?:[^A-Z0-9]|$)")
                for upper, _norm, d in self._all_dirs:
                    if pat.search(upper):
                        _add_dir(d)
                for upper, f in self._all_direct_docx:
                    if pat.search(upper):
                        _add_file(f)

        # Case No. fallback (e.g. LAO-2026-020 or AS-KWS-CO-2026-001)
        case_u = (rec.case_no or "").strip().upper()
        if not matched_dirs and not matched_files and len(case_u) >= 5:
            for upper, _norm, d in self._all_dirs:
                if case_u in upper:
                    _add_dir(d)
            for upper, f in self._all_direct_docx:
                if case_u in upper:
                    _add_file(f)

        # Rank matched directories so folders matching Case No. or Estate come first
        est_norm = _norm_key(rec.estate)
        if len(matched_dirs) > 1:
            def _dir_score(d: Path) -> tuple[int, int]:
                u = d.name.upper()
                n = _norm_key(d.name)
                s_case = 1 if (case_u and case_u in u) else 0
                s_est = 1 if (est_norm and len(est_norm) >= 4 and est_norm in n) else 0
                return (s_case, s_est)

            matched_dirs.sort(key=_dir_score, reverse=True)

        docs: list[Path] = []
        seen_doc_keys: set[str] = set()
        for f in matched_files:
            fk = str(f)
            if fk not in seen_doc_keys:
                seen_doc_keys.add(fk)
                docs.append(f)
        for d in matched_dirs:
            for f in _collect_docx_in_dir(d):
                fk = str(f)
                if fk not in seen_doc_keys:
                    seen_doc_keys.add(fk)
                    docs.append(f)
        return docs

    def scan_docx_cached(self, docx_path: Path) -> dict[str, dict[str, Any]]:
        key = str(docx_path)
        if key not in self._doc_scan_cache:
            self._doc_scan_cache[key] = inspect_referral_docx(docx_path)
        return self._doc_scan_cache[key]


# ── Persistent Completed Referral Registry + Backup / Restore ────────────────


class CompletedReferralStore:
    """Thread-safe JSON store for confirmed completed (Referral, Tree ID) pairs.

    Stored under store_dir/completed_referrals.json with server-side backups in
    store_dir/completed_referrals_backups/.
    """

    SCHEMA_VERSION = 1
    MAX_AUTO_BACKUPS = 50

    def __init__(self, store_dir: Path):
        self.store_dir = store_dir
        self.store_dir.mkdir(parents=True, exist_ok=True)
        self.data_file = self.store_dir / "completed_referrals.json"
        self.backups_dir = self.store_dir / "completed_referrals_backups"
        self.backups_dir.mkdir(parents=True, exist_ok=True)
        self._lock = threading.Lock()

    def _load_unlocked(self) -> dict[str, dict[str, Any]]:
        if not self.data_file.is_file():
            return {}
        try:
            raw = json.loads(self.data_file.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            return {}
        if isinstance(raw, dict):
            entries = raw.get("entries")
            if isinstance(entries, dict):
                return {str(k): dict(v) for k, v in entries.items() if isinstance(v, dict)}
        return {}

    def _save_unlocked(self, entries: dict[str, dict[str, Any]]) -> None:
        payload = {
            "schema_version": self.SCHEMA_VERSION,
            "updated_at": _now_str(),
            "count": len(entries),
            "entries": entries,
        }
        _atomic_write_json(self.data_file, payload)

    def _create_backup_unlocked(
        self,
        entries: dict[str, dict[str, Any]],
        *,
        kind: str = "manual",
        reason: str = "",
        actor: str = "",
    ) -> dict[str, Any]:
        safe_reason = re.sub(r"[^A-Za-z0-9_\-]+", "_", reason).strip("_")[:32]
        slug = _timestamp_slug()
        suffix = f"_{safe_reason}" if safe_reason else ""
        base_name = f"completed_referrals_{kind}_{slug}{suffix}.json"
        backup_path = self.backups_dir / base_name
        seq = 1
        while backup_path.exists():
            seq += 1
            backup_path = self.backups_dir / f"completed_referrals_{kind}_{slug}{suffix}_{seq}.json"

        created_at = _now_str()
        payload = {
            "schema_version": self.SCHEMA_VERSION,
            "backup_kind": kind,
            "reason": reason or kind,
            "created_at": created_at,
            "actor": actor,
            "count": len(entries),
            "entries": entries,
        }
        _atomic_write_json(backup_path, payload)
        self._prune_auto_backups_unlocked()
        try:
            size_bytes = backup_path.stat().st_size
        except OSError:
            size_bytes = 0
        return {
            "filename": backup_path.name,
            "kind": kind,
            "reason": payload["reason"],
            "created_at": created_at,
            "actor": actor,
            "count": len(entries),
            "size_bytes": size_bytes,
        }

    def _prune_auto_backups_unlocked(self) -> None:
        auto_files = sorted(
            (p for p in self.backups_dir.glob("completed_referrals_auto_*.json") if p.is_file()),
            key=lambda p: p.stat().st_mtime if p.exists() else 0.0,
            reverse=True,
        )
        for old in auto_files[self.MAX_AUTO_BACKUPS :]:
            try:
                old.unlink(missing_ok=True)
            except OSError:
                pass

    @staticmethod
    def _sanitize_entry(key: str, raw: dict[str, Any]) -> dict[str, Any] | None:
        tree_id = normalize_tree_id(str(raw.get("tree_id") or ""))
        item_no = normalize_item_no(raw.get("item_no") or "")
        case_no = str(raw.get("case_no") or "").strip()
        canonical_key = make_referral_entry_key(item_no, case_no, tree_id) or str(key).strip().upper()
        if "|" not in canonical_key or not tree_id:
            return None
        comp_raw = str(raw.get("completion_date") or "").strip()
        comp_parsed = parse_date_flexible(comp_raw)
        comp_iso = comp_parsed.isoformat() if comp_parsed else ""
        mtime_date_raw = str(raw.get("doc_mtime_date") or "").strip()
        mtime_parsed = parse_date_flexible(mtime_date_raw)
        mtime_date_iso = mtime_parsed.isoformat() if mtime_parsed else ""
        return {
            "key": canonical_key,
            "item_no": item_no,
            "case_no": case_no,
            "estate": str(raw.get("estate") or "").strip(),
            "tree_id": tree_id,
            "completion_date": comp_iso,
            "doc_name": str(raw.get("doc_name") or "").strip(),
            "doc_path": str(raw.get("doc_path") or "").strip(),
            "doc_mtime": str(raw.get("doc_mtime") or "").strip(),
            "doc_mtime_date": mtime_date_iso,
            "mitigation": str(raw.get("mitigation") or "").strip(),
            "source": str(raw.get("source") or "word_after_photo").strip(),
            "detected_at": str(raw.get("detected_at") or _now_str()).strip(),
            "detected_by": str(raw.get("detected_by") or "").strip(),
        }

    def count(self) -> int:
        with self._lock:
            return len(self._load_unlocked())

    def get(self, key: str) -> dict[str, Any] | None:
        norm_key = (key or "").strip().upper()
        if not norm_key:
            return None
        with self._lock:
            entries = self._load_unlocked()
            val = entries.get(norm_key)
            return dict(val) if val else None

    def list_entries(self, query: str = "") -> list[dict[str, Any]]:
        q = (query or "").strip().lower()
        with self._lock:
            entries = list(self._load_unlocked().values())
        if q:
            def _matches(e: dict[str, Any]) -> bool:
                hay = " ".join(
                    str(e.get(f, "") or "")
                    for f in ("key", "item_no", "case_no", "tree_id", "estate", "doc_name", "completion_date", "mitigation", "source")
                ).lower()
                return q in hay

            entries = [e for e in entries if _matches(e)]
        entries.sort(key=lambda e: (str(e.get("detected_at") or ""), str(e.get("key") or "")), reverse=True)
        return entries

    def record_many(self, new_entries: list[dict[str, Any]]) -> int:
        """Insert or enrich entries atomically; returns number of newly added keys."""
        if not new_entries:
            return 0
        added = 0
        changed = False
        with self._lock:
            entries = self._load_unlocked()
            for raw in new_entries:
                sanitized = self._sanitize_entry(str(raw.get("key") or ""), raw)
                if not sanitized:
                    continue
                k = sanitized["key"]
                existing = entries.get(k)
                if existing is None:
                    entries[k] = sanitized
                    added += 1
                    changed = True
                else:
                    # Enrich missing fields (e.g., if completion_date or estate was previously blank)
                    updated = dict(existing)
                    for field_name in ("completion_date", "case_no", "estate", "doc_name", "doc_path", "doc_mtime", "doc_mtime_date", "mitigation"):
                        if not updated.get(field_name) and sanitized.get(field_name):
                            updated[field_name] = sanitized[field_name]
                            changed = True
                    entries[k] = updated
            if changed:
                self._save_unlocked(entries)
        return added

    def delete_entry(self, key: str, *, actor: str = "") -> tuple[bool, str]:
        """Delete one entry after creating an automatic server backup."""
        norm_key = (key or "").strip().upper()
        with self._lock:
            entries = self._load_unlocked()
            if norm_key not in entries:
                return False, ""
            bak = self._create_backup_unlocked(entries, kind="auto", reason="before_delete", actor=actor)
            del entries[norm_key]
            self._save_unlocked(entries)
            return True, bak["filename"]

    def clear_all(self, *, actor: str = "") -> tuple[int, str]:
        """Clear all entries after creating an automatic server backup."""
        with self._lock:
            entries = self._load_unlocked()
            removed = len(entries)
            if removed == 0:
                return 0, ""
            bak = self._create_backup_unlocked(entries, kind="auto", reason="before_clear", actor=actor)
            self._save_unlocked({})
            return removed, bak["filename"]

    def create_backup(self, *, reason: str = "manual", actor: str = "") -> dict[str, Any]:
        with self._lock:
            entries = self._load_unlocked()
            return self._create_backup_unlocked(entries, kind="manual", reason=reason, actor=actor)

    def export_payload(self, *, actor: str = "") -> dict[str, Any]:
        with self._lock:
            entries = self._load_unlocked()
        return {
            "schema_version": self.SCHEMA_VERSION,
            "exported_at": _now_str(),
            "exported_by": actor,
            "count": len(entries),
            "entries": entries,
        }

    def list_backups(self) -> list[dict[str, Any]]:
        items: list[dict[str, Any]] = []
        with self._lock:
            files = sorted(
                (p for p in self.backups_dir.glob("*.json") if p.is_file()),
                key=lambda p: p.stat().st_mtime if p.exists() else 0.0,
                reverse=True,
            )
            for p in files:
                try:
                    st = p.stat()
                    meta = json.loads(p.read_text(encoding="utf-8"))
                    entries = meta.get("entries") if isinstance(meta, dict) else {}
                    cnt = len(entries) if isinstance(entries, dict) else 0
                    items.append(
                        {
                            "filename": p.name,
                            "kind": str(meta.get("backup_kind") or ("auto" if "_auto_" in p.name else "manual")),
                            "reason": str(meta.get("reason") or ""),
                            "created_at": str(
                                meta.get("created_at")
                                or datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M:%S")
                            ),
                            "actor": str(meta.get("actor") or ""),
                            "count": cnt,
                            "size_bytes": st.st_size,
                        }
                    )
                except (OSError, json.JSONDecodeError):
                    continue
        return items

    def get_backup_path(self, filename: str) -> Path | None:
        safe = Path(filename).name
        if not safe or safe != filename or not BACKUP_FILENAME_RE.fullmatch(safe):
            return None
        cand = (self.backups_dir / safe).resolve()
        try:
            cand.relative_to(self.backups_dir.resolve())
        except ValueError:
            return None
        return cand if cand.is_file() else None

    def restore_from_payload(
        self,
        payload: Any,
        *,
        mode: str = "merge",
        actor: str = "",
        source_label: str = "upload",
    ) -> dict[str, Any]:
        """Validate and restore entries from a backup JSON object ('merge' or 'replace')."""
        if mode not in ("merge", "replace"):
            raise ValueError("還原模式只支援 merge（合併）或 replace（覆蓋）")
        if not isinstance(payload, dict):
            raise ValueError("備份檔格式錯誤：必須為 JSON 物件")

        raw_entries = payload.get("entries")
        parsed_items: list[tuple[str, dict[str, Any]]] = []
        if isinstance(raw_entries, dict):
            for k, v in raw_entries.items():
                if isinstance(v, dict):
                    parsed_items.append((str(k), v))
        elif isinstance(raw_entries, list):
            for v in raw_entries:
                if isinstance(v, dict):
                    parsed_items.append((str(v.get("key") or ""), v))
        else:
            raise ValueError("備份檔缺少有效的 entries 欄位")

        incoming: dict[str, dict[str, Any]] = {}
        for k, v in parsed_items:
            sanitized = self._sanitize_entry(k, v)
            if sanitized:
                incoming[sanitized["key"]] = sanitized

        with self._lock:
            current = self._load_unlocked()
            pre_bak_name = ""
            if current:
                pre_bak = self._create_backup_unlocked(
                    current,
                    kind="auto",
                    reason=f"before_restore_{mode}",
                    actor=actor,
                )
                pre_bak_name = pre_bak["filename"]

            if mode == "replace":
                merged = dict(incoming)
            else:
                merged = dict(current)
                for k, v in incoming.items():
                    if k not in merged:
                        merged[k] = v
                    else:
                        # Fill any missing fields from backup
                        upd = dict(merged[k])
                        for fn in ("completion_date", "case_no", "estate", "doc_name", "doc_path", "doc_mtime", "doc_mtime_date", "mitigation"):
                            if not upd.get(fn) and v.get(fn):
                                upd[fn] = v[fn]
                        merged[k] = upd

            self._save_unlocked(merged)

        return {
            "mode": mode,
            "source": source_label,
            "incoming_count": len(incoming),
            "total_count": len(merged),
            "pre_restore_backup": pre_bak_name,
        }

    def restore_from_backup_file(
        self,
        filename: str,
        *,
        mode: str = "merge",
        actor: str = "",
    ) -> dict[str, Any]:
        bpath = self.get_backup_path(filename)
        if not bpath:
            raise FileNotFoundError("找不到指定的備份檔")
        try:
            payload = json.loads(bpath.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as exc:
            raise ValueError(f"無法讀取備份檔：{exc}") from exc
        return self.restore_from_payload(payload, mode=mode, actor=actor, source_label=bpath.name)


# ── 3-Layer Referral Completion Evaluator ────────────────────────────────────


@dataclass
class ReferralEvalResult:
    active_referrals: list[ReferralRecord] = field(default_factory=list)
    ignored_referrals: list[dict[str, Any]] = field(default_factory=list)
    uncertain_notes: list[str] = field(default_factory=list)
    newly_recorded_count: int = 0


def _ref_label(rec: ReferralRecord) -> str:
    if rec.item_no and rec.case_no:
        return f"{rec.item_no} ({rec.case_no})"
    return rec.item_no or rec.case_no or "Referral"


def _is_completed_before_target(
    comp_date: date | None,
    fallback_mtime_date: date | None,
    target_date: date,
) -> tuple[bool, str]:
    """Return (should_ignore_for_target_date, caution_note_if_not_ignored)."""
    if comp_date is not None:
        if comp_date < target_date:
            return True, ""
        if comp_date == target_date:
            return False, f"完工日 {format_date_dmy(comp_date)} 與本次工作日期相同，維持 Referral"
        return False, f"完工日 {format_date_dmy(comp_date)} 晚於本次工作日期，維持 Referral"
    if fallback_mtime_date is not None and fallback_mtime_date < target_date:
        return True, ""
    return False, "Word 已有 After 相片但未填完工日，請人工確認"


def evaluate_tree_referrals(
    *,
    tree_id: str,
    ref_matches: list[ReferralRecord],
    target_date: date,
    folder_index: ReferralCaseFolderIndex | None,
    store: CompletedReferralStore | None,
    detected_by: str = "",
    deadline: float | None = None,
) -> ReferralEvalResult:
    """Evaluate all Excel Referral matches for one tree against a target work date."""
    res = ReferralEvalResult()
    if not tree_id or not ref_matches:
        return res

    tid = normalize_tree_id(tree_id)
    for rec in ref_matches:
        label = _ref_label(rec)
        ref_date = parse_date_flexible(rec.date_of_referral)
        insp_date = parse_date_flexible(rec.actual_inspection_date)
        entry_key = make_referral_entry_key(rec.item_no, rec.case_no, tid)

        # Layer 0: Future Referral issued AFTER the target work date must not exclude historical Routine pruning
        if ref_date is not None and ref_date > target_date:
            res.ignored_referrals.append(
                {
                    "key": entry_key,
                    "label": label,
                    "item_no": rec.item_no,
                    "case_no": rec.case_no,
                    "source": "future_referral",
                    "completion_date": "",
                    "reason": f"Referral 發出日期（{format_date_dmy(ref_date)}）晚於工作日，保留於 Routine",
                }
            )
            continue

        # Layer 1: Excel Actual Completion Date / N/A / Submitted Completion Report
        excel_comp_raw = (rec.actual_completion_date or "").strip()
        excel_comp_date = parse_date_flexible(excel_comp_raw)
        if excel_comp_date is not None:
            if excel_comp_date < target_date:
                res.ignored_referrals.append(
                    {
                        "key": entry_key,
                        "label": label,
                        "item_no": rec.item_no,
                        "case_no": rec.case_no,
                        "source": "excel",
                        "completion_date": excel_comp_date.isoformat(),
                        "reason": f"Excel 已標記完工（{format_date_dmy(excel_comp_date)}）",
                    }
                )
                continue
            else:
                res.active_referrals.append(rec)
                continue

        if excel_comp_raw.upper() in ("N/A", "NA", "NIL", "NONE"):
            anchor = insp_date or ref_date
            if anchor is not None and anchor < target_date:
                res.ignored_referrals.append(
                    {
                        "key": entry_key,
                        "label": label,
                        "item_no": rec.item_no,
                        "case_no": rec.case_no,
                        "source": "excel_na",
                        "completion_date": "",
                        "reason": "Excel 完工欄標記 N/A（無須修剪／已轉介處理）",
                    }
                )
                continue

        if is_excel_recommendation_no_mitigation(rec.recommendation):
            mit_snippet = _short_mitigation(rec.recommendation)
            res.ignored_referrals.append(
                {
                    "key": entry_key,
                    "label": label,
                    "item_no": rec.item_no,
                    "case_no": rec.case_no,
                    "source": "excel_no_mitigation",
                    "completion_date": "",
                    "mitigation": rec.recommendation,
                    "reason": f"Excel 建議無須承辦商施工（{mit_snippet}），不屬此 Referral",
                }
            )
            continue

        # Layer 2: Persistent Completed / Non-Actionable Referral Cache
        cached = store.get(entry_key) if (store and entry_key) else None
        if cached is not None:
            if cached.get("source") == "word_no_mitigation":
                mit_snippet = _short_mitigation(cached.get("mitigation", ""))
                mit_note = f"（{mit_snippet}）" if mit_snippet else ""
                res.ignored_referrals.append(
                    {
                        "key": entry_key,
                        "label": label,
                        "item_no": rec.item_no,
                        "case_no": rec.case_no,
                        "source": "cache",
                        "completion_date": "",
                        "doc_name": cached.get("doc_name", ""),
                        "mitigation": cached.get("mitigation", ""),
                        "reason": f"名單記錄無須承辦商施工{mit_note}，不屬此 Referral",
                    }
                )
                continue
            c_date = parse_date_flexible(cached.get("completion_date", ""))
            m_date = parse_date_flexible(cached.get("doc_mtime_date", ""))
            should_ignore, caution = _is_completed_before_target(c_date, m_date, target_date)
            if should_ignore:
                date_note = (
                    f"完工日 {format_date_dmy(c_date)}"
                    if c_date
                    else f"檔案日期 {format_date_dmy(m_date)}"
                )
                res.ignored_referrals.append(
                    {
                        "key": entry_key,
                        "label": label,
                        "item_no": rec.item_no,
                        "case_no": rec.case_no,
                        "source": "cache",
                        "completion_date": c_date.isoformat() if c_date else "",
                        "doc_name": cached.get("doc_name", ""),
                        "reason": f"名單記錄已完工（{date_note}，{cached.get('doc_name') or 'Word After 相片'}）",
                    }
                )
                continue
            else:
                res.active_referrals.append(rec)
                if caution:
                    res.uncertain_notes.append(f"{label}：{caution}")
                continue

        # Layer 3: On-demand scan of Referral Case Word (.docx) under #Referral List
        word_match: dict[str, Any] | None = None
        if folder_index and folder_index.has_roots:
            if deadline is not None and time.monotonic() > deadline:
                res.uncertain_notes.append(f"{label}：內網 Word 檢查逾時略過，請重新讀取或人工確認")
            else:
                candidates = folder_index.find_candidate_docx_files(rec)
                for doc_path in candidates:
                    if deadline is not None and time.monotonic() > deadline:
                        res.uncertain_notes.append(f"{label}：內網 Word 檢查逾時略過，請重新讀取或人工確認")
                        break
                    scanned_trees = folder_index.scan_docx_cached(doc_path)
                    if not scanned_trees:
                        continue
                    if tid in scanned_trees:
                        word_match = scanned_trees[tid]
                        # Persist ALL completed / no-mitigation trees discovered in this confirmed Referral Word
                        if store is not None:
                            batch: list[dict[str, Any]] = []
                            for found_tid, info in scanned_trees.items():
                                k = make_referral_entry_key(rec.item_no, rec.case_no, found_tid)
                                if not k:
                                    continue
                                is_no_mit = bool(info.get("no_mitigation")) and not bool(info.get("has_after_photo"))
                                batch.append(
                                    {
                                        "key": k,
                                        "item_no": rec.item_no,
                                        "case_no": rec.case_no,
                                        "estate": rec.estate,
                                        "tree_id": found_tid,
                                        "completion_date": "" if is_no_mit else info.get("completion_date", ""),
                                        "doc_name": info.get("doc_name", doc_path.name),
                                        "doc_path": info.get("doc_path", str(doc_path)),
                                        "doc_mtime": info.get("doc_mtime", ""),
                                        "doc_mtime_date": info.get("doc_mtime_date", ""),
                                        "mitigation": info.get("mitigation", ""),
                                        "source": "word_no_mitigation" if is_no_mit else "word_after_photo",
                                        "detected_at": _now_str(),
                                        "detected_by": detected_by,
                                    }
                                )
                            res.newly_recorded_count += store.record_many(batch)
                        break

        if word_match is not None:
            if word_match.get("no_mitigation") and not word_match.get("has_after_photo"):
                mit_snippet = _short_mitigation(word_match.get("mitigation", ""))
                res.ignored_referrals.append(
                    {
                        "key": entry_key,
                        "label": label,
                        "item_no": rec.item_no,
                        "case_no": rec.case_no,
                        "source": "word_no_mitigation",
                        "completion_date": "",
                        "doc_name": word_match.get("doc_name", ""),
                        "mitigation": word_match.get("mitigation", ""),
                        "reason": f"Word 標記無須承辦商施工（{mit_snippet}），不屬此 Referral",
                    }
                )
                continue
            w_date = parse_date_flexible(word_match.get("completion_date", ""))
            m_date = parse_date_flexible(word_match.get("doc_mtime_date", ""))
            should_ignore, caution = _is_completed_before_target(w_date, m_date, target_date)
            if should_ignore:
                date_note = (
                    f"完工日 {format_date_dmy(w_date)}"
                    if w_date
                    else f"檔案日期 {format_date_dmy(m_date)}"
                )
                res.ignored_referrals.append(
                    {
                        "key": entry_key,
                        "label": label,
                        "item_no": rec.item_no,
                        "case_no": rec.case_no,
                        "source": "word_after_photo",
                        "completion_date": w_date.isoformat() if w_date else "",
                        "doc_name": word_match.get("doc_name", ""),
                        "reason": f"偵測到 Word 已有 After 相片（{date_note}，已加入忽略名單）",
                    }
                )
                continue
            else:
                res.active_referrals.append(rec)
                if caution:
                    res.uncertain_notes.append(f"{label}：{caution}")
                continue

        # Fallback: Excel Submitted Completion Report = Y (no date in Excel or Word)
        sub_flag = (rec.submitted_completion_report or "").strip().upper()
        if sub_flag in ("Y", "YES") and ref_date is not None and ref_date < target_date:
            res.ignored_referrals.append(
                {
                    "key": entry_key,
                    "label": label,
                    "item_no": rec.item_no,
                    "case_no": rec.case_no,
                    "source": "excel_submitted",
                    "completion_date": "",
                    "reason": "Excel 已標記提交完工報告（Y）",
                }
            )
            continue

        # Otherwise still an active referral!
        res.active_referrals.append(rec)

    return res
