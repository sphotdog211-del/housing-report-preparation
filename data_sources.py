"""Data loaders for Housing Report Preparation (Form 3 Routine Completion).

Reads:
1. Referral SummaryTable (*.xlsx): '總' sheet + 'KE, KWS 分佈' estate mapping.
2. Daily Attendance Excel (ALL attendance GA.xlsx): monthly sheets with
   date, estate, and per-tree mitigation annotations.
3. TRAM Tree Data Excel (TRAM/<PREFIX>/export_report_*.xlsx): species,
   Aggregated DBH (mm), Height (m), Crown Spread (m).
4. Photo folder cross-check:
   <photo_root>/<YYYY-MM月>/<YYYYMMDD>/<中文邨名[ 簡寫]>/<TreeID 工項[ KSxxxx]>

All Excel reads copy the source workbook to a temporary file first so network
files on a shared server/NAS are never locked while colleagues are editing.
"""

from __future__ import annotations

import csv
from difflib import SequenceMatcher
import os
import re
import shutil
import tempfile
import threading
import time
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

import openpyxl

TREE_ID_RE = re.compile(r"\b([A-Z][A-Z0-9]{0,5}(?:/[A-Z0-9]{1,5})?-[A-Z]\d{2,5})\b", re.IGNORECASE)
KS_REF_RE = re.compile(r"\b(KS\d{3,6})\b", re.IGNORECASE)
DATE_IN_NAME_RE = re.compile(r"(20\d{6})")

_CACHE_LOCK = threading.Lock()
_REFERRAL_XLSX_CACHE: dict[tuple[str, int, int], tuple[dict[str, list["ReferralRecord"]], "EstateRegistry"]] = {}
_TRAM_XLSX_CACHE: dict[tuple[str, int, int], dict[str, dict[str, str]]] = {}
_TRAM_TREE_CACHE: dict[tuple[str, int], tuple[float, list[tuple[Path, int]], list[tuple[int, str, Path]]]] = {}
_TRAM_TREE_TTL_S = 60.0

_SKIP_NON_ESTATE_SUBDIRS = (
    "photo",
    "photos",
    "image",
    "images",
    "pic",
    "pics",
    "相片",
    "照片",
    "backup",
    "archive",
    "temp",
    "tmp",
    "recycle",
)
_ESTATE_LEAF_HINTS = ("estate", "court", "garden", "邨", "苑")


def _is_skippable_photo_subdir(name: str) -> bool:
    low = name.strip().lower()
    return any(kw == low or kw in low for kw in _SKIP_NON_ESTATE_SUBDIRS)


def _looks_like_estate_leaf(name: str) -> bool:
    """Return True if folder name already represents a specific estate (so we don't crawl inside it for other estates)."""
    low = name.strip().lower()
    if any(h in low for h in _ESTATE_LEAF_HINTS):
        return True
    # Pure estate code folder like 'CSWE', 'CO', 'HPMG', 'H-HC' (not region 'KE'/'KWS')
    u = name.strip().upper()
    if u not in ("KE", "KWS", "KW", "HK", "NT", "TRAM", "PDF", "CAD", "PLAN", "PLANS", "EXCEL", "DATA"):
        if re.fullmatch(r"[A-Z]{2,6}(?:[-_][A-Z0-9]{1,4})?", u) and not re.fullmatch(r"20\d{2}", u):
            return True
    return False


def _file_sig(path: Path) -> tuple[str, int, int] | None:
    try:
        st = path.stat()
        return (str(path.resolve()), st.st_mtime_ns, st.st_size)
    except OSError:
        return None

# Mitigation keywords that disqualify a tree from being a Routine (pure 修) case
NON_PRUNING_KEYWORDS = (
    "斬",
    "起樹頭",
    "批平",
    "噴藥",
    "除蟲",
    "扶樹",
    "扶正",
    "扶",
    "填泥",
    "拆威也",
    "拉帆布",
    "包膠紙",
    "皺紋膠紙",
    "移除",
    "removal",
    "pesticide",
    "staking",
    "stump",
)


_CJK_VARIANT_TABLE = str.maketrans(
    {
        "寳": "寶",
        "臺": "台",
        "峯": "峰",
        "啓": "啟",
        "滙": "匯",
        "衞": "衛",
        "裏": "裡",
        "恒": "恆",
        "羣": "群",
        "綫": "線",
        "着": "著",
        "佔": "占",
        "爲": "為",
        "眞": "真",
        "村": "邨",
    }
)


def normalize_cjk_variants(text: str) -> str:
    """Normalize common HK Traditional Chinese variant glyphs (e.g. '寳達邨' -> '寶達邨')."""
    return (text or "").strip().translate(_CJK_VARIANT_TABLE)


def _norm_key(text: str) -> str:
    """Normalize estate/tree names for fuzzy matching."""
    s = normalize_cjk_variants(text).lower()
    s = re.sub(r"\(.*?\)", "", s)
    s = re.sub(r"[^a-z0-9\u4e00-\u9fff]+", "", s)
    return s


def normalize_tree_id(raw: str) -> str:
    """Return canonical uppercase Tree ID like 'CSWE-T0061'."""
    s = (raw or "").strip().upper()
    s = re.sub(r"\s+", "", s)
    return s


def tree_id_match_key(raw: str) -> str:
    """Canonical comparison key ignoring prefix slashes (e.g. 'H/YME-T0001' == 'HYME-T0001')."""
    return normalize_tree_id(raw).replace("/", "")


def _parse_excel_date(val: Any) -> date | None:
    if val is None or val == "":
        return None
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    if isinstance(val, (int, float)):
        if 30000 <= val <= 80000:
            return date(1899, 12, 30) + timedelta(days=int(val))
        return None
    s = str(val).strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%d/%m/%Y", "%Y%m%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def _format_number(val: Any) -> str:
    if val is None or val == "":
        return ""
    if isinstance(val, (int, float)):
        if float(val).is_integer():
            return str(int(val))
        return f"{float(val):.2f}".rstrip("0").rstrip(".")
    s = str(val).strip()
    try:
        f = float(s)
        if f.is_integer():
            return str(int(f))
        return f"{f:.2f}".rstrip("0").rstrip(".")
    except ValueError:
        return s


def split_paths(raw: str) -> list[str]:
    """Split a multi-line or semicolon-separated path string into clean non-empty paths."""
    if not raw:
        return []
    parts: list[str] = []
    for line in raw.replace(";", "\n").splitlines():
        cleaned = line.strip().strip('"').strip("'")
        if cleaned and cleaned not in parts:
            parts.append(cleaned)
    return parts


def find_latest_excel(path_or_dir: str | Path, keyword: str = "") -> Path | None:
    """Resolve either a direct .xlsx path or the latest matching .xlsx in a directory."""
    if not path_or_dir:
        return None
    p = Path(path_or_dir)
    if p.is_file() and p.suffix.lower() in (".xlsx", ".xlsm"):
        return p
    if not p.is_dir():
        return None

    kw = keyword.lower().strip()
    candidates: list[Path] = []
    for child in p.iterdir():
        if not child.is_file():
            continue
        if child.name.startswith("~$"):
            continue
        if child.suffix.lower() not in (".xlsx", ".xlsm"):
            continue
        if kw and kw not in child.name.lower():
            continue
        candidates.append(child)

    if not candidates:
        return None

    def sort_key(f: Path) -> tuple[int, float]:
        m = DATE_IN_NAME_RE.search(f.name)
        date_num = int(m.group(1)) if m else 0
        try:
            mtime = f.stat().st_mtime
        except OSError:
            mtime = 0.0
        return (date_num, mtime)

    candidates.sort(key=sort_key, reverse=True)
    return candidates[0]


def _load_workbook_readonly_copy(xlsx_path: Path):
    """Copy workbook to a temp file and open read-only so shared files are never locked."""
    fd, tmp_name = tempfile.mkstemp(suffix=xlsx_path.suffix, prefix="f3_xlsx_")
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        shutil.copy2(xlsx_path, tmp_path)
        wb = openpyxl.load_workbook(tmp_path, data_only=True, read_only=True)
        return wb, tmp_path
    except Exception:
        tmp_path.unlink(missing_ok=True)
        raise


@dataclass
class EstateInfo:
    english_name: str
    chinese_name: str
    prefix: str
    region: str = ""
    pic: str = ""


def normalize_item_no(val: Any) -> str:
    """Normalize Referral Item No. (e.g. 3322.0 -> '3322', ' ks0002 ' -> 'KS0002')."""
    if val is None:
        return ""
    if isinstance(val, bool):
        return ""
    if isinstance(val, int):
        return str(val)
    if isinstance(val, float):
        if val.is_integer():
            return str(int(val))
        return str(val).strip()
    s = str(val).strip().upper()
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".", 1)[0]
    return s


@dataclass
class ReferralRecord:
    item_no: str
    date_of_referral: str
    estate: str
    case_no: str
    tree_no: str
    recommendation: str = ""
    actual_inspection_date: str = ""
    approval_date: str = ""
    actual_completion_date: str = ""
    submitted_completion_report: str = ""
    source_file: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "item_no": self.item_no,
            "date_of_referral": self.date_of_referral,
            "estate": self.estate,
            "case_no": self.case_no,
            "tree_no": self.tree_no,
            "recommendation": self.recommendation,
            "actual_inspection_date": self.actual_inspection_date,
            "approval_date": self.approval_date,
            "actual_completion_date": self.actual_completion_date,
            "submitted_completion_report": self.submitted_completion_report,
            "source_file": self.source_file,
        }


@dataclass
class AttendanceTreeItem:
    tree_id: str
    raw_text: str
    is_pure_pruning: bool
    non_routine_reason: str = ""
    note: str = ""
    has_no_tag: bool = False


@dataclass
class PhotoCheckResult:
    estate_folder_found: bool = False
    estate_folder_name: str = ""
    staff_done_mark: str = ""
    photo_trees: list[str] = field(default_factory=list)
    photo_ks_refs: dict[str, str] = field(default_factory=dict)
    missing_in_photos: list[str] = field(default_factory=list)
    extra_in_photos: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "estate_folder_found": self.estate_folder_found,
            "estate_folder_name": self.estate_folder_name,
            "staff_done_mark": self.staff_done_mark,
            "photo_trees": self.photo_trees,
            "photo_ks_refs": self.photo_ks_refs,
            "missing_in_photos": self.missing_in_photos,
            "extra_in_photos": self.extra_in_photos,
        }


class EstateRegistry:
    """Lookup table mapping English name, Chinese name, and Tree ID prefix."""

    def __init__(self, items: list[EstateInfo] | None = None):
        self.items: list[EstateInfo] = items or []
        self._by_prefix: dict[str, EstateInfo] = {}
        self._by_eng: dict[str, EstateInfo] = {}
        self._by_chi: dict[str, EstateInfo] = {}
        for item in self.items:
            if item.prefix:
                p_up = item.prefix.upper()
                self._by_prefix[p_up] = item
                p_noslash = p_up.replace("/", "")
                if p_noslash:
                    self._by_prefix.setdefault(p_noslash, item)
            if item.english_name:
                self._by_eng[_norm_key(item.english_name)] = item
            if item.chinese_name:
                self._by_chi[_norm_key(item.chinese_name)] = item

    def lookup(self, estate_name: str = "", tree_id: str = "") -> EstateInfo | None:
        if estate_name:
            k = _norm_key(estate_name)
            if k in self._by_eng:
                return self._by_eng[k]
            if k in self._by_chi:
                return self._by_chi[k]
            # Partial match fallback (e.g. "Housing Authority Headquarters" vs "Headquarter")
            for ek, info in self._by_eng.items():
                if ek and k and (ek in k or k in ek):
                    return info
        if tree_id and "-" in tree_id:
            prefix = tree_id.split("-", 1)[0].strip().upper()
            if prefix in self._by_prefix:
                return self._by_prefix[prefix]
            p_noslash = prefix.replace("/", "")
            if p_noslash in self._by_prefix:
                return self._by_prefix[p_noslash]
        return None


def load_referral_and_estates(
    xlsx_path: Path,
) -> tuple[dict[str, list[ReferralRecord]], EstateRegistry]:
    """Load Referral SummaryTable ('總' sheet) and estate map ('KE, KWS 分佈'), cached by mtime+size."""
    sig = _file_sig(xlsx_path)
    if sig is not None:
        with _CACHE_LOCK:
            cached = _REFERRAL_XLSX_CACHE.get(sig)
            if cached is not None:
                return cached
    wb, tmp_path = _load_workbook_readonly_copy(xlsx_path)
    referrals_by_tree: dict[str, list[ReferralRecord]] = {}
    estates: list[EstateInfo] = []

    try:
        # 1. Load '總' sheet (or first sheet)
        ref_sheet_name = "總" if "總" in wb.sheetnames else wb.sheetnames[0]
        ws = wb[ref_sheet_name]
        header_idx: dict[str, int] = {}
        for row in ws.iter_rows(values_only=True):
            row_strs = [str(c).strip() if c is not None else "" for c in row]
            if not header_idx:
                joined = " ".join(row_strs).lower()
                if "tree no" in joined and ("case no" in joined or "estate" in joined):
                    for idx, val in enumerate(row_strs):
                        vl = re.sub(r"\s+", " ", val.lower().replace("\n", " ")).strip()
                        if "item" in vl:
                            header_idx["item"] = idx
                        elif "date of referral" in vl:
                            header_idx["date_of_referral"] = idx
                        elif vl == "estate" or "estate" in vl:
                            header_idx.setdefault("estate", idx)
                        elif "case no" in vl:
                            header_idx["case_no"] = idx
                        elif "tree no" in vl:
                            header_idx["tree_no"] = idx
                        elif "recommendation" in vl:
                            header_idx["recommendation"] = idx
                        elif "actual" in vl and "inspection" in vl:
                            header_idx["actual_inspection_date"] = idx
                        elif "approval date" in vl:
                            header_idx["approval_date"] = idx
                        elif "actual" in vl and "completion" in vl:
                            header_idx["actual_completion_date"] = idx
                        elif "submitted" in vl and "completion" in vl:
                            header_idx["submitted_completion_report"] = idx
                continue

            t_idx = header_idx.get("tree_no")
            if t_idx is None or t_idx >= len(row):
                continue
            raw_tree = row[t_idx]
            if not raw_tree:
                continue

            def _cell_raw(key: str) -> Any:
                i = header_idx.get(key)
                if i is None or i >= len(row):
                    return None
                return row[i]

            def _cell_str(key: str) -> str:
                v = _cell_raw(key)
                if v is None:
                    return ""
                return str(v).strip()

            def _cell_date(key: str) -> str:
                v = _cell_raw(key)
                if v is None:
                    return ""
                d = _parse_excel_date(v)
                return d.strftime("%d/%m/%Y") if d else str(v).strip()

            # A cell may contain one or multiple Tree IDs
            found_ids = TREE_ID_RE.findall(str(raw_tree))
            if not found_ids:
                cleaned = normalize_tree_id(str(raw_tree))
                if cleaned:
                    found_ids = [cleaned]

            norm_item = normalize_item_no(_cell_raw("item"))
            for tid in found_ids:
                tid_norm = normalize_tree_id(tid)
                rec = ReferralRecord(
                    item_no=norm_item,
                    date_of_referral=_cell_date("date_of_referral"),
                    estate=_cell_str("estate"),
                    case_no=_cell_str("case_no"),
                    tree_no=tid_norm,
                    recommendation=_cell_str("recommendation"),
                    actual_inspection_date=_cell_date("actual_inspection_date"),
                    approval_date=_cell_str("approval_date"),
                    actual_completion_date=_cell_date("actual_completion_date"),
                    submitted_completion_report=_cell_str("submitted_completion_report"),
                    source_file=xlsx_path.name,
                )
                referrals_by_tree.setdefault(tid_norm, []).append(rec)

        # 2. Load 'KE, KWS 分佈' sheet if present
        est_sheet = next((s for s in wb.sheetnames if "分佈" in s or "distribution" in s.lower()), None)
        if est_sheet:
            ws_e = wb[est_sheet]
            for row in ws_e.iter_rows(values_only=True):
                if len(row) < 4:
                    continue
                eng = str(row[1]).strip() if row[1] is not None else ""
                chi = str(row[2]).strip() if row[2] is not None else ""
                prefix = str(row[3]).strip().upper() if row[3] is not None else ""
                region = str(row[4]).strip() if len(row) > 4 and row[4] is not None else ""
                pic = str(row[5]).strip() if len(row) > 5 and row[5] is not None else ""
                if not eng or not prefix or eng.lower() in ("estate", "english name"):
                    continue
                if not re.match(r"^[A-Z0-9/]{1,10}$", prefix):
                    continue
                estates.append(
                    EstateInfo(
                        english_name=eng,
                        chinese_name=chi,
                        prefix=prefix,
                        region=region,
                        pic=pic,
                    )
                )
    finally:
        wb.close()
        tmp_path.unlink(missing_ok=True)

    result = (referrals_by_tree, EstateRegistry(estates))
    if sig is not None:
        with _CACHE_LOCK:
            if len(_REFERRAL_XLSX_CACHE) > 16:
                _REFERRAL_XLSX_CACHE.clear()
            _REFERRAL_XLSX_CACHE[sig] = result
    return result


def parse_attendance_cell(raw_text: str) -> AttendanceTreeItem | None:
    """Parse a single tree cell from ALL attendance GA.xlsx."""
    text = (raw_text or "").strip()
    if not text:
        return None

    m = TREE_ID_RE.search(text)
    if not m:
        # Handle '沒有樹牌...' or similar untagged entries
        if any(kw in text for kw in ("無樹牌", "沒有樹牌", "冇樹牌", "旁")):
            return AttendanceTreeItem(
                tree_id="",
                raw_text=text,
                is_pure_pruning=False,
                non_routine_reason="無樹牌／需人工確認",
                note=text,
                has_no_tag=True,
            )
        return None

    tree_id = normalize_tree_id(m.group(1))
    # Remove the tree ID from text to inspect the mitigation & notes
    rest = text[m.end() :].strip()
    prefix_part = text[: m.start()].strip()

    # Extract parenthetical notes like (樹牌不見了) or (冇Attendance)
    notes = re.findall(r"[（(]([^）)]+)[）)]", text)
    note_str = "；".join(n.strip() for n in notes if n.strip())
    rest_clean = re.sub(r"[（(][^）)]+[）)]", " ", rest).strip()

    # Check for untagged markers outside parentheses
    if any(kw in (prefix_part + " " + rest_clean) for kw in ("無樹牌", "沒有樹牌", "冇樹牌", "旁")):
        return AttendanceTreeItem(
            tree_id=tree_id,
            raw_text=text,
            is_pure_pruning=False,
            non_routine_reason="無樹牌／旁樹需人工確認",
            note=note_str or text,
            has_no_tag=True,
        )

    # Check if any non-pruning keyword appears
    low = (rest_clean + " " + note_str).lower()
    for kw in NON_PRUNING_KEYWORDS:
        if kw in low:
            return AttendanceTreeItem(
                tree_id=tree_id,
                raw_text=text,
                is_pure_pruning=False,
                non_routine_reason=f"非純修剪工項（{rest_clean or kw}）",
                note=note_str,
            )

    # Pure pruning check: must contain '修' (or 'prun')
    if "修" in rest_clean or "prun" in rest_clean.lower():
        # Ensure there is no '+' combining another action
        if "+" in rest_clean or "＋" in rest_clean:
            return AttendanceTreeItem(
                tree_id=tree_id,
                raw_text=text,
                is_pure_pruning=False,
                non_routine_reason=f"複合工項（{rest_clean}）",
                note=note_str,
            )
        return AttendanceTreeItem(
            tree_id=tree_id,
            raw_text=text,
            is_pure_pruning=True,
            note=note_str,
        )

    # If no mitigation keyword at all (older sheets sometimes omit '修', newer 2026 sheets always write it)
    if not rest_clean:
        return AttendanceTreeItem(
            tree_id=tree_id,
            raw_text=text,
            is_pure_pruning=False,
            non_routine_reason="未標註工項（未見「修」）",
            note=note_str,
        )

    return AttendanceTreeItem(
        tree_id=tree_id,
        raw_text=text,
        is_pure_pruning=False,
        non_routine_reason=f"非純修剪工項（{rest_clean}）",
        note=note_str,
    )


def load_attendance_for_date(
    xlsx_path: Path,
    target_date: date,
) -> dict[str, list[AttendanceTreeItem]]:
    """Return {estate_name: [AttendanceTreeItem, ...]} for a specific date."""
    wb, tmp_path = _load_workbook_readonly_copy(xlsx_path)
    results: dict[str, list[AttendanceTreeItem]] = {}

    try:
        # Prioritize sheets matching target month/year, e.g., '10-2026GA'
        mm = f"{target_date.month:02d}"
        yyyy = str(target_date.year)
        preferred = [
            s for s in wb.sheetnames if f"{mm}-{yyyy}" in s or f"{target_date.month}-{yyyy}" in s
        ]
        sheets_to_check = preferred if preferred else list(reversed(wb.sheetnames[-6:]))

        for sname in sheets_to_check:
            ws = wb[sname]
            cur_date: date | None = None
            cur_estate: str = ""
            for row in ws.iter_rows(values_only=True):
                if not row:
                    continue
                col_a = row[0] if len(row) > 0 else None
                col_b = row[1] if len(row) > 1 else None

                parsed_a = _parse_excel_date(col_a)
                if parsed_a is not None:
                    cur_date = parsed_a
                    cur_estate = str(col_b).strip() if col_b is not None else ""
                elif col_b is not None and str(col_b).strip():
                    # New estate on the same date?
                    b_str = str(col_b).strip()
                    if b_str.lower() != "location":
                        cur_estate = b_str

                if cur_date != target_date or not cur_estate:
                    continue

                for cell in row[2:]:
                    if cell is None:
                        continue
                    item = parse_attendance_cell(str(cell))
                    if item is not None:
                        results.setdefault(cur_estate, []).append(item)
    finally:
        wb.close()
        tmp_path.unlink(missing_ok=True)

    return results


def list_recent_attendance_dates(xlsx_path: Path, limit: int = 45) -> list[str]:
    """Return recent dates (YYYY-MM-DD, newest first) present in ALL attendance GA.xlsx."""
    wb, tmp_path = _load_workbook_readonly_copy(xlsx_path)
    dates_set: set[date] = set()
    try:
        for sname in wb.sheetnames[-4:]:
            ws = wb[sname]
            for row in ws.iter_rows(max_col=1, values_only=True):
                if not row:
                    continue
                d = _parse_excel_date(row[0])
                if d is not None:
                    dates_set.add(d)
    finally:
        wb.close()
        tmp_path.unlink(missing_ok=True)
    return [d.strftime("%Y-%m-%d") for d in sorted(dates_set, reverse=True)[:limit]]


def resolve_estates_csv_path(csv_path: Path | None = None) -> Path:
    """Resolve the shared estates.csv path (INTRANET_DATA_DIR/shared/estates.csv when running under CK Workspace).

    If the shared file does not exist yet, it is atomically seeded from the built-in estates.csv
    so both Housing Work Order and Form 3 Routine Report immediately share the same lookup table.
    """
    if csv_path is not None:
        return csv_path
    builtin = Path(__file__).resolve().parent / "estates.csv"
    env_estates = os.environ.get("HOUSING_ESTATES_PATH", "").strip()
    if env_estates:
        return Path(env_estates)
    data_root = os.environ.get("INTRANET_DATA_DIR", "").strip()
    if data_root:
        shared_csv = Path(data_root) / "shared" / "estates.csv"
        if not shared_csv.is_file() and builtin.is_file():
            try:
                shared_csv.parent.mkdir(parents=True, exist_ok=True)
                tmp_path = shared_csv.with_name(f".estates.{os.getpid()}.{id(shared_csv):x}.tmp")
                tmp_path.write_bytes(builtin.read_bytes())
                try:
                    os.replace(tmp_path, shared_csv)
                except OSError:
                    tmp_path.unlink(missing_ok=True)
            except OSError:
                return builtin
        if shared_csv.is_file():
            return shared_csv
    return builtin


def load_estates_csv(csv_path: Path | None = None) -> list[EstateInfo]:
    """Load shared or built-in estates.csv (english, chinese, code) as baseline estate registry."""
    path = resolve_estates_csv_path(csv_path)
    if not path.is_file():
        return []
    items: list[EstateInfo] = []
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        for row in reader:
            eng = (row.get("english") or "").strip()
            chi = (row.get("chinese") or "").strip()
            code = (row.get("code") or "").strip().upper()
            if eng or chi or code:
                items.append(EstateInfo(english_name=eng, chinese_name=chi, prefix=code))
    return items


def _code_variants(estate_prefix: str) -> list[str]:
    """Return folder-safe code variants, e.g. 'H/PMG' -> ['H/PMG', 'HPMG', 'H-PMG', 'H_PMG', 'H PMG', 'PMG']."""
    raw = (estate_prefix or "").strip().upper()
    if not raw:
        return []
    variants = [raw]
    if "/" in raw:
        variants.extend(
            [
                raw.replace("/", ""),
                raw.replace("/", "-"),
                raw.replace("/", "_"),
                raw.replace("/", " "),
                raw.split("/")[-1],
            ]
        )
    elif raw.startswith("H") and len(raw) >= 3:
        # Handle folders named H-PMG / H_PMG / PMG when prefix came from HPMG
        tail = raw[1:]
        variants.extend([f"H/{tail}", f"H-{tail}", f"H_{tail}"])
    return list(dict.fromkeys(v for v in variants if v))


_ESTATE_QUALIFIER_RE = re.compile(
    r"\b(north|south|east|west|upper|lower|phase\s*\d+|phases?\s*[\d,]+|excluding)\b",
    re.IGNORECASE,
)


def _extract_estate_qualifiers(text: str) -> set[str]:
    """Extract directional/phase qualifiers (normalizing common typo 'pharse' -> 'phase')."""
    s = re.sub(r"\bpharse\b", "phase", (text or "").lower())
    return {m.group(1).replace(" ", "") for m in _ESTATE_QUALIFIER_RE.finditer(s)}


def _core_english_estate_name(text: str) -> str:
    """Strip leading numbering, parenthetical notes, generic suffixes, and qualifiers for fuzzy matching."""
    s = (text or "").strip().lower()
    s = re.sub(r"^\d+[\.\-_\s]+", "", s)
    s = re.sub(r"\(.*?\)", " ", s)
    s = re.sub(r"\b(estate|court|house|garden|est|crt|north|south|east|west|upper|lower)\b", " ", s)
    return re.sub(r"[^a-z0-9]+", "", s)


def _folder_matches_estate(
    folder_name: str,
    code_variants: list[str],
    eng_norm: str,
    chi_clean: str,
    *,
    eng_raw: str = "",
) -> tuple[int, float]:
    """Return (priority_score, similarity_ratio) where lower score is better and 0 = no match."""
    name = folder_name.strip()
    if not name or name.startswith(".") or name.startswith("~"):
        return (0, 0.0)
    name_u = name.upper()
    name_norm = _norm_key(name)

    # 1. Exact code match (e.g. 'CSWE', 'CO', 'H-HC', 'HPMG')
    for code in code_variants:
        if name_u == code:
            return (1, 1.0)

    # 2. Exact normalized English name or Chinese name match
    if eng_norm and name_norm == eng_norm:
        return (2, 1.0)
    if chi_clean and name == chi_clean:
        return (2, 1.0)

    # 3. Folder name contains code as a standalone token (e.g. 'CSWE 長沙灣邨', '02_CSWE', 'CSWE-2024')
    for code in code_variants:
        if len(code) >= 2 and re.search(rf"(?:^|[^A-Z0-9]){re.escape(code)}(?:[^A-Z0-9]|$)", name_u):
            return (3, 1.0)

    # 4. Folder name contains full Chinese estate name (e.g. '02 長沙灣邨', '長沙灣邨 (CSWE)')
    if chi_clean and len(chi_clean) >= 2 and chi_clean in name:
        return (4, 1.0)

    # 5. Folder name contains normalized English estate name (e.g. 'Cheung Sha Wan Estate 2024')
    if eng_norm and len(eng_norm) >= 6 and eng_norm in name_norm:
        return (5, 1.0)

    # 6. Safe fuzzy English name match for spelling/romanization variants (e.g. 'Lei Cheng UK Estate' <-> 'Lei Cheong Uk Estate')
    # Guards: qualifiers (North/South/Upper/Lower/Phase) must match, first char must match (prevents Choi Ying <-> Hoi Ying),
    # and core name similarity >= 0.88 (verified 0 collisions across all 77 estates in estates.csv).
    if eng_raw:
        if _extract_estate_qualifiers(eng_raw) == _extract_estate_qualifiers(name):
            tc = _core_english_estate_name(eng_raw)
            fc = _core_english_estate_name(name)
            if len(tc) >= 6 and len(fc) >= 6 and tc[0] == fc[0]:
                ratio = SequenceMatcher(None, tc, fc).ratio()
                if ratio >= 0.88:
                    return (6, ratio)

    return (0, 0.0)


def _scan_tram_dir_tree(tram_root: Path, max_depth: int = 4) -> list[tuple[int, str, Path]]:
    """Walk tram_root once using os.scandir() (pruning photo/leaf estate subtrees) with mtime-validated 60s TTL cache."""
    try:
        root_key = (str(tram_root.resolve()), max_depth)
    except OSError:
        return []

    now = time.monotonic()
    with _CACHE_LOCK:
        cached = _TRAM_TREE_CACHE.get(root_key)
    if cached is not None:
        ts, container_mtimes, items = cached
        if (now - ts) < _TRAM_TREE_TTL_S:
            still_valid = True
            for cpath, old_mt in container_mtimes:
                try:
                    if cpath.stat().st_mtime_ns != old_mt:
                        still_valid = False
                        break
                except OSError:
                    still_valid = False
                    break
            if still_valid:
                return items

    collected: list[tuple[int, str, Path]] = []
    container_mtimes: list[tuple[Path, int]] = []
    queue: list[tuple[Path, int]] = [(tram_root, 0)]
    while queue:
        cur_dir, depth = queue.pop(0)
        if depth >= max_depth:
            continue
        try:
            container_mtimes.append((cur_dir, cur_dir.stat().st_mtime_ns))
            with os.scandir(cur_dir) as it:
                entries = sorted(
                    (e for e in it if not e.name.startswith(".") and e.is_dir(follow_symlinks=False)),
                    key=lambda e: e.name,
                )
        except OSError:
            continue
        for entry in entries:
            name = entry.name
            if _is_skippable_photo_subdir(name):
                continue
            p = Path(entry.path)
            collected.append((depth + 1, name, p))
            # Never waste SMB calls crawling inside another estate's leaf folder
            if depth + 1 < max_depth and not _looks_like_estate_leaf(name):
                queue.append((p, depth + 1))

    with _CACHE_LOCK:
        if len(_TRAM_TREE_CACHE) > 32:
            _TRAM_TREE_CACHE.clear()
        _TRAM_TREE_CACHE[root_key] = (now, container_mtimes, collected)
    return collected


def find_tram_estate_dirs_in_root(
    tram_root: Path,
    estate_prefix: str,
    estate_english: str = "",
    estate_chinese: str = "",
    max_depth: int = 4,
) -> list[Path]:
    """Locate all matching non-nested estate folders under tram_root ordered by match quality."""
    if not tram_root or not tram_root.is_dir():
        return []
    codes = _code_variants(estate_prefix)
    eng_norm = _norm_key(estate_english)
    chi_clean = re.sub(r"[（(][^）)]*[）)]", "", (estate_chinese or "")).strip()
    if not codes and not eng_norm and not chi_clean:
        return []

    ranked: list[tuple[tuple[int, float, int, str], Path]] = []
    for depth, name, child in _scan_tram_dir_tree(tram_root, max_depth=max_depth):
        score, ratio = _folder_matches_estate(
            name,
            codes,
            eng_norm,
            chi_clean,
            eng_raw=estate_english,
        )
        if score > 0:
            ranked.append(((score, -ratio, depth, name.lower()), child))

    if not ranked:
        return []
    ranked.sort(key=lambda item: item[0])

    # Keep top-tier matches (avoid mixing a weak fuzzy score=6 match when an exact score<=4 match exists)
    best_score = ranked[0][0][0]
    cutoff_score = 4 if best_score <= 4 else best_score
    chosen: list[Path] = []
    for (sc, _, _, _), p in ranked:
        if sc > cutoff_score:
            continue
        rp = p.resolve()
        if any(rp == c.resolve() or c.resolve() in rp.parents or rp in c.resolve().parents for c in chosen):
            continue
        chosen.append(p)
    return chosen


def find_tram_estate_dir(
    tram_root: Path,
    estate_prefix: str,
    estate_english: str = "",
    estate_chinese: str = "",
    max_depth: int = 4,
) -> Path | None:
    """Locate the highest-priority estate folder under tram_root by code, English, or Chinese name."""
    matches = find_tram_estate_dirs_in_root(
        tram_root,
        estate_prefix,
        estate_english=estate_english,
        estate_chinese=estate_chinese,
        max_depth=max_depth,
    )
    return matches[0] if matches else None


def _find_tram_excel_candidates(tram_estate_dir: Path, max_depth: int = 3) -> list[Path]:
    """Collect candidate .xlsx/.xlsm files under tram_estate_dir using os.scandir() ordered by TRAM inventory priority."""
    found: list[tuple[Path, float]] = []
    queue: list[tuple[Path, int]] = [(tram_estate_dir, 0)]
    while queue:
        cur, depth = queue.pop(0)
        try:
            with os.scandir(cur) as it:
                entries = sorted(it, key=lambda e: e.name.lower())
        except OSError:
            continue
        for entry in entries:
            name = entry.name
            if name.startswith(".") or name.startswith("~"):
                continue
            try:
                is_dir = entry.is_dir(follow_symlinks=False)
                is_file = entry.is_file(follow_symlinks=False)
            except OSError:
                continue
            if is_file and name.lower().endswith((".xlsx", ".xlsm")):
                try:
                    mtime = entry.stat(follow_symlinks=False).st_mtime
                except OSError:
                    mtime = 0.0
                found.append((Path(entry.path), mtime))
            elif is_dir and depth < max_depth and not _is_skippable_photo_subdir(name):
                queue.append((Path(entry.path), depth + 1))

    def _sort_key(item: tuple[Path, float]) -> tuple[int, int, float]:
        p, mtime = item
        name_l = p.name.lower()
        parent_l = p.parent.name.lower()
        if "export_report" in name_l:
            tier = 0
        elif any(kw in name_l or kw in parent_l for kw in ("inventory", "tram", "tree")):
            tier = 1
        else:
            tier = 2
        m = DATE_IN_NAME_RE.search(p.name)
        date_num = int(m.group(1)) if m else 0
        return (tier, -date_num, -mtime)

    found.sort(key=_sort_key)
    return [p for p, _ in found]


def _find_tram_excel_recursive(tram_estate_dir: Path, max_depth: int = 3) -> Path | None:
    """Return top-priority TRAM inventory Excel inside estate dir or subfolders."""
    cands = _find_tram_excel_candidates(tram_estate_dir, max_depth=max_depth)
    return cands[0] if cands else None


def _parse_tram_excel_file(xlsx_path: Path) -> dict[str, dict[str, str]]:
    """Parse Tree No / Species / DBH / Height / Crown Spread from a single TRAM workbook (cached by mtime+size)."""
    sig = _file_sig(xlsx_path)
    if sig is not None:
        with _CACHE_LOCK:
            cached = _TRAM_XLSX_CACHE.get(sig)
            if cached is not None:
                return cached

    wb, tmp_path = _load_workbook_readonly_copy(xlsx_path)
    trees: dict[str, dict[str, str]] = {}
    try:
        for sname in wb.sheetnames:
            ws = wb[sname]
            col_map: dict[str, int] = {}
            for row in ws.iter_rows(values_only=True):
                row_strs = [str(c).strip() if c is not None else "" for c in row]
                if not col_map:
                    joined = " ".join(row_strs).lower()
                    if "tree no" in joined and "tree species" in joined:
                        for idx, val in enumerate(row_strs):
                            vl = val.lower()
                            if vl == "tree no" or "tree no" in vl:
                                col_map.setdefault("tree_no", idx)
                            elif "tree species" in vl:
                                col_map["species"] = idx
                            elif "height" in vl:
                                col_map["height"] = idx
                            elif "crown spread" in vl:
                                col_map["crown_spread"] = idx
                            elif "aggregated dbh" in vl:
                                col_map["agg_dbh"] = idx
                            elif "dbh1" in vl:
                                col_map["dbh1"] = idx
                    continue

                t_idx = col_map.get("tree_no")
                if t_idx is None or t_idx >= len(row) or not row[t_idx]:
                    continue
                tid = normalize_tree_id(str(row[t_idx]))
                if not tid:
                    continue

                def _get(key: str) -> Any:
                    i = col_map.get(key)
                    if i is None or i >= len(row):
                        return None
                    return row[i]

                agg_dbh = _format_number(_get("agg_dbh"))
                dbh1 = _format_number(_get("dbh1"))
                dbh = agg_dbh if agg_dbh and agg_dbh != "0" else dbh1

                trees[tid] = {
                    "tree_id": tid,
                    "species": str(_get("species") or "").strip(),
                    "dbh": dbh,
                    "height": _format_number(_get("height")),
                    "crown_spread": _format_number(_get("crown_spread")),
                }
            if trees:
                break
    finally:
        wb.close()
        tmp_path.unlink(missing_ok=True)

    if sig is not None:
        with _CACHE_LOCK:
            if len(_TRAM_XLSX_CACHE) > 64:
                _TRAM_XLSX_CACHE.clear()
            _TRAM_XLSX_CACHE[sig] = trees
    return trees


def load_tram_tree_data(tram_estate_dir: Path) -> dict[str, dict[str, str]]:
    """Load TRAM tree inventory Excel from an estate directory (tries prioritized candidates until valid tree rows found).

    Uses Aggregated DBH (mm) as DBH (falling back to DBH1 (mm) if empty).
    """
    for xlsx_path in _find_tram_excel_candidates(tram_estate_dir):
        try:
            trees = _parse_tram_excel_file(xlsx_path)
        except Exception:
            continue
        if trees:
            return trees
    return {}


def scan_photo_folder(
    photo_root: Path | None,
    target_date: date,
    estate_chinese: str,
    attendance_routine_ids: list[str],
) -> PhotoCheckResult:
    """Cross-check photo folder:
    <photo_root>/<YYYY-MM月>/<YYYYMMDD>/<中文邨名[ 簡寫]>/<TreeID 修[ KSxxxx]>
    """
    res = PhotoCheckResult()
    if not photo_root or not photo_root.is_dir() or not estate_chinese:
        return res

    month_candidates = [
        f"{target_date.year}-{target_date.month:02d}月",
        f"{target_date.year}-{target_date.month}月",
    ]
    day_str = target_date.strftime("%Y%m%d")

    day_dir: Path | None = None
    for mdir_name in month_candidates:
        cand = photo_root / mdir_name / day_str
        if cand.is_dir():
            day_dir = cand
            break
    if day_dir is None:
        # Fallback: direct <photo_root>/<YYYYMMDD>
        cand = photo_root / day_str
        if cand.is_dir():
            day_dir = cand
    if day_dir is None:
        return res

    # Find matching estate folder (strip trailing staff initial like '油塘邨 R' and normalize CJK variants like '寳達邨')
    target_chi = normalize_cjk_variants(estate_chinese)
    matched_estate_dir: Path | None = None
    staff_mark = ""
    for child in day_dir.iterdir():
        if not child.is_dir():
            continue
        cname = normalize_cjk_variants(child.name)
        if cname == target_chi:
            matched_estate_dir = child
            staff_mark = ""
            break
        if cname.startswith(target_chi):
            suffix = cname[len(target_chi) :].strip()
            # Trailing staff initial(s) like 'R', 'C', 'N', 'KC'
            if suffix and re.match(r"^[A-Za-z]{1,4}$", suffix):
                matched_estate_dir = child
                staff_mark = suffix.upper()
                break

    if matched_estate_dir is None:
        return res

    res.estate_folder_found = True
    res.estate_folder_name = matched_estate_dir.name
    res.staff_done_mark = staff_mark

    photo_pruning_non_ks: list[str] = []
    for sub in sorted(matched_estate_dir.iterdir(), key=lambda p: p.name):
        if not sub.is_dir():
            continue
        sname = sub.name.strip()
        m_tid = TREE_ID_RE.search(sname)
        if not m_tid:
            continue
        tid = normalize_tree_id(m_tid.group(1))
        if tid not in res.photo_trees:
            res.photo_trees.append(tid)
        m_ks = KS_REF_RE.search(sname)
        if m_ks:
            res.photo_ks_refs[tid] = m_ks.group(1).upper()
        elif "修" in sname and not any(kw in sname.lower() for kw in NON_PRUNING_KEYWORDS):
            photo_pruning_non_ks.append(tid)

    photo_keys = {tree_id_match_key(t) for t in res.photo_trees}
    att_keys = {tree_id_match_key(t) for t in attendance_routine_ids}
    res.missing_in_photos = [t for t in attendance_routine_ids if tree_id_match_key(t) not in photo_keys]
    res.extra_in_photos = [t for t in photo_pruning_non_ks if tree_id_match_key(t) not in att_keys]
    return res


def find_latest_excels_multi(raw_paths: str, keyword: str = "") -> list[Path]:
    """Resolve one or more paths/directories into a deduplicated list of latest .xlsx files."""
    resolved: list[Path] = []
    seen: set[str] = set()
    for entry in split_paths(raw_paths):
        found = find_latest_excel(entry, keyword=keyword) or find_latest_excel(entry)
        if found is not None:
            key = str(found.resolve())
            if key not in seen:
                seen.add(key)
                resolved.append(found)
    return resolved


def load_referrals_and_estates_multi(
    xlsx_paths: list[Path],
) -> tuple[dict[str, list[ReferralRecord]], EstateRegistry]:
    """Merge Referral SummaryTables and estate maps from multiple files + built-in estates.csv."""
    merged_refs: dict[str, list[ReferralRecord]] = {}
    seen_ref_map: dict[tuple[str, str, str, str], ReferralRecord] = {}
    merged_estates: list[EstateInfo] = []
    seen_prefixes: set[str] = set()

    for xp in xlsx_paths:
        refs, reg = load_referral_and_estates(xp)
        for tid, recs in refs.items():
            for rec in recs:
                rkey = (tid, rec.case_no, rec.item_no, rec.date_of_referral)
                existing = seen_ref_map.get(rkey)
                if existing is None:
                    seen_ref_map[rkey] = rec
                    merged_refs.setdefault(tid, []).append(rec)
                else:
                    if not existing.actual_completion_date and rec.actual_completion_date:
                        existing.actual_completion_date = rec.actual_completion_date
                    if not existing.submitted_completion_report and rec.submitted_completion_report:
                        existing.submitted_completion_report = rec.submitted_completion_report
        for est in reg.items:
            pkey = est.prefix.upper()
            if pkey and pkey not in seen_prefixes:
                seen_prefixes.add(pkey)
                merged_estates.append(est)

    # Always merge built-in estates.csv as baseline fallback
    for est in load_estates_csv():
        pkey = est.prefix.upper()
        if pkey and pkey not in seen_prefixes:
            seen_prefixes.add(pkey)
            merged_estates.append(est)

    return merged_refs, EstateRegistry(merged_estates)


def find_tram_estate_dirs(
    tram_roots_raw: str,
    estate_prefix: str,
    estate_english: str = "",
    estate_chinese: str = "",
) -> list[Path]:
    """Find matching estate folders across multiple TRAM root directories in priority order."""
    dirs: list[Path] = []
    seen: set[str] = set()
    for entry in split_paths(tram_roots_raw):
        root = Path(entry)
        for d in find_tram_estate_dirs_in_root(
            root,
            estate_prefix,
            estate_english=estate_english,
            estate_chinese=estate_chinese,
        ):
            key = str(d.resolve())
            if key not in seen:
                seen.add(key)
                dirs.append(d)
    return dirs


def load_tram_tree_data_multi(estate_dirs: list[Path]) -> dict[str, dict[str, str]]:
    """Merge TRAM tree data across multiple estate directories (first directory takes priority)."""
    merged: dict[str, dict[str, str]] = {}
    for d in estate_dirs:
        data = load_tram_tree_data(d)
        source_label = d.parent.name
        for tid, info in data.items():
            if tid not in merged:
                merged[tid] = {**info, "tram_source": source_label}
    return merged


def _tree_suffix_key(tree_id: str) -> tuple[str, int] | None:
    m = re.search(r"(?:^|-)([A-Z])0*(\d+)$", normalize_tree_id(tree_id))
    if not m:
        return None
    return (m.group(1), int(m.group(2)))


def lookup_tram_tree(tram_trees: dict[str, dict[str, str]], tree_id: str) -> dict[str, str] | None:
    """Look up a tree record in an estate's TRAM dict with slash and zero-padding tolerance.

    Handles mismatches such as:
    - Attendance 'HPMG-T0007' vs TRAM 'H/PMG-T0007' or 'PMG-T0007'
    - Attendance 'HAHQ-T0014' vs TRAM 'HAHQ-T014'
    """
    tid = normalize_tree_id(tree_id)
    if not tid or not tram_trees:
        return None
    if tid in tram_trees:
        return tram_trees[tid]
    tid_noslash = tid.replace("/", "")
    for k, v in tram_trees.items():
        if k.replace("/", "") == tid_noslash:
            return {**v, "tree_id": v.get("tree_id") or tid}
    target_suf = _tree_suffix_key(tid)
    if target_suf is not None:
        matches = [v for k, v in tram_trees.items() if _tree_suffix_key(k) == target_suf]
        if len(matches) == 1:
            return {**matches[0], "tree_id": matches[0].get("tree_id") or tid}
    return None


def collect_tram_pdfs_multi(estate_dirs: list[Path], max_depth: int = 3) -> list[Path]:
    """Collect PDFs across multiple TRAM estate directories (BFS up to max_depth) using os.scandir()."""
    pdfs: list[Path] = []
    seen: set[str] = set()
    for d in estate_dirs:
        if not d.is_dir():
            continue
        queue: list[tuple[Path, int]] = [(d, 0)]
        while queue:
            cur, depth = queue.pop(0)
            try:
                with os.scandir(cur) as it:
                    entries = sorted(it, key=lambda e: e.name.lower())
            except OSError:
                continue
            subdirs: list[Path] = []
            for entry in entries:
                name = entry.name
                if name.startswith(".") or name.startswith("~"):
                    continue
                try:
                    is_dir = entry.is_dir(follow_symlinks=False)
                    is_file = entry.is_file(follow_symlinks=False)
                except OSError:
                    continue
                if is_file and name.lower().endswith(".pdf"):
                    child = Path(entry.path)
                    key = str(child.resolve())
                    if key not in seen:
                        seen.add(key)
                        pdfs.append(child)
                elif is_dir and depth < max_depth and not _is_skippable_photo_subdir(name):
                    subdirs.append(Path(entry.path))
            for sub in subdirs:
                queue.append((sub, depth + 1))
    return pdfs


# ── Hierarchical Completion Report Output Resolver (Month / Region / Estate) ──

_MONTH_DIR_RE = re.compile(r"^(\d{4})[-_](\d{1,2})(?:月)?$")
_LEADING_NUM_RE = re.compile(r"^\s*\d+\s*[-._－—–、)]\s*")
_INVALID_WIN_DIR_CHARS_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]+')


@dataclass
class CompletionOutputResolution:
    target_dir: Path | None
    relative_path: str = ""
    mode: str = "flat"  # "flat" | "hierarchy"
    status: str = "none"  # "none" | "flat" | "existing" | "clone_from_prev" | "created_from_prev" | "new_fallback" | "created_fallback"
    month_folder: str = ""
    region_folder: str = ""
    estate_folder: str = ""
    source_month: str = ""
    note: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "target_dir": str(self.target_dir) if self.target_dir else "",
            "relative_path": self.relative_path,
            "mode": self.mode,
            "status": self.status,
            "month_folder": self.month_folder,
            "region_folder": self.region_folder,
            "estate_folder": self.estate_folder,
            "source_month": self.source_month,
            "note": self.note,
        }


def _list_subdirs_cached(parent: Path, dir_cache: dict[str, list[Path]] | None) -> list[Path]:
    key = str(parent)
    if dir_cache is not None and key in dir_cache:
        return dir_cache[key]
    out: list[Path] = []
    try:
        if parent.is_dir():
            with os.scandir(parent) as it:
                for entry in it:
                    name = entry.name
                    if name.startswith(".") or name.startswith("~") or name.startswith("_"):
                        continue
                    try:
                        if entry.is_dir(follow_symlinks=False):
                            out.append(Path(entry.path))
                    except OSError:
                        continue
            out.sort(key=lambda p: p.name.lower())
    except OSError:
        out = []
    if dir_cache is not None:
        dir_cache[key] = out
    return out


def _strip_estate_suffix(norm_str: str) -> str:
    s = norm_str
    for suf in ("estate", "court", "garden", "headquarters", "邨", "苑"):
        if s.endswith(suf) and len(s) > len(suf) + 1:
            s = s[: -len(suf)]
    return s


def _score_completion_estate_folder(
    folder_name: str,
    *,
    estate_english: str,
    estate_chinese: str = "",
    estate_prefix: str = "",
) -> int:
    """Score how well a Completion Report subfolder (e.g. '1 - Choi Fook Estate') matches an estate."""
    stripped = _LEADING_NUM_RE.sub("", folder_name).strip()
    cand_norm = _norm_key(stripped)
    if not cand_norm:
        return 0

    eng_raw = (estate_english or "").strip()
    eng_no_paren = re.sub(r"\([^)]*\)", "", eng_raw).strip()
    eng_norm = _norm_key(eng_raw)
    eng_base_norm = _norm_key(eng_no_paren)
    chi_norm = _norm_key(estate_chinese)
    pref_norm = _norm_key(estate_prefix)

    # 1. Exact normalized English / Chinese match
    if eng_norm and cand_norm == eng_norm:
        return 100
    if chi_norm and cand_norm == chi_norm:
        return 98
    if eng_base_norm and cand_norm == eng_base_norm:
        return 94

    # 2. Match ignoring trailing 'Estate' / 'Court' / '邨' / '苑'
    cand_core = _strip_estate_suffix(cand_norm)
    eng_core = _strip_estate_suffix(eng_base_norm or eng_norm)
    if eng_core and len(eng_core) >= 3 and cand_core == eng_core:
        return 88

    # 3. Exact estate prefix folder (e.g. '1 - CFK')
    if pref_norm and len(pref_norm) >= 2 and cand_norm == pref_norm:
        return 82

    # 4. Safe substring match for phase-qualified names (e.g. 'Pak Tin Estate' vs 'Pak Tin Estate (Phases 4,5)')
    cand_no_paren = _norm_key(re.sub(r"\([^)]*\)", "", stripped).strip())
    if eng_base_norm and len(eng_base_norm) >= 6 and cand_no_paren and len(cand_no_paren) >= 6:
        if eng_base_norm == cand_no_paren:
            return 90
        if eng_base_norm in cand_no_paren or cand_no_paren in eng_base_norm:
            return 72
    if chi_norm and len(chi_norm) >= 2 and chi_norm in cand_norm:
        return 70

    return 0


def _search_estate_in_month_dir(
    month_dir: Path,
    *,
    estate_english: str,
    estate_chinese: str,
    estate_prefix: str,
    preferred_region: str,
    dir_cache: dict[str, list[Path]] | None,
) -> tuple[str, Path] | None:
    """Search `<month_dir>/<region>/<estate_folder>` (or direct children) for the best matching estate folder.

    Returns `(region_folder_name, matched_estate_dir)` or None.
    """
    level1 = _list_subdirs_cached(month_dir, dir_cache)
    if not level1:
        return None

    pref_reg_norm = _norm_key(preferred_region)
    ordered_regions: list[Path] = []
    other_regions: list[Path] = []
    for d in level1:
        if pref_reg_norm and _norm_key(d.name) == pref_reg_norm:
            ordered_regions.append(d)
        else:
            other_regions.append(d)

    best: tuple[int, str, Path] | None = None

    # Search inside region subfolders first (preferred region first)
    for reg_dir in ordered_regions + other_regions:
        is_pref = bool(pref_reg_norm and _norm_key(reg_dir.name) == pref_reg_norm)
        for est_dir in _list_subdirs_cached(reg_dir, dir_cache):
            score = _score_completion_estate_folder(
                est_dir.name,
                estate_english=estate_english,
                estate_chinese=estate_chinese,
                estate_prefix=estate_prefix,
            )
            if score <= 0:
                continue
            adj = score + (5 if is_pref else 0)
            if best is None or adj > best[0]:
                best = (adj, reg_dir.name, est_dir)

    if best is not None:
        return (best[1], best[2])

    # Fallback: check direct children of month_dir (in case no region subfolder exists)
    for est_dir in level1:
        score = _score_completion_estate_folder(
            est_dir.name,
            estate_english=estate_english,
            estate_chinese=estate_chinese,
            estate_prefix=estate_prefix,
        )
        if score > 0 and (best is None or score > best[0]):
            best = (score, "", est_dir)

    if best is not None:
        return (best[1], best[2])
    return None


def _sanitize_folder_segment(name: str) -> str:
    cleaned = _INVALID_WIN_DIR_CHARS_RE.sub(" ", (name or "").strip())
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" .")
    return cleaned or "Unknown Estate"


def resolve_completion_report_dir(
    root_dir: Path | None,
    work_date: date,
    *,
    estate_english: str,
    estate_chinese: str = "",
    estate_prefix: str = "",
    region: str = "",
    mode: str = "flat",
    create_if_missing: bool = False,
    dir_cache: dict[str, list[Path]] | None = None,
) -> CompletionOutputResolution:
    """Resolve the target Completion Report directory for an estate and date.

    - mode == 'flat': returns root_dir directly (legacy single-folder behavior).
    - mode == 'hierarchy': resolves `<root>/<YYYY-MM>/<KE|KWS>/<N - Estate Name>` using Strategy A:
        1. If the estate folder already exists in the target month, use it.
        2. Otherwise, scan prior `YYYY-MM` months (newest first; if none earlier, any other month newest first)
           to clone the exact region and numbered estate folder name (e.g. `KE/1 - Choi Fook Estate`).
        3. If never seen in any month, fall back to `<root>/<YYYY-MM>/<region>/<Estate Name>`.
    """
    if root_dir is None or not str(root_dir).strip():
        return CompletionOutputResolution(target_dir=None, mode=mode, status="none")

    norm_mode = (mode or "flat").strip().lower()
    if norm_mode != "hierarchy":
        return CompletionOutputResolution(
            target_dir=root_dir,
            relative_path="",
            mode="flat",
            status="flat",
            note="單一資料夾模式",
        )

    target_ym = (work_date.year, work_date.month)
    default_month_name = f"{work_date.year:04d}-{work_date.month:02d}"

    # 1. Discover all YYYY-MM folders under root_dir
    top_dirs = _list_subdirs_cached(root_dir, dir_cache)
    target_month_dir: Path | None = None
    other_months: list[tuple[tuple[int, int], Path]] = []
    for d in top_dirs:
        m = _MONTH_DIR_RE.match(d.name.strip())
        if not m:
            continue
        ym = (int(m.group(1)), int(m.group(2)))
        if ym == target_ym:
            # Prefer exact 'YYYY-MM' over 'YYYY-MM月'
            if target_month_dir is None or d.name.strip() == default_month_name:
                target_month_dir = d
        else:
            other_months.append((ym, d))

    month_folder = target_month_dir.name if target_month_dir is not None else default_month_name

    # 2. Look inside target month folder first
    if target_month_dir is not None:
        hit = _search_estate_in_month_dir(
            target_month_dir,
            estate_english=estate_english,
            estate_chinese=estate_chinese,
            estate_prefix=estate_prefix,
            preferred_region=region,
            dir_cache=dir_cache,
        )
        if hit is not None:
            reg_name, est_dir = hit
            rel = "/".join(p for p in (month_folder, reg_name, est_dir.name) if p)
            return CompletionOutputResolution(
                target_dir=est_dir,
                relative_path=rel,
                mode="hierarchy",
                status="existing",
                month_folder=month_folder,
                region_folder=reg_name,
                estate_folder=est_dir.name,
                source_month=month_folder,
                note=f"已定位現有資料夾：{rel}",
            )

    # 3. Strategy A: Scan prior months (strictly earlier newest-first, then later months newest-first)
    prior_months = sorted([item for item in other_months if item[0] < target_ym], key=lambda x: x[0], reverse=True)
    later_months = sorted([item for item in other_months if item[0] > target_ym], key=lambda x: x[0], reverse=True)

    for _ym, prev_month_dir in prior_months + later_months:
        hit = _search_estate_in_month_dir(
            prev_month_dir,
            estate_english=estate_english,
            estate_chinese=estate_chinese,
            estate_prefix=estate_prefix,
            preferred_region=region,
            dir_cache=dir_cache,
        )
        if hit is not None:
            reg_name, prev_est_dir = hit
            est_folder_name = prev_est_dir.name
            target_dir = root_dir / month_folder / reg_name / est_folder_name if reg_name else root_dir / month_folder / est_folder_name
            rel = "/".join(p for p in (month_folder, reg_name, est_folder_name) if p)
            status = "clone_from_prev"
            note = f"將參考 {prev_month_dir.name} 編號自動建立：{rel}"
            if create_if_missing:
                target_dir.mkdir(parents=True, exist_ok=True)
                status = "created_from_prev"
                note = f"已參考 {prev_month_dir.name} 自動建立資料夾：{rel}"
                if dir_cache is not None:
                    dir_cache.pop(str(root_dir), None)
                    dir_cache.pop(str(root_dir / month_folder), None)
                    if reg_name:
                        dir_cache.pop(str(root_dir / month_folder / reg_name), None)
            return CompletionOutputResolution(
                target_dir=target_dir,
                relative_path=rel,
                mode="hierarchy",
                status=status,
                month_folder=month_folder,
                region_folder=reg_name,
                estate_folder=est_folder_name,
                source_month=prev_month_dir.name,
                note=note,
            )

    # 4. Fallback: never seen in current or prior months
    reg_clean = _sanitize_folder_segment(region.strip().upper()) if (region or "").strip() else ""
    est_clean = _sanitize_folder_segment(estate_english or estate_chinese or estate_prefix)
    target_dir = root_dir / month_folder / reg_clean / est_clean if reg_clean else root_dir / month_folder / est_clean
    rel = "/".join(p for p in (month_folder, reg_clean, est_clean) if p)
    status = "new_fallback"
    note = f"尚無上月範本，將建立新資料夾：{rel}"
    if create_if_missing:
        target_dir.mkdir(parents=True, exist_ok=True)
        status = "created_fallback"
        note = f"已建立新資料夾：{rel}"
        if dir_cache is not None:
            dir_cache.pop(str(root_dir), None)
            dir_cache.pop(str(root_dir / month_folder), None)
            if reg_clean:
                dir_cache.pop(str(root_dir / month_folder / reg_clean), None)
    return CompletionOutputResolution(
        target_dir=target_dir,
        relative_path=rel,
        mode="hierarchy",
        status=status,
        month_folder=month_folder,
        region_folder=reg_clean,
        estate_folder=est_clean,
        source_month="",
        note=note,
    )


