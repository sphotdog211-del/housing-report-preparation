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

import math
import re
from dataclasses import dataclass, field
from pathlib import Path

import pymupdf

SUFFIX_RE = re.compile(r"(?:^|-)([A-Z])0*(\d+)\b", re.IGNORECASE)


def _canonical_suffix(text: str) -> tuple[str, int] | None:
    """Extract normalized (letter, number) e.g. 'HAHQ-T014' -> ('T', 14), 'T0061' -> ('T', 61)."""
    s = (text or "").strip().upper()
    s = re.sub(r"\s+", "", s)
    m = SUFFIX_RE.search(s)
    if not m:
        return None
    return (m.group(1).upper(), int(m.group(2)))


def _extract_prefix(text: str) -> str:
    s = (text or "").strip().upper()
    if "-" in s:
        return s.split("-", 1)[0].strip()
    return ""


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


def _extract_page_labels(page: pymupdf.Page) -> tuple[list[tuple[str, pymupdf.Rect]], bool]:
    """Extract (label_text, rect) from AutoCAD SHX annotations or regular words.

    Returns (labels, has_shx_annots).
    """
    labels: list[tuple[str, pymupdf.Rect]] = []
    # 1. AutoCAD SHX annotations (gold standard for CAD Tree Survey Plans)
    for annot in page.annots() or []:
        content = (annot.info.get("content") or "").strip()
        if content and SUFFIX_RE.search(content):
            labels.append((content, pymupdf.Rect(annot.rect)))
    if labels:
        return labels, True

    # 2. Regular PDF text words (fallback if a CAD map uses TrueType text instead of SHX)
    for w in page.get_text("words") or []:
        txt = (w[4] or "").strip()
        if txt and SUFFIX_RE.search(txt):
            labels.append((txt, pymupdf.Rect(w[0], w[1], w[2], w[3])))
    return labels, False


def _match_tree_in_labels(
    target_tree_id: str,
    labels: list[tuple[str, pymupdf.Rect]],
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

    # Pass 2: same prefix + canonical suffix (handles HAHQ-T014 vs HAHQ-T0014)
    if target_prefix:
        for txt, rect in labels:
            if _extract_prefix(txt) == target_prefix and _canonical_suffix(txt) == target_suf:
                return rect

    # Pass 3: prefixless label matching canonical suffix (handles T0061 for CSWE-T0061)
    for txt, rect in labels:
        if not _extract_prefix(txt) and _canonical_suffix(txt) == target_suf:
            return rect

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
    if not pdf_paths or not target_tree_ids:
        result.missing_trees = list(target_tree_ids)
        return result

    # Filter out obvious non-map report/inventory PDFs by filename
    candidate_pdfs = [p for p in pdf_paths if p.is_file() and not _is_non_plan_pdf_name(p)]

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
        except Exception:
            continue
        try:
            for pno, page in enumerate(doc):
                if _is_table_report_page(page):
                    continue
                labels, has_shx = _extract_page_labels(page)
                if not labels:
                    continue
                hits: dict[str, pymupdf.Rect] = {}
                for tid in target_tree_ids:
                    rect = _match_tree_in_labels(tid, labels)
                    if rect is not None:
                        hits[tid] = rect
                if not hits:
                    continue
                # Guard against unmarked table PDFs where all tree IDs sit in a single vertical column
                if not has_shx and _is_vertical_table_column(hits):
                    continue
                page_hits.append((pdf_path, pno, pymupdf.Rect(page.rect), hits, has_shx))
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
