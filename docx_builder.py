"""Word (.docx) generator & overwrite-protection inspector for TSC Form 03.

Builds a Routine Completion Report (.docx) from the bundled Blank Template:
- Updates top-right 'To :' cell to '<Estate Name>/EMO'
- Replaces all date placeholders (header, summary table, photos date textboxes,
  completion dates, signature dates) with DD/MM/YYYY
- Fills Summary Table with Tree ID, Tree Species (italic), Aggregated DBH,
  Height, Crown Spread, Date of Completion (leaving Sign/Symptoms & Mitigation blank)
- Dynamically clones/trims rows in BOTH Summary Table and Photos Table
  (preserving date textboxes and assigning unique DrawingML docPr IDs)
- Inserts cropped Location Plan PNG(s) + native draggable Word red arrows
  (DrawingML straightConnector1) aligned to exact tree coordinates
- Provides inspect_existing_docx() to protect manually edited/photo-filled reports
"""

from __future__ import annotations

import copy
import os
import re
import zipfile
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any

from lxml import etree

from pdf_plan import PlanCrop

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
WP14_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WPS_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

NS = {
    "w": W_NS,
    "wp": WP_NS,
    "wp14": WP14_NS,
    "a": A_NS,
    "pic": PIC_NS,
    "r": R_NS,
    "wps": WPS_NS,
}

MAX_PLAN_WIDTH_EMU = 6120765  # ~6.69 inches (matches Finished Template)
MAX_PLAN_HEIGHT_EMU = 4500000  # ~4.92 inches per regional image (matches Finished Template 4:3 close-up crops)
ARROW_CX_EMU = 340000  # ~0.37 in horizontal arrow length
ARROW_CY_EMU = 18000  # ~0.02 in (~1.4 pt, visually horizontal '<-' pointing straight at end of Tree ID)
ARROW_DIAG_CX_EMU = 290000  # fallback diagonal corner arrow width when both left & right collide
ARROW_DIAG_CY_EMU = 150000  # fallback diagonal corner arrow height
TIP_GAP_EMU = 26000  # ~0.028 in (~2 pt) snug clear gap between Tree ID edge and arrowhead tip

DATE_PLACEHOLDER_RE = re.compile(r"xx\s*/\s*xx\s*/\s*\d{4}", re.IGNORECASE)


def _w(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


def build_output_filename(estate_english: str, work_date: date) -> str:
    clean_estate = re.sub(r'[<>:"/\\|?*]+', " ", (estate_english or "Unknown Estate")).strip()
    clean_estate = re.sub(r"\s+", " ", clean_estate)
    return f"TSC_Form 03 {clean_estate} {work_date.strftime('%Y%m%d')}.docx"


@dataclass
class ExistingFileStatus:
    status: str  # "new" | "draft" | "edited" | "locked"
    path: str
    filename: str
    size_bytes: int = 0
    mtime_str: str = ""
    has_photos: bool = False
    has_manual_text: bool = False
    reason: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "status": self.status,
            "path": self.path,
            "filename": self.filename,
            "size_bytes": self.size_bytes,
            "size_kb": round(self.size_bytes / 1024.0, 1) if self.size_bytes else 0,
            "mtime_str": self.mtime_str,
            "has_photos": self.has_photos,
            "has_manual_text": self.has_manual_text,
            "reason": self.reason,
        }


def inspect_existing_docx(output_dir: Path | None, filename: str) -> ExistingFileStatus:
    """Inspect whether target .docx exists, is locked by Word, or already manually edited."""
    if not output_dir:
        return ExistingFileStatus(status="new", path="", filename=filename)

    target = output_dir / filename
    lock_file = output_dir / f"~${filename[2:] if len(filename) > 2 else filename}"
    lock_file_alt = output_dir / f"~${filename}"

    if lock_file.exists() or lock_file_alt.exists():
        return ExistingFileStatus(
            status="locked",
            path=str(target),
            filename=filename,
            reason="檔案正被 Word 開啟編輯中（偵測到鎖定暫存檔）",
        )

    if not target.is_file():
        return ExistingFileStatus(status="new", path=str(target), filename=filename)

    try:
        st = target.stat()
        size_bytes = st.st_size
        mtime_str = datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M")
    except OSError:
        size_bytes = 0
        mtime_str = ""

    has_photos = False
    has_manual_text = False
    try:
        with zipfile.ZipFile(target, "r") as z:
            doc = etree.fromstring(z.read("word/document.xml"))
            tbls = doc.xpath("//w:body/w:tbl", namespaces=NS)
            # Check Summary Table (tbl[1]) col 5 & col 6 for manual Sign/Symptoms or Mitigation
            if len(tbls) > 1:
                for tr in tbls[1].xpath("w:tr", namespaces=NS)[1:]:
                    tcs = tr.xpath("w:tc", namespaces=NS)
                    for col_i in (5, 6):
                        if col_i < len(tcs):
                            txt = "".join(tcs[col_i].xpath(".//w:t/text()", namespaces=NS)).strip()
                            if txt:
                                has_manual_text = True
                                break
                    if has_manual_text:
                        break
            # Check Photos Table (tbl[3]) data rows (r >= 3) for embedded photos (<a:blip>)
            if len(tbls) > 3:
                for tr in tbls[3].xpath("w:tr", namespaces=NS)[3:]:
                    if tr.xpath(".//a:blip", namespaces=NS):
                        has_photos = True
                        break
    except Exception:
        # If unreadable/corrupted or non-standard, protect it conservatively
        return ExistingFileStatus(
            status="edited",
            path=str(target),
            filename=filename,
            size_bytes=size_bytes,
            mtime_str=mtime_str,
            reason="目標資料夾已有同名檔案（無法確認內容，強制保護不覆蓋）",
        )

    if has_photos or has_manual_text:
        reasons = []
        if has_photos:
            reasons.append("已貼入照片")
        if has_manual_text:
            reasons.append("已填寫病徵／工項")
        return ExistingFileStatus(
            status="edited",
            path=str(target),
            filename=filename,
            size_bytes=size_bytes,
            mtime_str=mtime_str,
            has_photos=has_photos,
            has_manual_text=has_manual_text,
            reason="已人工編輯（" + "、".join(reasons) + "），強制保護不可覆蓋",
        )

    return ExistingFileStatus(
        status="draft",
        path=str(target),
        filename=filename,
        size_bytes=size_bytes,
        mtime_str=mtime_str,
        reason="已有未編輯草稿（預設略過）",
    )


def _replace_date_in_paragraph(p: etree._Element, date_str: str) -> bool:
    """Replace xx/xx/2026 even when split across multiple <w:r><w:t> runs."""
    t_elems = p.xpath(".//w:t", namespaces=NS)
    if not t_elems:
        return False
    full = "".join(t.text or "" for t in t_elems)
    if not DATE_PLACEHOLDER_RE.search(full):
        return False

    new_full = DATE_PLACEHOLDER_RE.sub(date_str, full)
    # Put full text in the first run's <w:t> that is directly inside this paragraph (not nested textbox)
    # Handle paragraphs that contain nested textboxes carefully: operate only on direct runs of `p`
    direct_ts = p.xpath("w:r/w:t", namespaces=NS)
    direct_full = "".join(t.text or "" for t in direct_ts)
    if direct_ts and DATE_PLACEHOLDER_RE.search(direct_full):
        direct_new = DATE_PLACEHOLDER_RE.sub(date_str, direct_full)
        direct_ts[0].text = direct_new
        direct_ts[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        for extra in direct_ts[1:]:
            extra.text = ""
        return True
    return False


def _replace_all_dates(root: etree._Element, date_str: str) -> None:
    """Replace xx/xx/2026 across all paragraphs (including inside DrawingML & VML textboxes)."""
    for p in root.xpath(".//w:p", namespaces=NS):
        _replace_date_in_paragraph(p, date_str)


def _set_cell_text(
    tc: etree._Element,
    text: str,
    *,
    font: str = "Georgia",
    size_half_pt: int = 18,
    italic: bool = False,
    bold: bool = False,
    align: str = "center",
) -> None:
    """Replace text inside a table cell while preserving <w:tcPr> and setting clean formatting."""
    # Remove existing paragraphs
    for p in tc.xpath("w:p", namespaces=NS):
        tc.remove(p)

    p = etree.SubElement(tc, _w("p"))
    pPr = etree.SubElement(p, _w("pPr"))
    jc = etree.SubElement(pPr, _w("jc"))
    jc.set(_w("val"), align)

    if text:
        r = etree.SubElement(p, _w("r"))
        rPr = etree.SubElement(r, _w("rPr"))
        rFonts = etree.SubElement(rPr, _w("rFonts"))
        rFonts.set(_w("ascii"), font)
        rFonts.set(_w("hAnsi"), font)
        rFonts.set(_w("eastAsia"), "新細明體")
        if bold:
            etree.SubElement(rPr, _w("b"))
        if italic:
            etree.SubElement(rPr, _w("i"))
        sz = etree.SubElement(rPr, _w("sz"))
        sz.set(_w("val"), str(size_half_pt))
        szCs = etree.SubElement(rPr, _w("szCs"))
        szCs.set(_w("val"), str(size_half_pt))
        t = etree.SubElement(r, _w("t"))
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t.text = text


def _next_docpr_id(doc_root: etree._Element) -> int:
    max_id = 100
    for el in doc_root.xpath(".//wp:docPr", namespaces=NS):
        try:
            max_id = max(max_id, int(el.attrib.get("id", "0")))
        except ValueError:
            pass
    for el in doc_root.xpath(".//pic:cNvPr", namespaces=NS):
        try:
            max_id = max(max_id, int(el.attrib.get("id", "0")))
        except ValueError:
            pass
    return max_id + 1


def _reassign_drawing_ids(elem: etree._Element, id_counter: list[int]) -> None:
    """Ensure every wp:docPr and pic:cNvPr inside a cloned element has a unique ID."""
    for el in elem.xpath(".//wp:docPr | .//pic:cNvPr", namespaces=NS):
        new_id = id_counter[0]
        id_counter[0] += 1
        el.set("id", str(new_id))


def _make_inline_image_run(r_id: str, cx: int, cy: int, docpr_id: int, name: str) -> etree._Element:
    """Build a <w:r><w:drawing><wp:inline>...</wp:inline></w:drawing></w:r> element."""
    xml = f"""
    <w:r xmlns:w="{W_NS}" xmlns:wp="{WP_NS}" xmlns:a="{A_NS}" xmlns:pic="{PIC_NS}" xmlns:r="{R_NS}">
      <w:drawing>
        <wp:inline distT="0" distB="0" distL="0" distR="0">
          <wp:extent cx="{cx}" cy="{cy}"/>
          <wp:effectExtent l="0" t="0" r="0" b="0"/>
          <wp:docPr id="{docpr_id}" name="{name}"/>
          <wp:cNvGraphicFramePr>
            <a:graphicFrameLocks noChangeAspect="1"/>
          </wp:cNvGraphicFramePr>
          <a:graphic>
            <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
              <pic:pic>
                <pic:nvPicPr>
                  <pic:cNvPr id="{docpr_id + 1}" name="{name}.png"/>
                  <pic:cNvPicPr/>
                </pic:nvPicPr>
                <pic:blipFill>
                  <a:blip r:embed="{r_id}"/>
                  <a:stretch><a:fillRect/></a:stretch>
                </pic:blipFill>
                <pic:spPr>
                  <a:xfrm>
                    <a:off x="0" y="0"/>
                    <a:ext cx="{cx}" cy="{cy}"/>
                  </a:xfrm>
                  <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                </pic:spPr>
              </pic:pic>
            </a:graphicData>
          </a:graphic>
        </wp:inline>
      </w:drawing>
    </w:r>
    """
    return etree.fromstring(xml)


def _rect_overlap_area(a: tuple[int, int, int, int], b: tuple[int, int, int, int]) -> int:
    ix0 = max(a[0], b[0])
    iy0 = max(a[1], b[1])
    ix1 = min(a[2], b[2])
    iy1 = min(a[3], b[3])
    if ix1 <= ix0 or iy1 <= iy0:
        return 0
    return (ix1 - ix0) * (iy1 - iy0)


def _choose_arrow_placement(
    box: tuple[int, int, int, int],
    img_cx: int,
    img_cy: int,
    avoid_boxes: list[tuple[int, int, int, int]],
) -> tuple[int, int, int, int, str, str]:
    """Choose (pos_x, pos_y, cx, cy, flip_h, flip_v) placing the arrow OUTSIDE the Tree ID box.

    Priority 1 (default): Horizontally right behind the end of the Tree ID (`STA-T0004  <-`),
    pointing left straight at the right edge of the Tree ID without touching any characters.
    Priority 2: Horizontally in front (left) of the Tree ID (`->  STA-T0004`) if near right border
    or if another target Tree ID sits immediately to the right.
    Priority 3/4: Corner diagonal (`↙` from top-right or `↖` from bottom-right) outside the label box.
    """
    bx0, by0, bx1, by1 = box
    byc = (by0 + by1) // 2
    h_cx = ARROW_CX_EMU
    h_cy = ARROW_CY_EMU
    d_cx = ARROW_DIAG_CX_EMU
    d_cy = ARROW_DIAG_CY_EMU
    diag_gap = max(22000, TIP_GAP_EMU // 2)

    candidates: list[tuple[int, int, int, int, str, str]] = [
        # 1. Behind / right of Tree ID, pointing left ('<-')
        (bx1 + TIP_GAP_EMU, max(0, min(img_cy - h_cy, byc - h_cy // 2)), h_cx, h_cy, "1", "1"),
        # 2. Front / left of Tree ID, pointing right ('->')
        (bx0 - TIP_GAP_EMU - h_cx, max(0, min(img_cy - h_cy, byc - h_cy // 2)), h_cx, h_cy, "0", "0"),
        # 3. Top-right of Tree ID, pointing down-left ('↙' at top-right corner)
        (bx1 + diag_gap, by0 - diag_gap - d_cy, d_cx, d_cy, "1", "0"),
        # 4. Bottom-right of Tree ID, pointing up-left ('↖' at bottom-right corner)
        (bx1 + diag_gap, by1 + diag_gap, d_cx, d_cy, "1", "1"),
        # 5. Top-left of Tree ID, pointing down-right ('↘' at top-left corner)
        (bx0 - diag_gap - d_cx, by0 - diag_gap - d_cy, d_cx, d_cy, "0", "0"),
        # 6. Bottom-left of Tree ID, pointing up-right ('↗' at bottom-left corner)
        (bx0 - diag_gap - d_cx, by1 + diag_gap, d_cx, d_cy, "0", "1"),
    ]

    best_cand: tuple[int, int, int, int, str, str] | None = None
    best_penalty: tuple[int, int, int] | None = None

    for idx, cand in enumerate(candidates):
        px, py, cx, cy, fh, fv = cand
        in_bounds = 0 if (0 <= px and px + cx <= img_cx and 0 <= py and py + cy <= img_cy) else 1
        cpx = max(0, min(img_cx - cx, px))
        cpy = max(0, min(img_cy - cy, py))
        arect = (cpx, cpy - 20000, cpx + cx, cpy + cy + 20000)
        overlap = sum(_rect_overlap_area(arect, ob) for ob in avoid_boxes)
        penalty = (overlap, in_bounds, idx)
        if best_penalty is None or penalty < best_penalty:
            best_penalty = penalty
            best_cand = (cpx, cpy, cx, cy, fh, fv)
            if penalty == (0, 0, 0):
                break

    assert best_cand is not None
    return best_cand


def _make_red_arrow_run(
    tip_x: int,
    tip_y: int,
    img_cx: int,
    img_cy: int,
    docpr_id: int,
    rel_height: int,
    tree_label: str,
    *,
    label_box: tuple[int, int, int, int] | None = None,
    avoid_boxes: list[tuple[int, int, int, int]] | None = None,
    placed_arrows_out: list[tuple[int, int, int, int]] | None = None,
) -> etree._Element:
    """Build a native draggable Word red DrawingML arrow placed cleanly behind the Tree ID without occlusion."""
    box = label_box if label_box is not None else (tip_x, tip_y, tip_x, tip_y)
    obstacles = list(avoid_boxes) if avoid_boxes is not None else [box]
    pos_x, pos_y, cx, cy, flip_h, flip_v = _choose_arrow_placement(box, img_cx, img_cy, obstacles)
    if placed_arrows_out is not None:
        placed_arrows_out.append((pos_x, pos_y - 18000, pos_x + cx, pos_y + cy + 18000))

    safe_name = re.sub(r"[^A-Za-z0-9_\- ]+", "", f"Arrow {tree_label}")

    xml = f"""
    <w:r xmlns:w="{W_NS}" xmlns:wp="{WP_NS}" xmlns:wp14="{WP14_NS}" xmlns:a="{A_NS}" xmlns:wps="{WPS_NS}">
      <w:drawing>
        <wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0"
                   relativeHeight="{rel_height}" behindDoc="0" locked="0"
                   layoutInCell="1" allowOverlap="1">
          <wp:simplePos x="0" y="0"/>
          <wp:positionH relativeFrom="column">
            <wp:posOffset>{pos_x}</wp:posOffset>
          </wp:positionH>
          <wp:positionV relativeFrom="paragraph">
            <wp:posOffset>{pos_y}</wp:posOffset>
          </wp:positionV>
          <wp:extent cx="{cx}" cy="{cy}"/>
          <wp:effectExtent l="57150" t="38100" r="65405" b="57150"/>
          <wp:wrapNone/>
          <wp:docPr id="{docpr_id}" name="{safe_name}"/>
          <wp:cNvGraphicFramePr/>
          <a:graphic>
            <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
              <wps:wsp>
                <wps:cNvCnPr/>
                <wps:spPr>
                  <a:xfrm flipH="{flip_h}" flipV="{flip_v}">
                    <a:off x="0" y="0"/>
                    <a:ext cx="{cx}" cy="{cy}"/>
                  </a:xfrm>
                  <a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>
                  <a:ln w="38100">
                    <a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>
                    <a:tailEnd type="triangle"/>
                  </a:ln>
                </wps:spPr>
                <wps:style>
                  <a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef>
                  <a:fillRef idx="0"><a:schemeClr val="accent1"/></a:fillRef>
                  <a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef>
                  <a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef>
                </wps:style>
                <wps:bodyPr/>
              </wps:wsp>
            </a:graphicData>
          </a:graphic>
        </wp:anchor>
      </w:drawing>
    </w:r>
    """
    return etree.fromstring(xml)


def build_form3_docx(
    *,
    template_path: Path,
    output_path: Path,
    estate_english: str,
    work_date: date,
    trees: list[dict[str, str]],
    plan_crops: list[PlanCrop],
) -> Path:
    """Generate a Form 3 Routine Completion Report .docx using atomic temp-file write."""
    date_str = work_date.strftime("%d/%m/%Y")

    with zipfile.ZipFile(template_path, "r") as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}

    doc_root = etree.fromstring(entries["word/document.xml"])
    rels_root = etree.fromstring(entries["word/_rels/document.xml.rels"])
    ct_root = etree.fromstring(entries["[Content_Types].xml"])

    id_counter = [_next_docpr_id(doc_root)]
    tbls = doc_root.xpath("//w:body/w:tbl", namespaces=NS)
    if len(tbls) < 5:
        raise ValueError(f"Blank template structure unexpected: expected >=5 tables, got {len(tbls)}")

    # 1. Update top-right 'To :' cell (tbl[0] R0C4)
    top_tbl = tbls[0]
    r0_cells = top_tbl.xpath("w:tr[1]/w:tc", namespaces=NS)
    if len(r0_cells) >= 5:
        to_cell = r0_cells[4]
        # Preserve original run formatting if available
        orig_rPr = to_cell.xpath(".//w:r/w:rPr", namespaces=NS)
        saved_rPr = copy.deepcopy(orig_rPr[0]) if orig_rPr else None
        for p in to_cell.xpath("w:p", namespaces=NS):
            to_cell.remove(p)
        p = etree.SubElement(to_cell, _w("p"))
        r = etree.SubElement(p, _w("r"))
        if saved_rPr is not None:
            r.append(saved_rPr)
        t = etree.SubElement(r, _w("t"))
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t.text = f"{estate_english.strip()}/EMO"

    # 2. Update Summary Table (tbl[1])
    summary_tbl = tbls[1]
    summary_rows = summary_tbl.xpath("w:tr", namespaces=NS)
    proto_summary_row = copy.deepcopy(summary_rows[1])
    for old_r in summary_rows[1:]:
        summary_tbl.remove(old_r)

    rows_to_render = trees if trees else [{"tree_id": "", "species": "", "dbh": "", "height": "", "crown_spread": ""}]
    for tree in rows_to_render:
        new_tr = copy.deepcopy(proto_summary_row)
        tcs = new_tr.xpath("w:tc", namespaces=NS)
        if len(tcs) >= 8:
            _set_cell_text(tcs[0], tree.get("tree_id", ""), italic=False)
            _set_cell_text(tcs[1], tree.get("species", ""), italic=True)
            _set_cell_text(tcs[2], tree.get("dbh", ""), italic=False)
            _set_cell_text(tcs[3], tree.get("height", ""), italic=False)
            _set_cell_text(tcs[4], tree.get("crown_spread", ""), italic=False)
            _set_cell_text(tcs[5], "", italic=False)  # Sign and symptoms: intentionally blank
            _set_cell_text(tcs[6], "", italic=False)  # Mitigation measures: intentionally blank
            _set_cell_text(tcs[7], date_str, italic=False)
        summary_tbl.append(new_tr)

    # 3. Update Location Plan Table (tbl[2])
    plan_tbl = tbls[2]
    plan_cell = plan_tbl.xpath("w:tr[1]/w:tc[1]", namespaces=NS)[0]
    existing_ps = plan_cell.xpath("w:p", namespaces=NS)
    # Keep the first paragraph ('Location Plan:') and strip any old drawings from it
    header_p = existing_ps[0] if existing_ps else etree.SubElement(plan_cell, _w("p"))
    for d in header_p.xpath(".//w:drawing | .//w:pict | .//mc:AlternateContent", namespaces={**NS, "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006"}):
        parent = d.getparent()
        if parent is not None:
            parent.remove(d)
    for extra_p in existing_ps[1:]:
        plan_cell.remove(extra_p)

    # Ensure png content type exists
    has_png_ct = any(
        el.attrib.get("Extension", "").lower() == "png"
        for el in ct_root.findall(f"{{{CT_NS}}}Default")
    )
    if not has_png_ct:
        ct_el = etree.SubElement(ct_root, f"{{{CT_NS}}}Default")
        ct_el.set("Extension", "png")
        ct_el.set("ContentType", "image/png")

    # Find next available rId
    existing_rids = [
        int(m.group(1))
        for rel in rels_root.findall(f"{{{RELS_NS}}}Relationship")
        if (m := re.match(r"rId(\d+)", rel.attrib.get("Id", "")))
    ]
    next_rid_num = (max(existing_rids) if existing_rids else 10) + 1
    rel_height_base = 252000000

    for idx, crop in enumerate(plan_crops):
        media_name = f"media/location_plan_{idx + 1}.png"
        entries[f"word/{media_name}"] = crop.png_bytes

        rid = f"rId{next_rid_num}"
        next_rid_num += 1
        rel_el = etree.SubElement(rels_root, f"{{{RELS_NS}}}Relationship")
        rel_el.set("Id", rid)
        rel_el.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image")
        rel_el.set("Target", media_name)

        # Compute display dimensions in EMU preserving aspect ratio
        aspect = crop.height_px / max(crop.width_px, 1)
        img_cx = MAX_PLAN_WIDTH_EMU
        img_cy = int(round(img_cx * aspect))
        if img_cy > MAX_PLAN_HEIGHT_EMU:
            img_cy = MAX_PLAN_HEIGHT_EMU
            img_cx = int(round(img_cy / max(aspect, 0.01)))

        p = etree.SubElement(plan_cell, _w("p"))
        pPr = etree.SubElement(p, _w("pPr"))
        spacing = etree.SubElement(pPr, _w("spacing"))
        spacing.set(_w("before"), "60")
        spacing.set(_w("after"), "60")

        # Precompute all Tree ID bounding boxes in EMU so arrows never overlap any Tree ID or neighbor arrow
        label_boxes_emu: list[tuple[int, int, int, int]] = []
        for pt in crop.tree_points:
            tx = int(round(pt.x_frac * img_cx))
            ty = int(round(pt.y_frac * img_cy))
            if pt.x1_frac > pt.x0_frac or pt.y1_frac > pt.y0_frac:
                bx0 = int(round(pt.x0_frac * img_cx))
                by0 = int(round(pt.y0_frac * img_cy))
                bx1 = max(bx0 + 1, int(round(pt.x1_frac * img_cx)))
                by1 = max(by0 + 1, int(round(pt.y1_frac * img_cy)))
            else:
                bx0, by0, bx1, by1 = tx, ty, tx, ty
            label_boxes_emu.append((bx0, by0, bx1, by1))

        placed_arrows_emu: list[tuple[int, int, int, int]] = []

        # Add anchored draggable red arrows in the SAME paragraph as the inline image
        for pt_i, pt in enumerate(crop.tree_points):
            tip_x = int(round(pt.x_frac * img_cx))
            tip_y = int(round(pt.y_frac * img_cy))
            arrow_docpr_id = id_counter[0]
            id_counter[0] += 2
            p.append(
                _make_red_arrow_run(
                    tip_x=tip_x,
                    tip_y=tip_y,
                    img_cx=img_cx,
                    img_cy=img_cy,
                    docpr_id=arrow_docpr_id,
                    rel_height=rel_height_base + idx * 1000 + pt_i * 10,
                    tree_label=pt.tree_id,
                    label_box=label_boxes_emu[pt_i],
                    avoid_boxes=label_boxes_emu + placed_arrows_emu,
                    placed_arrows_out=placed_arrows_emu,
                )
            )

        # Add the inline Location Plan image
        img_docpr_id = id_counter[0]
        id_counter[0] += 2
        p.append(_make_inline_image_run(rid, img_cx, img_cy, img_docpr_id, f"LocationPlan_{idx + 1}"))

    # 4. Update Photos showing the Mitigations Table (tbl[3])
    photos_tbl = tbls[3]
    photo_rows = photos_tbl.xpath("w:tr", namespaces=NS)
    # Rows 0, 1, 2 are headers; row 3 is the first tree row prototype
    if len(photo_rows) >= 4:
        proto_photo_row = copy.deepcopy(photo_rows[3])
        for old_r in photo_rows[3:]:
            photos_tbl.remove(old_r)

        for tree in rows_to_render:
            new_pr = copy.deepcopy(proto_photo_row)
            _reassign_drawing_ids(new_pr, id_counter)
            tcs = new_pr.xpath("w:tc", namespaces=NS)
            if len(tcs) >= 4:
                _set_cell_text(tcs[0], tree.get("tree_id", ""), italic=False)
                _set_cell_text(tcs[3], date_str, italic=False)
            photos_tbl.append(new_pr)

    # 5. Replace all remaining xx/xx/2026 dates (header, Photos Before/After textboxes, Signature table)
    _replace_all_dates(doc_root, date_str)

    entries["word/document.xml"] = etree.tostring(doc_root, xml_declaration=True, encoding="UTF-8", standalone=True)
    entries["word/_rels/document.xml.rels"] = etree.tostring(rels_root, xml_declaration=True, encoding="UTF-8", standalone=True)
    entries["[Content_Types].xml"] = etree.tostring(ct_root, xml_declaration=True, encoding="UTF-8", standalone=True)

    # Atomic write: write to temp file in same directory, then rename
    output_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_out = output_path.with_suffix(".docx.tmp")
    with zipfile.ZipFile(tmp_out, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)
    os.replace(tmp_out, output_path)
    return output_path
