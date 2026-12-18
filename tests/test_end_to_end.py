"""End-to-end tests for housing-report-preparation."""

from __future__ import annotations

import shutil
import time
import zipfile
from datetime import date
from pathlib import Path

import pytest
from lxml import etree

from data_sources import (
    load_attendance_for_date,
    load_referral_and_estates,
    load_tram_tree_data,
    parse_attendance_cell,
    scan_photo_folder,
)
from docx_builder import (
    NS,
    build_form3_docx,
    build_output_filename,
    inspect_existing_docx,
)
from pdf_plan import extract_location_plans
from web_app import create_app

INSPECT_DIR = Path("/tmp/form3_inspect")
HAS_REAL_DATA = (INSPECT_DIR / "ALL_attendance_GA.xlsx").is_file()


def test_parse_attendance_cell():
    it1 = parse_attendance_cell("CSWE-T0061 修")
    assert it1 is not None and it1.tree_id == "CSWE-T0061" and it1.is_pure_pruning is True

    it2 = parse_attendance_cell("SMP-A0298 斬")
    assert it2 is not None and it2.is_pure_pruning is False

    it3 = parse_attendance_cell("CO-T0089 噴藥,拉帆布")
    assert it3 is not None and it3.is_pure_pruning is False

    it4 = parse_attendance_cell("HMT-T1524 修+噴藥")
    assert it4 is not None and it4.is_pure_pruning is False

    it5 = parse_attendance_cell("LKK-T0181(樹牌不見了) 修")
    assert it5 is not None and it5.tree_id == "LKK-T0181" and it5.is_pure_pruning is True
    assert "樹牌不見了" in it5.note

    it6 = parse_attendance_cell("沒有樹牌T0062旁 修")
    assert it6 is not None and it6.is_pure_pruning is False and it6.has_no_tag is True


def test_photo_folder_crosscheck_with_staff_initial_and_ks(tmp_path: Path):
    # Simulate \\diskstation\Photo\Tree Maintenance\GA\2026-10月\20261027\油塘邨 R\YAT-T0604 修 KS0057
    est_dir = tmp_path / "2026-10月" / "20261027" / "油塘邨 R"
    (est_dir / "YAT-T0604 修 KS0057").mkdir(parents=True)
    (est_dir / "YAT-T0610 修").mkdir(parents=True)
    (est_dir / "YAT-T0612 修").mkdir(parents=True)

    res = scan_photo_folder(
        photo_root=tmp_path,
        target_date=date(2026, 10, 27),
        estate_chinese="油塘邨",
        attendance_routine_ids=["YAT-T0610", "YAT-T0611"],
    )
    assert res.estate_folder_found is True
    assert res.staff_done_mark == "R"
    assert res.photo_ks_refs == {"YAT-T0604": "KS0057"}
    assert res.missing_in_photos == ["YAT-T0611"]
    assert res.extra_in_photos == ["YAT-T0612"]


@pytest.mark.skipif(not HAS_REAL_DATA, reason="Real Drive samples not present in /tmp/form3_inspect")
def test_real_cswe_co_hahq_end_to_end(tmp_path: Path):
    # 1. Load Referral SummaryTable & Estate map
    refs, registry = load_referral_and_estates(INSPECT_DIR / "referral_20261203.xlsx")
    assert len(refs) > 50
    cswe_info = registry.lookup("Cheung Sha Wan Estate")
    assert cswe_info is not None and cswe_info.prefix == "CSWE" and cswe_info.chinese_name == "長沙灣邨"

    # 2. Load Attendance for 2026-10-05
    att = load_attendance_for_date(INSPECT_DIR / "ALL_attendance_GA.xlsx", date(2026, 10, 5))
    assert "Cheung Sha Wan Estate" in att
    cswe_ids = [it.tree_id for it in att["Cheung Sha Wan Estate"] if it.is_pure_pruning]
    assert "CSWE-T0061" in cswe_ids and "CSWE-T0155" in cswe_ids

    # 3. Load TRAM Excel & PDF for CSWE, CO, HAHQ
    cswe_tram = load_tram_tree_data(INSPECT_DIR / "tram" / "CSWE")
    assert cswe_tram["CSWE-T0061"]["dbh"] != ""
    assert "Bischofia" in cswe_tram["CSWE-T0061"]["species"]

    cswe_plans = extract_location_plans(
        sorted((INSPECT_DIR / "tram" / "CSWE").glob("*.pdf")),
        ["CSWE-T0061", "CSWE-T0062", "CSWE-T0070", "CSWE-T0144", "CSWE-T0155"],
    )
    assert len(cswe_plans.crops) >= 1
    assert cswe_plans.missing_trees == []

    # Test HAHQ zero-padding normalization (HAHQ-T0014 in Excel vs HAHQ-T014 in PDF)
    hahq_plans = extract_location_plans(
        sorted((INSPECT_DIR / "tram" / "HAHQ").glob("*.pdf")),
        ["HAHQ-T0014", "HAHQ-T0015", "HAHQ-T0019"],
    )
    assert len(hahq_plans.crops) >= 1
    assert hahq_plans.missing_trees == []

    # Test CO multi-PDF selection
    co_plans = extract_location_plans(
        sorted((INSPECT_DIR / "tram" / "CO").glob("*.pdf")),
        ["CO-T0055", "CO-T0120", "CO-T0177"],
    )
    assert len(co_plans.crops) >= 1
    assert co_plans.missing_trees == []

    # 4. Build Form 3 Word doc for CSWE and verify XML structure & overwrite protection
    tpl = Path(__file__).resolve().parent.parent / "templates_docx" / "TSC_Form_03_Blank_Template.docx"
    out_dir = tmp_path / "out"
    out_name = build_output_filename("Cheung Sha Wan Estate", date(2026, 10, 5))
    assert out_name == "TSC_Form 03 Cheung Sha Wan Estate 20261005.docx"
    out_path = out_dir / out_name

    trees = [cswe_tram[t] for t in ["CSWE-T0061", "CSWE-T0062", "CSWE-T0070", "CSWE-T0144", "CSWE-T0155"]]
    build_form3_docx(
        template_path=tpl,
        output_path=out_path,
        estate_english="Cheung Sha Wan Estate",
        work_date=date(2026, 10, 5),
        trees=trees,
        plan_crops=cswe_plans.crops,
    )
    assert out_path.is_file()

    with zipfile.ZipFile(out_path) as z:
        doc = etree.fromstring(z.read("word/document.xml"))
        # No leftover xx/xx/2026 anywhere
        all_text = "".join(doc.xpath(".//w:t/text()", namespaces=NS))
        assert "xx/xx/2026" not in all_text
        assert "Cheung Sha Wan Estate/EMO" in all_text
        assert "05/10/2026" in all_text
        # All wp:docPr IDs must be globally unique
        ids = [el.attrib["id"] for el in doc.xpath(".//wp:docPr", namespaces=NS)]
        assert len(ids) == len(set(ids))
        # Summary table has 1 header + 5 tree rows; Sign/Mitigation blank
        tbls = doc.xpath("//w:body/w:tbl", namespaces=NS)
        assert len(tbls[1].xpath("w:tr", namespaces=NS)) == 6
        # Location Plan has >=1 inline image and 5 native red arrows
        assert len(tbls[2].xpath(".//a:blip", namespaces=NS)) >= 1
        assert len(tbls[2].xpath(".//wps:wsp", namespaces=NS)) == 5
        # Photos table has 3 header + 5 tree rows
        assert len(tbls[3].xpath("w:tr", namespaces=NS)) == 8

    # 5. Overwrite protection checks
    assert inspect_existing_docx(out_dir, out_name).status == "draft"
    # Copy real Finished CSWE (which has photos & symptoms) -> must be detected as "edited"
    finished_cswe = INSPECT_DIR / "finished" / "cheung_sha_wan_finished.docx"
    if finished_cswe.is_file():
        shutil.copy2(finished_cswe, out_path)
        st = inspect_existing_docx(out_dir, out_name)
        assert st.status == "edited"
        assert st.has_photos is True
        assert st.has_manual_text is True


@pytest.mark.skipif(not HAS_REAL_DATA, reason="Real Drive samples not present in /tmp/form3_inspect")
def test_flask_web_app_api(tmp_path: Path):
    app = create_app(data_dir=tmp_path / "data", portal_secret="")
    client = app.test_client()

    # Health check
    r = client.get("/health")
    assert r.status_code == 200
    assert r.get_json()["status"] == "ok"

    # Save settings pointing to real Drive samples
    out_dir = tmp_path / "server_out"
    out_dir.mkdir()
    r = client.post(
        "/api/settings",
        json={
            "attendance_path": str(INSPECT_DIR / "ALL_attendance_GA.xlsx"),
            "referral_path": str(INSPECT_DIR / "referral_20261203.xlsx"),
            "tram_root": str(INSPECT_DIR / "tram"),
            "photo_root": "",
            "output_dir": str(out_dir),
        },
    )
    assert r.status_code == 200

    # Inspect 2026-10-05
    r = client.get("/api/inspect?date=2026-10-05")
    assert r.status_code == 200
    data = r.get_json()
    cswe = next(e for e in data["estates"] if e["estate_prefix"] == "CSWE")
    assert cswe["routine_count"] >= 5
    assert cswe["existing_file"]["status"] == "new"

    # Generate CSWE
    r = client.post(
        "/api/generate",
        json={
            "date": "2026-10-05",
            "save_to_server": True,
            "estates": [
                {
                    "estate_english": cswe["estate_english"],
                    "estate_prefix": "CSWE",
                    "tree_ids": ["CSWE-T0061", "CSWE-T0062", "CSWE-T0070", "CSWE-T0144", "CSWE-T0155"],
                    "save_mode": "normal",
                }
            ],
        },
    )
    assert r.status_code == 200
    job_id = r.get_json()["job_id"]

    for _ in range(30):
        jr = client.get(f"/api/jobs/{job_id}").get_json()
        if jr["status"] in ("done", "error"):
            break
        time.sleep(0.2)
    assert jr["status"] == "done"
    assert jr["results"][0]["status"] == "success"
    assert (out_dir / "TSC_Form 03 Cheung Sha Wan Estate 20261005.docx").is_file()


def test_shared_estates_csv_seeding_and_live_sync(tmp_path: Path, monkeypatch):
    from data_sources import load_estates_csv, resolve_estates_csv_path

    data_root = tmp_path / "intranet_data"
    monkeypatch.setenv("INTRANET_DATA_DIR", str(data_root))
    monkeypatch.delenv("HOUSING_ESTATES_PATH", raising=False)

    # First lookup auto-seeds INTRANET_DATA_DIR/shared/estates.csv from built-in estates.csv
    resolved = resolve_estates_csv_path()
    expected = data_root / "shared" / "estates.csv"
    assert resolved == expected
    assert expected.is_file()
    baseline = load_estates_csv()
    assert len(baseline) > 0

    # Updating shared/estates.csv (e.g. from Housing Work Order) is reflected immediately without restart
    with expected.open("a", encoding="utf-8", newline="") as f:
        f.write("\nShared Sync Estate,共享測試邨,SSE\n")
    updated = load_estates_csv()
    assert any(e.prefix == "SSE" and e.chinese_name == "共享測試邨" for e in updated)


def test_portal_sso_csrf_and_waitress_3x_compatibility(tmp_path: Path):
    import http.client
    import json
    import threading
    import waitress
    from web_app import create_app

    secret = "form3-portal-secret-2026"
    app = create_app(
        data_dir=tmp_path / "app_data",
        portal_secret=secret,
        portal_internal_url="http://127.0.0.1:1",
    )
    client = app.test_client()

    # /health and /api/health stay exempt and expose sso_configured=True
    for endpoint in ("/health", "/api/health"):
        r = client.get(endpoint)
        assert r.status_code == 200
        assert r.headers.get("Access-Control-Allow-Origin") is None
        assert r.get_json()["sso_configured"] is True

    # Direct access blocked when secret is configured
    assert client.get("/api/status", environ_base={"REMOTE_ADDR": "127.0.0.1"}).status_code == 403

    # Real Waitress 3.x server with clear_untrusted_proxy_headers=False accepts proxied LAN POST with :80 normalization
    srv = waitress.create_server(
        app,
        host="127.0.0.1",
        port=0,
        threads=4,
        clear_untrusted_proxy_headers=False,
    )
    port = srv.effective_port
    t = threading.Thread(target=srv.run, daemon=True)
    t.start()
    try:
        conn = http.client.HTTPConnection("127.0.0.1", port, timeout=5)
        body = json.dumps({"output_dir": str(tmp_path / "out")}).encode("utf-8")
        conn.request(
            "POST",
            "/api/settings",
            body=body,
            headers={
                "Host": f"127.0.0.1:{port}",
                "Content-Type": "application/json",
                "X-Portal-Secret": secret,
                "X-Portal-User": "boss",
                "X-Portal-Role": "admin",
                "X-Portal-Host": "192.168.1.53:80",
                "X-Portal-Client-IP": "192.168.1.88",
                "X-Forwarded-Host": "192.168.1.53:80",
                "Origin": "http://192.168.1.53",
            },
        )
        resp = conn.getresponse()
        resp_body = json.loads(resp.read().decode("utf-8"))
        conn.close()
        assert resp.status == 200
        assert resp_body["ok"] is True

        # Non-admin blocked from /api/settings
        conn_u = http.client.HTTPConnection("127.0.0.1", port, timeout=5)
        conn_u.request(
            "POST",
            "/api/settings",
            body=body,
            headers={
                "Host": f"127.0.0.1:{port}",
                "Content-Type": "application/json",
                "X-Portal-Secret": secret,
                "X-Portal-User": "nina",
                "X-Portal-Role": "user",
                "X-Portal-Host": "192.168.1.53",
                "Origin": "http://192.168.1.53",
            },
        )
        resp_u = conn_u.getresponse()
        resp_u.read()
        conn_u.close()
        assert resp_u.status == 403
    finally:
        srv.close()


def test_ocr_discovery_and_tsv_without_pytesseract(tmp_path: Path, monkeypatch):
    import pdf_plan

    # Simulate UB-Mannheim per-user Windows install under %LOCALAPPDATA%\Programs\Tesseract-OCR
    local_app = tmp_path / "LocalAppData"
    fake_exe = local_app / "Programs" / "Tesseract-OCR" / "tesseract.exe"
    fake_exe.parent.mkdir(parents=True)
    fake_exe.write_bytes(b"")

    monkeypatch.setattr(pdf_plan, "_is_rapidocr_available", lambda: False)
    monkeypatch.delenv("TESSERACT_CMD", raising=False)
    monkeypatch.delenv("TESSERACT_PATH", raising=False)
    monkeypatch.setenv("LOCALAPPDATA", str(local_app))
    monkeypatch.setenv("ProgramW6432", "")
    monkeypatch.setenv("ProgramFiles", "")
    monkeypatch.setenv("ProgramFiles(x86)", "")
    monkeypatch.setenv("USERPROFILE", str(tmp_path / "empty_user"))
    monkeypatch.setenv("ChocolateyInstall", "")
    monkeypatch.setattr(pdf_plan.shutil, "which", lambda _name: None)

    st = pdf_plan.get_ocr_status()
    assert st["available"] is True
    assert st["path"] == str(fake_exe)
    assert st["reason"] == "已就緒"

    # Explicit TESSERACT_CMD overrides off-path search
    custom_exe = tmp_path / "custom" / "tesseract.exe"
    custom_exe.parent.mkdir(parents=True)
    custom_exe.write_bytes(b"")
    monkeypatch.setenv("TESSERACT_CMD", str(custom_exe))
    st2 = pdf_plan.get_ocr_status()
    assert st2["available"] is True
    assert st2["path"] == str(custom_exe)

    # Missing binary returns clear Chinese diagnostic
    monkeypatch.delenv("TESSERACT_CMD", raising=False)
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "missing"))
    st3 = pdf_plan.get_ocr_status()
    assert st3["available"] is False
    assert "Tesseract" in str(st3["reason"])

    # Direct TSV parser handles Tesseract stdout without pytesseract (including quote characters)
    sample_tsv = (
        "level\tpage_num\tblock_num\tpar_num\tline_num\tword_num\tleft\ttop\twidth\theight\tconf\ttext\n"
        "5\t1\t1\t1\t1\t1\t10\t20\t50\t18\t95\tCSWE-T0061\n"
        '5\t1\t1\t1\t1\t2\t80\t40\t35\t16\t88\t"T00O7"\n'
    )
    parsed = pdf_plan._parse_tesseract_tsv(sample_tsv)
    assert parsed["text"] == ["CSWE-T0061", '"T00O7"']
    assert parsed["left"] == [10, 80]
    assert parsed["top"] == [20, 40]
    assert parsed["width"] == [50, 35]
    assert parsed["height"] == [18, 16]
    assert pdf_plan._normalize_ocr_tree_token(parsed["text"][1]) == "T0007"

    # End-to-end _run_tesseract_tsv invokes CLI with sibling tessdata env and parses output
    from PIL import Image
    import subprocess

    tess_dir = tmp_path / "TessBin"
    (tess_dir / "tessdata").mkdir(parents=True)
    stub_exe = tess_dir / "tesseract.exe"
    stub_exe.write_bytes(b"")

    captured_calls: list[dict[str, object]] = []

    def fake_run(cmd_args, **kwargs):
        captured_calls.append({"args": cmd_args, "env": kwargs.get("env", {})})
        return subprocess.CompletedProcess(cmd_args, 0, stdout=sample_tsv, stderr="")

    monkeypatch.delenv("TESSDATA_PREFIX", raising=False)
    monkeypatch.setattr(pdf_plan.subprocess, "run", fake_run)
    img = Image.new("L", (40, 20), color=255)
    run_res = pdf_plan._run_tesseract_tsv(img, str(stub_exe), off_path=True)
    assert run_res["text"] == ["CSWE-T0061", '"T00O7"']
    assert captured_calls[0]["args"][0] == str(stub_exe)
    assert captured_calls[0]["args"][-1] == "tsv"
    assert captured_calls[0]["env"]["TESSDATA_PREFIX"] == str(tess_dir / "tessdata")

    # /api/status exposes sources.ocr cleanly without pytesseract installed
    monkeypatch.setenv("TESSERACT_CMD", str(stub_exe))
    app = create_app(data_dir=tmp_path / "status_data", portal_secret="")
    resp = app.test_client().get("/api/status")
    assert resp.status_code == 200
    ocr_info = resp.get_json()["sources"]["ocr"]
    assert ocr_info["available"] is True
    assert ocr_info["path"] == str(stub_exe)
    assert ocr_info["reason"] == "已就緒"


def test_hpmg_slash_prefix_tram_lookup_and_deep_pdf_scan(tmp_path: Path):
    from data_sources import (
        EstateInfo,
        EstateRegistry,
        collect_tram_pdfs_multi,
        find_tram_estate_dir,
        lookup_tram_tree,
        parse_attendance_cell,
    )

    # Attendance parser preserves H/PMG-T0007, HPMG-T0007, and alphanumeric HTA1-T0012
    p1 = parse_attendance_cell("H/PMG-T0007 修")
    assert p1 is not None and p1.tree_id == "H/PMG-T0007" and p1.is_pure_pruning is True
    p2 = parse_attendance_cell("HPMG-T0023 修")
    assert p2 is not None and p2.tree_id == "HPMG-T0023" and p2.is_pure_pruning is True
    p3 = parse_attendance_cell("HTA1-T0012 修")
    assert p3 is not None and p3.tree_id == "HTA1-T0012" and p3.is_pure_pruning is True

    # EstateRegistry resolves HPMG -> H/PMG
    reg = EstateRegistry([EstateInfo("Po Ming Court (HAP)", "寶明苑", "H/PMG")])
    assert reg.lookup(tree_id="HPMG-T0007") is not None
    assert reg.lookup(tree_id="HPMG-T0007").prefix == "H/PMG"

    # Windows TRAM folder named HPMG (no slash allowed on Windows) matches estates.csv code H/PMG
    tram_root = tmp_path / "TRAM_2025"
    deep_pdf = tram_root / "HPMG" / "Plan" / "2025" / "HPMG_Location_Drawing.PDF"
    deep_pdf.parent.mkdir(parents=True)
    deep_pdf.write_bytes(b"%PDF-1.4\n")

    matched_dir = find_tram_estate_dir(tram_root, "H/PMG", estate_english="Po Ming Court (HAP)", estate_chinese="寶明苑")
    assert matched_dir == tram_root / "HPMG"
    pdfs = collect_tram_pdfs_multi([matched_dir])
    assert pdfs == [deep_pdf]

    # lookup_tram_tree bridges HPMG-T0007 <-> H/PMG-T0007 <-> PMG-T0007 and zero-padding
    tram_trees = {
        "H/PMG-T0007": {"tree_id": "H/PMG-T0007", "species": "Ficus", "dbh": "200", "height": "8", "crown_spread": "5"},
        "PMG-T0023": {"tree_id": "PMG-T0023", "species": "Celtis", "dbh": "180", "height": "7", "crown_spread": "4"},
        "HAHQ-T014": {"tree_id": "HAHQ-T014", "species": "Bauhinia", "dbh": "150", "height": "6", "crown_spread": "4"},
    }
    assert lookup_tram_tree(tram_trees, "HPMG-T0007")["species"] == "Ficus"
    assert lookup_tram_tree(tram_trees, "HPMG-T0023")["species"] == "Celtis"
    assert lookup_tram_tree(tram_trees, "HAHQ-T0014")["species"] == "Bauhinia"


def test_title_block_text_does_not_skip_ocr_and_prefix_matching(tmp_path: Path, monkeypatch):
    import pymupdf
    import pdf_plan

    # Create a PDF page whose only selectable text is CAD title-block tokens ('A1', 'P1', 'R0')
    pdf_file = tmp_path / "STA_Tree_Location_Plan.pdf"
    doc = pymupdf.open()
    page = doc.new_page(width=842, height=595)
    page.insert_text((700, 560), "Paper Size: A1  Rev R0  Phase P1", fontsize=10)
    doc.save(pdf_file)
    doc.close()

    ocr_called = {"count": 0}

    def fake_ocr(_pdf_path, _page, _pno):
        ocr_called["count"] += 1
        return [
            ("STA-T0006", pymupdf.Rect(120, 120, 160, 132)),
            ("H/PMG-T0007", pymupdf.Rect(220, 120, 270, 132)),
            ("C0-T0020", pymupdf.Rect(320, 120, 360, 132)),
            ("HAHO-T014", pymupdf.Rect(420, 120, 465, 132)),
        ]

    monkeypatch.setattr(pdf_plan, "_extract_page_labels_ocr", fake_ocr)
    monkeypatch.setattr(pdf_plan, "_find_tesseract_bin", lambda: ("/usr/bin/tesseract", False))

    res = pdf_plan.extract_location_plans(
        [pdf_file],
        ["STA-T0006", "HPMG-T0007", "CO-T0020", "HAHQ-T0014"],
    )
    assert ocr_called["count"] == 1
    assert set(res.matched_trees) == {"STA-T0006", "HPMG-T0007", "CO-T0020", "HAHQ-T0014"}
    assert res.missing_trees == []
    assert len(res.crops) >= 1
    assert any("OCR=4" in d for d in res.diagnostics)

    # Empty OCR pass must NOT poison the disk cache
    monkeypatch.undo()
    cache_file = pdf_plan._ocr_cache_path(pdf_file, 0, engine_tag="v6_tess")
    cache_file.unlink(missing_ok=True)
    monkeypatch.setattr(pdf_plan, "_is_rapidocr_available", lambda: False)
    monkeypatch.setattr(pdf_plan, "_find_tesseract_bin", lambda: ("/usr/bin/tesseract", False))
    monkeypatch.setattr(pdf_plan, "_run_tiled_ocr_pass", lambda *_a, **_kw: [])
    doc2 = pymupdf.open(pdf_file)
    try:
        assert pdf_plan._extract_page_labels_ocr(pdf_file, doc2[0], 0) == []
        assert not cache_file.exists()
    finally:
        doc2.close()


def _make_synthetic_referral_docx(
    path: Path,
    summary_rows: list[tuple[str, str]],
    photo_rows: list[tuple[str, bool, bool, str, str]],
) -> None:
    """Create a minimal Form 03 .docx for testing inspect_referral_docx.

    summary_rows: [(tree_id, completion_date_text), ...]
    photo_rows: [(tree_id_text, has_before_img, has_after_img, after_text, comp_date_text), ...]
    """
    path.parent.mkdir(parents=True, exist_ok=True)
    img_xml = "<w:drawing><a:blip/></w:drawing>"

    sum_trs = [
        "<w:tr>"
        "<w:tc><w:p><w:r><w:t>Tree ID</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>Tree Species</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>Date of Completion (Note)</w:t></w:r></w:p></w:tc>"
        "</w:tr>"
    ]
    for tid, dt in summary_rows:
        sum_trs.append(
            f"<w:tr>"
            f"<w:tc><w:p><w:r><w:t>{tid}</w:t></w:r></w:p></w:tc>"
            f"<w:tc><w:p><w:r><w:t>Ficus microcarpa</w:t></w:r></w:p></w:tc>"
            f"<w:tc><w:p><w:r><w:t>{dt}</w:t></w:r></w:p></w:tc>"
            f"</w:tr>"
        )

    photo_trs = [
        "<w:tr><w:tc><w:tcPr><w:gridSpan w:val='4'/></w:tcPr><w:p><w:r><w:t>Photos showing the Mitigations</w:t></w:r></w:p></w:tc></w:tr>",
        "<w:tr><w:tc><w:tcPr><w:gridSpan w:val='4'/></w:tcPr><w:p><w:r><w:t>The photos should be able to clearly illustrate the difference before and after the remedial action taken; and Corresponding date of completion MUST be provided.</w:t></w:r></w:p></w:tc></w:tr>",
        "<w:tr>"
        "<w:tc><w:p><w:r><w:t>Tree ID.</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>Before</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>After</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>CompletionDate</w:t></w:r></w:p></w:tc>"
        "</w:tr>",
    ]
    for tid_txt, has_before, has_after, after_txt, cdate_txt in photo_rows:
        b_cell = f"<w:r>{img_xml}</w:r>" if has_before else ""
        a_cell = (f"<w:r><w:t>{after_txt}</w:t></w:r>" if after_txt else "") + (
            f"<w:r>{img_xml}</w:r>" if has_after else ""
        )
        photo_trs.append(
            f"<w:tr>"
            f"<w:tc><w:p><w:r><w:t>{tid_txt}</w:t></w:r></w:p></w:tc>"
            f"<w:tc><w:p>{b_cell}</w:p></w:tc>"
            f"<w:tc><w:p>{a_cell}</w:p></w:tc>"
            f"<w:tc><w:p><w:r><w:t>{cdate_txt}</w:t></w:r></w:p></w:tc>"
            f"</w:tr>"
        )

    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        "<w:body>"
        f"<w:tbl>{''.join(sum_trs)}</w:tbl>"
        f"<w:tbl>{''.join(photo_trs)}</w:tbl>"
        "</w:body></w:document>"
    )
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("word/document.xml", doc_xml.encode("utf-8"))


def test_referral_docx_after_photo_inspection(tmp_path: Path):
    from referral_verifier import inspect_referral_docx

    docx_path = tmp_path / "TSC_Form 03_multi.docx"
    _make_synthetic_referral_docx(
        docx_path,
        summary_rows=[
            ("LAO-T0105", "12/11/2026"),
            ("LAO-T0106", "18/11/2026"),  # Date in summary table, but NO After photo!
            ("LAO-T0107", ""),
        ],
        photo_rows=[
            ("LAO-T0105", True, True, "12/11/202612/11/2026", "12/11/2026"),
            ("LAO-T0106", True, False, "", ""),
            ("LAO-T0107", True, False, "", ""),
            ("", False, True, "15/11/202615/11/2026", ""),  # Vertically merged continuation row
        ],
    )

    found = inspect_referral_docx(docx_path)
    assert "LAO-T0105" in found
    assert found["LAO-T0105"]["has_after_photo"] is True
    assert found["LAO-T0105"]["completion_date"] == "2026-11-12"
    # LAO-T0106 has no After photo -> must NOT be marked completed
    assert "LAO-T0106" not in found
    # LAO-T0107 got After photo on merged continuation row with glued date text
    assert "LAO-T0107" in found
    assert found["LAO-T0107"]["completion_date"] == "2026-11-15"


def test_referral_word_fallback_cache_backfill_and_photo_priority(tmp_path: Path):
    import openpyxl

    # 1. Create Referral SummaryTable Excel with both KSxxxx (new contract) & numeric (old contract) items
    ref_xlsx = tmp_path / "Referral SummaryTable_KE & KWS 20261203.xlsx"
    wb_ref = openpyxl.Workbook()
    ws = wb_ref.active
    ws.title = "總"
    ws.append(
        [
            "Item",
            "Date of Referral",
            "Estate",
            "Case No.",
            "Tree No.",
            "Recommendation",
            "Actual Completion Date",
            "Submitted Completion Report Form 03",
        ]
    )
    # KS0002: Excel NOT updated yet, but Word has After photo (completed 12/11/2026)
    ws.append(["KS0002", date(2026, 10, 5), "Kai Yip Estate", "KY-2026-011", "KY-T0004", "Tree pruning", "", ""])
    # 3304 (old contract numeric item): Excel NOT updated, Word in nested Finished Report has After photo (01/11/2026)
    ws.append([3304, date(2026, 9, 20), "Kai Yip Estate", "KY-2026-005", "KY-T0005", "Tree pruning", "", ""])
    # KS0010: Excel NOT updated, Word has NO After photo -> still active Referral
    ws.append(["KS0010", date(2026, 10, 20), "Kai Yip Estate", "KY-2026-099", "KY-T0010", "Tree pruning", "", ""])
    # KS0001: Excel ALREADY has Actual Completion Date 20/10/2026 -> ignored via Excel layer
    ws.append(["KS0001", date(2026, 10, 1), "Kai Yip Estate", "KY-2026-001", "KY-T0001", "Tree pruning", date(2026, 10, 20), ""])
    # KS0003: Word has After photo, but photo folder explicitly marks KS0099 -> stays Referral
    ws.append(["KS0003", date(2026, 10, 2), "Kai Yip Estate", "KY-2026-003", "KY-T0003", "Tree pruning", "", ""])

    ws_est = wb_ref.create_sheet("KE, KWS 分佈")
    ws_est.append(["#", "Estate", "中文名", "Prefix"])
    ws_est.append([1, "Kai Yip Estate", "啟業邨", "KY"])
    wb_ref.save(ref_xlsx)

    # 2. Create Attendance Excel with two dates: 2026-12-10 (later) and 2026-11-12 (exact KS0002 completion date)
    att_xlsx = tmp_path / "ALL attendance GA.xlsx"
    wb_att = openpyxl.Workbook()
    ws_dec = wb_att.active
    ws_dec.title = "12-2026GA"
    ws_dec.append([date(2026, 12, 10), "Kai Yip Estate", "KY-T0004 修", "KY-T0005 修", "KY-T0010 修", "KY-T0001 修", "KY-T0003 修"])
    ws_nov = wb_att.create_sheet("11-2026GA")
    ws_nov.append([date(2026, 11, 12), "Kai Yip Estate", "KY-T0004 修", "KY-T0005 修"])
    wb_att.save(att_xlsx)

    # 3. Create two #Referral List roots matching the user's real NAS layout
    root_new = tmp_path / "Housing KS20260025_KE & KWS" / "#Referral List"
    root_old = tmp_path / "KE & KW(KS20230018)" / "#Referral List"

    doc_ks0002 = root_new / "KS0002 - Kai Yip Estate (KY-2026-011)" / "TSC_Form 03_KY-2026-011.docx"
    _make_synthetic_referral_docx(
        doc_ks0002,
        summary_rows=[("KY-T0004", "12/11/2026")],
        photo_rows=[("KY-T0004", True, True, "12/11/2026", "12/11/2026")],
    )
    doc_3304 = root_old / "3304 - Kai Yip Estate (KY-2026-005)" / "Finished Report" / "TSC_Form 03.docx"
    _make_synthetic_referral_docx(
        doc_3304,
        summary_rows=[("KY-T0005", "01/11/2026")],
        photo_rows=[("KY-T0005", True, True, "01/11/2026", "01/11/2026")],
    )
    doc_ks0010 = root_new / "KS0010 - Kai Yip Estate (KY-2026-099)" / "TSC_Form 03.docx"
    _make_synthetic_referral_docx(
        doc_ks0010,
        summary_rows=[("KY-T0010", "")],
        photo_rows=[("KY-T0010", True, False, "", "")],
    )
    doc_ks0003 = root_new / "KS0003 - Kai Yip Estate (KY-2026-003)" / "TSC_Form 03.docx"
    _make_synthetic_referral_docx(
        doc_ks0003,
        summary_rows=[("KY-T0003", "05/11/2026")],
        photo_rows=[("KY-T0003", True, True, "05/11/2026", "05/11/2026")],
    )

    # 4. Photo folder marking KY-T0003 explicitly with KS0099 on 2026-12-10
    photo_root = tmp_path / "photos"
    (photo_root / "2026-12月" / "20261210" / "啟業邨" / "KY-T0003 修 KS0099").mkdir(parents=True)

    app = create_app(data_dir=tmp_path / "app_data", portal_secret="")
    client = app.test_client()
    r = client.post(
        "/api/settings",
        json={
            "attendance_path": str(att_xlsx),
            "referral_path": str(ref_xlsx),
            "referral_case_roots": f"{root_new}\n{root_old}",
            "photo_root": str(photo_root),
        },
    )
    assert r.status_code == 200

    # Inspect 2026-12-10 (first run: discovers via Word & persists to cache)
    r = client.get("/api/inspect?date=2026-12-10")
    assert r.status_code == 200
    body = r.get_json()
    rv = body["referral_verification"]
    assert rv["word_roots_ok"] == 2
    assert rv["ignored_via_excel"] == 1
    assert rv["ignored_via_word"] == 3  # KS0002, 3304, KS0003 (photo_ks still overrides KS0003 category)
    assert rv["newly_recorded"] == 3

    trees = {t["tree_id"]: t for t in body["estates"][0]["trees"]}
    assert trees["KY-T0004"]["category"] == "routine" and trees["KY-T0004"]["selected"] is True
    assert trees["KY-T0005"]["category"] == "routine" and trees["KY-T0005"]["selected"] is True
    assert trees["KY-T0001"]["category"] == "routine" and trees["KY-T0001"]["selected"] is True
    assert trees["KY-T0010"]["category"] == "referral" and trees["KY-T0010"]["selected"] is False
    assert trees["KY-T0003"]["category"] == "referral" and "KS0099" in trees["KY-T0003"]["reason"]

    # Backfill safety: inspect 2026-11-12 (exact completion date of KS0002)
    r_back = client.get("/api/inspect?date=2026-11-12")
    assert r_back.status_code == 200
    back_trees = {t["tree_id"]: t for t in r_back.get_json()["estates"][0]["trees"]}
    # KY-T0004 was completed ON 2026-11-12 -> MUST stay Referral to prevent double-reporting!
    assert back_trees["KY-T0004"]["category"] == "referral"
    # KY-T0005 was completed earlier on 2026-11-01 -> safely ignored on 2026-11-12
    assert back_trees["KY-T0005"]["category"] == "routine"

    # Cache persistence: delete doc_ks0002 on disk -> 2026-12-10 still ignores KS0002 via cache!
    doc_ks0002.unlink()
    r_cached = client.get("/api/inspect?date=2026-12-10")
    assert r_cached.status_code == 200
    body2 = r_cached.get_json()
    assert body2["referral_verification"]["ignored_via_cache"] >= 2
    trees2 = {t["tree_id"]: t for t in body2["estates"][0]["trees"]}
    assert trees2["KY-T0004"]["category"] == "routine"


def test_completed_referrals_role_permissions_and_backup_restore_with_waitress(tmp_path: Path):
    import http.client
    import json
    import threading
    import waitress

    secret = "ref-backup-portal-secret"
    app = create_app(
        data_dir=tmp_path / "rbac_data",
        portal_secret=secret,
        portal_internal_url="http://127.0.0.1:1",
    )
    store = app.extensions["completed_referral_store"]
    store.record_many(
        [
            {
                "key": "KS0002|KY-T0004",
                "item_no": "KS0002",
                "case_no": "KY-2026-011",
                "estate": "Kai Yip Estate",
                "tree_id": "KY-T0004",
                "completion_date": "2026-11-12",
                "doc_name": "TSC_Form 03_KY-2026-011.docx",
            },
            {
                "key": "3304|LAO-T0105",
                "item_no": "3304",
                "case_no": "LAO-2026-020",
                "estate": "Lai On Estate",
                "tree_id": "LAO-T0105",
                "completion_date": "2026-11-01",
                "doc_name": "TSC_Form 03.docx",
            },
        ]
    )

    srv = waitress.create_server(
        app,
        host="127.0.0.1",
        port=0,
        threads=4,
        clear_untrusted_proxy_headers=False,
    )
    port = srv.effective_port
    t = threading.Thread(target=srv.run, daemon=True)
    t.start()

    def _req(method: str, path: str, *, role: str, user: str, body: dict | None = None):
        conn = http.client.HTTPConnection("127.0.0.1", port, timeout=5)
        headers = {
            "Host": f"127.0.0.1:{port}",
            "X-Portal-Secret": secret,
            "X-Portal-User": user,
            "X-Portal-Role": role,
            "X-Portal-Host": "192.168.1.53:80",
            "X-Portal-Client-IP": "192.168.1.99",
            "X-Forwarded-Host": "192.168.1.53:80",
            "X-Requested-With": "fetch",
        }
        payload_bytes = None
        if method in ("POST", "DELETE", "PUT", "PATCH"):
            headers["Origin"] = "http://192.168.1.53"
        if body is not None:
            headers["Content-Type"] = "application/json"
            payload_bytes = json.dumps(body).encode("utf-8")
        conn.request(method, path, body=payload_bytes, headers=headers)
        resp = conn.getresponse()
        raw = resp.read()
        status = resp.status
        conn.close()
        return status, raw

    try:
        # 1. Ordinary staff ('user') can VIEW the list, but CANNOT delete/clear/backup/export/import
        st, raw = _req("GET", "/api/completed-referrals?q=KY-T0004", role="user", user="staff1")
        assert st == 200
        j = json.loads(raw)
        assert j["total"] == 2
        assert len(j["entries"]) == 1
        assert j["backups"] == []

        for m, p, b in [
            ("DELETE", "/api/completed-referrals/KS0002%7CKY-T0004", None),
            ("POST", "/api/completed-referrals/clear", {}),
            ("GET", "/api/completed-referrals/export", None),
            ("POST", "/api/completed-referrals/import", {"mode": "merge", "entries": {}}),
            ("GET", "/api/completed-referrals/backups", None),
            ("POST", "/api/completed-referrals/backups", {"reason": "manual"}),
        ]:
            st_u, _ = _req(m, p, role="user", user="staff1", body=b)
            assert st_u == 403, f"Expected 403 for user on {m} {p}, got {st_u}"

        # 2. Admin creates a manual backup and exports JSON
        st, raw = _req("POST", "/api/completed-referrals/backups", role="admin", user="boss", body={"reason": "manual"})
        assert st == 200
        manual_bak = json.loads(raw)["backup"]["filename"]

        st, exported_raw = _req("GET", "/api/completed-referrals/export", role="admin", user="boss")
        assert st == 200
        exported_json = json.loads(exported_raw)
        assert exported_json["count"] == 2

        # 3. Admin deletes one item -> auto-backup created, count drops to 1
        st, raw = _req("DELETE", "/api/completed-referrals/KS0002%7CKY-T0004", role="admin", user="boss")
        assert st == 200
        del_res = json.loads(raw)
        assert del_res["total"] == 1
        assert del_res["auto_backup"].startswith("completed_referrals_auto_")

        # 4. Admin clears all -> auto-backup created, count drops to 0
        st, raw = _req("POST", "/api/completed-referrals/clear", role="admin", user="boss", body={})
        assert st == 200
        assert json.loads(raw)["total"] == 0

        # 5. Admin restores from server backup -> both items recovered!
        st, raw = _req(
            "POST",
            f"/api/completed-referrals/backups/{manual_bak}/restore",
            role="admin",
            user="boss",
            body={"mode": "replace"},
        )
        assert st == 200
        assert json.loads(raw)["total_count"] == 2

        # 6. Admin clears again, then imports previously exported JSON -> recovered!
        st, _ = _req("POST", "/api/completed-referrals/clear", role="admin", user="boss", body={})
        assert st == 200
        st, raw = _req(
            "POST",
            "/api/completed-referrals/import",
            role="admin",
            user="boss",
            body={"mode": "merge", "data": exported_json},
        )
        assert st == 200
        assert json.loads(raw)["total_count"] == 2

        # 7. Path traversal rejected cleanly
        st, _ = _req("GET", "/api/completed-referrals/backups/..%2Fsettings.json/download", role="admin", user="boss")
        assert st == 404
    finally:
        srv.close()


def test_fuzzy_estate_folder_matching_and_tram_excel_priority(tmp_path: Path):
    import openpyxl
    from data_sources import find_tram_estate_dir, load_tram_tree_data

    # Mirror real NAS hierarchy: <root>/TRAM 2024-2025/KWS/Lei Cheong Uk Estate/04. Tree Inventory Record/
    root = tmp_path / "KE_KW"
    lcu_dir = root / "TRAM 2024-2025" / "KWS" / "Lei Cheong Uk Estate"
    checklist_dir = lcu_dir / "01. Checklist"
    inv_dir = lcu_dir / "04. Tree Inventory Record"
    checklist_dir.mkdir(parents=True)
    inv_dir.mkdir(parents=True)

    # Unrelated checklist workbook in 01. Checklist must NOT shadow 04. Tree Inventory Record
    wb_bad = openpyxl.Workbook()
    wb_bad.active.append(["Item", "Status"])
    wb_bad.active.append(["Check 1", "OK"])
    wb_bad.save(checklist_dir / "checklist.xlsx")

    wb_good = openpyxl.Workbook()
    ws = wb_good.active
    ws.append(["Tree No", "Tree Species", "Aggregated DBH (mm)", "Height (m)", "Crown Spread (m)"])
    ws.append(["LCU-T0002", "Ficus microcarpa", 320, 9.5, 6])
    wb_good.save(inv_dir / "LCU_Tree_Inventory_20250101.xlsx")

    # Finds Lei Cheong Uk Estate from estates.csv name 'Lei Cheng UK Estate' (depth 3 under root)
    found = find_tram_estate_dir(root, "LCU", estate_english="Lei Cheng UK Estate", estate_chinese="李鄭屋邨")
    assert found == lcu_dir

    # Loads real tree data from 04. Tree Inventory Record despite 01. Checklist/checklist.xlsx
    trees = load_tram_tree_data(found)
    assert "LCU-T0002" in trees
    assert trees["LCU-T0002"]["dbh"] == "320"

    # Collision guards: similar distinct estates MUST NOT false-match
    (root / "TRAM 2024-2025" / "KWS" / "Hoi Ying Estate").mkdir(parents=True)
    (root / "TRAM 2024-2025" / "KWS" / "Shin Ming Estate").mkdir(parents=True)
    (root / "TRAM 2024-2025" / "KWS" / "Lok Wah South Estate").mkdir(parents=True)
    (root / "TRAM 2024-2025" / "KWS" / "Sau Mau Ping South Estate").mkdir(parents=True)

    assert find_tram_estate_dir(root, "CHY", estate_english="Choi Ying Estate", estate_chinese="彩盈邨") is None
    assert find_tram_estate_dir(root, "KNM", estate_english="Kin Ming Estate", estate_chinese="健明邨") is None
    assert find_tram_estate_dir(root, "LWN", estate_english="Lok Wah North Estate", estate_chinese="樂華北邨") is None
    assert find_tram_estate_dir(root, "SMP", estate_english="Sau Mau Ping Estate", estate_chinese="秀茂坪邨") is None
    assert (
        find_tram_estate_dir(root, "SMPS", estate_english="Sau Mau Ping (South) Estate", estate_chinese="秀茂坪南邨")
        == root / "TRAM 2024-2025" / "KWS" / "Sau Mau Ping South Estate"
    )


def test_rapidocr_token_recovery_keyplan_dedup_and_so_uk_nonchaining_clustering():
    import pymupdf
    import pdf_plan

    # 1. RapidOCR primary status when installed
    if pdf_plan._is_rapidocr_available():
        st = pdf_plan.get_ocr_status()
        assert st["available"] is True
        assert st["engine"] == "rapidocr"
        assert "RapidOCR" in str(st["reason"])

    # 2. OCR token recovery for missing hyphens and leader-line stubs
    assert pdf_plan._normalize_ocr_tree_token("HAHQT034") == "HAHQ-T034"
    assert pdf_plan._normalize_ocr_tree_token("C-CO-T0025") == "CO-T0025"
    assert pdf_plan._normalize_ocr_tree_token("HAHQ-T031-") == "HAHQ-T031"
    assert pdf_plan._normalize_ocr_tree_token("TQ144") == "T0144"
    assert pdf_plan._normalize_ocr_tree_token("HPMGT0007") == "HPMG-T0007"
    assert pdf_plan._extract_prefix("C-CO-T0025") == "CO"

    # 3. Key-Plan duplicate rejection: prefer larger main-map rect over tiny Key Plan inset
    tiny_inset = pymupdf.Rect(980, 60, 987, 66)  # 7x6 pt inset
    main_map = pymupdf.Rect(300, 400, 323, 410)  # 23x10 pt main map
    matched = pdf_plan._match_tree_in_labels(
        "CSWE-T0041",
        [("T0041", tiny_inset), ("T0041", main_map)],
    )
    assert matched == main_map

    # 4. Diameter-bounded clustering prevents So Uk Estate chaining across full page width
    page_rect = pymupdf.Rect(0, 0, 1191, 842)
    # 13 trees spanning x=180..1030 (with intermediate trees that used to trigger BFS chaining!)
    # and tiny 3.8pt tall labels typical of 1,200-tree mega estates
    so_uk_items = [
        ("SOK-T0672", pymupdf.Rect(180, 420, 194, 423.8)),
        ("SOK-T1201", pymupdf.Rect(520, 410, 534, 413.8)),
        ("SOK-T1202", pymupdf.Rect(525, 420, 539, 423.8)),
        ("SOK-T1247", pymupdf.Rect(545, 360, 559, 363.8)),
        ("SOK-T0794", pymupdf.Rect(585, 370, 599, 373.8)),
        ("SOK-T1246", pymupdf.Rect(610, 390, 624, 393.8)),
        ("SOK-T1245", pymupdf.Rect(620, 380, 634, 383.8)),
        ("SOK-T1013", pymupdf.Rect(730, 340, 744, 343.8)),
        ("SOK-T1011", pymupdf.Rect(750, 330, 764, 333.8)),
        ("SOK-T1004", pymupdf.Rect(790, 320, 804, 323.8)),
        ("SOK-T1003", pymupdf.Rect(780, 310, 794, 313.8)),
        ("SOK-T0171", pymupdf.Rect(980, 340, 994, 343.8)),
        ("SOK-T0169", pymupdf.Rect(995, 360, 1009, 363.8)),
    ]
    clusters = pdf_plan._cluster_points(so_uk_items, page_rect)
    # Must split into >= 3 readable zoomed-in zones (NOT 1 giant estate-wide crop!)
    assert len(clusters) >= 3
    assert sum(len(c) for c in clusters) == 13
    for cl in clusters:
        crop = pdf_plan._compute_crop_rect(cl, page_rect)
        # Each crop must stay zoomed in enough that 3.8pt labels render >= 18px tall at 2200px width
        px_label_h = 3.8 * (2200.0 / crop.width)
        assert px_label_h >= 16.0, f"Crop too wide ({crop.width:.1f}pt): label only {px_label_h:.1f}px tall"


def test_sparse_shx_annotations_still_trigger_ocr(tmp_path: Path, monkeypatch):
    """Reproduce Sheung Tak Estate bug: 3-4 non-matching SHX annotations must NOT block OCR fallback."""
    import pymupdf
    import pdf_plan

    pdf_file = tmp_path / "STA_Tree Survey Plan 01.pdf"
    doc = pymupdf.open()
    page = doc.new_page(width=1191, height=842)
    # 4 stray SHX annotations (e.g. legend/partial edits) that do NOT cover requested STA-T0004 / STA-T0006
    for idx, tag in enumerate(("T01", "A10", "STA-T9991", "STA-T9992")):
        annot = page.add_text_annot((100 + idx * 30, 100), tag)
        annot.update()
    doc.save(pdf_file)
    doc.close()

    ocr_called = {"count": 0}

    def fake_ocr(_pdf_path, _page, _pno, **_kw):
        ocr_called["count"] += 1
        return [
            ("STA-T0004", pymupdf.Rect(300, 300, 324, 310)),
            ("STA-T0006", pymupdf.Rect(340, 310, 364, 320)),
        ]

    monkeypatch.setattr(pdf_plan, "_extract_page_labels_ocr", fake_ocr)
    res = pdf_plan.extract_location_plans([pdf_file], ["STA-T0004", "STA-T0006"])
    assert ocr_called["count"] == 1
    assert set(res.matched_trees) == {"STA-T0004", "STA-T0006"}
    assert res.missing_trees == []
    assert len(res.crops) == 1


def test_two_phase_ocr_early_stop_overview_order_and_prefix_abbrev(tmp_path: Path, monkeypatch):
    """Verify TSP00 scans LAST, OCR stops as soon as all trees are found, and KM/KNM & T-0201 variants match."""
    import pymupdf
    import pdf_plan

    # Token normalization & 2-vs-3 char prefix compatibility (Kin Ming Estate KNM vs KM / KME / T-0201)
    assert pdf_plan._normalize_ocr_tree_token("KNM-T-0201") == "KNM-T0201"
    assert pdf_plan._normalize_ocr_tree_token("T-0202") == "T0202"
    assert pdf_plan._prefixes_compatible("KNM", "KM", allow_fuzzy=False) is True
    assert pdf_plan._prefixes_compatible("KNM", "KME", allow_fuzzy=False) is True
    assert pdf_plan._prefixes_compatible("KNM", "KT", allow_fuzzy=False) is False

    # Create 3 sheets: KNM_TSP00.pdf (overview), KNM_TSP01.pdf (detail 1), KNM_TSP02.pdf (detail 2)
    tsp00 = tmp_path / "KNM_TSP00.pdf"
    tsp01 = tmp_path / "KNM_TSP01.pdf"
    tsp02 = tmp_path / "KNM_TSP02.pdf"
    for p in (tsp00, tsp01, tsp02):
        d = pymupdf.open()
        d.new_page(width=1191, height=842)
        d.save(p)
        d.close()

    ocr_order: list[str] = []
    progress_msgs: list[str] = []

    def fake_ocr(pdf_path: Path, _page, _pno, *, tile_progress_cb=None, **_kw):
        ocr_order.append(pdf_path.name)
        if tile_progress_cb is not None:
            tile_progress_cb(1, 12)
        if pdf_path.name == "KNM_TSP01.pdf":
            # Return abbreviated KM-T0201 and prefixless T0202 — covers ALL requested trees!
            return [
                ("KM-T0201", pymupdf.Rect(240, 260, 270, 270)),
                ("T0202", pymupdf.Rect(300, 280, 325, 290)),
            ]
        return [("KNM-T0999", pymupdf.Rect(500, 500, 530, 510))]

    monkeypatch.setattr(pdf_plan, "_extract_page_labels_ocr", fake_ocr)

    # Pass tsp00 FIRST in input list to verify _pdf_priority pushes TSP00 behind TSP01 & TSP02
    res = pdf_plan.extract_location_plans(
        [tsp00, tsp01, tsp02],
        ["KNM-T0201", "KNM-T0202"],
        progress_cb=progress_msgs.append,
    )

    # Because KNM_TSP01 found both target trees, neither KNM_TSP02 nor KNM_TSP00 should run OCR!
    assert ocr_order == ["KNM_TSP01.pdf"]
    assert set(res.matched_trees) == {"KNM-T0201", "KNM-T0202"}
    assert res.missing_trees == []
    assert any("區塊 1/12" in m for m in progress_msgs)
    assert any("KNM_TSP02.pdf" in d and "已集齊樹號略過OCR" in d for d in res.diagnostics)
    assert any("KNM_TSP00.pdf" in d and "已集齊樹號略過OCR" in d for d in res.diagnostics)

    # Also verify Phase 1 SHX across Sheet 2 prevents ANY OCR on Sheet 1 when Sheet 2 has native SHX hits
    d2 = pymupdf.open()
    p2 = d2.new_page(width=1191, height=842)
    for idx, tag in enumerate(("KNM-T0201", "KNM-T0202")):
        a = p2.add_text_annot((200 + idx * 50, 300), tag)
        a.update()
    d2.save(tsp02)
    d2.close()

    ocr_order.clear()
    res2 = pdf_plan.extract_location_plans([tsp00, tsp01, tsp02], ["KNM-T0201", "KNM-T0202"])
    assert ocr_order == []  # Zero OCR calls needed!
    assert set(res2.matched_trees) == {"KNM-T0201", "KNM-T0202"}


def test_regional_closeup_splitting_and_incremental_region_ocr_cache(tmp_path: Path, monkeypatch):
    """Verify distant trees split into multiple close-up regional crops and regional OCR stops mid-page & caches per-tile."""
    import pymupdf
    import pdf_plan

    page_rect = pymupdf.Rect(0, 0, 1191, 842)
    # 1. Realistic 9pt-padded SHX/OCR rects across 3 zones (previously merged Zone 1 + Zone 2 into a 49%-wide map!)
    co_like_items = [
        ("CO-T0240", pymupdf.Rect(351, 259, 373, 268)),
        ("CO-T0247", pymupdf.Rect(423, 260, 445, 269)),
        ("CO-T0006", pymupdf.Rect(497, 181, 519, 190)),
        ("CO-T0021", pymupdf.Rect(714, 372, 736, 381)),  # ~290pt away -> MUST split into its own close-up!
        ("CO-T0241", pymupdf.Rect(1072, 191, 1094, 200)),
        ("CO-T0234", pymupdf.Rect(1077, 206, 1099, 215)),
    ]
    clusters = pdf_plan._cluster_points(co_like_items, page_rect)
    assert len(clusters) >= 3
    for cl in clusters:
        crop = pdf_plan._compute_crop_rect(cl, page_rect)
        # Every regional crop must cover <= 22% of page width so Tree IDs stay large & sharp in Word
        assert crop.width <= page_rect.width * 0.22, f"Regional crop too wide: {crop.width:.1f}pt"

    # Also verify 2 isolated trees 220pt apart (even within 200pt x-span diagonally) split instead of bridging empty blocks
    pair_apart = [
        ("STA-T0004", pymupdf.Rect(200, 200, 222, 209)),
        ("STA-T0048", pymupdf.Rect(365, 345, 387, 354)),  # hypot(165, 145) = 220pt > max_gap_dist
    ]
    assert len(pdf_plan._cluster_points(pair_apart, page_rect)) == 2

    # 2. Verify main-map-first tile ordering puts center (1, 1) first and bottom-right title block (2, 3) last
    order_4x3 = pdf_plan._ordered_tile_coords(3, 4)
    assert order_4x3[0] == (1, 1)
    assert order_4x3[-1] == (2, 3)

    # 3. Verify mid-page regional early stop + incremental per-region cache resumption
    pdf_plan.set_ocr_cache_dir(tmp_path / "ocr_cache")
    try:
        map_pdf = tmp_path / "STA_Plan_01.pdf"
        doc = pymupdf.open()
        pg = doc.new_page(width=1191, height=842)
        # Draw dark strokes in center region (1, 1) and upper-left region (0, 0) so blank-tile skip doesn't skip them
        pg.draw_rect(pymupdf.Rect(450, 380, 480, 400), color=(0, 0, 0), fill=(0, 0, 0))
        pg.draw_rect(pymupdf.Rect(80, 80, 110, 100), color=(0, 0, 0), fill=(0, 0, 0))
        doc.save(map_pdf)
        doc.close()

        invoked_count = {"n": 0}

        def fake_invoke(_engine, arr):
            invoked_count["n"] += 1
            # First non-blank region visited is center (1, 1); second is upper-left (0, 0)
            if invoked_count["n"] == 1:
                return [([[100, 100], [195, 100], [195, 138], [100, 138]], "STA-T0004", 0.96)]
            return [([[60, 60], [155, 60], [155, 98], [60, 98]], "STA-T0099", 0.95)]

        monkeypatch.setattr(pdf_plan, "_is_rapidocr_available", lambda: True)
        monkeypatch.setattr(pdf_plan, "_get_rapidocr", lambda: object())
        monkeypatch.setattr(pdf_plan, "_invoke_rapidocr", fake_invoke)

        # Query 1: STA-T0004 lies in center region (1, 1) -> stops after 1 neural call!
        r1 = pdf_plan.extract_location_plans([map_pdf], ["STA-T0004"])
        assert r1.matched_trees == ["STA-T0004"]
        assert invoked_count["n"] == 1

        # Query 2: Repeat STA-T0004 -> served from partial region cache with 0 neural calls!
        r2 = pdf_plan.extract_location_plans([map_pdf], ["STA-T0004"])
        assert r2.matched_trees == ["STA-T0004"]
        assert invoked_count["n"] == 1

        # Query 3: Query STA-T0099 in upper-left region (0, 0) -> skips cached (1, 1) and scans only remaining non-blank region!
        r3 = pdf_plan.extract_location_plans([map_pdf], ["STA-T0099"])
        assert r3.matched_trees == ["STA-T0099"]
        assert invoked_count["n"] == 2
    finally:
        pdf_plan.set_ocr_cache_dir(None)


def test_wall_line_occluded_and_split_tree_id_recovery_and_behind_label_arrows():
    """Verify Sheung Tak STA-0006 / STA-T01+195 wall-line recovery and behind-Tree-ID non-occluding arrows."""
    import pymupdf
    import docx_builder
    import pdf_plan

    # 1. Wall-line occluded 'T' & separator recovery
    assert pdf_plan._normalize_ocr_tree_token("STA-0006") == "STA-T0006"
    assert pdf_plan._normalize_ocr_tree_token("STA|0006") == "STA-T0006"
    assert pdf_plan._normalize_ocr_tree_token("STA 0006") == "STA-T0006"
    assert pdf_plan._normalize_ocr_tree_token("STA0006") == "STA-T0006"
    assert pdf_plan._normalize_ocr_tree_token("STA-70006") == "STA-T0006"
    assert pdf_plan._normalize_ocr_tree_token("KNM-0201") == "KNM-T0201"

    # 2. Split horizontal fragments across road/wall lines (from real Sheung Tak screenshot)
    raw_res = [
        ([[190, 89], [270, 89], [270, 115], [190, 115]], "STA-0006", 0.999),
        ([[40, 103], [95, 103], [95, 126], [40, 126]], "STA-T01", 0.903),
        ([[87, 105], [115, 105], [115, 124], [87, 124]], "195", 0.997),
        ([[48, 149], [142, 149], [142, 177], [48, 177]], "STA-T0002", 0.978),
        ([[204, 136], [303, 136], [303, 175], [204, 175]], "STA-T0004", 0.988),
    ]
    recovered = pdf_plan._extract_region_labels_from_rapidocr(
        raw_res, pymupdf.Rect(0, 0, 680, 360), 1.0
    )
    tokens = {t for t, _ in recovered}
    assert "STA-T0006" in tokens
    assert "STA-T0195" in tokens
    # Truncated left fragment 'STA-T01' must be suppressed, and neighboring STA-T0002 + STA-T0004 must NOT glue together
    assert "STA-T01" not in tokens
    assert not any("T0002" in t and "T0004" in t for t in tokens)

    # 3. Behind-label ('放在 Tree ID 的後面') arrow placement never overlaps the Tree ID box
    img_cx, img_cy = 6120765, 3400000
    box_t0004 = (2000000, 1300000, 2850000, 1540000)
    box_t0003_below = (2050000, 1720000, 2900000, 1960000)
    obstacles = [box_t0004, box_t0003_below]

    px, py, cx, cy, fh, fv = docx_builder._choose_arrow_placement(box_t0004, img_cx, img_cy, obstacles)
    # Default placement: horizontally right behind box_t0004 (px >= bx1 + TIP_GAP_EMU), pointing left (flipH='1')
    assert px >= box_t0004[2] + docx_builder.TIP_GAP_EMU
    assert fh == "1"
    assert docx_builder._rect_overlap_area((px, py, px + cx, py + cy), box_t0004) == 0
    assert docx_builder._rect_overlap_area((px, py, px + cx, py + cy), box_t0003_below) == 0

    # When another target Tree ID sits immediately to the right of box_t0004, arrow moves to the left ('->') without overlapping either!
    box_right_neighbor = (2900000, 1300000, 3700000, 1540000)
    px2, py2, cx2, cy2, fh2, _fv2 = docx_builder._choose_arrow_placement(
        box_t0004, img_cx, img_cy, [box_t0004, box_right_neighbor]
    )
    assert px2 + cx2 <= box_t0004[0] - docx_builder.TIP_GAP_EMU
    assert fh2 == "0"
    assert docx_builder._rect_overlap_area((px2, py2, px2 + cx2, py2 + cy2), box_t0004) == 0
    assert docx_builder._rect_overlap_area((px2, py2, px2 + cx2, py2 + cy2), box_right_neighbor) == 0


def test_knm_outlier_split_and_smg_closest_pair_regrouping_and_a1_zoom():
    """Verify KNM-T0237 splits from tight KNM-T0201..T0204, SMG-T0016/T0017/T0178 stay together, and A1 maps zoom tightly."""
    import pymupdf
    import pdf_plan

    a1_page = pymupdf.Rect(0, 0, 2384, 1684)

    # 1. KNM scenario: T0201..T0204 tightly grouped (~18pt apart) + T0237 ~85pt away -> MUST split into 2 zoomed-in maps!
    knm_items = [
        ("KNM-T0201", pymupdf.Rect(600, 700, 622, 709)),
        ("KNM-T0202", pymupdf.Rect(618, 704, 640, 713)),
        ("KNM-T0203", pymupdf.Rect(635, 708, 657, 717)),
        ("KNM-T0204", pymupdf.Rect(652, 705, 674, 714)),
        ("KNM-T0237", pymupdf.Rect(738, 725, 760, 734)),  # outlier ~88pt away from T0204
    ]
    knm_clusters = pdf_plan._cluster_points(knm_items, a1_page)
    assert len(knm_clusters) == 2
    cluster_sets = [{t for t, _ in cl} for cl in knm_clusters]
    assert {"KNM-T0201", "KNM-T0202", "KNM-T0203", "KNM-T0204"} in cluster_sets
    assert {"KNM-T0237"} in cluster_sets

    # Verify A1 crop zooms tightly around label height (~110-165pt wide, NOT 300pt+ A1 page-width floor!)
    for cl in knm_clusters:
        crop = pdf_plan._compute_crop_rect(cl, a1_page)
        assert crop.width <= 185.0, f"A1 crop not zoomed in enough: {crop.width:.1f}pt"

    # 2. SMG scenario: Group 1 on left (4 tight trees) + {SMG-T0017, SMG-T0178, SMG-T0016} on right.
    # Greedy leftmost seeding used to steal T0017 & T0178 into Group 1 and leave T0016 orphaned alone!
    # Closest-pair agglomerative clustering MUST keep {SMG-T0016, SMG-T0017, SMG-T0178} together in Map 2
    # while shrinking Map 1 tightly around Group 1!
    smg_items = [
        ("SMG-T0001", pymupdf.Rect(300, 500, 322, 509)),
        ("SMG-T0002", pymupdf.Rect(320, 504, 342, 513)),
        ("SMG-T0003", pymupdf.Rect(340, 500, 362, 509)),
        ("SMG-T0004", pymupdf.Rect(356, 506, 378, 515)),
        ("SMG-T0017", pymupdf.Rect(434, 510, 456, 519)),
        ("SMG-T0178", pymupdf.Rect(452, 514, 474, 523)),
        ("SMG-T0016", pymupdf.Rect(474, 511, 496, 520)),
    ]
    smg_clusters = pdf_plan._cluster_points(smg_items, a1_page)
    assert len(smg_clusters) == 2
    smg_sets = [{t for t, _ in cl} for cl in smg_clusters]
    assert {"SMG-T0001", "SMG-T0002", "SMG-T0003", "SMG-T0004"} in smg_sets
    assert {"SMG-T0016", "SMG-T0017", "SMG-T0178"} in smg_sets


def test_v23_compound_glued_ocr_faint_icon_and_phase2b_rescue(tmp_path: Path, monkeypatch):
    """Verify v2.3 recovery of glued multi-tree labels, faint/icon-attached labels, split vector words, and hybrid SHX + Phase 2B high-zoom rescue."""
    import pymupdf
    import pdf_plan

    # 1. Glued multi-tree & landmark-attached detections + tree crown icon prefix ('OPL-T0011', 'IOPL-T0011')
    raw_detections = [
        ([[100, 200], [260, 200], [260, 224], [100, 224]], "KYE-T0081KYE-T0109", 0.99),
        ([[300, 200], [470, 200], [470, 224], [300, 224]], "KYE-T0220 KYE-T0105", 0.98),
        ([[100, 300], [340, 300], [340, 324], [100, 324]], "LYM-T1549LYM-T1550LYM-T1551", 0.96),
        ([[500, 200], [720, 200], [720, 224], [500, 224]], "KYE-T0106Football Field", 0.99),
        ([[100, 400], [190, 400], [190, 424], [100, 424]], "IOPL-T0011", 0.78),
        ([[220, 400], [300, 400], [300, 424], [220, 424]], "PL→T0047", 0.91),
    ]
    extracted = pdf_plan._extract_region_labels_from_rapidocr(
        raw_detections, pymupdf.Rect(0, 0, 1000, 800), scale=1.0
    )
    tokens = {t for t, _ in extracted}
    for expected_tok in (
        "KYE-T0081",
        "KYE-T0109",
        "KYE-T0220",
        "KYE-T0105",
        "LYM-T1549",
        "LYM-T1550",
        "LYM-T1551",
        "KYE-T0106",
        "PL-T0011",
        "PL-T0047",
    ):
        assert expected_tok in tokens, f"Missing {expected_tok} in {sorted(tokens)}"

    # Verify proportional X slicing separated KYE-T0081 (left half) and KYE-T0109 (right half)
    r_0081 = pdf_plan._match_tree_in_labels("KYE-T0081", extracted, allow_fuzzy_prefix=True)
    r_0109 = pdf_plan._match_tree_in_labels("KYE-T0109", extracted, allow_fuzzy_prefix=True)
    assert r_0081 is not None and r_0109 is not None
    assert r_0081.x1 <= r_0109.x0 + 1.0

    # 2. Spatially split vector text across separate BT..ET blocks ('LYM' + '-' + 'T1549' & 'STA-' + 'T0006')
    vec_pdf = tmp_path / "LYM_Vector_Split.pdf"
    doc_v = pymupdf.open()
    pv = doc_v.new_page(width=842, height=595)
    pv.insert_text((120, 200), "LYM", fontsize=8)
    pv.insert_text((138, 200), "-", fontsize=8)
    pv.insert_text((143, 200), "T1549", fontsize=8)
    pv.insert_text((300, 200), "STA-", fontsize=8)
    pv.insert_text((321, 200), "T0006", fontsize=8)
    doc_v.save(vec_pdf)
    doc_v.close()

    doc_v2 = pymupdf.open(vec_pdf)
    try:
        v_labels = pdf_plan._collect_vector_word_labels(doc_v2[0])
        assert pdf_plan._match_tree_in_labels("LYM-T1549", v_labels) is not None
        assert pdf_plan._match_tree_in_labels("STA-T0006", v_labels) is not None
    finally:
        doc_v2.close()

    # 3. Hybrid partial-SHX page (25 SHX annotations that miss target LYM-T1549) must NOT prematurely block OCR,
    #    and must escalate from Phase 2A (high_zoom=False) to Phase 2B (high_zoom=True) when still unfound!
    hyb_pdf = tmp_path / "LYM_Hybrid_Plan.pdf"
    doc_h = pymupdf.open()
    ph = doc_h.new_page(width=1191, height=842)
    for idx in range(1, 26):
        annot = ph.add_text_annot((50 + idx * 20, 80), f"LYM-T{idx:04d}")
        annot.update()
    doc_h.save(hyb_pdf)
    doc_h.close()

    ocr_calls: list[bool] = []

    def fake_zoom_ocr(_pdf_path, _page, _pno, *, target_tree_ids=None, tile_progress_cb=None, high_zoom=False):
        ocr_calls.append(bool(high_zoom))
        if not high_zoom:
            # Phase 2A finds LYM-T0025 only; tiny LYM-T1549 still missing
            return [("LYM-T0025", pymupdf.Rect(550, 80, 580, 90))]
        # Phase 2B high-zoom rescue finds tiny LYM-T1549!
        return [
            ("LYM-T0025", pymupdf.Rect(550, 80, 580, 90)),
            ("LYM-T1549", pymupdf.Rect(780, 420, 812, 428)),
        ]

    monkeypatch.setattr(pdf_plan, "_is_rapidocr_available", lambda: True)
    monkeypatch.setattr(pdf_plan, "_extract_page_labels_ocr", fake_zoom_ocr)

    res = pdf_plan.extract_location_plans([hyb_pdf], ["LYM-T0005", "LYM-T1549"])
    assert ocr_calls == [False, True], f"Expected Phase 2A then Phase 2B high-zoom, got {ocr_calls}"
    assert set(res.matched_trees) == {"LYM-T0005", "LYM-T1549"}
    assert res.missing_trees == []


def test_v23_skip_non_tram_trees_and_multi_tram_dirs(tmp_path: Path, monkeypatch):
    """Verify multi-folder TRAM lookup and skipping missing_in_tram trees from Location Plan positioning/arrows."""
    import openpyxl
    import pymupdf
    from lxml import etree
    from data_sources import find_tram_estate_dirs, load_tram_tree_data_multi
    import pdf_plan
    from web_app import create_app

    # 1. Multi-folder TRAM lookup within a single tram_root (e.g. Phase 1 Excel + Phase 2 PDF)
    tram_root = tmp_path / "tram_2026"
    dir_p1 = tram_root / "01_Po Lam Estate (Excel)"
    dir_p2 = tram_root / "02_Po Lam Estate (Plans)"
    dir_p1.mkdir(parents=True)
    dir_p2.mkdir(parents=True)

    wb_tram = openpyxl.Workbook()
    ws_t = wb_tram.active
    ws_t.append(["Tree No.", "Tree Species", "Height (m)", "Crown Spread (m)", "Aggregated DBH (mm)"])
    for tid in ("PL-T0011", "PL-T0030", "PL-T0031", "PL-T0051"):
        ws_t.append([tid, "Bauhinia variegata", 8, 5, 210])
    wb_tram.save(dir_p1 / "PL_TRAM.xlsx")

    plan_pdf = dir_p2 / "PL_TSP01.pdf"
    doc = pymupdf.open()
    page = doc.new_page(width=842, height=595)
    for i, tid in enumerate(("PL-T0011", "PL-T0030", "PL-T0031", "PL-T0051")):
        annot = page.add_text_annot((150 + i * 35, 220), tid)
        annot.update()
    doc.save(plan_pdf)
    doc.close()

    dirs_found = find_tram_estate_dirs(str(tram_root), "Po Lam Estate", "PL", "寶林邨")
    assert len(dirs_found) == 2
    records = load_tram_tree_data_multi(dirs_found)
    assert set(records.keys()) == {"PL-T0011", "PL-T0030", "PL-T0031", "PL-T0051"}

    # Also setup Tsui Lam Estate with an empty/non-matching TRAM record set so all 4 TLM trees are missing_in_tram
    dir_tlm = tram_root / "Tsui Lam Estate"
    dir_tlm.mkdir(parents=True)
    wb_tlm = openpyxl.Workbook()
    ws_tlm = wb_tlm.active
    ws_tlm.append(["Tree No.", "Tree Species", "Height (m)", "Crown Spread (m)", "Aggregated DBH (mm)"])
    ws_tlm.append(["TLM-T0001", "Ficus microcarpa", 9, 6, 300])  # Only T0001 in TRAM; T0101..T0104 absent!
    wb_tlm.save(dir_tlm / "TLM_TRAM.xlsx")
    tlm_pdf = dir_tlm / "TLM_TSP01.pdf"
    doc_tlm = pymupdf.open()
    doc_tlm.new_page(width=842, height=595)
    doc_tlm.save(tlm_pdf)
    doc_tlm.close()

    att_xlsx = tmp_path / "ALL_attendance.xlsx"
    wb_att = openpyxl.Workbook()
    ws_a = wb_att.active
    ws_a.title = "12-2026GA"
    ws_a.append(
        [
            date(2026, 12, 10),
            "Po Lam Estate",
            "PL-T0011 修",
            "PL-T0030 修",
            "PL-T0031 修",
            "PL-T0051 修",
            "PL-T0053 修",  # NOT in TRAM -> must be in Summary Table, but skipped for PDF & arrows!
            "PL-T0054 修",  # NOT in TRAM -> must be in Summary Table, but skipped for PDF & arrows!
        ]
    )
    ws_a.append([date(2026, 12, 10), "Tsui Lam Estate", "TLM-T0101 修", "TLM-T0102 修"])
    wb_att.save(att_xlsx)

    ref_xlsx = tmp_path / "Referral.xlsx"
    wb_ref = openpyxl.Workbook()
    ws_r = wb_ref.active
    ws_r.title = "總"
    ws_r.append(["Item", "Date of Referral", "Estate", "Case No.", "Tree No.", "Recommendation", "Actual Completion Date"])
    wb_ref.save(ref_xlsx)

    ocr_spy = {"calls": 0}
    orig_ocr = pdf_plan._extract_page_labels_ocr

    def spy_ocr(*a, **kw):
        ocr_spy["calls"] += 1
        return orig_ocr(*a, **kw)

    monkeypatch.setattr(pdf_plan, "_extract_page_labels_ocr", spy_ocr)

    out_dir = tmp_path / "out"
    out_dir.mkdir()
    app = create_app(data_dir=tmp_path / "app_data", portal_secret="")
    client = app.test_client()
    assert (
        client.post(
            "/api/settings",
            json={
                "attendance_path": str(att_xlsx),
                "referral_path": str(ref_xlsx),
                "tram_root": str(tram_root),
                "output_dir": str(out_dir),
            },
        ).status_code
        == 200
    )

    r = client.post(
        "/api/generate",
        json={
            "date": "2026-12-10",
            "save_to_server": True,
            "estates": [
                {
                    "estate_english": "Po Lam Estate",
                    "estate_prefix": "PL",
                    "tree_ids": ["PL-T0011", "PL-T0030", "PL-T0031", "PL-T0051", "PL-T0053", "PL-T0054"],
                    "save_mode": "normal",
                },
                {
                    "estate_english": "Tsui Lam Estate",
                    "estate_prefix": "TLM",
                    "tree_ids": ["TLM-T0101", "TLM-T0102"],
                    "save_mode": "normal",
                },
            ],
        },
    )
    assert r.status_code == 200
    job_id = r.get_json()["job_id"]
    for _ in range(40):
        jr = client.get(f"/api/jobs/{job_id}").get_json()
        if jr["status"] in ("done", "error"):
            break
        time.sleep(0.1)
    assert jr["status"] == "done"

    pl_res = next(x for x in jr["results"] if x["estate_english"] == "Po Lam Estate")
    tlm_res = next(x for x in jr["results"] if x["estate_english"] == "Tsui Lam Estate")

    # Po Lam: 6 trees in report, 2 missing_in_tram skipped cleanly -> 0 missing_in_pdf false alarms, 4 red arrows!
    assert pl_res["tree_count"] == 6
    assert set(pl_res["missing_in_tram"]) == {"PL-T0053", "PL-T0054"}
    assert pl_res["missing_in_pdf"] == []
    with zipfile.ZipFile(out_dir / pl_res["filename"]) as zf:
        doc_xml = etree.fromstring(zf.read("word/document.xml"))
        tbls = doc_xml.xpath("//w:body/w:tbl", namespaces=NS)
        assert len(tbls[1].xpath("w:tr", namespaces=NS)) == 7  # 1 header + 6 trees
        assert len(tbls[2].xpath(".//wps:wsp", namespaces=NS)) == 4  # 4 arrows == 4 TRAM trees!

    # Tsui Lam: all 2 trees missing_in_tram -> 0 futile OCR calls, 0 missing_in_pdf warnings, 0 arrows!
    assert tlm_res["tree_count"] == 2
    assert set(tlm_res["missing_in_tram"]) == {"TLM-T0101", "TLM-T0102"}
    assert tlm_res["missing_in_pdf"] == []
    assert ocr_spy["calls"] == 0


def test_v24_photo_slash_and_cjk_variant_matching(tmp_path: Path):
    """Verify HRP-001 (H/YME vs HYME) and HRP-002 (寳達邨 U+5BF3 vs 寶達邨 U+5BF6) in scan_photo_folder."""
    # HRP-001: Attendance uses H/YME-T0001.. while photo subfolders use HYME-T0001..
    yme_dir = tmp_path / "2026-11月" / "20261116" / "油美苑"
    for tid in ("HYME-T0001", "HYME-T0002", "HYME-T0021"):
        (yme_dir / f"{tid} 修").mkdir(parents=True)

    res_yme = scan_photo_folder(
        photo_root=tmp_path,
        target_date=date(2026, 11, 16),
        estate_chinese="油美苑",
        attendance_routine_ids=["H/YME-T0001", "H/YME-T0002", "H/YME-T0021"],
    )
    assert res_yme.estate_folder_found is True
    assert res_yme.missing_in_photos == []
    assert res_yme.extra_in_photos == []

    # HRP-002: Folder uses variant '寳達邨' (U+5BF3) with staff initial 'R' vs registry '寶達邨' (U+5BF6)
    ptt_dir = tmp_path / "2026-11月" / "20261116" / "\u5bf3達邨 R"
    (ptt_dir / "PTT-T0100 修").mkdir(parents=True)

    res_ptt = scan_photo_folder(
        photo_root=tmp_path,
        target_date=date(2026, 11, 16),
        estate_chinese="\u5bf6達邨",
        attendance_routine_ids=["PTT-T0100"],
    )
    assert res_ptt.estate_folder_found is True
    assert res_ptt.staff_done_mark == "R"
    assert res_ptt.missing_in_photos == []
    assert res_ptt.extra_in_photos == []


def test_v24_future_referral_keeps_historical_work_in_routine():
    """Verify HRP-003: Referral issued AFTER target work date (e.g. 01/12/2026 > 18/11/2026) stays in Routine."""
    from data_sources import ReferralRecord
    from referral_verifier import evaluate_tree_referrals

    future_rec = ReferralRecord(
        tree_no="KY-T0721",
        estate="Kai Yip Estate",
        case_no="KY-2026-014",
        item_no="KS0238",
        date_of_referral="01/12/2026",
        actual_completion_date="",
    )
    same_day_rec = ReferralRecord(
        tree_no="KY-T0722",
        estate="Kai Yip Estate",
        case_no="KY-2026-011",
        item_no="KS0235",
        date_of_referral="18/11/2026",
        actual_completion_date="",
    )

    ev_future = evaluate_tree_referrals(
        tree_id="KY-T0721",
        ref_matches=[future_rec],
        target_date=date(2026, 11, 18),
        folder_index=None,
        store=None,
    )
    assert ev_future.active_referrals == []
    assert len(ev_future.ignored_referrals) == 1
    assert ev_future.ignored_referrals[0]["source"] == "future_referral"

    # Same-day or earlier Referral still stays active Referral
    ev_same = evaluate_tree_referrals(
        tree_id="KY-T0722",
        ref_matches=[same_day_rec],
        target_date=date(2026, 11, 18),
        folder_index=None,
        store=None,
    )
    assert len(ev_same.active_referrals) == 1


def test_v24_yau_mei_a4_zoom_and_a1_ocr_scale(tmp_path: Path, monkeypatch):
    """Verify Yau Mei A4 vector crops do not over-magnify (labels ~8-11% width) while A1 OCR avoids 3.8x overshoot."""
    import pymupdf
    import pdf_plan

    # 1. Yau Mei Court A4 (842x595 pt) with crisp vector Arial labels (~17.1x2.4 pt)
    a4_page = pymupdf.Rect(0, 0, 842, 595)
    yme_items = [
        ("YME-T0130", pymupdf.Rect(220, 200, 237.1, 202.4)),
        ("YME-T0131", pymupdf.Rect(225, 224, 242.1, 226.4)),
        ("YME-T0132", pymupdf.Rect(228, 240, 245.1, 242.4)),
        ("YME-T0021", pymupdf.Rect(232, 256, 249.1, 258.4)),
    ]
    clusters = pdf_plan._cluster_points(yme_items, a4_page)
    assert len(clusters) == 1  # Nearby YME cluster stays unified instead of shattering
    crop = pdf_plan._compute_crop_rect(clusters[0], a4_page)
    # Previously crushed to 104pt (16.4% label width); now ~180-220pt (~8-10% label width, matching Yau Lai/Ko Yee)
    assert 170.0 <= crop.width <= 235.0, f"Unexpected Yau Mei A4 crop width: {crop.width:.1f}pt"
    label_width_ratio = 17.1 / crop.width
    assert 0.07 <= label_width_ratio <= 0.11, f"Label width ratio out of ideal range: {label_width_ratio:.3f}"

    # 2. HRP-005: A1 (2384x1684 pt) Phase 2A @ 5800px must render near 1595px/tile (not 2491px from 3.8 floor)
    doc = pymupdf.open()
    pg = doc.new_page(width=2384, height=1684)
    pg.draw_rect(pymupdf.Rect(900, 700, 1200, 900), color=(0, 0, 0), fill=(0, 0, 0))
    seen_widths: list[int] = []

    def fake_invoke(_engine, arr):
        seen_widths.append(int(arr.shape[1]))
        return [([[100, 100], [180, 100], [180, 130], [100, 130]], "YL-T0001", 0.99)]

    monkeypatch.setattr(pdf_plan, "_invoke_rapidocr", fake_invoke)
    if pdf_plan.np is not None:
        pdf_plan._run_rapidocr_tiled_pass(
            pg,
            object(),
            target_long_edge=5800.0,
            cols_land=4,
            rows_land=3,
            stop_targets=["YL-T0001"],
        )
        assert seen_widths, "Expected at least one OCR tile"
        assert max(seen_widths) <= 1800, f"A1 tile overshot DBNet 1600px limit: {max(seen_widths)}px"
    doc.close()


def test_no_mitigation_classifier_matches_housing_work_order():
    """Verify non-frontline referral mitigations match Housing Work Order (_no_mitigation) rules."""
    from referral_verifier import (
        is_excel_recommendation_no_mitigation,
        is_no_mitigation_required,
    )

    non_actionable = [
        "No mitigation measure is required",
        "Keep close monitoring",
        "Keep routine monitoring",
        "Continue to monitor the tree's overall condition.",
        "Keep close monitoring, Other: Laboratory analysis",
        "Refer to 2026/10/08_Routine inspection",
        "Refer to case: TMU-KWS-H/PMG-2026-003",
        "Refer to TMU-KE-PS-2026-04",
        "Tree removal by PSA",
        "Pruning by PSA",
        "Undersized Tree removal conducted by PSA (Refer to AS-KWS-PT-2026-008)",
        "Undersize Tree removal (Including tree stump removal) by EMO",
        "Other: Watering by EMO; Keep close monitoring",
    ]
    for text in non_actionable:
        assert is_no_mitigation_required(text) is True, f"Expected non-actionable: {text}"

    actionable = [
        "",
        "Tree pruning",
        "Tree pruning (Crown cleaning)",
        "Tree pruning and keep close monitoring",
        "Tree pruning (Refer to routine inspection)",
        "Tree removal (Including tree stump removal)",
        "1. Handpicking of larvae/pupa, 2. Wrapping tree trunk with tree tape, 3. Apply pesticides",
        "Removal of ineffective tree staking",
    ]
    for text in actionable:
        assert is_no_mitigation_required(text) is False, f"Expected actionable: {text}"

    # Multi-tree Excel recommendation containing both frontline work and by-PSA must defer to Word per-tree check
    assert is_excel_recommendation_no_mitigation("T001: Tree pruning; T002: Tree removal by PSA") is False
    assert is_excel_recommendation_no_mitigation("Keep close monitoring") is True
    assert is_excel_recommendation_no_mitigation("Refer to TMU-KE-PS-2026-04") is True


def test_referral_docx_and_eval_ignore_non_actionable_mitigations(tmp_path: Path):
    """Trees with monitoring / refer-to / by-PSA / no-mitigation in Referral Word or Excel are treated as not belonging to that Referral."""
    from data_sources import ReferralRecord
    from referral_verifier import (
        CompletedReferralStore,
        ReferralCaseFolderIndex,
        evaluate_tree_referrals,
        inspect_referral_docx,
    )

    ref_root = tmp_path / "#Referral List"
    case_dir = ref_root / "KS0301 Kai Yip Estate"
    case_dir.mkdir(parents=True)
    docx_path = case_dir / "TSC_Form 03_KY-2026-301.docx"

    img_xml = "<w:drawing><a:blip/></w:drawing>"
    # Summary table (with Proposed mitigation measures + multiline paragraph) + continuation table + Photo table
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        "<w:body>"
        "<w:tbl>"
        "<w:tr>"
        "<w:tc><w:p><w:r><w:t>Tree ID</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>Tree Species</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>Proposed mitigation measures</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>Date of Completion</w:t></w:r></w:p></w:tc>"
        "</w:tr>"
        "<w:tr>"
        "<w:tc><w:p><w:r><w:t>KY-T0101</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>Ficus</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>Keep close</w:t></w:r></w:p><w:p><w:r><w:t>monitoring</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t></w:t></w:r></w:p></w:tc>"
        "</w:tr>"
        "<w:tr>"
        "<w:tc><w:p><w:r><w:t>KY-T0102</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>Ficus</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>Refer to case: TMU-KE-PS-2026-04</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t></w:t></w:r></w:p></w:tc>"
        "</w:tr>"
        "<w:tr>"
        "<w:tc><w:p><w:r><w:t>KY-T0103</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>Ficus</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>Tree pruning and keep close monitoring</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t></w:t></w:r></w:p></w:tc>"
        "</w:tr>"
        "</w:tbl>"
        # Split continuation summary table without repeated header row
        "<w:tbl>"
        "<w:tr>"
        "<w:tc><w:p><w:r><w:t>KY-T0104</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>Ficus</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>Undersized Tree removal conducted by PSA</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t></w:t></w:r></w:p></w:tc>"
        "</w:tr>"
        "<w:tr>"
        "<w:tc><w:p><w:r><w:t>KY-T0105</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>Ficus</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>Tree pruning</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>10/11/2026</w:t></w:r></w:p></w:tc>"
        "</w:tr>"
        "</w:tbl>"
        # Photos showing the Mitigations table (only KY-T0105 has an After photo)
        "<w:tbl>"
        "<w:tr><w:tc><w:p><w:r><w:t>Tree ID</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>Before</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>After</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>Completion Date</w:t></w:r></w:p></w:tc></w:tr>"
        f"<w:tr><w:tc><w:p><w:r><w:t>KY-T0105</w:t></w:r></w:p></w:tc>"
        f"<w:tc><w:p><w:r>{img_xml}</w:r></w:p></w:tc>"
        f"<w:tc><w:p><w:r>{img_xml}</w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>10/11/2026</w:t></w:r></w:p></w:tc></w:tr>"
        "</w:tbl>"
        "</w:body></w:document>"
    )
    with zipfile.ZipFile(docx_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("word/document.xml", doc_xml.encode("utf-8"))

    scanned = inspect_referral_docx(docx_path)
    assert scanned["KY-T0101"]["no_mitigation"] is True
    assert scanned["KY-T0101"]["has_after_photo"] is False
    assert scanned["KY-T0102"]["no_mitigation"] is True
    assert scanned["KY-T0104"]["no_mitigation"] is True
    # KY-T0103 has real pruning work + no After photo -> must NOT be in scanned
    assert "KY-T0103" not in scanned
    # KY-T0105 has After photo -> has_after_photo=True, no_mitigation=False
    assert scanned["KY-T0105"]["has_after_photo"] is True
    assert scanned["KY-T0105"]["no_mitigation"] is False

    # Evaluate via evaluate_tree_referrals (even when target_date == referral_date < doc_mtime_date!)
    store = CompletedReferralStore(tmp_path / "store")
    fidx = ReferralCaseFolderIndex(str(ref_root))

    def _rec(tid: str, recommendation: str = "Tree pruning & monitoring") -> ReferralRecord:
        return ReferralRecord(
            item_no="KS0301",
            date_of_referral="12/11/2026",
            estate="Kai Yip Estate",
            case_no="KY-2026-301",
            tree_no=tid,
            recommendation=recommendation,
        )

    # 1. Word-level no_mitigation: ignored unconditionally even on same date as referral
    ev1 = evaluate_tree_referrals(
        tree_id="KY-T0101",
        ref_matches=[_rec("KY-T0101")],
        target_date=date(2026, 11, 12),
        folder_index=fidx,
        store=store,
    )
    assert ev1.active_referrals == []
    assert len(ev1.ignored_referrals) == 1
    assert ev1.ignored_referrals[0]["source"] == "word_no_mitigation"

    # 2. Cached word_no_mitigation: hits cache without folder_index, still ignored unconditionally
    ev1_cached = evaluate_tree_referrals(
        tree_id="KY-T0102",
        ref_matches=[_rec("KY-T0102")],
        target_date=date(2026, 11, 12),
        folder_index=None,
        store=store,
    )
    assert ev1_cached.active_referrals == []
    assert len(ev1_cached.ignored_referrals) == 1
    assert ev1_cached.ignored_referrals[0]["source"] == "cache"
    assert "無須承辦商施工" in ev1_cached.ignored_referrals[0]["reason"]

    # 3. Tree with real pruning + monitoring stays active Referral until After photo
    ev3 = evaluate_tree_referrals(
        tree_id="KY-T0103",
        ref_matches=[_rec("KY-T0103")],
        target_date=date(2026, 11, 15),
        folder_index=fidx,
        store=store,
    )
    assert len(ev3.active_referrals) == 1
    assert ev3.ignored_referrals == []

    # 4. Excel-level Recommendation = "Keep close monitoring" ignored at Layer 1 without Word
    ev_excel = evaluate_tree_referrals(
        tree_id="KY-T0200",
        ref_matches=[_rec("KY-T0200", recommendation="Keep close monitoring")],
        target_date=date(2026, 11, 12),
        folder_index=None,
        store=None,
    )
    assert ev_excel.active_referrals == []
    assert len(ev_excel.ignored_referrals) == 1
    assert ev_excel.ignored_referrals[0]["source"] == "excel_no_mitigation"


def test_routine_housing_card_saved_on_generate(tmp_path: Path):
    import json

    cards_dir = tmp_path / "housing_cards"
    app = create_app(
        data_dir=tmp_path / "prep_data",
        portal_secret="",
        housing_cards_dir=cards_dir,
    )
    client = app.test_client()

    r = client.post(
        "/api/generate",
        json={
            "date": "2026-12-14",
            "save_to_server": False,
            "estates": [
                {
                    "estate_english": "Shek Kip Mei Estate",
                    "estate_chinese": "石硤尾邨",
                    "estate_prefix": "SKM",
                    "tree_ids": ["SKM-T001", "SKM-T002"],
                    "save_mode": "normal",
                }
            ],
        },
    )
    assert r.status_code == 200
    job_id = r.get_json()["job_id"]

    jr = {}
    for _ in range(50):
        jr = client.get(f"/api/jobs/{job_id}").get_json()
        if jr["status"] in ("done", "error"):
            break
        time.sleep(0.1)
    assert jr["status"] == "done", jr
    res0 = jr["results"][0]
    assert res0["status"] == "success"
    card_key = res0["housing_card_key"]
    assert card_key == "ROUTINE_20261214_SKM"

    card_dir = cards_dir / card_key
    assert (card_dir / "card.json").is_file()
    assert (card_dir / "form3_draft.docx").is_file()
    card = json.loads((card_dir / "card.json").read_text(encoding="utf-8"))
    assert card["card_type"] == "routine"
    assert card["estate_en"] == "Shek Kip Mei Estate"
    assert card["estate_zh"] == "石硤尾邨"
    assert card["work_date"] == "2026-12-14"
    assert [t["tree_id"] for t in card["trees"]] == ["SKM-T001", "SKM-T002"]


def test_resolve_completion_report_dir_strategy_a(tmp_path: Path):
    """Strategy A: reuse existing month/region/estate folder, or clone previous month's numbered folder name."""
    from data_sources import resolve_completion_report_dir

    root = tmp_path / "Completion Report"
    prev_cfk = root / "2026-09" / "KE" / "1 - Choi Fook Estate"
    prev_yat = root / "2026-09" / "KE" / "12 - Yau Tong Estate"
    cur_cfk = root / "2026-10" / "KE" / "1 - Choi Fook Estate"
    prev_cfk.mkdir(parents=True)
    prev_yat.mkdir(parents=True)
    cur_cfk.mkdir(parents=True)

    # 1. Existing folder in target month
    res_exist = resolve_completion_report_dir(
        root,
        date(2026, 10, 15),
        estate_english="Choi Fook Estate",
        estate_chinese="彩福邨",
        estate_prefix="CFK",
        region="KE",
        mode="hierarchy",
        create_if_missing=False,
    )
    assert res_exist.status == "existing"
    assert res_exist.target_dir == cur_cfk
    assert res_exist.relative_path == "2026-10/KE/1 - Choi Fook Estate"

    # 2. Missing in 2026-10, clone '12 - Yau Tong Estate' from 2026-09 (even without region hint!)
    res_preview = resolve_completion_report_dir(
        root,
        date(2026, 10, 15),
        estate_english="Yau Tong Estate",
        estate_chinese="油塘邨",
        estate_prefix="YAT",
        region="",
        mode="hierarchy",
        create_if_missing=False,
    )
    assert res_preview.status == "clone_from_prev"
    assert res_preview.source_month == "2026-09"
    assert res_preview.target_dir == root / "2026-10" / "KE" / "12 - Yau Tong Estate"
    assert not res_preview.target_dir.exists()

    res_create = resolve_completion_report_dir(
        root,
        date(2026, 10, 15),
        estate_english="Yau Tong Estate",
        estate_chinese="油塘邨",
        estate_prefix="YAT",
        region="",
        mode="hierarchy",
        create_if_missing=True,
    )
    assert res_create.status == "created_from_prev"
    assert res_create.target_dir == root / "2026-10" / "KE" / "12 - Yau Tong Estate"
    assert res_create.target_dir.is_dir()

    # 3. Entirely new month 2026-11 clones from 2026-10 (newest prior month)
    res_nov = resolve_completion_report_dir(
        root,
        date(2026, 11, 2),
        estate_english="Choi Fook Estate",
        estate_prefix="CFK",
        mode="hierarchy",
        create_if_missing=True,
    )
    assert res_nov.status == "created_from_prev"
    assert res_nov.source_month == "2026-10"
    assert res_nov.target_dir == root / "2026-11" / "KE" / "1 - Choi Fook Estate"
    assert res_nov.target_dir.is_dir()

    # 4. Brand new estate never seen before falls back cleanly using region + estate name
    res_new = resolve_completion_report_dir(
        root,
        date(2026, 11, 2),
        estate_english="Hoi Tat Estate (Phase 1)",
        region="KWS",
        mode="hierarchy",
        create_if_missing=True,
    )
    assert res_new.status == "created_fallback"
    assert res_new.target_dir == root / "2026-11" / "KWS" / "Hoi Tat Estate (Phase 1)"
    assert res_new.target_dir.is_dir()


def test_hierarchy_output_end_to_end_saves_and_links_housing_card(tmp_path: Path):
    """End-to-end: hierarchy output_mode saves into <root>/2026-11/KE/1 - Choi Fook Estate and records path in card.json."""
    comp_root = tmp_path / "Completion Report"
    (comp_root / "2026-10" / "KE" / "1 - Choi Fook Estate").mkdir(parents=True)
    cards_dir = tmp_path / "housing_cards"
    app = create_app(data_dir=tmp_path / "app_data", portal_secret="", housing_cards_dir=cards_dir)
    client = app.test_client()

    r_cfg = client.post(
        "/api/settings",
        json={"output_dir": str(comp_root), "output_mode": "hierarchy"},
    )
    assert r_cfg.status_code == 200
    assert r_cfg.get_json()["settings"]["output_mode"] == "hierarchy"

    r_gen = client.post(
        "/api/generate",
        json={
            "date": "2026-11-05",
            "save_to_server": True,
            "estates": [
                {
                    "estate_english": "Choi Fook Estate",
                    "estate_chinese": "彩福邨",
                    "estate_prefix": "CFK",
                    "estate_region": "KE",
                    "tree_ids": ["CFK-T001"],
                    "save_mode": "normal",
                }
            ],
        },
    )
    assert r_gen.status_code == 200
    job_id = r_gen.get_json()["job_id"]
    jr = {}
    for _ in range(50):
        jr = client.get(f"/api/jobs/{job_id}").get_json()
        if jr["status"] in ("done", "error"):
            break
        time.sleep(0.1)
    assert jr["status"] == "done", jr
    res0 = jr["results"][0]
    assert res0["status"] == "success"
    expected_dir = comp_root / "2026-11" / "KE" / "1 - Choi Fook Estate"
    expected_file = expected_dir / res0["filename"]
    assert expected_file.is_file()
    assert res0["saved_server_path"] == str(expected_file)
    assert res0["output_resolution"]["relative_path"] == "2026-11/KE/1 - Choi Fook Estate"
    assert res0["output_resolution"]["source_month"] == "2026-10"

    # Housing card carries the exact saved_server_path & estate_region for completion-report-module
    import json

    card = json.loads((cards_dir / res0["housing_card_key"] / "card.json").read_text(encoding="utf-8"))
    assert card["saved_server_path"] == str(expected_file)
    assert card["estate_region"] == "KE"
    assert card["output_mode"] == "hierarchy"
    assert card["output_root"] == str(comp_root)


def test_generate_emits_routine_template_created_work_event(tmp_path: Path):
    """Generating a Routine Form 3 template emits routine_template_created to Work Tracer and attaches result metadata."""
    cards_dir = tmp_path / "housing_cards"
    app = create_app(data_dir=tmp_path / "app_data", portal_secret="", housing_cards_dir=cards_dir)
    portal = app.extensions["portal_integration"]

    emitted: list[dict] = []

    def _fake_report_work_event(payload, **kwargs):
        emitted.append({"payload": payload, "kwargs": kwargs})
        return {
            "ok": True,
            "created": True,
            "notified_users": ["alice", "bob"],
            "order": {"id": 77, "status": "routine_pending", "status_label": "待完成"},
        }

    portal.report_work_event = _fake_report_work_event
    client = app.test_client()

    r_gen = client.post(
        "/api/generate",
        json={
            "date": "2026-12-15",
            "save_to_server": False,
            "estates": [
                {
                    "estate_english": "Cheung Sha Wan Estate",
                    "estate_chinese": "長沙灣邨",
                    "estate_prefix": "CSWE",
                    "estate_region": "KWS",
                    "tree_ids": ["CSWE-T001", "CSWE-T002"],
                    "save_mode": "normal",
                }
            ],
        },
    )
    assert r_gen.status_code == 200
    job_id = r_gen.get_json()["job_id"]
    jr = {}
    for _ in range(50):
        jr = client.get(f"/api/jobs/{job_id}").get_json()
        if jr["status"] in ("done", "error"):
            break
        time.sleep(0.1)
    assert jr["status"] == "done", jr
    res0 = jr["results"][0]
    assert res0["status"] == "success"
    assert res0["work_tracer_order_id"] == 77
    assert res0["work_tracer_status"] == "待完成"
    assert res0["work_tracer_notified"] == ["alice", "bob"]

    assert len(emitted) == 1
    ev = emitted[0]["payload"]
    assert ev["event_type"] == "routine_template_created"
    assert ev["workflow_type"] == "housing_routine"
    assert ev["card_key"] == res0["housing_card_key"]
    assert ev["estate_en"] == "Cheung Sha Wan Estate"
    assert ev["estate_zh"] == "長沙灣邨"
    assert ev["estate_prefix"] == "CSWE"
    assert ev["work_date"] == "2026-12-15"
    assert [t["tree_id"] for t in ev["trees"]] == ["CSWE-T001", "CSWE-T002"]
    assert emitted[0]["kwargs"].get("async_send") is False


def test_settings_non_object_json_body_returns_400(tmp_path):
    import web_app

    secret = "test-secret-housing-settings"
    app = web_app.create_app(data_dir=tmp_path, portal_secret=secret)
    client = app.test_client()
    hdrs = {
        "X-Portal-Secret": secret,
        "X-Portal-User": "boss",
        "X-Portal-Role": "admin",
        "X-Portal-Host": "localhost",
        "Origin": "http://localhost",
        "X-Requested-With": "fetch",
    }
    for bad_body in ("attendance_path", ["output_dir"]):
        res = client.post("/api/settings", headers=hdrs, json=bad_body)
        assert res.status_code == 400
        assert res.get_json()["ok"] is False
