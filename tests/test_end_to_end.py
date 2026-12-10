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
    app = create_app(data_dir=tmp_path / "data")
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
    app = create_app(data_dir=tmp_path / "status_data")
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
    cache_file = pdf_plan._ocr_cache_path(pdf_file, 0)
    cache_file.unlink(missing_ok=True)
    monkeypatch.setattr(pdf_plan, "_find_tesseract_bin", lambda: ("/usr/bin/tesseract", False))
    monkeypatch.setattr(pdf_plan, "_run_tiled_ocr_pass", lambda *_a, **_kw: [])
    doc2 = pymupdf.open(pdf_file)
    try:
        assert pdf_plan._extract_page_labels_ocr(pdf_file, doc2[0], 0) == []
        assert not cache_file.exists()
    finally:
        doc2.close()




