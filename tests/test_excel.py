"""Regression tests for excel2prompt.vbs (static fixtures + dynamic feature matrix)."""

from __future__ import annotations

import re
from pathlib import Path

import pytest
import pythoncom
import win32com.client as win32
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.drawing.image import Image as XlImage

from helpers import (
    EXCEL_FIXTURES_DIR,
    assert_valid_png,
    create_ignored_files,
    load_yaml_file,
    make_image_file,
    parse_stdout_single,
    run_converter,
    validate_excel_schema,
)


# ---------------------------------------------------------------------------
# Static fixtures under tests/excel/
# ---------------------------------------------------------------------------


@pytest.fixture(scope="module")
def excel_static_out(tmp_path_factory: pytest.TempPathFactory) -> Path:
    out_dir = tmp_path_factory.mktemp("excel_static_out")
    run_converter("excel2prompt.vbs", [EXCEL_FIXTURES_DIR, out_dir])
    return out_dir


def test_excel_static_all_fixtures_valid_schema(excel_static_out: Path) -> None:
    expected_sources = sorted(
        p.name for p in EXCEL_FIXTURES_DIR.iterdir() if p.suffix.lower() in {".xlsx", ".xlsm", ".xls"}
    )
    assert len(expected_sources) >= 6

    for src_name in expected_sources:
        yaml_path = excel_static_out / f"{src_name}.txt"
        assert yaml_path.exists(), f"Missing output for static fixture: {src_name}"
        data = load_yaml_file(yaml_path)
        validate_excel_schema(data, yaml_path=yaml_path)


def test_excel_static_comprehensive_shapes_connectors_and_types(excel_static_out: Path) -> None:
    yaml_path = excel_static_out / "comprehensive_test.xlsx.txt"
    data = load_yaml_file(yaml_path)
    exported = validate_excel_schema(data, yaml_path=yaml_path)

    assert data["workbook"]["title"] == "Office2Prompt Comprehensive Excel Test Suite"
    assert data["workbook"]["total_sheets"] == 2

    # Sheet 1: Shapes, chart export, cell anchors, and directional connectors
    s1 = data["sheets"][0]
    assert s1["name"] == "Shapes_And_Connectors"
    assert s1["cells"]["A1"] == "Metric"
    assert s1["cells"]["B2"] == 95

    shapes_by_name = {shp["name"]: shp for shp in s1["shapes"]}
    assert "Node_Start" in shapes_by_name
    assert "Initialize Workflow\n(System Setup)" == shapes_by_name["Node_Start"]["text"]
    assert shapes_by_name["Node_Start"]["top_left_cell"]
    assert shapes_by_name["Node_Start"]["bottom_right_cell"]
    assert shapes_by_name["Cluster_Group"]["type"] == "Group"
    assert "Service A" in shapes_by_name["Cluster_Group"]["text"]
    assert "Service B" in shapes_by_name["Cluster_Group"]["text"]

    chart = shapes_by_name["Chart_Metrics"]
    assert chart["type"] == "Chart"
    assert chart["text"] == "Test Execution Metrics"
    assert chart["image"]["file"] == "comprehensive_test.xlsx.assets/sheet01_01.png"
    assert exported == ["comprehensive_test.xlsx.assets/sheet01_01.png"]

    directions = {c["name"]: c["direction"] for c in s1["connections"]}
    assert directions == {
        "Conn_Start_to_Decision": "forward",
        "Conn_Decision_to_Deploy": "forward",
        "Conn_Rollback_Feedback": "backward",
        "Conn_Sync_Channel": "bidirectional",
    }

    # Sheet 2: Data types, formulas, errors, multiline text, Unicode, and sparse omission
    s2 = data["sheets"][1]
    cells = s2["cells"]
    assert cells["C3"] == 'He said: "Line 1" and C:\\Program Files\\Path'
    assert cells["C4"] == "Line 1 of paragraph\nLine 2 with details\nLine 3 conclusion"
    assert "English" in cells["C5"]
    assert cells["C6"] == 42
    assert cells["C7"] == -1024
    assert cells["C8"] == pytest.approx(3.14159)
    assert cells["C9"] == pytest.approx(-0.5)
    assert cells["C10"] == pytest.approx(1e-7)
    assert cells["C12"] is True
    assert cells["C13"] is False
    assert cells["C14"] == "2026-10-31"
    assert cells["C15"] == "2026-10-31 14:30:00"
    assert cells["C16"] == pytest.approx(-978.85841)
    assert cells["C17"] == "#ERROR"
    assert cells["C18"] == "#ERROR"
    assert cells["K25"] == "Sparse Island Cell"
    assert "D2" not in cells and "J20" not in cells


def test_excel_static_edge_cases_and_legacy_formats(excel_static_out: Path) -> None:
    # Single-cell & empty sheets
    edge = load_yaml_file(excel_static_out / "edge_cases.xlsx.txt")
    assert edge["workbook"]["total_sheets"] == 3
    assert edge["sheets"][0]["used_range"] == "Z99"
    assert edge["sheets"][0]["cells"] == {"Z99": "Test"}
    assert edge["sheets"][1]["cells"] == {}
    assert edge["sheets"][2]["cells"] == {}
    assert not (excel_static_out / "edge_cases.xlsx.assets").exists()

    # Legacy .xls with multilingual UTF-8 content
    inv = load_yaml_file(excel_static_out / "inventory_archive.xls.txt")
    assert inv["workbook"]["total_sheets"] >= 1
    assert any(sh["cells"] for sh in inv["sheets"])

    # Macro-enabled .xlsm with UTF-8 CJK preserved cleanly in file output
    xlsm = load_yaml_file(excel_static_out / "sales_automation.xlsm.txt")
    assert xlsm["workbook"]["total_sheets"] == 2
    assert "Zhang Wei" in xlsm["sheets"][0]["cells"]["A2"]
    assert "\ufffd" not in (excel_static_out / "sales_automation.xlsm.txt").read_text(encoding="utf-8")

    # Flowchart workbook
    flow = load_yaml_file(excel_static_out / "operations_flowchart.xlsx.txt")
    assert len(flow["sheets"][0]["connections"]) == 3
    assert flow["sheets"][1]["cells"]["C2"] is True
    assert flow["sheets"][1]["cells"]["F3"] == "#ERROR"


# ---------------------------------------------------------------------------
# Dynamic feature matrix (images, charts, groups, directory/stdout/stale)
# ---------------------------------------------------------------------------


@pytest.fixture(scope="module")
def excel_dynamic_env(tmp_path_factory: pytest.TempPathFactory) -> dict[str, Path]:
    base = tmp_path_factory.mktemp("excel_dynamic")
    in_dir = base / "in"
    out_dir = base / "out"
    imgs_dir = base / "_imgs"

    img_red = make_image_file(imgs_dir / "red.png", (210, 40, 40), "PNG", (120, 60))
    img_blue = make_image_file(imgs_dir / "blue.png", (40, 70, 210), "PNG", (120, 60))
    img_green = make_image_file(imgs_dir / "green.png", (40, 180, 70), "PNG", (120, 60))

    in_dir.mkdir(parents=True, exist_ok=True)

    # 1. book1.xlsx: 3 sheets (sheet 1 pic+chart, sheet 2 no shapes, sheet 3 pic)
    wb1 = Workbook()
    ws1 = wb1.active
    ws1.title = "First"
    ws1.append(["Metric", "Val"])
    ws1.append(["A", 10])
    ws1.append(["B", 20])
    xi1 = XlImage(str(img_red))
    xi1.anchor = "E1"
    ws1.add_image(xi1)
    ch1 = BarChart()
    ch1.title = "Book1 Chart"
    ch1.add_data(Reference(ws1, min_col=2, min_row=1, max_row=3), titles_from_data=True)
    ws1.add_chart(ch1, "E8")

    ws2 = wb1.create_sheet("NoShapes")
    ws2["A1"] = "Plain sheet"

    ws3 = wb1.create_sheet("Third")
    ws3["A1"] = "Sheet 3 data"
    xi3 = XlImage(str(img_blue))
    xi3.anchor = "C3"
    ws3.add_image(xi3)
    wb1.save(in_dir / "book1.xlsx")

    # 2. sub/book2.xlsx: nested directory with 2 sheets (picture + chart)
    book2_path = in_dir / "sub" / "book2.xlsx"
    book2_path.parent.mkdir(parents=True, exist_ok=True)
    wb2 = Workbook()
    b2s1 = wb2.active
    b2s1.title = "Pics"
    b2s1["A1"] = "Has picture"
    xi21 = XlImage(str(img_green))
    xi21.anchor = "D2"
    b2s1.add_image(xi21)

    b2s2 = wb2.create_sheet("Charts")
    b2s2.append(["Cat", "Score"])
    b2s2.append(["X", 5])
    b2s2.append(["Y", 9])
    ch2 = BarChart()
    ch2.title = "Book2 Chart"
    ch2.add_data(Reference(b2s2, min_col=2, min_row=1, max_row=3), titles_from_data=True)
    b2s2.add_chart(ch2, "D2")
    wb2.save(book2_path)

    # 3. plain.xlsx: no shapes at all
    wb3 = Workbook()
    pws = wb3.active
    pws.title = "Plain"
    pws["A1"] = "Plain cell"
    wb3.save(in_dir / "plain.xlsx")

    # 4. grouped.xlsx: Group shape containing a picture + textbox via Excel COM
    grouped_path = in_dir / "grouped.xlsx"
    pythoncom.CoInitialize()
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        cwb = xl.Workbooks.Add()
        cws = cwb.Worksheets(1)
        cws.Name = "GroupedSheet"
        cws.Range("A1").Value = "Group test"
        pic = cws.Shapes.AddPicture(str(img_red.resolve()), False, True, 200, 20, 100, 50)
        pic.AlternativeText = "Grouped Excel Picture"
        box = cws.Shapes.AddTextbox(1, 200, 80, 120, 30)
        box.TextFrame2.TextRange.Text = "Group caption"
        grp = cws.Shapes.Range([pic.Name, box.Name]).Group()
        grp.Name = "ExcelImageGroup"
        cwb.SaveAs(str(grouped_path.resolve()), 51)  # xlOpenXMLWorkbook
        cwb.Close(False)
    finally:
        xl.Quit()
        xl = None
        pythoncom.CoUninitialize()

    create_ignored_files(in_dir, ".xlsx")
    run_converter("excel2prompt.vbs", [in_dir, out_dir])
    return {"base": base, "in_dir": in_dir, "out_dir": out_dir}


def test_excel_directory_mode_images_groups_and_filtering(excel_dynamic_env: dict[str, Path]) -> None:
    out_dir = excel_dynamic_env["out_dir"]

    # Ignored files must never appear
    all_out_paths = [str(p) for p in out_dir.rglob("*")]
    assert not any(
        token in p for p in all_out_paths for token in ("~$lock", ".~temp", "scratch.tmp", "ignored", "readme")
    ), f"Ignored file leaked into output: {all_out_paths}"
    assert not (out_dir / "plain.xlsx.assets").exists()

    # book1.xlsx: sheet01_01, sheet01_02, sheet03_01 (skipping sheet 2)
    b1_path = out_dir / "book1.xlsx.txt"
    b1_data = load_yaml_file(b1_path)
    b1_files = validate_excel_schema(b1_data, yaml_path=b1_path)
    assert b1_files == [
        "book1.xlsx.assets/sheet01_01.png",
        "book1.xlsx.assets/sheet01_02.png",
        "book1.xlsx.assets/sheet03_01.png",
    ]

    # sub/book2.xlsx
    b2_path = out_dir / "sub" / "book2.xlsx.txt"
    b2_data = load_yaml_file(b2_path)
    b2_files = validate_excel_schema(b2_data, yaml_path=b2_path)
    assert b2_files == [
        "book2.xlsx.assets/sheet01_01.png",
        "book2.xlsx.assets/sheet02_01.png",
    ]

    # grouped.xlsx: Group preserves text AND exports nested picture under `images`
    grp_path = out_dir / "grouped.xlsx.txt"
    grp_data = load_yaml_file(grp_path)
    grp_files = validate_excel_schema(grp_data, yaml_path=grp_path)
    assert grp_files == ["grouped.xlsx.assets/sheet01_01.png"]
    grp_shape = grp_data["sheets"][0]["shapes"][0]
    assert grp_shape["type"] == "Group"
    assert "Group caption" in grp_shape["text"]
    assert grp_shape["images"][0]["alt_text"] == "Grouped Excel Picture"


def test_excel_single_file_custom_extension_and_stale_cleanup(excel_dynamic_env: dict[str, Path]) -> None:
    in_dir = excel_dynamic_env["in_dir"]
    base = excel_dynamic_env["base"]

    # Custom .yaml output should derive custom.assets/
    custom_yaml = base / "single_out" / "custom_report.yaml"
    run_converter("excel2prompt.vbs", [in_dir / "book1.xlsx", custom_yaml])
    data = load_yaml_file(custom_yaml)
    files = validate_excel_schema(data, yaml_path=custom_yaml)
    assert files == [
        "custom_report.assets/sheet01_01.png",
        "custom_report.assets/sheet01_02.png",
        "custom_report.assets/sheet03_01.png",
    ]

    # Plant stale PNGs and verify re-run removes them and cleans up empty assets dir
    stale_active = custom_yaml.parent / "custom_report.assets" / "stale_99.png"
    stale_active.write_bytes(b"stale")
    run_converter("excel2prompt.vbs", [in_dir / "book1.xlsx", custom_yaml])
    assert not stale_active.exists()
    assert_valid_png(custom_yaml.parent / "custom_report.assets" / "sheet01_01.png")

    plain_yaml = base / "single_out" / "plain_report.yaml"
    stale_plain_dir = base / "single_out" / "plain_report.assets"
    stale_plain_dir.mkdir(parents=True, exist_ok=True)
    stale_plain_png = stale_plain_dir / "stale_plain.png"
    stale_plain_png.write_bytes(b"stale")
    run_converter("excel2prompt.vbs", [in_dir / "plain.xlsx", plain_yaml])
    assert not stale_plain_png.exists()
    assert not stale_plain_dir.exists()


def test_excel_stdout_mode_no_images_and_no_disk_side_effects(excel_dynamic_env: dict[str, Path]) -> None:
    in_dir = excel_dynamic_env["in_dir"]
    before = set(in_dir.rglob("*"))

    # Single-file stdout
    res_single = run_converter("excel2prompt.vbs", [in_dir / "book1.xlsx"])
    header, data = parse_stdout_single(res_single.stdout)
    assert header == "book1.xlsx"
    validate_excel_schema(data, expect_images=False)
    assert any(s["type"] == "Chart" for s in data["sheets"][0]["shapes"])

    # Directory stdout
    res_dir = run_converter("excel2prompt.vbs", [in_dir])
    assert "book1.xlsx" in res_dir.stdout
    assert "plain.xlsx" in res_dir.stdout
    assert "top_left_cell:" in res_dir.stdout
    assert not re.search(r"^\s+image:\s*$", res_dir.stdout, re.M)

    assert set(in_dir.rglob("*")) == before, "Stdout mode modified input directory"
