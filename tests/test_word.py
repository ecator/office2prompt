"""Regression tests for word2prompt.vbs (static fixtures + dynamic feature matrix)."""

from __future__ import annotations

import re
from pathlib import Path

import docx
import pytest
import pythoncom
import win32com.client as win32
from docx.shared import Inches

from helpers import (
    WORD_FIXTURES_DIR,
    assert_valid_png,
    create_ignored_files,
    load_yaml_file,
    make_emf_file,
    make_image_file,
    parse_stdout_single,
    run_converter,
    validate_word_schema,
)


# ---------------------------------------------------------------------------
# Static fixtures under tests/word/
# ---------------------------------------------------------------------------


@pytest.fixture(scope="module")
def word_static_out(tmp_path_factory: pytest.TempPathFactory) -> Path:
    out_dir = tmp_path_factory.mktemp("word_static_out")
    run_converter("word2prompt.vbs", [WORD_FIXTURES_DIR, out_dir])
    return out_dir


def test_word_static_all_fixtures_valid_schema(word_static_out: Path) -> None:
    expected_sources = sorted(
        p.name for p in WORD_FIXTURES_DIR.iterdir() if p.suffix.lower() in {".docx", ".docm", ".doc"}
    )
    assert len(expected_sources) >= 6

    for src_name in expected_sources:
        yaml_path = word_static_out / f"{src_name}.txt"
        assert yaml_path.exists(), f"Missing output for static fixture: {src_name}"
        data = load_yaml_file(yaml_path)
        validate_word_schema(data, yaml_path=yaml_path)


def test_word_static_comprehensive_tables_shapes_footnotes_comments(word_static_out: Path) -> None:
    yaml_path = word_static_out / "comprehensive_test.docx.txt"
    data = load_yaml_file(yaml_path)
    validate_word_schema(data, yaml_path=yaml_path)

    assert data["document"]["title"] == "Comprehensive Office2Prompt Word Test"
    assert data["document"]["total_pages"] >= 3

    p1 = data["pages"][0]
    assert "Architecture Document" in p1["header"]
    assert "Page 1" in p1["footer"]
    assert "# System Overview" in p1["content"]
    assert "- Primary component service" in p1["content"]
    assert "1. Initialize configuration store" in p1["content"]

    p1_shapes = {s["name"]: s for s in p1["shapes"]}
    assert "ClientApp" in p1_shapes and "AuthGateway" in p1_shapes
    assert p1["connections"] == [{"name": "FlowConnector_1", "begin": "ClientApp", "end": "AuthGateway"}]
    assert p1["footnotes"][0]["id"] == 1
    assert "minimum 3 nodes" in p1["footnotes"][0]["text"]
    assert "schema requirements" in p1["comments"][0]["text"]
    assert "validates the full capabilities" in p1["comments"][0]["reference_text"]

    full_content = "\n".join(p["content"] for p in data["pages"])
    # Escaped pipe and multiline cell <br> in Markdown tables
    assert r"TCP listening port \| Default: 8080" in full_content
    assert "Absolute path<br>/var/data/store" in full_content
    assert "Merged Header (A+B)" in full_content
    assert "Vertical Merged (R3+R4)" in full_content


def test_word_static_legacy_doc_and_chinese_content(word_static_out: Path) -> None:
    # Legacy .doc
    rel = load_yaml_file(word_static_out / "release_notes.doc.txt")
    assert rel["document"]["title"] == "Product Release Notes"
    assert "# Release 1.0 Notes" in rel["pages"][0]["content"]

    # Chinese .doc with nested lists, headers/footers, and escaped table cells
    sample_doc = load_yaml_file(word_static_out / "word_samples.doc.txt")
    p1 = sample_doc["pages"][0]
    assert p1["header"] == "测试header"
    assert p1["footer"] == "测试footer"
    assert "# 一级标题" in p1["content"]
    assert "单元格2<br>单元格2-1" in p1["content"]
    assert r"\|特殊字符" in p1["content"]

    # Chinese .docx
    ft = load_yaml_file(word_static_out / "Fourier_Transform_Introduction.docx.txt")
    full_ft = "\n".join(p["content"] for p in ft["pages"])
    assert "傅里叶变换简介" in full_ft
    assert "快速傅里叶变换" in full_ft


# ---------------------------------------------------------------------------
# Dynamic feature matrix (multipage, formats, linked, floating, charts, dir)
# ---------------------------------------------------------------------------


@pytest.fixture(scope="module")
def word_dynamic_env(tmp_path_factory: pytest.TempPathFactory) -> dict[str, Path]:
    base = tmp_path_factory.mktemp("word_dynamic")
    in_dir = base / "in"
    out_dir = base / "out"
    imgs_dir = base / "_imgs"

    png1 = make_image_file(imgs_dir / "p1.png", (220, 50, 50), "PNG")
    jpg1 = make_image_file(imgs_dir / "p1.jpg", (50, 180, 50), "JPEG")
    gif1 = make_image_file(imgs_dir / "p1.gif", (50, 80, 220), "GIF")
    bmp1 = make_image_file(imgs_dir / "p1.bmp", (220, 160, 20), "BMP")
    tiff1 = make_image_file(imgs_dir / "p1.tiff", (160, 50, 200), "TIFF")
    emf1 = make_emf_file(imgs_dir / "p1.emf")

    # 1. sub/multipage.docx (3 pages: inline pics, table pic + floating pic, inline pic + chart)
    mp_path = in_dir / "sub" / "multipage.docx"
    mp_path.parent.mkdir(parents=True, exist_ok=True)
    doc = docx.Document()

    doc.add_heading("Page 1 Heading", level=1)
    doc.add_paragraph("Page 1 intro text before images.")
    ish1 = doc.add_paragraph().add_run().add_picture(str(png1), width=Inches(2.0))
    ish1._inline.docPr.set("descr", "Page 1 inline PNG")
    ish2 = doc.add_paragraph().add_run().add_picture(str(jpg1), width=Inches(2.0))
    ish2._inline.docPr.set("descr", "Page 1 inline JPEG")
    doc.add_page_break()

    doc.add_heading("Page 2 Heading", level=1)
    doc.add_paragraph("Page 2 body text with table and floating image.")
    tbl = doc.add_table(rows=2, cols=2)
    tbl.cell(0, 0).text = "Item"
    tbl.cell(0, 1).text = "Preview"
    tbl.cell(1, 0).text = "Sample"
    ish3 = tbl.cell(1, 1).paragraphs[0].add_run().add_picture(str(gif1), width=Inches(1.5))
    ish3._inline.docPr.set("descr", "Page 2 table GIF")
    doc.add_page_break()

    doc.add_heading("Page 3 Heading", level=1)
    doc.add_paragraph("Page 3 body text before diagram and chart.")
    ish4 = doc.add_paragraph().add_run().add_picture(str(bmp1), width=Inches(2.0))
    ish4._inline.docPr.set("descr", "Page 3 BMP diagram")
    doc.add_paragraph()
    doc.save(mp_path)

    # 2. sub/nested/extra.docx (2 pages)
    extra_path = in_dir / "sub" / "nested" / "extra.docx"
    extra_path.parent.mkdir(parents=True, exist_ok=True)
    edoc = docx.Document()
    edoc.add_paragraph("Extra page 1 text.")
    eish1 = edoc.add_paragraph().add_run().add_picture(str(png1), width=Inches(1.5))
    eish1._inline.docPr.set("descr", "Extra P1")
    edoc.add_page_break()
    edoc.add_paragraph("Extra page 2 text.")
    eish2 = edoc.add_paragraph().add_run().add_picture(str(tiff1), width=Inches(1.5))
    eish2._inline.docPr.set("descr", "Extra P2 TIFF")
    edoc.save(extra_path)

    # 3. plain.docx (2 pages, no images)
    plain_path = in_dir / "plain.docx"
    pdoc = docx.Document()
    pdoc.add_paragraph("Plain page 1 content only.")
    pdoc.add_page_break()
    pdoc.add_paragraph("Plain page 2 content only.")
    pdoc.save(plain_path)

    # 4. mixed_formats.docx (EMF, linked picture, floating JPEG, floating chart) + COM additions to multipage.docx
    mixed_path = base / "mixed_formats.docx"
    pythoncom.CoInitialize()
    w = win32.DispatchEx("Word.Application")
    w.Visible = False
    w.DisplayAlerts = 0
    try:
        # Enhance multipage.docx with floating PNG on Page 2 and inline chart on Page 3
        cdoc = w.Documents.Open(str(mp_path.resolve()))
        anchor2_rng = None
        for p in cdoc.Paragraphs:
            if "Page 2 body text" in p.Range.Text:
                anchor2_rng = p.Range
                break
        assert anchor2_rng is not None
        flt = cdoc.Shapes.AddPicture(str(png1.resolve()), False, True, 300, 180, 120, 80, anchor2_rng)
        flt.AlternativeText = "Page 2 floating PNG"

        end_rng = cdoc.Paragraphs(cdoc.Paragraphs.Count).Range
        end_rng.Collapse(0)  # wdCollapseEnd
        ch = cdoc.InlineShapes.AddChart2(-1, 51, end_rng)
        ch.Chart.HasTitle = True
        ch.Chart.ChartTitle.Text = "Page 3 Chart"
        ch.AlternativeText = "Page 3 sales chart"
        try:
            ch.Chart.ChartData.Workbook.Close(False)
        except Exception:
            pass

        cdoc.Repaginate()
        assert cdoc.ComputeStatistics(2) == 3, "multipage.docx should remain 3 pages"
        cdoc.Save()
        cdoc.Close(False)

        # Create mixed_formats.docx with EMF, linked picture, floating JPEG, and floating chart
        mdoc = w.Documents.Add()
        mrng = mdoc.Range()
        mrng.Text = "Mixed format paragraph 1.\rMixed format paragraph 2.\r"

        fpic = mdoc.Shapes.AddPicture(str(jpg1.resolve()), False, True, 280, 80, 110, 60, mdoc.Paragraphs(1).Range)
        fpic.AlternativeText = "Floating JPEG"

        iemf = mdoc.InlineShapes.AddPicture(str(emf1.resolve()), False, True, mdoc.Paragraphs(2).Range)
        iemf.AlternativeText = "Inline EMF"

        ilink = mdoc.InlineShapes.AddPicture(str(png1.resolve()), True, False, mdoc.Paragraphs(2).Range)
        ilink.AlternativeText = "Linked PNG"

        fchart = mdoc.Shapes.AddChart2(-1, 51, 80, 260, 280, 180, mdoc.Paragraphs(1).Range)
        fchart.Chart.HasTitle = True
        fchart.Chart.ChartTitle.Text = "Floating Chart Title"
        try:
            fchart.Chart.ChartData.Workbook.Close(False)
        except Exception:
            pass

        mdoc.SaveAs2(str(mixed_path.resolve()))
        mdoc.Close(False)
    finally:
        w.Quit()
        w = None
        pythoncom.CoUninitialize()

    create_ignored_files(in_dir, ".docx")
    run_converter("word2prompt.vbs", [in_dir, out_dir])
    return {"base": base, "in_dir": in_dir, "out_dir": out_dir, "mixed_path": mixed_path}


def test_word_directory_mode_multipage_images_and_filtering(word_dynamic_env: dict[str, Path]) -> None:
    out_dir = word_dynamic_env["out_dir"]

    all_out_paths = [str(p) for p in out_dir.rglob("*")]
    assert not any(
        token in p for p in all_out_paths for token in ("~$lock", ".~temp", "scratch.tmp", "ignored", "readme")
    ), f"Ignored file leaked into output: {all_out_paths}"
    assert not (out_dir / "plain.docx.assets").exists()

    # Verify 3-page multipage.docx (PNG, JPEG, GIF in table, BMP, floating PNG, inline Chart)
    mp_path = out_dir / "sub" / "multipage.docx.txt"
    mp_data = load_yaml_file(mp_path)
    mp_files = validate_word_schema(mp_data, yaml_path=mp_path)
    assert mp_data["document"]["total_pages"] == 3
    assert mp_files == [
        "multipage.docx.assets/page01_01.png",
        "multipage.docx.assets/page01_02.png",
        "multipage.docx.assets/page02_01.png",
        "multipage.docx.assets/page02_02.png",
        "multipage.docx.assets/page03_01.png",
        "multipage.docx.assets/page03_02.png",
    ]

    p1, p2, p3 = mp_data["pages"]
    assert "![Page 1 inline PNG](multipage.docx.assets/page01_01.png)" in p1["content"]
    assert "![Page 1 inline JPEG](multipage.docx.assets/page01_02.png)" in p1["content"]
    assert "page02_" not in p1["content"] and "page03_" not in p1["content"]

    assert "![Page 2 table GIF](multipage.docx.assets/page02_01.png)" in p2["content"]
    assert any(s.get("inline") is True and s.get("alt_text") == "Page 2 table GIF" for s in p2["shapes"])
    assert any("inline" not in s and s.get("alt_text") == "Page 2 floating PNG" for s in p2["shapes"])
    assert "page01_" not in p2["content"] and "page03_" not in p2["content"]

    assert "![Page 3 BMP diagram](multipage.docx.assets/page03_01.png)" in p3["content"]
    assert any(s.get("type") == "Chart" and s.get("text") == "Page 3 Chart" for s in p3["shapes"])
    assert "page01_" not in p3["content"] and "page02_" not in p3["content"]

    # Verify nested extra.docx (PNG + TIFF)
    ex_path = out_dir / "sub" / "nested" / "extra.docx.txt"
    ex_data = load_yaml_file(ex_path)
    ex_files = validate_word_schema(ex_data, yaml_path=ex_path)
    assert ex_files == [
        "extra.docx.assets/page01_01.png",
        "extra.docx.assets/page02_01.png",
    ]


def test_word_mixed_emf_linked_picture_and_floating_chart(word_dynamic_env: dict[str, Path]) -> None:
    mixed_path = word_dynamic_env["mixed_path"]
    out_yaml = word_dynamic_env["base"] / "mixed_out" / "mixed_report.yaml"

    run_converter("word2prompt.vbs", [mixed_path, out_yaml])
    data = load_yaml_file(out_yaml)
    files = validate_word_schema(data, yaml_path=out_yaml)
    assert len(files) == 4, f"Expected 4 exported assets (EMF, linked PNG, floating JPEG, floating chart), got {files}"

    all_shapes = [s for p in data["pages"] for s in p["shapes"]]
    alt_texts = {s.get("alt_text") for s in all_shapes}
    assert {"Floating JPEG", "Inline EMF", "Linked PNG"}.issubset(alt_texts)

    linked = next(s for s in all_shapes if s.get("alt_text") == "Linked PNG")
    assert linked["type"] == "Picture"
    assert "p1.png" in linked["image"].get("link_source", "")

    fchart = next(s for s in all_shapes if s.get("type") == "Chart")
    assert fchart["text"] == "Floating Chart Title"
    assert "inline" not in fchart and "left" in fchart


def test_word_single_file_custom_extension_and_stale_cleanup(word_dynamic_env: dict[str, Path]) -> None:
    in_dir = word_dynamic_env["in_dir"]
    base = word_dynamic_env["base"]

    custom_yaml = base / "single_out" / "doc_export.yaml"
    run_converter("word2prompt.vbs", [in_dir / "sub" / "nested" / "extra.docx", custom_yaml])
    data = load_yaml_file(custom_yaml)
    files = validate_word_schema(data, yaml_path=custom_yaml)
    assert files == [
        "doc_export.assets/page01_01.png",
        "doc_export.assets/page02_01.png",
    ]

    stale_active = custom_yaml.parent / "doc_export.assets" / "stale_99.png"
    stale_active.write_bytes(b"stale")
    run_converter("word2prompt.vbs", [in_dir / "sub" / "nested" / "extra.docx", custom_yaml])
    assert not stale_active.exists()
    assert_valid_png(custom_yaml.parent / "doc_export.assets" / "page01_01.png")

    plain_yaml = base / "single_out" / "plain_doc.yaml"
    stale_plain_dir = base / "single_out" / "plain_doc.assets"
    stale_plain_dir.mkdir(parents=True, exist_ok=True)
    stale_plain_png = stale_plain_dir / "stale_plain.png"
    stale_plain_png.write_bytes(b"stale")
    run_converter("word2prompt.vbs", [in_dir / "plain.docx", plain_yaml])
    assert not stale_plain_png.exists()
    assert not stale_plain_dir.exists()


def test_word_stdout_mode_no_images_and_no_disk_side_effects(word_dynamic_env: dict[str, Path]) -> None:
    in_dir = word_dynamic_env["in_dir"]
    before = set(in_dir.rglob("*"))

    res_single = run_converter("word2prompt.vbs", [in_dir / "sub" / "multipage.docx"])
    header, data = parse_stdout_single(res_single.stdout)
    assert header == "multipage.docx"
    validate_word_schema(data, expect_images=False)
    assert "![Page 1 inline PNG]()" in data["pages"][0]["content"]

    res_dir = run_converter("word2prompt.vbs", [in_dir])
    assert "multipage.docx" in res_dir.stdout
    assert "plain.docx" in res_dir.stdout
    assert "![Page 1 inline PNG]()" in res_dir.stdout
    assert not re.search(r"^\s+image:\s*$", res_dir.stdout, re.M)

    assert set(in_dir.rglob("*")) == before, "Stdout mode modified input directory"


def test_word_broken_linked_picture_graceful_degradation(tmp_path: Path) -> None:
    gone_pic = make_image_file(tmp_path / "gone_word.png", (210, 60, 40))
    ok_pic = make_image_file(tmp_path / "ok_word.png", (40, 90, 210))

    mixed_doc = tmp_path / "mixed_broken.docx"
    only_broken_doc = tmp_path / "only_broken.docx"

    pythoncom.CoInitialize()
    w = win32.DispatchEx("Word.Application")
    w.Visible = False
    w.DisplayAlerts = 0
    try:
        doc1 = w.Documents.Add()
        doc1.Range().Text = "First paragraph.\rSecond paragraph.\r"
        p1_end = doc1.Paragraphs(1).Range
        p1_end.Collapse(0)
        broken_ish = doc1.InlineShapes.AddPicture(str(gone_pic.resolve()), True, False, p1_end)
        broken_ish.AlternativeText = "Missing External Word Pic"

        p2_end = doc1.Paragraphs(2).Range
        p2_end.Collapse(0)
        ok_ish = doc1.InlineShapes.AddPicture(str(ok_pic.resolve()), False, True, p2_end)
        ok_ish.AlternativeText = "Healthy Embedded Word Pic"
        doc1.SaveAs2(str(mixed_doc.resolve()))
        doc1.Close(False)

        doc2 = w.Documents.Add()
        doc2.Range().Text = "Only broken link paragraph.\r"
        d2_end = doc2.Paragraphs(1).Range
        d2_end.Collapse(0)
        only_ish = doc2.InlineShapes.AddPicture(str(gone_pic.resolve()), True, False, d2_end)
        only_ish.AlternativeText = "Only Broken Word Link"
        doc2.SaveAs2(str(only_broken_doc.resolve()))
        doc2.Close(False)
    finally:
        w.Quit()
        w = None
        pythoncom.CoUninitialize()

    # Delete the linked target so the link is broken at extraction time.
    gone_pic.unlink()

    # 1. Mixed document: broken link degrades gracefully while healthy image exports
    mixed_out = tmp_path / "mixed_word_out.yaml"
    res = run_converter("word2prompt.vbs", [mixed_doc, mixed_out], allow_stderr=True)
    assert res.returncode == 0
    assert "Warning:" in res.stderr

    data = load_yaml_file(mixed_out)
    exported = validate_word_schema(data, yaml_path=mixed_out, allow_export_error=True)
    assert exported == ["mixed_word_out.assets/page01_02.png"]

    content = data["pages"][0]["content"]
    assert "![Missing External Word Pic]()" in content
    assert "![Healthy Embedded Word Pic](mixed_word_out.assets/page01_02.png)" in content

    shapes = {s.get("alt_text"): s for s in data["pages"][0]["shapes"]}
    broken = shapes["Missing External Word Pic"]
    assert "file" not in broken["image"]
    assert "gone_word.png" in broken["image"]["export_error"]
    assert "gone_word.png" in broken["image"]["link_source"]

    healthy = shapes["Healthy Embedded Word Pic"]
    assert healthy["image"]["file"] == "mixed_word_out.assets/page01_02.png"

    # 2. All-broken document: exits 0 and leaves no empty .assets directory
    only_out = tmp_path / "only_broken_word.yaml"
    res_only = run_converter("word2prompt.vbs", [only_broken_doc, only_out], allow_stderr=True)
    assert res_only.returncode == 0
    assert "Warning:" in res_only.stderr
    only_data = load_yaml_file(only_out)
    assert validate_word_schema(only_data, yaml_path=only_out, allow_export_error=True) == []
    assert not (tmp_path / "only_broken_word.assets").exists()
