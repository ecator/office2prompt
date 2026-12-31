"""Regression tests for ppt2prompt.vbs (static fixtures + dynamic feature matrix)."""

from __future__ import annotations

import re
from pathlib import Path

import pytest
import pythoncom
import win32com.client as win32
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches

from helpers import (
    PPT_FIXTURES_DIR,
    assert_valid_png,
    create_ignored_files,
    load_yaml_file,
    make_image_bytes,
    make_image_file,
    parse_stdout_single,
    run_converter,
    validate_ppt_schema,
)


# ---------------------------------------------------------------------------
# Static fixtures under tests/ppt/
# ---------------------------------------------------------------------------


@pytest.fixture(scope="module")
def ppt_static_out(tmp_path_factory: pytest.TempPathFactory) -> Path:
    out_dir = tmp_path_factory.mktemp("ppt_static_out")
    run_converter("ppt2prompt.vbs", [PPT_FIXTURES_DIR, out_dir])
    return out_dir


def test_ppt_static_all_fixtures_valid_schema(ppt_static_out: Path) -> None:
    expected_sources = sorted(
        p.name for p in PPT_FIXTURES_DIR.iterdir() if p.suffix.lower() in {".pptx", ".pptm", ".ppt"}
    )
    assert len(expected_sources) >= 5

    for src_name in expected_sources:
        yaml_path = ppt_static_out / f"{src_name}.txt"
        assert yaml_path.exists(), f"Missing output for static fixture: {src_name}"
        data = load_yaml_file(yaml_path)
        validate_ppt_schema(data, yaml_path=yaml_path)


def test_ppt_static_feature_suite_tables_connectors_comments_smartart_chart(ppt_static_out: Path) -> None:
    yaml_path = ppt_static_out / "ppt_feature_suite.pptx.txt"
    data = load_yaml_file(yaml_path)
    exported = validate_ppt_schema(data, yaml_path=yaml_path)

    assert data["presentation"]["title"] == "Office2Prompt Comprehensive PPT Suite"
    assert data["presentation"]["total_slides"] == 5

    # Slide 1: Title, layout, speaker notes
    s1 = data["slides"][0]
    assert s1["title"] == "AI Infrastructure Overview & Roadmap"
    assert s1["layout"] == "Title Slide"
    assert "Welcome stakeholders." in s1["notes"]
    assert "cost optimization." in s1["notes"]

    # Slide 3: Markdown table
    s3_shapes = {s["name"]: s for s in data["slides"][2]["shapes"]}
    assert s3_shapes["SLO_Table"]["type"] == "Table"
    assert "Inference Engine" in s3_shapes["SLO_Table"]["markdown_table"]
    assert "99.999%" in s3_shapes["SLO_Table"]["markdown_table"]

    # Slide 4: Flowchart connectors + comments
    s4 = data["slides"][3]
    conns = {c["name"]: c["direction"] for c in s4["connections"]}
    assert conns == {"Conn_Client_Auth": "forward", "Conn_Auth_Router": "bidirectional"}
    assert len(s4["comments"]) == 2
    assert any("90 days" in c["text"] for c in s4["comments"])

    # Slide 5: SmartArt text extraction + Chart PNG export
    s5_shapes = {s["name"]: s for s in data["slides"][4]["shapes"]}
    assert s5_shapes["PipelineProcessSmartArt"]["type"] == "SmartArt"
    assert "Tokenize & Chunk" in s5_shapes["PipelineProcessSmartArt"]["text"]
    assert s5_shapes["ThroughputGrowthChart"]["type"] == "Chart"
    assert s5_shapes["ThroughputGrowthChart"]["image"]["file"] == "ppt_feature_suite.pptx.assets/slide05_01.png"
    assert exported == ["ppt_feature_suite.pptx.assets/slide05_01.png"]


def test_ppt_static_groups_legacy_ppt_and_chinese_deck(ppt_static_out: Path) -> None:
    # comprehensive_test.pptx: group text + chart PNG export
    comp_path = ppt_static_out / "comprehensive_test.pptx.txt"
    comp = load_yaml_file(comp_path)
    comp_imgs = validate_ppt_schema(comp, yaml_path=comp_path)
    assert comp["slides"][0]["shapes"][0]["type"] == "Group"
    assert "Rectangle in Group" in comp["slides"][0]["shapes"][0]["text"]
    assert "Oval in Group" in comp["slides"][0]["shapes"][0]["text"]
    assert comp_imgs == ["comprehensive_test.pptx.assets/slide02_01.png"]

    # quarterly_review.ppt: legacy binary .ppt format
    qbr = load_yaml_file(ppt_static_out / "quarterly_review.ppt.txt")
    assert qbr["presentation"]["total_slides"] == 1
    assert qbr["slides"][0]["title"] == "Quarterly Business Review"

    # Real-world Chinese filename & content
    cn_path = ppt_static_out / "内存条涨价深度调查.pptx.txt"
    cn = load_yaml_file(cn_path)
    validate_ppt_schema(cn, yaml_path=cn_path)
    assert cn["presentation"]["total_slides"] == 10
    assert any("内存条涨价深度调查" in shp.get("text", "") for shp in cn["slides"][0]["shapes"])


# ---------------------------------------------------------------------------
# Dynamic feature matrix (pictures, charts, groups, directory/stdout/stale)
# ---------------------------------------------------------------------------


@pytest.fixture(scope="module")
def ppt_dynamic_env(tmp_path_factory: pytest.TempPathFactory) -> dict[str, Path]:
    base = tmp_path_factory.mktemp("ppt_dynamic")
    in_dir = base / "in"
    out_dir = base / "out"
    in_dir.mkdir(parents=True, exist_ok=True)

    # 1. deck1.pptx: 3 slides (2 pics with alt_text, 1 chart, 1 group with textbox+pic)
    prs1 = Presentation()
    s1 = prs1.slides.add_slide(prs1.slide_layouts[5])
    s1.shapes.title.text = "Deck1 Slide 1"
    p1 = s1.shapes.add_picture(make_image_bytes((220, 40, 40)), Inches(0.5), Inches(1.5), Inches(2.5))
    p1._element.nvPicPr.cNvPr.set("descr", "Deck1 S1 Pic1")
    p2 = s1.shapes.add_picture(make_image_bytes((40, 180, 40)), Inches(3.5), Inches(1.5), Inches(2.5))
    p2._element.nvPicPr.cNvPr.set("descr", "Deck1 S1 Pic2")

    s2 = prs1.slides.add_slide(prs1.slide_layouts[5])
    s2.shapes.title.text = "Deck1 Slide 2"
    cd = CategoryChartData()
    cd.categories = ["Q1", "Q2"]
    cd.add_series("Rev", (10, 25))
    gf = s2.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1.5), Inches(5), Inches(3.5), cd)
    gf.chart.has_title = True
    gf.chart.chart_title.text_frame.text = "Deck1 Chart"

    s3 = prs1.slides.add_slide(prs1.slide_layouts[6])
    grp = s3.shapes.add_group_shape()
    grp.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1)).text_frame.text = "Group label"
    gp = grp.shapes.add_picture(make_image_bytes((40, 40, 220)), Inches(1), Inches(2), Inches(2))
    gp._element.nvPicPr.cNvPr.set("descr", "Grouped PPT Picture")
    prs1.save(in_dir / "deck1.pptx")

    # 2. sub/deck2.pptx: nested directory
    deck2_path = in_dir / "sub" / "deck2.pptx"
    deck2_path.parent.mkdir(parents=True, exist_ok=True)
    prs2 = Presentation()
    d2s1 = prs2.slides.add_slide(prs2.slide_layouts[5])
    d2s1.shapes.title.text = "Deck2 Slide 1"
    d2s1.shapes.add_picture(make_image_bytes((200, 120, 30)), Inches(1), Inches(1.5), Inches(2.5))
    d2s2 = prs2.slides.add_slide(prs2.slide_layouts[5])
    d2s2.shapes.title.text = "Deck2 Slide 2"
    d2s2.shapes.add_picture(make_image_bytes((30, 180, 200)), Inches(1), Inches(1.5), Inches(2.5))
    prs2.save(deck2_path)

    # 3. plain.pptx: text only
    prs3 = Presentation()
    ps1 = prs3.slides.add_slide(prs3.slide_layouts[1])
    ps1.shapes.title.text = "Plain 1"
    ps1.placeholders[1].text = "Text only slide"
    prs3.save(in_dir / "plain.pptx")

    create_ignored_files(in_dir, ".pptx")
    run_converter("ppt2prompt.vbs", [in_dir, out_dir])
    return {"base": base, "in_dir": in_dir, "out_dir": out_dir}


def test_ppt_directory_mode_images_groups_and_filtering(ppt_dynamic_env: dict[str, Path]) -> None:
    out_dir = ppt_dynamic_env["out_dir"]

    all_out_paths = [str(p) for p in out_dir.rglob("*")]
    assert not any(
        token in p for p in all_out_paths for token in ("~$lock", ".~temp", "scratch.tmp", "ignored", "readme")
    ), f"Ignored file leaked into output: {all_out_paths}"
    assert not (out_dir / "plain.pptx.assets").exists()

    d1_path = out_dir / "deck1.pptx.txt"
    d1_data = load_yaml_file(d1_path)
    d1_files = validate_ppt_schema(d1_data, yaml_path=d1_path)
    assert d1_files == [
        "deck1.pptx.assets/slide01_01.png",
        "deck1.pptx.assets/slide01_02.png",
        "deck1.pptx.assets/slide02_01.png",
        "deck1.pptx.assets/slide03_01.png",
    ]
    # Picture alt_text emitted as alt_text (not text)
    s1_pics = [s for s in d1_data["slides"][0]["shapes"] if s["type"] == "Picture"]
    assert [p["alt_text"] for p in s1_pics] == ["Deck1 S1 Pic1", "Deck1 S1 Pic2"]
    assert all("text" not in p for p in s1_pics)

    # Group preserves text and nests picture under `images`
    s3_grp = d1_data["slides"][2]["shapes"][0]
    assert s3_grp["type"] == "Group"
    assert "Group label" in s3_grp["text"]
    assert s3_grp["images"][0]["alt_text"] == "Grouped PPT Picture"

    d2_path = out_dir / "sub" / "deck2.pptx.txt"
    d2_data = load_yaml_file(d2_path)
    d2_files = validate_ppt_schema(d2_data, yaml_path=d2_path)
    assert d2_files == [
        "deck2.pptx.assets/slide01_01.png",
        "deck2.pptx.assets/slide02_01.png",
    ]


def test_ppt_single_file_custom_extension_and_stale_cleanup(ppt_dynamic_env: dict[str, Path]) -> None:
    in_dir = ppt_dynamic_env["in_dir"]
    base = ppt_dynamic_env["base"]

    custom_yaml = base / "single_out" / "deck_export.yaml"
    run_converter("ppt2prompt.vbs", [in_dir / "deck1.pptx", custom_yaml])
    data = load_yaml_file(custom_yaml)
    files = validate_ppt_schema(data, yaml_path=custom_yaml)
    assert files == [
        "deck_export.assets/slide01_01.png",
        "deck_export.assets/slide01_02.png",
        "deck_export.assets/slide02_01.png",
        "deck_export.assets/slide03_01.png",
    ]

    stale_active = custom_yaml.parent / "deck_export.assets" / "stale_99.png"
    stale_active.write_bytes(b"stale")
    run_converter("ppt2prompt.vbs", [in_dir / "deck1.pptx", custom_yaml])
    assert not stale_active.exists()
    assert_valid_png(custom_yaml.parent / "deck_export.assets" / "slide01_01.png")

    plain_yaml = base / "single_out" / "plain_export.yaml"
    stale_plain_dir = base / "single_out" / "plain_export.assets"
    stale_plain_dir.mkdir(parents=True, exist_ok=True)
    stale_plain_png = stale_plain_dir / "stale_plain.png"
    stale_plain_png.write_bytes(b"stale")
    run_converter("ppt2prompt.vbs", [in_dir / "plain.pptx", plain_yaml])
    assert not stale_plain_png.exists()
    assert not stale_plain_dir.exists()


def test_ppt_stdout_mode_no_images_and_no_disk_side_effects(ppt_dynamic_env: dict[str, Path]) -> None:
    in_dir = ppt_dynamic_env["in_dir"]
    before = set(in_dir.rglob("*"))

    res_single = run_converter("ppt2prompt.vbs", [in_dir / "deck1.pptx"])
    header, data = parse_stdout_single(res_single.stdout)
    assert header == "deck1.pptx"
    validate_ppt_schema(data, expect_images=False)
    assert any(s.get("alt_text") == "Deck1 S1 Pic1" for s in data["slides"][0]["shapes"])

    res_dir = run_converter("ppt2prompt.vbs", [in_dir])
    assert "deck1.pptx" in res_dir.stdout
    assert "plain.pptx" in res_dir.stdout
    assert "Deck1 S1 Pic1" in res_dir.stdout
    assert not re.search(r"^\s+image:\s*$", res_dir.stdout, re.M)

    assert set(in_dir.rglob("*")) == before, "Stdout mode modified input directory"


def test_ppt_broken_linked_picture_graceful_degradation(tmp_path: Path) -> None:
    gone_pic = make_image_file(tmp_path / "gone_ppt.png", (200, 50, 50))
    ok_pic = make_image_file(tmp_path / "ok_ppt.png", (40, 180, 70))

    mixed_deck = tmp_path / "mixed_broken_deck.pptx"
    only_broken_deck = tmp_path / "only_broken_deck.pptx"

    pythoncom.CoInitialize()
    ppt = win32.DispatchEx("PowerPoint.Application")
    try:
        pres1 = ppt.Presentations.Add(False)
        s1 = pres1.Slides.Add(1, 12)  # ppLayoutBlank
        broken_shp = s1.Shapes.AddPicture(str(gone_pic.resolve()), -1, 0, 50, 40, 120, 60)
        broken_shp.AlternativeText = "Missing External PPT Diagram"
        healthy_shp = s1.Shapes.AddPicture(str(ok_pic.resolve()), 0, -1, 50, 160, 120, 60)
        healthy_shp.AlternativeText = "Healthy Embedded PPT Diagram"
        pres1.SaveAs(str(mixed_deck.resolve()))
        pres1.Close()

        pres2 = ppt.Presentations.Add(False)
        s2 = pres2.Slides.Add(1, 12)
        only_shp = s2.Shapes.AddPicture(str(gone_pic.resolve()), -1, 0, 50, 40, 120, 60)
        only_shp.AlternativeText = "Only Broken PPT Link"
        pres2.SaveAs(str(only_broken_deck.resolve()))
        pres2.Close()
    finally:
        ppt.Quit()
        ppt = None
        pythoncom.CoUninitialize()

    # Delete the linked target so the link is broken at extraction time.
    gone_pic.unlink()

    # 1. Mixed slide: broken link emits export_error + Warning while sibling picture still exports
    mixed_out = tmp_path / "mixed_ppt_out.yaml"
    res = run_converter("ppt2prompt.vbs", [mixed_deck, mixed_out], allow_stderr=True)
    assert res.returncode == 0
    assert "Warning:" in res.stderr

    data = load_yaml_file(mixed_out)
    exported = validate_ppt_schema(data, yaml_path=mixed_out, allow_export_error=True)
    assert exported == ["mixed_ppt_out.assets/slide01_02.png"]

    shapes = {s.get("alt_text"): s for s in data["slides"][0]["shapes"]}
    broken = shapes["Missing External PPT Diagram"]
    assert broken["type"] == "LinkedPicture"
    assert "file" not in broken["image"]
    assert "gone_ppt.png" in broken["image"]["export_error"]
    assert "gone_ppt.png" in broken["image"]["link_source"]

    healthy = shapes["Healthy Embedded PPT Diagram"]
    assert healthy["image"]["file"] == "mixed_ppt_out.assets/slide01_02.png"

    # 2. All-broken presentation: exits 0 and removes empty .assets directory
    only_out = tmp_path / "only_broken_ppt.yaml"
    res_only = run_converter("ppt2prompt.vbs", [only_broken_deck, only_out], allow_stderr=True)
    assert res_only.returncode == 0
    assert "Warning:" in res_only.stderr
    only_data = load_yaml_file(only_out)
    assert validate_ppt_schema(only_data, yaml_path=only_out, allow_export_error=True) == []
    assert not (tmp_path / "only_broken_ppt.assets").exists()
