"""CLI validation, exit codes, and Office COM lifecycle regression tests."""

from __future__ import annotations

import gc
from pathlib import Path

import docx
import pytest
import pythoncom
import win32com.client as win32
from openpyxl import Workbook
from PIL import Image as PilImage
from pptx import Presentation

from helpers import (
    assert_valid_png,
    get_office_pids,
    load_yaml_file,
    make_image_file,
    parse_stdout_single,
    run_converter,
    validate_excel_schema,
    validate_ppt_schema,
    validate_word_schema,
    wait_for_no_new_office_processes,
)

ALL_SCRIPTS = [
    ("excel2prompt.vbs", ".xlsx", "EXCEL.EXE"),
    ("ppt2prompt.vbs", ".pptx", "POWERPNT.EXE"),
    ("word2prompt.vbs", ".docx", "WINWORD.EXE"),
]


@pytest.mark.parametrize("script_name,ext,proc_name", ALL_SCRIPTS)
def test_cli_missing_and_excess_arguments(script_name: str, ext: str, proc_name: str) -> None:
    res_zero = run_converter(script_name, [], expect_success=False)
    assert res_zero.returncode != 0
    assert "Usage:" in res_zero.stderr

    res_three = run_converter(script_name, ["a", "b", "c"], expect_success=False)
    assert res_three.returncode != 0
    assert "Usage:" in res_three.stderr


@pytest.mark.parametrize("script_name,ext,proc_name", ALL_SCRIPTS)
def test_cli_rejects_missing_temp_and_unsupported_files(
    tmp_path: Path, script_name: str, ext: str, proc_name: str
) -> None:
    baseline = get_office_pids((proc_name,))

    missing = tmp_path / f"does_not_exist{ext}"
    res_missing = run_converter(script_name, [missing], expect_success=False)
    assert res_missing.returncode != 0
    assert res_missing.stderr.strip() != ""
    wait_for_no_new_office_processes(baseline, (proc_name,))

    lock_file = tmp_path / f"~$locked{ext}"
    lock_file.write_text("dummy lock", encoding="utf-8")
    res_lock = run_converter(script_name, [lock_file], expect_success=False)
    assert res_lock.returncode != 0
    assert res_lock.stderr.strip() != ""
    wait_for_no_new_office_processes(baseline, (proc_name,))

    wrong_ext = tmp_path / "unsupported.txt"
    wrong_ext.write_text("plain text", encoding="utf-8")
    res_wrong = run_converter(script_name, [wrong_ext], expect_success=False)
    assert res_wrong.returncode != 0
    assert res_wrong.stderr.strip() != ""
    wait_for_no_new_office_processes(baseline, (proc_name,))


def _create_minimal_office_file(path: Path, ext: str) -> Path:
    if ext == ".xlsx":
        wb = Workbook()
        wb.active["A1"] = "Sample"
        wb.save(path)
    elif ext == ".pptx":
        prs = Presentation()
        prs.slides.add_slide(prs.slide_layouts[6])
        prs.save(path)
    elif ext == ".docx":
        doc = docx.Document()
        doc.add_paragraph("Sample")
        doc.save(path)
    else:
        raise ValueError(f"Unsupported extension: {ext}")
    return path


@pytest.mark.parametrize("script_name,ext,proc_name", ALL_SCRIPTS)
def test_cli_rejects_input_output_type_mismatches(
    tmp_path: Path, script_name: str, ext: str, proc_name: str
) -> None:
    baseline = get_office_pids((proc_name,))

    in_dir = tmp_path / "input_dir"
    in_dir.mkdir()
    existing_file = tmp_path / "existing_output.yaml"
    existing_file.write_text("sentinel", encoding="utf-8")

    # 1. Directory input + existing file output -> must fail without overwriting file
    res_dir_to_file = run_converter(script_name, [in_dir, existing_file], expect_success=False)
    assert res_dir_to_file.returncode != 0
    assert "directory" in res_dir_to_file.stderr.lower()
    assert existing_file.read_text(encoding="utf-8") == "sentinel"
    wait_for_no_new_office_processes(baseline, (proc_name,))

    # 2. Single file input + existing directory output -> must fail without writing inside dir
    single_file = _create_minimal_office_file(tmp_path / f"valid_single{ext}", ext)
    existing_dir = tmp_path / "existing_out_dir"
    existing_dir.mkdir()

    res_file_to_dir = run_converter(script_name, [single_file, existing_dir], expect_success=False)
    assert res_file_to_dir.returncode != 0
    assert "file" in res_file_to_dir.stderr.lower()
    assert list(existing_dir.iterdir()) == []
    wait_for_no_new_office_processes(baseline, (proc_name,))


def test_assert_valid_png_rejects_blank_white_and_transparent_images(tmp_path: Path) -> None:
    good_png = make_image_file(tmp_path / "good.png", (200, 40, 40))
    assert_valid_png(good_png)

    white_png = tmp_path / "blank_white.png"
    PilImage.new("RGB", (120, 60), (255, 255, 255)).save(white_png, "PNG")
    with pytest.raises(AssertionError, match="blank or uniform single-color"):
        assert_valid_png(white_png)

    solid_png = tmp_path / "solid_gray.png"
    PilImage.new("RGB", (120, 60), (128, 128, 128)).save(solid_png, "PNG")
    with pytest.raises(AssertionError, match="blank or uniform single-color"):
        assert_valid_png(solid_png)

    transparent_png = tmp_path / "transparent.png"
    tr = PilImage.new("RGBA", (120, 60), (20, 40, 60, 0))
    tr.paste((200, 100, 50, 0), (0, 0, 60, 30))
    tr.save(transparent_png, "PNG")
    with pytest.raises(AssertionError, match="completely transparent"):
        assert_valid_png(transparent_png)


def test_schema_validators_reject_unknown_keys_and_empty_optional_fields() -> None:
    valid_excel = {
        "workbook": {"title": "", "author": "", "total_sheets": 1},
        "sheets": [
            {
                "name": "S1",
                "index": 1,
                "used_range": "A1",
                "cells": {"A1": 1},
                "shapes": [
                    {"name": "Pic1", "type": "Picture", "left": 0.0, "top": 0.0, "width": 10.0, "height": 10.0}
                ],
                "connections": [],
            }
        ],
    }
    validate_excel_schema(valid_excel, expect_images=False)

    with pytest.raises(AssertionError, match="Unexpected extra keys"):
        validate_excel_schema({**valid_excel, "extra": 1}, expect_images=False)

    bad_pic_text = {
        **valid_excel,
        "sheets": [
            {
                **valid_excel["sheets"][0],
                "shapes": [
                    {
                        "name": "Pic1",
                        "type": "Picture",
                        "text": "should be alt_text",
                        "left": 0.0,
                        "top": 0.0,
                        "width": 10.0,
                        "height": 10.0,
                    }
                ],
            }
        ],
    }
    with pytest.raises(AssertionError, match="alt_text instead of text"):
        validate_excel_schema(bad_pic_text, expect_images=False)

    bad_empty_opt = {
        "presentation": {"title": "", "author": "", "total_slides": 1, "slide_width": 960.0, "slide_height": 540.0},
        "slides": [
            {
                "slide": 1,
                "title": "",
                "layout": "Blank",
                "notes": "",
                "shapes": [
                    {
                        "name": "Pic1",
                        "type": "Picture",
                        "alt_text": "   ",
                        "left": 0.0,
                        "top": 0.0,
                        "width": 10.0,
                        "height": 10.0,
                    }
                ],
                "connections": [],
                "comments": [],
            }
        ],
    }
    with pytest.raises(AssertionError, match="non-empty string"):
        validate_ppt_schema(bad_empty_opt, expect_images=False)

    bad_inline_false = {
        "document": {"title": "", "author": "", "total_pages": 1},
        "pages": [
            {
                "page": 1,
                "header": "",
                "footer": "",
                "content": "Hi",
                "shapes": [
                    {
                        "name": "Box1",
                        "type": "Rectangle",
                        "inline": False,
                        "left": 0.0,
                        "top": 0.0,
                        "width": 10.0,
                        "height": 10.0,
                    }
                ],
                "connections": [],
                "footnotes": [],
                "comments": [],
            }
        ],
    }
    with pytest.raises(AssertionError, match="only be emitted when True"):
        validate_word_schema(bad_inline_false, expect_images=False)


def _acquire_com_app(prog_id: str):
    """Attach to an existing Office COM instance if running, else launch a temporary one."""
    try:
        app = win32.GetActiveObject(prog_id)
        return app, True
    except Exception:
        app = win32.DispatchEx(prog_id)
        app.Visible = True
        return app, False


def test_excel_reuses_active_instance_and_open_workbook(tmp_path: Path) -> None:
    wb_path = tmp_path / "active_reuse_book.xlsx"
    wb_src = Workbook()
    ws = wb_src.active
    ws.title = "ActiveSheet"
    ws["A1"] = "OpenWorkbookSentinel"
    ws["B2"] = 2026
    wb_src.save(wb_path)

    pythoncom.CoInitialize()
    app = None
    opened_wb = None
    was_running = False
    try:
        app, was_running = _acquire_com_app("Excel.Application")
        opened_wb = app.Workbooks.Open(str(wb_path.resolve()), 0, True)

        # 1. Lookup by full path -> file output
        out_yaml = tmp_path / "active_out.yaml"
        run_converter("excel2prompt.vbs", [wb_path, out_yaml])
        data = load_yaml_file(out_yaml)
        validate_excel_schema(data, yaml_path=out_yaml)
        assert data["sheets"][0]["cells"]["A1"] == "OpenWorkbookSentinel"
        assert data["sheets"][0]["cells"]["B2"] == 2026

        # 2. Lookup by filename only -> stdout mode
        res_stdout = run_converter("excel2prompt.vbs", [wb_path.name])
        header, stdout_data = parse_stdout_single(res_stdout.stdout)
        assert header == wb_path.name
        validate_excel_schema(stdout_data, expect_images=False)
        assert stdout_data["sheets"][0]["cells"]["A1"] == "OpenWorkbookSentinel"

        # Verify workbook is still open and Excel application was NOT closed.
        open_names = [wb.Name for wb in app.Workbooks]
        assert wb_path.name in open_names, f"Open workbook was unexpectedly closed: {open_names}"
    finally:
        if opened_wb is not None:
            try:
                opened_wb.Close(False)
            except Exception:
                pass
            opened_wb = None
        gc.collect()
        if app is not None and not was_running:
            try:
                app.Quit()
            except Exception:
                pass
        app = None
        gc.collect()
        pythoncom.CoUninitialize()


def test_ppt_reuses_active_instance_and_open_presentation(tmp_path: Path) -> None:
    ppt_path = tmp_path / "active_reuse_deck.pptx"
    prs = Presentation()
    s1 = prs.slides.add_slide(prs.slide_layouts[5])
    s1.shapes.title.text = "OpenPresentationSentinel"
    prs.save(ppt_path)

    pythoncom.CoInitialize()
    app = None
    opened_pres = None
    was_running = False
    try:
        app, was_running = _acquire_com_app("PowerPoint.Application")
        opened_pres = app.Presentations.Open(str(ppt_path.resolve()), True, False, True)

        # 1. Lookup by full path -> file output
        out_yaml = tmp_path / "active_ppt.yaml"
        run_converter("ppt2prompt.vbs", [ppt_path, out_yaml])
        data = load_yaml_file(out_yaml)
        validate_ppt_schema(data, yaml_path=out_yaml)
        assert data["slides"][0]["title"] == "OpenPresentationSentinel"

        # 2. Lookup by filename only -> stdout mode
        res_stdout = run_converter("ppt2prompt.vbs", [ppt_path.name])
        header, stdout_data = parse_stdout_single(res_stdout.stdout)
        assert header == ppt_path.name
        validate_ppt_schema(stdout_data, expect_images=False)
        assert stdout_data["slides"][0]["title"] == "OpenPresentationSentinel"

        # Verify presentation is still open and PowerPoint was NOT closed.
        open_names = [p.Name for p in app.Presentations]
        assert ppt_path.name in open_names, f"Open presentation was unexpectedly closed: {open_names}"
    finally:
        if opened_pres is not None:
            try:
                opened_pres.Saved = True
                opened_pres.Close()
            except Exception:
                pass
            opened_pres = None
        gc.collect()
        if app is not None and not was_running:
            try:
                app.Quit()
            except Exception:
                pass
        app = None
        gc.collect()
        pythoncom.CoUninitialize()


def test_word_reuses_active_instance_and_open_document(tmp_path: Path) -> None:
    doc_path = tmp_path / "active_reuse_doc.docx"
    d = docx.Document()
    d.add_heading("OpenDocumentSentinel", level=1)
    d.add_paragraph("Body verified while document remains open.")
    d.save(doc_path)

    pythoncom.CoInitialize()
    app = None
    opened_doc = None
    was_running = False
    try:
        app, was_running = _acquire_com_app("Word.Application")
        opened_doc = app.Documents.Open(str(doc_path.resolve()), False, True, False)

        # 1. Lookup by full path -> file output
        out_yaml = tmp_path / "active_word.yaml"
        run_converter("word2prompt.vbs", [doc_path, out_yaml])
        data = load_yaml_file(out_yaml)
        validate_word_schema(data, yaml_path=out_yaml)
        assert "OpenDocumentSentinel" in data["pages"][0]["content"]

        # 2. Lookup by filename only -> stdout mode
        res_stdout = run_converter("word2prompt.vbs", [doc_path.name])
        header, stdout_data = parse_stdout_single(res_stdout.stdout)
        assert header == doc_path.name
        validate_word_schema(stdout_data, expect_images=False)
        assert "OpenDocumentSentinel" in stdout_data["pages"][0]["content"]

        # Verify document is still open and Word was NOT closed.
        open_names = [doc_item.Name for doc_item in app.Documents]
        assert doc_path.name in open_names, f"Open document was unexpectedly closed: {open_names}"
    finally:
        if opened_doc is not None:
            try:
                opened_doc.Close(False)
            except Exception:
                pass
            opened_doc = None
        gc.collect()
        if app is not None and not was_running:
            try:
                app.Quit()
            except Exception:
                pass
        app = None
        gc.collect()
        pythoncom.CoUninitialize()


def test_excel_preserves_bystander_open_workbook_when_converting_disk_file(tmp_path: Path) -> None:
    bystander_path = tmp_path / "bystander_keep_open.xlsx"
    wb_a = Workbook()
    wb_a.active["A1"] = "BystanderWorkbook"
    wb_a.save(bystander_path)

    target_path = tmp_path / "disk_target_convert.xlsx"
    wb_b = Workbook()
    wb_b.active["A1"] = "DiskTargetWorkbook"
    wb_b.save(target_path)

    pythoncom.CoInitialize()
    app = None
    bystander_wb = None
    was_running = False
    try:
        app, was_running = _acquire_com_app("Excel.Application")
        bystander_wb = app.Workbooks.Open(str(bystander_path.resolve()), 0, True)

        out_yaml = tmp_path / "disk_target_excel.yaml"
        run_converter("excel2prompt.vbs", [target_path, out_yaml])
        data = load_yaml_file(out_yaml)
        validate_excel_schema(data, yaml_path=out_yaml)
        assert data["sheets"][0]["cells"]["A1"] == "DiskTargetWorkbook"

        open_names = [wb.Name for wb in app.Workbooks]
        assert bystander_path.name in open_names, f"Bystander workbook was closed: {open_names}"
        assert target_path.name not in open_names, f"Converted disk workbook was left open: {open_names}"
    finally:
        if bystander_wb is not None:
            try:
                bystander_wb.Close(False)
            except Exception:
                pass
            bystander_wb = None
        gc.collect()
        if app is not None and not was_running:
            try:
                app.Quit()
            except Exception:
                pass
        app = None
        gc.collect()
        pythoncom.CoUninitialize()


def test_ppt_preserves_bystander_open_presentation_when_converting_disk_file(tmp_path: Path) -> None:
    bystander_path = tmp_path / "bystander_keep_open.pptx"
    prs_a = Presentation()
    prs_a.slides.add_slide(prs_a.slide_layouts[5]).shapes.title.text = "BystanderPresentation"
    prs_a.save(bystander_path)

    target_path = tmp_path / "disk_target_convert.pptx"
    prs_b = Presentation()
    prs_b.slides.add_slide(prs_b.slide_layouts[5]).shapes.title.text = "DiskTargetPresentation"
    prs_b.save(target_path)

    pythoncom.CoInitialize()
    app = None
    bystander_pres = None
    was_running = False
    try:
        app, was_running = _acquire_com_app("PowerPoint.Application")
        bystander_pres = app.Presentations.Open(str(bystander_path.resolve()), True, False, True)

        out_yaml = tmp_path / "disk_target_ppt.yaml"
        run_converter("ppt2prompt.vbs", [target_path, out_yaml])
        data = load_yaml_file(out_yaml)
        validate_ppt_schema(data, yaml_path=out_yaml)
        assert data["slides"][0]["title"] == "DiskTargetPresentation"

        open_names = [p.Name for p in app.Presentations]
        assert bystander_path.name in open_names, f"Bystander presentation was closed: {open_names}"
        assert target_path.name not in open_names, f"Converted disk presentation was left open: {open_names}"
    finally:
        if bystander_pres is not None:
            try:
                bystander_pres.Saved = True
                bystander_pres.Close()
            except Exception:
                pass
            bystander_pres = None
        gc.collect()
        if app is not None and not was_running:
            try:
                app.Quit()
            except Exception:
                pass
        app = None
        gc.collect()
        pythoncom.CoUninitialize()


def test_word_preserves_bystander_open_document_when_converting_disk_file(tmp_path: Path) -> None:
    bystander_path = tmp_path / "bystander_keep_open.docx"
    doc_a = docx.Document()
    doc_a.add_paragraph("BystanderDocumentSentinel")
    doc_a.save(bystander_path)

    target_path = tmp_path / "disk_target_convert.docx"
    doc_b = docx.Document()
    doc_b.add_paragraph("DiskTargetDocumentSentinel")
    doc_b.save(target_path)

    pythoncom.CoInitialize()
    app = None
    bystander_doc = None
    was_running = False
    try:
        app, was_running = _acquire_com_app("Word.Application")
        bystander_doc = app.Documents.Open(str(bystander_path.resolve()), False, True, False)

        out_yaml = tmp_path / "disk_target_word.yaml"
        run_converter("word2prompt.vbs", [target_path, out_yaml])
        data = load_yaml_file(out_yaml)
        validate_word_schema(data, yaml_path=out_yaml)
        assert "DiskTargetDocumentSentinel" in data["pages"][0]["content"]

        open_names = [d.Name for d in app.Documents]
        assert bystander_path.name in open_names, f"Bystander document was closed: {open_names}"
        assert target_path.name not in open_names, f"Converted disk document was left open: {open_names}"
    finally:
        if bystander_doc is not None:
            try:
                bystander_doc.Close(False)
            except Exception:
                pass
            bystander_doc = None
        gc.collect()
        if app is not None and not was_running:
            try:
                app.Quit()
            except Exception:
                pass
        app = None
        gc.collect()
        pythoncom.CoUninitialize()
