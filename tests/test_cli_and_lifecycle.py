"""CLI validation, exit codes, and Office COM lifecycle regression tests."""

from __future__ import annotations

import gc
from pathlib import Path

import docx
import pytest
import pythoncom
import win32com.client as win32
from openpyxl import Workbook
from pptx import Presentation

from helpers import (
    get_office_pids,
    load_yaml_file,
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
