"""Shared helpers, schema validators, and COM utilities for office2prompt tests."""

from __future__ import annotations

import csv
import io
import re
import subprocess
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import yaml
from PIL import Image as PilImage

TESTS_DIR = Path(__file__).resolve().parent
REPO_ROOT = TESTS_DIR.parent
SCRIPTS_DIR = REPO_ROOT / "skills" / "office2prompt" / "scripts"
EXCEL_FIXTURES_DIR = TESTS_DIR / "excel"
PPT_FIXTURES_DIR = TESTS_DIR / "ppt"
WORD_FIXTURES_DIR = TESTS_DIR / "word"

OFFICE_PROCESS_NAMES = ("EXCEL.EXE", "POWERPNT.EXE", "WINWORD.EXE")

_CELL_ADDR_RE = re.compile(r"^[A-Z]+[1-9][0-9]*$")
_VALID_DIRECTIONS = {"forward", "backward", "bidirectional", "none", "undirected"}


@dataclass
class ConverterResult:
    returncode: int
    stdout: str
    stderr: str
    stdout_bytes: bytes
    stderr_bytes: bytes


def _decode_console_bytes(data: bytes) -> str:
    """Decode cscript console output (UTF-8 first, falling back to system ANSI/OEM)."""
    try:
        return data.decode("utf-8")
    except UnicodeDecodeError:
        return data.decode("mbcs", errors="replace")


def run_converter(
    script_name: str,
    args: list[str | Path],
    *,
    expect_success: bool = True,
    allow_stderr: bool = False,
    timeout: int = 180,
) -> ConverterResult:
    """Invoke a VBScript converter via cscript //Nologo."""
    script_path = SCRIPTS_DIR / script_name
    assert script_path.exists(), f"Converter script not found: {script_path}"

    cmd = ["cscript", "//Nologo", str(script_path), *(str(a) for a in args)]
    proc = subprocess.run(cmd, capture_output=True, timeout=timeout)

    res = ConverterResult(
        returncode=proc.returncode,
        stdout=_decode_console_bytes(proc.stdout),
        stderr=_decode_console_bytes(proc.stderr),
        stdout_bytes=proc.stdout,
        stderr_bytes=proc.stderr,
    )

    if expect_success:
        if res.returncode != 0 or (not allow_stderr and res.stderr.strip()):
            raise AssertionError(
                f"{script_name} failed (rc={res.returncode})\n"
                f"ARGS: {args}\n"
                f"STDERR:\n{res.stderr}\n"
                f"STDOUT (first 800 chars):\n{res.stdout[:800]}"
            )
    return res


def get_office_pids(apps: tuple[str, ...] = OFFICE_PROCESS_NAMES) -> dict[str, set[int]]:
    """Return currently running PIDs for each Microsoft Office executable."""
    targets = {name.upper(): set() for name in apps}
    proc = subprocess.run(
        ["tasklist", "/FO", "CSV", "/NH"],
        capture_output=True,
        text=True,
        encoding="mbcs",
        errors="replace",
        check=True,
    )
    reader = csv.reader(io.StringIO(proc.stdout))
    for row in reader:
        if len(row) < 2:
            continue
        image_name = row[0].strip().upper()
        if image_name in targets:
            try:
                targets[image_name].add(int(row[1].strip()))
            except ValueError:
                pass
    return targets


def wait_for_no_new_office_processes(
    baseline: dict[str, set[int]],
    apps: tuple[str, ...] = OFFICE_PROCESS_NAMES,
    timeout: float = 10.0,
) -> None:
    """Poll briefly until no Office process started after `baseline` remains running."""
    deadline = time.monotonic() + timeout
    leaked: dict[str, list[int]] = {}
    while True:
        current = get_office_pids(apps)
        leaked = {
            app: sorted(current[app] - baseline.get(app, set()))
            for app in apps
            if current[app] - baseline.get(app, set())
        }
        if not leaked:
            return
        if time.monotonic() >= deadline:
            raise AssertionError(f"Orphaned Office processes remained after script exit: {leaked}")
        time.sleep(0.25)


def make_image_file(
    path: Path,
    color: tuple[int, int, int],
    fmt: str = "PNG",
    size: tuple[int, int] = (200, 120),
) -> Path:
    """Create a synthetic raster image file in the requested format."""
    path.parent.mkdir(parents=True, exist_ok=True)
    im = PilImage.new("RGB", size, color)
    im.paste((255 - color[0], 255 - color[1], 255 - color[2]), (0, 0, size[0] // 2, size[1] // 2))
    if fmt.upper() == "GIF":
        im = im.convert("P")
    im.save(path, fmt)
    return path


def make_image_bytes(
    color: tuple[int, int, int],
    fmt: str = "PNG",
    size: tuple[int, int] = (200, 120),
) -> io.BytesIO:
    """Create a synthetic raster image in memory."""
    buf = io.BytesIO()
    im = PilImage.new("RGB", size, color)
    im.paste((255 - color[0], 255 - color[1], 255 - color[2]), (0, 0, size[0] // 2, size[1] // 2))
    im.save(buf, fmt)
    buf.seek(0)
    return buf


def make_emf_file(path: Path) -> Path:
    """Create a synthetic Windows Enhanced Metafile (.emf) using built-in System.Drawing."""
    path.parent.mkdir(parents=True, exist_ok=True)
    escaped = str(path.resolve()).replace("'", "''")
    ps = (
        "Add-Type -AssemblyName System.Drawing; "
        "$g0 = [System.Drawing.Graphics]::FromHwnd([IntPtr]::Zero); "
        "$dc = $g0.GetHdc(); "
        f"$m = New-Object System.Drawing.Imaging.Metafile('{escaped}', $dc); "
        "$g0.ReleaseHdc($dc); "
        "$g = [System.Drawing.Graphics]::FromImage($m); "
        "$g.FillRectangle([System.Drawing.Brushes]::ForestGreen, 0, 0, 120, 60); "
        "$g.FillRectangle([System.Drawing.Brushes]::Gold, 0, 0, 60, 30); "
        "$g.Dispose(); $m.Dispose(); $g0.Dispose()"
    )
    subprocess.run(["powershell", "-NoProfile", "-Command", ps], check=True)
    assert path.exists() and path.stat().st_size > 0, f"Failed to generate EMF: {path}"
    return path


def create_ignored_files(base_dir: Path, ext: str) -> None:
    """Populate lock/temporary files and hidden dot-directories that must be skipped."""
    base_dir.mkdir(parents=True, exist_ok=True)
    (base_dir / f"~$lock{ext}").write_text("office lock file", encoding="utf-8")
    (base_dir / f".~temp{ext}").write_text("temp lock file", encoding="utf-8")
    (base_dir / "scratch.tmp").write_text("temporary artifact", encoding="utf-8")
    (base_dir / "readme.txt").write_text("non-office file", encoding="utf-8")
    git_dir = base_dir / ".git"
    git_dir.mkdir(parents=True, exist_ok=True)
    (git_dir / f"ignored{ext}").write_text("hidden dir file", encoding="utf-8")


def assert_valid_png(png_path: Path, *, check_non_blank: bool = True) -> None:
    """Assert that `png_path` exists, has PNG magic bytes, opens cleanly, and is not blank."""
    assert png_path.exists(), f"Missing exported PNG: {png_path}"
    raw = png_path.read_bytes()
    assert raw[:8] == b"\x89PNG\r\n\x1a\n", f"Invalid PNG header in {png_path}"
    with PilImage.open(png_path) as im:
        im.verify()
    with PilImage.open(png_path) as im:
        w, h = im.size
        assert w > 0 and h > 0, f"Invalid PNG dimensions {w}x{h} in {png_path}"
        if check_non_blank:
            rgba = im.convert("RGBA")
            _, alpha_max = rgba.getextrema()[3]
            assert alpha_max > 0, f"Exported PNG is completely transparent in {png_path}"
            # Composite onto white so transparent noise cannot masquerade as visual content.
            white_bg = PilImage.new("RGBA", rgba.size, (255, 255, 255, 255))
            composited = PilImage.alpha_composite(white_bg, rgba).convert("RGB")
            colors = composited.getcolors(maxcolors=16)
            assert colors is None or len(colors) >= 2, (
                f"Exported PNG appears blank or uniform single-color ({colors}) in {png_path}"
            )


def load_yaml_file(path: Path) -> dict[str, Any]:
    """Read a UTF-8 YAML output file and assert it parses into a mapping."""
    text = path.read_text(encoding="utf-8")
    data = yaml.safe_load(text)
    assert isinstance(data, dict), f"YAML root in {path} is not a mapping: {type(data)}"
    return data


def parse_stdout_single(stdout_text: str) -> tuple[str, dict[str, Any]]:
    """Split single-file stdout into (header_filename, parsed_yaml)."""
    lines = stdout_text.splitlines()
    assert len(lines) >= 2, f"Expected header line + YAML body in stdout, got:\n{stdout_text}"
    header = lines[0].strip()
    body = "\n".join(lines[1:])
    data = yaml.safe_load(body)
    assert isinstance(data, dict), f"Stdout YAML body did not parse as mapping:\n{body[:500]}"
    return header, data


def _is_number(val: Any) -> bool:
    return isinstance(val, (int, float)) and not isinstance(val, bool)


def _assert_keys(
    mapping: Any,
    *,
    required: set[str],
    optional: set[str] | frozenset[str] = frozenset(),
    ctx: str,
) -> None:
    """Assert `mapping` is a dict containing all `required` keys and only allowed keys."""
    assert isinstance(mapping, dict), f"Expected mapping ({ctx}), got {type(mapping)}"
    actual = set(mapping.keys())
    missing = required - actual
    extra = actual - (required | set(optional))
    assert not missing, f"Missing required keys {sorted(missing)} ({ctx}): {sorted(actual)}"
    assert not extra, f"Unexpected extra keys {sorted(extra)} ({ctx}): {sorted(actual)}"


def _assert_optional_non_empty_str(mapping: dict[str, Any], key: str, ctx: str) -> None:
    """Assert that if optional `key` is present in `mapping`, it is a non-empty string."""
    if key in mapping:
        val = mapping[key]
        assert isinstance(val, str) and val.strip() != "", (
            f"Optional key `{key}` must be a non-empty string when present ({ctx}): {val!r}"
        )


def _validate_image_block(
    image: Any,
    *,
    scope_prefix: str,
    scope_index: int,
    yaml_path: Path | None,
    expect_images: bool,
    allow_export_error: bool = False,
    context: str,
) -> str | None:
    if not expect_images:
        raise AssertionError(f"Unexpected `image` block in stdout mode ({context}): {image}")

    _assert_keys(
        image,
        required=set(),
        optional={"file", "link_source", "export_error"},
        ctx=f"{context} image",
    )
    _assert_optional_non_empty_str(image, "link_source", f"{context} image")

    has_file = "file" in image
    has_err = "export_error" in image
    if not allow_export_error:
        assert not has_err, f"Unexpected image export_error ({context}): {image}"
        assert has_file, f"Missing `image.file` ({context}): {image}"
    else:
        assert has_file ^ has_err, (
            f"`image` must contain exactly one of `file` or `export_error` ({context}): {image}"
        )
        if has_err:
            _assert_optional_non_empty_str(image, "export_error", f"{context} image")
            return None

    rel = image.get("file")
    assert isinstance(rel, str) and rel, f"Missing `image.file` ({context}): {image}"
    assert "\\" not in rel, f"`image.file` must use forward slashes ({context}): {rel}"

    pattern = rf"^[^/]+\.assets/{scope_prefix}{scope_index:02d}_[0-9]{{2,}}\.png$"
    assert re.match(pattern, rel), f"`image.file` does not match {pattern} ({context}): {rel}"

    if yaml_path is not None:
        expected_assets_name = f"{yaml_path.stem}.assets"
        assert rel.startswith(f"{expected_assets_name}/"), (
            f"`image.file` should live under {expected_assets_name}/ ({context}): {rel}"
        )
        assert_valid_png(yaml_path.parent / rel)

    return rel


def validate_excel_schema(
    data: dict[str, Any],
    *,
    yaml_path: Path | None = None,
    expect_images: bool = True,
    allow_export_error: bool = False,
) -> list[str]:
    """Validate Excel YAML output against docs/excel_output_format.md and return exported PNG paths."""
    exported_files: list[str] = []

    _assert_keys(data, required={"workbook", "sheets"}, ctx="excel root")
    wb = data["workbook"]
    sheets = data["sheets"]
    _assert_keys(wb, required={"title", "author", "total_sheets"}, ctx="workbook")
    assert isinstance(sheets, list)
    assert isinstance(wb.get("title"), str)
    assert isinstance(wb.get("author"), str)
    assert isinstance(wb.get("total_sheets"), int)
    assert wb["total_sheets"] == len(sheets), (
        f"total_sheets ({wb['total_sheets']}) != len(sheets) ({len(sheets)})"
    )

    for expected_idx, sheet in enumerate(sheets, start=1):
        ctx = f"sheet {expected_idx} ({sheet.get('name') if isinstance(sheet, dict) else sheet})"
        _assert_keys(
            sheet,
            required={"name", "index", "used_range", "cells", "shapes", "connections"},
            ctx=ctx,
        )
        assert isinstance(sheet.get("name"), str) and sheet["name"], f"Missing sheet name ({ctx})"
        assert sheet.get("index") == expected_idx, f"Sheet index mismatch ({ctx}): {sheet.get('index')}"
        assert isinstance(sheet.get("used_range"), str) and sheet["used_range"], f"Missing used_range ({ctx})"

        cells = sheet.get("cells")
        assert isinstance(cells, dict), f"`cells` must be a mapping ({ctx})"
        for addr, val in cells.items():
            assert isinstance(addr, str) and _CELL_ADDR_RE.match(addr), f"Invalid cell address ({ctx}): {addr}"
            assert val is not None, f"Null cell must be omitted ({ctx} {addr})"
            if isinstance(val, str):
                assert val.strip() != "", f"Empty/whitespace string cell must be omitted ({ctx} {addr})"

        shapes = sheet.get("shapes")
        assert isinstance(shapes, list), f"`shapes` must be a list ({ctx})"
        for shp in shapes:
            _validate_excel_shape(
                shp,
                sheet_idx=expected_idx,
                yaml_path=yaml_path,
                expect_images=expect_images,
                allow_export_error=allow_export_error,
                exported_files=exported_files,
                ctx=ctx,
            )

        conns = sheet.get("connections")
        assert isinstance(conns, list), f"`connections` must be a list ({ctx})"
        for conn in conns:
            _assert_keys(conn, required={"name", "begin", "end", "direction"}, ctx=f"{ctx} connection")
            assert isinstance(conn.get("name"), str) and conn["name"]
            assert isinstance(conn.get("begin"), str) and conn["begin"]
            assert isinstance(conn.get("end"), str) and conn["end"]
            assert conn.get("direction") in _VALID_DIRECTIONS, f"Unexpected direction: {conn}"

    return exported_files


def _validate_excel_shape(
    shp: dict[str, Any],
    *,
    sheet_idx: int,
    yaml_path: Path | None,
    expect_images: bool,
    allow_export_error: bool,
    exported_files: list[str],
    ctx: str,
) -> None:
    sctx = f"{ctx} shape {shp.get('name') if isinstance(shp, dict) else shp}"
    _assert_keys(
        shp,
        required={"name", "type", "left", "top", "width", "height"},
        optional={"text", "alt_text", "top_left_cell", "bottom_right_cell", "image", "images"},
        ctx=sctx,
    )
    assert isinstance(shp.get("name"), str) and shp["name"], f"Missing shape name ({sctx})"
    assert isinstance(shp.get("type"), str) and shp["type"], f"Missing shape type ({sctx})"
    for coord in ("left", "top", "width", "height"):
        assert _is_number(shp.get(coord)), f"Missing/non-numeric {coord} ({sctx}): {shp}"

    _assert_optional_non_empty_str(shp, "text", sctx)
    _assert_optional_non_empty_str(shp, "alt_text", sctx)
    if shp["type"] in {"Picture", "LinkedPicture"}:
        assert "text" not in shp, f"Picture shape must emit alt_text instead of text ({sctx}): {shp}"
    if shp["type"] != "Group":
        assert "images" not in shp, f"Non-group shape must not emit `images` ({sctx}): {shp}"

    for anchor in ("top_left_cell", "bottom_right_cell"):
        if anchor in shp:
            assert isinstance(shp[anchor], str) and _CELL_ADDR_RE.match(shp[anchor]), (
                f"Invalid cell anchor {anchor} ({sctx}): {shp[anchor]}"
            )

    if "image" in shp:
        rel = _validate_image_block(
            shp["image"],
            scope_prefix="sheet",
            scope_index=sheet_idx,
            yaml_path=yaml_path,
            expect_images=expect_images,
            allow_export_error=allow_export_error,
            context=sctx,
        )
        if rel:
            exported_files.append(rel)

    if "images" in shp:
        assert isinstance(shp["images"], list) and shp["images"], f"Empty group images list ({sctx})"
        for child in shp["images"]:
            _validate_excel_shape(
                child,
                sheet_idx=sheet_idx,
                yaml_path=yaml_path,
                expect_images=expect_images,
                allow_export_error=allow_export_error,
                exported_files=exported_files,
                ctx=sctx,
            )


def validate_ppt_schema(
    data: dict[str, Any],
    *,
    yaml_path: Path | None = None,
    expect_images: bool = True,
    allow_export_error: bool = False,
) -> list[str]:
    """Validate PowerPoint YAML output against docs/ppt_output_format.md and return exported PNG paths."""
    exported_files: list[str] = []

    _assert_keys(data, required={"presentation", "slides"}, ctx="ppt root")
    pres = data["presentation"]
    slides = data["slides"]
    _assert_keys(
        pres,
        required={"title", "author", "total_slides", "slide_width", "slide_height"},
        ctx="presentation",
    )
    assert isinstance(slides, list)
    assert isinstance(pres.get("title"), str)
    assert isinstance(pres.get("author"), str)
    assert isinstance(pres.get("total_slides"), int)
    assert pres["total_slides"] == len(slides), (
        f"total_slides ({pres['total_slides']}) != len(slides) ({len(slides)})"
    )
    assert _is_number(pres.get("slide_width")) and pres["slide_width"] > 0
    assert _is_number(pres.get("slide_height")) and pres["slide_height"] > 0

    for expected_idx, slide in enumerate(slides, start=1):
        ctx = f"slide {expected_idx}"
        _assert_keys(
            slide,
            required={"slide", "title", "layout", "notes", "shapes", "connections", "comments"},
            ctx=ctx,
        )
        assert slide.get("slide") == expected_idx, f"Slide number mismatch ({ctx}): {slide.get('slide')}"
        assert isinstance(slide.get("title"), str)
        assert isinstance(slide.get("layout"), str)
        assert isinstance(slide.get("notes"), str)

        shapes = slide.get("shapes")
        assert isinstance(shapes, list), f"`shapes` must be a list ({ctx})"
        for shp in shapes:
            _validate_ppt_shape(
                shp,
                slide_idx=expected_idx,
                yaml_path=yaml_path,
                expect_images=expect_images,
                allow_export_error=allow_export_error,
                exported_files=exported_files,
                ctx=ctx,
            )

        conns = slide.get("connections")
        assert isinstance(conns, list), f"`connections` must be a list ({ctx})"
        for conn in conns:
            _assert_keys(conn, required={"name", "begin", "end", "direction"}, ctx=f"{ctx} connection")
            assert isinstance(conn.get("name"), str) and conn["name"]
            assert isinstance(conn.get("begin"), str) and conn["begin"]
            assert isinstance(conn.get("end"), str) and conn["end"]
            assert conn.get("direction") in _VALID_DIRECTIONS, f"Unexpected direction: {conn}"

        comments = slide.get("comments")
        assert isinstance(comments, list), f"`comments` must be a list ({ctx})"
        for cmt in comments:
            _assert_keys(cmt, required={"author", "text"}, ctx=f"{ctx} comment")
            assert isinstance(cmt.get("author"), str)
            assert isinstance(cmt.get("text"), str)

    return exported_files


def _validate_ppt_shape(
    shp: dict[str, Any],
    *,
    slide_idx: int,
    yaml_path: Path | None,
    expect_images: bool,
    allow_export_error: bool,
    exported_files: list[str],
    ctx: str,
) -> None:
    sctx = f"{ctx} shape {shp.get('name') if isinstance(shp, dict) else shp}"
    _assert_keys(
        shp,
        required={"name", "type", "left", "top", "width", "height"},
        optional={"text", "alt_text", "markdown_table", "image", "images"},
        ctx=sctx,
    )
    assert isinstance(shp.get("name"), str) and shp["name"], f"Missing shape name ({sctx})"
    assert isinstance(shp.get("type"), str) and shp["type"], f"Missing shape type ({sctx})"
    for coord in ("left", "top", "width", "height"):
        assert _is_number(shp.get(coord)), f"Missing/non-numeric {coord} ({sctx}): {shp}"

    _assert_optional_non_empty_str(shp, "text", sctx)
    _assert_optional_non_empty_str(shp, "alt_text", sctx)
    _assert_optional_non_empty_str(shp, "markdown_table", sctx)

    if shp["type"] in {"Picture", "LinkedPicture"}:
        assert "text" not in shp and "markdown_table" not in shp, (
            f"Picture shape must not emit text/markdown_table ({sctx}): {shp}"
        )

    if shp["type"] == "Table":
        assert "text" not in shp, f"Table shape must use markdown_table instead of text ({sctx}): {shp}"
        assert isinstance(shp.get("markdown_table"), str) and "|" in shp["markdown_table"], (
            f"Table shape missing markdown_table ({sctx}): {shp}"
        )
    else:
        assert "markdown_table" not in shp, f"Non-table shape must not emit markdown_table ({sctx}): {shp}"

    if shp["type"] != "Group":
        assert "images" not in shp, f"Non-group shape must not emit `images` ({sctx}): {shp}"

    if "image" in shp:
        rel = _validate_image_block(
            shp["image"],
            scope_prefix="slide",
            scope_index=slide_idx,
            yaml_path=yaml_path,
            expect_images=expect_images,
            allow_export_error=allow_export_error,
            context=sctx,
        )
        if rel:
            exported_files.append(rel)

    if "images" in shp:
        assert isinstance(shp["images"], list) and shp["images"], f"Empty group images list ({sctx})"
        for child in shp["images"]:
            _validate_ppt_shape(
                child,
                slide_idx=slide_idx,
                yaml_path=yaml_path,
                expect_images=expect_images,
                allow_export_error=allow_export_error,
                exported_files=exported_files,
                ctx=sctx,
            )


def validate_word_schema(
    data: dict[str, Any],
    *,
    yaml_path: Path | None = None,
    expect_images: bool = True,
    allow_export_error: bool = False,
) -> list[str]:
    """Validate Word YAML output against docs/word_output_format.md and return exported PNG paths."""
    exported_files: list[str] = []

    _assert_keys(data, required={"document", "pages"}, ctx="word root")
    doc = data["document"]
    pages = data["pages"]
    _assert_keys(doc, required={"title", "author", "total_pages"}, ctx="document")
    assert isinstance(pages, list)
    assert isinstance(doc.get("title"), str)
    assert isinstance(doc.get("author"), str)
    assert isinstance(doc.get("total_pages"), int)
    assert doc["total_pages"] == len(pages), (
        f"total_pages ({doc['total_pages']}) != len(pages) ({len(pages)})"
    )

    for expected_idx, page in enumerate(pages, start=1):
        ctx = f"page {expected_idx}"
        _assert_keys(
            page,
            required={"page", "header", "footer", "content", "shapes", "connections", "footnotes", "comments"},
            ctx=ctx,
        )
        assert page.get("page") == expected_idx, f"Page number mismatch ({ctx}): {page.get('page')}"
        assert isinstance(page.get("header"), str)
        assert isinstance(page.get("footer"), str)
        assert isinstance(page.get("content"), str)

        shapes = page.get("shapes")
        assert isinstance(shapes, list), f"`shapes` must be a list ({ctx})"
        for shp in shapes:
            _validate_word_shape(
                shp,
                page_idx=expected_idx,
                yaml_path=yaml_path,
                expect_images=expect_images,
                allow_export_error=allow_export_error,
                exported_files=exported_files,
                ctx=ctx,
            )

        conns = page.get("connections")
        assert isinstance(conns, list), f"`connections` must be a list ({ctx})"
        for conn in conns:
            _assert_keys(conn, required={"name", "begin", "end"}, ctx=f"{ctx} connection")
            assert isinstance(conn.get("name"), str) and conn["name"]
            assert isinstance(conn.get("begin"), str) and conn["begin"]
            assert isinstance(conn.get("end"), str) and conn["end"]

        footnotes = page.get("footnotes")
        assert isinstance(footnotes, list), f"`footnotes` must be a list ({ctx})"
        for fn in footnotes:
            _assert_keys(fn, required={"id", "text"}, ctx=f"{ctx} footnote")
            assert isinstance(fn.get("id"), int)
            assert isinstance(fn.get("text"), str)

        comments = page.get("comments")
        assert isinstance(comments, list), f"`comments` must be a list ({ctx})"
        for cmt in comments:
            _assert_keys(cmt, required={"author", "text", "reference_text"}, ctx=f"{ctx} comment")
            assert isinstance(cmt.get("author"), str)
            assert isinstance(cmt.get("text"), str)
            assert isinstance(cmt.get("reference_text"), str)

    return exported_files


def _validate_word_shape(
    shp: dict[str, Any],
    *,
    page_idx: int,
    yaml_path: Path | None,
    expect_images: bool,
    allow_export_error: bool,
    exported_files: list[str],
    ctx: str,
) -> None:
    sctx = f"{ctx} shape {shp.get('name') if isinstance(shp, dict) else shp}"
    assert isinstance(shp, dict), f"Expected shape mapping ({sctx}), got {type(shp)}"
    if "inline" in shp:
        assert shp["inline"] is True, f"`inline` key must only be emitted when True ({sctx}): {shp}"
    is_inline = shp.get("inline") is True
    if is_inline:
        _assert_keys(
            shp,
            required={"name", "type", "inline", "width", "height"},
            optional={"text", "alt_text", "image"},
            ctx=sctx,
        )
    else:
        _assert_keys(
            shp,
            required={"name", "type", "left", "top", "width", "height"},
            optional={"text", "alt_text", "image", "images"},
            ctx=sctx,
        )

    assert isinstance(shp.get("name"), str) and shp["name"], f"Missing shape name ({sctx})"
    assert isinstance(shp.get("type"), str) and shp["type"], f"Missing shape type ({sctx})"

    required_coords = ("width", "height") if is_inline else ("left", "top", "width", "height")
    for coord in required_coords:
        assert _is_number(shp.get(coord)), f"Missing/non-numeric {coord} ({sctx}): {shp}"

    _assert_optional_non_empty_str(shp, "text", sctx)
    _assert_optional_non_empty_str(shp, "alt_text", sctx)
    if shp["type"] in {"Picture", "LinkedPicture"}:
        assert "text" not in shp, f"Picture shape must emit alt_text instead of text ({sctx}): {shp}"
    if shp["type"] != "Group":
        assert "images" not in shp, f"Non-group shape must not emit `images` ({sctx}): {shp}"

    if "image" in shp:
        rel = _validate_image_block(
            shp["image"],
            scope_prefix="page",
            scope_index=page_idx,
            yaml_path=yaml_path,
            expect_images=expect_images,
            allow_export_error=allow_export_error,
            context=sctx,
        )
        if rel:
            exported_files.append(rel)

    if "images" in shp:
        assert isinstance(shp["images"], list) and shp["images"], f"Empty group images list ({sctx})"
        for child in shp["images"]:
            _validate_word_shape(
                child,
                page_idx=page_idx,
                yaml_path=yaml_path,
                expect_images=expect_images,
                allow_export_error=allow_export_error,
                exported_files=exported_files,
                ctx=sctx,
            )
