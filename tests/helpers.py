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


def assert_valid_png(png_path: Path) -> None:
    """Assert that `png_path` exists, has PNG magic bytes, and opens as a non-empty image."""
    assert png_path.exists(), f"Missing exported PNG: {png_path}"
    raw = png_path.read_bytes()
    assert raw[:8] == b"\x89PNG\r\n\x1a\n", f"Invalid PNG header in {png_path}"
    with PilImage.open(png_path) as im:
        im.verify()
    with PilImage.open(png_path) as im:
        w, h = im.size
        assert w > 0 and h > 0, f"Invalid PNG dimensions {w}x{h} in {png_path}"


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


def _validate_image_block(
    image: Any,
    *,
    scope_prefix: str,
    scope_index: int,
    yaml_path: Path | None,
    expect_images: bool,
    context: str,
) -> str | None:
    if not expect_images:
        raise AssertionError(f"Unexpected `image` block in stdout mode ({context}): {image}")

    assert isinstance(image, dict), f"`image` must be a dict ({context}): {image}"
    assert "export_error" not in image, f"Unexpected image export_error ({context}): {image}"
    rel = image.get("file")
    assert isinstance(rel, str) and rel, f"Missing `image.file` ({context}): {image}"
    assert "\\" not in rel, f"`image.file` must use forward slashes ({context}): {rel}"

    pattern = rf"^[^/]+\.assets/{scope_prefix}{scope_index:02d}_[0-9]{{2,}}\.png$"
    assert re.match(pattern, rel), f"`image.file` does not match {pattern} ({context}): {rel}"

    if "link_source" in image:
        assert isinstance(image["link_source"], str) and image["link_source"], (
            f"Empty `image.link_source` ({context}): {image}"
        )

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
) -> list[str]:
    """Validate Excel YAML output against docs/excel_output_format.md and return exported PNG paths."""
    exported_files: list[str] = []

    assert "workbook" in data and "sheets" in data, f"Missing top-level keys: {list(data)}"
    wb = data["workbook"]
    sheets = data["sheets"]
    assert isinstance(wb, dict) and isinstance(sheets, list)
    assert isinstance(wb.get("title"), str)
    assert isinstance(wb.get("author"), str)
    assert isinstance(wb.get("total_sheets"), int)
    assert wb["total_sheets"] == len(sheets), (
        f"total_sheets ({wb['total_sheets']}) != len(sheets) ({len(sheets)})"
    )

    for expected_idx, sheet in enumerate(sheets, start=1):
        ctx = f"sheet {expected_idx} ({sheet.get('name')})"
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
                exported_files=exported_files,
                ctx=ctx,
            )

        conns = sheet.get("connections")
        assert isinstance(conns, list), f"`connections` must be a list ({ctx})"
        for conn in conns:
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
    exported_files: list[str],
    ctx: str,
) -> None:
    sctx = f"{ctx} shape {shp.get('name')}"
    assert isinstance(shp.get("name"), str) and shp["name"], f"Missing shape name ({sctx})"
    assert isinstance(shp.get("type"), str) and shp["type"], f"Missing shape type ({sctx})"
    for coord in ("left", "top", "width", "height"):
        assert _is_number(shp.get(coord)), f"Missing/non-numeric {coord} ({sctx}): {shp}"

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
                exported_files=exported_files,
                ctx=sctx,
            )


def validate_ppt_schema(
    data: dict[str, Any],
    *,
    yaml_path: Path | None = None,
    expect_images: bool = True,
) -> list[str]:
    """Validate PowerPoint YAML output against docs/ppt_output_format.md and return exported PNG paths."""
    exported_files: list[str] = []

    assert "presentation" in data and "slides" in data, f"Missing top-level keys: {list(data)}"
    pres = data["presentation"]
    slides = data["slides"]
    assert isinstance(pres, dict) and isinstance(slides, list)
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
                exported_files=exported_files,
                ctx=ctx,
            )

        conns = slide.get("connections")
        assert isinstance(conns, list), f"`connections` must be a list ({ctx})"
        for conn in conns:
            assert isinstance(conn.get("name"), str) and conn["name"]
            assert isinstance(conn.get("begin"), str) and conn["begin"]
            assert isinstance(conn.get("end"), str) and conn["end"]
            assert conn.get("direction") in _VALID_DIRECTIONS, f"Unexpected direction: {conn}"

        comments = slide.get("comments")
        assert isinstance(comments, list), f"`comments` must be a list ({ctx})"
        for cmt in comments:
            assert isinstance(cmt.get("author"), str)
            assert isinstance(cmt.get("text"), str)

    return exported_files


def _validate_ppt_shape(
    shp: dict[str, Any],
    *,
    slide_idx: int,
    yaml_path: Path | None,
    expect_images: bool,
    exported_files: list[str],
    ctx: str,
) -> None:
    sctx = f"{ctx} shape {shp.get('name')}"
    assert isinstance(shp.get("name"), str) and shp["name"], f"Missing shape name ({sctx})"
    assert isinstance(shp.get("type"), str) and shp["type"], f"Missing shape type ({sctx})"
    for coord in ("left", "top", "width", "height"):
        assert _is_number(shp.get(coord)), f"Missing/non-numeric {coord} ({sctx}): {shp}"

    if shp["type"] == "Table":
        assert isinstance(shp.get("markdown_table"), str) and "|" in shp["markdown_table"], (
            f"Table shape missing markdown_table ({sctx}): {shp}"
        )

    if "image" in shp:
        rel = _validate_image_block(
            shp["image"],
            scope_prefix="slide",
            scope_index=slide_idx,
            yaml_path=yaml_path,
            expect_images=expect_images,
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
                exported_files=exported_files,
                ctx=sctx,
            )


def validate_word_schema(
    data: dict[str, Any],
    *,
    yaml_path: Path | None = None,
    expect_images: bool = True,
) -> list[str]:
    """Validate Word YAML output against docs/word_output_format.md and return exported PNG paths."""
    exported_files: list[str] = []

    assert "document" in data and "pages" in data, f"Missing top-level keys: {list(data)}"
    doc = data["document"]
    pages = data["pages"]
    assert isinstance(doc, dict) and isinstance(pages, list)
    assert isinstance(doc.get("title"), str)
    assert isinstance(doc.get("author"), str)
    assert isinstance(doc.get("total_pages"), int)
    assert doc["total_pages"] == len(pages), (
        f"total_pages ({doc['total_pages']}) != len(pages) ({len(pages)})"
    )

    for expected_idx, page in enumerate(pages, start=1):
        ctx = f"page {expected_idx}"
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
                exported_files=exported_files,
                ctx=ctx,
            )

        conns = page.get("connections")
        assert isinstance(conns, list), f"`connections` must be a list ({ctx})"
        for conn in conns:
            assert isinstance(conn.get("name"), str) and conn["name"]
            assert isinstance(conn.get("begin"), str) and conn["begin"]
            assert isinstance(conn.get("end"), str) and conn["end"]

        footnotes = page.get("footnotes")
        assert isinstance(footnotes, list), f"`footnotes` must be a list ({ctx})"
        for fn in footnotes:
            assert isinstance(fn.get("id"), int)
            assert isinstance(fn.get("text"), str)

        comments = page.get("comments")
        assert isinstance(comments, list), f"`comments` must be a list ({ctx})"
        for cmt in comments:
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
    exported_files: list[str],
    ctx: str,
) -> None:
    sctx = f"{ctx} shape {shp.get('name')}"
    assert isinstance(shp.get("name"), str) and shp["name"], f"Missing shape name ({sctx})"
    assert isinstance(shp.get("type"), str) and shp["type"], f"Missing shape type ({sctx})"

    is_inline = shp.get("inline") is True
    required_coords = ("width", "height") if is_inline else ("left", "top", "width", "height")
    for coord in required_coords:
        assert _is_number(shp.get(coord)), f"Missing/non-numeric {coord} ({sctx}): {shp}"
    if is_inline:
        assert "left" not in shp and "top" not in shp, (
            f"Inline shape should not emit absolute left/top ({sctx}): {shp}"
        )

    if "image" in shp:
        rel = _validate_image_block(
            shp["image"],
            scope_prefix="page",
            scope_index=page_idx,
            yaml_path=yaml_path,
            expect_images=expect_images,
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
                exported_files=exported_files,
                ctx=sctx,
            )
