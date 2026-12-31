---
name: office2prompt
description: >-
  Convert Microsoft Office documents — Word (.docx, .docm, .doc), PowerPoint
  (.pptx, .pptm, .ppt), and Excel (.xlsx, .xlsm, .xls) — into structured UTF-8
  YAML with optional PNG export of embedded pictures and charts via Windows
  COM automation. Use whenever the user asks to read, inspect, summarize,
  analyze, extract content/tables/diagrams/charts/notes/comments from, or
  batch-convert Office files, folders of Office files, or currently open
  Word/PowerPoint/Excel documents on Windows.
---

# office2prompt

Extract Microsoft Word, PowerPoint, and Excel documents into clean, structured YAML (and optional PNG exports of embedded pictures and charts) using standalone Windows VBScripts powered by Microsoft Office COM automation.

## Requirements

- **OS**: Windows with Windows Script Host (`cscript.exe`).
- **Software**: Desktop Microsoft Office installed for the target format (`Word.Application`, `PowerPoint.Application`, and/or `Excel.Application`).

## Scripts

All scripts reside in `scripts/` inside this skill's directory (the folder containing this `SKILL.md`):

| Format | Extensions | Script |
| --- | --- | --- |
| Word | `.docx`, `.docm`, `.doc` | [scripts/word2prompt.vbs](./scripts/word2prompt.vbs) |
| PowerPoint | `.pptx`, `.pptm`, `.ppt` | [scripts/ppt2prompt.vbs](./scripts/ppt2prompt.vbs) |
| Excel | `.xlsx`, `.xlsm`, `.xls` | [scripts/excel2prompt.vbs](./scripts/excel2prompt.vbs) |

Each script accepts **only two positional arguments**:

```cmd
cscript //Nologo "scripts\<script>.vbs" "<input>" ["<output>"]
```

## Workflow

### 1. Select the Script(s)

- Match single files by extension using the table above.
- For a **directory**, inspect which Office extensions exist inside it and run each applicable script against that directory. All three scripts can safely target the same `[output]` directory because outputs preserve the original extension (`<original_file_name>.txt` and `<original_file_name>.assets/`).
- For a **currently open document** in Word, PowerPoint, or Excel (including unsaved edits), pass either its full path or just its filename (e.g., `"Q3_Report.docx"`). Running Office instances are searched before the filesystem.

### 2. Choose the Output Mode (`[output]` vs. `stdout`)

- **Prefer specifying `[output]`** (recommended default):
  - Always writes clean **UTF-8** via `ADODB.Stream` (avoids Windows console code-page corruption of CJK, accented, or special Unicode characters).
  - Automatically exports embedded pictures and charts as **PNG** files into a sibling `.assets/` folder so you can visually inspect charts, diagrams, and screenshots.
  - Easier to read and search incrementally for large documents or directory batches.
  - **Single-file input**: Pass a **file path** for `[output]` (e.g., `out\report.yaml` or `out\report.txt`), **not** a directory path.
  - **Directory input**: Pass a **directory path** for `[output]`. The source directory structure is mirrored with `<original_file_name>.txt` for each matching file.
- **Omit `[output]` (`stdout` mode)** only for small, ASCII/text-only single files when image export is not needed:
  - Writes nothing to disk and omits all `image` blocks.
  - Prints the document filename (or relative path in directory mode), a newline, and then the YAML content.

### 3. Run the Conversion

Resolve `<skill_dir>` to the directory containing this `SKILL.md` and always quote paths that may contain spaces.

```powershell
# Single Word file -> UTF-8 YAML + PNG assets in out\report.assets\
cscript //Nologo "scripts\word2prompt.vbs" "docs\report.docx" "out\report.yaml"

# Currently open Excel workbook by filename -> UTF-8 YAML + PNG assets
cscript //Nologo "scripts\excel2prompt.vbs" "Financials.xlsx" "out\Financials.yaml"

# Batch-convert a folder of PowerPoint files -> mirrored tree of *.pptx.txt + *.pptx.assets\
cscript //Nologo "scripts\ppt2prompt.vbs" "slides" "out\slides"

# Quick text-only stdout extraction (no image export)
cscript //Nologo "scripts\word2prompt.vbs" "docs\short_note.docx"
```

> **Concurrency**: Run conversions **sequentially per Office application** (or use directory mode for batches). Avoid parallel invocations targeting the same Office app—especially Excel, where picture export uses the Windows clipboard.

### 4. Verify the Result

- Check the process exit code:
  - `0`: Conversion succeeded. (Individual image export failures still exit `0`, log a `Warning:` to `stderr`, and record `image.export_error` in the YAML.)
  - Non-zero: Fatal error (details written to `stderr`).
- Confirm the expected output file(s) exist before reading them.

### 5. Read YAML and Inspect Exported Visuals

1. Read the generated YAML file(s).
2. Check for `image.file` entries (on top-level `shapes`, inside group `images`, or in Word `content` links like `![alt](file)`).
3. Each `image.file` path uses forward slashes relative to the directory containing the YAML file. When charts, diagrams, or screenshots may carry information needed for the user's task, resolve those paths and inspect the PNG files with your file/image reading tool.

### 6. Clean Up Temporary Outputs

If you generated output files in a temporary or scratch location solely to answer the user's question (and the user did not ask to save converted files), remove those temporary files and `.assets/` folders once done.

## Output Structure Reference

All three scripts emit UTF-8 YAML with multiline text serialized as block scalars (`|-`). Optional empty keys are omitted for token efficiency.

### Word (`word2prompt.vbs`)

- `document`: `title`, `author`, `total_pages`
- `pages[]`:
  - `page`, `header`, `footer`
  - `content`: Clean Markdown preserving headings, lists, Markdown tables, and inline image placeholders (`![<alt_text or name>](<image.file>)`, or `![...]()` in stdout mode)
  - `shapes[]`: Floating shapes (`left`, `top`, `width`, `height`), inline pictures/charts (`inline: true`, `width`, `height`), `type`, `text` (chart title or shape text), `alt_text`, `image` (`file`, optional `link_source` or `export_error`), and `images[]` for pictures/charts inside groups
  - `connections[]`: `name`, `begin`, `end`
  - `footnotes[]`: `id`, `text`
  - `comments[]`: `author`, `text`, `reference_text`
- Exported image naming: `page<NN>_<MM>.png`

### PowerPoint (`ppt2prompt.vbs`)

- `presentation`: `title`, `author`, `total_slides`, `slide_width`, `slide_height`
- `slides[]`:
  - `slide`, `title`, `layout`, `notes` (speaker notes)
  - `shapes[]` (ordered top-to-bottom, left-to-right): `name`, `type`, `text`, `markdown_table` (for tables), `alt_text`, `left`, `top`, `width`, `height`, `image`, and `images[]` for groups
  - `connections[]`: `name`, `begin`, `end`, `direction` (`forward`, `backward`, `bidirectional`, `none`)
  - `comments[]`: `author`, `text` (including threaded replies)
- Exported image naming: `slide<NN>_<MM>.png`

### Excel (`excel2prompt.vbs`)

- `workbook`: `title`, `author`, `total_sheets`
- `sheets[]`:
  - `name`, `index`, `used_range`
  - `cells`: Sparse map of non-empty evaluated values keyed by A1 address (e.g., `A1: "Region"`, `B4: 1500000`); blank cells are completely omitted
  - `shapes[]`: `name`, `type`, `text`, `alt_text`, `top_left_cell`, `bottom_right_cell` (relative A1 anchors relating shapes to nearby cells), `left`, `top`, `width`, `height`, `image`, and `images[]` for groups
  - `connections[]`: `name`, `begin`, `end`, `direction`
- Exported image naming: `sheet<NN>_<MM>.png` (`<NN>` is the 1-based sheet index, not the sheet name)

## Behavior, Constraints, and Troubleshooting

- **Safe, non-destructive lifecycle**:
  - Already-open Office apps and documents are reused and left open; newly launched Office apps open visibly and close automatically when finished.
  - Closed files are opened read-only with macros disabled (`AutomationSecurity = 3`) and alerts suppressed, and are closed without saving (`SaveChanges = False`).
  - Directory mode recursively skips Office lock/temp files (`~$*`, `.~*`, `*.tmp`) and dot-directories (e.g., `.git`).
- **Assets directory rules**:
  - Placed alongside the YAML file by replacing the YAML file's last extension with `.assets` (e.g., `out/report.yaml` → `out/report.assets/`, `out/sub/deck.pptx.txt` → `out/sub/deck.pptx.assets/`).
  - Created only when at least one image is exported; stale `*.png` files in that directory are removed before export.
- **Image export scope and caveats**:
  - **Included**: Pictures, linked pictures, charts, placeholders containing a picture/chart, Word inline pictures/charts, and pictures/charts nested inside groups. All are saved as PNG.
  - **Excluded**: Slide master/layout graphics, Word header/footer images, shape picture fills, Excel in-cell images (`Place in Cell` / `IMAGE()`), SmartArt graphics (text is still extracted), and OLE objects.
  - **Excel clipboard**: Exporting Excel picture shapes temporarily overwrites the system clipboard (charts export directly without using the clipboard).
  - **Word cropping**: Word pictures are extracted from original embedded bytes, so cropping applied inside Word is not reflected in the PNG (PowerPoint exports shapes as rendered).
- **Troubleshooting**:
  - *`Error: Target file not found` even though the file is already open*: Confirm the filename is exact and includes its file extension (e.g., `report.docx`, not `report`). Files opened in read-only / Protected View mode (common for files downloaded from the internet) may not appear in the running Office instance's open-documents collection; ask the user to click **Enable Editing** so the script can detect the open document.
  - *`Failed to initialize Microsoft <App> COM application`*: Desktop Microsoft Office for that format is missing, unregistered, or the host is not Windows.
  - *Script hangs or fails to open a file*: A running Office window may be blocked by a modal dialog (password prompt, recovery bar, or unsaved confirmation), or the file is encrypted. Ask the user to dismiss the dialog or unlock the file.
  - *`?` characters in `stdout`*: Windows console code page cannot represent those Unicode characters; re-run with `[output]` specified to write UTF-8 to disk.
  - *`Target output must be a directory when input is a directory`*: Pass a directory path (not an existing file) as `[output]` when `<input>` is a directory.
  - *`image.export_error` in YAML*: Non-fatal export failure for one visual element; the remaining YAML content and other images are still valid.
