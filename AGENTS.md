# Project Guidelines & Agent Instructions

## 1. Project Overview

`office2prompt` is a toolkit designed to extract and convert Microsoft Office documents (Word, PowerPoint, and Excel) into clean, structured, AI-friendly text and Markdown representations for LLM prompts and context ingestion.

The core conversion scripts are located under `skills/office2prompt/scripts/`:

- `excel2prompt.vbs`: Converts Excel workbooks (`.xlsx`, `.xlsm`, `.xls`) into structured text/markdown tables.
- `ppt2prompt.vbs`: Converts PowerPoint presentations (`.pptx`, `.pptm`, `.ppt`) into structured slide-by-slide text/markdown.
- `word2prompt.vbs`: Converts Word documents (`.docx`, `.docm`, `.doc`) into clean structured markdown/text.

---

## 2. Language & Communication Rules

- **User Interaction**: Respond in the same language that the user uses. If the user's language cannot be determined, default to Chinese.
- **Code & Documentation**: Regardless of the conversation language, **all code, comments, docstrings, and repository documentation (including markdown files) must strictly be written in English**, unless explicitly requested otherwise by the user.

---

## 3. Technology Stack & Environment

- **Target OS**: Windows (executed via Windows Script Host: `cscript.exe` / `wscript.exe`).
- **Language**: VBScript (`.vbs`).
- **Automation**: Microsoft Office COM Automation (`Excel.Application`, `PowerPoint.Application`, `Word.Application`).
- **Output Encoding**: UTF-8 (using `ADODB.Stream` for robust character encoding handling across multilingual documents).

---

## 4. Script Design & Coding Guidelines

### 4.1. Standalone & Self-Contained Architecture
- **Zero Script Inter-dependencies**: Every script (`excel2prompt.vbs`, `ppt2prompt.vbs`, `word2prompt.vbs`, etc.) must be 100% standalone and self-contained. Scripts must NOT import, include, or depend on any other local/shared script files (e.g., via `ExecuteGlobal` or `wsf` includes).
- **Self-Contained Utilities**: All utility functions (such as UTF-8 stream writing, string formatting, escaping, collections handling, and error routines) must be implemented directly inside the respective script.
- **Portability**: Each script must execute cleanly on a vanilla Windows environment with standard Office COM objects and Windows Script Host (`cscript.exe`) with zero extra runtime setup.

### 4.2. Robust COM Object Lifecycle Management

- **Application Instance Acquisition & Lifecycle**:
  - Prefer attaching to an existing running Office instance (using `GetObject(, "<App>.Application")`) before creating a new instance (`CreateObject("<App>.Application")`).
  - When attaching to an existing instance, do **not** call `.Quit()` upon script completion (keep the user's existing application running).
  - When a new application instance is created by the script:
    - Launch it in visible mode (e.g., `.Visible = True`).
    - Call `.Quit()` during cleanup only if all documents/workbooks/presentations in the instance are closed.
- **Document Management & Safe Cleanup**:
  - Check if the target document/workbook/presentation is already open. If already open, reuse the open document and do **not** close it upon script completion.
  - If the document was opened by the script, safely close it discarding any changes (`SaveChanges = False`).
  - Always explicitly release COM object references (`Set obj = Nothing`) in `Finally`-equivalent error handling routines to prevent memory leaks and orphaned background processes (`EXCEL.EXE`, `POWERPNT.EXE`, `WINWORD.EXE`).

### 4.3. Output Quality for AI Prompts

- Preserve structural semantics (headings, list levels, tables, metadata, sheet names, slide titles, notes).
- Eliminate redundant whitespace, non-printable characters, and boilerplate noise.
- Output clean Markdown or structured plain-text formatted for optimal token efficiency and LLM comprehension.

### 4.4. CLI & Parameter Handling

- **CLI Invocation**: `cscript //Nologo <script_name>.vbs <input> [output]`
  - Only two positional parameters are supported: `<input>` (required) and `[output]` (optional).
- **`<input>` Parameter Resolution**:
  - **Matching File Extension** (e.g., `.xlsx`, `.xlsm`, `.xls` for Excel; `.pptx`, `.pptm`, `.ppt` for PowerPoint; `.docx`, `.docm`, `.doc` for Word):
    1. **Active Application Instance Lookup**: First, search open objects in running instances (e.g., `Workbooks`, `Presentations`, `Documents`). If a matching open document is found, use it directly as the target. In this case, do **not** close the document after processing.
    2. **Filesystem Path Lookup**: If not found in any running instance, locate the file by its path on the filesystem. Reject or skip temporary lock files (such as `~$*`). If it exists and is valid, open it, perform conversion, and safely close it (`SaveChanges = False`) upon completion.
  - **Directory Path**:
    - If `<input>` is a directory, recursively traverse the directory tree and process every matching document (e.g., all Excel files for `excel2prompt.vbs`).
    - **Temporary & Lock File Filtering**: During directory traversal, always ignore and skip temporary lock files generated by Office or the filesystem (e.g., files starting with `~$` or `.~`, or ending with `.tmp`) as well as hidden dot-directories (e.g., `.git`).
- **`[output]` Parameter Resolution**:
  - **Omitted (stdout)**:
    - If `[output]` is not specified, output directly to standard output (`stdout`).
    - Output format:
      - **Single File Input**: Print the file name, followed by a newline, then the YAML content.
      - **Directory Input**: Print the relative file path relative to `<input>`, followed by a newline, then the YAML content for each processed document.
    - **No Image Export**: In stdout mode, nothing is written to disk. Picture/chart shapes are still emitted with their metadata, but without an `image` block (see [4.6](#46-image--chart-export)).
  - **Specified**:
    - **Single File Input**: Write the YAML output directly to the specified file path.
    - **Directory Input**: If `<input>` is a directory, `[output]` must also be a directory. Replicate the source directory structure within `[output]` and save each converted file by appending `.txt` to the original file name (e.g., `<original_file_name>.txt`).
    - **Automatic Image Export**: Pictures and charts are automatically exported as PNG files into an assets directory next to each YAML file (see [4.6](#46-image--chart-export)).
- **Exit Codes & Diagnostics**:
  - Return standard exit codes (`0` for success, non-zero for errors) with descriptive error messages written to `WScript.StdErr`.

### 4.5. Output Format Specifications

- **Word**: See [word_output_format.md](docs/word_output_format.md) for page-by-page YAML schema, shape coordinates, connections, markdown table representations, inline/floating images, footnotes, and comments.
- **PowerPoint**: See [ppt_output_format.md](docs/ppt_output_format.md) for slide-by-slide YAML schema, layout types, speaker notes, shape coordinates, images, connections, and comments.
- **Excel**: See [excel_output_format.md](docs/excel_output_format.md) for sheet-by-sheet 2D array cell address mapping (`A1: value`), used range bounds, shapes/charts with cell anchors, and images.

### 4.6. Image & Chart Export

- **Activation**: Image export is enabled automatically **if and only if** `[output]` is specified. In stdout mode, no files are written and the `image` block is omitted (all other shape metadata is still emitted).
- **Output Format**: All exported images are **PNG**, regardless of the original embedded format (JPEG, GIF, BMP, TIFF, EMF, WMF, ...), to maximize LLM compatibility.
- **Assets Directory**:
  - Located next to the YAML file, named after the YAML file with its last extension replaced by `.assets`:
    - Single file: `out/result.yaml` → `out/result.assets/`
    - Directory mode: `out/sub/report.docx.txt` → `out/sub/report.docx.assets/`
  - Created only when at least one image is exported (no empty directories).
  - Before exporting, delete stale `*.png` files previously generated in that directory so re-runs are reproducible.
- **File Naming**: `<scope><NN>_<MM>.png` (zero-padded, at least 2 digits each):
  - `<scope><NN>`: `page03` (Word), `slide05` (PowerPoint), `sheet02` (Excel, by sheet index, never by sheet name).
  - `<MM>`: 1-based sequence within the scope, following the order in which the images appear in the YAML output (pictures nested in groups continue the same sequence).
  - Never use shape names in file names (they may be duplicated or contain illegal characters).
- **Relative References**: `image.file` is a path relative to the directory containing the YAML file, always using forward slashes (`/`), so it can be used directly as a Markdown image link.
- **Scope**:
  - **Included**: pictures (`msoPicture`), linked pictures (`msoLinkedPicture`), placeholders containing a picture or chart, charts (`msoChart` / `HasChart`), Word inline pictures and charts (`InlineShapes`), and pictures/charts nested inside groups.
  - **Excluded**: shapes with picture fills, slide master/layout graphics, Word header/footer images, Excel in-cell images ("Place in Cell" / `IMAGE()`), SmartArt (text is already extracted), and OLE objects.
- **Recommended Export Techniques** (no external dependencies beyond built-in Windows components):

  | Application | Pictures | Charts |
  |---|---|---|
  | PowerPoint | `Shape.Export path, ppShapeFormatPNG` (renders as displayed, no clipboard) | `Shape.Export path, ppShapeFormatPNG` |
  | Excel | `Shape.CopyPicture` → paste into a temporary `ChartObject` → `Chart.Export path, "PNG"` → delete the temporary chart | `ChartObject.Chart.Export path, "PNG"` |
  | Word | Extract the original bytes from `InlineShape.Range.WordOpenXML` / `Shape.Anchor.WordOpenXML` (`pkg:binaryData`, Base64-decoded via `MSXML2.DOMDocument` `bin.base64`; floating shapes matched by `wp:docPr/@name`). PNG is written as-is; JPEG/GIF/BMP/TIFF are converted via `WIA.ImageProcess` (`Convert` filter); EMF/WMF are converted via built-in PowerShell + `System.Drawing` as a last resort. | `InlineShape.Chart.Export path, "PNG"` / `Shape.Chart.Export path, "PNG"` |

- **Side-Effect Rules**:
  - **Never modify the source document.** Excel's temporary chart must be created in a separate hidden temporary workbook (`Workbooks.Add`) that is closed with `SaveChanges = False`, never inside the user's workbook.
  - **Clipboard**: Excel picture export overwrites the user's clipboard. This is an accepted, documented side effect. Clipboard operations must be retried (e.g., up to 3 attempts with a short `WScript.Sleep`) because the clipboard can be transiently locked.
  - Temporary files (e.g., in `%TEMP%`) must be deleted after conversion, including on error paths.
- **Failure Handling**: A failed image export must never abort the document. Omit `image.file`, emit `image.export_error: "<message>"`, write a warning to `WScript.StdErr`, and continue. The exit code stays `0` as long as the YAML output is written successfully.

## 5. Testing, Quality Assurance & Python Scripts

### 5.1. Local Regression Test Suite

- **Background & Design Rationale**:
  - All three converters depend on real Microsoft Office COM Automation (`Excel.Application`, `PowerPoint.Application`, `Word.Application`) on Windows, so automated verification cannot run on standard cloud CI runners and relies on a reproducible local regression suite.
  - Rather than committing full-text golden snapshot directories (e.g., `tests/*_output/`), which are brittle across Office versions, font metrics, and Word pagination differences, quality is enforced through **YAML schema validation and semantic/behavioral assertions** over both static fixtures (`tests/excel/`, `tests/ppt/`, `tests/word/`) and dynamically generated feature matrices.
- **How to Run** (requires Windows, Microsoft Office, and `uv`; no manual Python environment setup needed because `tests/run_tests.py` declares PEP 723 dependencies):
  ```cmd
  :: Run the full regression suite
  uv run tests/run_tests.py

  :: Run a targeted subset (any standard pytest arguments are forwarded)
  uv run tests/run_tests.py -k excel
  uv run tests/run_tests.py -k ppt
  uv run tests/run_tests.py -k word
  uv run tests/run_tests.py tests/test_cli_and_lifecycle.py
  ```
- **Suite Structure & Coverage**:
  - `tests/run_tests.py`: PEP 723 standalone entry point wrapping `pytest` (disables bytecode and `.pytest_cache` creation to keep the working tree clean, and disables pytest's `faulthandler` SEH hook to suppress harmless pywin32 COM teardown traces).
  - `tests/conftest.py` & `tests/helpers.py`: `cscript` runner, YAML schema validators matching `docs/*_output_format.md`, PNG integrity verification, and a session-wide Office process tracker that snapshots pre-existing `EXCEL.EXE` / `POWERPNT.EXE` / `WINWORD.EXE` PIDs at start and asserts no newly spawned processes leak on exit.
  - `tests/test_cli_and_lifecycle.py`: CLI argument counts, exit codes, error handling (missing files, `~$*` lock files, unsupported extensions), and active Office instance / already-open document reuse (lookup by full path and filename without closing the open document or quitting the host application).
  - `tests/test_excel.py`: Static `.xlsx` / `.xlsm` / `.xls` fixtures plus dynamic coverage for sparse cell omission, formulas/errors/data types, cell anchors, directional connectors, grouped pictures, charts, directory/single-file/stdout modes, temp/hidden-directory filtering, and stale PNG cleanup.
  - `tests/test_ppt.py`: Static `.pptx` / `.ppt` fixtures (including non-ASCII filenames/content) plus dynamic coverage for layouts, speaker notes, Markdown tables, SmartArt text, connectors, comments, grouped pictures, charts, directory/single-file/stdout modes, and stale PNG cleanup.
  - `tests/test_word.py`: Static `.docx` / `.doc` fixtures plus dynamic coverage for multi-page numbering resets, headers/footers, Markdown tables, footnotes, comments, inline vs. floating shapes/charts, multi-format conversion (PNG, JPEG, GIF, BMP, TIFF, EMF), linked pictures (`link_source`), directory/single-file/stdout modes, and stale PNG cleanup.
- **Agent Verification Rules**:
  - Whenever modifying any converter script (`skills/office2prompt/scripts/*.vbs`), run the affected test module(s) plus `tests/test_cli_and_lifecycle.py` before concluding, and run the full suite (`uv run tests/run_tests.py`) for cross-cutting or shared-contract changes.
  - Whenever adding a feature or fixing a bug, codify the expected behavior as assertions in `tests/test_*.py` (and add a static fixture under `tests/<app>/` when needed) rather than relying solely on transient `scratch/` scripts or static `*_output/` text snapshots.
  - Run tests sequentially (do **not** use `pytest-xdist` or parallel Office COM runs) to avoid COM contention and Excel clipboard races; note that Excel picture export tests temporarily overwrite the system clipboard.

### 5.2. Temporary & Ad-Hoc Scripts (Python)

Agents are permitted and encouraged to use Python scripts for one-off experiments, debugging, or fixture inspection. To ensure repository cleanliness and reproducible execution:

- **Location Constraint**: All temporary and ad-hoc scripts **must strictly be placed in the `scratch/` directory** (e.g., `scratch/debug_case.py`). If the `scratch/` directory does not exist, create it first before writing scripts. Do not place transient scripts in the root directory or other source folders.
- **Inline Script Metadata (PEP 723)**: Any script dependencies must be explicitly declared in the file header using PEP 723 script inline metadata format. For example:
  ```python
  # /// script
  # requires-python = ">=3.10"
  # dependencies = [
  #     "openpyxl",
  #     "python-docx",
  #     "python-pptx",
  #     "pyyaml",
  # ]
  # ///
  ```
- **Execution via `uv run`**: All temporary scripts **must be executed using `uv run`** (e.g., `uv run scratch/<script_name>.py`) so dependencies are dynamically and cleanly resolved in an isolated environment.

---

## 6. Directory Structure

```
office2prompt/
├── .agents/                          # Agent customizations & local configs (if applicable)
├── docs/                             # Output format specifications and schemas
│   ├── excel_output_format.md        # Excel YAML output schema & examples
│   ├── ppt_output_format.md          # PowerPoint YAML output schema & examples
│   └── word_output_format.md         # Word YAML output schema & examples
├── scratch/                          # Temporary scripts and ad-hoc scratchpads (git-ignored)
├── skills/
│   └── office2prompt/
│       ├── SKILL.md                  # Skill definition and usage guidelines
│       └── scripts/
│           ├── excel2prompt.vbs      # Excel to prompt conversion script
│           ├── ppt2prompt.vbs        # PowerPoint to prompt conversion script
│           └── word2prompt.vbs       # Word to prompt conversion script
├── tests/                            # Automated local regression suite & static fixtures
│   ├── run_tests.py                  # PEP 723 pytest entry point (`uv run tests/run_tests.py`)
│   ├── conftest.py                   # Session-level Office process leak guard
│   ├── helpers.py                    # Shared cscript runner, schema validators & PNG checks
│   ├── test_cli_and_lifecycle.py     # CLI validation & COM active-instance reuse tests
│   ├── test_excel.py                 # Excel regression tests
│   ├── test_ppt.py                   # PowerPoint regression tests
│   ├── test_word.py                  # Word regression tests
│   ├── excel/                        # Static Excel fixtures (.xlsx, .xlsm, .xls)
│   ├── ppt/                          # Static PowerPoint fixtures (.pptx, .ppt)
│   └── word/                         # Static Word fixtures (.docx, .doc)
├── AGENTS.md                         # Agent rules and repository standards
└── README.md                         # Project documentation
```

