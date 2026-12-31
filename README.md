# office2prompt

A lightweight Windows toolkit that converts Microsoft Office documents (Excel, PowerPoint, and Word) into clean, structured YAML for LLM prompts and context ingestion.

Each converter is a standalone, zero-dependency VBScript powered by Microsoft Office COM automation with UTF-8 output.

## Requirements

- Windows with Windows Script Host (`cscript.exe`)
- Microsoft Office (Excel, PowerPoint, and/or Word)

## Scripts

| Script | Supported Formats | Format Spec |
| --- | --- | --- |
| `skills/office2prompt/scripts/excel2prompt.vbs` | `.xlsx`, `.xlsm`, `.xls` | [docs/excel_output_format.md](docs/excel_output_format.md) |
| `skills/office2prompt/scripts/ppt2prompt.vbs` | `.pptx`, `.pptm`, `.ppt` | [docs/ppt_output_format.md](docs/ppt_output_format.md) |
| `skills/office2prompt/scripts/word2prompt.vbs` | `.docx`, `.docm`, `.doc` | [docs/word_output_format.md](docs/word_output_format.md) |

## Usage

```cmd
cscript //Nologo skills\office2prompt\scripts\<script>.vbs <input> [output]
```

- **`<input>` (required)**: A document path or a directory path.
  - For single files, active running Office instances are checked first; otherwise the file is opened from disk and closed without saving.
  - For directories, matching files are processed recursively while skipping temporary/lock files (`~$*`, `.~*`, `*.tmp`) and hidden dot-directories.
- **`[output]` (optional)**:
  - **Omitted**: Writes output to `stdout` (no image export).
  - **Specified (file input)**: Writes YAML to the target file path and exports pictures/charts as PNGs to a sibling `.assets/` folder.
  - **Specified (directory input)**: Mirrors the source directory structure under `[output]`, saving each result as `<original_file_name>.txt` alongside its `.assets/` folder when images are present.

### Examples

```cmd
:: Print a Word document to stdout
cscript //Nologo skills\office2prompt\scripts\word2prompt.vbs docs\report.docx

:: Convert an Excel workbook to a file (with PNG image/chart export)
cscript //Nologo skills\office2prompt\scripts\excel2prompt.vbs data\book.xlsx out\book.yaml

:: Batch-convert all PowerPoint files in a directory
cscript //Nologo skills\office2prompt\scripts\ppt2prompt.vbs slides\ out\slides\
```

## Testing

Because conversion runs directly against Microsoft Office COM on Windows, regression verification is provided as a self-contained local test suite powered by `uv` and `pytest` (dependencies are declared inline via PEP 723):

```cmd
:: Run the full regression suite
uv run tests/run_tests.py

:: Run a targeted subset (any pytest flags are supported)
uv run tests/run_tests.py -k excel
uv run tests/run_tests.py -k ppt
uv run tests/run_tests.py -k word
```

## Notes

- Each script runs standalone without importing other local scripts.
- Already-open Office applications and documents are reused and left open after extraction.
- In Excel, exporting picture shapes temporarily uses the system clipboard (charts are exported directly).

## Repository Structure

```text
office2prompt/
├── docs/                           # Output format specifications
│   ├── excel_output_format.md
│   ├── ppt_output_format.md
│   └── word_output_format.md
├── skills/
│   └── office2prompt/
│       ├── SKILL.md
│       └── scripts/
│           ├── excel2prompt.vbs
│           ├── ppt2prompt.vbs
│           └── word2prompt.vbs
├── tests/                          # Automated local regression suite and static fixtures
├── AGENTS.md                       # Project guidelines
└── README.md
```
