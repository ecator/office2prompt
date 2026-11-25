# Excel Output Format Specification

The Excel extraction script (`excel2prompt.vbs`) converts Excel workbooks (`.xlsx`, `.xlsm`, `.xls`) into structured YAML representing workbook-level metadata, sheet-by-sheet cell address mappings, floating shapes/charts with their cell anchors, and exported images.

## Format Guidelines

- **High-Performance 2D Array Ingestion**: To ensure optimal performance and avoid slow cell-by-cell COM iterations, the script directly reads `Worksheet.UsedRange.Value` as a 2D variant array in memory, computing exact cell coordinate addresses (e.g., `A1`, `B2`) based on `UsedRange.Row` and `UsedRange.Column`.
- **Sparse Cell Mapping (Omit Empty Cells)**: Empty cells (`""`, `Null`, `IsEmpty`) within the `UsedRange` **must be completely omitted**. Only cells containing actual data are written to the YAML output, maximizing token efficiency for LLMs.
- **Multiline Text Handling (Cells & Shapes)**:
  - When a cell contains multiline text (e.g., Alt+Enter line breaks) or a shape contains multiline text/descriptions, it MUST be serialized using standard YAML block scalar syntax (`|-`) with 2-space indentation to preserve line breaks cleanly.
  - Single-line short text uses standard quoted strings.
- **Formulas & Evaluated Values**: By default, evaluated display values (`.Value` or `.Text`) are captured.
- **Drawing Shapes & Charts (`shapes`)**: Floating shapes, charts, text boxes, and images on each worksheet are captured with geometric bounding coordinates (`left`, `top`, `width`, `height`), shape type, and any internal text (single or multi-line).
- **Cell Anchors (`top_left_cell`, `bottom_right_cell`)**:
  - Every shape (including entries in a group's `images` list) carries the cells under its top-left and bottom-right corners, taken from `Shape.TopLeftCell` / `Shape.BottomRightCell` and formatted as relative A1 addresses without `$` (`.Address(False, False)`, e.g., `"C5"`).
  - These anchors let an LLM relate a shape to the surrounding cell data; `left`/`top`/`width`/`height` (points) are kept for exact positioning.
  - If a corner lies exactly on a cell border, `bottom_right_cell` may point to the next row/column. This is acceptable.
  - If the anchors cannot be read (e.g., some group members), the two keys are omitted.
- **Images & Charts (`image`)**:
  - Applies to shapes of type `Picture`, `LinkedPicture`, and `Chart`, and to pictures/charts nested inside groups.
  - When `[output]` is specified, each one is exported as a PNG file into the assets directory and referenced by `image.file` (relative to the YAML file, forward slashes). File names follow `sheet<NN>_<MM>.png`, where `<NN>` is the sheet index.
  - In stdout mode, the `image` block is omitted entirely.
  - `image.link_source` is emitted only for linked pictures (the external source path).
  - On export failure, `image.file` is omitted and `image.export_error` describes the error.
  - For pictures, `AlternativeText` is emitted as `alt_text` (omitted if empty) instead of falling back into `text`. For charts, `text` holds the chart title (if any) and `alt_text` holds the alternative text (if any).
- **Groups Containing Images**: A group shape keeps its concatenated `text`. Pictures and charts inside the group are listed in the group's `images` array, each with `name`, `type`, `alt_text`, cell anchors, coordinates, and `image`.
- **Connections & Flowcharts (`connections`)**: Diagram and flowchart connectors linking shapes on the worksheet capture logical relationships between `begin` and `end` shapes.

> [!IMPORTANT]
> **Token Optimization**: Never output empty keys or null/blank cells (e.g., `B1: ""` or `A2: null`). If a cell has no content, do not include its coordinate key in the `cells` map. The same applies to optional shape keys (`text`, `alt_text`, `top_left_cell`, `bottom_right_cell`, `image`, `images`).

## YAML Example

Output written to `out/FY2026.xlsx.txt` (images exported to `out/FY2026.xlsx.assets/`):

```yaml
workbook:
  title: "FY2026 Financial Projection"
  author: "Finance Team"
  total_sheets: 2

sheets:
  - name: "Revenue_Summary"
    index: 1
    used_range: "A1:E5"
    cells:
      A1: "Quarterly Revenue Breakdown"
      A3: "Region"
      B3: "Q1"
      C3: "Q2"
      D3: "Q3"
      E3: "Notes"
      A4: "North America"
      B4: 1500000
      C4: 1750000
      D4: 1900000
      E4: |-
        Includes enterprise renewals.
        Pending final Q3 audit.
      A5: "APAC"
      B5: 850000
      C5: 920000
      D5: 1100000
      E5: "Excludes currency fluctuations."
    shapes:
      - name: "Company_Logo"
        type: "Picture"
        alt_text: "Company logo"
        top_left_cell: "G1"
        bottom_right_cell: "H2"
        left: 400.0
        top: 5.0
        width: 90.0
        height: 30.0
        image:
          file: "FY2026.xlsx.assets/sheet01_01.png"
      - name: "Revenue_Chart_1"
        type: "Chart"
        text: |-
          Quarterly Revenue Growth Trend
          (Source: Global Financial System)
        top_left_cell: "E8"
        bottom_right_cell: "L24"
        left: 280.0
        top: 120.0
        width: 450.0
        height: 250.0
        image:
          file: "FY2026.xlsx.assets/sheet01_02.png"
      - name: "Status_Note"
        type: "TextBox"
        text: |-
          Preliminary figures
          Subject to Q3 audit review
        top_left_cell: "A10"
        bottom_right_cell: "C12"
        left: 20.0
        top: 150.0
        width: 220.0
        height: 50.0
    connections:
      - name: "Connector_1"
        begin: "Status_Note"
        end: "Revenue_Chart_1"
        direction: "forward"

  - name: "Assumptions"
    index: 2
    used_range: "A1:B3"
    cells:
      A1: "Parameter"
      B1: "Value"
      A2: "Inflation Rate"
      B2: "2.5%"
      A3: "Tax Rate"
      B3: "21.0%"
    shapes:
      - name: "Group 3"
        type: "Group"
        text: "Rate sources"
        top_left_cell: "D1"
        bottom_right_cell: "H10"
        left: 200.0
        top: 0.0
        width: 300.0
        height: 150.0
        images:
          - name: "Picture 1"
            type: "Picture"
            alt_text: "Central bank rate table screenshot"
            top_left_cell: "D2"
            bottom_right_cell: "H9"
            left: 205.0
            top: 20.0
            width: 290.0
            height: 120.0
            image:
              file: "FY2026.xlsx.assets/sheet02_01.png"
    connections: []
```

In stdout mode, the same YAML is produced without any `image` blocks.
