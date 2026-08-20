# Excel Output Format Specification

The Excel extraction script (`excel2prompt.vbs`) converts Excel workbooks (`.xlsx`, `.xlsm`, `.xls`) into structured YAML representing workbook-level metadata, sheet-by-sheet cell address mappings, and floating shapes/charts.

## Format Guidelines

- **High-Performance 2D Array Ingestion**: To ensure optimal performance and avoid slow cell-by-cell COM iterations, the script directly reads `Worksheet.UsedRange.Value` as a 2D variant array in memory, computing exact cell coordinate addresses (e.g., `A1`, `B2`) based on `UsedRange.Row` and `UsedRange.Column`.
- **Sparse Cell Mapping (Omit Empty Cells)**: Empty cells (`""`, `Null`, `IsEmpty`) within the `UsedRange` **must be completely omitted**. Only cells containing actual data are written to the YAML output, maximizing token efficiency for LLMs.
- **Multiline Text Handling (Cells & Shapes)**:
  - When a cell contains multiline text (e.g., Alt+Enter line breaks) or a shape contains multiline text/descriptions, it MUST be serialized using standard YAML block scalar syntax (`|-`) with 2-space indentation to preserve line breaks cleanly.
  - Single-line short text uses standard quoted strings.
- **Formulas & Evaluated Values**: By default, evaluated display values (`.Value` or `.Text`) are captured.
- **Drawing Shapes & Charts (`shapes`)**: Floating shapes, charts, text boxes, and images on each worksheet are captured with geometric bounding coordinates (`left`, `top`, `width`, `height`), shape type, and any internal text (single or multi-line).
- **Connections & Flowcharts (`connections`)**: Diagram and flowchart connectors linking shapes on the worksheet capture logical relationships between `begin` and `end` shapes.

> [!IMPORTANT]
> **Token Optimization**: Never output empty keys or null/blank cells (e.g., `B1: ""` or `A2: null`). If a cell has no content, do not include its coordinate key in the `cells` map.

## YAML Example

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
      - name: "Revenue_Chart_1"
        type: "Chart"
        text: |-
          Quarterly Revenue Growth Trend
          (Source: Global Financial System)
        left: 280.0
        top: 120.0
        width: 450.0
        height: 250.0
      - name: "Status_Note"
        type: "TextBox"
        text: |-
          Preliminary figures
          Subject to Q3 audit review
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
    shapes: []
    connections: []
```
