# Word Output Format Specification

The Word extraction script (`word2prompt.vbs`) converts Word documents into structured YAML representing document-level metadata, page-by-page content, headers, footers, shapes, inline/floating images, connections, footnotes, and comments.

## Format Guidelines

- **Tables**: Any Word tables encountered within a page **must be converted into standard Markdown table format** inside `content`.
- **Text & Hierarchy**: Heading levels, lists, and paragraphs are preserved as clean Markdown in `content`.
- **Multiline Text Handling (Content & Shapes)**:
  - Page `content` and shapes containing multi-line text/descriptions MUST be serialized using standard YAML block scalar syntax (`|-`) with 2-space indentation to preserve paragraph/line-break structures intact.
  - Single-line short text uses standard quoted strings.
- **Drawing Shapes**: Floating shapes, text boxes, and diagrams are captured with geometric bounding coordinates (`left`, `top`, `width`, `height`), shape type, and internal text (single or multi-line).
- **Images & Charts**:
  - **Floating** pictures and charts (`Document.Shapes`) appear in the page's `shapes` list with full coordinates.
  - **Inline** pictures and charts (`Document.InlineShapes`) flow with the text and have no absolute position. They appear in the page's `shapes` list with `inline: true` and only `width`/`height`. In addition, a Markdown image placeholder is inserted into `content` at the exact position where the image occurs in the text flow:
    - With export: `![<alt_text or name>](<image.file>)`
    - Stdout mode: `![<alt_text or name>]()`
  - When `[output]` is specified, every picture/chart is exported as a **PNG** file into the assets directory (non-PNG originals such as JPEG, GIF, BMP, TIFF, EMF, and WMF are converted) and referenced by `image.file` (relative to the YAML file, forward slashes). File names follow `page<NN>_<MM>.png`, numbered in the order the images appear on the page in the YAML output.
  - Pictures are exported from their original embedded bytes, so cropping applied in Word is not reflected in the exported file.
  - In stdout mode, the `image` block is omitted entirely.
  - `image.link_source` is emitted only for linked pictures (the external source path).
  - On export failure, `image.file` is omitted and `image.export_error` describes the error.
  - For pictures, `AlternativeText` is emitted as `alt_text` (omitted if empty) instead of falling back into `text`. For charts, `text` holds the chart title (if any) and `alt_text` holds the alternative text (if any).
  - Images in headers and footers are not exported.
- **Groups Containing Images**: A group shape keeps its concatenated `text`. Pictures and charts inside the group are listed in the group's `images` array, each with `name`, `type`, `alt_text`, coordinates, and `image`.
- **Connections**: Diagram and flowchart connectors capture the relationship linking `begin` and `end` shapes.
- **Footnotes & Comments**: Document footnotes and review comments are captured with their reference context.

## YAML Example

Output written to `out/spec.docx.txt` (images exported to `out/spec.docx.assets/`):

```yaml
document:
  title: "System Architecture Specification"
  author: "Engineering Team"
  total_pages: 5

pages:
  - page: 1
    header: "Company Confidential - Internal Use Only"
    footer: "Page 1 of 5"
    content: |-
      # Document Title
      Section text content line 1

      ![High-level system architecture](spec.docx.assets/page01_01.png)

      | Parameter | Type   | Description           |
      |-----------|--------|-----------------------|
      | timeout   | int    | Request timeout in ms |
      | retries   | int    | Number of retries     |

      Section text content line 2
    shapes:
      - name: "Picture 1"
        type: "Picture"
        inline: true
        alt_text: "High-level system architecture"
        width: 420.0
        height: 240.0
        image:
          file: "spec.docx.assets/page01_01.png"
      - name: "ProcessBox_1"
        type: "Rectangle"
        text: |-
          Start Operation
          (Initialize Session)
        left: 100.0
        top: 150.0
        width: 140.0
        height: 60.0
      - name: "ProcessBox_2"
        type: "Rectangle"
        text: |-
          End Operation
          (Commit & Cleanup)
        left: 320.0
        top: 150.0
        width: 140.0
        height: 60.0
      - name: "Chart 2"
        type: "Chart"
        text: "Request Latency (p95)"
        left: 100.0
        top: 520.0
        width: 360.0
        height: 200.0
        image:
          file: "spec.docx.assets/page01_02.png"
    connections:
      - name: "Connector_1"
        begin: "ProcessBox_1"
        end: "ProcessBox_2"
    footnotes:
      - id: 1
        text: "Reference note or citation content."
    comments:
      - author: "Reviewer Name"
        text: "Review comment regarding this section."
        reference_text: "Section text content line 1"
```

In stdout mode, the same YAML is produced without any `image` blocks, and the `content` placeholder becomes `![High-level system architecture]()`.
