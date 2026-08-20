# Word Output Format Specification

The Word extraction script (`word2prompt.vbs`) converts Word documents into structured YAML representing document-level metadata, page-by-page content, headers, footers, shapes, connections, footnotes, and comments.

## Format Guidelines

- **Tables**: Any Word tables encountered within a page **must be converted into standard Markdown table format** inside `content`.
- **Text & Hierarchy**: Heading levels, lists, and paragraphs are preserved as clean Markdown in `content`.
- **Multiline Text Handling (Content & Shapes)**:
  - Page `content` and shapes containing multi-line text/descriptions MUST be serialized using standard YAML block scalar syntax (`|-`) with 2-space indentation to preserve paragraph/line-break structures intact.
  - Single-line short text uses standard quoted strings.
- **Drawing Shapes**: Floating shapes, text boxes, and diagrams are captured with geometric bounding coordinates (`left`, `top`, `width`, `height`), shape type, and internal text (single or multi-line).
- **Connections**: Diagram and flowchart connectors capture the relationship linking `begin` and `end` shapes.
- **Footnotes & Comments**: Document footnotes and review comments are captured with their reference context.

## YAML Example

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

      | Parameter | Type   | Description           |
      |-----------|--------|-----------------------|
      | timeout   | int    | Request timeout in ms |
      | retries   | int    | Number of retries     |

      Section text content line 2
    shapes:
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
