# PowerPoint Output Format Specification

The PowerPoint extraction script (`ppt2prompt.vbs`) converts PowerPoint presentations (`.pptx`, `.pptm`, `.ppt`) into structured YAML representing presentation-level metadata, slide-by-slide metadata, speaker notes, shapes (including text boxes, titles, tables, diagrams, images, charts, and media), connections, and slide comments.

## Format Guidelines

- **Slide Model (Shape-Centric)**: In PowerPoint's object model, all visual elements on a slide (titles, body text, tables, charts, diagrams) are `Shapes` located in `Slide.Shapes`. Visual elements are sorted and presented in natural reading order (top-to-bottom, left-to-right).
- **Text & Multi-line Formatting**:
  - Shapes often contain multi-line text, bullet points, or multiple paragraphs.
  - **Multi-line text** MUST be serialized using the YAML block scalar format (`text: |-`) with proper 2-space indentation to preserve line breaks and hierarchical formatting intact.
  - **Single-line text** can use standard quoted strings (e.g., `text: "Title Text"`).
- **Tables as Shapes**: Any table shapes on a slide are converted into standard Markdown table format inside the shape's `markdown_table` property (using `markdown_table: |-`).
- **Drawing Shapes & Diagram Nodes**: Visual shapes, geometric figures, and diagram nodes are captured with bounding coordinates (`left`, `top`, `width`, `height`), text (single or multi-line), and shape types.
- **Images & Charts (`image`)**:
  - Applies to shapes of type `Picture`, `LinkedPicture`, and `Chart`, to placeholders containing a picture or chart, and to pictures/charts nested inside groups. Slide master/layout graphics (e.g., repeated logos) are not exported.
  - When `[output]` is specified, each one is rendered as displayed (crop, rotation, and effects applied) via `Shape.Export` into a PNG file in the assets directory and referenced by `image.file` (relative to the YAML file, forward slashes). File names follow `slide<NN>_<MM>.png`.
  - In stdout mode, the `image` block is omitted entirely.
  - `image.link_source` is emitted only for linked pictures (the external source path).
  - On export failure, `image.file` is omitted and `image.export_error` describes the error.
  - For pictures, `AlternativeText` is emitted as `alt_text` (omitted if empty) instead of falling back into `text`. For charts, `text` holds the chart title (if any) and `alt_text` holds the alternative text (if any).
- **Groups Containing Images**: A group shape keeps its concatenated `text`. Pictures and charts inside the group are listed in the group's `images` array, each with `name`, `type`, `alt_text`, coordinates, and `image`.
- **Connections & Flowcharts**: Diagram connectors capture logical relationships linking `begin` and `end` shapes.
- **Speaker Notes (`notes`)**: Speaker notes from each slide are extracted to provide critical contextual details for LLMs, formatted using `notes: |-`.
- **Comments**: Reviewer comments on slides are captured with author and comment text.

## YAML Example

Output written to `out/strategy.pptx.txt` (images exported to `out/strategy.pptx.assets/`):

```yaml
presentation:
  title: "Q3 Product Strategy & Roadmap"
  author: "Product Strategy Team"
  total_slides: 10
  slide_width: 960.0
  slide_height: 540.0

slides:
  - slide: 1
    title: "Executive Summary"
    layout: "Title and Content"
    notes: |-
      Emphasize the 25% growth in enterprise adoption during this section.
    shapes:
      - name: "Title 1"
        type: "Title"
        text: "Executive Summary"
        left: 50.0
        top: 30.0
        width: 860.0
        height: 50.0

      - name: "StatusBadge"
        type: "RoundedRectangle"
        text: "On Track"
        left: 780.0
        top: 30.0
        width: 120.0
        height: 36.0

      - name: "Content Placeholder 2"
        type: "TextBox"
        text: |-
          - Achieved 120% of quarterly revenue targets.
          - Completed Phase 1 migration to cloud-native infrastructure:
            - Microservices decomposed
            - CI/CD automated
        left: 50.0
        top: 95.0
        width: 520.0
        height: 100.0

      - name: "Picture 4"
        type: "Picture"
        alt_text: "Cloud-native architecture overview diagram"
        left: 600.0
        top: 95.0
        width: 310.0
        height: 180.0
        image:
          file: "strategy.pptx.assets/slide01_01.png"

      - name: "Table 3"
        type: "Table"
        markdown_table: |-
          | Milestone | Target Date | Status      |
          |-----------|-------------|-------------|
          | Alpha MVP | 2026-Q1     | Completed   |
          | Beta GA   | 2026-Q3     | In Progress |
        left: 50.0
        top: 210.0
        width: 520.0
        height: 140.0

      - name: "Chart 5"
        type: "Chart"
        text: "Enterprise Adoption by Quarter"
        left: 600.0
        top: 290.0
        width: 310.0
        height: 200.0
        image:
          file: "strategy.pptx.assets/slide01_02.png"

      - name: "Node_Source"
        type: "Rectangle"
        text: |-
          Data Ingestion
          (Kafka / CDC)
        left: 100.0
        top: 380.0
        width: 140.0
        height: 60.0

      - name: "Node_Target"
        type: "Rectangle"
        text: |-
          AI Processing Engine
          (Prompt Pipeline)
        left: 320.0
        top: 380.0
        width: 140.0
        height: 60.0
    connections:
      - name: "Connector_Flow_1"
        begin: "Node_Source"
        end: "Node_Target"
        direction: "forward"
    comments:
      - author: "Reviewer Name"
        text: "Please double check the target date for Beta GA."
```

In stdout mode, the same YAML is produced without any `image` blocks.
