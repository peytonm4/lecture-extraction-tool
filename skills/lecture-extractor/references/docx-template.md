# docx Generation Template

Annotated JavaScript template for lecture extraction with figure embedding
and bulleted content format. Copy and adapt the content sections; the
boilerplate (styles, helpers, page setup) stays the same.

## Setup & Imports

```javascript
const fs = require('fs');
const path = require('path');
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
        ImageRun, HeadingLevel, BorderStyle, WidthType, ShadingType,
        AlignmentType, LevelFormat, PageBreak,
        HorizontalPositionRelativeFrom, HorizontalPositionAlign,
        VerticalPositionRelativeFrom, VerticalPositionAlign,
        TextWrappingType, TextWrappingSide } = require('docx');
```

## Helper Functions

### Bullet Helper

The primary content helper. Most non-table content should use this.

```javascript
// --- Bullet paragraph with optional bold lead-in ---
// Usage:
//   bullet("Mechanism", "Inhibits COX-1 and COX-2 non-selectively")
//   bullet("", "Also inhibits thromboxane A2 synthesis", 1)
//   bullet("", "Rare exception in renal-impaired patients", 2)
function bullet(boldLabel, text, level = 0) {
  const size = level === 0 ? 22 : level === 1 ? 21 : 20;
  const children = [];
  if (boldLabel) {
    children.push(new TextRun({ text: boldLabel + ": ", bold: true, font: "Arial", size }));
  }
  children.push(new TextRun({ text, font: "Arial", size }));
  return new Paragraph({
    numbering: { reference: "bullets", level },
    spacing: { after: 40 },
    children
  });
}

// --- Bullet with multiple TextRun children (for inline formatting) ---
// Usage:
//   bulletRuns([
//     new TextRun({ text: "Onset: ", bold: true, font: "Arial", size: 22 }),
//     new TextRun({ text: "2–4 hours; peak at ", font: "Arial", size: 22 }),
//     new TextRun({ text: "8–12 hours", bold: true, font: "Arial", size: 22 }),
//   ], 0)
function bulletRuns(runs, level = 0) {
  return new Paragraph({
    numbering: { reference: "bullets", level },
    spacing: { after: 40 },
    children: runs
  });
}
```

### Table Helpers

```javascript
// --- Table styling constants ---
const border = { style: BorderStyle.SINGLE, size: 1, color: "999999" };
const borders = { top: border, bottom: border, left: border, right: border };
const cellMargins = { top: 60, bottom: 60, left: 100, right: 100 };

// --- Header cell (dark background, white text) ---
function headerCell(text, width) {
  return new TableCell({
    borders,
    width: { size: width, type: WidthType.DXA },
    shading: { fill: "1F4E79", type: ShadingType.CLEAR },
    margins: cellMargins,
    verticalAlign: "center",
    children: [new Paragraph({
      children: [new TextRun({ text, bold: true, font: "Arial", size: 20, color: "FFFFFF" })]
    })]
  });
}

// --- Standard cell ---
function cell(text, width, opts = {}) {
  const runs = [];
  if (opts.boldPrefix) {
    runs.push(new TextRun({ text: opts.boldPrefix, bold: true, font: "Arial", size: 19 }));
    runs.push(new TextRun({ text, font: "Arial", size: 19 }));
  } else {
    runs.push(new TextRun({ text, font: "Arial", size: 19, bold: opts.bold || false }));
  }
  return new TableCell({
    borders,
    width: { size: width, type: WidthType.DXA },
    shading: opts.shading ? { fill: opts.shading, type: ShadingType.CLEAR } : undefined,
    margins: cellMargins,
    children: [new Paragraph({ children: runs })]
  });
}

// --- Multi-line cell (array of strings → multiple paragraphs) ---
function multiLineCell(lines, width, opts = {}) {
  return new TableCell({
    borders,
    width: { size: width, type: WidthType.DXA },
    shading: opts.shading ? { fill: opts.shading, type: ShadingType.CLEAR } : undefined,
    margins: cellMargins,
    children: lines.map(l =>
      new Paragraph({ children: [new TextRun({ text: l, font: "Arial", size: 19 })] })
    )
  });
}

// --- Rich cell (array of TextRun children → single paragraph) ---
// For cells needing mixed bold/italic/normal inline formatting.
function richCell(runs, width, opts = {}) {
  return new TableCell({
    borders,
    width: { size: width, type: WidthType.DXA },
    shading: opts.shading ? { fill: opts.shading, type: ShadingType.CLEAR } : undefined,
    margins: cellMargins,
    children: [new Paragraph({ children: runs })]
  });
}

// --- Clinical Pearl / Highlight Box ---
// Single-row table with light blue fill for high-yield clinical pearls.
// Usage: place the returned Table directly in the section children array.
function clinicalPearl(text) {
  return new Table({
    width: { size: 9840, type: WidthType.DXA },
    columnWidths: [9840],
    rows: [
      new TableRow({
        children: [
          new TableCell({
            borders,
            width: { size: 9840, type: WidthType.DXA },
            shading: { fill: "DEEAF1", type: ShadingType.CLEAR },
            margins: { top: 80, bottom: 80, left: 120, right: 120 },
            children: [new Paragraph({
              children: [
                new TextRun({ text: "Clinical Pearl: ", bold: true, italics: true,
                               font: "Arial", size: 20, color: "1F4E79" }),
                new TextRun({ text, font: "Arial", size: 20 })
              ]
            })]
          })
        ]
      })
    ]
  });
}
```

### Image Helpers

```javascript
// --- Load image manifest ---
const IMG_WORK_DIR = '/home/claude/img_work';
let imageManifest = { images: [] };
try {
  imageManifest = JSON.parse(
    fs.readFileSync(path.join(IMG_WORK_DIR, 'manifest.json'), 'utf-8')
  );
} catch (e) {
  console.warn('No image manifest found — proceeding without figures.');
}

// --- Global figure counter ---
let figureCounter = 0;

// --- Get images for a specific page range ---
function getImagesForPages(startPage, endPage) {
  return imageManifest.images.filter(
    img => img.source_page >= startPage && img.source_page <= endPage
  );
}

// --- Create a figure (floating right, text wraps left) ---
// Returns a single Paragraph containing the floating image.
// Place this Paragraph at the point in the children array where the
// image should anchor — text AFTER this point wraps around the image
// on the left side. The caption is embedded as alt text (no separate
// caption paragraph needed for floating images, since a centered
// caption below a right-floated image would look broken).
//
// Max display width: ~230pt (~35% of content area). This keeps
// figures as supplementary reference images alongside bulleted text,
// matching the compact lecture-note aesthetic.
function createFigure(imageEntry, captionOverride) {
  figureCounter++;
  const imgPath = path.join(IMG_WORK_DIR, imageEntry.file);

  if (!fs.existsSync(imgPath)) {
    console.warn(`Image not found: ${imgPath}`);
    return [];
  }

  const imgBuffer = fs.readFileSync(imgPath);
  const imgWidth = imageEntry.width_px;
  const imgHeight = imageEntry.height_px;

  // Scale to ~35% of content width (~230pt max)
  const maxWidthPt = 230;
  const scale = Math.min(1, maxWidthPt / imgWidth);
  const displayWidth = Math.round(imgWidth * scale);
  const displayHeight = Math.round(imgHeight * scale);

  // Determine file type from extension
  const ext = path.extname(imageEntry.file).toLowerCase().replace('.', '');
  const imgType = ext === 'jpg' || ext === 'jpeg' ? 'jpg' : 'png';

  const caption = captionOverride || `Figure ${figureCounter}: ${imageEntry.caption_hint}`;

  // EMU conversion: 1 point = 12700 EMU
  // Wrap margins give breathing room between image and text
  const wrapMarginEmu = 114300; // ~9pt gap on all sides

  return [
    new Paragraph({
      children: [
        new ImageRun({
          type: imgType,
          data: imgBuffer,
          transformation: { width: displayWidth, height: displayHeight },
          altText: {
            title: caption,
            description: caption,
            name: imageEntry.file
          },
          floating: {
            horizontalPosition: {
              relative: HorizontalPositionRelativeFrom.COLUMN,
              align: HorizontalPositionAlign.RIGHT,
            },
            verticalPosition: {
              relative: VerticalPositionRelativeFrom.PARAGRAPH,
              offset: 0,
            },
            wrap: {
              type: TextWrappingType.SQUARE,
              side: TextWrappingSide.LEFT,
            },
            margins: {
              top: wrapMarginEmu,
              bottom: wrapMarginEmu,
              left: wrapMarginEmu,
              right: 0,   // flush to right margin
            },
          },
        })
      ]
    })
  ];
}

// --- Batch-insert all figures for a page range ---
// Returns a flat array of Paragraphs to spread into the section children.
// Provide captionMap as { pageNum: "Custom caption" } to override defaults.
function createFiguresForPages(startPage, endPage, captionMap = {}) {
  const images = getImagesForPages(startPage, endPage);
  const paragraphs = [];
  for (const img of images) {
    const override = captionMap[img.source_page] || null;
    paragraphs.push(...createFigure(img, override));
  }
  return paragraphs;
}
```

## Document Skeleton

```javascript
const doc = new Document({
  styles: {
    default: { document: { run: { font: "Arial", size: 22 } } },  // 11pt default
    paragraphStyles: [
      // CRITICAL: Use exact IDs to override built-in styles.
      // CRITICAL: Include `next: "Normal"` so the paragraph AFTER a heading
      //   reverts to body text. Without this, subsequent content inherits
      //   the heading style (wrong size, color, bold).
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal",
        quickFormat: true,
        run: { size: 36, bold: true, font: "Arial", color: "1F4E79" },
        paragraph: { spacing: { before: 360, after: 200 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal",
        quickFormat: true,
        run: { size: 28, bold: true, font: "Arial", color: "2E75B6" },
        paragraph: { spacing: { before: 280, after: 160 }, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal",
        quickFormat: true,
        run: { size: 24, bold: true, font: "Arial", color: "3B8ED0" },
        paragraph: { spacing: { before: 200, after: 120 }, outlineLevel: 2 } },
    ]
  },
  numbering: {
    config: [
      { reference: "bullets", levels: [
        // Level 0: solid bullet (•) — primary content level
        { level: 0, format: LevelFormat.BULLET, text: "\u2022",
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } } },
        // Level 1: open circle (◦) — supporting detail
        { level: 1, format: LevelFormat.BULLET, text: "\u25E6",
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 1440, hanging: 360 } } } },
        // Level 2: small square (▪) — exceptions, caveats — use sparingly
        { level: 2, format: LevelFormat.BULLET, text: "\u25AA",
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 2160, hanging: 360 } } } },
      ]},
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },  // US Letter
        margin: { top: 1440, right: 1200, bottom: 1440, left: 1200 }
      }
    },
    children: [
      // ===== TITLE BLOCK =====
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 100 },
        children: [new TextRun({
          text: "COURSE CODE — Course Name",
          font: "Arial", size: 36, bold: true, color: "1F4E79"
        })]
      }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 100 },
        children: [new TextRun({
          text: "Week N: Topic Title",
          font: "Arial", size: 30, color: "2E75B6"
        })]
      }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 400 },
        children: [new TextRun({
          text: "Subtopic 1 | Subtopic 2 | Subtopic 3",
          font: "Arial", size: 22, color: "666666", italics: true
        })]
      }),

      // ===== CONTENT SECTIONS =====

      // --- Section heading ---
      new Paragraph({ heading: HeadingLevel.HEADING_1,
        children: [new TextRun("1. Section Title")] }),

      // --- Subsection heading ---
      new Paragraph({ heading: HeadingLevel.HEADING_2,
        children: [new TextRun("1.1 Subsection Title")] }),

      // --- Bulleted content (primary format) ---
      bullet("Mechanism", "Increases uveoscleral outflow via prostaglandin F2α receptor agonism"),
      bullet("Onset", "2–4 hours; peak effect at 8–12 hours"),
      bullet("Agents", "Latanoprost 0.005%, Travoprost 0.004%, Bimatoprost 0.01%", 1),
      bullet("", "All dosed once daily in the evening", 1),
      bullet("", "Generic latanoprost is first-line in most formularies", 2),

      // --- Inserting figures for this section ---
      // Place the figure Paragraph BEFORE the bullets it relates to.
      // The image floats right; subsequent bullets wrap on the left.
      ...createFiguresForPages(3, 5, {
        3: "Figure 1: Diagram of the autonomic nervous system",
        // Pages 4 and 5 will use auto-generated captions
      }),

      // --- Clinical pearl highlight box ---
      clinicalPearl("Prostaglandin analogs can cause irreversible iris darkening " +
        "in hazel/green eyes — counsel patients before starting therapy."),

      // --- Page break between major sections ---
      new Paragraph({ children: [new PageBreak()] }),

      // ===== TABLE PATTERNS =====

      // Pattern A: Property/Details (for drug classes, system specs, etc.)
      // Two columns — property name on left, details on right.
      new Table({
        width: { size: 9840, type: WidthType.DXA },
        columnWidths: [2460, 7380],
        rows: [
          new TableRow({ children: [headerCell("Property", 2460), headerCell("Details", 7380)] }),
          new TableRow({ children: [cell("Mechanism", 2460, { bold: true }), cell("Description here", 7380)] }),
          new TableRow({ children: [cell("Agents", 2460, { bold: true }), multiLineCell(["Agent 1", "Agent 2"], 7380)] }),
          new TableRow({ children: [cell("Side Effects", 2460, { bold: true }),
            richCell([
              new TextRun({ text: "Common: ", bold: true, font: "Arial", size: 19 }),
              new TextRun({ text: "conjunctival hyperemia, iris darkening", font: "Arial", size: 19 })
            ], 7380)] }),
        ]
      }),

      // Pattern B: Comparison (for side-by-side entities)
      // N+1 columns — first column is attribute, remaining are entities.

      // Pattern C: Protocol/Order Set (for emergency procedures)
      // Four columns — Medication/Step, Dose, Mechanism, Considerations.

      // --- Figures after a table (e.g., a treatment algorithm diagram) ---
      ...createFiguresForPages(12, 12, {
        12: "Figure 4: Acute treatment algorithm flowchart"
      }),
    ]
  }]
});

// ===== WRITE & VALIDATE =====
Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("/home/claude/output.docx", buffer);
  console.log("Done");
});
```

## Content Width Reference

With the margin setup above (1200 DXA left + 1200 DXA right):
- Total content width: 12240 - 2400 = **9840 DXA**
- All table widths should sum to 9840 DXA
- Column widths must sum to exactly 9840
- **Max image display width: ~230 points** (~35% of content area, right-floated)
- Text wraps on the left side of floated images, leaving ~240pt for bullets

Common splits:
| Columns | Widths |
|---------|--------|
| 2 equal | 4920 + 4920 |
| 2 (label + content) | 2460 + 7380 |
| 3 equal | 3280 + 3280 + 3280 |
| 3 (label + 2 content) | 2400 + 3720 + 3720 |
| 4 equal | 2460 + 2460 + 2460 + 2460 |
| 4 varied | 2200 + 1800 + 2800 + 3040 |

## Image Sizing Quick Reference

Images are right-floated at ~35% content width (230pt max). This keeps
figures as compact reference visuals alongside bulleted text.

| Source Image Size | Display Size (scaled) | Notes |
|-------------------|-----------------------|-------|
| 800 × 600 | 230 × 172 | Scaled to max width |
| 400 × 300 | 230 × 172 | Scaled to max width |
| 1200 × 900 | 230 × 172 | Scaled to max width |
| 600 × 800 | 172 × 230 | Portrait — scaled by height |
| 200 × 200 | 200 × 200 | Small — no scaling needed |
| 150 × 150 | 150 × 150 | Minimum size from extractor |

The scaling formula: `scale = min(1, 230 / width)`, applied to both dimensions.

## Common Rendering Bugs & Fixes

| Bug | Cause | Fix |
|-----|-------|-----|
| Black table cell backgrounds | `ShadingType.SOLID` | Always use `ShadingType.CLEAR` |
| Tables collapse in Google Docs | `WidthType.PERCENTAGE` | Always use `WidthType.DXA` |
| Tables render with wrong widths | Missing dual widths | Set BOTH `columnWidths` on Table AND `width` on each TableCell |
| Content after heading is wrong size/color | Missing `next: "Normal"` on heading style | Add `next: "Normal"` to every heading paragraphStyle |
| Bullet shows raw unicode char | Using `new TextRun("• Item")` | Use `LevelFormat.BULLET` with numbering config |
| Table cell text crammed to edges | Missing cell margins | Add `margins: { top: 60, bottom: 60, left: 100, right: 100 }` |
| Image overflows page | No width scaling | Always compute `scale = Math.min(1, 230 / imgWidth)` |
| Image missing in output | Missing `type` on ImageRun | Always specify `type: "png"` or `type: "jpg"` |
| Image has no alt text warning | Incomplete altText | Include all three: `title`, `description`, `name` |

## Validation & PDF Conversion

Always run after generation:
```bash
python /mnt/skills/public/docx/scripts/office/validate.py output.docx
```

If validation fails, unpack, fix XML, repack:
```bash
python /mnt/skills/public/docx/scripts/office/unpack.py output.docx unpacked/
# ... fix issues ...
python /mnt/skills/public/docx/scripts/office/pack.py unpacked/ fixed.docx --original output.docx
```

After validation passes, convert to PDF:
```bash
python /mnt/skills/public/docx/scripts/office/soffice.py --headless --convert-to pdf output.docx
```

Deliver both files — PDF as primary (locked rendering), .docx as editable backup.
