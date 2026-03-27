# Lecture Extractor — Claude Code Instructions

Convert medical/clinical lecture slide decks (PDF or PPTX) into structured,
study-ready Word documents (.docx) using a bulleted, scannable format.

---

## Setup

### Dependencies

Install locally (not globally) inside the project directory:

```bash
npm install docx
pip install python-docx pymupdf python-pptx Pillow
```

- **pymupdf** (`fitz`) — PDF text extraction and image extraction
- **python-pptx** — PPTX text extraction
- **docx** (npm) — .docx generation via Node.js; must be installed locally so `build.mjs` can resolve it via `node_modules/`

### Directory Structure

This tool operates within the following fixed structure — do not deviate:

```
lecture-extraction-tool/
├── CLAUDE.md                      ← this file
├── skills/                        ← skill references (do not modify)
├── Inbound/                       ← place PDF/PPTX files here before running
└── Outbound/                      ← completed .docx files are written here
```

**One file in → one file out.** Every file in `Inbound/` gets its own `.docx` in
`Outbound/`. Never merge multiple lectures into a single output file.

Create folders if missing:
```bash
mkdir -p "lecture-extraction-tool/skills" \
         "lecture-extraction-tool/Inbound" \
         "lecture-extraction-tool/Outbound"
```

---

## How to Invoke

Just tell Claude:
- `"Extract Inbound/Week3_Cardiology.pdf"`
- `"Process all files in Inbound/"`
- `"Convert Inbound/Pharm_Renal.pptx into bulleted notes"`

**Batch rule**: if multiple files are in `Inbound/`, process each independently
and produce a separate `.docx` per file in `Outbound/`. Five files in = five files out.

---

## Workflow Claude Follows

### Step 1: Read the Source File

**For PDF:**
```python
import fitz  # pymupdf
doc = fitz.open("Inbound/file.pdf")
slides = [page.get_text("text") for page in doc]
```

**For PPTX:**
```python
from pptx import Presentation
prs = Presentation("Inbound/file.pptx")
slides = []
for slide in prs.slides:
    text = "\n".join(
        shape.text for shape in slide.shapes if shape.has_text_frame
    )
    slides.append(text)
```

If a PDF yields mostly empty pages (image-only/scanned), stop and notify the user
— suggest running OCR first via `ocrmypdf Inbound/file.pdf Inbound/file_ocr.pdf`.

### Step 1b: Extract Figures

**Before analyzing content**, run the extraction script. It handles both PDF and
PPTX, applies multi-layer filtering (backgrounds, stock photos, template logos,
section dividers, dedup), and falls back to full-page rendering for vector figures.

Derive `STEM` from the input filename (no extension). Use a per-file temp dir so
batch runs don't collide.

```bash
# Install deps if missing (Pillow required by extraction script)
pip install pymupdf python-pptx Pillow --break-system-packages 2>/dev/null

# Set paths (substitute actual filename stem)
STEM="Week3_Cardiology"   # basename without extension
INPUT="Inbound/${STEM}.pdf"   # or .pptx
IMG_DIR="/tmp/lecture_figures/${STEM}"

python skills/lecture-extractor/scripts/extract_images.py "$INPUT" "$IMG_DIR"
```

This produces:
- `$IMG_DIR/images/` — extracted PNG files
- `$IMG_DIR/manifest.json` — metadata array used by the docx builder

The script filters out: icons (<150px), extreme aspect ratios, solid-color fills,
slide template backgrounds (large + dark edges), stock photos (large + high color
complexity), section divider decorations (large image + <10 words on page),
repeated-dimension template elements (logos/watermarks), and semantic-aware perceptual
deduplication (visually similar images on pages with different topics are kept separately —
dedup only fires when both the hash AND the surrounding page text are similar).
Trust the manifest — do not attempt to re-filter what the script already excluded.

**Immediately after extraction, run the multi-figure audit and record the results.
Inject the output directly into any build agent prompt — do not rely on the agent to run this itself.**

```python
import json
from collections import Counter
m = json.load(open(f'{IMG_DIR}/manifest.json'))
page_counts = Counter(img['source_page'] for img in m['images'])
multi = {p: c for p, c in sorted(page_counts.items()) if c > 1}
print('Total images:', len(m['images']))
print('Multi-figure pages:', multi)
```

Include in every build agent prompt:
```
Multi-figure pages (MUST handle every one before writing any build code): {5: 2, 19: 2, ...}
For each: use sideBySideFigures() if < 6 bullets in that section, otherwise interleave with 3+ bullets between figures.
createFiguresForPages() is FORBIDDEN on any page listed above.
```

### Step 2: Analyze Structure

Before generating any code, identify:
1. **Topic groupings** — which slides belong to the same section
2. **Content types present** — definitions, mechanisms, drug tables, treatment
   algorithms, comparison tables, emergency protocols, clinical pearls
3. **Table candidates** — any repeated slide structure (drug class after drug class,
   condition after condition) → convert to consistent tables
4. **Heading hierarchy** — map slide groupings to H1 / H2 / H3

### Step 3: Generate the .docx

Use Node.js with the `docx` npm package. Write a script to `Outbound/build.mjs`,
execute it with `node Outbound/build.mjs`, then delete the script after success.

#### Page Setup
```javascript
import { Document, Packer } from "docx";

const doc = new Document({
  styles: { ... },  // see Typography below
  numbering: { ... },  // see Bullet Config below
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 1440, right: 1200, bottom: 1440, left: 1200 }
      }
    },
    children: [ ...allParagraphsAndTables ]
  }]
});

const buffer = await Packer.toBuffer(doc);
fs.writeFileSync("Outbound/FileName.docx", buffer);
```

#### Typography
```javascript
styles: {
  default: {
    document: {
      run: { font: "Arial", size: 22 }  // 11pt = 22 half-points
    }
  },
  paragraphStyles: [
    {
      id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal",
      run: { size: 36, bold: true, color: "1F4E79" },
      paragraph: {
        spacing: { before: 560, after: 120 },
        outlineLevel: 0
      }
    },
    {
      id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal",
      run: { size: 28, bold: true, color: "2E75B6" },
      paragraph: {
        spacing: { before: 200, after: 80 },
        outlineLevel: 1
      }
    },
    {
      id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal",
      run: { size: 24, bold: true, color: "3B8ED0" },
      paragraph: {
        spacing: { before: 160, after: 60 },
        outlineLevel: 2
      }
    }
  ]
}
```

#### Bullet Config
```javascript
import { LevelFormat } from "docx";

numbering: {
  config: [{
    reference: "bullet-list",
    levels: [
      {
        level: 0, format: LevelFormat.BULLET, text: "\u2022",
        alignment: "left",
        style: {
          paragraph: { indent: { left: 720, hanging: 360 } },
          run: { font: "Arial", size: 22 }
        }
      },
      {
        level: 1, format: LevelFormat.BULLET, text: "\u25E6",
        alignment: "left",
        style: {
          paragraph: { indent: { left: 1440, hanging: 360 } },
          run: { font: "Arial", size: 21 }
        }
      },
      {
        level: 2, format: LevelFormat.BULLET, text: "\u25AA",
        alignment: "left",
        style: {
          paragraph: { indent: { left: 2160, hanging: 360 } },
          run: { font: "Arial", size: 20, italics: true }
        }
      }
    ]
  }]
}
```

Always use `LevelFormat.BULLET` — never the raw string `"bullet"` or unicode bullet characters directly in TextRun.

#### Creating a Bullet Paragraph
```javascript
import { Paragraph, TextRun, NumberingFormat } from "docx";

function bullet(boldLabel, text, level = 0) {
  return new Paragraph({
    numbering: { reference: "bullet-list", level },
    children: [
      ...(boldLabel ? [new TextRun({ text: boldLabel + ": ", bold: true, size: 22 })] : []),
      new TextRun({ text, size: level === 0 ? 22 : level === 1 ? 21 : 20 })
    ]
  });
}

// Usage:
bullet("Mechanism", "Inhibits COX-1 and COX-2 non-selectively")
bullet("", "Also inhibits thromboxane A2 synthesis", 1)
```

#### Embedding Images (Figures)

Figures are **right-floated at ~35% content width (~230pt)** with text wrapping
on the left. This keeps images as compact reference visuals alongside bulleted
content. Do **not** add a separate caption paragraph — captions are embedded as
`altText` on the ImageRun only (a caption paragraph looks broken under a
floating image).

Set `IMG_DIR` at the top of `build.mjs` to match the path used in Step 1b
(substitute the actual stem). Load the manifest and define these helpers:

```javascript
import {
  ImageRun, TextWrappingType, TextWrappingSide,
  HorizontalPositionRelativeFrom, VerticalPositionRelativeFrom
} from "docx";
import fs from "fs";
import path from "path";

// Match the IMG_DIR used in Step 1b
const IMG_DIR = "/tmp/lecture_figures/STEM";  // replace STEM

let imageManifest = { images: [] };
try {
  imageManifest = JSON.parse(fs.readFileSync(`${IMG_DIR}/manifest.json`, "utf8"));
} catch (e) {
  console.warn("No image manifest — proceeding without figures.");
}

// Global figure counter — increments across the whole document
let figureCounter = 0;

// Returns all manifest entries whose source_page falls in [startPage, endPage]
function getImagesForPages(startPage, endPage) {
  return imageManifest.images.filter(
    img => img.source_page >= startPage && img.source_page <= endPage
  );
}

// Creates a right-floated image paragraph. Caption is alt text only.
// IMPORTANT: always specify type ("png"/"jpg") — omitting causes .undefined extension.
// transformation uses POINTS (not DXA). Wrap margins in EMU: 1pt = 12,700 EMU.
// Use HorizontalPositionRelativeFrom.COLUMN (not PAGE) to respect margins.
function createFigure(imageEntry, captionOverride) {
  figureCounter++;
  const imgPath = path.join(IMG_DIR, imageEntry.file);
  if (!fs.existsSync(imgPath)) return [];

  const imgBuffer = fs.readFileSync(imgPath);
  const maxWidthPt = 221;  // ~45% of content width (492 pt); LibreOffice falls back to native px if too large
  const scale = Math.min(1, maxWidthPt / imageEntry.width_px);
  const displayWidth  = Math.round(imageEntry.width_px  * scale);
  const displayHeight = Math.round(imageEntry.height_px * scale);
  const ext = path.extname(imageEntry.file).toLowerCase().replace(".", "");
  const imgType = (ext === "jpg" || ext === "jpeg") ? "jpg" : "png";
  const caption = captionOverride || `Figure ${figureCounter}: ${imageEntry.caption_hint}`;

  return [
    new Paragraph({
      children: [new ImageRun({
        type: imgType,
        data: imgBuffer,
        transformation: { width: displayWidth, height: displayHeight },
        altText: { title: caption, description: caption, name: imageEntry.file, id: figureCounter },
        floating: {
          horizontalPosition: {
            relative: HorizontalPositionRelativeFrom.COLUMN,
            align: "right"
          },
          verticalPosition: {
            relative: VerticalPositionRelativeFrom.PARAGRAPH,
            offset: 0
          },
          wrap: {
            type: TextWrappingType.SQUARE,
            side: TextWrappingSide.LEFT
          },
          margins: { top: 0, bottom: 114300, left: 114300, right: 0 }  // 9pt in EMU
        }
      })]
    })
  ];
}

// Batch helper — inserts all figures for a page range.
// captionMap: { pageNum: "Custom caption string" } — omit for auto captions.
function createFiguresForPages(startPage, endPage, captionMap = {}) {
  return getImagesForPages(startPage, endPage).flatMap(img =>
    createFigure(img, captionMap[img.source_page] || null)
  );
}
```

Insert figures **before** the bullets/table they relate to (floating image
appears alongside content as text flows):
```javascript
// Single-figure pages — createFiguresForPages is fine:
...createFiguresForPages(12, 12),

// All figures from slides 3–5, with a custom caption for page 3:
...createFiguresForPages(3, 5, { 3: "Figure 1: Autonomic nervous system pathways" }),
```

**CRITICAL — never place two figure paragraphs back-to-back.** Floating images
anchored to consecutive empty paragraphs both get `positionV offset=0` and stack
on top of each other, making all but the first invisible.

**`createFiguresForPages()` is FORBIDDEN on any page range that contains a multi-figure page.** It always produces back-to-back anchors and will silently drop all but the first image. It is only safe for single-figure pages.

#### Mandatory Pre-Build Step — Multi-Figure Audit

**You MUST run this audit before writing a single line of the build script.** Do not proceed to writing code until you have the list of multi-figure pages in hand and a plan for each one.

```python
import json
from collections import Counter
m = json.load(open('/tmp/lecture_figures/STEM/manifest.json'))
page_counts = Counter(img['source_page'] for img in m['images'])
multi = {p: c for p, c in sorted(page_counts.items()) if c > 1}
print('Multi-figure pages:', multi)
print('Total images:', len(m['images']))
```

For every page listed in `multi`, choose a handling strategy BEFORE writing code:

| Condition | Strategy |
|-----------|----------|
| 2 figures, section has < 6 bullets | `sideBySideFigures(img1, img2, cap1, cap2)` — inline, deterministic |
| 2 figures, section has >= 6 bullets | Interleave: `createFigure(img1)` … 3+ bullets … `createFigure(img2)` |
| 3+ figures | Interleave each with at least 3 bullets between them |

When in doubt, use `sideBySideFigures`. It is always safe. Interleaving is optional and only better when there is clearly enough surrounding content.

For pages with 2+ figures that you handle via interleaving:
```javascript
// BAD — figures stack and only first is visible:
...createFiguresForPages(5, 5),   // NEVER DO THIS on a multi-figure page
bullet("First bullet"),

// GOOD — interleaved (only use when section has >= 6 bullets):
const p5imgs = getImagesForPages(5, 5);
...(p5imgs[0] ? createFigure(p5imgs[0]) : []),
bullet("First bullet"),
bullet("Second bullet"),
bullet("Third bullet"),
...(p5imgs[1] ? createFigure(p5imgs[1]) : []),
bullet("Fourth bullet"),
bullet("Fifth bullet"),
```

**When a page has exactly 2 figures and insufficient content to separate anchor points**, use `sideBySideFigures` instead of two floating `createFigure` calls. This places both images inline in a borderless 2-column table — positioning is deterministic and overlap is impossible.

```javascript
// Use when: 2 figures on one page, section has <6 bullets (not enough vertical separation)
// Use when: figures are a natural pair (front/side view, before/after, comparison)
function sideBySideFigures(img1, img2, cap1, cap2) {
  const maxWidthPt = 230; // each column ~246pt (4920 DXA), leave margin
  function inlineImg(entry, caption) {
    const imgPath = path.join(IMG_DIR, entry.file);
    if (!fs.existsSync(imgPath)) return new Paragraph({ children: [] });
    const buf = fs.readFileSync(imgPath);
    const scale = Math.min(1, maxWidthPt / entry.width_px);
    const w = Math.round(entry.width_px * scale);
    const h = Math.round(entry.height_px * scale);
    const ext = path.extname(entry.file).toLowerCase().replace(".", "");
    const imgType = (ext === "jpg" || ext === "jpeg") ? "jpg" : "png";
    figureCounter++;
    return new Paragraph({ children: [new ImageRun({
      type: imgType, data: buf,
      transformation: { width: w, height: h },
      altText: { title: caption, description: caption, name: entry.file, id: figureCounter }
    })] });
  }
  const noBorder = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
  return [new Table({
    width: { size: 9840, type: WidthType.DXA },
    columnWidths: [4920, 4920],
    rows: [new TableRow({ children: [
      new TableCell({
        width: { size: 4920, type: WidthType.DXA },
        margins: { top: 60, bottom: 60, left: 0, right: 120 },
        borders: { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder },
        children: [inlineImg(img1, cap1)]
      }),
      new TableCell({
        width: { size: 4920, type: WidthType.DXA },
        margins: { top: 60, bottom: 60, left: 120, right: 0 },
        borders: { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder },
        children: [inlineImg(img2, cap2)]
      })
    ]})]
  })];
}

// Usage — replaces the two separate createFigure calls:
const p5imgs = getImagesForPages(5, 5);
...(p5imgs[0] && p5imgs[1]
  ? sideBySideFigures(p5imgs[0], p5imgs[1], "Head regions - frontal view", "Head regions - lateral view")
  : p5imgs[0] ? createFigure(p5imgs[0]) : []),
bullet("Skull regions", "Named after underlying bones of the skull", 0),
```

Note: cells will match the height of the taller image — the shorter image gets whitespace below. Acceptable for reference diagrams.

#### Table Standards
```javascript
import { Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType } from "docx";

// Always DXA widths — never percentages (breaks Google Docs)
// ALWAYS specify columnWidths — omitting causes every <w:gridCol> to default to
// 100 DXA, collapsing cells to ~one character wide with text rendered vertically.
// columnWidths must be an array matching the sum of each column's DXA width:
//   new Table({ width: { size: 9840, type: WidthType.DXA }, columnWidths: [2100, 3870, 3870], ... })
// For single-column tables (e.g. clinical pearl boxes): columnWidths: [9840]
//
// Header row: fill #1F4E79, white bold text
// Cell margins: top/bottom 60, left/right 100
// Borders: SINGLE, size 1, color #999999
// Shading: ShadingType.CLEAR only — NEVER ShadingType.SOLID (causes black fills)
// Table body text: 9.5pt (size: 19) for density without sacrificing readability

function headerCell(text, widthDxa) {
  return new TableCell({
    width: { size: widthDxa, type: WidthType.DXA },
    shading: { type: ShadingType.CLEAR, fill: "1F4E79" },
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    children: [new Paragraph({
      children: [new TextRun({ text, bold: true, color: "FFFFFF", size: 20 })]
    })]
  });
}
```

#### Reusable Helper Functions

Copy these into every `build.mjs` — they are tested and consistent with all style rules above.

```javascript
// ── HEADING / STRUCTURE HELPERS ─────────────────────────────────────────────
function h1(text) {
  return new Paragraph({ style: "Heading1", children: [new TextRun({ text, size: 36, bold: true, color: "1F4E79" })] });
}
function h2(text) {
  return new Paragraph({ style: "Heading2", children: [new TextRun({ text, size: 28, bold: true, color: "2E75B6" })] });
}
function h3(text) {
  return new Paragraph({ style: "Heading3", children: [new TextRun({ text, size: 24, bold: true, color: "3B8ED0" })] });
}
function spacer() {
  return new Paragraph({ children: [new TextRun({ text: "" })] });
}

// ── BULLET HELPER ────────────────────────────────────────────────────────────
function bullet(boldLabel, text, level = 0) {
  return new Paragraph({
    numbering: { reference: "bullet-list", level },
    children: [
      ...(boldLabel ? [new TextRun({ text: boldLabel + ": ", bold: true, size: 22 - level })] : []),
      new TextRun({ text, size: level === 0 ? 22 : level === 1 ? 21 : 20 })
    ]
  });
}

// ── TABLE CELL HELPERS ───────────────────────────────────────────────────────
function headerCell(text, widthDxa) {
  return new TableCell({
    width: { size: widthDxa, type: WidthType.DXA },
    shading: { type: ShadingType.CLEAR, fill: "1F4E79" },
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    children: [new Paragraph({ children: [new TextRun({ text, bold: true, color: "FFFFFF", size: 20 })] })]
  });
}
function bodyCell(text, widthDxa, fill = "FFFFFF") {
  const content = Array.isArray(text) ? text : [new Paragraph({ children: [new TextRun({ text, size: 19 })] })];
  return new TableCell({
    width: { size: widthDxa, type: WidthType.DXA },
    shading: { type: ShadingType.CLEAR, fill },
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 1, color: "999999" },
      bottom: { style: BorderStyle.SINGLE, size: 1, color: "999999" },
      left: { style: BorderStyle.SINGLE, size: 1, color: "999999" },
      right: { style: BorderStyle.SINGLE, size: 1, color: "999999" }
    },
    children: content
  });
}

// ── CLINICAL PEARL BOX ───────────────────────────────────────────────────────
// Single-row, single-column table with light blue fill and bold italic text.
// Use for high-yield clinical pearls — place inline between bullets/sections.
function pearlBox(text) {
  return new Table({
    width: { size: 9840, type: WidthType.DXA },
    columnWidths: [9840],
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: 9840, type: WidthType.DXA },
            shading: { type: ShadingType.CLEAR, fill: "DEEAF1" },
            margins: { top: 80, bottom: 80, left: 120, right: 120 },
            borders: {
              top: { style: BorderStyle.SINGLE, size: 2, color: "2E75B6" },
              bottom: { style: BorderStyle.SINGLE, size: 2, color: "2E75B6" },
              left: { style: BorderStyle.SINGLE, size: 2, color: "2E75B6" },
              right: { style: BorderStyle.SINGLE, size: 2, color: "2E75B6" }
            },
            children: [new Paragraph({ children: [new TextRun({ text: "Clinical Pearl: " + text, bold: true, italics: true, size: 20, color: "1F4E79" })] })]
          })
        ]
      })
    ]
  });
}
```

#### Standard Import Block

Use this at the top of every `build.mjs`. The absolute path avoids resolution issues regardless of where the script runs from. `LevelFormat` IS exported; `NumberingFormat` and `PageBreak` are NOT.

```javascript
import {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  WidthType, BorderStyle, ShadingType, ImageRun,
  TextWrappingType, TextWrappingSide,
  HorizontalPositionRelativeFrom, VerticalPositionRelativeFrom,
  LevelFormat
} from "/Users/Peyton/repos/lecture-extraction-tool/node_modules/docx/dist/index.mjs";
import fs from "fs";
import path from "path";
```

---

## Content Rules

### Default: Bullets Over Prose

The output is a **scan-first document**, not an essay. Prefer bullets everywhere
except for a single-sentence transition between major H1 sections when needed.

**Pattern for every bullet:**
```
• Bold Keyword: concise explanation (1–2 lines max)
  ◦ Sub-detail or qualifier
    ▪ Edge case or exception — use sparingly
```

### Unicode — Do Not Use Special Characters in TextRun text

**Never** use the following Unicode characters in any `TextRun` text string — they
trigger vertical/rotated text rendering bugs in Google Docs and Microsoft Word:

| Avoid | Use instead |
|-------|-------------|
| `→` (U+2192) | `->` |
| `–` (U+2013 en dash) | `-` |
| `°` (U+00B0 degree) | `deg` |
| `≤` `≥` | `<=` `>=` |
| `×` | `x` |

This applies to bullet text, table cell text, and clinical pearl text. The bullet
characters `•` `◦` `▪` used in numbering config are fine — they are not in TextRun
strings.

### Clinical Content — Non-Negotiable Rules

- **Preserve exact**: drug names, dosages, concentrations, percentage ranges
- **Never generalize contraindications**: keep "asthma/COPD" as-is, not "respiratory conditions"
- **Emergency protocols**: preserve step order and conditional logic as numbered bullets
  - e.g., `1. Hold pilocarpine until IOP <= 40 mmHg`
- **Clinical pearls**: box these visually — use a single-row table with light blue
  fill (`#DEEAF1`) and italic bold text

### When to Use Tables vs. Bullets

| Use a TABLE when... | Use BULLETS when... |
|---------------------|---------------------|
| Same structure repeats per drug/condition | One-off properties or facts |
| Side-by-side comparison of 2+ entities | Sequential steps without parallel structure |
| Emergency order sets / protocols | Definitions, pathophysiology bullets |
| Algorithm with dose + mechanism + notes | Clinical pearls (unless many — then table) |

### Medical Table Templates

**Drug class table** (repeat per class):
| Property | Details |
|----------|---------|
| Mechanism | |
| Agents | |
| Dosing | |
| Key Advantages | |
| Side Effects | |
| Contraindications | |

**Comparison table**: equal-width columns, one per entity, dark header per entity.

**Emergency order set**: 4 columns — Medication / Dose / Mechanism / Key Considerations.
Add monitoring and nursing notes as bullets immediately after the table.

### What to Exclude

- Slide numbers, logos, copyright footers, decorative elements
- Agenda/TOC slides (the document structure replaces them)
- Duplicate content across slides — consolidate
- Filler phrases ("As we can see...", "In summary...")

---

## Output Naming

Input filename → output filename, stem preserved, extension swapped to `.docx`.
Always written to `Outbound/`. Never combine multiple sources into one file.

| Input | Output |
|-------|--------|
| `Inbound/Week3_Cardiology.pdf` | `Outbound/Week3_Cardiology.docx` |
| `Inbound/Pharm_Renal.pptx` | `Outbound/Pharm_Renal.docx` |
| 5 files in `Inbound/` | 5 matching `.docx` files in `Outbound/` |

---

## Validation

After generating each file, verify it opens cleanly:
```bash
python - <<'EOF'
from docx import Document
doc = Document("Outbound/YourFile.docx")
print(f"Paragraphs: {len(doc.paragraphs)}, Tables: {len(doc.tables)}")
EOF
```

If this throws, the .docx is malformed — debug the Node script before delivering.

---

## PDF Conversion

After validation passes, convert to PDF using LibreOffice. This locks floating
figure positioning and eliminates viewer-dependent rendering differences:

```bash
libreoffice --headless --convert-to pdf --outdir Outbound/ Outbound/YourFile.docx
```

Deliver **both** the `.docx` (editable backup) and the `.pdf` (primary deliverable).

---

## Completion Summary

After each run, report:
- Files processed
- Sections (H1 count) and subsections (H2 count)
- Tables generated and their types (drug class / comparison / protocol)
- Figures embedded (count)
- Any content skipped or flagged (image-only pages, ambiguous slides)
