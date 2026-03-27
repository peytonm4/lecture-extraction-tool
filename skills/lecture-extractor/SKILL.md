---
name: lecture-extractor
description: >
  Extract, structure, and convert lecture slide decks (PDF/PPTX) into polished,
  study-ready Word documents (.docx) WITH embedded figures and diagrams. Use
  this skill whenever the user uploads a lecture PDF or slide deck and asks to
  "extract", "convert to doc", "make a study guide", "turn these slides into
  notes", "create a Word document from this lecture", or any variation of
  pulling structured content out of presentation files into a formatted .docx.
  Also triggers on requests to batch-process multiple lecture files into
  documents. This skill handles medical/clinical lecture content especially well
  (pharmacology, pathophysiology, treatment algorithms, drug tables, emergency
  order sets) but works for any academic lecture domain. Even if the user just
  says "extract to doc" or "make this a Word file" with a PDF attached, use
  this skill. PRESERVES FIGURES — diagrams, charts, clinical images
  and visuals from slides are extracted and embedded in the output.
---

# Lecture Extractor

Convert lecture slide decks into structured, study-ready Word documents with
bulleted scannable format, professional formatting, organized tables,
clinical-grade accuracy, and **embedded figures from the original slides**.

## When to Use

- User uploads a PDF or PPTX of lecture slides and wants a .docx output
- User says "extract", "convert", "study guide", "notes", "Word doc" with a slide file
- Batch processing of multiple lecture files
- Any request to restructure slide content into a readable document

## Core Workflow

### Step 1: Extract Images

**Before analyzing content**, run the image extraction script to pull figures
from the source file. This must happen first because the extraction script
handles both PPTX and PDF seamlessly.

```bash
# Install dependencies if needed
pip install pymupdf python-pptx Pillow --break-system-packages 2>/dev/null

# Run extraction — works on both .pptx and .pdf
python /path/to/skill/scripts/extract_images.py input_file /home/claude/img_work/
```

This produces:
- `/home/claude/img_work/images/` — extracted image files (PNG)
- `/home/claude/img_work/manifest.json` — metadata for each image

Read the manifest to understand what figures are available:
```bash
cat /home/claude/img_work/manifest.json
```

The manifest maps each image to its source page number. You will use this
mapping in Step 4 to insert figures at the correct locations in the document.

**What the extraction script handles automatically:**
- PPTX: Extracts Picture shapes, placeholder images, and images inside groups
- PDF: Extracts embedded image objects; falls back to full-page rendering for
  pages with vector graphics / flattened figures (including pages where all
  embedded images were filtered — ensures visual content is never lost)
- Filters out icons (<150x150px), extreme aspect ratios (logos/banners),
  mostly-solid images, and tiny files (<2KB)
- Detects and removes **slide template backgrounds** (large images matching
  slide aspect ratios with dark edges AND dark interiors — preserves clinical
  photos in dark slide frames by checking interior brightness)
- Detects and removes **section divider decorations** (large photographic
  images on pages with fewer than 15 words of text — uses color complexity
  to distinguish stock photos from clinical images on sparse slides)
- Detects and removes **stock photos** (large slide-sized images with very
  high photographic color complexity)
- Detects and removes **monochromatic decorations** (single-hue template
  graphics like swooshes and concentric circles, with an edge-complexity
  guard that preserves clinical anatomy diagrams drawn in a single color)
- Removes **repeated template elements** (images with identical dimensions
  appearing on 3+ different pages — logos, watermarks, icons)
- Deduplicates remaining images using perceptual hashing (size-aware: stricter
  for large images to preserve similar-but-distinct anatomy figures)
- Resizes large images to max 1400px on the longest edge

### Step 2: Analyze the Source Material

Read the uploaded file (PDF or PPTX). Identify:
1. **Topic structure** — major sections, subsections, logical groupings
2. **Content types** — definitions, mechanisms, drug tables, treatment algorithms,
   comparison tables, emergency protocols, clinical pearls
3. **Domain** — medical, engineering, business, etc. (adjusts terminology handling)
4. **Table candidates** — slides with tabular data or repeated parallel structures
5. **Figure placement** — cross-reference the image manifest with slide content
   to determine where each figure logically belongs in the document hierarchy

### Step 3: Plan the Document Architecture

Before writing any code, mentally outline the document:
- Map slide groupings to Heading 1 / Heading 2 / Heading 3 hierarchy
- Decide which content becomes bullet lists vs. tables (see decision matrix below)
- Identify content that benefits from side-by-side comparison tables
- Flag any emergency protocols or order sets that need special formatting
- **Map each extracted image to a specific section** based on its source page
  and the surrounding content context

#### Architecture Principles

- Flat slide content → hierarchical document with clear nesting using
  **bulleted lists as the primary content structure**
- Slide bullets → **enhanced, hierarchical bullet lists** with bold lead-ins.
  Do NOT convert bullets into prose paragraphs. Preserve the scannable,
  rapid-review structure of the original slides while adding clarity and
  context to each point.
- Use nested bullet levels (L0 = topic, L1 = details, L2 = sub-details)
  to express relationships that slides implied through layout or grouping.
  Max 3 levels deep — if you need more, restructure with subheadings.
- Repeated slide structures (e.g., "Mechanism / Agents / Side Effects" per drug
  class) → consistent table format across all instances (tables remain tables)
- Treatment algorithms → stepped tables with medication, dose, mechanism,
  considerations (tables remain tables)
- **Figures float right alongside the bullet list or table they illustrate**,
  at ~35% content width with text wrapping on the left

#### Table vs. Bullets Decision Matrix

| Use a TABLE when... | Use BULLETS when... |
|---------------------|---------------------|
| Same structure repeats per drug/condition | One-off properties or facts |
| Side-by-side comparison of 2+ entities | Sequential explanation without parallel structure |
| Emergency order sets / protocols with dosing | Definitions, pathophysiology, mechanism narratives |
| Algorithm with dose + mechanism + notes columns | Clinical pearls (use highlight box unless many) |
| Data has 3+ attributes per item that align | Data has 1–2 attributes per item |

Tables and bullets coexist in the same section — use bullets for narrative
context, then a table for structured data, then more bullets for clinical
pearls or follow-up notes.

### Step 4: Build the .docx

Read the docx SKILL.md at `/mnt/skills/public/docx/SKILL.md` first — it
contains critical rules for docx-js that prevent common rendering bugs.

Then read `references/docx-template.md` in this skill — it contains the
complete annotated template with all helper functions. The template is the
canonical code reference; use it as your starting point and adapt the
content sections.

Use the `docx` npm package (install with `npm install -g docx`). Write
the generation script to `/home/claude/build_doc.js` and execute with
`node /home/claude/build_doc.js`.

#### Page Setup
```javascript
page: {
  size: { width: 12240, height: 15840 },  // US Letter
  margin: { top: 1440, right: 1200, bottom: 1440, left: 1200 }
}
// Content width = 12240 - 2400 = 9840 DXA
// All table columnWidths must sum to 9840
```

#### Typography & Styles
- Default font: Arial, 11pt (size: 22 in half-points)
- Heading 1: 18pt, bold, color `#1F4E79` — major sections
- Heading 2: 14pt, bold, color `#2E75B6` — subsections
- Heading 3: 12pt, bold, color `#3B8ED0` — sub-subsections
- Table body: 9.5pt (size: 19) for density without sacrificing readability
- **Bullet text**: L0 = 11pt (22), L1 = 10.5pt (21), L2 = 10pt (20)

Override built-in heading styles with exact IDs ("Heading1", "Heading2",
"Heading3") and include `outlineLevel` for TOC compatibility.
**Always include `next: "Normal"`** on every heading style — without it,
the paragraph after a heading inherits the heading format.

#### Bullet List Standards (Primary Content Format)
- Use `LevelFormat.BULLET` with proper numbering config — **never** unicode
  bullet characters directly in TextRun
- Level 0 (•): Primary content points, `indent: { left: 720, hanging: 360 }`
- Level 1 (◦): Supporting detail, `indent: { left: 1440, hanging: 360 }`
- Level 2 (▪): Exceptions/caveats, `indent: { left: 2160, hanging: 360 }`
  — use sparingly
- Pattern: **Bold keyword/concept** followed by `: explanation text`
- Use the `bullet()` helper from the template for all bullet content
- Use the `bulletRuns()` helper when you need mixed inline formatting

#### Table Standards
- Always use `WidthType.DXA`, never percentages (breaks in Google Docs)
- Set **both** `columnWidths` on the Table AND `width` on each TableCell
- Header rows: dark fill (`#1F4E79`), white bold text, size 10pt
- Cell margins: `{ top: 60, bottom: 60, left: 100, right: 100 }`
- Use `ShadingType.CLEAR`, **never** `ShadingType.SOLID` (causes black fills)
- Light borders: `BorderStyle.SINGLE`, size 1, color `#999999`

#### Content Formatting Rules
- **Drug class tables**: Two-column "Property / Details" layout. Properties:
  Mechanism, Agents, Dosing, Key Advantages, Side Effects, Contraindications.
  Repeat this pattern for each drug class for scannable comparison.
- **Comparison tables**: Side-by-side when comparing two entities. Equal column
  widths with header cells for each entity.
- **Emergency / order set tables**: Four columns — Medication, Dose, Mechanism,
  Key Considerations. Add monitoring notes as bullets after the table.
- **Clinical pearls**: Use the `clinicalPearl()` helper (light blue highlight
  box) for high-yield points. If a section has many pearls, collect them in
  a table instead.
- **Bold lead-ins**: `{ bold: true }` TextRun followed by normal TextRun.
  These are the primary way to front-load key concepts in bullet lists.
- **Page breaks**: Insert between major sections (Heading 1 level).

#### Image Insertion

Use the `createFigure()` and `createFiguresForPages()` helpers from the
template. Figures are **right-floated at ~35% content width** (~230pt)
with text wrapping on the left — this keeps images as compact reference
visuals alongside bulleted content, matching the study-note aesthetic.

**Placement logic:**
- Match images to sections by source page number
- Insert the figure Paragraph **before** the bullets/table it relates to,
  so the floating image appears alongside that content as text flows
- If multiple images belong to the same section, insert them in page order
- Use the `caption_hint` from the manifest as a starting caption, but improve
  it based on surrounding content context (e.g., "Figure 1: Autonomic nervous
  system pathways" rather than "Figure from page 3")
- Number figures sequentially: "Figure 1", "Figure 2", etc.
- Captions are embedded as alt text on the image (a separate centered caption
  paragraph would look broken under a right-floated image)

**Critical ImageRun rules (from docx SKILL.md):**
- Always specify `type: "png"` (or `"jpg"` if applicable)
- Always include all three `altText` fields: `title`, `description`, `name`
- The `transformation` uses **points** for width/height
- Floating images use `HorizontalPositionRelativeFrom.COLUMN` (not `PAGE`)
  so they respect page margins
- Wrap margins in EMU: 1 point = 12,700 EMU

#### Validation
After generating the file, always validate:
```bash
python /mnt/skills/public/docx/scripts/office/validate.py output.docx
```

See the "Common Rendering Bugs & Fixes" table in `references/docx-template.md`
for a quick diagnostic reference if validation or visual inspection reveals
issues.

### Step 5: Convert to PDF

After validation passes, convert the .docx to PDF using LibreOffice. This
locks the floating figure positioning and eliminates viewer-dependent
rendering differences.

```bash
python /mnt/skills/public/docx/scripts/office/soffice.py --headless --convert-to pdf /home/claude/output.docx
```

This produces `output.pdf` in the same directory. The PDF will be
significantly smaller than the .docx (images compressed, no XML overhead).

### Step 6: Deliver

1. Copy **both** the .pdf and .docx to `/mnt/user-data/outputs/`
2. Use `present_files` to share both — **PDF first** (primary deliverable),
   .docx second (editable backup)
3. Provide a brief summary: section count, key topics, number of figures embedded

## Content Extraction Guidelines

### Bullet Structure (Primary Content Format)
Slides are compressed — expand them into clear, hierarchical bullet lists.
Do **not** weave content into prose paragraphs. The goal is a study-ready
reference document that can be scanned quickly during review.

**Rules:**
- Each bullet should be a complete, self-contained thought — not a sentence
  fragment copied verbatim from the slide
- Use **bold lead-ins** to front-load the key concept:
  - "**Mechanism:** Increases uveoscleral (and modest trabecular) outflow"
  - "**Onset:** 2–4 hours; peak effect at 8–12 hours"
- Nest sub-bullets (L1, L2) to show relationships:
  - L0: Topic or category
    - L1: Key details, mechanisms, or attributes
      - L2: Exceptions, caveats, specific examples
- Expand compressed slide text to add clarity, but keep it concise — don't
  pad. "Increase uveoscleral outflow" → "**Mechanism:** Increases
  uveoscleral (and modest trabecular) outflow" is the right level of
  expansion
- Group related bullets under Heading 2 / Heading 3 subheadings to create
  document structure
- Keep bullets to 1–2 lines max — if a bullet is running long, break it
  into L0 + L1 sub-bullets

### Clinical Content Handling
- Preserve exact drug names, dosages, and concentrations
- Keep percentage ranges for efficacy data (e.g., "25–33% IOP reduction")
- Maintain contraindication specificity (don't generalize "asthma/COPD" to
  "respiratory conditions")
- Emergency protocols: preserve step sequence and conditional logic
- Use `clinicalPearl()` for high-yield single-sentence takeaways

### Figure Captioning Guidelines
- Generate descriptive captions based on surrounding slide content — these
  are embedded as alt text on the floating image
- For diagrams: describe what the diagram shows ("Figure 3: Comparison of
  open-angle vs. angle-closure glaucoma mechanisms")
- For clinical images: include relevant clinical context ("Figure 5:
  Fundoscopic appearance of papilledema")
- For flowcharts/algorithms: name the decision process ("Figure 7: Acute
  angle-closure treatment algorithm")
- Number all figures sequentially throughout the document

### What NOT to Include
- Decorative slide elements, logos, copyright footers
- "Agenda" or "Table of Contents" slides (the document structure replaces these)
- Duplicate content across slides (consolidate)
- Slide numbers
- Prose paragraphs where bullets serve equally well
- **Images the extraction script already filtered out** (trust the manifest)

## Domain Adaptations

The core workflow is domain-agnostic, but adjust table and bullet structures
by domain:

| Domain | Table Pattern | Bullet Pattern |
|--------|--------------|----------------|
| Pharmacology | Drug Class → Mechanism / Agents / Dosing / SEs / CIs | Properties, pearls, exceptions |
| Pathophysiology | Condition → Definition / Mechanism / Risk Factors / Presentation | Signs, symptoms, differentials |
| Surgery | Procedure → Indication / Technique / Complications / Recovery | Steps, tips, red flags |
| Business | Framework → Components / Metrics / Tradeoffs / Examples | Key concepts, definitions |
| Engineering | System → Architecture / Inputs / Outputs / Failure Modes | Specs, constraints, tradeoffs |

## Batch Processing

When the user provides multiple lecture files:
1. Run `extract_images.py` on each file with a separate output directory
   (e.g., `/home/claude/img_work_1/`, `/home/claude/img_work_2/`)
2. Process each file independently using the same workflow
3. Name output files to match input: `Week_9_HEENT.pdf` → `Week_9_HEENT.docx` + `.pdf`
4. Convert each .docx to PDF after validation
5. Maintain consistent styling and figure numbering (restart per doc) across outputs
6. Present all files at once via `present_files` (PDFs first, then .docx files)

## Error Handling

- If the PDF is image-only (no extractable text), inform the user and suggest OCR.
  The image extraction will still work — figures will be captured even from
  image-only PDFs via page rendering.
- If no images were extracted (manifest shows 0 images), proceed with text-only
  extraction and note this to the user
- If image extraction partially fails, continue with whatever images were
  successfully extracted
- If content is ambiguous or seems incomplete, extract what's available and flag
  gaps to the user

## Quick Reference: File Generation Template

See `references/docx-template.md` for a complete, annotated JavaScript template
that can be adapted for any lecture extraction. It includes all the boilerplate
(styles, numbering config, table helpers, bullet helpers, image helpers, clinical
pearl boxes, page setup, and a rendering bug diagnostic table) so you can focus
on content.
