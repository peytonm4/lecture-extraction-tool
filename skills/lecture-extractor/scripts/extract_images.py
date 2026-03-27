#!/usr/bin/env python3
"""
extract_images.py — Unified image extraction for lecture slides (PPTX + PDF).

Extracts meaningful figures from lecture files, filters out decorative junk,
and produces a JSON manifest for downstream docx generation.

Usage:
    python extract_images.py input.pptx output_dir/
    python extract_images.py input.pdf output_dir/

Output:
    output_dir/
    ├── images/          # Extracted image files
    │   ├── page_03_img_01.png
    │   └── page_07_img_01.png
    └── manifest.json    # Metadata for each image
"""

import sys
import os
import json
import hashlib
import struct
from pathlib import Path
from io import BytesIO

from PIL import Image

# ---------------------------------------------------------------------------
# Constants & thresholds
# ---------------------------------------------------------------------------

# Minimum dimensions (px) — images smaller than this are likely icons/bullets
MIN_WIDTH = 150
MIN_HEIGHT = 150

# Aspect ratio extremes — likely logos/banners/decorative bars
MAX_ASPECT_RATIO = 5.0  # width/height or height/width

# Minimum file size in bytes — skip tiny embedded thumbnails
MIN_FILE_SIZE = 2048  # 2 KB

# Max dimension on longest edge for output (controls file size)
MAX_OUTPUT_EDGE = 600

# Skip first N and last N pages/slides (title + closing slides)
SKIP_FIRST_PAGES = 0  # configurable, default off — some lectures start with content
SKIP_LAST_PAGES = 0

# DPI for PDF page rendering fallback
PDF_RENDER_DPI = 200

# ---------------------------------------------------------------------------
# Background / decorative detection thresholds
# ---------------------------------------------------------------------------

# Images wider than this AND matching slide aspect ratios are candidate backgrounds
SLIDE_WIDTH_THRESHOLD = 1100

# Common slide aspect ratios (width/height) with tolerance
SLIDE_ASPECT_RATIOS = [
    (16 / 9, 0.15),   # Widescreen 16:9 (~1.78)
    (4 / 3, 0.15),    # Standard 4:3 (~1.33)
    (16 / 10, 0.15),  # 16:10 (~1.60)
]

# Edge darkness: if this % of edge pixels are dark, flag as likely background
EDGE_DARK_THRESHOLD = 0.35  # 35% of edge pixels are dark
EDGE_DARK_RGB_MAX = 60       # R, G, B all below this = "dark"

# Dimension frequency: images appearing with identical dimensions N+ times
# across different pages are likely template elements (logos, icons, watermarks)
REPEATED_DIM_THRESHOLD = 3   # same WxH appears on 3+ different pages = template


# ---------------------------------------------------------------------------
# Perceptual hashing for dedup (simple average hash)
# ---------------------------------------------------------------------------

def average_hash(img: Image.Image, hash_size: int = 8) -> int:
    """Compute a simple average hash for duplicate detection."""
    img = img.convert("L").resize((hash_size, hash_size), Image.LANCZOS)
    pixels = list(img.tobytes())
    avg = sum(pixels) / len(pixels)
    bits = 0
    for px in pixels:
        bits = (bits << 1) | (1 if px >= avg else 0)
    return bits


def hamming_distance(h1: int, h2: int) -> int:
    """Count differing bits between two hashes."""
    x = h1 ^ h2
    count = 0
    while x:
        count += 1
        x &= x - 1
    return count


# ---------------------------------------------------------------------------
# Filtering
# ---------------------------------------------------------------------------

def passes_size_filter(width: int, height: int) -> bool:
    if width < MIN_WIDTH or height < MIN_HEIGHT:
        return False
    ratio = max(width, height) / max(min(width, height), 1)
    if ratio > MAX_ASPECT_RATIO:
        return False
    return True


def passes_content_filter(img_bytes: bytes) -> bool:
    """Filter out images that are too small in file size."""
    return len(img_bytes) >= MIN_FILE_SIZE


def is_mostly_solid(img: Image.Image, threshold: float = 0.95) -> bool:
    """Detect if an image is mostly a single color (backgrounds, solid bars)."""
    small = img.convert("RGB").resize((50, 50), Image.LANCZOS)
    pixels = list(small.tobytes())
    pixel_tuples = [tuple(pixels[i:i+3]) for i in range(0, len(pixels), 3)]
    from collections import Counter
    counts = Counter(pixel_tuples)
    most_common_count = counts.most_common(1)[0][1]
    return (most_common_count / len(pixel_tuples)) > threshold


def is_monochromatic_decoration(img: Image.Image) -> bool:
    """Detect decorative single-hue graphics (concentric circles, swooshes, etc.).

    Template decorations typically use one color family with varying brightness.
    Clinical images always have diverse hues (skin tones, organ colors, annotations
    in multiple colors, etc.).

    Only flags images where >= 85% of saturated pixels share a single hue bucket
    AND there are enough saturated pixels to rule out grayscale medical images
    (X-rays, ultrasounds) which have no hue at all.

    Edge complexity guard: clinical anatomy diagrams drawn in a single color
    (blue nervous system illustrations, red vascular diagrams, etc.) have lots of
    internal structure — lines, labels, boundaries. True template decorations
    (swooshes, gradient circles) are smooth. If >= 15% of pixels differ
    significantly from at least one neighbor, the image has clinical complexity
    and must not be filtered regardless of hue uniformity.
    """
    import colorsys

    # --- Edge complexity guard ---
    # Compute fraction of pixels with a significant difference from a neighbor.
    # Clinical diagrams: edge_frac >= 0.15 (many lines/features).
    # Template decorations: edge_frac < 0.15 (smooth fills/gradients).
    gray = img.convert("L").resize((60, 60), Image.LANCZOS)
    gray_px = list(gray.tobytes())
    edge_count = 0
    for y in range(1, 59):
        for x in range(1, 59):
            c = gray_px[y * 60 + x]
            if any(
                abs(c - gray_px[(y + dy) * 60 + (x + dx)]) > 20
                for dy, dx in ((-1, 0), (1, 0), (0, -1), (0, 1))
            ):
                edge_count += 1
    if edge_count / (58 * 58) >= 0.15:
        return False  # structurally complex — clinical content, not decoration

    small = img.convert("RGB").resize((40, 40), Image.LANCZOS)
    pixels = list(small.getdata())

    hue_counts: dict = {}
    saturated = 0

    for r, g, b in pixels:
        brightness = (r + g + b) / 3
        if brightness < 20 or brightness > 235:
            continue
        h, s, _ = colorsys.rgb_to_hsv(r / 255, g / 255, b / 255)
        if s < 0.20:
            continue  # near-gray — skip (grayscale medical images have no hue)
        saturated += 1
        bucket = int(h * 12)  # 12 buckets of 30 degrees each
        hue_counts[bucket] = hue_counts.get(bucket, 0) + 1

    # If very few saturated pixels, this is a grayscale image — keep it.
    if saturated < 60:
        return False

    dominant = max(hue_counts.values()) if hue_counts else 0
    return (dominant / saturated) >= 0.85


def _matches_slide_aspect_ratio(width: int, height: int) -> bool:
    """Check if dimensions match common slide presentation aspect ratios."""
    if height == 0:
        return False
    ratio = width / height
    for target_ratio, tolerance in SLIDE_ASPECT_RATIOS:
        if abs(ratio - target_ratio) <= tolerance:
            return True
    return False


def is_likely_slide_background(img: Image.Image, orig_width: int, orig_height: int) -> bool:
    """Detect slide template backgrounds by checking:
    1. Image is large and matches a slide aspect ratio
    2. Edges are predominantly dark (common with dark slide templates)
    3. Interior is also dark — distinguishes true backgrounds from clinical
       photos/diagrams placed inside a dark slide frame. A clinical image on
       a dark template has dark edges but a bright interior; a real background
       gradient is dark throughout.

    This catches gradient backgrounds that pass the is_mostly_solid check.
    """
    # Only check images large enough to be full-slide backgrounds
    if orig_width < SLIDE_WIDTH_THRESHOLD:
        return False

    if not _matches_slide_aspect_ratio(orig_width, orig_height):
        return False

    # Sample edge pixels (top/bottom/left/right borders)
    w, h = img.size
    edge_pixels = []
    step_x = max(1, w // 80)
    step_y = max(1, h // 80)

    for x in range(0, w, step_x):
        edge_pixels.append(img.getpixel((x, 0)))
        edge_pixels.append(img.getpixel((x, h - 1)))
    for y in range(0, h, step_y):
        edge_pixels.append(img.getpixel((0, y)))
        edge_pixels.append(img.getpixel((w - 1, y)))

    if not edge_pixels:
        return False

    dark_count = sum(
        1 for r, g, b in edge_pixels
        if r < EDGE_DARK_RGB_MAX and g < EDGE_DARK_RGB_MAX and b < EDGE_DARK_RGB_MAX
    )
    dark_pct = dark_count / len(edge_pixels)

    if dark_pct <= EDGE_DARK_THRESHOLD:
        return False

    # Edges are dark — now check the interior. Sample a centre strip to see
    # if content is also dark. If the interior is significantly brighter than
    # the edges, this is a clinical photo/diagram in a dark frame, not a
    # background. Only flag as background when the interior is also dark.
    interior_pixels = []
    cx, cy = w // 2, h // 2
    half_w, half_h = max(1, w // 4), max(1, h // 4)
    step_xi = max(1, half_w // 20)
    step_yi = max(1, half_h // 20)
    for x in range(cx - half_w, cx + half_w, step_xi):
        for y in range(cy - half_h, cy + half_h, step_yi):
            interior_pixels.append(img.getpixel((x, y)))

    if not interior_pixels:
        return True  # no interior sample — trust edge check

    interior_brightness = sum(r + g + b for r, g, b in interior_pixels) / (3 * len(interior_pixels))
    edge_brightness = sum(r + g + b for r, g, b in edge_pixels) / (3 * len(edge_pixels))

    # If interior is substantially brighter than edges, it's a framed image
    # (clinical photo on a dark slide), not a background — keep it.
    if interior_brightness > edge_brightness * 1.6:
        return False

    return True


def is_likely_stock_photo(img: Image.Image, orig_width: int, orig_height: int) -> bool:
    """Detect decorative stock photos used as section divider slide backgrounds.
    
    Heuristic: large images that span near-full slide width AND have very
    high edge brightness (bright/colorful stock photos as opposed to dark
    template backgrounds which are caught by is_likely_slide_background).
    
    Combined with the page-level text check in the PDF extractor, this
    catches bright stock photos on divider slides.
    """
    if orig_width < SLIDE_WIDTH_THRESHOLD:
        return False

    if not _matches_slide_aspect_ratio(orig_width, orig_height):
        # Also catch square-ish large images (common stock photo crops)
        if orig_width < SLIDE_WIDTH_THRESHOLD or orig_height < 800:
            return False

    # Check if it's a photographic image by looking at color complexity
    # in a way that distinguishes photos from diagrams/charts
    small = img.convert("RGB").resize((80, 80), Image.LANCZOS)
    pixels = list(small.tobytes())
    rgb_tuples = [tuple(pixels[i:i+3]) for i in range(0, len(pixels), 3)]

    # Unique colors at finer granularity (bin size 20 instead of 40)
    fine_buckets = set()
    for r, g, b in rgb_tuples:
        fine_buckets.add((r // 20, g // 20, b // 20))

    # Photos have smooth gradients = many unique fine-grained colors
    # Diagrams/charts have flat regions = fewer unique colors
    # Threshold: > 600 fine buckets in an 80x80 sample = photographic
    return len(fine_buckets) > 600


# ---------------------------------------------------------------------------
# PPTX extraction
# ---------------------------------------------------------------------------

def extract_from_pptx(filepath: str, output_dir: str) -> list:
    """Extract images from PPTX slides."""
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    prs = Presentation(filepath)
    images_dir = os.path.join(output_dir, "images")
    os.makedirs(images_dir, exist_ok=True)

    results = []
    total_slides = len(prs.slides)
    start = SKIP_FIRST_PAGES
    end = total_slides - SKIP_LAST_PAGES

    for slide_idx, slide in enumerate(prs.slides):
        if slide_idx < start or slide_idx >= end:
            continue

        page_num = slide_idx + 1  # 1-indexed for human readability
        img_count = 0

        # Collect slide text for semantic-aware deduplication
        slide_text = "\n".join(
            shape.text for shape in slide.shapes if shape.has_text_frame
        )

        for shape in slide.shapes:
            img_blob = None
            img_ext = None

            # Direct picture shapes
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                img_blob = shape.image.blob
                img_ext = shape.image.content_type.split("/")[-1]
                if img_ext == "jpeg":
                    img_ext = "jpg"
            # Placeholder pictures (e.g., content placeholders with images)
            elif hasattr(shape, "image"):
                try:
                    img_blob = shape.image.blob
                    img_ext = shape.image.content_type.split("/")[-1]
                    if img_ext == "jpeg":
                        img_ext = "jpg"
                except Exception:
                    pass
            # Group shapes — recurse into them
            elif shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                for child in shape.shapes:
                    if hasattr(child, "image"):
                        try:
                            img_blob = child.image.blob
                            img_ext = child.image.content_type.split("/")[-1]
                            if img_ext == "jpeg":
                                img_ext = "jpg"
                            # Process inline since we're in a loop
                            if img_blob and passes_content_filter(img_blob):
                                result = _process_image_blob(
                                    img_blob, img_ext, page_num, img_count,
                                    images_dir, shape=child,
                                    page_text=slide_text
                                )
                                if result:
                                    results.append(result)
                                    img_count += 1
                        except Exception:
                            pass
                continue  # Already handled children

            if img_blob and passes_content_filter(img_blob):
                result = _process_image_blob(
                    img_blob, img_ext, page_num, img_count,
                    images_dir, shape=shape,
                    page_text=slide_text
                )
                if result:
                    results.append(result)
                    img_count += 1

    return results


def _get_shape_position_category(shape, slide_height_emu=6858000) -> str:
    """Categorize shape position on the slide.
    Default slide height is 7.5 inches = 6858000 EMU.
    """
    if not hasattr(shape, "top") or shape.top is None:
        return "unknown"
    top_ratio = shape.top / slide_height_emu
    if top_ratio > 0.90:
        return "footer"
    if top_ratio < 0.05 and hasattr(shape, "height"):
        height_ratio = shape.height / slide_height_emu
        if height_ratio < 0.08:
            return "header"
    return "content"


# ---------------------------------------------------------------------------
# PDF extraction
# ---------------------------------------------------------------------------

def extract_from_pdf(filepath: str, output_dir: str) -> list:
    """Extract images from PDF pages using pymupdf.

    Pass 1: Extract discrete embedded images.
    Pass 2 (fallback): For pages with no extracted images but visual content,
    render page regions as images.
    """
    import fitz

    doc = fitz.open(filepath)
    images_dir = os.path.join(output_dir, "images")
    os.makedirs(images_dir, exist_ok=True)

    results = []
    total_pages = len(doc)
    start = SKIP_FIRST_PAGES
    end = total_pages - SKIP_LAST_PAGES

    pages_with_images = set()
    pages_with_attempted_images = set()  # Pages that HAD images, even if filtered out

    # --- Pass 1: Extract embedded image objects ---
    # Also gather page text for context-aware filtering
    page_texts = {}
    for page_idx in range(start, end):
        page = doc[page_idx]
        page_texts[page_idx] = page.get_text().strip()

    for page_idx in range(start, end):
        page = doc[page_idx]
        page_num = page_idx + 1
        img_list = page.get_images(full=True)
        img_count = 0
        page_text = page_texts.get(page_idx, "")
        # Word count (rough) — section dividers have very few words
        word_count = len(page_text.split())

        # Track that this page had embedded images (even if they get filtered)
        if img_list:
            pages_with_attempted_images.add(page_idx)

        for img_info in img_list:
            xref = img_info[0]
            try:
                base_image = doc.extract_image(xref)
                if not base_image:
                    continue
                img_bytes = base_image["image"]
                img_ext = base_image["ext"]
                if img_ext == "jpeg":
                    img_ext = "jpg"

                if not passes_content_filter(img_bytes):
                    continue

                result = _process_image_blob(
                    img_bytes, img_ext, page_num, img_count, images_dir,
                    page_word_count=word_count,
                    page_text=page_text
                )
                if result:
                    results.append(result)
                    img_count += 1
                    pages_with_images.add(page_idx)
            except Exception:
                continue

    # --- Pass 2: Render pages that had no extracted images ---
    # This catches flattened/vector figures that aren't discrete image objects.
    # Also runs on pages where embedded images existed but ALL were filtered out
    # (e.g. a clinical photo that was incorrectly caught by a filter). Skip only
    # pages that successfully yielded at least one image in Pass 1.
    for page_idx in range(start, end):
        if page_idx in pages_with_images:
            continue

        page = doc[page_idx]
        page_num = page_idx + 1

        # Check if page has meaningful non-text content
        # (drawings, vector graphics, etc.)
        has_drawings = len(page.get_drawings()) > 2  # more than just rules/borders
        page_text = page_texts.get(page_idx, "")
        text_length = len(page_text)
        word_count = len(page_text.split())

        # For pages with no attempted images, skip section divider pages
        # (sparse text, no real content). For pages that HAD images but all
        # were filtered, always attempt render — the content is clearly visual.
        if page_idx not in pages_with_attempted_images and word_count < 10:
            continue

        # Heuristic: if there are drawings and relatively little text,
        # there's probably a figure worth capturing. For pages where images
        # were attempted but all filtered, relax the text_length cap.
        max_text_len = 800 if page_idx in pages_with_attempted_images else 500
        if has_drawings and text_length < max_text_len:
            try:
                # Render the full page at high DPI
                mat = fitz.Matrix(PDF_RENDER_DPI / 72, PDF_RENDER_DPI / 72)
                pix = page.get_pixmap(matrix=mat, alpha=False)
                img_bytes = pix.tobytes("png")

                filename = f"page_{page_num:03d}_render_01.png"
                filepath_out = os.path.join(images_dir, filename)

                img = Image.open(BytesIO(img_bytes))

                # Check if it's not just a blank or mostly-solid page
                if is_mostly_solid(img, threshold=0.90):
                    continue

                # Check if it's a slide background (dark template)
                if is_likely_slide_background(img, pix.width, pix.height):
                    continue

                # Resize if needed
                img = _resize_if_needed(img)
                img.save(filepath_out, "PNG", optimize=True)

                results.append({
                    "file": f"images/{filename}",
                    "source_page": page_num,
                    "width_px": img.width,
                    "height_px": img.height,
                    "category": "page_render",
                    "extraction_method": "full_page_render",
                    "caption_hint": f"Figure from page {page_num} (rendered)",
                    "page_text": page_text
                })
            except Exception:
                continue

    doc.close()
    return results


# ---------------------------------------------------------------------------
# Shared image processing
# ---------------------------------------------------------------------------

def _process_image_blob(
    img_bytes: bytes, img_ext: str, page_num: int, img_count: int,
    images_dir: str, shape=None, page_word_count: int = -1,
    page_text: str = ""
) -> dict | None:
    """Process a raw image blob: validate, resize, save, return metadata.

    Applies multiple filtering layers:
    1. Size filter (too small = icon/bullet)
    2. Solid color filter (single-color fills)
    3. Slide background filter (large + dark edges = template background)
    4. Stock photo filter (large + high color complexity)
    5. Section divider filter (large image + very few words on the page)
    6. Position filter (PPTX footer/header regions)

    Args:
        page_word_count: Number of words on the source page. When >= 0,
            enables section-divider detection: large images on pages with
            very few words are likely decorative divider slides.
        page_text: Full text of the source page, stored in the manifest entry
            and used later by semantic-aware deduplication.
    """
    try:
        img = Image.open(BytesIO(img_bytes))
    except Exception:
        return None

    # Convert RGBA/palette to RGB for consistent output
    if img.mode in ("RGBA", "P", "LA"):
        background = Image.new("RGB", img.size, (255, 255, 255))
        if img.mode == "P":
            img = img.convert("RGBA")
        if img.mode in ("RGBA", "LA"):
            background.paste(img, mask=img.split()[-1])
            img = background
        else:
            img = img.convert("RGB")
    elif img.mode != "RGB":
        img = img.convert("RGB")

    # Original dimensions before any resizing (used for slide-dimension checks)
    orig_width, orig_height = img.size

    # --- Filter 1: Size ---
    if not passes_size_filter(orig_width, orig_height):
        return None

    # --- Filter 2: Solid color ---
    if is_mostly_solid(img, threshold=0.92):
        return None

    # --- Filter 3: Slide background (large + dark edges) ---
    if is_likely_slide_background(img, orig_width, orig_height):
        return None

    # --- Filter 4: Monochromatic decoration (template circles, swooshes, etc.) ---
    # (Stock photo and section-divider filters removed — both misfire on clinical
    # patient photos and anatomical diagrams. The repeated-dimension template filter
    # upstream handles true decorative repeats reliably enough.)
    # Only applied to smaller images. Large clinical photos (anatomy diagrams,
    # patient photos) can appear monochromatic when downsampled because thin
    # annotation lines disappear at low resolution, leaving only skin tones.
    # Decorative template elements (circles, swooshes) are always < 1000px.
    if max(orig_width, orig_height) < 1000 and is_monochromatic_decoration(img):
        return None

    # --- Filter 7: Position category (PPTX only) ---
    position_cat = "content"
    if shape is not None:
        position_cat = _get_shape_position_category(shape)
        if position_cat in ("footer", "header"):
            # Still include if the image is large enough to be meaningful
            if orig_width < 300 and orig_height < 300:
                return None

    # Resize to limit output size
    img = _resize_if_needed(img)

    # Save
    filename = f"page_{page_num:03d}_img_{img_count + 1:02d}.png"
    filepath_out = os.path.join(images_dir, filename)
    img.save(filepath_out, "PNG", optimize=True)

    return {
        "file": f"images/{filename}",
        "source_page": page_num,
        "width_px": img.width,
        "height_px": img.height,
        "category": position_cat,
        "extraction_method": "embedded",
        "caption_hint": f"Figure from page {page_num}",
        "page_text": page_text
    }


def _resize_if_needed(img: Image.Image) -> Image.Image:
    """Downscale image if the longest edge exceeds MAX_OUTPUT_EDGE."""
    w, h = img.size
    longest = max(w, h)
    if longest > MAX_OUTPUT_EDGE:
        scale = MAX_OUTPUT_EDGE / longest
        new_w = int(w * scale)
        new_h = int(h * scale)
        img = img.resize((new_w, new_h), Image.LANCZOS)
    return img


# ---------------------------------------------------------------------------
# Deduplication
# ---------------------------------------------------------------------------

def _text_jaccard(text_a: str, text_b: str) -> float:
    """Jaccard similarity on significant word tokens (lowercase, >3 chars, alphanumeric).

    Returns a value in [0, 1]. High similarity means pages cover the same topic;
    low similarity means the pages are semantically distinct even if an image
    looks visually similar.
    """
    def tokenize(t: str) -> set:
        return {w.lower() for w in t.split() if len(w) > 3 and w.isalnum()}

    a, b = tokenize(text_a), tokenize(text_b)
    if not a and not b:
        return 1.0  # both pages empty — treat as same context
    if not a or not b:
        return 0.0  # one page empty — different context
    return len(a & b) / len(a | b)


def deduplicate_images(results: list, images_dir_root: str, threshold: int = 4) -> list:
    """Remove perceptually duplicate images, guided by page-text similarity.

    Two images are considered duplicates only when BOTH conditions hold:
      1. Their perceptual hashes are within `threshold` Hamming distance.
      2. The surrounding page texts are semantically similar (Jaccard >= 0.25),
         meaning the image is reused in the same context — not repurposed
         on a different topic slide.

    If images look visually identical but appear on pages with different content,
    they are serving different purposes and are kept separately.

    Same-page images are always kept — lecture slides intentionally place
    multiple distinct views side-by-side and coarse 8x8 hashing cannot
    reliably distinguish them (same background/palette).

    Large images (longest edge >= LARGE_EDGE) use a stricter hash threshold (2)
    to avoid incorrectly merging similar-but-distinct anatomy figures.

    True repeated template elements (logos, watermarks) are best caught upstream
    by remove_template_elements (repeated pixel dimensions across 3+ pages).
    """
    LARGE_EDGE = 500      # px — tighter dedup threshold above this size
    LARGE_THRESHOLD = 2   # very strict for large images
    TEXT_SIM_THRESHOLD = 0.25  # Jaccard — pages sharing >= 25% of significant words

    # seen_* holds tuples of (hash, source_page, page_text)
    seen_small: list = []
    seen_large: list = []
    deduplicated = []

    for entry in results:
        filepath = os.path.join(images_dir_root, entry["file"])
        is_large = max(entry.get("width_px", 0), entry.get("height_px", 0)) >= LARGE_EDGE
        active_threshold = LARGE_THRESHOLD if is_large else threshold
        seen = seen_large if is_large else seen_small
        this_page = entry.get("source_page", -1)
        this_text = entry.get("page_text", "")

        try:
            img = Image.open(filepath)
            h = average_hash(img)
        except Exception:
            deduplicated.append(entry)
            continue

        is_dup = False
        for seen_h, seen_page, seen_text in seen:
            if hamming_distance(h, seen_h) > active_threshold:
                continue  # visually distinct — not a candidate

            # Hash match found. Now decide based on page context.
            if seen_page == this_page:
                # Same page: always keep. Lecture slides intentionally place
                # multiple distinct images side-by-side; coarse 8x8 hashing
                # cannot distinguish them (same background/color palette).
                # Template repeats on the same page are too rare to worry about.
                continue

            # Different page: only deduplicate when pages cover the same topic.
            # If the surrounding text is semantically different, the image is
            # being used in a different context — keep it.
            sim = _text_jaccard(this_text, seen_text)
            if sim >= TEXT_SIM_THRESHOLD:
                is_dup = True
                break
            # else: similar hash but different page context — keep both

        if not is_dup:
            seen.append((h, this_page, this_text))
            deduplicated.append(entry)

    return deduplicated


def remove_template_elements(results: list, images_dir_root: str) -> list:
    """Remove images that appear with identical dimensions across many pages.
    
    Template elements (logos, watermarks, slide decorations) tend to have
    the exact same pixel dimensions repeated on multiple different pages.
    Clinical figures almost never share exact dimensions across pages.
    
    Images under 1000px on their longest edge with dimensions repeating
    on REPEATED_DIM_THRESHOLD or more different pages are removed.
    Clinical content images are almost always unique per page; template
    logos/icons repeat across many pages regardless of size.
    """
    from collections import defaultdict

    # Group by dimensions, tracking which pages each dimension appears on
    dim_pages = defaultdict(set)
    dim_entries = defaultdict(list)

    for entry in results:
        key = (entry["width_px"], entry["height_px"])
        dim_pages[key].add(entry["source_page"])
        dim_entries[key].append(entry)

    # Identify template dimensions: same size on N+ different pages.
    # No size cap — a 1400x787 background repeating on 50+ pages is clearly
    # a template element even though it's "large".
    template_dims = set()
    for (w, h), pages in dim_pages.items():
        if len(pages) >= REPEATED_DIM_THRESHOLD:
            template_dims.add((w, h))

    if template_dims:
        removed_count = 0
        filtered = []
        for entry in results:
            key = (entry["width_px"], entry["height_px"])
            if key in template_dims:
                # Remove the file
                filepath = os.path.join(images_dir_root, entry["file"])
                try:
                    os.remove(filepath)
                except OSError:
                    pass
                removed_count += 1
            else:
                filtered.append(entry)
        if removed_count:
            print(f"  Removed {removed_count} template elements "
                  f"({len(template_dims)} repeated dimension patterns)")
        return filtered

    return results


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def extract_images(input_path: str, output_dir: str) -> dict:
    """Main entry point. Returns the manifest dict."""
    input_path = os.path.abspath(input_path)
    output_dir = os.path.abspath(output_dir)
    os.makedirs(output_dir, exist_ok=True)

    ext = os.path.splitext(input_path)[1].lower()

    if ext == ".pptx":
        results = extract_from_pptx(input_path, output_dir)
    elif ext == ".pdf":
        results = extract_from_pdf(input_path, output_dir)
    else:
        print(f"Error: Unsupported file type '{ext}'. Use .pptx or .pdf.", file=sys.stderr)
        sys.exit(1)

    # Remove template elements first (repeated dimensions across pages).
    # Must run before dedup so that 50 identical backgrounds are seen as
    # 50 copies — if dedup ran first it would consolidate them into 1,
    # making the repeat filter unable to recognize them as templates.
    results = remove_template_elements(results, output_dir)

    # Deduplicate (perceptual hash) — catches same image reused on multiple
    # slides that survived the template filter (e.g. identical clinical diagrams).
    results = deduplicate_images(results, output_dir)

    # Sort by page number, then image index
    results.sort(key=lambda r: (r["source_page"], r["file"]))

    # Strip internal-only fields before writing the manifest.
    # page_text is used only for dedup and would bloat the manifest file.
    manifest_entries = [
        {k: v for k, v in entry.items() if k != "page_text"}
        for entry in results
    ]

    manifest = {
        "source": os.path.basename(input_path),
        "source_type": ext.lstrip("."),
        "total_images": len(manifest_entries),
        "images": manifest_entries
    }

    manifest_path = os.path.join(output_dir, "manifest.json")
    with open(manifest_path, "w") as f:
        json.dump(manifest, f, indent=2)

    print(f"Extracted {len(results)} images from {os.path.basename(input_path)}")
    print(f"Manifest: {manifest_path}")
    return manifest


if __name__ == "__main__":
    if len(sys.argv) != 3:
        print("Usage: python extract_images.py <input.pptx|input.pdf> <output_dir>")
        sys.exit(1)

    extract_images(sys.argv[1], sys.argv[2])
