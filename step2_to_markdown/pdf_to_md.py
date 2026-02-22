#!/usr/bin/env python3
"""
Convert PDF files to Markdown using a hybrid approach:
- pymupdf4llm for text/table-heavy pages (fast, accurate for structured content)
- Gemini Vision for image/diagram-heavy pages (visual understanding)

Each page is classified as 'text' or 'visual' based on image coverage,
text density, and vector drawing complexity.
"""
import os
import re
import zipfile
from pathlib import Path
from dotenv import load_dotenv

SCRIPT_DIR = Path(__file__).parent
load_dotenv(SCRIPT_DIR / ".env")
load_dotenv(SCRIPT_DIR.parent / ".env")

LOCAL_SERVER_URL = os.getenv("LOCAL_SERVER_URL", "https://knowledgehub.izysync.com")
LOCAL_IMAGE_PATH = os.getenv("LOCAL_IMAGE_PATH", "images")
OUTPUT_IMAGE_FOLDER = os.getenv("OUTPUT_FOLDER", "output")
IMAGE_FOLDER = os.getenv("IMAGE_FOLDER", "images")
DEEPBRICKS_MODEL = os.getenv("DEEPBRICKS_VISION_MODEL", "GPT-5.1")


def normalize_folder_name(name):
    result = name.replace(" ", "-")
    result = re.sub(r'-+', '-', result)
    return result.strip('-')


def get_relative_path(file_path, base_folder):
    try:
        rel_path = file_path.relative_to(Path(base_folder))
        parent_path = rel_path.parent
        name = normalize_folder_name(file_path.stem)
        if parent_path == Path("."):
            return name
        else:
            full_path = parent_path / name
            return normalize_folder_name(str(full_path).replace("\\", "/"))
    except ValueError:
        return normalize_folder_name(file_path.stem)


# ---------------------------------------------------------------------------
# Page classification
# ---------------------------------------------------------------------------

def classify_pages(pdf_path):
    """Classify each page as 'text' or 'visual'.

    A page is 'visual' if:
    - Images cover > 40% of page area
    - OR page has < 50 chars of extractable text but has images
    - OR page contains vector drawings (diagrams/flowcharts)

    A page is 'text' if:
    - Mostly text with optional tables
    - Images are small (logos, icons) covering < 40% of area
    """
    import pymupdf

    doc = pymupdf.open(str(pdf_path))
    page_types = []

    for page_num in range(len(doc)):
        page = doc[page_num]
        page_area = page.rect.width * page.rect.height

        # Get text content
        text = page.get_text().strip()
        text_len = len(text)

        # Get images and their areas
        images = page.get_images(full=True)
        total_image_area = 0
        for img in images:
            xref = img[0]
            try:
                rects = page.get_image_rects(xref)
                for rect in rects:
                    total_image_area += rect.width * rect.height
            except Exception:
                pass

        image_ratio = total_image_area / page_area if page_area > 0 else 0

        # Get drawings (vector graphics - diagrams, flowcharts)
        drawings = page.get_drawings()
        has_complex_drawings = len(drawings) > 20  # many vector paths = diagram

        # Classify
        if image_ratio > 0.4:
            page_types.append('visual')
        elif text_len < 50 and (images or has_complex_drawings):
            page_types.append('visual')
        elif has_complex_drawings and text_len < 200:
            page_types.append('visual')
        else:
            page_types.append('text')

    doc.close()
    return page_types


def _group_consecutive_pages(page_types):
    """Group consecutive pages of the same type into chunks.

    Returns list of (start_page, end_page, type) tuples.
    start_page and end_page are 0-based inclusive.
    """
    if not page_types:
        return []

    chunks = []
    current_type = page_types[0]
    start = 0

    for i in range(1, len(page_types)):
        if page_types[i] != current_type:
            chunks.append((start, i - 1, current_type))
            current_type = page_types[i]
            start = i
    chunks.append((start, len(page_types) - 1, current_type))

    return chunks


# ---------------------------------------------------------------------------
# Image extraction
# ---------------------------------------------------------------------------

def _extract_and_save_images(pdf_path, base_folder):
    """Extract embedded images from PDF, save to disk, return URLs and positions.

    Returns:
        (image_urls, image_positions) where image_positions is a list of
        dicts with keys: url, page (1-based), y_pos (vertical position on page).
    """
    import pymupdf

    pdf_path = Path(pdf_path)
    doc = pymupdf.open(str(pdf_path))

    relative_path = get_relative_path(pdf_path, base_folder)
    base_name = pdf_path.stem.replace(" ", "-")
    image_folder = Path(OUTPUT_IMAGE_FOLDER) / IMAGE_FOLDER / relative_path
    image_folder.mkdir(parents=True, exist_ok=True)

    image_urls = []
    image_positions = []
    img_idx = 0

    for page_num in range(len(doc)):
        page = doc[page_num]
        image_list = page.get_images(full=True)

        # Build xref -> rect mapping from image placements on this page
        xref_rects = {}
        for img_info in image_list:
            xref = img_info[0]
            # Get all rects where this image appears on the page
            try:
                rects = page.get_image_rects(xref)
                if rects:
                    xref_rects[xref] = rects[0]  # Use first occurrence
            except Exception:
                pass

        for img_info in image_list:
            xref = img_info[0]
            try:
                pix = pymupdf.Pixmap(doc, xref)
                if pix.n > 4:  # CMYK
                    pix = pymupdf.Pixmap(pymupdf.csRGB, pix)

                img_idx += 1
                filename = f"{base_name}_{img_idx}.png"
                pix.save(str(image_folder / filename))

                if LOCAL_IMAGE_PATH:
                    url_path = f"{LOCAL_IMAGE_PATH}/{relative_path}/{filename}"
                else:
                    url_path = f"{relative_path}/{filename}"
                url = f"{LOCAL_SERVER_URL.rstrip('/')}/{url_path}"
                image_urls.append(url)

                # Record position for later insertion into markdown
                rect = xref_rects.get(xref)
                y_pos = rect.y0 if rect else 0.0
                image_positions.append({
                    "url": url,
                    "page": page_num + 1,
                    "y_pos": y_pos,
                    "img_idx": img_idx,
                })
                print(f"  [IMG {img_idx}] page {page_num + 1} -> {url}")
            except Exception as e:
                print(f"    Warning: Could not extract image xref={xref}: {e}")

    doc.close()
    return image_urls, image_positions


# ---------------------------------------------------------------------------
# Gemini Vision conversion (for visual pages)
# ---------------------------------------------------------------------------

def _render_pages_to_images(pdf_path, page_numbers=None):
    """Render PDF pages to PNG images for Gemini vision.

    Args:
        pdf_path: Path to PDF file
        page_numbers: List of 0-based page numbers to render. None = all pages.

    Returns:
        List of (page_num, img_bytes) tuples.
    """
    import pymupdf

    doc = pymupdf.open(str(pdf_path))
    page_images = []

    pages_to_render = page_numbers if page_numbers is not None else range(len(doc))
    for page_num in pages_to_render:
        page = doc[page_num]
        # Render at 2x resolution for better OCR
        pix = page.get_pixmap(matrix=pymupdf.Matrix(2, 2))
        img_bytes = pix.tobytes("png")
        page_images.append((page_num, img_bytes))

    doc.close()
    return page_images


def _get_base_prompt():
    """Base conversion rules for PDF to markdown."""
    return """Convert this PDF page to Markdown. Follow these rules strictly:

1. Extract ALL text content accurately, preserving the document structure.
2. Use headings (##, ###) for section titles.
3. For TABLES: Do NOT use markdown table format. Instead, convert to a flat hierarchical list:
   - Each main row becomes a bold item: **Row label** — value (with the column header name as unit suffix, read from the table header)
   - Sub-rows become indented bullet points under their parent
   - Example: a table with columns "Feature" and "Cost (USD)" becomes:
     - **Feature A** — 100 USD
       - Sub-feature 1
       - Sub-feature 2
4. Preserve all text content — do not skip or summarize anything.
5. DO NOT add any explanation — return ONLY the markdown content.
6. DO NOT wrap output in code blocks.
7. If there are images/charts, describe them briefly."""


# Number of trailing lines from previous page to include as context
PREV_PAGE_CONTEXT_LINES = 15


def _normalize_line(line):
    """Normalize a line for comparison — strip whitespace, bullets, bold markers."""
    s = line.strip().lstrip('-*').strip()
    s = s.replace('**', '').strip()
    return s


def _merge_with_dedup(prev_md, next_md):
    """Merge two page markdowns, removing overlapping lines at the boundary.

    When Gemini gets previous-page context, it may repeat the last few items
    from the previous page at the start of the next page. This finds and
    removes that overlap.
    """
    prev_lines = prev_md.rstrip().split('\n')
    next_lines = next_md.lstrip().split('\n')

    if not next_lines:
        return prev_md

    # Find overlap: check if the first N lines of next_md match the last N lines of prev_md
    # We check up to PREV_PAGE_CONTEXT_LINES lines
    max_overlap = min(len(prev_lines), len(next_lines), PREV_PAGE_CONTEXT_LINES + 5)
    best_overlap = 0

    for overlap_size in range(1, max_overlap + 1):
        # Compare last `overlap_size` lines of prev with first `overlap_size` lines of next
        prev_tail = [_normalize_line(l) for l in prev_lines[-overlap_size:] if l.strip()]
        next_head = [_normalize_line(l) for l in next_lines[:overlap_size] if l.strip()]

        if prev_tail and next_head and prev_tail == next_head:
            best_overlap = overlap_size

    if best_overlap > 0:
        # Remove overlapping lines from next page, then check if next page has
        # additional sub-items that should be appended
        next_trimmed = '\n'.join(next_lines[best_overlap:]).lstrip()
        if next_trimmed:
            return prev_md.rstrip() + '\n' + next_trimmed
        else:
            return prev_md
    else:
        return prev_md.rstrip() + '\n\n' + next_md.lstrip()


def _convert_pages_with_llm(page_images, api_key):
    """Convert PDF pages using GPT Vision via DeepBricks with sliding window.

    Args:
        page_images: List of (page_num, img_bytes) tuples OR list of img_bytes.
            If tuples, page_num is 0-based and used for page markers.
            If plain bytes, page numbers are inferred sequentially from 1.

    Strategy: send pages in pairs (or small batches) so the model can see content
    that spans page breaks. For each batch, only keep the NEW content (not the
    overlapping page from the previous batch).
    """
    from step2_to_markdown import llm_vision_generate

    base_prompt = _get_base_prompt()

    # Normalize input: ensure we have (page_num, img_bytes) tuples
    if page_images and not isinstance(page_images[0], tuple):
        page_images = [(i, img) for i, img in enumerate(page_images)]

    total = len(page_images)

    if total == 0:
        return ""

    # For small batches (<=5 pages), send all at once
    if total <= 5:
        actual_pages = [p[0] + 1 for p in page_images]
        print(f"  Converting {total} visual pages with GPT Vision (single batch)...")
        prompt = f"""{base_prompt}

This document has {total} pages (pages {', '.join(str(p) for p in actual_pages)}). Convert ALL pages into ONE continuous markdown document.
IMPORTANT: If a table or list spans across page boundaries, MERGE it seamlessly — do NOT split or restart at page breaks.
Keep consistent formatting throughout (units, bold, indentation).
Insert a comment <!-- Page N --> at the start of each page's content (where N is the actual page number)."""

        images = [img_bytes for _, img_bytes in page_images]

        try:
            result = llm_vision_generate(prompt, images, max_tokens=16384)
            if result:
                if result.startswith("```"):
                    result = re.sub(r'^```\w*\n', '', result)
                    result = re.sub(r'\n```$', '', result)
                return result
        except Exception as e:
            print(f"    Warning: Single batch failed: {e}, falling back to chunked...")

    # For larger batches: sliding window of 5 pages with 1-page overlap
    WINDOW_SIZE = 5
    OVERLAP = 1
    all_chunks_md = []
    prev_tail = ""
    i = 0

    while i < total:
        end = min(i + WINDOW_SIZE, total)
        chunk = page_images[i:end]
        actual_pages = [p[0] + 1 for p in chunk]
        page_range = f"{actual_pages[0]}-{actual_pages[-1]}"
        print(f"  Converting pages {page_range} ({len(chunk)} visual pages) with GPT Vision...")

        prompt = base_prompt + f"""

This is pages {page_range} of the document. Convert these pages into markdown.
IMPORTANT: If a table or list spans across page boundaries, MERGE it seamlessly.
Insert a comment <!-- Page N --> at the start of each page's content (where N is the actual page number)."""

        if prev_tail:
            prompt += f"""

The previous chunk ended with:
```
{prev_tail}
```
Continue from where it left off. Do NOT repeat content that was already converted. Only output NEW content from these pages."""

        images = [img_bytes for _, img_bytes in chunk]

        try:
            result = llm_vision_generate(prompt, images, max_tokens=16384)
            if result:
                if result.startswith("```"):
                    result = re.sub(r'^```\w*\n', '', result)
                    result = re.sub(r'\n```$', '', result)
                all_chunks_md.append(result)
                lines = result.strip().split('\n')
                prev_tail = '\n'.join(lines[-PREV_PAGE_CONTEXT_LINES:])
            else:
                all_chunks_md.append(f"<!-- Pages {page_range}: conversion failed -->")
                prev_tail = ""
        except Exception as e:
            print(f"    Warning: LLM failed for pages {page_range}: {e}")
            all_chunks_md.append(f"<!-- Pages {page_range}: conversion failed -->")
            prev_tail = ""

        # Advance by window minus overlap
        i += WINDOW_SIZE - OVERLAP

    # Merge chunks with deduplication
    if len(all_chunks_md) <= 1:
        return all_chunks_md[0] if all_chunks_md else ""

    merged = all_chunks_md[0]
    for chunk_md in all_chunks_md[1:]:
        merged = _merge_with_dedup(merged, chunk_md)
    return merged


# ---------------------------------------------------------------------------
# pymupdf4llm conversion (for text pages)
# ---------------------------------------------------------------------------

def _convert_text_pages_with_pymupdf4llm(pdf_path, text_page_numbers, image_folder):
    """Convert text-heavy pages using pymupdf4llm.

    Args:
        pdf_path: Path to PDF file
        text_page_numbers: List of 0-based page numbers to convert
        image_folder: Folder to save extracted images

    Returns:
        Markdown string for the text pages.
    """
    import pymupdf4llm

    if not text_page_numbers:
        return ""

    image_folder = Path(image_folder)
    image_folder.mkdir(parents=True, exist_ok=True)

    print(f"  📝 Converting {len(text_page_numbers)} text pages with pymupdf4llm...")

    md = pymupdf4llm.to_markdown(
        str(pdf_path),
        pages=text_page_numbers,
        write_images=True,
        image_path=str(image_folder),
    )

    # Add page markers for each page boundary
    # pymupdf4llm inserts form feed characters or page break markers
    # We add our own <!-- Page N --> markers
    result_parts = []
    for page_num in text_page_numbers:
        result_parts.append(f"<!-- Page {page_num + 1} -->")

    # pymupdf4llm returns a single markdown string for all pages.
    # It uses "-----" or page break markers between pages.
    # We insert page markers by splitting on page breaks.
    page_break_pattern = re.compile(r'\n-----\n|\n---\n|\f')
    segments = page_break_pattern.split(md)

    result = ""
    for i, segment in enumerate(segments):
        segment = segment.strip()
        if not segment:
            continue
        if i < len(text_page_numbers):
            result += f"\n<!-- Page {text_page_numbers[i] + 1} -->\n\n"
        result += segment + "\n"

    # If only one segment (no page breaks found), add marker for first page
    if len(segments) <= 1 and text_page_numbers:
        result = f"<!-- Page {text_page_numbers[0] + 1} -->\n\n{md.strip()}\n"

    return result


def _normalize_pymupdf4llm_images(markdown, image_folder, pdf_path, base_folder):
    """Normalize image URLs from pymupdf4llm output to use the standard hosting pattern.

    pymupdf4llm saves images locally with paths like image_folder/img-0001.png.
    We convert these to the standard URL format: LOCAL_SERVER_URL/LOCAL_IMAGE_PATH/...
    """
    pdf_path = Path(pdf_path)
    relative_path = get_relative_path(pdf_path, base_folder)
    image_folder = Path(image_folder)

    def _replace_image_ref(match):
        alt_text = match.group(1)
        img_path = match.group(2)
        # Get just the filename
        filename = Path(img_path).name
        # Check if the file exists in our image folder
        local_path = image_folder / filename
        if local_path.exists():
            # Move to the standard output image folder
            dest_folder = Path(OUTPUT_IMAGE_FOLDER) / IMAGE_FOLDER / relative_path
            dest_folder.mkdir(parents=True, exist_ok=True)
            dest_path = dest_folder / filename
            if not dest_path.exists():
                import shutil
                shutil.copy2(str(local_path), str(dest_path))
            # Build standard URL
            if LOCAL_IMAGE_PATH:
                url_path = f"{LOCAL_IMAGE_PATH}/{relative_path}/{filename}"
            else:
                url_path = f"{relative_path}/{filename}"
            url = f"{LOCAL_SERVER_URL.rstrip('/')}/{url_path}"
            return f"![{alt_text}]({url})"
        return match.group(0)

    return re.sub(r'!\[([^\]]*)\]\(([^)]+)\)', _replace_image_ref, markdown)


# ---------------------------------------------------------------------------
# Post-processing
# ---------------------------------------------------------------------------

def _insert_image_references(markdown, image_positions):
    """Insert image references into markdown based on page markers and position.

    Uses <!-- Page N --> markers in the markdown to find the right location
    for each image, then inserts by vertical position (y_pos) within the page.
    """
    if not image_positions:
        return markdown

    # Group images by page
    images_by_page = {}
    for img in image_positions:
        images_by_page.setdefault(img["page"], []).append(img)
    # Sort each page's images by vertical position
    for page in images_by_page:
        images_by_page[page].sort(key=lambda x: x["y_pos"])

    lines = markdown.split('\n')
    result_lines = []
    current_page = None
    # Track which page's images have been inserted
    inserted_pages = set()

    for line in lines:
        result_lines.append(line)

        # Detect page marker
        page_match = re.match(r'<!--\s*Page\s+(\d+)\s*-->', line.strip())
        if page_match:
            # Before switching to new page, flush any remaining images for current page
            if current_page and current_page not in inserted_pages:
                if current_page in images_by_page:
                    for img in images_by_page[current_page]:
                        result_lines.append(f'\n![Image {img["img_idx"]}]({img["url"]})')
                    inserted_pages.add(current_page)
            current_page = int(page_match.group(1))

    # Flush images for the last page
    if current_page and current_page not in inserted_pages and current_page in images_by_page:
        for img in images_by_page[current_page]:
            result_lines.append(f'\n![Image {img["img_idx"]}]({img["url"]})')
        inserted_pages.add(current_page)

    # Insert any images from pages that had no page marker (fallback: append at end)
    remaining = []
    for page in sorted(images_by_page.keys()):
        if page not in inserted_pages:
            for img in images_by_page[page]:
                remaining.append(f'![Image {img["img_idx"]}]({img["url"]})')
    if remaining:
        result_lines.append('\n<!-- Images without page markers -->')
        result_lines.extend(remaining)

    return '\n'.join(result_lines)


def _clean_garbled_records(markdown):
    """Remove garbled Record blocks that likely come from rotated/vertical text.

    Detects **Record N** blocks where most values are single characters,
    removes them, and renumbers remaining records.
    """
    # Split into segments: before/between/after Record blocks
    record_pattern = re.compile(
        r'(\*\*Record\s+\d+\*\*\s*\n)((?:- .+\n)*)',
        re.MULTILINE,
    )

    def _is_garbled(block_body):
        """Check if a record block is garbled (most values are single chars)."""
        kv_lines = re.findall(r'- \*\*(.+?)\*\*\s*[—–:]\s*(.+)', block_body)
        if len(kv_lines) < 2:
            return False
        single_char_count = sum(
            1 for _, val in kv_lines if len(val.strip()) <= 1
        )
        return single_char_count >= 3 and single_char_count > len(kv_lines) * 0.5

    # Find all record blocks and mark garbled ones for removal
    cleaned = markdown
    matches = list(record_pattern.finditer(markdown))
    if not matches:
        return markdown

    # Process in reverse to preserve offsets
    removed_count = 0
    for match in reversed(matches):
        header = match.group(1)
        body = match.group(2)
        if _is_garbled(body):
            # Replace the entire record with a note
            cleaned = (
                cleaned[:match.start()]
                + "<!-- Record removed: garbled content from rotated/vertical text -->\n"
                + cleaned[match.end():]
            )
            removed_count += 1

    if removed_count > 0:
        print(f"  🧹 Removed {removed_count} garbled record(s)")

        # Renumber remaining records
        counter = [0]

        def _renumber(m):
            counter[0] += 1
            return f"**Record {counter[0]}**"

        cleaned = re.sub(r'\*\*Record\s+\d+\*\*', _renumber, cleaned)

    return cleaned


def _check_document_ordering(markdown):
    """Check if the markdown starts with proper heading content.

    If the first 10 lines contain no heading, log a warning — the
    first chunk may have started mid-document.
    """
    lines = markdown.strip().split('\n')
    first_lines = lines[:10]
    has_heading = any(line.strip().startswith('#') for line in first_lines)
    if not has_heading and lines:
        print(
            "  ⚠️ Warning: No heading found in first 10 lines — "
            "document may start mid-content. Review the first chunk."
        )


def _post_process_pipe_tables(markdown):
    """Convert pipe tables from pymupdf4llm output to key-value flat format.

    Uses the fallback regex-based converter from table_to_kv.
    """
    try:
        from step2_to_markdown.table_to_kv import _fallback_replace_markdown_tables
        return _fallback_replace_markdown_tables(markdown)
    except ImportError:
        # If table_to_kv is not available, leave tables as-is
        return markdown


def _fix_remaining_local_image_paths(markdown, pdf_path, base_folder):
    """Catch any remaining local/relative image paths and convert to HTTPS URLs."""
    pdf_path = Path(pdf_path)
    relative_path = get_relative_path(pdf_path, base_folder)

    def _fix_path(match):
        alt_text = match.group(1)
        img_path = match.group(2)
        if img_path.startswith('http://') or img_path.startswith('https://'):
            return match.group(0)
        filename = Path(img_path).name
        if LOCAL_IMAGE_PATH:
            url_path = f"{LOCAL_IMAGE_PATH}/{relative_path}/{filename}"
        else:
            url_path = f"{relative_path}/{filename}"
        url = f"{LOCAL_SERVER_URL.rstrip('/')}/{url_path}"
        return f"![{alt_text}]({url})"

    return re.sub(r'!\[([^\]]*)\]\(([^)]+)\)', _fix_path, markdown)


# ---------------------------------------------------------------------------
# Hybrid conversion: main entry point
# ---------------------------------------------------------------------------

def _convert_pdf_hybrid(pdf_path, output_folder, base_folder):
    """Hybrid PDF conversion: pymupdf4llm for text pages, Gemini for visual pages.

    Returns:
        (markdown_content, image_urls, image_positions)
    """
    pdf_path = Path(pdf_path)

    api_key = os.environ.get('DEEPBRICKS_API_KEY')

    # Step 1: Classify pages
    page_types = classify_pages(pdf_path)
    text_count = page_types.count('text')
    visual_count = page_types.count('visual')
    print(f"  📊 Pages: {text_count} text, {visual_count} visual (total {len(page_types)})")

    # Step 2: Extract and save embedded images (for visual pages' image references)
    image_urls, image_positions = _extract_and_save_images(pdf_path, base_folder)

    # Step 3: Group consecutive pages of same type
    chunks = _group_consecutive_pages(page_types)

    # Step 4: Convert each chunk with the appropriate method
    chunk_results = []  # list of (start_page, markdown_str)

    # Temporary folder for pymupdf4llm images
    relative_path = get_relative_path(pdf_path, base_folder)
    temp_image_folder = Path(OUTPUT_IMAGE_FOLDER) / IMAGE_FOLDER / relative_path / "_pymupdf4llm_tmp"

    for start_page, end_page, chunk_type in chunks:
        page_numbers = list(range(start_page, end_page + 1))

        if chunk_type == 'text':
            # Use pymupdf4llm for text pages
            md = _convert_text_pages_with_pymupdf4llm(
                pdf_path, page_numbers, temp_image_folder
            )
            # Normalize image URLs from pymupdf4llm
            md = _normalize_pymupdf4llm_images(md, temp_image_folder, pdf_path, base_folder)
            # Safety net: catch any remaining local image paths
            md = _fix_remaining_local_image_paths(md, pdf_path, base_folder)
            # Convert pipe tables to KV flat format
            md = _post_process_pipe_tables(md)
            chunk_results.append((start_page, md))
        else:
            # Use Gemini Vision for visual pages
            if not api_key:
                print(f"  ⚠️ No DEEPBRICKS_API_KEY set, skipping visual pages {start_page + 1}-{end_page + 1}")
                md = f"<!-- Pages {start_page + 1}-{end_page + 1}: visual content, requires Gemini API key -->\n"
                chunk_results.append((start_page, md))
                continue

            print(f"  🔄 Rendering visual pages {start_page + 1}-{end_page + 1}...")
            page_images = _render_pages_to_images(str(pdf_path), page_numbers)
            md = _convert_pages_with_llm(page_images, api_key)
            chunk_results.append((start_page, md))

    # Clean up temp folder
    if temp_image_folder.exists():
        import shutil
        try:
            shutil.rmtree(str(temp_image_folder))
        except Exception:
            pass

    # Step 5: Merge all chunks in page order
    chunk_results.sort(key=lambda x: x[0])
    merged_parts = []
    for _, md in chunk_results:
        md = md.strip()
        if md:
            merged_parts.append(md)

    markdown_content = '\n\n'.join(merged_parts)

    # Clean up HTML artifacts
    markdown_content = markdown_content.replace('<br>', '\n')
    markdown_content = markdown_content.replace('<br/>', '\n')
    markdown_content = markdown_content.replace('<br />', '\n')
    # Remove standalone page number artifacts (e.g., "1/25", "2/25")
    markdown_content = re.sub(r'^\d{1,3}/\d{1,3}\s*$', '', markdown_content, flags=re.MULTILINE)

    return markdown_content, image_urls, image_positions


def _convert_pdf_gemini_only(pdf_path, base_folder):
    """Full Gemini Vision conversion (fallback when pymupdf4llm is not installed).

    Returns:
        (markdown_content, image_urls, image_positions)
    """
    pdf_path = Path(pdf_path)

    api_key = os.environ.get('DEEPBRICKS_API_KEY')
    if not api_key:
        print("  ❌ Error: No DEEPBRICKS_API_KEY set, cannot convert PDF")
        return None, [], []

    # Extract images
    image_urls, image_positions = _extract_and_save_images(pdf_path, base_folder)

    # Render all pages
    print(f"  🔄 Rendering PDF pages...")
    page_images = _render_pages_to_images(str(pdf_path))
    # Convert to plain bytes list for backward compat
    plain_images = [img_bytes for _, img_bytes in page_images]
    print(f"  📄 {len(plain_images)} pages rendered")

    # Convert with Gemini
    markdown_content = _convert_pages_with_llm(plain_images, api_key)

    return markdown_content, image_urls, image_positions


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def convert_pdf_to_markdown(pdf_path, output_folder, base_folder=None):
    """Convert a PDF file to Markdown using hybrid approach.

    Uses pymupdf4llm for text/table pages and Gemini Vision for visual pages.
    Falls back to full Gemini Vision if pymupdf4llm is not installed.

    Args:
        pdf_path: Path to PDF file
        output_folder: Output folder for markdown files
        base_folder: Base folder for relative path calculation

    Returns:
        (md_path, char_count, image_count)
    """
    pdf_path = Path(pdf_path)
    if base_folder is None:
        base_folder = str(pdf_path.parent)

    try:
        print(f"\n📄 Processing PDF: {pdf_path.name}")

        # Try hybrid conversion (pymupdf4llm + Gemini)
        try:
            import pymupdf4llm  # noqa: F401
            has_pymupdf4llm = True
        except ImportError:
            has_pymupdf4llm = False
            print("  ⚠️ pymupdf4llm not installed, falling back to full Gemini Vision")

        if has_pymupdf4llm:
            markdown_content, image_urls, image_positions = _convert_pdf_hybrid(
                pdf_path, output_folder, base_folder
            )
        else:
            api_key = os.environ.get('DEEPBRICKS_API_KEY')
            if not api_key:
                print("  ❌ Error: No DEEPBRICKS_API_KEY set, cannot convert PDF")
                return None, 0, 0
            markdown_content, image_urls, image_positions = _convert_pdf_gemini_only(
                pdf_path, base_folder
            )

        if markdown_content is None:
            return None, 0, 0

        # Post-processing
        # Fix broken bold: "** text**" → "**text**", "-** text**" → "- **text**"
        markdown_content = re.sub(r'\*\*\s+([^*]+?)\*\*', lambda m: '**' + m.group(1).strip() + '**', markdown_content)
        markdown_content = re.sub(r'-\*\*\s*', '- **', markdown_content)

        markdown_content = re.sub(r'\n{3,}', '\n\n', markdown_content)

        # Collapse consecutive repeated lines (>3 identical lines → keep 1)
        pdf_lines = markdown_content.split('\n')
        collapsed = []
        repeat_count = 0
        for k in range(len(pdf_lines)):
            if k > 0 and pdf_lines[k].strip() == pdf_lines[k-1].strip() and pdf_lines[k].strip():
                repeat_count += 1
                if repeat_count <= 2:  # keep up to 3 identical lines
                    collapsed.append(pdf_lines[k])
            else:
                if repeat_count > 2:
                    print(f"  🧹 Collapsed {repeat_count + 1} repeated lines: {pdf_lines[k-1].strip()[:60]}")
                repeat_count = 0
                collapsed.append(pdf_lines[k])
        if repeat_count > 2:
            print(f"  🧹 Collapsed {repeat_count + 1} repeated lines: {pdf_lines[-1].strip()[:60]}")
        markdown_content = '\n'.join(collapsed)

        # Collapse alternating repeated 2-line patterns (e.g., ABABAB... → ABA)
        pdf_lines = markdown_content.split('\n')
        collapsed_alt = []
        i = 0
        while i < len(pdf_lines):
            # Check if we can form a pair at position i
            if i + 1 < len(pdf_lines):
                line_a = pdf_lines[i].strip()
                line_b = pdf_lines[i + 1].strip()

                # Only process non-empty pairs
                if line_a and line_b:
                    # Count how many times this (A, B) pair repeats consecutively
                    pair_count = 1
                    j = i + 2
                    while j + 1 < len(pdf_lines):
                        if pdf_lines[j].strip() == line_a and pdf_lines[j + 1].strip() == line_b:
                            pair_count += 1
                            j += 2
                        else:
                            break

                    # If pattern repeats more than 2 times, keep only 2 occurrences
                    if pair_count > 2:
                        # Keep 2 pairs (4 lines total)
                        for k in range(4):
                            collapsed_alt.append(pdf_lines[i + k])
                        print(f"  🧹 Collapsed {pair_count} alternating repeated pairs: {line_a[:40]} / {line_b[:40]}")
                        i += pair_count * 2  # Skip all occurrences of the pattern
                    else:
                        # Not a long repeating pattern, keep current line and continue
                        collapsed_alt.append(pdf_lines[i])
                        i += 1
                else:
                    # Empty line(s), just keep and continue
                    collapsed_alt.append(pdf_lines[i])
                    i += 1
            else:
                # Last line, just keep it
                collapsed_alt.append(pdf_lines[i])
                i += 1

        markdown_content = '\n'.join(collapsed_alt)

        # Strip trailing LLM explanation (lines that don't start with markdown markers)
        lines = markdown_content.rstrip().split('\n')
        while lines and not lines[-1].strip().startswith(('-', '*', '#', '|', '!')) and lines[-1].strip():
            removed = lines.pop()
            print(f"  🧹 Stripped trailing explanation: {removed[:80]}")
        markdown_content = '\n'.join(lines)

        # Insert image references from extracted images
        markdown_content = _insert_image_references(markdown_content, image_positions)

        # Clean garbled records
        markdown_content = _clean_garbled_records(markdown_content)

        # Check document ordering
        _check_document_ordering(markdown_content)

        # Save output
        output_path = Path(output_folder)
        output_path.mkdir(parents=True, exist_ok=True)
        md_file = output_path / f"{pdf_path.stem}.md"
        md_file.write_text(markdown_content, encoding="utf-8")

        print(f"  ✅ Markdown: {md_file}")
        print(f"  📊 Length: {len(markdown_content)} chars, {len(image_urls)} images")

        return str(md_file), len(markdown_content), len(image_urls)

    except Exception as e:
        print(f"  ❌ Error: {e}")
        import traceback
        traceback.print_exc()
        return None, 0, 0
