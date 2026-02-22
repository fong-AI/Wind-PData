#!/usr/bin/env python3
"""
Convert DOCX files to Markdown using Docling with actual image hyperlinks.
Extract images and replace placeholders with real HTTPS URLs for RAG.
Optionally OCR images using LightOnOCR-2-1B for text extraction.
"""
import os
import zipfile
import json
import re
import html
from pathlib import Path
from datetime import datetime
from dotenv import load_dotenv
from step2_to_markdown.docling_patches import apply_patches
apply_patches()  # Fix Docling paragraph absorption before importing converter
from docling.document_converter import DocumentConverter

SCRIPT_DIR = Path(__file__).parent
load_dotenv(SCRIPT_DIR / ".env")

INPUT_FOLDER = os.getenv("INPUT_FOLDER", "/home/phong/PROJECT/ai-knowledge-hub/data/data_process")
OUTPUT_MD_FOLDER = os.getenv("OUTPUT_MD_FOLDER_DOCX", "output_markdown_docx")
OUTPUT_IMAGE_FOLDER = os.getenv("OUTPUT_FOLDER", "output")
IMAGE_FOLDER = os.getenv("IMAGE_FOLDER", "images")
PROCESSED_LOG_FILE = "processed_docx_to_md_with_images.json"

# HTTPS Local Server Configuration
LOCAL_SERVER_URL = os.getenv("LOCAL_SERVER_URL", "https://localhost:8443")
LOCAL_IMAGE_PATH = os.getenv("LOCAL_IMAGE_PATH", "images")

# OCR Configuration - OCR text from images
USE_IMAGE_OCR = os.getenv("USE_IMAGE_OCR", "false").lower() == "true"

# Lazy load OCR service
_ocr_service = None


def get_ocr_service():
    """Lazy load LightOnOCR service"""
    global _ocr_service
    if _ocr_service is None and USE_IMAGE_OCR:
        try:
            from utils.ocr_service import ocr_image, is_available
            if is_available():
                _ocr_service = ocr_image
                print("  LightOnOCR: Enabled for image text extraction")
            else:
                print("  LightOnOCR: Dependencies not installed, skipping image OCR")
        except ImportError:
            print("  LightOnOCR: Service not found, skipping image OCR")
    return _ocr_service


def ensure_folders():
    """Tạo các thư mục cần thiết"""
    Path(OUTPUT_MD_FOLDER).mkdir(parents=True, exist_ok=True)
    Path(OUTPUT_IMAGE_FOLDER, IMAGE_FOLDER).mkdir(parents=True, exist_ok=True)
    print(f"Input: {Path(INPUT_FOLDER).absolute()}")
    print(f"Output Markdown: {Path(OUTPUT_MD_FOLDER).absolute()}")
    print(f"Output Images: {Path(OUTPUT_IMAGE_FOLDER, IMAGE_FOLDER).absolute()}")


def load_processed_files():
    """Load danh sách file đã xử lý"""
    if os.path.exists(PROCESSED_LOG_FILE):
        with open(PROCESSED_LOG_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}


def save_processed_files(processed_files):
    """Lưu danh sách file đã xử lý"""
    with open(PROCESSED_LOG_FILE, "w", encoding="utf-8") as f:
        json.dump(processed_files, f, indent=2, ensure_ascii=False)


def scan_docx_files(limit=None):
    """Scan file DOCX trong INPUT_FOLDER"""
    files = [p for p in Path(INPUT_FOLDER).rglob("*.docx") if not p.name.startswith("~$")]
    if limit:
        files = files[:limit]
    return files


def normalize_folder_name(name):
    """Chuẩn hóa tên folder: thay space bằng - và gộp nhiều dấu - liên tiếp"""
    result = name.replace(" ", "-")
    result = re.sub(r'-+', '-', result)
    result = result.strip('-')
    return result


def get_relative_path(docx_path, base_folder=None):
    """Lấy relative path từ base_folder (hoặc INPUT_FOLDER), giữ nguyên cấu trúc folder

    Nếu file nằm ngoài base_folder, chỉ trả về tên file (normalized)
    """
    if base_folder is None:
        base_folder = INPUT_FOLDER

    try:
        rel_path = docx_path.relative_to(Path(base_folder))
        parent_path = rel_path.parent
        docx_name = normalize_folder_name(docx_path.stem)

        if parent_path == Path("."):
            return docx_name
        else:
            full_path = parent_path / docx_name
            return normalize_folder_name(str(full_path).replace("\\", "/"))
    except ValueError:
        # File nằm ngoài base_folder -> chỉ dùng tên file
        return normalize_folder_name(docx_path.stem)


def extract_images_from_docx(docx_path):
    """Extract images from DOCX with precise position context for reinsertion.

    For each image, captures:
    - data, ext, original_name: image binary data
    - text_before_in_para: text runs BEFORE this image in the same paragraph
    - text_after_in_para: text runs AFTER this image in the same paragraph
    - prev_para_text: text of the previous non-empty paragraph
    - context: full paragraph text (for backward compat)
    - prev_context: previous paragraph text (for backward compat)
    - from_table: whether image is inside a table
    """
    from lxml import etree

    images = []
    try:
        with zipfile.ZipFile(docx_path, "r") as docx:
            # Step 1: Parse relationships to map rId -> image file
            rels_content = docx.read("word/_rels/document.xml.rels").decode('utf-8')
            rid_to_image = {}
            for match in re.finditer(r'Id="(rId\d+)"[^>]*Target="(media/[^"]+)"', rels_content):
                rid_to_image[match.group(1)] = f"word/{match.group(2)}"

            # Step 2: Parse document.xml using lxml for precise element ordering
            doc_xml = docx.read("word/document.xml")
            root = etree.fromstring(doc_xml)

            W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
            A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
            R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

            body = root.find(f'{{{W}}}body')
            if body is None:
                return images

            # Check if a paragraph is inside a table
            table_ranges = set()
            for tbl in body.iter(f'{{{W}}}tbl'):
                for p in tbl.iter(f'{{{W}}}p'):
                    table_ranges.add(id(p))

            prev_para_text = ""

            # Walk all paragraphs in document order (including inside tables)
            for para in body.iter(f'{{{W}}}p'):
                in_table = id(para) in table_ranges

                # Build ordered list of (type, value) for this paragraph
                # by iterating children in order
                items = []  # ('text', str) or ('img', rId)
                for elem in para.iter():
                    if elem.tag == f'{{{W}}}t':
                        if elem.text:
                            items.append(('text', elem.text))
                    elif elem.tag == f'{{{A}}}blip':
                        rid = elem.get(f'{{{R}}}embed')
                        if rid and rid in rid_to_image:
                            items.append(('img', rid))

                # Extract full paragraph text
                para_text = ''.join(v for t, v in items if t == 'text').strip()

                # For each image in this paragraph, compute text_before and text_after
                for item_idx, (itype, ival) in enumerate(items):
                    if itype != 'img':
                        continue
                    rid = ival
                    file = rid_to_image[rid]

                    # Collect text before this image in the paragraph
                    text_before = ''.join(
                        v for t, v in items[:item_idx] if t == 'text'
                    ).strip()

                    # Collect text after this image in the paragraph
                    text_after = ''.join(
                        v for t, v in items[item_idx + 1:] if t == 'text'
                    ).strip()

                    try:
                        images.append({
                            'data': docx.read(file),
                            'ext': Path(file).suffix,
                            'original_name': file,
                            'text_before_in_para': text_before,
                            'text_after_in_para': text_after,
                            'prev_para_text': prev_para_text,
                            'context': para_text,
                            'prev_context': prev_para_text,
                            'from_table': in_table,
                        })
                    except Exception as e:
                        print(f"    Warning: Could not extract image {file}: {e}")

                if para_text:
                    prev_para_text = para_text

    except Exception as e:
        print(f"    Error opening DOCX: {e}")
        import traceback
        traceback.print_exc()

    return images


def save_image_local(folder_path, filename, image_bytes):
    """Lưu ảnh vào folder local"""
    Path(folder_path).mkdir(parents=True, exist_ok=True)
    file_path = Path(folder_path) / filename
    with open(file_path, "wb") as f:
        f.write(image_bytes)
    return str(file_path)


def extract_and_save_images(docx_path, original_docx_path=None):
    """Extract ảnh và tạo mapping tới HTTPS URLs, optionally OCR images.

    Args:
        docx_path: Path to DOCX file (step1 output) for saving/naming
        original_docx_path: Path to original DOCX (before step1) for better
                           image context from table cells. If None, uses docx_path.

    Returns: (image_urls, image_ocr_texts, image_contexts)
        image_contexts: list of {'context': str, 'prev_context': str}
    """
    # Extract images from original DOCX if available (better table context)
    source_path = Path(original_docx_path) if original_docx_path else docx_path
    if not source_path.exists():
        source_path = docx_path
    images = extract_images_from_docx(source_path)
    image_urls = []
    image_ocr_texts = []
    image_contexts = []

    if not images:
        return image_urls, image_ocr_texts, image_contexts

    relative_path = get_relative_path(docx_path)
    docx_base_name = docx_path.stem.replace(" ", "-")
    image_folder = Path(OUTPUT_IMAGE_FOLDER) / IMAGE_FOLDER / relative_path

    # Get OCR service if enabled
    ocr_func = get_ocr_service()

    for idx, img_data in enumerate(images, 1):
        filename = f"{docx_base_name}_{idx}{img_data['ext']}"
        local_path = save_image_local(image_folder, filename, img_data['data'])

        # Tạo HTTPS local URL
        if LOCAL_IMAGE_PATH:
            url_path = f"{LOCAL_IMAGE_PATH}/{relative_path}/{filename}"
        else:
            url_path = f"{relative_path}/{filename}"

        https_url = f"{LOCAL_SERVER_URL.rstrip('/')}/{url_path}"
        image_urls.append(https_url)
        image_contexts.append({
            'context': img_data.get('context', ''),
            'prev_context': img_data.get('prev_context', ''),
            'from_table': img_data.get('from_table', False),
            'text_before_in_para': img_data.get('text_before_in_para', ''),
            'text_after_in_para': img_data.get('text_after_in_para', ''),
            'prev_para_text': img_data.get('prev_para_text', ''),
        })

        # OCR image if enabled
        ocr_text = ""
        if ocr_func:
            try:
                ocr_text = ocr_func(img_data['data'])
                if ocr_text.strip():
                    print(f"  [IMG {idx}] {img_data['original_name']} -> {https_url} (OCR: {len(ocr_text)} chars)")
                else:
                    print(f"  [IMG {idx}] {img_data['original_name']} -> {https_url} (no text)")
            except Exception as e:
                print(f"  [IMG {idx}] {img_data['original_name']} -> {https_url} (OCR error: {e})")
        else:
            print(f"  [IMG {idx}] {img_data['original_name']} -> {https_url}")

        image_ocr_texts.append(ocr_text)

    return image_urls, image_ocr_texts, image_contexts


def _normalize_for_match(text):
    """Strip markdown formatting and normalize for comparison."""
    text = re.sub(r'[#*_`\[\]()•\-]', ' ', text)
    return re.sub(r'\s+', ' ', text).strip().lower()


def _word_set(text):
    """Extract set of significant words (2+ chars) for fuzzy matching."""
    return set(w.lower() for w in re.findall(r'\w{2,}', text))


def _match_score(line_text, target_text):
    """Calculate word overlap score between line and target text."""
    if not target_text or not line_text:
        return 0
    target_words = _word_set(target_text)
    if not target_words:
        return 0
    line_words = _word_set(line_text)
    return len(target_words & line_words) / len(target_words)


def _find_context_line(lines, same_text, prev_text, search_start=0):
    """Find the best line index matching the image's text context.

    Uses substring match first (precise), then falls back to word overlap (fuzzy).
    """
    for target_text in [same_text, prev_text]:
        if not target_text or len(target_text) < 3:
            continue
        norm_target = _normalize_for_match(target_text)
        if not norm_target:
            continue

        # Try 1: exact match (normalized line == normalized target)
        for i in range(search_start, len(lines)):
            norm_line = _normalize_for_match(lines[i])
            if norm_line and norm_line == norm_target:
                return i

        # Try 2: substring match
        for i in range(search_start, len(lines)):
            norm_line = _normalize_for_match(lines[i])
            if norm_line and norm_target in norm_line:
                return i

        # Try 3: word overlap (fuzzy fallback)
        for i in range(search_start, len(lines)):
            if _match_score(lines[i], target_text) >= 0.5:
                return i

    return -1


def _extract_xml_paragraphs(docx_path):
    """Extract all text paragraphs from DOCX XML in document order.

    Returns list of paragraph texts (non-empty only), preserving order.
    Used to detect paragraphs that Docling dropped (e.g. single-item lists).
    Skips paragraphs inside table cells (<w:tbl>) to avoid table duplication.
    """
    paragraphs = []
    try:
        with zipfile.ZipFile(docx_path, "r") as docx:
            doc_content = docx.read("word/document.xml").decode('utf-8')
            TEXT_RE = re.compile(r'<w:t\b[^>]*>(.*?)</w:t>')

            # Remove table content first to avoid extracting table cell text
            # Tables are rendered separately by Docling
            doc_no_tables = re.sub(r'<w:tbl\b.*?</w:tbl>', '', doc_content, flags=re.DOTALL)

            for p_match in re.finditer(r'<w:p[ >].*?</w:p>', doc_no_tables, re.DOTALL):
                texts = TEXT_RE.findall(p_match.group(0))
                text = ''.join(texts).strip()
                if text:
                    paragraphs.append(text)
    except Exception as e:
        print(f"    Warning: Could not extract XML paragraphs: {e}")
    return paragraphs


def _map_xml_paras_to_md_lines(xml_paras, lines, norm_func):
    """Map each XML paragraph to its markdown line index.

    Returns a list parallel to xml_paras where each element is the line index
    in `lines` that contains that paragraph's text, or -1 if not found.
    Uses monotonic ordering: each paragraph must map to a line >= the previous
    paragraph's mapped line, preventing ambiguous matches.
    """
    md_lines_norm = [norm_func(line) for line in lines]
    mapping = []  # xml_para_index -> md_line_index
    search_start = 0

    for para in xml_paras:
        norm_para = norm_func(para)
        if len(norm_para) < 3:
            mapping.append(-1)
            continue

        found = -1
        for li in range(search_start, len(md_lines_norm)):
            if md_lines_norm[li] and norm_para in md_lines_norm[li]:
                found = li
                break
        mapping.append(found)
        if found >= 0:
            search_start = found  # maintain monotonic ordering

    return mapping


def _split_merged_paragraphs(markdown, docx_path):
    """Detect and split paragraphs that Docling merged into a single line.

    When two consecutive XML paragraphs map to the same markdown line, Docling
    merged them. This function splits such lines back into separate paragraphs.
    Also detects list-style merges where paragraphs are joined with ' > ' or
    similar separators.
    """
    xml_paras = _extract_xml_paragraphs(docx_path)
    if not xml_paras:
        return markdown

    def _norm(text):
        text = re.sub(r'[#*_`\[\]()•\-\d+\.]', ' ', text)
        text = re.sub(r'&gt;', '>', text)
        text = re.sub(r'&lt;', '<', text)
        text = re.sub(r'&amp;', '&', text)
        text = re.sub(r'\s+([,:;])', r'\1', text)
        return re.sub(r'\s+', ' ', text).strip().lower()

    lines = markdown.split('\n')
    mapping = _map_xml_paras_to_md_lines(xml_paras, lines, _norm)

    # Find groups of consecutive XML paragraphs mapped to the same line
    # Group: list of xml_para indices that share a markdown line
    splits = {}  # md_line_index -> list of xml para texts (in order)
    i = 0
    while i < len(xml_paras):
        li = mapping[i]
        if li < 0:
            i += 1
            continue
        # Collect consecutive xml paras mapped to same line
        group = [i]
        j = i + 1
        while j < len(xml_paras):
            if mapping[j] == li:
                group.append(j)
                j += 1
            elif mapping[j] == -1:
                # Unmapped para between two mapped-to-same-line paras - check next
                j += 1
            else:
                break
        if len(group) > 1:
            splits[li] = group
        i = j if j > i + 1 else i + 1

    if not splits:
        return markdown

    # Also detect list-style joiners: "A > B > C" where A, B, C are separate XML paras
    JOINERS = re.compile(r'\s*>\s*|\s*→\s*|\s*->\s*')

    split_count = 0
    # Process in reverse order so line indices stay valid
    for li in sorted(splits.keys(), reverse=True):
        group = splits[li]
        original_line = lines[li]

        # Preserve leading markdown formatting (headers, list markers)
        leading_match = re.match(r'^(\s*(?:#{1,6}\s+|[-*+]\s+|\d+\.\s+)?)', original_line)
        leading = leading_match.group(1) if leading_match else ''

        # Try to split the line by finding each XML para's text in it
        norm_line = _norm(original_line)
        para_texts = []
        for xi in group:
            clean = xml_paras[xi].replace('&gt;', '>').replace('&lt;', '<').replace('&amp;', '&')
            para_texts.append(clean)

        # Verify all para texts are actually present in this line
        all_present = True
        for pt in para_texts:
            if _norm(pt) not in norm_line:
                all_present = False
                break

        if not all_present:
            continue

        # Strategy 1: Try splitting by known joiners (' > ', ' → ', ' -> ')
        joiner_split = JOINERS.split(original_line.strip())
        if len(joiner_split) >= len(para_texts):
            # Joiner-based split matches - use it
            new_lines = []
            for part in joiner_split:
                part = part.strip()
                if part:
                    new_lines.append(part)
            if len(new_lines) > 1:
                lines[li:li + 1] = ['\n'.join(new_lines)]
                # Actually insert as separate lines
                replacement = []
                for nl in new_lines:
                    replacement.append(nl)
                    replacement.append('')
                if replacement and replacement[-1] == '':
                    replacement.pop()
                lines[li:li + 1] = replacement
                split_count += len(new_lines) - 1
                continue

        # Strategy 2: Split by finding each para's text position in the line
        # Build a split by locating each para text in the original line
        remaining = original_line
        new_lines = []
        for pt in para_texts:
            norm_pt = _norm(pt)
            norm_rem = _norm(remaining)
            pos = norm_rem.find(norm_pt)
            if pos < 0:
                break
            # Find approximate char position in original remaining text
            # by matching word-by-word
            new_lines.append(pt)
        else:
            # Successfully identified all paragraphs
            if len(new_lines) > 1:
                replacement = []
                for nl in new_lines:
                    replacement.append(nl)
                    replacement.append('')
                if replacement and replacement[-1] == '':
                    replacement.pop()
                lines[li:li + 1] = replacement
                split_count += len(new_lines) - 1

    if split_count > 0:
        print(f"  🔧 Split {split_count} merged paragraph(s) back into separate lines")

    return '\n'.join(lines)


def _recover_missing_paragraphs(markdown, docx_path):
    """Compare Docling markdown with raw DOCX XML paragraphs and re-insert any
    paragraphs that Docling dropped or merged.

    Docling sometimes drops single-item list paragraphs (numId used only once)
    or merges short paragraphs into adjacent ones. This function:
    1. Splits paragraphs that were merged into the same markdown line
    2. Detects truly missing text and inserts it at the correct position
       using monotonic XML-to-markdown mapping for precise insertion points
    """
    # Phase 1: Split merged paragraphs first
    markdown = _split_merged_paragraphs(markdown, docx_path)

    xml_paras = _extract_xml_paragraphs(docx_path)
    if not xml_paras:
        return markdown

    # Normalize markdown for comparison (strip formatting)
    def _norm(text):
        text = re.sub(r'[#*_`\[\]()•\-\d+\.]', ' ', text)
        text = re.sub(r'&gt;', '>', text)
        text = re.sub(r'&lt;', '<', text)
        text = re.sub(r'&amp;', '&', text)
        # Normalize spaces around punctuation (Docling adds space before : etc.)
        text = re.sub(r'\s+([,:;])', r'\1', text)
        return re.sub(r'\s+', ' ', text).strip().lower()

    md_normalized = _norm(markdown)

    # Find missing paragraphs
    missing = []  # (index_in_xml, text)
    for i, para in enumerate(xml_paras):
        norm_para = _norm(para)
        if len(norm_para) < 3:
            continue
        if norm_para not in md_normalized:
            missing.append((i, para))

    if not missing:
        return markdown

    print(f"  🔧 Recovering {len(missing)} paragraphs dropped by Docling:")
    for _, text in missing:
        print(f"     + {text[:80]}")

    # Build monotonic mapping of XML paragraphs to markdown lines
    # This ensures each XML para maps to a unique position, maintaining order
    lines = markdown.split('\n')
    mapping = _map_xml_paras_to_md_lines(xml_paras, lines, _norm)

    insertions = []  # (line_index, text_to_insert)

    for xml_idx, para_text in missing:
        # Find bounded insertion region using monotonic mapping:
        # - prev_bound: line of the nearest previous mapped XML paragraph
        # - next_bound: line of the nearest next mapped XML paragraph
        prev_bound = -1
        for pi in range(xml_idx - 1, -1, -1):
            if mapping[pi] >= 0:
                prev_bound = mapping[pi]
                break

        next_bound = len(lines)
        for ni in range(xml_idx + 1, len(xml_paras)):
            if mapping[ni] >= 0:
                next_bound = mapping[ni]
                break

        # Insert after the previous bound (between prev and next anchors)
        insert_after_line = prev_bound

        # Decode HTML entities for markdown output
        clean_text = para_text.replace('&gt;', '>').replace('&lt;', '<').replace('&amp;', '&')
        insertions.append((insert_after_line, clean_text))

    # Sort by line index descending to insert without shifting
    insertions.sort(key=lambda x: x[0], reverse=True)
    for line_idx, text in insertions:
        if line_idx >= 0:
            lines.insert(line_idx + 1, '')
            lines.insert(line_idx + 2, text)
        else:
            # No anchor found, prepend
            lines.insert(0, text)
            lines.insert(1, '')

    return '\n'.join(lines)


def _build_image_md(idx, url, ocr_texts):
    """Build markdown string for a single image."""
    img_md = f"![Image {idx + 1}]({url})"
    ocr_text = ocr_texts[idx] if idx < len(ocr_texts) else ""
    if ocr_text and ocr_text.strip():
        img_md += f"\n\n> **Image text:** {ocr_text.strip()}\n"
    return img_md


def _replace_placeholders_sequential(markdown, image_urls, image_ocr_texts):
    """Replace Docling <!-- image --> placeholders with images in order.

    Used when the number of placeholders matches the number of extracted images,
    meaning Docling's positions are reliable.
    """
    placeholder_re = re.compile(r'(🖼️ View Image|<!-- image -->)')
    idx = 0

    def replacer(match):
        nonlocal idx
        if idx < len(image_urls):
            img_md = _build_image_md(idx, image_urls[idx], image_ocr_texts)
            idx += 1
            return img_md
        return ''

    result = placeholder_re.sub(replacer, markdown)
    result = re.sub(r'\n{3,}', '\n\n', result)
    return result


def _reinsert_images_by_xml_order(markdown, image_urls, image_ocr_texts, image_contexts):
    """Remove Docling placeholders and reinsert images at correct positions
    based on precise XML element ordering (text_before/text_after within paragraph).

    Each image knows:
    - text_before_in_para: text runs before it in the same paragraph
    - text_after_in_para: text runs after it in the same paragraph
    - prev_para_text: text of previous non-empty paragraph

    Placement rules:
    1. If text_before_in_para → insert AFTER line matching that text
    2. If no text_before but text_after_in_para → insert BEFORE line matching that text
    3. If no text in same para → insert AFTER line matching prev_para_text
    4. Fallback: insert after previous image position
    """
    # Remove all Docling image placeholders
    markdown = re.sub(r'🖼️ View Image|<!-- image -->', '', markdown)
    markdown = re.sub(r'\n{3,}', '\n\n', markdown)

    lines = markdown.split('\n')

    insertions = []  # list of (line_index, image_markdown_string, insert_before)
    search_start = 0

    for idx in range(len(image_urls)):
        ctx = image_contexts[idx] if idx < len(image_contexts) else {}
        img_md = _build_image_md(idx, image_urls[idx], image_ocr_texts)

        text_before = ctx.get('text_before_in_para', '')
        text_after = ctx.get('text_after_in_para', '')
        prev_para = ctx.get('prev_para_text', '') or ctx.get('prev_context', '')

        target_line = -1
        insert_before = False  # whether to insert before vs after target_line

        # Rule 1: image has text before it in same paragraph → insert after that text
        if text_before:
            target_line = _find_context_line(lines, text_before, '', search_start)
            insert_before = False

        # Rule 2: no text before, but text after → insert before that text
        if target_line < 0 and text_after:
            target_line = _find_context_line(lines, text_after, '', search_start)
            insert_before = True

        # Rule 3: standalone image paragraph → insert after previous paragraph text
        if target_line < 0 and prev_para:
            target_line = _find_context_line(lines, prev_para, '', search_start)
            insert_before = False

        # Rule 4: fallback to whole paragraph context (backward compat)
        if target_line < 0:
            same_text = ctx.get('context', '')
            target_line = _find_context_line(lines, same_text, prev_para, search_start)
            insert_before = False

        if target_line >= 0:
            insertions.append((target_line, img_md, insert_before))
            search_start = target_line
        else:
            insertions.append((search_start, img_md, False))

    # Insert images forward, tracking offset from previous insertions
    offset = 0
    for line_idx, img_md, insert_before in insertions:
        adjusted = line_idx + offset
        if insert_before:
            lines.insert(adjusted, '')
            lines.insert(adjusted + 1, img_md)
            offset += 2
        else:
            lines.insert(adjusted + 1, '')
            lines.insert(adjusted + 2, img_md)
            offset += 2

    return '\n'.join(lines)


def _remove_duplicate_escaped_lines(markdown):
    r"""Remove duplicate lines that differ only by backslash-escaped underscores.

    Docling sometimes emits the same line twice: once with escaped underscores
    (e.g. STATUS\_CODE) and once without (STATUS_CODE). This keeps the unescaped
    version and removes the escaped duplicate.
    Also handles cases where one line has a list marker prefix (- ) and the other doesn't.
    """
    def _normalize(s):
        """Strip leading list markers and backslash escapes for comparison."""
        s = re.sub(r'^[\s]*[-*+]\s+', '', s)
        s = s.replace('\\_', '_')
        return s.strip()

    def _is_filler(s):
        """Check if line is blank, image, or horizontal rule (not content)."""
        s = s.strip()
        return not s or s.startswith('![') or s == '---'

    lines = markdown.split('\n')
    result = []
    skip_indices = set()
    # Look ahead up to 6 lines (skip blank, image, hr lines between duplicates)
    for i in range(len(lines)):
        if _is_filler(lines[i]):
            continue
        norm_a = _normalize(lines[i])
        if not norm_a:
            continue
        for j in range(i + 1, min(i + 7, len(lines))):
            if _is_filler(lines[j]):
                continue
            norm_b = _normalize(lines[j])
            if norm_a == norm_b and lines[i] != lines[j]:
                if lines[i].count('\\_') <= lines[j].count('\\_'):
                    skip_indices.add(j)
                else:
                    skip_indices.add(i)
            break  # only compare with next content line

    for i, line in enumerate(lines):
        if i not in skip_indices:
            result.append(line)
    return '\n'.join(result)


def convert_docx_to_markdown_with_images(docx_path, output_folder, base_folder=None,
                                          original_docx_path=None):
    docx_path = Path(docx_path)
    """Convert một file DOCX sang Markdown với image links thực tế và OCR text

    Args:
        docx_path: Path to DOCX file (step1 output)
        output_folder: Output folder for markdown files
        base_folder: Base folder to calculate relative paths (default: INPUT_FOLDER)
                     If file is outside base_folder, output directly to output_folder
        original_docx_path: Path to original DOCX (before step1) for better
                           image positioning from table cell context
    """
    if base_folder is None:
        base_folder = INPUT_FOLDER

    try:
        print(f"\n📄 Processing: {docx_path.name}")

        # Step 1: Extract images with context (from original if available)
        image_urls, image_ocr_texts, image_contexts = extract_and_save_images(
            docx_path, original_docx_path=original_docx_path
        )

        # Step 2: Convert sang markdown bằng Docling
        print(f"  🔄 Converting to Markdown...")
        converter = DocumentConverter()
        result = converter.convert(str(docx_path))
        markdown_content = result.document.export_to_markdown(include_annotations=False)

        # Step 2.5: Recover paragraphs dropped by Docling
        source_for_recovery = Path(original_docx_path) if original_docx_path else docx_path
        if not source_for_recovery.exists():
            source_for_recovery = docx_path
        markdown_content = _recover_missing_paragraphs(markdown_content, source_for_recovery)

        # Step 3: Insert images into markdown using precise XML ordering
        # Always use XML-based ordering for correct image positions
        if image_urls:
            markdown_content = _reinsert_images_by_xml_order(
                markdown_content, image_urls, image_ocr_texts, image_contexts
            )

        # Step 3.5: Post-process markdown text
        # a) Remove duplicate lines caused by Docling escaping (e.g. STATUS\_CODE vs STATUS_CODE)
        markdown_content = _remove_duplicate_escaped_lines(markdown_content)
        # b) Decode HTML entities (&amp; -> &, &gt; -> >, etc.)
        markdown_content = html.unescape(markdown_content)
        # c) Remove escaped underscores (\_) that Docling adds unnecessarily
        # These break code/URLs/JSON keys. Keep raw underscores.
        markdown_content = markdown_content.replace('\\_', '_')
        # d) Fix malformed URLs: https:/ → https:// (Docling strips one slash)
        markdown_content = re.sub(r'https:/([^/])', r'https://\1', markdown_content)
        markdown_content = re.sub(r'http:/([^/])', r'http://\1', markdown_content)
        # e) Remove empty headers (## with no text)
        markdown_content = re.sub(r'^#{1,6}\s*$', '', markdown_content, flags=re.MULTILINE)
        # f) Fix mixed header syntax like "#### ###Title" → "### Title"
        markdown_content = re.sub(r'^(#{1,6})\s+#{1,6}\s*', r'\1 ', markdown_content, flags=re.MULTILINE)
        # g) Remove orphaned single characters on their own line (converter artifacts)
        markdown_content = re.sub(r'^\s*[a-zA-Z]\s*$', '', markdown_content, flags=re.MULTILINE)
        # h) Fix bold formatting - applied LINE-BY-LINE to prevent cross-line matching
        def _fix_bold_inline(line):
            # Fix "** Warning****" → "**Warning**" (normalize multi-asterisk bold)
            line = re.sub(
                r'\*{2,}\s*(\w[^*]*?)\*{2,}',
                lambda m: '**' + m.group(1).strip() + '**',
                line
            )
            # Fix "** text **" → "**text**" (strip spaces inside bold markers)
            line = re.sub(
                r'\*\*(\s*)([^*]+?)(\s*)\*\*',
                lambda m: '**' + m.group(2).strip() + '**',
                line
            )
            # Fix "-**text" → "- **text"
            line = re.sub(r'^-\*\*\s*', '- **', line)
            # Fix "word**bold**word" → "word **bold** word"
            # Use position-based pairing to avoid matching across bold blocks
            def _space_around_bold(text):
                parts = text.split('**')
                if len(parts) < 3:
                    return text
                result = []
                for i, part in enumerate(parts):
                    result.append(part)
                    if i < len(parts) - 1:
                        is_opening = (i % 2 == 0)  # 0,2,4.. are before opening **
                        if is_opening:
                            # Add space before opening ** if preceded by word char
                            if part and re.search(r'\w$', part):
                                result.append(' ')
                            result.append('**')
                        else:
                            result.append('**')
                            # Add space after closing ** if followed by word char
                            next_part = parts[i + 1] if i + 1 < len(parts) else ''
                            if next_part and re.match(r'\w', next_part):
                                result.append(' ')
                return ''.join(result)
            line = _space_around_bold(line)
            # Remove isolated empty bold markers (e.g., " **** " → " ")
            line = re.sub(r'\s\*{4,}(?=\s|[.,;:!?]|$)', '', line)
            return line
        markdown_content = '\n'.join(_fix_bold_inline(l) for l in markdown_content.split('\n'))
        # i) Remove exact duplicate consecutive non-empty lines
        lines_dedup = markdown_content.split('\n')
        deduped = [lines_dedup[0]] if lines_dedup else []
        for k in range(1, len(lines_dedup)):
            if lines_dedup[k].strip() and lines_dedup[k].strip() == lines_dedup[k-1].strip():
                continue
            deduped.append(lines_dedup[k])
        markdown_content = '\n'.join(deduped)
        # j) Fix Vietnamese text concatenation: "đóCơ" → "đó Cơ", "lýHệ" → "lý Hệ"
        # Pattern: lowercase Vietnamese char followed immediately by uppercase Vietnamese char
        markdown_content = re.sub(
            r'([a-záàảãạăắằẳẵặâấầẩẫậéèẻẽẹêếềểễệíìỉĩịóòỏõọôốồổỗộơớờởỡợúùủũụưứừửữựýỳỷỹỵđ])'
            r'([A-ZÁÀẢÃẠĂẮẰẲẴẶÂẤẦẨẪẬÉÈẺẼẸÊẾỀỂỄỆÍÌỈĨỊÓÒỎÕỌÔỐỒỔỖỘƠỚỜỞỠỢÚÙỦŨỤƯỨỪỬỮỰÝỲỶỸỴĐ])',
            r'\1 \2',
            markdown_content
        )
        # k) Fix spaces inserted inside URLs by Docling (handles all URL formats)
        # This fixes URLs in markdown links, bare URLs, and any other format
        def _fix_url_spaces(text):
            """Remove spaces from within URLs (path and query string portions).

            Handles:
            - Markdown links: [text](https://example.com/path with spaces?key=val ue)
            - Bare URLs: https://example.com/path with spaces?key=val ue
            - URLs followed by punctuation, end of line, or whitespace

            Examples of broken URLs that get fixed:
            - https://docs.google.com/document/d/1e8Wqj Y3_a YHrvwyt_nl EBc/edit
              → https://docs.google.com/document/d/1e8WqjY3_aYHrvwyt_nlEBc/edit
            - view_type=form cids=1 → view_type=form&cids=1
            """
            # Step 1: Fix URLs in markdown links [text](URL)
            # This handles URLs inside parentheses in markdown link syntax
            text = re.sub(
                r'(\[[^\]]*\]\()(https?://[^)]+)\)',
                lambda m: m.group(1) + m.group(2).replace(' ', '') + ')',
                text
            )

            # Step 2: Fix bare URLs (not in markdown links)
            # Match: https://domain/path with spaces?query with spaces
            # Strategy: Match protocol + URL parts that may have spaces, then remove spaces
            # But avoid matching URLs already in markdown link parentheses
            #
            # Pattern breakdown:
            # - (?<!\]\() - negative lookbehind: not preceded by ]( (markdown link)
            # - (https?://) - capture protocol
            # - ([^\s)]+) - URL start: non-space, non-) chars (domain and initial path)
            # - (\s+[^\s)]+)* - zero or more: space(s) + non-space chars (broken URL parts)
            # - (?=\s|$|:) - lookahead: followed by space, end of line, or : (separator)
            #
            # The (?=\s|$|:) prevents matching ": text" after URL like "https://site.com/: info"
            def _remove_spaces_from_bare_url(match):
                protocol = match.group(1)
                # Combine all URL parts and remove spaces
                url_parts = ''.join(g for g in match.groups()[1:] if g)
                return protocol + url_parts.replace(' ', '')

            text = re.sub(
                r'(?<!\]\()(https?://)([^\s)]+)(\s+[^\s)]+)*(?=\s|$|:)',
                _remove_spaces_from_bare_url,
                text
            )

            return text

        markdown_content = _fix_url_spaces(markdown_content)

        # l) Fix malformed image links: URL text merged with image markdown
        # Pattern: URL_TEXT + N + ](https://knowledgehub.../name_N.png) where ![Image N was lost
        # The image number N from filename gets fused with URL text's trailing digits
        def _fix_malformed_image_links(text):
            lines = text.split('\n')
            fixed = []
            link_re = re.compile(
                r'^(.+)\]\((https://knowledgehub\.izysync\.com/images/[^)]+?_(\d+)\.png)\)$'
            )
            for line in lines:
                stripped = line.lstrip()
                if stripped.startswith('![') or '](https://knowledgehub.izysync.com/images/' not in line:
                    fixed.append(line)
                    continue
                m = link_re.match(line)
                if m:
                    url_text = m.group(1)  # text before ](
                    img_url = m.group(2)   # knowledgehub image URL
                    img_num = m.group(3)   # image number from filename
                    # Check: URL text ends with fused image number AND looks like a URL
                    if url_text.endswith(img_num) and '://' in url_text and '![' not in url_text:
                        original_text = url_text[:-len(img_num)]
                        if original_text.strip():
                            fixed.append(original_text.rstrip())
                            fixed.append('')
                        fixed.append(f'![Image {img_num}]({img_url})')
                    else:
                        fixed.append(line)
                else:
                    fixed.append(line)
            return '\n'.join(fixed)
        markdown_content = _fix_malformed_image_links(markdown_content)

        # m) Fix backslash URLs in markdown links: [text](https:\path\to) → [text](https://path/to)
        def _fix_backslash_urls(text):
            def _fix_bs_url(match):
                prefix = match.group(1)  # [text](
                url = match.group(2)     # https:\path\to
                url = url.replace('\\', '/')
                # Ensure https:/ becomes https://
                url = re.sub(r'^(https?):/{1}(?!/)', r'\1://', url)
                return prefix + url + ')'
            # Fix [text](https:\...) markdown links
            text = re.sub(r'(\[[^\]]*\]\()(https?:\\[^)]+)\)', _fix_bs_url, text)
            # Fix bare URL](https:\...) - missing opening [
            text = re.sub(
                r'^(https?://[^\]\s]+)\]\((https?:\\[^)]+)\)',
                lambda m: '[' + m.group(1) + '](' + re.sub(r'^(https?):/{1}(?!/)', r'\1://', m.group(2).replace('\\', '/')) + ')',
                text,
                flags=re.MULTILINE
            )
            return text
        markdown_content = _fix_backslash_urls(markdown_content)

        # Step 4: Tạo tên file output (dynamic path handling)
        try:
            relative_path = docx_path.relative_to(base_folder)
            output_path = Path(output_folder) / relative_path.parent
        except ValueError:
            # File nằm ngoài base_folder -> output trực tiếp vào output_folder
            output_path = Path(output_folder)

        output_path.mkdir(parents=True, exist_ok=True)
        md_file = output_path / f"{docx_path.stem}.md"

        # Step 5: Lưu markdown
        with open(md_file, "w", encoding="utf-8") as f:
            f.write(markdown_content)

        print(f"  ✅ Markdown: {md_file}")
        print(f"  📊 Length: {len(markdown_content)} chars, {len(image_urls)} images")

        return str(md_file), len(markdown_content), len(image_urls)

    except Exception as e:
        print(f"  ❌ Error: {e}")
        import traceback
        traceback.print_exc()
        return None, 0, 0


def process_all_docx(limit=5):
    """Xử lý tất cả file DOCX"""
    print("=" * 70)
    print("DOCX to Markdown Converter with Image Links (for RAG)")
    print("=" * 70)

    ensure_folders()
    print(f"Local HTTPS URL: {LOCAL_SERVER_URL}")
    print("-" * 70)

    processed_files = load_processed_files()
    docx_files = scan_docx_files(limit=limit)

    if not docx_files:
        print("❌ No DOCX files found!")
        return

    print(f"\n🔍 Found {len(docx_files)} DOCX file(s)")
    if limit:
        print(f"⚡ Processing first {limit} files only (for testing)")
    print()

    success_count = 0
    error_count = 0
    total_chars = 0
    total_images = 0

    for idx, docx_file in enumerate(docx_files, 1):
        file_key = str(docx_file.absolute())

        # Skip if already processed
        if file_key in processed_files:
            print(f"\n[{idx}/{len(docx_files)}] ⏭️  Skipped (already processed): {docx_file.name}")
            continue

        print(f"\n[{idx}/{len(docx_files)}]", end=" ")
        md_file, char_count, image_count = convert_docx_to_markdown_with_images(
            docx_file, OUTPUT_MD_FOLDER
        )

        # Mark as processed
        processed_files[file_key] = {
            "processed_at": datetime.now().isoformat(),
            "success": bool(md_file),
            "output_file": md_file if md_file else None,
            "char_count": char_count,
            "image_count": image_count
        }

        if md_file:
            success_count += 1
            total_chars += char_count
            total_images += image_count
        else:
            error_count += 1

    # Save progress
    save_processed_files(processed_files)

    # Summary
    print("\n" + "=" * 70)
    print("SUMMARY")
    print("=" * 70)
    print(f"✅ Successfully converted: {success_count} file(s)")
    print(f"❌ Failed: {error_count} file(s)")
    print(f"📊 Total markdown size: {total_chars:,} characters")
    print(f"🖼️  Total images extracted: {total_images}")
    print(f"📁 Markdown output: {Path(OUTPUT_MD_FOLDER).absolute()}")
    print(f"📁 Images output: {Path(OUTPUT_IMAGE_FOLDER, IMAGE_FOLDER).absolute()}")
    print("=" * 70)
    print(f"\n💡 Images served at: {LOCAL_SERVER_URL}")
    print(f"   Start server: cd {Path(OUTPUT_IMAGE_FOLDER).absolute()} && python ../simple_https_server.py")


def convert_single_file(input_file, output_folder=None):
    """Convert một file DOCX đơn lẻ (không cần nằm trong INPUT_FOLDER)"""
    docx_path = Path(input_file).resolve()

    if not docx_path.exists():
        print(f"❌ File not found: {docx_path}")
        return None, 0, 0

    if not docx_path.suffix.lower() == '.docx':
        print(f"❌ Not a DOCX file: {docx_path}")
        return None, 0, 0

    # Xác định output folder
    if output_folder is None:
        output_folder = docx_path.parent  # Output cùng thư mục với input
    else:
        output_folder = Path(output_folder)

    output_folder.mkdir(parents=True, exist_ok=True)

    print("=" * 70)
    print("DOCX to Markdown Converter (Single File Mode)")
    print("=" * 70)
    print(f"Input: {docx_path}")
    print(f"Output folder: {output_folder}")
    print(f"Image URL base: {LOCAL_SERVER_URL}")
    print("-" * 70)

    # Convert với base_folder = parent của file (để relative path = filename only)
    md_file, char_count, image_count = convert_docx_to_markdown_with_images(
        docx_path, output_folder, base_folder=docx_path.parent
    )

    if md_file:
        print("\n" + "=" * 70)
        print(f"✅ Success!")
        print(f"📄 Output: {md_file}")
        print(f"📊 Size: {char_count:,} chars, {image_count} images")
        print("=" * 70)

    return md_file, char_count, image_count


if __name__ == "__main__":
    import sys
    import argparse

    parser = argparse.ArgumentParser(
        description="Convert DOCX to Markdown with image links",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Convert single file (output cùng thư mục)
  python docx_to_markdown_with_images.py input.docx

  # Convert single file với output folder
  python docx_to_markdown_with_images.py input.docx -o /path/to/output

  # Batch convert từ INPUT_FOLDER (5 files)
  python docx_to_markdown_with_images.py --batch

  # Batch convert tất cả files
  python docx_to_markdown_with_images.py --batch all

  # Batch convert N files
  python docx_to_markdown_with_images.py --batch 100
"""
    )
    parser.add_argument("input", nargs="?", help="Input DOCX file (for single file mode)")
    parser.add_argument("-o", "--output", help="Output folder for markdown file")
    parser.add_argument("--batch", nargs="?", const=5, metavar="LIMIT",
                        help="Batch mode: process files from INPUT_FOLDER. Optional limit (default: 5, 'all' for unlimited)")

    args = parser.parse_args()

    if args.batch is not None:
        # Batch mode
        if args.batch == "all":
            limit = None
        else:
            try:
                limit = int(args.batch)
            except ValueError:
                print(f"Invalid limit: {args.batch}")
                sys.exit(1)
        process_all_docx(limit=limit)
    elif args.input:
        # Single file mode
        convert_single_file(args.input, args.output)
    else:
        parser.print_help()
