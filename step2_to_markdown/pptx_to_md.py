#!/usr/bin/env python3
"""
Convert PPTX files to Markdown using python-pptx + GPT Vision LLM.

Approach:
1. python-pptx extracts text, tables, image URLs per slide
2. LibreOffice renders each slide as an image
3. GPT Vision sees both the raw text AND the slide image for accurate cleanup
   (handles complex layouts, annotations, mockups, etc.)

Fallback: if no LLM available, uses heuristic formatting.
"""
import os
import re
import subprocess
import tempfile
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
INPUT_FOLDER = os.getenv("INPUT_FOLDER", "")
USE_LLM_CLEANUP = os.getenv("USE_LLM_CLEANUP_PPTX", "true").lower() == "true"
DEEPBRICKS_MODEL = os.getenv("DEEPBRICKS_VISION_MODEL", "GPT-5.1")


def normalize_folder_name(name):
    result = name.replace(" ", "-")
    result = re.sub(r'-+', '-', result)
    return result.strip('-')


def get_relative_path(file_path, base_folder=None):
    if base_folder is None:
        base_folder = INPUT_FOLDER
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


def _extract_and_save_images(pptx_path, base_folder=None):
    """Extract images from ppt/media/, save to disk, return URLs list."""
    pptx_path = Path(pptx_path)
    images = []
    try:
        with zipfile.ZipFile(pptx_path, "r") as z:
            media_files = sorted(
                [n for n in z.namelist() if n.startswith("ppt/media/")]
            )
            for name in media_files:
                try:
                    images.append({
                        'data': z.read(name),
                        'ext': Path(name).suffix,
                        'original_name': name,
                    })
                except Exception as e:
                    print(f"    Warning: Could not extract {name}: {e}")
    except Exception as e:
        print(f"    Error opening PPTX: {e}")

    if not images:
        return [], {}

    relative_path = get_relative_path(pptx_path, base_folder)
    base_name = pptx_path.stem.replace(" ", "-")
    image_folder = Path(OUTPUT_IMAGE_FOLDER) / IMAGE_FOLDER / relative_path

    image_urls = []
    name_to_url = {}
    for idx, img_data in enumerate(images, 1):
        filename = f"{base_name}_{idx}{img_data['ext']}"
        image_folder.mkdir(parents=True, exist_ok=True)
        (image_folder / filename).write_bytes(img_data['data'])

        if LOCAL_IMAGE_PATH:
            url_path = f"{LOCAL_IMAGE_PATH}/{relative_path}/{filename}"
        else:
            url_path = f"{relative_path}/{filename}"
        https_url = f"{LOCAL_SERVER_URL.rstrip('/')}/{url_path}"
        image_urls.append(https_url)
        name_to_url[img_data['original_name']] = https_url
        print(f"  [IMG {idx}] {img_data['original_name']} -> {https_url}")

    return image_urls, name_to_url


def _get_slide_image_urls(slide, pptx_path, name_to_url):
    """Get image URLs for pictures in this slide, in shape order."""
    urls = []
    try:
        with zipfile.ZipFile(pptx_path, "r") as z:
            slide_part = slide.part
            slide_rel_path = slide_part.partname.replace('/ppt/', 'ppt/')
            rels_path = slide_rel_path.replace('.xml', '.xml.rels')
            rels_path = rels_path.replace('slides/', 'slides/_rels/')

            if rels_path in z.namelist():
                rels_content = z.read(rels_path).decode('utf-8')
                rid_to_target = {}
                for m in re.finditer(r'Id="(rId\d+)"[^>]*Target="([^"]+)"', rels_content):
                    target = m.group(2)
                    if '../media/' in target:
                        media_name = 'ppt/media/' + target.split('../media/')[-1]
                        rid_to_target[m.group(1)] = media_name

                slide_xml = z.read(slide_rel_path).decode('utf-8')
                for blip_match in re.finditer(r'<a:blip[^>]*r:embed="(rId\d+)"', slide_xml):
                    rid = blip_match.group(1)
                    media_name = rid_to_target.get(rid)
                    if media_name and media_name in name_to_url:
                        urls.append(name_to_url[media_name])
    except Exception:
        pass

    return urls


def _slide_to_raw_markdown(slide, slide_num, pptx_path, name_to_url):
    """Extract raw content from a slide — text, tables, images — sorted by position."""
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    parts = []  # (top_position, content_type, markdown_text)

    for shape in slide.shapes:
        top = shape.top or 0

        if shape.has_table:
            table = shape.table
            rows = []
            for row in table.rows:
                cells = [cell.text.strip().replace('\n', ' ') for cell in row.cells]
                rows.append(cells)
            if rows:
                header = rows[0]
                md_lines = ["| " + " | ".join(header) + " |"]
                md_lines.append("| " + " | ".join(["---"] * len(header)) + " |")
                for row in rows[1:]:
                    while len(row) < len(header):
                        row.append("")
                    md_lines.append("| " + " | ".join(row[:len(header)]) + " |")
                parts.append((top, 'table', '\n'.join(md_lines)))

        elif shape.has_text_frame:
            lines = []
            for para in shape.text_frame.paragraphs:
                t = para.text.strip()
                if t:
                    lines.append(t)
            if lines:
                parts.append((top, 'text', '\n'.join(lines)))

    # Get image URLs for this slide
    slide_img_urls = _get_slide_image_urls(slide, pptx_path, name_to_url)

    # Add images sorted by position
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    img_idx = 0
    for shape in slide.shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            top = shape.top or 0
            if img_idx < len(slide_img_urls):
                parts.append((top, 'image', f"![Image]({slide_img_urls[img_idx]})"))
                img_idx += 1

    # Sort by vertical position
    parts.sort(key=lambda x: x[0])

    if not parts:
        return ""

    raw_lines = []
    for _, ctype, content in parts:
        raw_lines.append(content)

    return '\n\n'.join(raw_lines)


def _render_slides_to_images(pptx_path):
    """Render PPTX slides to images using LibreOffice -> PDF -> pymupdf."""
    import pymupdf

    with tempfile.TemporaryDirectory() as tmpdir:
        # Convert PPTX to PDF with LibreOffice
        result = subprocess.run(
            ['libreoffice', '--headless', '--convert-to', 'pdf', '--outdir', tmpdir, str(pptx_path)],
            capture_output=True, timeout=120
        )

        pdf_files = list(Path(tmpdir).glob('*.pdf'))
        if not pdf_files:
            print(f"    Warning: LibreOffice conversion failed: {result.stderr.decode()[:200]}")
            return []

        # Render each PDF page to PNG
        doc = pymupdf.open(str(pdf_files[0]))
        slide_images = []
        for page_num in range(len(doc)):
            page = doc[page_num]
            pix = page.get_pixmap(matrix=pymupdf.Matrix(2, 2))
            slide_images.append(pix.tobytes("png"))
        doc.close()

        return slide_images


def _cleanup_with_llm(raw_slides_md, slide_images, api_key):
    """Use GPT Vision to clean up PPTX extraction, slide by slide.

    Sends both the raw extracted text AND the rendered slide image to the model.
    This allows the model to understand complex visual layouts (mockups, annotations, etc.)
    while having accurate text from python-pptx extraction.
    """
    from step2_to_markdown import llm_vision_generate, llm_generate

    slides_raw = raw_slides_md.split('\n\n---\n\n')
    cleaned_slides = []

    for i, slide_md in enumerate(slides_raw):
        slide_num = i + 1
        has_image = i < len(slide_images) and slide_images[i] is not None

        prompt = f"""You are cleaning up markdown extracted from slide {slide_num} of a PowerPoint presentation.
Below is the raw text extracted by python-pptx. {"An image of the actual slide is also provided so you can see the visual layout." if has_image else ""}

RULES — follow strictly:
1. The slide should have ONE heading (## Title). If the title is split across multiple lines, merge them.
2. If standalone text lines match a table's column headers, merge them into the table header.
3. Numbered items (01, 02...) followed by labels should be merged: "01. LABEL".
4. If the slide shows a UI mockup/wireframe with annotations, organize the content as:
   - A heading describing what the slide shows
   - The relevant image link(s) (keep ![Image](...) exactly as-is)
   - Annotation notes as bullet points describing what each annotation says
5. Keep section divider slides (heading-only) as-is.
6. DO NOT change any image links — keep them exactly as-is.
7. DO NOT change any table data — only fix headers if standalone text matches.
8. DO NOT add any explanation — return ONLY the cleaned markdown for this slide.
9. DO NOT wrap output in code blocks.
10. Keep ALL actual content — don't remove meaningful text or data.

RAW EXTRACTED TEXT:
{slide_md}

CLEANED MARKDOWN FOR THIS SLIDE:"""

        try:
            if has_image:
                result = llm_vision_generate(prompt, [slide_images[i]], max_tokens=4096)
            else:
                result = llm_generate(prompt, max_tokens=4096)

            if result:
                if result.startswith("```"):
                    result = re.sub(r'^```\w*\n', '', result)
                    result = re.sub(r'\n```$', '', result)
                cleaned_slides.append(result)
            else:
                cleaned_slides.append(slide_md)
        except Exception as e:
            print(f"    Warning: LLM failed for slide {slide_num}: {e}")
            cleaned_slides.append(slide_md)

    return '\n\n---\n\n'.join(cleaned_slides)


def _cleanup_text_only(raw_markdown, api_key):
    """Fallback: text-only LLM cleanup without slide images."""
    from step2_to_markdown import llm_generate

    prompt = f"""You are cleaning up markdown extracted from a PowerPoint presentation.
The raw extraction has issues because text boxes are extracted independently.

RULES — follow strictly:
1. Each slide is separated by `---`. Keep slide separators.
2. Each slide should have ONE heading (## Title). If a slide title is split across multiple lines (e.g. "HUMAN" and "RESOURCE" as separate lines), merge them into one heading (## HUMAN RESOURCE).
3. If standalone text lines (like "Name", "Position", "Email") appear right before a markdown table and match the table's column headers, merge them INTO the table as its header row or remove the standalone lines (they're redundant).
4. Numbered items like "01", "02" followed by labels like "PROJECT OVERVIEW", "RESOURCES" should be merged as "01. PROJECT OVERVIEW", "02. RESOURCES" etc.
5. Remove slides that have ONLY a heading with no other content (these are section divider slides). Exception: keep them if they contain useful standalone text.
6. DO NOT change any image links (![Image](...)) — keep them exactly as-is.
7. DO NOT change any table data — only fix headers if standalone text matches.
8. DO NOT add any explanation — return ONLY the cleaned markdown.
9. DO NOT wrap output in code blocks.
10. Keep ALL actual content — don't remove meaningful text or data.

RAW MARKDOWN:
{raw_markdown}

CLEANED MARKDOWN:"""

    try:
        result = llm_generate(prompt, max_tokens=8192)
        if result:
            if result.startswith("```"):
                result = re.sub(r'^```\w*\n', '', result)
                result = re.sub(r'\n```$', '', result)
            return result
        return raw_markdown
    except Exception as e:
        print(f"  Warning: LLM cleanup failed: {e}")
        return raw_markdown


def _fallback_format(raw_markdown):
    """Basic formatting without LLM — make first text line per slide a heading."""
    slides = raw_markdown.split('\n\n---\n\n')
    formatted = []
    for slide_md in slides:
        lines = slide_md.strip().split('\n')
        if not lines:
            continue
        new_lines = []
        first_text = True
        for line in lines:
            if first_text and line.strip() and not line.startswith('|') and not line.startswith('!['):
                if line.isupper() or len(line) < 60:
                    new_lines.append(f"## {line}")
                else:
                    new_lines.append(line)
                first_text = False
            else:
                new_lines.append(line)
        formatted.append('\n'.join(new_lines))
    return '\n\n---\n\n'.join(formatted)


def convert_pptx_to_markdown(pptx_path, output_folder, base_folder=None, use_llm=None):
    """Convert a PPTX file to Markdown with image links.

    Uses python-pptx for text extraction + slide rendering + GPT Vision for cleanup.

    Args:
        pptx_path: Path to PPTX file
        output_folder: Output folder for markdown files
        base_folder: Base folder for relative path calculation
        use_llm: Override USE_LLM_CLEANUP setting

    Returns:
        (md_path, char_count, image_count)
    """
    pptx_path = Path(pptx_path)
    if base_folder is None:
        base_folder = str(pptx_path.parent)

    if use_llm is None:
        use_llm = USE_LLM_CLEANUP

    api_key = None
    if use_llm:
        api_key = os.environ.get('DEEPBRICKS_API_KEY')
        if not api_key:
            print("  Warning: No DEEPBRICKS_API_KEY, disabling LLM cleanup for PPTX")
            use_llm = False

    try:
        from pptx import Presentation

        print(f"\n📄 Processing PPTX: {pptx_path.name}")

        # Step 1: Extract and save images
        image_urls, name_to_url = _extract_and_save_images(pptx_path, base_folder)

        # Step 2: Extract raw slide content with python-pptx
        print(f"  🔄 Extracting slide content...")
        prs = Presentation(str(pptx_path))

        slide_mds = []
        for i, slide in enumerate(prs.slides, 1):
            slide_md = _slide_to_raw_markdown(slide, i, str(pptx_path), name_to_url)
            if slide_md.strip():
                slide_mds.append(slide_md)

        raw_markdown = '\n\n---\n\n'.join(slide_mds)

        # Step 3: LLM cleanup
        if use_llm and api_key:
            # Try to render slides as images for Vision-based cleanup
            print(f"  🖼️ Rendering slides as images...")
            slide_images = _render_slides_to_images(str(pptx_path))

            if slide_images:
                print(f"  🤖 Cleaning up with GPT Vision ({len(slide_images)} slide images)...")
                markdown_content = _cleanup_with_llm(raw_markdown, slide_images, api_key)
            else:
                print(f"  🤖 Cleaning up with GPT (text-only, no slide images)...")
                markdown_content = _cleanup_text_only(raw_markdown, api_key)
        else:
            markdown_content = _fallback_format(raw_markdown)

        markdown_content = re.sub(r'\n{3,}', '\n\n', markdown_content)

        # Remove duplicate consecutive headers (same heading text within 5 lines)
        pptx_lines = markdown_content.split('\n')
        seen_headers = {}
        remove_indices = set()
        for k, line in enumerate(pptx_lines):
            hm = re.match(r'^(#{1,6})\s+(.+)', line.strip())
            if hm:
                header_text = hm.group(2).strip().lower()
                if header_text in seen_headers and k - seen_headers[header_text] < 50:
                    remove_indices.add(k)
                else:
                    seen_headers[header_text] = k
        if remove_indices:
            pptx_lines = [l for k, l in enumerate(pptx_lines) if k not in remove_indices]
            markdown_content = '\n'.join(pptx_lines)
            print(f"  🧹 Removed {len(remove_indices)} duplicate headers")

        # Fix broken image references from LLM cleanup (e.g., ![Image](...))
        markdown_content = re.sub(
            r'!\[([^\]]*)\]\(([^)]*)\)',
            lambda m: '' if not m.group(2).strip() or m.group(2).strip() == '...' or not m.group(2).strip().startswith('http') else m.group(0),
            markdown_content
        )
        markdown_content = re.sub(r'\n{3,}', '\n\n', markdown_content)

        # Step 4: Save output
        output_path = Path(output_folder)

        output_path.mkdir(parents=True, exist_ok=True)
        md_file = output_path / f"{pptx_path.stem}.md"
        md_file.write_text(markdown_content, encoding="utf-8")

        print(f"  ✅ Markdown: {md_file}")
        print(f"  📊 Length: {len(markdown_content)} chars, {len(image_urls)} images")

        return str(md_file), len(markdown_content), len(image_urls)

    except Exception as e:
        print(f"  ❌ Error: {e}")
        import traceback
        traceback.print_exc()
        return None, 0, 0
