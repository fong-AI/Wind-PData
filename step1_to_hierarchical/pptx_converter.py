#!/usr/bin/env python3
"""
Convert PPTX files to hierarchical DOCX format.

This script reads PowerPoint files, converts tables to hierarchical
text format using GPT via DeepBricks API, and preserves images.

Usage:
    python pptx_to_hierarchical_docx.py input.pptx output.docx
    python pptx_to_hierarchical_docx.py input.pptx  # Output to input.docx

Environment:
    DEEPBRICKS_API_KEY: Your DeepBricks API key (in .env file or environment)

Requirements:
    pip install openai python-docx python-dotenv python-pptx
"""

import argparse
import os
import sys
import re
import io
from pathlib import Path
from typing import Optional

# Load .env file from script directory
try:
    from dotenv import load_dotenv
    env_path = Path(__file__).parent / '.env'
    if env_path.exists():
        load_dotenv(env_path)
        print(f"Loaded .env from: {env_path}")
except ImportError:
    pass

try:
    from openai import OpenAI
except ImportError:
    print("Error: openai not installed. Run: pip install openai")
    sys.exit(1)

try:
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.enum.shapes import MSO_SHAPE_TYPE
except ImportError:
    print("Error: python-pptx not installed. Run: pip install python-pptx")
    sys.exit(1)

try:
    from docx import Document
    from docx.shared import Inches as DocxInches, Pt as DocxPt
except ImportError:
    print("Error: python-docx not installed. Run: pip install python-docx")
    sys.exit(1)


EXTRACTION_PROMPT = """Convert this table data to hierarchical bullet list.

CRITICAL RULES:
1. KEEP ORIGINAL ROW ORDER - top to bottom
2. ONE ITEM PER LINE - never split a single cell's content across multiple lines
3. Each line MUST start with "- " prefix
4. NO markdown tables, NO ## headers

FORMAT RULES:
- Each row = one "- " line
- Use ":" to separate field name from value
- Use 2-space indentation for sub-items
- NEVER break long text into multiple lines - keep on single line
- If first row looks like headers, use them as field names

IMPORTANT:
- Every "- " line is a COMPLETE item
- Long text stays on ONE line
- Preserve all data, no duplicates

Convert now:"""


def clean_multiple_colons(text: str) -> str:
    """Remove multiple colons with spaces between them."""
    result = text
    result = re.sub(r'(:\s*){2,}', ': ', result)
    result = re.sub(r'^(\s*-\s*):\s*', r'\1', result)
    result = re.sub(r':\s*$', '', result)
    return result


def remove_repeated_header(text: str) -> str:
    """Remove repeated header text at the start of lines."""
    result = text
    prefix_match = re.match(r'^(\s*-\s*)', result)
    prefix = prefix_match.group(1) if prefix_match else ''
    content = result[len(prefix):] if prefix else result

    parts = content.split(': ')
    if len(parts) >= 2:
        first_part = parts[0].strip()
        if first_part and len(first_part) > 5:
            count = sum(1 for p in parts if p.strip() == first_part)
            if count > 1:
                seen_first = False
                new_parts = []
                for p in parts:
                    if p.strip() == first_part:
                        if not seen_first:
                            new_parts.append(p)
                            seen_first = True
                    else:
                        new_parts.append(p)
                result = prefix + ': '.join(new_parts)
    return result


def remove_duplicate_text(text: str) -> str:
    """Remove duplicate text patterns and fix formatting issues."""
    result = clean_multiple_colons(text)
    result = remove_repeated_header(result)

    pattern = r'([^:]{3,}?):\s*\1:?'
    prev_text = None
    while prev_text != result:
        prev_text = result
        result = re.sub(pattern, r'\1:', result, flags=re.IGNORECASE)

    parts = result.split(': ')
    if len(parts) == 2:
        part1 = parts[0].lstrip('- ').strip()
        part2 = parts[1].rstrip(':').strip()
        if part1.lower() == part2.lower():
            prefix = '- ' if result.strip().startswith('- ') else ''
            result = prefix + part1 + ':'

    result = re.sub(r':{2,}', ':', result)
    result = re.sub(r':\s+:', ':', result)
    result = re.sub(r':([^\s:])', r': \1', result)
    result = re.sub(r':\s*$', '', result)

    return result


def is_empty_bullet(text: str) -> bool:
    """Check if a line is essentially empty."""
    cleaned = re.sub(r'^[\s\-•:]+$', '', text.strip())
    if len(cleaned) == 0:
        return True
    content = text.lstrip().lstrip('-').lstrip('•').strip()
    if re.match(r'^[\s:]+$', content):
        return True
    return False


def extract_table_as_text(table) -> str:
    """Extract table content as plain text."""
    rows = []
    for row in table.rows:
        cells = []
        for cell in row.cells:
            cell_text = cell.text.strip() if cell.text else ""
            if cell_text:
                cells.append(cell_text)
        if cells:
            rows.append(" | ".join(cells))
    return "\n".join(rows)


def convert_with_gpt(
    table_text: str,
    api_key: str,
    model_name: str = "GPT-5.1"
) -> str:
    """Convert table text to hierarchical format using GPT via DeepBricks API."""
    client = OpenAI(
        api_key=api_key,
        base_url="https://api.deepbricks.ai/v1/",
    )

    prompt = f"""{EXTRACTION_PROMPT}

TABLE CONTENT:
{table_text}
"""

    response = client.chat.completions.create(
        model=model_name,
        messages=[{"role": "user", "content": prompt}],
        temperature=0.1,
        max_tokens=8192,
    )

    return response.choices[0].message.content.strip()


def process_hierarchical_text(text: str) -> list:
    """Process and clean hierarchical text."""
    lines = text.strip().split('\n')
    merged = []

    for line in lines:
        if not line.strip():
            continue

        stripped = line.lstrip()

        if stripped.startswith('- ') or not merged:
            cleaned_line = remove_duplicate_text(line)
            if is_empty_bullet(cleaned_line):
                continue
            merged.append(cleaned_line)
        else:
            if merged:
                merged[-1] = merged[-1].rstrip() + ' ' + stripped

    return merged


def process_pptx(
    pptx_path: str,
    output_path: Optional[str] = None,
    api_key: Optional[str] = None,
    model_name: str = "GPT-5.1"
) -> str:
    """
    Process PPTX: convert tables to hierarchical, preserve images.

    Args:
        pptx_path: Path to input PPTX
        output_path: Path to output DOCX (optional)
        api_key: DeepBricks API key
        model_name: GPT model to use via DeepBricks

    Returns:
        Path to output file
    """
    pptx_path = Path(pptx_path)

    if not pptx_path.exists():
        raise FileNotFoundError(f"PPTX not found: {pptx_path}")

    # Get API key
    api_key = api_key or os.environ.get('DEEPBRICKS_API_KEY')
    if not api_key:
        raise ValueError("DEEPBRICKS_API_KEY not set.")

    # Determine output path
    if output_path:
        out_path = Path(output_path)
    else:
        out_path = pptx_path.with_suffix('.docx')

    # Load presentation
    print(f"Loading: {pptx_path.name}")
    prs = Presentation(str(pptx_path))

    print(f"Found {len(prs.slides)} slides")

    # Create output document
    doc = Document()

    # Process each slide
    for slide_idx, slide in enumerate(prs.slides, 1):
        print(f"Processing slide {slide_idx}/{len(prs.slides)}...")

        # Add slide header
        doc.add_heading(f"Slide {slide_idx}", level=1)

        # Collect shapes and sort by position (top to bottom, left to right)
        shapes_with_pos = []
        for shape in slide.shapes:
            top = shape.top if shape.top else 0
            left = shape.left if shape.left else 0
            shapes_with_pos.append((top, left, shape))

        shapes_with_pos.sort(key=lambda x: (x[0], x[1]))

        for _, _, shape in shapes_with_pos:
            try:
                # Handle tables
                if shape.has_table:
                    table = shape.table
                    table_text = extract_table_as_text(table)

                    if table_text.strip():
                        try:
                            hierarchical_text = convert_with_gpt(
                                table_text,
                                api_key,
                                model_name
                            )
                            lines = process_hierarchical_text(hierarchical_text)

                            for line in lines:
                                if not line.strip():
                                    continue
                                stripped = line.lstrip()
                                indent_level = (len(line) - len(stripped)) // 2
                                text_content = stripped.lstrip('- ').strip()

                                if text_content:
                                    para = doc.add_paragraph()
                                    para.paragraph_format.left_indent = indent_level * 914400 // 4
                                    para.add_run('• ' + text_content)

                        except Exception as e:
                            print(f"  Warning: Error converting table: {e}")
                            # Add raw table text as fallback
                            doc.add_paragraph(f"[Table conversion error: {e}]")
                            doc.add_paragraph(table_text)

                # Handle text frames
                elif shape.has_text_frame:
                    text_frame = shape.text_frame
                    for para in text_frame.paragraphs:
                        text = para.text.strip()
                        if text:
                            doc.add_paragraph(text)

                # Handle images
                elif shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    try:
                        image = shape.image
                        image_bytes = image.blob
                        image_stream = io.BytesIO(image_bytes)

                        # Calculate size (max width 6 inches)
                        width_inches = shape.width / 914400  # EMUs to inches
                        height_inches = shape.height / 914400
                        max_width = 6.0

                        if width_inches > max_width:
                            ratio = max_width / width_inches
                            width_inches = max_width
                            height_inches = height_inches * ratio

                        doc.add_picture(image_stream, width=DocxInches(width_inches))
                    except Exception as e:
                        print(f"  Warning: Could not add image: {e}")

                # Handle grouped shapes (may contain images)
                elif shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                    try:
                        for grouped_shape in shape.shapes:
                            if grouped_shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                                try:
                                    image = grouped_shape.image
                                    image_bytes = image.blob
                                    image_stream = io.BytesIO(image_bytes)
                                    doc.add_picture(image_stream, width=DocxInches(4.0))
                                except:
                                    pass
                            elif hasattr(grouped_shape, 'text_frame'):
                                for para in grouped_shape.text_frame.paragraphs:
                                    text = para.text.strip()
                                    if text:
                                        doc.add_paragraph(text)
                    except:
                        pass

            except Exception as e:
                print(f"  Warning: Error processing shape: {e}")

        # Add spacing between slides
        doc.add_paragraph()

    # Ensure output directory exists
    out_path.parent.mkdir(parents=True, exist_ok=True)

    # Save document
    doc.save(str(out_path))
    print(f"Output saved to: {out_path}")

    return str(out_path)


def main():
    parser = argparse.ArgumentParser(
        description='Convert PPTX to hierarchical DOCX'
    )
    parser.add_argument('input', help='Input PPTX file')
    parser.add_argument('output', nargs='?', help='Output DOCX file (optional)')
    parser.add_argument('--api-key', help='DeepBricks API key')
    parser.add_argument('--model', default='GPT-5.1',
                        help='GPT model via DeepBricks (default: GPT-5.1)')

    args = parser.parse_args()

    try:
        output = process_pptx(
            args.input,
            args.output,
            api_key=args.api_key,
            model_name=args.model
        )
        print(f"Success! Output: {output}")
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__':
    main()
