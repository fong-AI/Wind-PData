#!/usr/bin/env python3
"""
Convert XLSX files to hierarchical DOCX format.

This script reads Excel files, converts the table data to hierarchical
text format using GPT via DeepBricks API, and saves as DOCX.

Usage:
    python xlsx_to_hierarchical_docx.py input.xlsx output.docx
    python xlsx_to_hierarchical_docx.py input.xlsx  # Output to input.docx

Environment:
    DEEPBRICKS_API_KEY: Your DeepBricks API key (in .env file or environment)

Requirements:
    pip install openai python-docx python-dotenv openpyxl
"""

import argparse
import os
import sys
import re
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
    from openpyxl import load_workbook
    from openpyxl.drawing.image import Image as XlImage
except ImportError:
    print("Error: openpyxl not installed. Run: pip install openpyxl")
    sys.exit(1)

try:
    from docx import Document
    from docx.shared import Inches as DocxInches
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    print("Error: python-docx not installed. Run: pip install python-docx")
    sys.exit(1)


EXTRACTION_PROMPT = """Convert this table/spreadsheet data to hierarchical bullet list.

CRITICAL RULES:
1. KEEP ORIGINAL ROW ORDER - top to bottom
2. ONE ITEM PER LINE - never split a single cell's content across multiple lines
3. Each line MUST start with "- " prefix
4. NO markdown tables, NO ## headers

FORMAT RULES:
- Each row = one or more "- " lines
- Use ":" to separate field name from value
- Use 2-space indentation for sub-items
- NEVER break long text into multiple lines - keep on single line
- If first row looks like headers, use them as field names

EXAMPLE INPUT:
No | Name | Description
1 | Item A | This is a description
2 | Item B | Another description

CORRECT OUTPUT:
- No: 1: Name: Item A: Description: This is a description
- No: 2: Name: Item B: Description: Another description

IMPORTANT:
- Every "- " line is a COMPLETE item
- Long text stays on ONE line
- Preserve all data, no duplicates

Convert now:"""


def extract_sheet_images(sheet) -> list:
    """
    Extract images from a sheet, sorted by position (top-to-bottom, left-to-right).

    Returns list of dicts: [{"row": int, "col": int, "image": Image object}, ...]
    Images are sorted by their anchor position to preserve visual order.
    """
    images = []
    if not hasattr(sheet, '_images'):
        return images

    for img in sheet._images:
        try:
            # Get anchor position
            anchor = img.anchor
            if hasattr(anchor, '_from'):
                # TwoCellAnchor or OneCellAnchor
                row = anchor._from.row
                col = anchor._from.col
            elif hasattr(anchor, 'pos'):
                # AbsoluteAnchor - approximate row/col from position
                row = 0
                col = 0
            else:
                row = 0
                col = 0

            images.append({
                "row": row,
                "col": col,
                "image": img,
            })
        except Exception as e:
            print(f"  Warning: Could not get image position: {e}")
            images.append({"row": 0, "col": 0, "image": img})

    # Sort by row first, then column (top-to-bottom, left-to-right)
    images.sort(key=lambda x: (x["row"], x["col"]))
    return images


def extract_sheet_as_text(sheet) -> str:
    """Extract sheet content as plain text, filtering empty cells."""
    rows = []
    for row in sheet.iter_rows(values_only=True):
        # Filter out completely empty rows
        if any(cell is not None and str(cell).strip() for cell in row):
            # Only include non-empty cells to avoid ` |  |  | ` patterns
            cells = []
            for cell in row:
                if cell is not None:
                    cell_text = str(cell).strip()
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


def clean_multiple_colons(text: str) -> str:
    """Remove multiple colons with spaces between them (from empty cells)."""
    # Pattern: `: : : :` or `:  :  :` -> single `:` or remove
    result = text

    # Replace multiple `: ` sequences (e.g., `: : : :` -> `:`)
    result = re.sub(r'(:\s*){2,}', ': ', result)

    # Remove leading `: ` after bullet
    result = re.sub(r'^(\s*-\s*):\s*', r'\1', result)

    # Remove trailing `: `
    result = re.sub(r':\s*$', '', result)

    return result


def remove_repeated_header(text: str) -> str:
    """Remove repeated header text at the start of lines (from merged cells)."""
    # Pattern: Detect if line starts with the same phrase repeated
    # e.g., "GIAI ĐOẠN 1: PHẠM VI CÔNG VIỆC CHÍNH: GIAI ĐOẠN 1: ..."

    result = text

    # Extract the bullet prefix if present
    prefix_match = re.match(r'^(\s*-\s*)', result)
    prefix = prefix_match.group(1) if prefix_match else ''
    content = result[len(prefix):] if prefix else result

    # Split by `: ` and check for repeated first segment
    parts = content.split(': ')
    if len(parts) >= 2:
        first_part = parts[0].strip()
        # Check if first_part appears again later in the line
        if first_part and len(first_part) > 5:  # Only for substantial headers
            # Count occurrences
            count = sum(1 for p in parts if p.strip() == first_part)
            if count > 1:
                # Remove duplicates, keep only first occurrence
                seen_first = False
                new_parts = []
                for p in parts:
                    if p.strip() == first_part:
                        if not seen_first:
                            new_parts.append(p)
                            seen_first = True
                        # Skip duplicate
                    else:
                        new_parts.append(p)
                result = prefix + ': '.join(new_parts)

    return result


def remove_duplicate_text(text: str) -> str:
    """Remove duplicate text patterns and fix formatting issues."""
    # First clean multiple colons from empty cells
    result = clean_multiple_colons(text)

    # Remove repeated headers from merged cells
    result = remove_repeated_header(result)

    # Pattern: find repeated phrases separated by ": "
    # Require at least 3 chars to prevent partial word matches
    pattern = r'([^:]{3,}?):\s*\1:?'

    # Keep replacing until no more duplicates
    prev_text = None
    while prev_text != result:
        prev_text = result
        result = re.sub(pattern, r'\1:', result, flags=re.IGNORECASE)

    # Handle case where entire content is duplicated
    parts = result.split(': ')
    if len(parts) == 2:
        part1 = parts[0].lstrip('- ').strip()
        part2 = parts[1].rstrip(':').strip()
        if part1.lower() == part2.lower():
            prefix = '- ' if result.strip().startswith('- ') else ''
            result = prefix + part1 + ':'

    # Fix double colons
    result = re.sub(r':{2,}', ':', result)
    result = re.sub(r':\s+:', ':', result)

    # Ensure space after ":"
    result = re.sub(r':([^\s:])', r': \1', result)

    # Remove trailing colon
    result = re.sub(r':\s*$', '', result)

    return result


def remove_repeated_segments(text: str, separator: str = ' | ') -> str:
    """Remove repeated segments separated by a delimiter."""
    if separator not in text:
        return text

    parts = text.split(separator)
    seen = []
    for part in parts:
        part = part.strip()
        if part and part not in seen:
            seen.append(part)

    return separator.join(seen) if len(seen) > 1 else (seen[0] if seen else text)


def is_empty_bullet(text: str) -> bool:
    """Check if a line is essentially empty or just colons/bullets."""
    # Remove bullet markers, colons, and whitespace
    cleaned = re.sub(r'^[\s\-•:]+$', '', text.strip())
    if len(cleaned) == 0:
        return True

    # Also check if it's just colons and spaces after removing bullet
    content = text.lstrip().lstrip('-').lstrip('•').strip()
    if re.match(r'^[\s:]+$', content):
        return True

    return False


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
            cleaned_line = remove_repeated_segments(cleaned_line)
            if is_empty_bullet(cleaned_line):
                continue
            merged.append(cleaned_line)
        else:
            if merged:
                merged[-1] = merged[-1].rstrip() + ' ' + stripped

    return merged


def create_docx_from_hierarchical(lines: list, output_path: str, sheet_name: str = None):
    """Create a DOCX file from hierarchical text lines."""
    doc = Document()

    # Add sheet name as title if provided
    if sheet_name:
        doc.add_heading(sheet_name, level=1)

    for line in lines:
        if not line.strip():
            continue

        # Count leading spaces for indentation level
        stripped = line.lstrip()
        indent_level = (len(line) - len(stripped)) // 2

        # Clean up the text
        text_content = stripped.lstrip('- ').strip()
        if not text_content:
            continue

        # Add paragraph with bullet
        para = doc.add_paragraph()
        para.paragraph_format.left_indent = indent_level * 360 * 914  # Convert to EMUs

        # Add bullet point
        run = para.add_run('• ' + text_content)

    doc.save(output_path)


def process_xlsx(
    xlsx_path: str,
    output_path: Optional[str] = None,
    api_key: Optional[str] = None,
    model_name: str = "GPT-5.1"
) -> str:
    """
    Process XLSX: convert to hierarchical DOCX.

    Args:
        xlsx_path: Path to input XLSX
        output_path: Path to output DOCX (optional)
        api_key: DeepBricks API key
        model_name: GPT model to use via DeepBricks

    Returns:
        Path to output file
    """
    xlsx_path = Path(xlsx_path)

    if not xlsx_path.exists():
        raise FileNotFoundError(f"XLSX not found: {xlsx_path}")

    # Get API key
    api_key = api_key or os.environ.get('DEEPBRICKS_API_KEY')
    if not api_key:
        raise ValueError("DEEPBRICKS_API_KEY not set.")

    # Determine output path
    if output_path:
        out_path = Path(output_path)
    else:
        out_path = xlsx_path.with_suffix('.docx')

    # Load workbook
    print(f"Loading: {xlsx_path.name}")
    wb = load_workbook(str(xlsx_path), data_only=True)

    print(f"Found {len(wb.sheetnames)} sheets: {wb.sheetnames}")

    # Create output document
    doc = Document()

    # Process each sheet
    for sheet_idx, sheet_name in enumerate(wb.sheetnames):
        sheet = wb[sheet_name]
        sheet_text = extract_sheet_as_text(sheet)

        # Extract images from sheet (sorted by position)
        sheet_images = extract_sheet_images(sheet)
        if sheet_images:
            print(f"  Found {len(sheet_images)} images in sheet {sheet_name}")

        if not sheet_text.strip() and not sheet_images:
            print(f"Skipping empty sheet: {sheet_name}")
            continue

        print(f"Processing sheet {sheet_idx + 1}/{len(wb.sheetnames)}: {sheet_name}...")

        # Add sheet title
        if len(wb.sheetnames) > 1:
            doc.add_heading(sheet_name, level=1)

        # Process text content
        if sheet_text.strip():
            try:
                # Convert with GPT via DeepBricks
                hierarchical_text = convert_with_gpt(
                    sheet_text,
                    api_key,
                    model_name
                )

                # Process the text
                lines = process_hierarchical_text(hierarchical_text)

                # Map images to data rows: images at row N go after the Nth data line
                # Build a mapping: data_row_index → list of images
                row_to_images = {}
                for img_info in sheet_images:
                    img_row = img_info["row"]
                    row_to_images.setdefault(img_row, []).append(img_info)

                # Add content with images interleaved
                data_row_idx = 0
                for line in lines:
                    if not line.strip():
                        continue

                    stripped = line.lstrip()
                    indent_level = (len(line) - len(stripped)) // 2
                    text_content = stripped.lstrip('- ').strip()

                    if not text_content:
                        continue

                    para = doc.add_paragraph()
                    para.paragraph_format.left_indent = indent_level * 914400 // 4
                    para.add_run('• ' + text_content)

                    # Insert images that belong to this row
                    if data_row_idx in row_to_images:
                        for img_info in row_to_images[data_row_idx]:
                            try:
                                img_obj = img_info["image"]
                                img_data = img_obj._data()
                                import io
                                img_stream = io.BytesIO(img_data)
                                doc.add_picture(img_stream, width=DocxInches(5.0))
                            except Exception as e:
                                print(f"    Warning: Could not add image at row {data_row_idx}: {e}")

                    data_row_idx += 1

                # Add any remaining images that weren't matched to rows
                added_rows = set(row_to_images.keys())
                remaining_images = [
                    img_info for img_info in sheet_images
                    if img_info["row"] not in added_rows or img_info["row"] >= data_row_idx
                ]
                for img_info in remaining_images:
                    if img_info["row"] >= data_row_idx:
                        try:
                            img_obj = img_info["image"]
                            img_data = img_obj._data()
                            import io
                            img_stream = io.BytesIO(img_data)
                            doc.add_picture(img_stream, width=DocxInches(5.0))
                        except Exception as e:
                            print(f"    Warning: Could not add trailing image: {e}")

            except Exception as e:
                print(f"  Warning: Error processing sheet {sheet_name}: {e}")
                doc.add_paragraph(f"[Error processing text: {str(e)}]")
                # Still add images even if text processing failed
                for img_info in sheet_images:
                    try:
                        img_obj = img_info["image"]
                        img_data = img_obj._data()
                        import io
                        img_stream = io.BytesIO(img_data)
                        doc.add_picture(img_stream, width=DocxInches(5.0))
                    except Exception as e2:
                        print(f"    Warning: Could not add image: {e2}")
        else:
            # No text, just images
            for img_info in sheet_images:
                try:
                    img_obj = img_info["image"]
                    img_data = img_obj._data()
                    import io
                    img_stream = io.BytesIO(img_data)
                    doc.add_picture(img_stream, width=DocxInches(5.0))
                except Exception as e:
                    print(f"    Warning: Could not add image: {e}")

    # Ensure output directory exists
    out_path.parent.mkdir(parents=True, exist_ok=True)

    # Save document
    doc.save(str(out_path))
    print(f"Output saved to: {out_path}")

    return str(out_path)


def main():
    parser = argparse.ArgumentParser(
        description='Convert XLSX to hierarchical DOCX'
    )
    parser.add_argument('input', help='Input XLSX file')
    parser.add_argument('output', nargs='?', help='Output DOCX file (optional)')
    parser.add_argument('--api-key', help='DeepBricks API key')
    parser.add_argument('--model', default='GPT-5.1',
                        help='GPT model via DeepBricks (default: GPT-5.1)')

    args = parser.parse_args()

    try:
        output = process_xlsx(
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
