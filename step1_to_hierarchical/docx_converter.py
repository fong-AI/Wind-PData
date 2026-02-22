#!/usr/bin/env python3
"""
Convert DOCX tables to hierarchical text format, output as DOCX.

This script extracts tables from DOCX files, converts them to
hierarchical text format using GPT via DeepBricks API, and replaces
the tables in the document. Text and images are preserved.

Usage:
    python docx_table_to_hierarchical_docx.py input.docx output.docx
    python docx_table_to_hierarchical_docx.py input.docx  # Output to input_hierarchical.docx

Environment:
    DEEPBRICKS_API_KEY: Your DeepBricks API key (in .env file or environment)

Requirements:
    pip install openai python-docx python-dotenv
"""

import argparse
import os
import sys
from pathlib import Path
from typing import Optional
from copy import deepcopy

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
    from docx import Document
    from docx.table import Table
    from docx.shared import Pt, Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH
except ImportError:
    print("Error: python-docx not installed. Run: pip install python-docx")
    sys.exit(1)


EXTRACTION_PROMPT = """Convert this table to hierarchical bullet list.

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

EXAMPLE INPUT:
| No | Name | Description |
| 1 | Item A | This is a very long description that should stay on one line |
| 2 | Item B | Another description |

CORRECT OUTPUT:
- 1: Item A: This is a very long description that should stay on one line
- 2: Item B: Another description

WRONG OUTPUT (don't do this):
- 1: Item A: This is a very long
- description that should stay on one line

IMPORTANT:
- Every "- " line is a COMPLETE item
- Long text stays on ONE line
- Preserve all data, no duplicates

Convert now:"""


def extract_table_as_text(table: Table) -> str:
    """Extract table content as plain text for context."""
    rows = []
    for row in table.rows:
        cells = [cell.text.strip() for cell in row.cells]
        rows.append(" | ".join(cells))
    return "\n".join(rows)


FALLBACK_PROMPT = """Reformat this data as a bullet list. Each row becomes one "- " line.
Use ":" to separate fields. Keep original order. Output only the bullet list.

DATA:
"""


def convert_table_with_gpt(
    table_text: str,
    api_key: str,
    model_name: str = "GPT-5.1"
) -> str:
    """Convert a table to hierarchical text using GPT via DeepBricks API.
    Falls back to a simpler prompt if the main prompt fails.
    """
    client = OpenAI(
        api_key=api_key,
        base_url="https://api.deepbricks.ai/v1/",
    )

    # Try main prompt first, fallback to simpler prompt if it fails
    prompts = [
        f"{EXTRACTION_PROMPT}\n\nTABLE CONTENT:\n{table_text}\n",
        f"{FALLBACK_PROMPT}{table_text}\n",
    ]

    for i, prompt in enumerate(prompts):
        try:
            response = client.chat.completions.create(
                model=model_name,
                messages=[{"role": "user", "content": prompt}],
                temperature=0.1,
                max_tokens=8192,
            )
            result = response.choices[0].message.content
            if result:
                return result.strip()
        except Exception as e:
            if i == 0:
                print(f"  Main prompt failed ({e}), retrying with fallback prompt...")
            else:
                raise

    raise ValueError(f"All prompts failed via DeepBricks API")


def remove_duplicate_text(text: str) -> str:
    """
    Remove duplicate text patterns and fix formatting issues:
    - "Project Cost: Project Cost:" -> "Project Cost:"
    - "Total (hours): Total (hours):" -> "Total (hours):"
    - "::" -> ":"
    """
    import re

    # Pattern: find repeated phrases separated by ": "
    # Match: "phrase: phrase:" or "phrase: phrase"
    # Require at least 3 chars to prevent partial word matches like "ch: Ch"
    pattern = r'([^:]{3,}?):\s*\1:?'

    # Keep replacing until no more duplicates
    prev_text = None
    result = text
    while prev_text != result:
        prev_text = result
        result = re.sub(pattern, r'\1:', result, flags=re.IGNORECASE)

    # Also handle case where entire content is duplicated
    # e.g., "- Text: Text" where Text appears twice
    parts = result.split(': ')
    if len(parts) == 2:
        part1 = parts[0].lstrip('- ').strip()
        part2 = parts[1].rstrip(':').strip()
        if part1.lower() == part2.lower():
            # Keep just "- Text:"
            prefix = '- ' if result.strip().startswith('- ') else ''
            result = prefix + part1 + ':'

    # Fix double colons "::" -> ":"
    result = re.sub(r':{2,}', ':', result)

    # Fix ": :" -> ":"
    result = re.sub(r':\s+:', ':', result)

    # Ensure space after ":" when followed by non-space character
    # ":text" -> ": text" (but not "::")
    result = re.sub(r':([^\s:])', r': \1', result)

    # Remove trailing colon if followed by nothing meaningful
    result = re.sub(r':\s*$', '', result)

    return result


def remove_repeated_segments(text: str, separator: str = ' | ') -> str:
    """
    Remove repeated segments separated by a delimiter.
    e.g., "A | A | A | A" -> "A"
    """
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
    """Check if a line is essentially empty (just bullet markers and colons)."""
    import re
    # Remove bullet markers, colons, spaces, dashes
    cleaned = re.sub(r'^[\s\-•:]+$', '', text.strip())
    return len(cleaned) == 0


def merge_continuation_lines(text: str) -> list:
    """
    Simple merge: only merge lines that don't start with "- " into previous line.
    Lines starting with "- " are always treated as new items.
    Also removes duplicate text within each line.
    """
    lines = text.strip().split('\n')
    merged = []

    for line in lines:
        if not line.strip():
            continue

        stripped = line.lstrip()

        # Simple rule: if starts with "- ", it's a new item
        # Otherwise, merge with previous line
        if stripped.startswith('- ') or not merged:
            # Remove duplicates within the line
            cleaned_line = remove_duplicate_text(line)
            # Remove repeated segments like "A | A | A"
            cleaned_line = remove_repeated_segments(cleaned_line)
            # Skip empty bullets
            if is_empty_bullet(cleaned_line):
                continue
            merged.append(cleaned_line)
        else:
            # No "- " prefix = continuation, merge with previous
            if merged:
                merged[-1] = merged[-1].rstrip() + ' ' + stripped

    return merged


def extract_images_from_table(table: Table) -> list:
    """Extract all image elements from a table."""
    from docx.oxml.ns import qn

    images = []
    tbl = table._tbl

    # Find all drawing elements (images)
    for drawing in tbl.findall('.//' + qn('w:drawing')):
        images.append(drawing)

    # Find all picture elements
    for pict in tbl.findall('.//' + qn('w:pict')):
        images.append(pict)

    return images


def extract_images_per_row(table: Table) -> dict:
    """
    Extract images grouped by row index.
    Returns dict: {row_index: [deepcopy'd image elements]}
    """
    from docx.oxml.ns import qn
    from copy import deepcopy

    row_images = {}
    for row_idx, row in enumerate(table.rows):
        images = []
        for cell in row.cells:
            tc = cell._tc
            for drawing in tc.findall('.//' + qn('w:drawing')):
                images.append(deepcopy(drawing))
            for pict in tc.findall('.//' + qn('w:pict')):
                images.append(deepcopy(pict))
        if images:
            row_images[row_idx] = images

    return row_images


def _make_text_paragraph(text_content: str, indent_level: int = 0):
    """Create a paragraph element with bullet text."""
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

    p = OxmlElement('w:p')
    pPr = OxmlElement('w:pPr')
    ind = OxmlElement('w:ind')
    ind.set(qn('w:left'), str(indent_level * 360))
    pPr.append(ind)
    p.append(pPr)

    r = OxmlElement('w:r')
    t = OxmlElement('w:t')
    t.text = '• ' + text_content
    t.set(qn('xml:space'), 'preserve')
    r.append(t)
    p.append(r)
    return p


def _make_image_paragraph(img_element):
    """Create a centered paragraph containing an image."""
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

    p = OxmlElement('w:p')
    pPr = OxmlElement('w:pPr')
    jc = OxmlElement('w:jc')
    jc.set(qn('w:val'), 'center')
    pPr.append(jc)
    p.append(pPr)
    r = OxmlElement('w:r')
    r.append(img_element)
    p.append(r)
    return p


def replace_table_with_text(doc: Document, table: Table, hierarchical_text: str):
    """
    Replace a table with hierarchical text paragraphs.
    Preserves images from the table by inserting them after their corresponding row's text.
    """
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

    tbl = table._tbl
    parent = tbl.getparent()

    # Extract images per row BEFORE removing table
    row_images = extract_images_per_row(table)
    num_data_rows = len(table.rows) - 1  # exclude header row

    # Merge continuation lines
    lines = merge_continuation_lines(hierarchical_text)

    # Group lines by top-level bullet: each top-level "- " starts a new group
    # Groups map sequentially to data rows (row 1, 2, 3, ...)
    groups = []  # list of list of (line_text, indent_level)
    for line in lines:
        if not line.strip():
            continue
        stripped = line.lstrip()
        indent_level = (len(line) - len(stripped)) // 2
        text_content = stripped.lstrip('- ').strip()
        if not text_content:
            continue

        if indent_level == 0:
            # New top-level bullet = new group
            groups.append([(text_content, indent_level)])
        else:
            # Sub-item belongs to current group
            if groups:
                groups[-1].append((text_content, indent_level))
            else:
                groups.append([(text_content, indent_level)])

    # Build elements: for each group, add text paragraphs then row's images
    new_elements = []
    rows_with_images_added = set()

    # Header row images (row 0)
    for img in row_images.get(0, []):
        new_elements.append(_make_image_paragraph(img))
    rows_with_images_added.add(0)

    for group_idx, group_lines in enumerate(groups):
        # This group corresponds to data row (group_idx + 1)
        data_row = group_idx + 1

        # Add text paragraphs for this group
        for text_content, indent_level in group_lines:
            new_elements.append(_make_text_paragraph(text_content, indent_level))

        # Add images for this data row right after its text
        for img in row_images.get(data_row, []):
            new_elements.append(_make_image_paragraph(img))
        rows_with_images_added.add(data_row)

    # Fallback: add any remaining images from rows not mapped to any group
    for row_idx in sorted(row_images.keys()):
        if row_idx not in rows_with_images_added:
            for img in row_images[row_idx]:
                new_elements.append(_make_image_paragraph(img))

    # Insert elements in FORWARD order using addnext from previous element
    if new_elements:
        first_elem = new_elements[0]
        tbl.addprevious(first_elem)

        prev_elem = first_elem
        for elem in new_elements[1:]:
            prev_elem.addnext(elem)
            prev_elem = elem

    # Remove the table
    parent.remove(tbl)


def process_docx(
    docx_path: str,
    output_path: Optional[str] = None,
    api_key: Optional[str] = None,
    model_name: str = "GPT-5.1"
) -> str:
    """
    Process DOCX: convert tables to hierarchical text, keep as DOCX.

    Args:
        docx_path: Path to input DOCX
        output_path: Path to output DOCX (optional)
        api_key: DeepBricks API key (or set DEEPBRICKS_API_KEY env var)
        model_name: GPT model to use via DeepBricks

    Returns:
        Path to output file
    """
    docx_path = Path(docx_path)

    if not docx_path.exists():
        raise FileNotFoundError(f"DOCX not found: {docx_path}")

    # Get API key
    api_key = api_key or os.environ.get('DEEPBRICKS_API_KEY')
    if not api_key:
        raise ValueError("DEEPBRICKS_API_KEY not set. Add it to .env file or set environment variable.")

    # Load document
    print(f"Loading: {docx_path.name}")
    doc = Document(str(docx_path))

    # Get all tables (need to process in reverse to maintain indices)
    tables = list(doc.tables)
    print(f"Found {len(tables)} tables")

    if not tables:
        print("No tables found in document!")
        # Just save a copy
        if output_path:
            out_path = Path(output_path)
        else:
            out_path = docx_path.with_stem(docx_path.stem + '_hierarchical')
        doc.save(str(out_path))
        return str(out_path)

    # Process tables in reverse order to maintain correct positions
    for idx in range(len(tables) - 1, -1, -1):
        table = tables[idx]
        table_text = extract_table_as_text(table)

        if not table_text.strip():
            print(f"Skipping empty table {idx + 1}")
            continue

        print(f"Processing table {len(tables) - idx}/{len(tables)} (Table #{idx + 1})...")

        try:
            # Convert with GPT via DeepBricks
            hierarchical_text = convert_table_with_gpt(
                table_text,
                api_key,
                model_name
            )

            # Replace table with text
            replace_table_with_text(doc, table, hierarchical_text)

        except Exception as e:
            print(f"  Warning: Error processing table {idx + 1}: {e}")
            # Keep original table on error

    # Determine output path
    if output_path:
        out_path = Path(output_path)
    else:
        out_path = docx_path.with_stem(docx_path.stem + '_hierarchical')

    # Ensure output directory exists
    out_path.parent.mkdir(parents=True, exist_ok=True)

    # Save document
    doc.save(str(out_path))
    print(f"Output saved to: {out_path}")

    return str(out_path)


def main():
    parser = argparse.ArgumentParser(
        description='Convert DOCX tables to hierarchical text, output as DOCX'
    )
    parser.add_argument('input', help='Input DOCX file')
    parser.add_argument('output', nargs='?', help='Output DOCX file (optional)')
    parser.add_argument('--api-key', help='DeepBricks API key (or set DEEPBRICKS_API_KEY env)')
    parser.add_argument('--model', default='GPT-5.1',
                        help='GPT model via DeepBricks (default: GPT-5.1)')

    args = parser.parse_args()

    try:
        output = process_docx(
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
