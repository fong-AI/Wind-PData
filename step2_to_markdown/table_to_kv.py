#!/usr/bin/env python3
"""
Extract tables from docx/pptx files and convert to key-value flat format.

Uses python-docx and python-pptx to extract tables natively (not regex),
then applies the same key-value conversion logic as xlsx_to_md_v3:
  - Merged cell handling
  - LLM header inference for unnamed columns
  - Outlier detection
  - Comment stripping

For PDF: updates the Gemini prompt to output key-value flat instead of markdown tables.
"""

import os
import re
import json
from pathlib import Path

# Reuse utilities from xlsx_to_md_v3
from step2_to_markdown.xlsx_to_md_v3 import (
    _format_cell_value,
    _infer_headers_with_llm,
)


# ---------------------------------------------------------------------------
# DOCX: extract tables with python-docx, replace in markdown output
# ---------------------------------------------------------------------------

def _docx_table_to_rows(table) -> list:
    """Extract rows from a python-docx table, handling merged cells."""
    rows = []
    for row in table.rows:
        cells = []
        for cell in row.cells:
            text = cell.text.strip().replace('\r\n', '\n').replace('\r', '\n')
            cells.append(text)
        rows.append(cells)
    return rows


def _rows_to_kv_flat(rows: list, context_label: str = "") -> str:
    """Convert raw table rows (list of list of str) to key-value flat format.

    First row is treated as headers. Empty headers get ColN names.
    Uses LLM to infer unnamed headers if possible.
    """
    if not rows or len(rows) < 2:
        return ""

    # Deduplicate adjacent cells (python-docx repeats merged cells)
    cleaned_rows = []
    for row in rows:
        cleaned = []
        prev = None
        for cell in row:
            if cell == prev:
                cleaned.append("")  # merged cell duplicate → empty
            else:
                cleaned.append(cell)
            prev = cell
        cleaned_rows.append(cleaned)

    header_row = cleaned_rows[0]
    data_rows = cleaned_rows[1:]

    if not data_rows:
        return ""

    # Name headers
    headers = []
    for idx, h in enumerate(header_row):
        h = h.strip()
        if h:
            headers.append(h)
        else:
            headers.append(f"Col{idx+1}")

    # Try LLM inference for unnamed columns
    unnamed_count = sum(1 for h in headers if h.startswith("Col"))
    if unnamed_count > 0:
        sample = [r for r in data_rows[:5] if any(c.strip() for c in r)]
        if sample:
            headers = _infer_headers_with_llm(headers, sample)

    # Find active columns (have data somewhere)
    num_cols = len(headers)
    active_cols = set()
    for row in data_rows:
        for j in range(min(len(row), num_cols)):
            if row[j].strip():
                active_cols.add(j)
    for j, h in enumerate(headers):
        if h.strip() and not h.startswith("Col"):
            active_cols.add(j)
    active_cols = sorted(active_cols)

    if not active_cols:
        return ""

    # Build records
    parts = []
    record_num = 0
    for row in data_rows:
        kv_pairs = []
        for j in active_cols:
            header = headers[j] if j < len(headers) else f"Col{j+1}"
            value = row[j].strip() if j < len(row) else ""
            if not value:
                continue
            # Skip separator artifacts
            if re.match(r'^[\-–—:=\s]+$', value):
                continue
            # Multi-line indent
            if '\n' in value:
                value = value.replace('\n', '\n  ')
            kv_pairs.append(f"- {header}: {value}")

        if kv_pairs:
            # Skip records with only 1 kv pair that is just a sequential number
            if len(kv_pairs) == 1:
                val = kv_pairs[0].split(': ', 1)[-1].strip()
                if re.match(r'^\d+\.?\d*$', val):
                    continue
            record_num += 1
            parts.append(f"**Record {record_num}**\n" + '\n'.join(kv_pairs))

    return '\n\n'.join(parts)


def extract_docx_tables_as_kv(docx_path: str) -> list:
    """Extract all tables from a DOCX file and convert to key-value flat format.

    Returns list of (table_index, kv_text) tuples.
    """
    from docx import Document
    doc = Document(docx_path)

    results = []
    for idx, table in enumerate(doc.tables):
        rows = _docx_table_to_rows(table)
        kv = _rows_to_kv_flat(rows, context_label=f"Table {idx+1}")
        if kv:
            results.append((idx, kv))

    return results


def replace_docx_tables_in_markdown(md_text: str, docx_path: str) -> str:
    """Replace markdown tables in Docling output with key-value flat format.

    Strategy:
    1. Extract tables from original DOCX using python-docx
    2. Find markdown tables in the Docling output
    3. Replace each markdown table with corresponding key-value flat version
    """
    # Extract tables from DOCX
    kv_tables = extract_docx_tables_as_kv(docx_path)
    if not kv_tables:
        # No tables in DOCX, also clean any leftover markdown tables
        return _fallback_replace_markdown_tables(md_text)

    # Find markdown table blocks in the text
    lines = md_text.split('\n')
    md_table_blocks = []  # [(start_line, end_line)]
    i = 0
    while i < len(lines):
        if re.match(r'^\s*\|', lines[i]):
            start = i
            while i < len(lines) and re.match(r'^\s*\|', lines[i]):
                i += 1
            md_table_blocks.append((start, i))
        else:
            i += 1

    if not md_table_blocks:
        # No markdown tables found but DOCX has tables
        # Docling may have converted them to other formats — append KV tables at the end
        extra = []
        for idx, kv in kv_tables:
            extra.append(f"\n{kv}\n")
        return md_text + '\n'.join(extra)

    # Replace markdown table blocks with KV tables (match by order)
    result_lines = []
    block_idx = 0
    kv_idx = 0
    i = 0

    while i < len(lines):
        if block_idx < len(md_table_blocks) and i == md_table_blocks[block_idx][0]:
            # Replace this markdown table block
            if kv_idx < len(kv_tables):
                _, kv = kv_tables[kv_idx]
                result_lines.append(kv)
                kv_idx += 1
            # else: more md tables than docx tables — skip (remove broken table)
            i = md_table_blocks[block_idx][1]
            block_idx += 1
        else:
            result_lines.append(lines[i])
            i += 1

    # If there are remaining KV tables not matched, append them
    while kv_idx < len(kv_tables):
        _, kv = kv_tables[kv_idx]
        result_lines.append("")
        result_lines.append(kv)
        kv_idx += 1

    return '\n'.join(result_lines)


def _fallback_replace_markdown_tables(md_text: str) -> str:
    """Fallback: convert any remaining markdown tables using regex parsing."""
    lines = md_text.split('\n')
    result = []
    i = 0

    while i < len(lines):
        if re.match(r'^\s*\|', lines[i]):
            table_lines = []
            while i < len(lines) and re.match(r'^\s*\|', lines[i]):
                table_lines.append(lines[i])
                i += 1
            kv = _convert_md_table_block(table_lines)
            result.append(kv)
        else:
            result.append(lines[i])
            i += 1

    return '\n'.join(result)


def _convert_md_table_block(table_lines: list) -> str:
    """Convert a markdown table block to key-value flat (regex fallback)."""
    rows = []
    for line in table_lines:
        stripped = line.strip()
        if re.match(r'^\|[\s\-:]+\|$', stripped):
            continue
        cells = [c.strip() for c in stripped.split('|')]
        if cells and cells[0] == '':
            cells = cells[1:]
        if cells and cells[-1] == '':
            cells = cells[:-1]
        if cells:
            rows.append(cells)

    if len(rows) < 2:
        return '\n'.join(table_lines)

    return _rows_to_kv_flat(rows)


# ---------------------------------------------------------------------------
# PPTX: extract tables with python-pptx
# ---------------------------------------------------------------------------

def extract_pptx_tables_as_kv(pptx_path: str) -> list:
    """Extract all tables from a PPTX file and convert to key-value flat format.

    Returns list of (slide_num, shape_top, kv_text) for integration into slide output.
    """
    from pptx import Presentation
    prs = Presentation(pptx_path)

    results = []
    for slide_num, slide in enumerate(prs.slides, 1):
        for shape in slide.shapes:
            if shape.has_table:
                table = shape.table
                rows = []
                for row in table.rows:
                    cells = [cell.text.strip().replace('\n', ' ') for cell in row.cells]
                    rows.append(cells)
                kv = _rows_to_kv_flat(rows)
                if kv:
                    top = shape.top or 0
                    results.append((slide_num, top, kv))

    return results


# ---------------------------------------------------------------------------
# Convenience: post-process markdown file in-place
# ---------------------------------------------------------------------------

def post_process_md_with_docx(md_file_path: str, original_docx_path: str):
    """Post-process a markdown file by replacing tables with key-value flat format.

    Uses the original DOCX to extract tables natively.
    """
    p = Path(md_file_path)
    if not p.exists():
        return

    text = p.read_text(encoding='utf-8')
    converted = replace_docx_tables_in_markdown(text, original_docx_path)
    if converted != text:
        p.write_text(converted, encoding='utf-8')
        print(f"  Post-processed tables → key-value flat: {p.name}")


def replace_pptx_tables_in_markdown(md_text: str, pptx_path: str) -> str:
    """Replace markdown tables in PPTX output with key-value flat format.

    Strategy:
    1. Extract tables from original PPTX using python-pptx
    2. Find markdown tables in the output
    3. Replace each markdown table with corresponding key-value flat version
    """
    kv_tables = extract_pptx_tables_as_kv(pptx_path)
    if not kv_tables:
        # No tables in PPTX, also clean any leftover markdown tables
        return _fallback_replace_markdown_tables(md_text)

    # Find markdown table blocks in the text
    lines = md_text.split('\n')
    md_table_blocks = []  # [(start_line, end_line)]
    i = 0
    while i < len(lines):
        if re.match(r'^\s*\|', lines[i]):
            start = i
            while i < len(lines) and re.match(r'^\s*\|', lines[i]):
                i += 1
            md_table_blocks.append((start, i))
        else:
            i += 1

    if not md_table_blocks:
        return md_text

    # Replace markdown table blocks with KV tables (match by order)
    result_lines = []
    block_idx = 0
    kv_idx = 0
    i = 0

    while i < len(lines):
        if block_idx < len(md_table_blocks) and i == md_table_blocks[block_idx][0]:
            if kv_idx < len(kv_tables):
                _, _, kv = kv_tables[kv_idx]
                result_lines.append(kv)
                kv_idx += 1
            i = md_table_blocks[block_idx][1]
            block_idx += 1
        else:
            result_lines.append(lines[i])
            i += 1

    # Append remaining KV tables not matched
    while kv_idx < len(kv_tables):
        _, _, kv = kv_tables[kv_idx]
        result_lines.append("")
        result_lines.append(kv)
        kv_idx += 1

    return '\n'.join(result_lines)


def post_process_md_with_pptx(md_file_path: str, original_pptx_path: str):
    """Post-process a PPTX markdown by replacing tables with key-value flat format.

    Uses the original PPTX to extract tables natively via python-pptx,
    falling back to regex-based conversion if native extraction fails.
    """
    p = Path(md_file_path)
    if not p.exists():
        return

    text = p.read_text(encoding='utf-8')

    # Check if there are markdown tables
    if '| ' not in text:
        return

    try:
        converted = replace_pptx_tables_in_markdown(text, original_pptx_path)
    except Exception as e:
        print(f"  Warning: Native PPTX table extraction failed ({e}), using regex fallback")
        converted = _fallback_replace_markdown_tables(text)

    if converted != text:
        p.write_text(converted, encoding='utf-8')
        print(f"  Post-processed tables → key-value flat: {p.name}")
