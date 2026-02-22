#!/usr/bin/env python3
"""
Convert XLSX files directly to Markdown tables (v2).

Handles:
- Merged cells (fill-down for vertical merges, section headers for full-row merges)
- Images extraction with HTTPS URLs
- Optional LLM cleanup for complex sheets

Usage:
    from step2_to_markdown.xlsx_to_md_v2 import convert_xlsx_to_markdown_v2
    convert_xlsx_to_markdown_v2("input.xlsx", "output_folder/")
"""

import os
import re
import io
import json
from pathlib import Path
from typing import Optional

from dotenv import load_dotenv
from datetime import datetime as dt

from openpyxl import load_workbook
from openpyxl.utils import range_boundaries

SCRIPT_DIR = Path(__file__).parent
load_dotenv(SCRIPT_DIR / ".env")
load_dotenv(SCRIPT_DIR.parent / ".env")

# Image hosting config
LOCAL_SERVER_URL = os.getenv("LOCAL_SERVER_URL", "https://knowledgehub.izysync.com")
LOCAL_IMAGE_PATH = os.getenv("LOCAL_IMAGE_PATH", "images")

# LLM config
USE_LLM_CLEANUP = os.getenv("USE_LLM_CLEANUP_XLSX", "true").lower() == "true"
# LLM model config moved to step2_to_markdown/__init__.py (DeepBricks GPT)


def normalize_folder_name(name: str) -> str:
    result = name.replace(" ", "-")
    result = re.sub(r'-+', '-', result)
    return result.strip('-')


def get_image_base_url(xlsx_path: Path, input_folder: Path) -> str:
    """Build base URL for images."""
    try:
        rel = xlsx_path.relative_to(input_folder)
        parts = list(rel.parent.parts) + [normalize_folder_name(xlsx_path.stem)]
        folder = "/".join(normalize_folder_name(p) for p in parts)
    except ValueError:
        folder = normalize_folder_name(xlsx_path.stem)
    return f"{LOCAL_SERVER_URL.rstrip('/')}/{LOCAL_IMAGE_PATH}/{folder}"


def extract_and_save_images(xlsx_path: Path, output_folder: Path, input_folder: Path):
    """Extract images from XLSX, save to disk, return list of (sheet_name, row, url)."""
    wb = load_workbook(str(xlsx_path), data_only=True)
    base_url = get_image_base_url(xlsx_path, input_folder)

    try:
        rel = xlsx_path.relative_to(input_folder)
        img_dir = output_folder.parent / "images" / normalize_folder_name(
            str(rel.parent)) / normalize_folder_name(xlsx_path.stem)
    except ValueError:
        img_dir = output_folder.parent / "images" / normalize_folder_name(xlsx_path.stem)

    img_dir.mkdir(parents=True, exist_ok=True)

    images = []  # (sheet_name, row, url)
    img_counter = 0

    for sheet in wb.worksheets:
        if not hasattr(sheet, '_images') or not sheet._images:
            continue
        for img in sheet._images:
            try:
                img_counter += 1
                anchor = img.anchor
                row = 0
                if hasattr(anchor, '_from'):
                    row = anchor._from.row

                img_data = img._data()
                filename = f"{normalize_folder_name(xlsx_path.stem)}_{img_counter}.png"
                (img_dir / filename).write_bytes(img_data)

                url = f"{base_url}/{filename}"
                images.append((sheet.title, row, url))
                print(f"  [IMG {img_counter}] Sheet: {sheet.title}, row: {row} -> {url}")
            except Exception as e:
                print(f"  Warning: Could not extract image: {e}")

    wb.close()
    return images


def _get_data_max_column(sheet, sample_rows=50) -> int:
    """Find the rightmost column that actually contains data.

    sheet.max_column often returns 26 (Excel default) even when data only spans 7 cols.
    """
    max_col = 0
    for row in sheet.iter_rows(min_row=1, max_row=min(sample_rows, sheet.max_row)):
        for cell in row:
            if cell.value is not None:
                max_col = max(max_col, cell.column)
    return max_col or sheet.max_column


def _parse_string_date(s: str) -> str | None:
    """Try to parse a string that looks like a date and normalize to YYYY-MM-DD.
    Returns normalized date string or None if not a date."""
    s = s.strip()
    if not s:
        return None

    # Common date patterns in Vietnamese Excel files
    import re as _re
    date_patterns = [
        # DD/MM/YYYY or DD-MM-YYYY
        (r'^(\d{1,2})[/\-](\d{1,2})[/\-](\d{4})$',
         lambda m: f"{m.group(3)}-{int(m.group(2)):02d}-{int(m.group(1)):02d}"),
        # YYYY/MM/DD or YYYY-MM-DD (already ISO-ish)
        (r'^(\d{4})[/\-](\d{1,2})[/\-](\d{1,2})$',
         lambda m: f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"),
        # YYYY-MM-DD HH:MM:SS (strip time)
        (r'^(\d{4})[/\-](\d{1,2})[/\-](\d{1,2})\s+\d{1,2}:\d{2}(:\d{2})?$',
         lambda m: f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"),
        # DD/MM/YYYY HH:MM:SS (strip time)
        (r'^(\d{1,2})[/\-](\d{1,2})[/\-](\d{4})\s+\d{1,2}:\d{2}(:\d{2})?$',
         lambda m: f"{m.group(3)}-{int(m.group(2)):02d}-{int(m.group(1)):02d}"),
    ]

    for pattern, formatter in date_patterns:
        match = _re.match(pattern, s)
        if match:
            try:
                result = formatter(match)
                # Validate the date components are reasonable
                parts = result.split('-')
                y, m, d = int(parts[0]), int(parts[1]), int(parts[2])
                if 1900 <= y <= 2100 and 1 <= m <= 12 and 1 <= d <= 31:
                    return result
            except (ValueError, IndexError):
                pass
    return None


def _strip_comment_patterns(s: str) -> str:
    """Remove embedded comment/annotation patterns from cell text."""
    s = re.sub(r'={3,}\s*\n?ID#\w+.*', '', s, flags=re.DOTALL)
    s = re.sub(r'\[Comment:.*?\]', '', s, flags=re.DOTALL | re.IGNORECASE)
    s = re.sub(r'\(Comment:.*?\)', '', s, flags=re.DOTALL | re.IGNORECASE)
    return s.strip()


def _format_cell_value(val) -> str:
    """Format a cell value to string, handling datetime/float/date-strings.
    Strips embedded comment patterns."""
    if val is None:
        return ""
    if isinstance(val, dt):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, float):
        if val == int(val) and not (val != val):  # also excludes NaN
            return str(int(val))
        return str(val)
    s = str(val).strip()
    s = _strip_comment_patterns(s)
    if not s:
        return ""
    normalized = _parse_string_date(s)
    if normalized is not None:
        return normalized
    return s


def resolve_merged_cells(sheet) -> tuple:
    """
    Build a mapping of (row, col) -> value for merged cells.
    Fill-down: propagate top-left value to all cells in the merge.

    Returns:
        merged_values: dict {(row, col): value}
        inherited_cells: set of (row, col) that are inherited
    """
    merged_values = {}
    inherited_cells = set()

    for merged_range in sheet.merged_cells.ranges:
        min_col, min_row, max_col, max_row = range_boundaries(str(merged_range))
        top_left_value = sheet.cell(row=min_row, column=min_col).value

        for r in range(min_row, max_row + 1):
            for c in range(min_col, max_col + 1):
                if r == min_row and c == min_col:
                    continue
                merged_values[(r, c)] = top_left_value
                inherited_cells.add((r, c))

    return merged_values, inherited_cells


def is_full_row_merge(merged_range, data_max_col: int) -> bool:
    """Check if a merge spans the full data width (title/section header)."""
    min_col, min_row, max_col_merge, max_row = range_boundaries(str(merged_range))
    return min_row == max_row and min_col == 1 and max_col_merge >= data_max_col


def _is_section_header_row(sheet, row_num: int, data_max_col: int, merged_ranges: list) -> bool:
    """Detect if a row is a section header / note row.

    A row is a section header if:
    1. It has a merge starting at col 1 that spans multiple columns, AND
    2. All cells outside the merge range are empty.
    """
    merge_for_row = None
    for mr in merged_ranges:
        min_col, min_row, max_col_merge, max_row = range_boundaries(str(mr))
        if min_row <= row_num <= max_row and min_col == 1 and max_col_merge > 1:
            merge_for_row = (min_col, max_col_merge)
            break

    if merge_for_row is None:
        return False

    _, merge_max_col = merge_for_row

    for c in range(merge_max_col + 1, data_max_col + 1):
        val = sheet.cell(row=row_num, column=c).value
        if val is not None and str(val).strip():
            return False

    return True


def get_full_row_merges(sheet, data_max_col: int = None) -> set:
    """Get set of row numbers that are section header / note rows."""
    if data_max_col is None:
        data_max_col = _get_data_max_column(sheet)
    header_rows = set()
    merged_ranges = list(sheet.merged_cells.ranges)

    for merged_range in merged_ranges:
        min_col, min_row, max_col_merge, max_row = range_boundaries(str(merged_range))
        if min_col == 1 and min_row == max_row and max_col_merge >= 2:
            if _is_section_header_row(sheet, min_row, data_max_col, merged_ranges):
                header_rows.add(min_row)

    return header_rows


def read_sheet_data(sheet) -> tuple:
    """
    Read sheet data with merged cell resolution.

    Returns:
        (headers: list[str], rows: list[list[str]], section_headers: dict[int, str],
         title_rows: list[str])
        section_headers maps row_index (0-based in rows list) to header text
        title_rows: full-row merges that appear before the header (document titles)
    """
    data_max_col = _get_data_max_column(sheet)
    merged_values, inherited_cells = resolve_merged_cells(sheet)
    full_row_merges = get_full_row_merges(sheet, data_max_col)

    # Read all cells, resolving merges, limited to data columns.
    # Track which rows have at least one original (non-inherited) value.
    all_rows = []
    row_has_own = {}
    for row_idx, row in enumerate(sheet.iter_rows(min_row=1, max_col=data_max_col), start=1):
        cells = []
        has_own_value = False
        for cell in row:
            val = cell.value
            if val is None:
                val = merged_values.get((cell.row, cell.column))
            else:
                if str(val).strip():
                    has_own_value = True
            cells.append(_format_cell_value(val))
        row_has_own[row_idx] = has_own_value
        all_rows.append((row_idx, cells))

    if not all_rows:
        return [], [], {}, []

    # Detect header row - first non-empty, non-full-row-merge row
    # Full-row merges before header are title rows
    headers = []
    data_start = 0
    title_rows = []

    for i, (row_num, cells) in enumerate(all_rows):
        if row_num in full_row_merges:
            title_text = cells[0].strip() if cells else ""
            if title_text:
                title_rows.append(title_text)
            continue
        if any(c.strip() for c in cells):
            headers = [c if c else f"Col{j+1}" for j, c in enumerate(cells)]
            data_start = i + 1
            break

    # Sometimes header spans 2 rows (like permission matrix).
    # A sub-header row FILLS IN unnamed columns (Col1, Col2, ...) with new labels.
    # A data row has values in already-named columns → must NOT be merged into headers.
    if data_start < len(all_rows):
        next_row_num, next_cells = all_rows[data_start]
        if next_row_num not in full_row_merges:
            non_empty = [c for c in next_cells if c.strip()]
            if len(non_empty) > len(headers) // 2:
                # Count cells in named vs unnamed columns
                unnamed_col_fills = 0
                named_col_fills = 0
                long_value_count = 0

                for j, c in enumerate(next_cells):
                    cv = c.strip()
                    if not cv:
                        continue
                    if j < len(headers) and headers[j].strip() and not headers[j].startswith("Col"):
                        named_col_fills += 1
                    else:
                        unnamed_col_fills += 1
                    if len(cv) > 25 or re.search(r'\.\w{2,4}$', cv):
                        long_value_count += 1

                data_pattern_count = 0
                for c in non_empty:
                    cv = c.strip()
                    if re.match(r'^(FRD[-\w]*|[0-9]+\.?[0-9]*|x)$', cv, re.IGNORECASE):
                        data_pattern_count += 1

                # Sub-header: primarily fills unnamed columns with short labels, no data patterns
                is_sub_header = (
                    data_pattern_count == 0
                    and long_value_count == 0
                    and unnamed_col_fills >= 3
                    and named_col_fills <= 1
                )

                if is_sub_header:
                    for j in range(len(headers)):
                        if j < len(next_cells) and next_cells[j].strip():
                            if not headers[j].strip() or headers[j].startswith("Col"):
                                headers[j] = next_cells[j]
                            elif headers[j] != next_cells[j]:
                                headers[j] = f"{headers[j]} - {next_cells[j]}"
                    data_start += 1

    # Read data rows, tracking section headers
    rows = []
    section_headers = {}  # index in rows -> header text

    for i in range(data_start, len(all_rows)):
        row_num, cells = all_rows[i]

        if row_num in full_row_merges:
            # This is a section header
            header_text = cells[0].strip() if cells else ""
            if header_text:
                section_headers[len(rows)] = header_text
            continue

        # Skip completely empty rows
        if not any(c.strip() for c in cells):
            continue

        # Skip rows that are purely inherited from merged cells (no original values)
        if not row_has_own.get(row_num, True):
            continue

        rows.append(cells)

    return headers, rows, section_headers, title_rows


def sheet_to_markdown_table(headers: list, rows: list, section_headers: dict,
                            sheet_images: list = None, title_rows: list = None) -> str:
    """Convert sheet data to markdown table with section headers."""
    if not headers and not rows:
        return ""

    lines = []

    # Emit title rows as markdown headings
    if title_rows:
        for title in title_rows:
            lines.append(f"### {title}")
            lines.append("")

    # Determine which columns actually have data
    active_cols = set()
    for row in rows:
        for j, cell in enumerate(row):
            if cell.strip():
                active_cols.add(j)
    # Always include header columns that have names
    for j, h in enumerate(headers):
        if h.strip() and not h.startswith("Col"):
            active_cols.add(j)

    active_cols = sorted(active_cols)
    if not active_cols:
        return ""

    filtered_headers = [headers[j] if j < len(headers) else f"Col{j+1}" for j in active_cols]

    # Build image lookup: row -> [urls]
    img_by_row = {}
    if sheet_images:
        for (_, row_idx, url) in sheet_images:
            img_by_row.setdefault(row_idx, []).append(url)

    current_section = None
    for row_idx, row in enumerate(rows):
        # Insert section header if present
        if row_idx in section_headers:
            new_section = section_headers[row_idx]
            if new_section != current_section:
                if lines:
                    lines.append("")  # blank line before new section
                lines.append(f"### {new_section}")
                lines.append("")
                # Re-add table header for new section
                lines.append("| " + " | ".join(filtered_headers) + " |")
                lines.append("| " + " | ".join(["---"] * len(filtered_headers)) + " |")
                current_section = new_section
        elif row_idx == 0:
            # First row - add table header
            lines.append("| " + " | ".join(filtered_headers) + " |")
            lines.append("| " + " | ".join(["---"] * len(filtered_headers)) + " |")

        # Add data row
        filtered_cells = []
        for j in active_cols:
            cell = row[j] if j < len(row) else ""
            # Normalize line endings first, then escape for markdown table
            cell = cell.replace("\r\n", "\n").replace("\r", "\n")
            cell = cell.replace("|", "\\|")
            cell = cell.replace("\n", "<br>")
            filtered_cells.append(cell)

        lines.append("| " + " | ".join(filtered_cells) + " |")

        # Add images after this row if any
        # Map: original sheet row → approximate data row
        # (sheet_images row is 0-based sheet row, we need to match to data rows)

    # Emit trailing section headers (notes/footers after the last data row)
    for idx in sorted(section_headers.keys()):
        if idx >= len(rows):
            text = section_headers[idx]
            if lines:
                lines.append("")
            lines.append(f"> {text}")
            lines.append("")

    # Add any images that weren't placed inline
    if sheet_images:
        lines.append("")
        for _, row_idx, url in sheet_images:
            lines.append(f"![Image]({url})")
            lines.append("")

    return "\n".join(lines)


def _count_data_rows(markdown: str) -> int:
    """Count actual data rows in markdown (lines starting with | but not separator ---)."""
    count = 0
    for line in markdown.strip().split('\n'):
        line = line.strip()
        if line.startswith('|') and not re.match(r'^\|\s*-', line):
            count += 1
    return count


def _split_table_chunks(markdown_table: str, max_rows_per_chunk: int = 40) -> list:
    """Split a large markdown table into chunks, each keeping the header.
    Returns list of (chunk_text, header_lines) tuples."""
    lines = markdown_table.strip().split('\n')

    chunks = []
    current_header = []
    current_rows = []
    non_table_buffer = []  # for ### section headers, images, etc.

    for line in lines:
        stripped = line.strip()

        # Section header or image or blank line
        if stripped.startswith('###') or stripped.startswith('![') or not stripped:
            if current_rows:
                # Flush current chunk
                chunks.append('\n'.join(non_table_buffer + current_header + current_rows))
                current_rows = []
                non_table_buffer = []
            non_table_buffer.append(line)
            # Next table header resets
            current_header = []
            continue

        # Table separator (| --- | --- |)
        if stripped.startswith('|') and re.match(r'^\|\s*-', stripped):
            # This is a separator line, part of the header
            if current_rows:
                # New table starting — flush previous
                chunks.append('\n'.join(non_table_buffer + current_header + current_rows))
                current_rows = []
                non_table_buffer = []
            # The previous line was the column header, current line is separator
            # current_header should have header + separator
            current_header.append(line)
            continue

        # Table row
        if stripped.startswith('|'):
            if not current_header:
                # This is the header row (first | row before separator)
                current_header.append(line)
                continue

            current_rows.append(line)

            # Split if chunk is large enough
            if len(current_rows) >= max_rows_per_chunk:
                chunks.append('\n'.join(non_table_buffer + current_header + current_rows))
                current_rows = []
                non_table_buffer = []
            continue

        # Other lines
        non_table_buffer.append(line)

    # Flush remaining
    if current_rows or non_table_buffer:
        chunks.append('\n'.join(non_table_buffer + current_header + current_rows))

    return chunks


def cleanup_with_llm(sheet_name: str, markdown_table: str, api_key: str) -> str:
    """
    Use Gemini to clean up/verify the markdown table.
    Fixes: column alignment issues, merged cell artifacts, formatting.
    Splits large tables into chunks to avoid LLM truncation.
    Validates output to prevent data loss.
    """
    if not markdown_table.strip():
        return markdown_table

    # Only use LLM for large/complex tables
    line_count = len(markdown_table.strip().split('\n'))
    if line_count < 5:
        return markdown_table

    try:
        from step2_to_markdown import llm_generate

        prompt_template = """You are given a markdown table extracted from an Excel sheet named "{sheet_name}".

TASK: Clean up and fix this markdown table. Rules:
1. KEEP the markdown table format (| col1 | col2 | ... |)
2. FIX any misaligned columns or shifted values
3. REMOVE completely empty/duplicate rows
4. KEEP all section headers (### ...) exactly as they are
5. KEEP all image links exactly as they are
6. DO NOT add any explanation, just return the cleaned markdown
7. DO NOT change the data content - only fix formatting/alignment
8. If the table looks correct, return it unchanged
9. NEVER truncate or omit rows - return ALL rows

INPUT:
{content}

OUTPUT (cleaned markdown only):"""

        # Split large tables to avoid token limit truncation
        input_data_rows = _count_data_rows(markdown_table)

        if input_data_rows > 40:
            # Process in chunks
            chunks = _split_table_chunks(markdown_table, max_rows_per_chunk=40)
            print(f"  LLM cleanup: splitting into {len(chunks)} chunks ({input_data_rows} data rows)")
            cleaned_chunks = []

            for chunk_idx, chunk in enumerate(chunks):
                prompt = prompt_template.format(sheet_name=sheet_name, content=chunk)
                result = llm_generate(prompt, max_tokens=8192)
                if result:
                    if result.startswith("```"):
                        result = re.sub(r'^```\w*\n', '', result)
                        result = re.sub(r'\n```$', '', result)

                    # Validate chunk wasn't truncated
                    chunk_input_rows = _count_data_rows(chunk)
                    chunk_output_rows = _count_data_rows(result)
                    if chunk_output_rows < chunk_input_rows * 0.8:
                        print(f"  Warning: LLM truncated chunk {chunk_idx+1} "
                              f"({chunk_input_rows} → {chunk_output_rows} rows), using original")
                        cleaned_chunks.append(chunk)
                    else:
                        cleaned_chunks.append(result)
                else:
                    cleaned_chunks.append(chunk)

            return '\n\n'.join(cleaned_chunks)
        else:
            # Small table, process as single piece
            prompt = prompt_template.format(sheet_name=sheet_name, content=markdown_table)
            result = llm_generate(prompt, max_tokens=8192)
            if result:
                if result.startswith("```"):
                    result = re.sub(r'^```\w*\n', '', result)
                    result = re.sub(r'\n```$', '', result)

            # Validate: if LLM lost rows, fall back to original
            output_data_rows = _count_data_rows(result)
            if output_data_rows < input_data_rows * 0.8:
                print(f"  Warning: LLM cleanup lost data ({input_data_rows} → {output_data_rows} rows), "
                      f"using original")
                return markdown_table

            return result

    except Exception as e:
        print(f"  Warning: LLM cleanup failed for sheet {sheet_name}: {e}")
        return markdown_table


def convert_xlsx_to_markdown_v2(
    xlsx_path: str,
    output_folder: str,
    input_folder: str = None,
    use_llm: bool = None,
) -> tuple:
    """
    Convert XLSX to Markdown with proper table structure.

    Args:
        xlsx_path: Path to XLSX file
        output_folder: Directory for output markdown
        input_folder: Base input directory (for relative path calculation)
        use_llm: Override USE_LLM_CLEANUP setting

    Returns:
        (md_path, char_count, image_count)
    """
    xlsx_path = Path(xlsx_path)
    output_folder = Path(output_folder)
    input_folder = Path(input_folder) if input_folder else xlsx_path.parent

    if use_llm is None:
        use_llm = USE_LLM_CLEANUP

    api_key = None
    if use_llm:
        api_key = os.environ.get('DEEPBRICKS_API_KEY')
        if not api_key:
            print("  Warning: No DEEPBRICKS_API_KEY, disabling LLM cleanup")
            use_llm = False

    print(f"\n  Processing XLSX (v2): {xlsx_path.name}")

    # Extract images
    all_images = extract_and_save_images(xlsx_path, output_folder, input_folder)
    image_count = len(all_images)

    # Load workbook
    wb = load_workbook(str(xlsx_path), data_only=True)
    print(f"  Sheets: {len(wb.sheetnames)} - {wb.sheetnames}")

    md_parts = []

    for sheet_name in wb.sheetnames:
        sheet = wb[sheet_name]

        # Get images for this sheet
        sheet_images = [(s, r, u) for s, r, u in all_images if s == sheet_name]

        headers, rows, section_headers, title_rows = read_sheet_data(sheet)

        if not headers and not rows and not sheet_images:
            print(f"  Skipping empty sheet: {sheet_name}")
            continue

        print(f"  Sheet '{sheet_name}': {len(headers)} cols, {len(rows)} rows, "
              f"{len(section_headers)} sections, {len(title_rows)} titles, {len(sheet_images)} images")

        # Build markdown table
        md_table = sheet_to_markdown_table(headers, rows, section_headers, sheet_images, title_rows)

        if not md_table.strip():
            continue

        # Optional LLM cleanup
        if use_llm and api_key:
            print(f"  LLM cleanup for sheet: {sheet_name}...")
            md_table = cleanup_with_llm(sheet_name, md_table, api_key)

        # Add sheet heading
        md_parts.append(f"## {sheet_name}\n\n{md_table}")

    wb.close()

    # Combine all sheets
    markdown_content = "\n\n".join(md_parts)

    # Save output
    try:
        rel = xlsx_path.relative_to(input_folder)
        out_dir = output_folder / rel.parent
    except ValueError:
        out_dir = output_folder

    out_dir.mkdir(parents=True, exist_ok=True)
    md_file = out_dir / f"{xlsx_path.stem}.md"
    md_file.write_text(markdown_content, encoding="utf-8")

    print(f"  Output: {md_file} ({len(markdown_content)} chars, {image_count} images)")
    return str(md_file), len(markdown_content), image_count


if __name__ == "__main__":
    import sys
    if len(sys.argv) < 2:
        print("Usage: python xlsx_to_md_v2.py <xlsx_file> [output_folder]")
        sys.exit(1)

    xlsx = sys.argv[1]
    out = sys.argv[2] if len(sys.argv) > 2 else "./output_test_v2"
    convert_xlsx_to_markdown_v2(xlsx, out, input_folder=str(Path(xlsx).parent))
