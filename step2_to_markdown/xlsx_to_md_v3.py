#!/usr/bin/env python3
"""
Convert XLSX files to Markdown using key-value flat format (v3).

Instead of markdown tables (which break with pipes, newlines, LLM truncation),
each row becomes a self-contained record with field names as keys.

Handles:
- Merged cells (fill-down for vertical merges, section headers for full-row merges)
- Images extraction with HTTPS URLs
- No LLM cleanup needed (deterministic, no truncation risk)

Usage:
    from step2_to_markdown.xlsx_to_md_v3 import convert_xlsx_to_markdown_v3
    convert_xlsx_to_markdown_v3("input.xlsx", "output_folder/")
"""

import os
import re
import json
from pathlib import Path
from typing import Optional

from dotenv import load_dotenv
from datetime import datetime as dt, date as date_type

from openpyxl import load_workbook
from openpyxl.utils import range_boundaries

SCRIPT_DIR = Path(__file__).parent
load_dotenv(SCRIPT_DIR / ".env")
load_dotenv(SCRIPT_DIR.parent / ".env")

# Image hosting config
LOCAL_SERVER_URL = os.getenv("LOCAL_SERVER_URL", "https://knowledgehub.izysync.com")
LOCAL_IMAGE_PATH = os.getenv("LOCAL_IMAGE_PATH", "images")

# LLM config (only used for header name inference)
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


def _get_data_max_column(sheet, sample_rows=None) -> int:
    """Find the rightmost column that actually contains data.

    sheet.max_column often returns 26 (Excel default) even when data only spans 7 cols.
    Scans ALL rows by default to avoid missing sparse columns.
    """
    max_col = 0
    scan_rows = min(sample_rows, sheet.max_row) if sample_rows else sheet.max_row
    for row in sheet.iter_rows(min_row=1, max_row=scan_rows):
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
        match = re.match(pattern, s)
        if match:
            try:
                result = formatter(match)
                parts = result.split('-')
                y, m, d = int(parts[0]), int(parts[1]), int(parts[2])
                if 1900 <= y <= 2100 and 1 <= m <= 12 and 1 <= d <= 31:
                    return result
            except (ValueError, IndexError):
                pass
    return None


def _strip_comment_patterns(s: str) -> str:
    """Remove embedded comment/annotation patterns from cell text.
    Some Excel exports embed comment metadata into cell values."""
    # Pattern: "======\nID#...\nAuthor (date)\nActual comment text"
    s = re.sub(r'={3,}\s*\n?ID#\w+.*', '', s, flags=re.DOTALL)
    # Pattern: "[Comment: ...]" or "(Comment: ...)"
    s = re.sub(r'\[Comment:.*?\]', '', s, flags=re.DOTALL | re.IGNORECASE)
    s = re.sub(r'\(Comment:.*?\)', '', s, flags=re.DOTALL | re.IGNORECASE)
    return s.strip()


def _format_cell_value(val) -> str:
    """Format a cell value to string, handling datetime/float/date-strings.
    Strips embedded comment patterns."""
    if val is None:
        return ""
    if isinstance(val, date_type) and not isinstance(val, dt):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, dt):
        if val.hour == 0 and val.minute == 0 and val.second == 0:
            return val.strftime("%Y-%m-%d")
        return val.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(val, float):
        if val == int(val) and not (val != val):  # excludes NaN
            return str(int(val))
        return str(val)
    s = str(val).strip()
    s = _strip_comment_patterns(s)
    if not s:
        return ""
    # Only try date parsing on single-line short strings
    if "\n" not in s and len(s) <= 25:
        normalized = _parse_string_date(s)
        if normalized is not None:
            return normalized
    return s


def resolve_merged_cells(sheet) -> tuple:
    """
    Build a mapping of (row, col) -> value for merged cells.
    Fill-down: propagate top-left value to all cells in the merge.

    Returns:
        merged_values: dict {(row, col): value} for all non-source merged cells
        inherited_cells: set of (row, col) that are inherited (not the source cell)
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

    This catches:
    - Full-row merges (A1:I1)
    - Partial-row merges (A3:C3) where D3..I3 are empty
    - Near-full-row merges (A17:H17)
    """
    # Find merges on this row that start at col 1
    merge_for_row = None
    for mr in merged_ranges:
        min_col, min_row, max_col_merge, max_row = range_boundaries(str(mr))
        if min_row <= row_num <= max_row and min_col == 1 and max_col_merge > 1:
            merge_for_row = (min_col, max_col_merge)
            break

    if merge_for_row is None:
        return False

    _, merge_max_col = merge_for_row

    # Check that all cells outside the merge are empty
    for c in range(merge_max_col + 1, data_max_col + 1):
        val = sheet.cell(row=row_num, column=c).value
        if val is not None and str(val).strip():
            return False

    return True


def get_full_row_merges(sheet, data_max_col: int = None) -> set:
    """Get set of row numbers that are section header / note rows.

    Detects full-row merges, partial-row merges (content only in merged part),
    and near-full-row merges.
    """
    if data_max_col is None:
        data_max_col = _get_data_max_column(sheet)
    header_rows = set()
    merged_ranges = list(sheet.merged_cells.ranges)

    # First pass: check explicit merges
    for merged_range in merged_ranges:
        min_col, min_row, max_col_merge, max_row = range_boundaries(str(merged_range))
        # Only consider merges starting at col 1 spanning 2+ cols on a single row
        if min_col == 1 and min_row == max_row and max_col_merge >= 2:
            if _is_section_header_row(sheet, min_row, data_max_col, merged_ranges):
                header_rows.add(min_row)

    return header_rows


def _call_llm_for_headers(prompt: str, deepbricks_key: str | None, gemini_key: str | None = None) -> str | None:
    """Call LLM with a prompt and return raw text result.

    Uses GPT via DeepBricks API.
    """
    from step2_to_markdown import llm_generate
    return llm_generate(prompt, max_tokens=4096)


def _parse_llm_json(result: str) -> dict | None:
    """Parse JSON name_map from LLM response text."""
    # Remove markdown code blocks if present
    if result.startswith("```"):
        result = re.sub(r'^```\w*\n?', '', result)
        result = re.sub(r'\n?```$', '', result)
        result = result.strip()

    json_match = re.search(r'\{[\s\S]+\}', result)
    if not json_match:
        json_match_open = re.search(r'\{[\s\S]+', result)
        if not json_match_open:
            return None
        json_str = json_match_open.group()
    else:
        json_str = json_match.group()

    try:
        return json.loads(json_str)
    except json.JSONDecodeError:
        repaired_pairs = re.findall(r'"(\d+)"\s*:\s*"([^"]*)"', json_str)
        if repaired_pairs:
            print(f"  Note: Repaired truncated JSON ({len(repaired_pairs)} headers extracted)")
            return {k: v for k, v in repaired_pairs}
    return None


def _infer_headers_with_llm(headers: list, sample_rows: list) -> list:
    """Use LLM to infer names for unnamed columns (Col1, Col2...) based on sample data.

    Uses GPT-5.1 via DeepBricks API. Falls back to Gemini if DeepBricks key not set.
    Splits into batches of 30 columns for wide tables to avoid truncation.
    """
    deepbricks_key = os.environ.get('DEEPBRICKS_API_KEY')
    if not deepbricks_key:
        return headers

    try:
        # Build a compact representation
        header_info = []
        for i, h in enumerate(headers):
            sample_values = [row[i].strip() for row in sample_rows if i < len(row) and row[i].strip()][:3]
            header_info.append({
                "col": i + 1,
                "current_name": h,
                "needs_rename": h.startswith("Col"),
                "sample_values": sample_values,
            })

        # Only columns that need naming
        cols_to_name = [h for h in header_info if h["needs_rename"] and h["sample_values"]]
        if not cols_to_name:
            return headers

        known_names = [h['current_name'] for h in header_info if not h['needs_rename']]

        # Split into batches of 30 columns for wide tables
        BATCH_SIZE = 30
        all_name_map = {}

        for batch_start in range(0, len(cols_to_name), BATCH_SIZE):
            batch = cols_to_name[batch_start:batch_start + BATCH_SIZE]
            batch_num = batch_start // BATCH_SIZE + 1
            total_batches = (len(cols_to_name) + BATCH_SIZE - 1) // BATCH_SIZE

            if total_batches > 1:
                print(f"  LLM header batch {batch_num}/{total_batches} ({len(batch)} columns)")

            prompt = f"""Given these unnamed Excel columns with sample data, suggest a short Vietnamese or English column header name (2-4 words max) for each.

Columns needing names:
{json.dumps(batch, ensure_ascii=False, indent=2)}

Known column names for context: {known_names}

Return ONLY a JSON object mapping column numbers to suggested names, like:
{{"4": "Người phụ trách", "5": "Trạng thái"}}"""

            result = _call_llm_for_headers(prompt, deepbricks_key)
            if not result:
                print(f"  Warning: LLM returned empty for batch {batch_num}")
                continue

            name_map = _parse_llm_json(result)
            if name_map:
                all_name_map.update(name_map)
            else:
                print(f"  Warning: LLM header inference returned invalid JSON for batch {batch_num}: {result[:100]}")

        if not all_name_map:
            return headers

        new_headers = list(headers)
        for col_str, name in all_name_map.items():
            idx = int(col_str) - 1
            if 0 <= idx < len(new_headers) and new_headers[idx].startswith("Col"):
                new_headers[idx] = name.strip()
                print(f"  Header inferred: Col{idx+1} → '{name.strip()}'")

        return new_headers

    except Exception as e:
        print(f"  Warning: LLM header inference failed: {e}")
        return headers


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
    # Cell comments (red triangle annotations) are stripped — not useful for RAG.
    # Track which rows have at least one original (non-inherited) value.
    all_rows = []       # [(row_num, cells)]
    row_has_own = {}    # row_num -> bool: True if row has at least one non-inherited cell
    comment_count = 0
    for row_idx, row in enumerate(sheet.iter_rows(min_row=1, max_col=data_max_col), start=1):
        cells = []
        has_own_value = False
        for cell in row:
            if cell.comment:
                comment_count += 1
            val = cell.value
            if val is None:
                val = merged_values.get((cell.row, cell.column))
            else:
                # Cell has its own value (not from merge fill-down)
                if str(val).strip():
                    has_own_value = True
            cells.append(_format_cell_value(val))
        row_has_own[row_idx] = has_own_value
        all_rows.append((row_idx, cells))
    if comment_count:
        print(f"  Stripped {comment_count} cell comment(s)")

    if not all_rows:
        return [], [], {}, []

    # Detect header row - first non-empty, non-full-row-merge row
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

    # --- Multi-row header fallback ---
    # When row 1 has merged cells, many columns end up as ColN.
    # If >50% are ColN, check next rows for better header names.
    # Uses best-candidate scoring to pick the row with most header-like content.
    if headers and data_start < len(all_rows):
        col_n_count = sum(1 for h in headers if h.startswith("Col"))
        if col_n_count > len(headers) * 0.5:
            row1_non_empty = sum(1 for h in headers if not h.startswith("Col"))
            # Search deeper when header quality is very poor (>90% unnamed)
            max_search = 10 if col_n_count > len(headers) * 0.9 else 3
            best_candidate = None
            best_score = -1

            for try_offset in range(0, min(max_search, len(all_rows) - data_start)):
                next_row_num, next_cells = all_rows[data_start + try_offset]
                if next_row_num in full_row_merges:
                    continue
                row2_non_empty = sum(1 for c in next_cells if c.strip())
                if row2_non_empty <= row1_non_empty:
                    continue
                row2_vals = [c.strip() for c in next_cells if c.strip()]
                if not row2_vals:
                    continue
                row2_all_short = all(len(v) <= 40 for v in row2_vals)
                if not row2_all_short:
                    continue
                row2_numeric = sum(1 for v in row2_vals if re.match(r'^-?\d+([.,]\d+)?$', v))
                if row2_numeric > len(row2_vals) * 0.3:
                    continue
                row2_dates = sum(1 for v in row2_vals if re.match(r'^\d{4}[-/]\d{1,2}[-/]\d{1,2}$', v))
                row2_text_labels = len(row2_vals) - row2_dates - row2_numeric
                # Must have at least 3 text labels (descriptive column names)
                if row2_text_labels < 3:
                    continue

                # Score: prefer rows with more content and more text labels
                score = row2_non_empty * 2 + row2_text_labels * 3
                if score > best_score:
                    best_score = score
                    best_candidate = (try_offset, next_cells, row2_dates, row2_text_labels)

            if best_candidate is not None:
                try_offset, next_cells, cand_dates, cand_text = best_candidate
                new_headers = []
                for j, c in enumerate(next_cells):
                    cv = c.strip()
                    if cv:
                        if j < len(headers) and not headers[j].startswith("Col") and headers[j].strip() != cv:
                            new_headers.append(f"{headers[j]} - {cv}")
                        else:
                            new_headers.append(cv)
                    else:
                        new_headers.append(headers[j] if j < len(headers) else f"Col{j+1}")
                headers = new_headers
                data_start += try_offset + 1
                new_col_n = sum(1 for h in headers if h.startswith("Col"))
                extra = f", {cand_dates} date cols" if cand_dates > 0 else ""
                print(f"  Used row {try_offset + 2} as headers (row 1 had {col_n_count}/{len(headers)} ColN, now {new_col_n}{extra})")

    # Check if the detected header row is actually a merged title/group row
    # (e.g., row 1 = "API Name" spanning all columns, row 2 = "Field", "Type", "Required", ...)
    # Detection: header has very few unique non-empty values, next row has many distinct short values
    if data_start < len(all_rows) and headers:
        next_row_num, next_cells = all_rows[data_start]
        if next_row_num not in full_row_merges:
            # Count unique non-empty values in current header (merged cells repeat the same value)
            header_unique = set(h.strip() for h in headers if h.strip() and not h.startswith("Col"))
            # Count distinct non-empty values in next row
            next_vals = [c.strip() for c in next_cells if c.strip()]
            next_unique = set(next_vals)
            all_short = all(len(v) <= 30 for v in next_vals) if next_vals else False

            if (len(header_unique) <= 2
                    and len(next_unique) >= 3
                    and all_short
                    and len(next_vals) >= len(headers) // 2):
                # Current header is a title row; next row has the real column headers
                for h in header_unique:
                    if h:
                        title_rows.append(h)
                headers = [c.strip() if c.strip() else f"Col{j+1}" for j, c in enumerate(next_cells)]
                data_start += 1

    # Sometimes header spans 2 rows (like permission matrix).
    # A sub-header row FILLS IN unnamed columns (Col1, Col2, ...) with new labels.
    # A data row has values in already-named columns → must NOT be merged into headers.
    if data_start < len(all_rows):
        next_row_num, next_cells = all_rows[data_start]
        if next_row_num not in full_row_merges:
            non_empty = [c for c in next_cells if c.strip()]
            if len(non_empty) > len(headers) // 2:
                # Count cells in named vs unnamed columns
                unnamed_col_fills = 0  # cells filling unnamed "Col" columns
                named_col_fills = 0    # cells in already-named columns
                long_value_count = 0   # values that look like data (long text, filenames)

                for j, c in enumerate(next_cells):
                    cv = c.strip()
                    if not cv:
                        continue
                    if j < len(headers) and headers[j].strip() and not headers[j].startswith("Col"):
                        named_col_fills += 1
                    else:
                        unnamed_col_fills += 1
                    # Long values or filenames are data, not sub-headers
                    if len(cv) > 25 or re.search(r'\.\w{2,4}$', cv):
                        long_value_count += 1

                # Also check for obvious data patterns
                data_pattern_count = 0
                for c in non_empty:
                    cv = c.strip()
                    if re.match(r'^(FRD[-\w]*|[0-9]+\.?[0-9]*|x)$', cv, re.IGNORECASE):
                        data_pattern_count += 1

                # Sub-header: primarily fills unnamed columns with short labels, no data patterns
                # Data row: has values in named columns, or has long/data-like values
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

    # Clean up header values: strip embedded newlines (e.g., "START \nDATE" → "START DATE")
    headers = [re.sub(r'\s*[\r\n]+\s*', ' ', h).strip() for h in headers]

    # --- Skip date-echo sub-header rows ---
    # After a date-heavy header (Gantt chart), the next 1-2 rows may contain daily dates
    # that are just sub-headers of the weekly date columns, not actual data.
    header_date_count = sum(1 for h in headers if re.match(r'^\d{4}[-/]\d{1,2}[-/]\d{1,2}$', h))
    if header_date_count >= 5:
        for _ in range(2):  # skip up to 2 date-echo rows
            if data_start >= len(all_rows):
                break
            next_row_num, next_cells = all_rows[data_start]
            if next_row_num in full_row_merges:
                break
            next_vals = [c.strip() for c in next_cells if c.strip()]
            if not next_vals:
                break
            next_dates = sum(1 for v in next_vals if re.match(r'^\d{4}[-/]\d{1,2}[-/]\d{1,2}$', v))
            if next_dates > len(next_vals) * 0.8:
                print(f"  Skipping date sub-header row {next_row_num} ({next_dates} dates)")
                data_start += 1
            else:
                break

    # If there are still unnamed columns (Col1, Col2...), use LLM to infer names
    unnamed_count = sum(1 for h in headers if h.startswith("Col"))
    if unnamed_count > 0:
        # Gather sample data rows for LLM inference (more rows for complex sheets)
        sample_size = 8 if unnamed_count > 20 else 5
        sample_rows_data = []
        for i in range(data_start, min(data_start + sample_size, len(all_rows))):
            row_num, cells = all_rows[i]
            if row_num not in full_row_merges and any(c.strip() for c in cells):
                sample_rows_data.append(cells)
        if sample_rows_data:
            headers = _infer_headers_with_llm(headers, sample_rows_data)

    # Read data rows, tracking section headers
    rows = []
    section_headers = {}

    for i in range(data_start, len(all_rows)):
        row_num, cells = all_rows[i]

        if row_num in full_row_merges:
            header_text = cells[0].strip() if cells else ""
            if header_text:
                section_headers[len(rows)] = header_text
            continue

        if not any(c.strip() for c in cells):
            continue

        # Skip rows that are purely inherited from merged cells (no original values).
        # These are "phantom" rows created by vertical merges spanning multiple rows.
        if not row_has_own.get(row_num, True):
            continue

        rows.append(cells)

    return headers, rows, section_headers, title_rows


def sheet_to_key_value_flat(headers: list, rows: list, section_headers: dict,
                            sheet_images: list = None, title_rows: list = None) -> str:
    """Convert sheet data to key-value flat format.

    Each row becomes a record block:
        **Record N**
        - Key1: value1
        - Key2: value2

    Empty fields are skipped. No pipes, no escaping, no truncation risk.
    """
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
    for j, h in enumerate(headers):
        if h.strip() and not h.startswith("Col"):
            active_cols.add(j)

    active_cols = sorted(active_cols)
    if not active_cols:
        return ""

    # --- Single-column list ---
    # When only 1 column has data, the "header" is just the first data value,
    # not a real column name.  Format as a simple list instead of Record blocks.
    # If section headers are detected (e.g. "1. PreSales:", "3.1 DASSM:"),
    # emit them as ### headings; otherwise emit everything as bullet items.
    if len(active_cols) == 1:
        col_idx = active_cols[0]
        header_name = headers[col_idx] if col_idx < len(headers) else f"Col{col_idx+1}"

        section_re = re.compile(r'^\d+\.[\d.]*\s*.*:\s*$')

        header_is_section = bool(section_re.match(header_name.strip()))
        data_section_count = sum(
            1 for row in rows
            if col_idx < len(row) and row[col_idx].strip() and section_re.match(row[col_idx].strip())
        )
        has_sections = header_is_section or data_section_count >= 2

        lines = []
        if title_rows:
            for title in title_rows:
                lines.append(f"### {title}")
                lines.append("")

        # Emit the "header" value: as section heading or as the first list item
        if header_name and not header_name.startswith("Col"):
            if has_sections and header_is_section:
                lines.append(f"### {header_name}")
                lines.append("")
            else:
                val = header_name.replace("\r\n", "\n").replace("\r", "\n").strip()
                if "\n" in val:
                    val = val.replace("\n", "\n  ")
                lines.append(f"- {val}")

        for row_idx, row in enumerate(rows):
            if row_idx in section_headers:
                if lines and lines[-1] != "":
                    lines.append("")
                lines.append(f"### {section_headers[row_idx]}")
                lines.append("")

            val = row[col_idx].strip() if col_idx < len(row) else ""
            if not val:
                continue

            val = val.replace("\r\n", "\n").replace("\r", "\n").strip()

            if has_sections and section_re.match(val):
                if lines and lines[-1] != "":
                    lines.append("")
                lines.append(f"### {val}")
                lines.append("")
            else:
                if "\n" in val:
                    val = val.replace("\n", "\n  ")
                lines.append(f"- {val}")

        return "\n".join(lines)

    filtered_headers = [headers[j] if j < len(headers) else f"Col{j+1}" for j in active_cols]

    # Build column value profiles for LLM-inferred columns to detect outlier values.
    # For each inferred column, collect all values and compute the "majority pattern".
    # Values that deviate significantly from the majority are labeled "Ghi chú" instead.
    col_outliers = {}  # col_pos -> set of (row_idx) where value is an outlier
    for idx, col_pos in enumerate(active_cols):
        header_name = filtered_headers[idx]
        # Only check columns that were LLM-inferred (ColN names).
        # Real Excel headers should never have their values dropped as outliers.
        if not header_name.startswith("Col"):
            continue
        all_vals = []
        for row in rows:
            v = row[col_pos].strip() if col_pos < len(row) else ""
            if v:
                all_vals.append(v)

        if len(all_vals) < 5:
            continue  # not enough data to detect patterns

        # Compute median length of values
        lengths = sorted(len(v) for v in all_vals)
        median_len = lengths[len(lengths) // 2]

        # If most values are short (person names, statuses), flag long outliers
        if median_len <= 10:
            outlier_rows = set()
            for row_idx, row in enumerate(rows):
                v = row[col_pos].strip() if col_pos < len(row) else ""
                if v and len(v) > median_len * 2 and len(v) > median_len + 5:
                    outlier_rows.add(row_idx)
            if outlier_rows and len(outlier_rows) < len(all_vals) * 0.3:
                col_outliers[col_pos] = outlier_rows

    # Build image lookup: row -> [urls]
    img_by_row = {}
    if sheet_images:
        for (_, row_idx, url) in sheet_images:
            img_by_row.setdefault(row_idx, []).append(url)

    current_section = None
    record_num = 0

    for row_idx, row in enumerate(rows):
        # Insert section header if present
        if row_idx in section_headers:
            new_section = section_headers[row_idx]
            if new_section != current_section:
                if lines:
                    lines.append("")
                lines.append(f"### {new_section}")
                lines.append("")
                current_section = new_section

        # Build key-value pairs for this row, skip empty fields
        kv_pairs = []
        for col_pos, header in zip(active_cols, filtered_headers):
            cell = row[col_pos] if col_pos < len(row) else ""
            # Normalize line endings
            cell = cell.replace("\r\n", "\n").replace("\r", "\n")
            cell = cell.strip()
            if cell:
                # Multi-line cell values: indent continuation lines
                if "\n" in cell:
                    cell = cell.replace("\n", "\n  ")
                # Skip outlier values (notes/comments misplaced in data columns)
                if col_pos in col_outliers and row_idx in col_outliers[col_pos]:
                    continue
                kv_pairs.append(f"- {header}: {cell}")

        if not kv_pairs:
            continue

        # --- Fix 1: Filter empty records (only a row-number field) ---
        if len(kv_pairs) == 1:
            # Check if the single pair is just a sequential number (STT/No/#/TT etc.)
            match = re.match(r'^- (.+?):\s*(\S+)\s*$', kv_pairs[0])
            if match:
                key_lower = match.group(1).strip().lower()
                val = match.group(2).strip()
                row_number_keys = {'stt', 'no', 'no.', '#', 'tt', 'số tt', 'stt.', 'id', 'stт'}
                if key_lower in row_number_keys and re.match(r'^\d+$', val):
                    continue

        # --- Fix 2: Deduplicate keys from horizontal merged cells ---
        # Use section context to disambiguate instead of _2/_3/_4 suffixes
        seen_keys = {}  # key -> list of (full_line, value)
        deduped_pairs = []
        for pair in kv_pairs:
            m = re.match(r'^- (.+?):\s*(.*)', pair, re.DOTALL)
            if m:
                key, value = m.group(1), m.group(2).strip()
                if key in seen_keys:
                    # Same key seen before
                    if value in [v for _, v in seen_keys[key]]:
                        continue  # exact duplicate, skip
                    # Different value: disambiguate with section context or counter
                    occurrence = len(seen_keys[key]) + 1
                    if current_section:
                        # Use section name as prefix for context
                        sec_short = current_section[:30].strip()
                        new_key = f"{key} ({sec_short} #{occurrence})"
                    else:
                        new_key = f"{key} (#{occurrence})"
                    new_pair = f"- {new_key}: {m.group(2)}"
                    seen_keys[key].append((new_pair, value))
                    deduped_pairs.append(new_pair)
                else:
                    seen_keys[key] = [(pair, value)]
                    deduped_pairs.append(pair)
            else:
                deduped_pairs.append(pair)
        kv_pairs = deduped_pairs

        # Keep all columns including Gantt/schedule data - no truncation

        if not kv_pairs:
            continue

        record_num += 1
        lines.append(f"**Record {record_num}**")
        lines.extend(kv_pairs)

        # Add images after this row if any
        if row_idx in img_by_row:
            for url in img_by_row[row_idx]:
                lines.append(f"- Image: ![Image]({url})")

        lines.append("")  # blank line between records

    # Emit trailing section headers (notes/footers after the last data row)
    for idx in sorted(section_headers.keys()):
        if idx >= len(rows):
            text = section_headers[idx]
            if lines:
                lines.append("")
            lines.append(f"> {text}")
            lines.append("")

    # Add any remaining images not matched to rows
    if sheet_images:
        unplaced = [url for (_, r, url) in sheet_images if r not in img_by_row]
        if unplaced:
            lines.append("")
            for url in unplaced:
                lines.append(f"![Image]({url})")
                lines.append("")

    return "\n".join(lines)


def convert_xlsx_to_markdown_v3(
    xlsx_path: str,
    output_folder: str,
    input_folder: str = None,
) -> tuple:
    """
    Convert XLSX to Markdown with key-value flat format.

    No LLM cleanup needed — deterministic, no truncation risk.

    Args:
        xlsx_path: Path to XLSX file
        output_folder: Directory for output markdown
        input_folder: Base input directory (for relative path calculation)

    Returns:
        (md_path, char_count, image_count)
    """
    xlsx_path = Path(xlsx_path)
    output_folder = Path(output_folder)
    input_folder = Path(input_folder) if input_folder else xlsx_path.parent

    print(f"\n  Processing XLSX (v3 key-value): {xlsx_path.name}")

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

        # Build key-value flat output
        md_content = sheet_to_key_value_flat(headers, rows, section_headers, sheet_images, title_rows)

        if not md_content.strip():
            continue

        md_parts.append(f"## {sheet_name}\n\n{md_content}")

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
        print("Usage: python xlsx_to_md_v3.py <xlsx_file> [output_folder]")
        sys.exit(1)

    xlsx = sys.argv[1]
    out = sys.argv[2] if len(sys.argv) > 2 else "./output_test_v3"
    convert_xlsx_to_markdown_v3(xlsx, out, input_folder=str(Path(xlsx).parent))
