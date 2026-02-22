#!/usr/bin/env python3
"""
Clean markdown tables with duplicated cells (from Docling merged cells issue).

Usage:
    python clean_markdown_tables.py input.md                    # Output to input_cleaned.md
    python clean_markdown_tables.py input.md output.md          # Output to specified file
    python clean_markdown_tables.py input.md --inplace          # Overwrite original file

Can also be used as a module:
    from step3_clean.clean_tables import clean_markdown_tables
    cleaned = clean_markdown_tables(markdown_content)
"""

import argparse
import sys
from pathlib import Path


def clean_markdown_tables(content: str, remove_none_rows: bool = True, min_consecutive: int = 3) -> str:
    """
    Remove duplicate cells from markdown tables.

    Args:
        content: Markdown content with tables
        remove_none_rows: If True, remove rows that only contain "None"
        min_consecutive: Minimum consecutive duplicates to trigger cleanup (default 3).
                        Set to 2 for aggressive dedup, higher for conservative.

    Returns:
        Cleaned markdown content
    """
    lines = content.split('\n')
    result = []
    i = 0

    while i < len(lines):
        line = lines[i]

        # Check if this is a table row (not separator)
        if line.strip().startswith('|') and '---' not in line:
            cells = [c.strip() for c in line.split('|')[1:-1]]

            if cells:
                # Check if there are consecutive duplicates (merged cell pattern)
                # Only consider non-empty, non-"None" values as merged cell indicators
                has_merged_pattern = False
                consecutive_count = 1
                for j in range(1, len(cells)):
                    val = cells[j]
                    is_meaningful = val and val.lower() not in ('none', '', '-')
                    if cells[j] == cells[j-1] and is_meaningful:
                        consecutive_count += 1
                        if consecutive_count >= min_consecutive:
                            has_merged_pattern = True
                            break
                    else:
                        consecutive_count = 1

                # Skip rows that only contain "None", empty, or "-" values
                if remove_none_rows:
                    all_empty = all(c.lower() in ('none', '', '-') for c in cells)
                    if all_empty:
                        i += 1
                        continue

                # Only dedupe if merged cell pattern detected
                if has_merged_pattern:
                    unique_cells = []
                    for c in cells:
                        if c not in unique_cells:
                            unique_cells.append(c)
                else:
                    unique_cells = cells

                # Rebuild the row with unique cells
                new_line = '| ' + ' | '.join(unique_cells) + ' |'
                result.append(new_line)

                # Check if next line is separator - adjust column count
                if i + 1 < len(lines) and '---' in lines[i + 1]:
                    separator = '|' + '|'.join(['---'] * len(unique_cells)) + '|'
                    result.append(separator)
                    i += 2
                    continue

        elif '---' in line and line.strip().startswith('|'):
            # Only add separator if previous line was a table header
            if result and result[-1].startswith('|') and '---' not in result[-1]:
                cells_count = result[-1].count('|') - 1
                separator = '|' + '|'.join(['---'] * cells_count) + '|'
                result.append(separator)
        else:
            # Non-table line - keep as is
            result.append(line)

        i += 1

    # Remove excessive blank lines (keep max 1 consecutive blank line)
    cleaned_result = []
    prev_blank = False
    for line in result:
        is_blank = line.strip() == ''
        if is_blank:
            if not prev_blank:
                cleaned_result.append(line)
            prev_blank = True
        else:
            cleaned_result.append(line)
            prev_blank = False

    return '\n'.join(cleaned_result)


def process_file(input_path: str, output_path: str = None, inplace: bool = False,
                 remove_none_rows: bool = True, min_consecutive: int = 3) -> str:
    """
    Process a markdown file and clean its tables.

    Args:
        input_path: Path to input markdown file
        output_path: Path to output file (optional)
        inplace: If True, overwrite the input file
        remove_none_rows: If True, remove rows that only contain "None"
        min_consecutive: Min consecutive duplicates to trigger cleanup

    Returns:
        Path to the output file
    """
    input_path = Path(input_path)

    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found: {input_path}")

    # Read content
    content = input_path.read_text(encoding='utf-8')

    # Clean
    cleaned = clean_markdown_tables(content, remove_none_rows, min_consecutive)

    # Determine output path
    if inplace:
        out_path = input_path
    elif output_path:
        out_path = Path(output_path)
    else:
        out_path = input_path.with_stem(input_path.stem + '_cleaned')

    # Write output
    out_path.write_text(cleaned, encoding='utf-8')

    return str(out_path)


def main():
    parser = argparse.ArgumentParser(
        description='Clean markdown tables with duplicated cells from Docling'
    )
    parser.add_argument('input', help='Input markdown file')
    parser.add_argument('output', nargs='?', help='Output markdown file (optional)')
    parser.add_argument('--inplace', '-i', action='store_true',
                        help='Overwrite input file')
    parser.add_argument('--keep-none', action='store_true',
                        help='Keep rows that only contain "None"')
    parser.add_argument('--min-consecutive', type=int, default=3,
                        help='Min consecutive duplicates to trigger cleanup (default: 3)')

    args = parser.parse_args()

    if args.inplace and args.output:
        print("Error: Cannot use both --inplace and output file", file=sys.stderr)
        sys.exit(1)

    try:
        output = process_file(
            args.input,
            args.output,
            args.inplace,
            remove_none_rows=not args.keep_none,
            min_consecutive=args.min_consecutive
        )
        print(f"Cleaned: {args.input} -> {output}")
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__':
    main()
