#!/usr/bin/env python3
"""
Batch cleaner for Step 3: Clean and fix markdown files.

Runs all cleaning steps sequentially:
1. Clean duplicate cells in markdown tables
2. Fix excessively long lines

Usage:
    python -m step3_clean.batch /path/to/markdown_files --output ./output/step3_cleaned
    python -m step3_clean.batch /path/to/markdown_files --inplace
    python -m step3_clean.batch /path/to/markdown_files --dry-run
"""

import argparse
import html
import shutil
import sys
from pathlib import Path
from datetime import datetime

sys.path.insert(0, str(Path(__file__).parent.parent))

from step3_clean.clean_tables import clean_markdown_tables
from step3_clean.fix_long_lines import fix_long_lines
from step3_clean.fix_links import fix_markdown_links


def find_md_files(directory: Path) -> list:
    """Find all markdown files recursively."""
    files = list(directory.rglob('*.md'))
    return sorted(files)


def batch_clean(
    input_dir: str,
    output_dir: str,
    inplace: bool = False,
    dry_run: bool = False,
):
    input_dir = Path(input_dir)
    output_dir = Path(output_dir)

    if not input_dir.exists():
        print(f"Error: Input directory not found: {input_dir}")
        sys.exit(1)

    md_files = find_md_files(input_dir)
    print(f"Found {len(md_files)} markdown files to clean")

    if dry_run:
        print("\n=== DRY RUN ===")
        for i, f in enumerate(md_files[:30], 1):
            print(f"  {i}. {f.relative_to(input_dir)}")
        if len(md_files) > 30:
            print(f"  ... and {len(md_files) - 30} more")
        return

    if not inplace:
        output_dir.mkdir(parents=True, exist_ok=True)

    success_count = 0
    error_count = 0
    start_time = datetime.now()

    for i, md_path in enumerate(md_files, 1):
        relative = md_path.relative_to(input_dir)
        print(f"[{i}/{len(md_files)}] {relative}", end=" ... ")

        try:
            content = md_path.read_text(encoding='utf-8')
            original_len = len(content)

            # Step 1: Clean HTML entities (&amp; -> &, etc.)
            content = html.unescape(content)

            # Step 2: Clean duplicate table cells
            content = clean_markdown_tables(content)

            # Step 3: Fix long lines
            content = fix_long_lines(content)

            # Step 4: Fix markdown links (display text != actual URL)
            content = fix_markdown_links(content)

            changed = len(content) != original_len

            if inplace:
                if changed:
                    md_path.write_text(content, encoding='utf-8')
                    print("CLEANED (inplace)")
                else:
                    print("OK (no changes)")
            else:
                out_path = output_dir / relative
                out_path.parent.mkdir(parents=True, exist_ok=True)
                out_path.write_text(content, encoding='utf-8')
                print("CLEANED" if changed else "COPIED")

            success_count += 1

        except Exception as e:
            error_count += 1
            print(f"ERROR: {e}")

    duration = datetime.now() - start_time
    print(f"""
{"=" * 60}
SUMMARY
{"=" * 60}
Total files: {len(md_files)}
Success: {success_count}
Errors: {error_count}
Duration: {duration}
{"=" * 60}
""")


def main():
    parser = argparse.ArgumentParser(
        description='Step 3: Batch clean and fix markdown files'
    )
    parser.add_argument('input', help='Input directory with markdown files')
    parser.add_argument('--output', '-o', default='./output/step3_cleaned',
                        help='Output directory (default: ./output/step3_cleaned)')
    parser.add_argument('--inplace', action='store_true',
                        help='Modify files in place instead of writing to output')
    parser.add_argument('--dry-run', action='store_true')

    args = parser.parse_args()

    batch_clean(
        input_dir=args.input,
        output_dir=args.output,
        inplace=args.inplace,
        dry_run=args.dry_run,
    )


if __name__ == '__main__':
    main()
