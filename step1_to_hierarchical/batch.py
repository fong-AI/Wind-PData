#!/usr/bin/env python3
"""
Unified batch converter for Step 1: Convert documents to Hierarchical DOCX.

Supports: DOCX, PPTX, PDF, XLSX
Replaces all old batch_convert_*.py scripts.

Usage:
    python -m step1_to_hierarchical.batch /path/to/input --output ./output/step1_hierarchical_docx
    python -m step1_to_hierarchical.batch /path/to/input --folder-range 340-1110
    python -m step1_to_hierarchical.batch /path/to/input --file-types docx,pptx
    python -m step1_to_hierarchical.batch /path/to/input --dry-run
"""

import argparse
import os
import re
import sys
import time
from pathlib import Path
from datetime import datetime

sys.path.insert(0, str(Path(__file__).parent.parent))

from step1_to_hierarchical.docx_converter import process_docx
from step1_to_hierarchical.pptx_converter import process_pptx
from step1_to_hierarchical.pdf_converter import process_pdf
from step1_to_hierarchical.xlsx_converter import process_xlsx

CONVERTERS = {
    '.docx': process_docx,
    '.pptx': process_pptx,
    '.pdf': process_pdf,
    '.xlsx': process_xlsx,
}


def find_files(directory: Path, file_types: list, folder_range: tuple = None) -> list:
    """Find all target files, optionally filtered by folder number range."""
    all_files = []

    if folder_range:
        low, high = folder_range
        for folder in sorted(directory.iterdir()):
            if not folder.is_dir():
                continue
            match = re.match(r'^(\d+)', folder.name)
            if match and low <= int(match.group(1)) <= high:
                for ext in file_types:
                    files = list(folder.rglob(f'*{ext}'))
                    files = [f for f in files if not f.name.startswith('~$')]
                    all_files.extend(files)
    else:
        for ext in file_types:
            files = list(directory.rglob(f'*{ext}'))
            files = [f for f in files if not f.name.startswith('~$')]
            all_files.extend(files)

    return sorted(all_files)


def batch_convert(
    input_dir: str,
    output_dir: str,
    file_types: list = None,
    folder_range: tuple = None,
    dry_run: bool = False,
    overwrite_original: bool = False,
):
    """
    Batch convert documents to hierarchical DOCX format.

    Args:
        input_dir: Directory containing source documents
        output_dir: Directory to save converted DOCX files
        file_types: List of extensions to process (default: all supported)
        folder_range: Tuple (low, high) to filter folder numbers
        dry_run: Preview only, don't process
        overwrite_original: If True, overwrite original files instead of writing to output_dir
    """
    input_dir = Path(input_dir)
    output_dir = Path(output_dir)

    if not input_dir.exists():
        print(f"Error: Input directory not found: {input_dir}")
        sys.exit(1)

    if file_types is None:
        file_types = list(CONVERTERS.keys())

    files = find_files(input_dir, file_types, folder_range)
    print(f"Found {len(files)} files to process")

    if folder_range:
        print(f"Folder range: {folder_range[0]}-{folder_range[1]}")
    print(f"File types: {', '.join(file_types)}")

    if dry_run:
        print("\n=== DRY RUN ===")
        for i, f in enumerate(files[:30], 1):
            rel = f.relative_to(input_dir)
            print(f"  {i}. [{f.suffix}] {rel}")
        if len(files) > 30:
            print(f"  ... and {len(files) - 30} more")
        return

    output_dir.mkdir(parents=True, exist_ok=True)
    log_path = output_dir / "conversion_log.txt"

    success_count = 0
    error_count = 0
    start_time = datetime.now()

    with open(log_path, 'w', encoding='utf-8') as log:
        log.write(f"Batch conversion started: {start_time}\n")
        log.write(f"Input: {input_dir}\n")
        log.write(f"Output: {output_dir}\n")
        log.write(f"Total files: {len(files)}\n")
        log.write("=" * 60 + "\n\n")

        for i, file_path in enumerate(files, 1):
            relative = file_path.relative_to(input_dir)
            print(f"\n[{i}/{len(files)}] [{file_path.suffix}] {relative}")

            converter = CONVERTERS.get(file_path.suffix.lower())
            if not converter:
                print(f"  Skipping: unsupported type {file_path.suffix}")
                continue

            # Determine output path
            if overwrite_original:
                if file_path.suffix.lower() == '.docx':
                    out_path = str(file_path)
                else:
                    out_path = str(file_path.with_suffix('.docx'))
            else:
                out_relative = relative.with_suffix('.docx')
                out_path = str(output_dir / out_relative)
                Path(out_path).parent.mkdir(parents=True, exist_ok=True)

            try:
                converter(str(file_path), output_path=out_path)
                success_count += 1
                log.write(f"[OK] {relative}\n")
                log.flush()

                if i < len(files):
                    time.sleep(0.5)

            except Exception as e:
                error_count += 1
                error_msg = str(e)[:200]
                print(f"  ERROR: {error_msg}")
                log.write(f"[ERROR] {relative}: {error_msg}\n")
                log.flush()

        duration = datetime.now() - start_time
        summary = f"""
{"=" * 60}
SUMMARY
{"=" * 60}
Total files: {len(files)}
Success: {success_count}
Errors: {error_count}
Duration: {duration}
{"=" * 60}
"""
        print(summary)
        log.write(summary)

    print(f"Log saved to: {log_path}")


def main():
    parser = argparse.ArgumentParser(
        description='Step 1: Batch convert documents to hierarchical DOCX'
    )
    parser.add_argument('input', help='Input directory containing documents')
    parser.add_argument('--output', '-o', default='./output/step1_hierarchical_docx',
                        help='Output directory (default: ./output/step1_hierarchical_docx)')
    parser.add_argument('--file-types', '-t', default='docx,pptx,pdf,xlsx',
                        help='Comma-separated file types (default: docx,pptx,pdf,xlsx)')
    parser.add_argument('--folder-range', '-r',
                        help='Folder number range, e.g. 340-1110')
    parser.add_argument('--dry-run', action='store_true',
                        help='Preview files without processing')
    parser.add_argument('--overwrite', action='store_true',
                        help='Overwrite original files instead of writing to output dir')

    args = parser.parse_args()

    file_types = [f'.{t.strip().lstrip(".")}' for t in args.file_types.split(',')]

    folder_range = None
    if args.folder_range:
        parts = args.folder_range.split('-')
        folder_range = (int(parts[0]), int(parts[1]))

    batch_convert(
        input_dir=args.input,
        output_dir=args.output,
        file_types=file_types,
        folder_range=folder_range,
        dry_run=args.dry_run,
        overwrite_original=args.overwrite,
    )


if __name__ == '__main__':
    main()
