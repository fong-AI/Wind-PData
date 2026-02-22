#!/usr/bin/env python3
"""
Batch converter for Step 2: Convert DOCX/XLSX to Markdown with image links.

Input: DOCX files (output from Step 1) → Markdown + image extraction
       XLSX files → Markdown

Usage:
    python -m step2_to_markdown.batch /path/to/docx_files --output ./output/step2_markdown
    python -m step2_to_markdown.batch /path/to/docx_files --folder-range 340-1110
    python -m step2_to_markdown.batch /path/to/docx_files --dry-run
"""

import argparse
import json
import re
import sys
from pathlib import Path
from datetime import datetime
from concurrent.futures import ProcessPoolExecutor, as_completed
import multiprocessing

sys.path.insert(0, str(Path(__file__).parent.parent))

from step2_to_markdown.docx_to_md import convert_docx_to_markdown_with_images
from step2_to_markdown.xlsx_to_md_v3 import convert_xlsx_to_markdown_v3
from step2_to_markdown.pptx_to_md import convert_pptx_to_markdown
from step2_to_markdown.pdf_to_md import convert_pdf_to_markdown


def _convert_single_file(args_tuple):
    """Worker function for multiprocessing. Converts a single file.
    Returns (relative_path, success, error_msg)."""
    file_path, out_folder, ext, original_path, base_dir_str, relative = args_tuple
    file_path = Path(file_path)
    out_folder = Path(out_folder)
    base_dir = Path(base_dir_str) if base_dir_str else None

    try:
        if ext == '.docx':
            convert_docx_to_markdown_with_images(
                str(file_path), str(out_folder),
                original_docx_path=original_path,
            )
        elif ext == '.xlsx':
            convert_xlsx_to_markdown_v3(
                str(file_path), str(out_folder),
                input_folder=str(file_path.parent),
            )
        elif ext in ('.pptx', '.ppt'):
            convert_pptx_to_markdown(
                str(file_path), str(out_folder),
                base_folder=str(base_dir) if base_dir else None,
            )
        elif ext == '.pdf':
            convert_pdf_to_markdown(
                str(file_path), str(out_folder),
                base_folder=str(base_dir) if base_dir else None,
            )
        return (relative, True, None)
    except Exception as e:
        return (relative, False, str(e)[:200])


def find_files(directory: Path, folder_range: tuple = None,
               extensions: list = None) -> list:
    """Find files with given extensions to convert."""
    if extensions is None:
        extensions = ['.docx', '.xlsx']
    all_files = []

    if folder_range:
        low, high = folder_range
        for folder in sorted(directory.iterdir()):
            if not folder.is_dir():
                continue
            match = re.match(r'^(\d+)', folder.name)
            if match and low <= int(match.group(1)) <= high:
                for ext in extensions:
                    files = list(folder.rglob(f'*{ext}'))
                    files = [f for f in files if not f.name.startswith('~$')]
                    all_files.extend(files)
    else:
        for ext in extensions:
            files = list(directory.rglob(f'*{ext}'))
            files = [f for f in files if not f.name.startswith('~$')]
            all_files.extend(files)

    return sorted(all_files)


def batch_convert(
    input_dir: str,
    output_dir: str,
    folder_range: tuple = None,
    dry_run: bool = False,
    processed_log: str = None,
    xlsx_input_dir: str = None,
    docx_original_dir: str = None,
    workers: int = 1,
):
    input_dir = Path(input_dir)
    output_dir = Path(output_dir)

    if not input_dir.exists():
        print(f"Error: Input directory not found: {input_dir}")
        sys.exit(1)

    # DOCX files from input_dir (step1 output or original)
    files = find_files(input_dir, folder_range, extensions=['.docx'])

    # XLSX files from separate dir (original input, skipping step1)
    xlsx_dir = Path(xlsx_input_dir) if xlsx_input_dir else input_dir
    xlsx_files = find_files(xlsx_dir, folder_range, extensions=['.xlsx'])
    files.extend(xlsx_files)

    # PPTX and PDF files from original input (skip step1)
    pptx_pdf_dir = Path(xlsx_input_dir) if xlsx_input_dir else input_dir
    pptx_files = find_files(pptx_pdf_dir, folder_range, extensions=['.pptx', '.ppt'])
    pdf_files = find_files(pptx_pdf_dir, folder_range, extensions=['.pdf'])
    files.extend(pptx_files)
    files.extend(pdf_files)
    files.sort()

    print(f"Found {len(files)} files to convert to markdown")
    if xlsx_input_dir:
        print(f"  XLSX source: {xlsx_input_dir} ({len(xlsx_files)} files)")
    if pptx_files:
        print(f"  PPTX files: {len(pptx_files)}")
    if pdf_files:
        print(f"  PDF files: {len(pdf_files)}")

    if dry_run:
        print("\n=== DRY RUN ===")
        for i, f in enumerate(files[:30], 1):
            base = xlsx_dir if f.suffix.lower() in ('.xlsx', '.pptx', '.ppt', '.pdf') and xlsx_input_dir else input_dir
            print(f"  {i}. [{f.suffix}] {f.relative_to(base)}")
        if len(files) > 30:
            print(f"  ... and {len(files) - 30} more")
        return

    output_dir.mkdir(parents=True, exist_ok=True)

    # Load processed log to skip already-done files
    log_path = Path(processed_log) if processed_log else output_dir / "processed_files.json"
    processed = {}
    if log_path.exists():
        processed = json.loads(log_path.read_text(encoding='utf-8'))

    success_count = 0
    error_count = 0
    skip_count = 0
    start_time = datetime.now()

    # Build task list (skip already processed)
    tasks = []
    for file_path in files:
        if file_path.suffix.lower() in ('.xlsx', '.pptx', '.ppt', '.pdf') and xlsx_input_dir:
            base_dir = Path(xlsx_input_dir)
        else:
            base_dir = input_dir
        relative = str(file_path.relative_to(base_dir))

        if relative in processed and processed[relative].get('success'):
            print(f"  Skipping (already processed): {relative}")
            skip_count += 1
            continue

        out_folder = output_dir / Path(relative).parent
        ext = file_path.suffix.lower()

        original_path = None
        if ext == '.docx' and docx_original_dir:
            candidate = Path(docx_original_dir) / relative
            if candidate.exists():
                original_path = str(candidate)

        tasks.append((
            str(file_path),
            str(out_folder),
            ext,
            original_path,
            str(base_dir),
            relative,
        ))

    total = len(tasks) + skip_count
    print(f"\nProcessing {len(tasks)} files ({skip_count} skipped) with {workers} workers...\n")

    if workers <= 1:
        # Sequential mode (original behavior)
        for i, task in enumerate(tasks, 1):
            relative = task[-1]
            print(f"\n[{skip_count + i}/{total}] {relative}")
            rel, ok, err = _convert_single_file(task)
            if ok:
                success_count += 1
                processed[rel] = {'success': True, 'processed_at': datetime.now().isoformat()}
            else:
                error_count += 1
                print(f"  ERROR: {err}")
                processed[rel] = {'success': False, 'error': err, 'processed_at': datetime.now().isoformat()}
            if i % 10 == 0:
                log_path.write_text(json.dumps(processed, indent=2, ensure_ascii=False), encoding='utf-8')
    else:
        # Parallel mode
        done_count = 0
        with ProcessPoolExecutor(max_workers=workers) as executor:
            future_to_rel = {}
            for task in tasks:
                future = executor.submit(_convert_single_file, task)
                future_to_rel[future] = task[-1]

            for future in as_completed(future_to_rel):
                done_count += 1
                rel = future_to_rel[future]
                try:
                    _, ok, err = future.result()
                    if ok:
                        success_count += 1
                        processed[rel] = {'success': True, 'processed_at': datetime.now().isoformat()}
                        print(f"  [{skip_count + done_count}/{total}] OK: {rel}")
                    else:
                        error_count += 1
                        processed[rel] = {'success': False, 'error': err, 'processed_at': datetime.now().isoformat()}
                        print(f"  [{skip_count + done_count}/{total}] ERROR: {rel} - {err}")
                except Exception as e:
                    error_count += 1
                    err = str(e)[:200]
                    processed[rel] = {'success': False, 'error': err, 'processed_at': datetime.now().isoformat()}
                    print(f"  [{skip_count + done_count}/{total}] ERROR: {rel} - {err}")

                if done_count % 10 == 0:
                    log_path.write_text(json.dumps(processed, indent=2, ensure_ascii=False), encoding='utf-8')

    # Final save
    log_path.write_text(json.dumps(processed, indent=2, ensure_ascii=False), encoding='utf-8')

    duration = datetime.now() - start_time
    print(f"""
{"=" * 60}
SUMMARY
{"=" * 60}
Total files: {len(files)}
Success: {success_count}
Errors: {error_count}
Skipped: {skip_count}
Duration: {duration}
{"=" * 60}
""")


def main():
    parser = argparse.ArgumentParser(
        description='Step 2: Batch convert DOCX/XLSX to Markdown with images'
    )
    parser.add_argument('input', help='Input directory (DOCX/XLSX files)')
    parser.add_argument('--output', '-o', default='./output/step2_markdown',
                        help='Output directory (default: ./output/step2_markdown)')
    parser.add_argument('--folder-range', '-r',
                        help='Folder number range, e.g. 340-1110')
    parser.add_argument('--dry-run', action='store_true')
    parser.add_argument('--processed-log', help='Path to processed files JSON log')
    parser.add_argument('--xlsx-input',
                        help='Separate input dir for XLSX files (skip step1)')
    parser.add_argument('--docx-original-input',
                        help='Original DOCX dir (before step1) for better image positioning')
    default_workers = min(4, multiprocessing.cpu_count())
    parser.add_argument('--workers', '-w', type=int, default=default_workers,
                        help=f'Number of parallel workers (default: {default_workers})')

    args = parser.parse_args()

    folder_range = None
    if args.folder_range:
        parts = args.folder_range.split('-')
        folder_range = (int(parts[0]), int(parts[1]))

    batch_convert(
        input_dir=args.input,
        output_dir=args.output,
        folder_range=folder_range,
        dry_run=args.dry_run,
        processed_log=args.processed_log,
        xlsx_input_dir=args.xlsx_input,
        docx_original_dir=args.docx_original_input,
        workers=args.workers,
    )


if __name__ == '__main__':
    main()
