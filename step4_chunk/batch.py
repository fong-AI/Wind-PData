#!/usr/bin/env python3
"""
Batch chunker for Step 4: Chunk markdown files for RAG.

Usage:
    python -m step4_chunk.batch /path/to/markdown_files --output ./output/step4_chunks
    python -m step4_chunk.batch /path/to/markdown_files --chunk-size 2000 --overlap 200
    python -m step4_chunk.batch /path/to/markdown_files --dry-run
"""

import argparse
import json
import sys
from pathlib import Path
from datetime import datetime

sys.path.insert(0, str(Path(__file__).parent.parent))

from step4_chunk.chunker import MarkdownChunker


def find_md_files(directory: Path) -> list:
    return sorted(directory.rglob('*.md'))


def extract_project_name(file_path: Path, base_dir: Path) -> str:
    """Extract project name from relative path (first directory component)."""
    relative = file_path.relative_to(base_dir)
    parts = relative.parts
    if len(parts) > 1:
        return parts[0]
    return file_path.stem


def batch_chunk(
    input_dir: str,
    output_dir: str,
    chunk_size: int = 2000,
    overlap: int = 200,
    dry_run: bool = False,
):
    input_dir = Path(input_dir)
    output_dir = Path(output_dir)

    if not input_dir.exists():
        print(f"Error: Input directory not found: {input_dir}")
        sys.exit(1)

    md_files = find_md_files(input_dir)
    print(f"Found {len(md_files)} markdown files to chunk")

    if dry_run:
        print("\n=== DRY RUN ===")
        for i, f in enumerate(md_files[:30], 1):
            print(f"  {i}. {f.relative_to(input_dir)}")
        if len(md_files) > 30:
            print(f"  ... and {len(md_files) - 30} more")
        return

    output_dir.mkdir(parents=True, exist_ok=True)
    chunker = MarkdownChunker(chunk_size=chunk_size, overlap=overlap)

    total_chunks = 0
    success_count = 0
    error_count = 0
    start_time = datetime.now()

    for i, md_path in enumerate(md_files, 1):
        relative = md_path.relative_to(input_dir)
        project = extract_project_name(md_path, input_dir)
        doc_title = md_path.stem

        print(f"[{i}/{len(md_files)}] {relative}", end=" ... ")

        try:
            content = md_path.read_text(encoding='utf-8')
            chunks = chunker.chunk_with_context(
                content,
                document_title=doc_title,
                add_context=True,
            )

            # Save chunks as JSON
            out_path = output_dir / relative.with_suffix('.json')
            out_path.parent.mkdir(parents=True, exist_ok=True)

            result = {
                "source": str(relative),
                "project": project,
                "document_title": doc_title,
                "total_chunks": len(chunks),
                "chunk_size": chunk_size,
                "overlap": overlap,
                "chunks": chunks,
            }

            out_path.write_text(
                json.dumps(result, indent=2, ensure_ascii=False),
                encoding='utf-8',
            )

            total_chunks += len(chunks)
            success_count += 1
            print(f"{len(chunks)} chunks")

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
Total chunks: {total_chunks}
Avg chunks/file: {total_chunks / max(success_count, 1):.1f}
Duration: {duration}
{"=" * 60}
""")


def main():
    parser = argparse.ArgumentParser(
        description='Step 4: Batch chunk markdown files for RAG'
    )
    parser.add_argument('input', help='Input directory with markdown files')
    parser.add_argument('--output', '-o', default='./output/step4_chunks',
                        help='Output directory (default: ./output/step4_chunks)')
    parser.add_argument('--chunk-size', type=int, default=2000,
                        help='Characters per chunk (default: 2000)')
    parser.add_argument('--overlap', type=int, default=200,
                        help='Overlap between chunks (default: 200)')
    parser.add_argument('--dry-run', action='store_true')

    args = parser.parse_args()

    batch_chunk(
        input_dir=args.input,
        output_dir=args.output,
        chunk_size=args.chunk_size,
        overlap=args.overlap,
        dry_run=args.dry_run,
    )


if __name__ == '__main__':
    main()
