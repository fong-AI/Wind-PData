#!/usr/bin/env python3
"""
Batch summarizer for Step 5: Generate project summaries.

Reads chunk JSON files from step4, groups by project, generates summaries.

Usage:
    python -m step5_summarize.batch ./output/step4_chunks --output ./output/step5_summaries
    python -m step5_summarize.batch ./output/step4_chunks --dry-run
"""

import argparse
import json
import sys
import time
from pathlib import Path
from datetime import datetime
from collections import defaultdict

sys.path.insert(0, str(Path(__file__).parent.parent))

from step5_summarize.summarizer import ProjectSummarizer


def load_chunks_by_project(chunks_dir: Path) -> dict:
    """Load all chunk files and group by project."""
    projects = defaultdict(list)

    for json_file in sorted(chunks_dir.rglob('*.json')):
        try:
            data = json.loads(json_file.read_text(encoding='utf-8'))
            project = data.get("project", json_file.stem)
            chunks = data.get("chunks", [])
            projects[project].extend(chunks)
        except Exception as e:
            print(f"Warning: Could not read {json_file}: {e}")

    return dict(projects)


def batch_summarize(
    chunks_dir: str,
    output_dir: str,
    dry_run: bool = False,
    skip_existing: bool = False,
):
    chunks_dir = Path(chunks_dir)
    output_dir = Path(output_dir)

    if not chunks_dir.exists():
        print(f"Error: Chunks directory not found: {chunks_dir}")
        sys.exit(1)

    print(f"Loading chunks from: {chunks_dir}")
    projects = load_chunks_by_project(chunks_dir)
    print(f"Found {len(projects)} projects")

    if dry_run:
        print("\n=== DRY RUN ===")
        for i, (project, chunks) in enumerate(sorted(projects.items()), 1):
            print(f"  {i}. {project} ({len(chunks)} chunks)")
        return

    output_dir.mkdir(parents=True, exist_ok=True)
    summarizer = ProjectSummarizer()

    success_count = 0
    error_count = 0
    start_time = datetime.now()

    all_summaries = {}

    for i, (project, chunks) in enumerate(sorted(projects.items()), 1):
        print(f"[{i}/{len(projects)}] {project[:60]}", end=" ... ", flush=True)

        # Skip if exists
        out_path = output_dir / f"{project}_summary.json"
        if skip_existing and out_path.exists():
            print("SKIP (exists)")
            existing = json.loads(out_path.read_text(encoding='utf-8'))
            all_summaries[project] = existing.get("summary", "")
            continue

        if not chunks:
            print("SKIP (no chunks)")
            continue

        try:
            summary = summarizer.summarize_from_chunks(project, chunks)
            print(f"OK ({len(summary)} chars)")

            result = {
                "project": project,
                "summary": summary,
                "num_chunks": len(chunks),
                "generated_at": datetime.now().isoformat(),
            }

            out_path.write_text(
                json.dumps(result, indent=2, ensure_ascii=False),
                encoding='utf-8',
            )

            all_summaries[project] = summary
            success_count += 1
            time.sleep(0.5)  # Rate limiting

        except Exception as e:
            error_count += 1
            print(f"ERROR: {e}")

    # Save combined summaries
    combined_path = output_dir / "_all_summaries.json"
    combined_path.write_text(
        json.dumps(all_summaries, indent=2, ensure_ascii=False),
        encoding='utf-8',
    )

    duration = datetime.now() - start_time
    print(f"""
{"=" * 60}
SUMMARY
{"=" * 60}
Total projects: {len(projects)}
Success: {success_count}
Errors: {error_count}
Duration: {duration}
Combined output: {combined_path}
{"=" * 60}
""")


def main():
    parser = argparse.ArgumentParser(
        description='Step 5: Batch generate project summaries'
    )
    parser.add_argument('input', help='Input directory with chunk JSON files (from step4)')
    parser.add_argument('--output', '-o', default='./output/step5_summaries',
                        help='Output directory (default: ./output/step5_summaries)')
    parser.add_argument('--dry-run', action='store_true')
    parser.add_argument('--skip-existing', action='store_true',
                        help='Skip projects that already have summaries')

    args = parser.parse_args()

    batch_summarize(
        chunks_dir=args.input,
        output_dir=args.output,
        dry_run=args.dry_run,
        skip_existing=args.skip_existing,
    )


if __name__ == '__main__':
    main()
