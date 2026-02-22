#!/usr/bin/env python3
"""
Pipeline Orchestrator - Tiền xử lí Data cho AI Knowledge Hub.

Chạy tuần tự 5 bước tiền xử lí data:
  Step 1: Convert documents (DOCX/PPTX/PDF/XLSX) → Hierarchical DOCX
  Step 2: Hierarchical DOCX → Markdown with image links
  Step 3: Clean & fix markdown (tables, long lines)
  Step 4: Chunk markdown for RAG (protect image links)
  Step 5: Generate project summaries (GPT via DeepBricks)

Usage:
    # Chạy tất cả steps
    python run_pipeline.py --input /path/to/data --all

    # Chạy 1 step cụ thể
    python run_pipeline.py --input /path/to/data --step 1
    python run_pipeline.py --input /path/to/data --step 4 --step-input ./output/step3_cleaned

    # Chạy range steps
    python run_pipeline.py --input /path/to/data --step 1-3

    # Filter theo folder range
    python run_pipeline.py --input /path/to/data --all --folder-range 340-1110

    # Preview
    python run_pipeline.py --input /path/to/data --all --dry-run

Environment:
    DEEPBRICKS_API_KEY: Required for step 1 and step 5
    See .env.example for all options
"""

import argparse
import os
import sys
import subprocess
from pathlib import Path
from datetime import datetime

try:
    from dotenv import load_dotenv
    load_dotenv(Path(__file__).parent / '.env')
except ImportError:
    pass


BASE_DIR = Path(__file__).parent
OUTPUT_DIR = BASE_DIR / "output"

STEPS = {
    1: {
        "name": "Convert to Hierarchical DOCX",
        "module": "step1_to_hierarchical.batch",
        "input_from": None,  # uses --input directly
        "output_subdir": "step1_hierarchical_docx",
    },
    2: {
        "name": "Convert to Markdown + Images",
        "module": "step2_to_markdown.batch",
        "input_from": 1,
        "output_subdir": "step2_markdown",
    },
    3: {
        "name": "Clean & Fix Markdown",
        "module": "step3_clean.batch",
        "input_from": 2,
        "output_subdir": "step3_cleaned",
    },
    4: {
        "name": "Chunk for RAG",
        "module": "step4_chunk.batch",
        "input_from": 3,
        "output_subdir": "step4_chunks",
    },
    5: {
        "name": "Generate Summaries",
        "module": "step5_summarize.batch",
        "input_from": 4,
        "output_subdir": "step5_summaries",
    },
}


def parse_step_range(step_str: str) -> list:
    """Parse step argument: '1', '1-3', '2-5', etc."""
    if '-' in step_str:
        parts = step_str.split('-')
        return list(range(int(parts[0]), int(parts[1]) + 1))
    return [int(step_str)]


def get_step_input(step_num: int, user_input: str, step_input_override: str = None) -> str:
    """Determine input directory for a step."""
    if step_input_override:
        return step_input_override

    step_config = STEPS[step_num]
    prev_step = step_config["input_from"]

    if prev_step is None:
        # Step 1 uses the original input directory
        return user_input

    # Use previous step's output
    prev_output = OUTPUT_DIR / STEPS[prev_step]["output_subdir"]
    if prev_output.exists() and any(prev_output.iterdir()):
        return str(prev_output)

    # Fallback: if previous step output doesn't exist, use original input
    print(f"  Warning: Previous step output not found at {prev_output}")
    print(f"  Using original input: {user_input}")
    return user_input


def get_step_output(step_num: int, output_base: str = None) -> str:
    """Get output directory for a step."""
    base = Path(output_base) if output_base else OUTPUT_DIR
    return str(base / STEPS[step_num]["output_subdir"])


def run_step(
    step_num: int,
    input_dir: str,
    output_dir: str,
    folder_range: str = None,
    dry_run: bool = False,
    extra_args: list = None,
):
    """Run a single pipeline step."""
    step_config = STEPS[step_num]
    module = step_config["module"]

    print(f"\n{'=' * 60}")
    print(f"STEP {step_num}: {step_config['name']}")
    print(f"{'=' * 60}")
    print(f"  Input:  {input_dir}")
    print(f"  Output: {output_dir}")

    cmd = [
        sys.executable, "-X", "utf8", "-m", module,
        input_dir,
        "--output", output_dir,
    ]

    if folder_range and step_num in (1, 2):
        cmd.extend(["--folder-range", folder_range])

    if dry_run:
        cmd.append("--dry-run")

    if extra_args:
        cmd.extend(extra_args)

    start_time = datetime.now()
    result = subprocess.run(cmd, cwd=str(BASE_DIR))
    duration = datetime.now() - start_time

    if result.returncode != 0:
        print(f"\n  Step {step_num} FAILED (exit code {result.returncode})")
        return False

    print(f"\n  Step {step_num} completed in {duration}")
    return True


def main():
    parser = argparse.ArgumentParser(
        description='Pipeline Orchestrator - Tiền xử lí Data',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Steps:
  1  Convert documents → Hierarchical DOCX (GPT via DeepBricks)
  2  Hierarchical DOCX → Markdown + Images
  3  Clean & Fix Markdown
  4  Chunk Markdown for RAG
  5  Generate Project Summaries (GPT via DeepBricks)

Examples:
  %(prog)s --input /data --all
  %(prog)s --input /data --step 1
  %(prog)s --input /data --step 1-3 --folder-range 340-1110
  %(prog)s --input /data --step 4 --step-input ./output/step3_cleaned
        """
    )
    parser.add_argument('--input', '-i', required=True,
                        help='Input directory containing source documents')
    parser.add_argument('--output', '-o', default=None,
                        help='Base output directory (default: ./output)')
    parser.add_argument('--step', '-s',
                        help='Step(s) to run: 1, 2, 1-3, etc.')
    parser.add_argument('--all', '-a', action='store_true',
                        help='Run all steps 1-5')
    parser.add_argument('--step-input',
                        help='Override input directory for the specified step')
    parser.add_argument('--folder-range', '-r',
                        help='Folder number range for step 1, e.g. 340-1110')
    parser.add_argument('--dry-run', action='store_true',
                        help='Preview files without processing')
    parser.add_argument('--chunk-size', type=int, default=2000,
                        help='Chunk size for step 4 (default: 2000)')
    parser.add_argument('--chunk-overlap', type=int, default=200,
                        help='Chunk overlap for step 4 (default: 200)')

    args = parser.parse_args()

    if not args.step and not args.all:
        parser.error("Specify --step N or --all")

    if args.output:
        global OUTPUT_DIR
        OUTPUT_DIR = Path(args.output)

    # Determine which steps to run
    if args.all:
        steps_to_run = [1, 2, 3, 4, 5]
    else:
        steps_to_run = parse_step_range(args.step)

    print(f"Pipeline: Steps {steps_to_run}")
    print(f"Input: {args.input}")
    print(f"Output base: {OUTPUT_DIR}")
    if args.dry_run:
        print("MODE: DRY RUN")

    overall_start = datetime.now()
    results = {}

    for step_num in steps_to_run:
        if step_num not in STEPS:
            print(f"Unknown step: {step_num}")
            continue

        step_input = get_step_input(
            step_num, args.input,
            args.step_input if len(steps_to_run) == 1 else None,
        )
        step_output = get_step_output(step_num)

        # Extra args for specific steps
        extra_args = []
        if step_num == 1:
            # Step 1: skip XLSX files (they go directly to step2 v2)
            extra_args.extend(["--file-types", "docx,pptx,pdf"])
        elif step_num == 2:
            # Step 2: XLSX files come from original input, not step1 output
            extra_args.extend(["--xlsx-input", args.input])
            # Step 2: Use original DOCX for better image positioning
            extra_args.extend(["--docx-original-input", args.input])
        elif step_num == 4:
            extra_args.extend(["--chunk-size", str(args.chunk_size)])
            extra_args.extend(["--overlap", str(args.chunk_overlap)])

        success = run_step(
            step_num=step_num,
            input_dir=step_input,
            output_dir=step_output,
            folder_range=args.folder_range,
            dry_run=args.dry_run,
            extra_args=extra_args,
        )

        results[step_num] = success
        if not success and not args.dry_run:
            print(f"\nPipeline stopped at step {step_num} due to error.")
            break

    # Final summary
    overall_duration = datetime.now() - overall_start
    print(f"\n{'=' * 60}")
    print(f"PIPELINE COMPLETE")
    print(f"{'=' * 60}")
    for step_num, success in results.items():
        status = "OK" if success else "FAILED"
        print(f"  Step {step_num} ({STEPS[step_num]['name']}): {status}")
    print(f"  Total duration: {overall_duration}")
    print(f"{'=' * 60}")


if __name__ == '__main__':
    main()
