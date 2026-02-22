#!/usr/bin/env python3
"""
Convert PDF files to hierarchical DOCX format.

This script:
1. Converts PDF to DOCX using pdf2docx (preserves structure, images, layout)
2. Fixes merged/stuck words (common pdf2docx issue)
3. Converts tables in DOCX to hierarchical format using Gemini

Usage:
    python pdf_to_hierarchical_docx.py input.pdf output.docx
    python pdf_to_hierarchical_docx.py input.pdf  # Output to input.docx
    python pdf_to_hierarchical_docx.py input.pdf --no-fix-spacing  # Disable spacing fix
"""

import argparse
import os
import re
import sys
import tempfile
from pathlib import Path
from typing import Optional

sys.path.insert(0, str(Path(__file__).parent))

try:
    from dotenv import load_dotenv
    env_path = Path(__file__).parent / '.env'
    if env_path.exists():
        load_dotenv(env_path)
        print(f"Loaded .env from: {env_path}")
except ImportError:
    pass

try:
    from pdf2docx import Converter
except ImportError:
    print("Error: pdf2docx not installed. Run: pip install pdf2docx")
    sys.exit(1)

from step1_to_hierarchical.docx_converter import process_docx


def fix_merged_words(text: str) -> str:
    """
    Fix merged/stuck words in text.

    Common patterns in Vietnamese and English:
    - lowercaseUppercase -> lowercase Uppercase
    - End of sentence without space: "word.Next" -> "word. Next"
    - Vietnamese diacritics stuck together
    """
    if not text:
        return text

    # Vietnamese character classes
    viet_lower = r'a-zàáảãạăằắẳẵặâầấẩẫậèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵđ'
    viet_upper = r'A-ZÀÁẢÃẠĂẰẮẲẴẶÂẦẤẨẪẬÈÉẺẼẸÊỀẾỂỄỆÌÍỈĨỊÒÓỎÕỌÔỒỐỔỖỘƠỜỚỞỠỢÙÚỦŨỤƯỪỨỬỮỰỲÝỶỸỴĐ'

    # Pattern 1: camelCase split (lowercase followed by uppercase)
    # e.g., "helloWorld" -> "hello World", "xửLý" -> "xử Lý"
    text = re.sub(f'([{viet_lower}])([{viet_upper}])', r'\1 \2', text)

    # Pattern 2: End of sentence without space
    # e.g., "word.Next" -> "word. Next"
    text = re.sub(f'([.!?])([{viet_upper}])', r'\1 \2', text)

    # Pattern 3: Colon/semicolon without space
    text = re.sub(f'([:;])([{viet_lower}{viet_upper}])', r'\1 \2', text)

    # Pattern 4: Number followed by uppercase letter (likely new word)
    # e.g., "123Abc" -> "123 Abc"
    text = re.sub(f'(\\d)([{viet_upper}][{viet_lower}])', r'\1 \2', text)

    # Pattern 5: Closing parenthesis/bracket followed by letter
    text = re.sub(f'([)\\]])([{viet_lower}{viet_upper}])', r'\1 \2', text)

    # Pattern 6: Letter followed by opening parenthesis/bracket
    text = re.sub(f'([{viet_lower}])([(\\[])', r'\1 \2', text)

    # Pattern 7: Comma without space (but not in numbers like 1,000)
    text = re.sub(f'(,)([{viet_lower}{viet_upper}])', r'\1 \2', text)

    return text


def fix_docx_spacing(docx_path: str) -> bool:
    """
    Post-process DOCX file to fix merged words.

    Returns True if any modifications were made.
    """
    from docx import Document

    doc = Document(docx_path)
    modified = False

    # Fix paragraphs
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            if run.text:
                fixed = fix_merged_words(run.text)
                if fixed != run.text:
                    run.text = fixed
                    modified = True

    # Fix tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        if run.text:
                            fixed = fix_merged_words(run.text)
                            if fixed != run.text:
                                run.text = fixed
                                modified = True

    if modified:
        doc.save(docx_path)

    return modified


def process_pdf(
    pdf_path: str,
    output_path: Optional[str] = None,
    api_key: Optional[str] = None,
    model_name: str = "gemini-2.0-flash",
    fix_spacing: bool = True
) -> str:
    pdf_path = Path(pdf_path)

    if not pdf_path.exists():
        raise FileNotFoundError(f"PDF not found: {pdf_path}")

    if output_path:
        out_path = Path(output_path)
    else:
        out_path = pdf_path.with_suffix('.docx')

    print(f"Loading: {pdf_path.name}")
    print("Step 1: Converting PDF to DOCX (preserving structure)...")

    with tempfile.NamedTemporaryFile(suffix='.docx', delete=False) as tmp:
        temp_docx_path = tmp.name

    try:
        cv = Converter(str(pdf_path))
        cv.convert(temp_docx_path)
        cv.close()
        print(f"  PDF converted to temporary DOCX")

        # Step 2: Fix merged words if enabled
        if fix_spacing:
            print("Step 2: Fixing merged/stuck words...")
            if fix_docx_spacing(temp_docx_path):
                print("  Word spacing fixed")
            else:
                print("  No spacing issues found")

        print("Step 3: Converting tables to hierarchical format...")
        result = process_docx(
            temp_docx_path,
            output_path=str(out_path),
            api_key=api_key,
            model_name=model_name
        )

        print(f"Output saved to: {out_path}")
        return str(out_path)

    finally:
        if os.path.exists(temp_docx_path):
            os.unlink(temp_docx_path)


def main():
    parser = argparse.ArgumentParser(description='Convert PDF to hierarchical DOCX')
    parser.add_argument('input', help='Input PDF file')
    parser.add_argument('output', nargs='?', help='Output DOCX file (optional)')
    parser.add_argument('--api-key', help='Gemini API key')
    parser.add_argument('--model', default='gemini-2.0-flash', help='Gemini model')
    parser.add_argument('--no-fix-spacing', action='store_true',
                        help='Disable word spacing fix (for merged words)')

    args = parser.parse_args()

    try:
        output = process_pdf(
            args.input,
            args.output,
            api_key=args.api_key,
            model_name=args.model,
            fix_spacing=not args.no_fix_spacing
        )
        print(f"Success! Output: {output}")
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__':
    main()
