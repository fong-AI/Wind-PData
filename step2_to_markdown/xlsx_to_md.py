#!/usr/bin/env python3
"""
Convert XLSX files to Markdown using Docling with actual image hyperlinks.
Extract images and replace placeholders with real HTTPS URLs for RAG.
Optionally OCR images using LightOnOCR-2-1B for text extraction.
"""
import os
import json
import re
from pathlib import Path
from datetime import datetime
from dotenv import load_dotenv
from step2_to_markdown.docling_patches import apply_patches
apply_patches()  # Fix Docling paragraph absorption before importing converter
from docling.document_converter import DocumentConverter
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as OpenpyxlImage

SCRIPT_DIR = Path(__file__).parent
load_dotenv(SCRIPT_DIR / ".env")

INPUT_FOLDER = os.getenv("INPUT_FOLDER", "/home/phong/PROJECT/ai-knowledge-hub/data/data_process")
OUTPUT_MD_FOLDER = os.getenv("OUTPUT_MD_FOLDER_XLSX", "output_markdown_xlsx")
OUTPUT_IMAGE_FOLDER = os.getenv("OUTPUT_FOLDER", "output")
IMAGE_FOLDER = os.getenv("IMAGE_FOLDER", "images")
PROCESSED_LOG_FILE = "processed_xlsx_to_md_with_images.json"

# HTTPS Local Server Configuration
LOCAL_SERVER_URL = os.getenv("LOCAL_SERVER_URL", "https://localhost:8443")
LOCAL_IMAGE_PATH = os.getenv("LOCAL_IMAGE_PATH", "images")

# OCR Configuration - OCR text from images
USE_IMAGE_OCR = os.getenv("USE_IMAGE_OCR", "true").lower() == "true"

# Lazy load OCR service
_ocr_service = None


def get_ocr_service():
    """Lazy load LightOnOCR service"""
    global _ocr_service
    if _ocr_service is None and USE_IMAGE_OCR:
        try:
            from utils.ocr_service import ocr_image, is_available
            if is_available():
                _ocr_service = ocr_image
                print("  LightOnOCR: Enabled for image text extraction")
            else:
                print("  LightOnOCR: Dependencies not installed, skipping image OCR")
        except ImportError:
            print("  LightOnOCR: Service not found, skipping image OCR")
    return _ocr_service


def ensure_folders():
    """Tạo các thư mục cần thiết"""
    Path(OUTPUT_MD_FOLDER).mkdir(parents=True, exist_ok=True)
    Path(OUTPUT_IMAGE_FOLDER, IMAGE_FOLDER).mkdir(parents=True, exist_ok=True)
    print(f"Input: {Path(INPUT_FOLDER).absolute()}")
    print(f"Output Markdown: {Path(OUTPUT_MD_FOLDER).absolute()}")
    print(f"Output Images: {Path(OUTPUT_IMAGE_FOLDER, IMAGE_FOLDER).absolute()}")


def load_processed_files():
    """Load danh sách file đã xử lý"""
    if os.path.exists(PROCESSED_LOG_FILE):
        with open(PROCESSED_LOG_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}


def save_processed_files(processed_files):
    """Lưu danh sách file đã xử lý"""
    with open(PROCESSED_LOG_FILE, "w", encoding="utf-8") as f:
        json.dump(processed_files, f, indent=2, ensure_ascii=False)


def scan_xlsx_files(limit=None):
    """Scan file XLSX trong INPUT_FOLDER"""
    files = [p for p in Path(INPUT_FOLDER).rglob("*.xlsx") if not p.name.startswith("~$")]
    if limit:
        files = files[:limit]
    return files


def normalize_folder_name(name):
    """Chuẩn hóa tên folder: thay space bằng - và gộp nhiều dấu - liên tiếp"""
    result = name.replace(" ", "-")
    result = re.sub(r'-+', '-', result)
    result = result.strip('-')
    return result


def get_relative_path(xlsx_path):
    """Lấy relative path từ INPUT_FOLDER, giữ nguyên cấu trúc folder"""
    try:
        rel_path = xlsx_path.relative_to(Path(INPUT_FOLDER))
        parent_path = rel_path.parent
        xlsx_name = normalize_folder_name(xlsx_path.stem)

        if parent_path == Path("."):
            return xlsx_name
        else:
            full_path = parent_path / xlsx_name
            return normalize_folder_name(str(full_path).replace("\\", "/"))
    except ValueError:
        return normalize_folder_name(xlsx_path.stem)


def extract_images_from_xlsx(xlsx_path):
    """Extract tất cả ảnh từ XLSX file"""
    images = []
    try:
        wb = load_workbook(xlsx_path, data_only=True)

        for sheet_idx, sheet in enumerate(wb.worksheets):
            # Openpyxl stores images in _images attribute
            if hasattr(sheet, '_images') and sheet._images:
                for img_idx, img in enumerate(sheet._images):
                    try:
                        # Get image binary data
                        image_data = img._data()

                        # Determine file extension from image format
                        ext = ".png"  # default
                        if hasattr(img, 'format'):
                            ext = f".{img.format.lower()}"

                        images.append({
                            'data': image_data,
                            'ext': ext,
                            'sheet': sheet.title,
                            'index': img_idx
                        })
                    except Exception as e:
                        print(f"    Warning: Could not extract image {img_idx} from sheet {sheet.title}: {e}")

        wb.close()
    except Exception as e:
        print(f"    Error opening workbook: {e}")

    return images


def save_image_local(folder_path, filename, image_bytes):
    """Lưu ảnh vào folder local"""
    Path(folder_path).mkdir(parents=True, exist_ok=True)
    file_path = Path(folder_path) / filename
    with open(file_path, "wb") as f:
        f.write(image_bytes)
    return str(file_path)


def extract_and_save_images(xlsx_path):
    """Extract ảnh và tạo mapping tới HTTPS URLs, optionally OCR images"""
    images = extract_images_from_xlsx(xlsx_path)
    image_urls = []
    image_ocr_texts = []

    if not images:
        return image_urls, image_ocr_texts

    relative_path = get_relative_path(xlsx_path)
    xlsx_base_name = xlsx_path.stem.replace(" ", "-")
    image_folder = Path(OUTPUT_IMAGE_FOLDER) / IMAGE_FOLDER / relative_path

    # Get OCR service if enabled
    ocr_func = get_ocr_service()

    for idx, img_data in enumerate(images, 1):
        filename = f"{xlsx_base_name}_{idx}{img_data['ext']}"
        local_path = save_image_local(image_folder, filename, img_data['data'])

        # Tạo HTTPS local URL
        if LOCAL_IMAGE_PATH:
            url_path = f"{LOCAL_IMAGE_PATH}/{relative_path}/{filename}"
        else:
            url_path = f"{relative_path}/{filename}"

        https_url = f"{LOCAL_SERVER_URL.rstrip('/')}/{url_path}"
        image_urls.append(https_url)

        # OCR image if enabled
        ocr_text = ""
        if ocr_func:
            try:
                ocr_text = ocr_func(img_data['data'])
                if ocr_text.strip():
                    print(f"  [IMG {idx}] Sheet: {img_data['sheet']} -> {https_url} (OCR: {len(ocr_text)} chars)")
                else:
                    print(f"  [IMG {idx}] Sheet: {img_data['sheet']} -> {https_url} (no text)")
            except Exception as e:
                print(f"  [IMG {idx}] Sheet: {img_data['sheet']} -> {https_url} (OCR error: {e})")
        else:
            print(f"  [IMG {idx}] Sheet: {img_data['sheet']} -> {https_url}")

        image_ocr_texts.append(ocr_text)

    return image_urls, image_ocr_texts


def convert_xlsx_to_markdown_with_images(xlsx_path, output_folder):
    """Convert một file XLSX sang Markdown với image links thực tế và OCR text"""
    try:
        print(f"\n📄 Processing: {xlsx_path.name}")

        # Step 1: Extract và save images (with optional OCR)
        image_urls, image_ocr_texts = extract_and_save_images(xlsx_path)

        # Step 2: Convert sang markdown bằng Docling
        print(f"  🔄 Converting to Markdown...")
        converter = DocumentConverter()
        result = converter.convert(str(xlsx_path))
        markdown_content = result.document.export_to_markdown()

        # Step 3: Replace placeholders với actual image links + OCR text
        # Docling tạo nhiều dạng placeholder: "🖼️ View Image" và "<!-- image -->"
        # Docling đôi khi tạo nhiều placeholders hơn số ảnh thực tế
        # Ta sẽ thay theo thứ tự xuất hiện, xóa placeholder thừa
        image_idx = 0
        def replace_image_placeholder(match):
            nonlocal image_idx
            if image_idx < len(image_urls):
                url = image_urls[image_idx]
                ocr_text = image_ocr_texts[image_idx] if image_idx < len(image_ocr_texts) else ""
                image_idx += 1

                # Return markdown image syntax with OCR text if available
                result = f"![Image {image_idx}]({url})"
                if ocr_text.strip():
                    # Add OCR text as a blockquote below the image
                    result += f"\n\n> **Image text:** {ocr_text.strip()}\n"
                return result
            # Placeholder thừa (không có ảnh tương ứng) → xóa bỏ
            return ""

        # Replace cả "🖼️ View Image" và "<!-- image -->" với actual links
        # Xóa các placeholder thừa
        markdown_content = re.sub(
            r'🖼️ View Image|<!-- image -->',
            replace_image_placeholder,
            markdown_content
        )

        # Step 4: Tạo tên file output
        relative_path = xlsx_path.relative_to(INPUT_FOLDER)
        output_path = Path(output_folder) / relative_path.parent
        output_path.mkdir(parents=True, exist_ok=True)

        md_file = output_path / f"{xlsx_path.stem}.md"

        # Step 5: Lưu markdown
        with open(md_file, "w", encoding="utf-8") as f:
            f.write(markdown_content)

        print(f"  ✅ Markdown: {md_file}")
        print(f"  📊 Length: {len(markdown_content)} chars, {len(image_urls)} images")

        return str(md_file), len(markdown_content), len(image_urls)

    except Exception as e:
        print(f"  ❌ Error: {e}")
        import traceback
        traceback.print_exc()
        return None, 0, 0


def process_all_xlsx(limit=5):
    """Xử lý tất cả file XLSX"""
    print("=" * 70)
    print("XLSX to Markdown Converter with Image Links (for RAG)")
    print("=" * 70)

    ensure_folders()
    print(f"Local HTTPS URL: {LOCAL_SERVER_URL}")
    print("-" * 70)

    processed_files = load_processed_files()
    xlsx_files = scan_xlsx_files(limit=limit)

    if not xlsx_files:
        print("❌ No XLSX files found!")
        return

    print(f"\n🔍 Found {len(xlsx_files)} XLSX file(s)")
    if limit:
        print(f"⚡ Processing first {limit} files only (for testing)")
    print()

    success_count = 0
    error_count = 0
    total_chars = 0
    total_images = 0

    for idx, xlsx_file in enumerate(xlsx_files, 1):
        file_key = str(xlsx_file.absolute())

        # Skip if already processed
        if file_key in processed_files:
            print(f"\n[{idx}/{len(xlsx_files)}] ⏭️  Skipped (already processed): {xlsx_file.name}")
            continue

        print(f"\n[{idx}/{len(xlsx_files)}]", end=" ")
        md_file, char_count, image_count = convert_xlsx_to_markdown_with_images(
            xlsx_file, OUTPUT_MD_FOLDER
        )

        # Mark as processed
        processed_files[file_key] = {
            "processed_at": datetime.now().isoformat(),
            "success": bool(md_file),
            "output_file": md_file if md_file else None,
            "char_count": char_count,
            "image_count": image_count
        }

        if md_file:
            success_count += 1
            total_chars += char_count
            total_images += image_count
        else:
            error_count += 1

    # Save progress
    save_processed_files(processed_files)

    # Summary
    print("\n" + "=" * 70)
    print("SUMMARY")
    print("=" * 70)
    print(f"✅ Successfully converted: {success_count} file(s)")
    print(f"❌ Failed: {error_count} file(s)")
    print(f"📊 Total markdown size: {total_chars:,} characters")
    print(f"🖼️  Total images extracted: {total_images}")
    print(f"📁 Markdown output: {Path(OUTPUT_MD_FOLDER).absolute()}")
    print(f"📁 Images output: {Path(OUTPUT_IMAGE_FOLDER, IMAGE_FOLDER).absolute()}")
    print("=" * 70)
    print(f"\n💡 Images served at: {LOCAL_SERVER_URL}")
    print(f"   Start server: cd {Path(OUTPUT_IMAGE_FOLDER).absolute()} && python ../simple_https_server.py")


if __name__ == "__main__":
    import sys

    # Limit number of files for testing (default: 5)
    # Run with: python xlsx_to_markdown_with_images.py [limit]
    # Run all: python xlsx_to_markdown_with_images.py all

    limit = 5  # Default limit
    if len(sys.argv) > 1:
        if sys.argv[1].lower() == "all":
            limit = None
        else:
            try:
                limit = int(sys.argv[1])
            except ValueError:
                print(f"Invalid limit: {sys.argv[1]}")
                sys.exit(1)

    process_all_xlsx(limit=limit)
