#!/usr/bin/env python3
"""
Script để xử lý 6 files nguy hiểm (có ảnh trong bảng):
1. Xóa ảnh cũ trong thư mục output
2. Xóa file markdown cũ
3. Chạy lại docx_to_markdown để tạo ảnh mới với tên đúng
"""
import os
import re
import shutil
from pathlib import Path
from datetime import datetime
from dotenv import load_dotenv

SCRIPT_DIR = Path(__file__).parent
load_dotenv(SCRIPT_DIR / ".env")

INPUT_FOLDER = os.getenv("INPUT_FOLDER", "/home/phong/PROJECT/ai-knowledge-hub/data_clean/data_clean")
OUTPUT_MD_FOLDER = os.getenv("OUTPUT_MD_FOLDER_DOCX", "output_markdown_docx")
OUTPUT_IMAGE_FOLDER = os.getenv("OUTPUT_FOLDER", "output")
IMAGE_FOLDER = os.getenv("IMAGE_FOLDER", "images")

# 6 files nguy hiểm (đường dẫn tuyệt đối)
DANGEROUS_FILES = [
    "/home/phong/PROJECT/ai-knowledge-hub/data_clean/data_clean/761-Odoo - Gia Dinh/BluePrint/Odoo - Gia Dinh - Blue Print/Blueprint - Client/MagenestxGiaDinh_Blueprint__V2.0_05012021.docx",
    "/home/phong/PROJECT/ai-knowledge-hub/data_clean/data_clean/807-Odoo - Galle Watch/Tổng hợp tài liệu/Data dự án/Odoo - Galle - Requirements /Mobio Huong dan su dung/2.-HDSD_CDP_V4.docx",
    "/home/phong/PROJECT/ai-knowledge-hub/data_clean/data_clean/807-Odoo - Galle Watch/Tổng hợp tài liệu/Data dự án/Odoo - Galle - Requirements /Mobio Huong dan su dung/3. HDSD_MARKETING INTELLIGENCE_V4.docx",
    "/home/phong/PROJECT/ai-knowledge-hub/data_clean/data_clean/807-Odoo - Galle Watch/Tổng hợp tài liệu/Data dự án/Odoo - Galle - Requirements /Mobio Huong dan su dung/4. HDSD_ONLINE VÀ MẠNG XÃ HỘI_V4.docx",
    "/home/phong/PROJECT/ai-knowledge-hub/data_clean/data_clean/807-Odoo - Galle Watch/Tổng hợp tài liệu/Data dự án/Odoo - Galle - Requirements /Mobio Huong dan su dung/6. HDSD_ TỔNG ĐÀI_V4.docx",
    "/home/phong/PROJECT/ai-knowledge-hub/data_clean/data_clean/807-Odoo - Galle Watch/Tổng hợp tài liệu/Data dự án/Odoo - Galle - Requirements /Giai phap doi thu + huong dan chuyen trinh khuyen mai/HÆ°á»_ng dáº«n chá»©c nÄ_ng Khuyáº¿n Máº¡i Fast.docx",
]


def normalize_folder_name(name):
    """Chuẩn hóa tên folder: thay space bằng - và gộp nhiều dấu - liên tiếp"""
    result = name.replace(" ", "-")
    result = re.sub(r'-+', '-', result)
    result = result.strip('-')
    return result


def get_relative_path(docx_path):
    """Lấy relative path từ INPUT_FOLDER"""
    try:
        rel_path = docx_path.relative_to(Path(INPUT_FOLDER))
        parent_path = rel_path.parent
        docx_name = normalize_folder_name(docx_path.stem)

        if parent_path == Path("."):
            return docx_name
        else:
            full_path = parent_path / docx_name
            return normalize_folder_name(str(full_path).replace("\\", "/"))
    except ValueError:
        return normalize_folder_name(docx_path.stem)


def get_image_folder_path(docx_path):
    """Lấy đường dẫn thư mục ảnh cho file DOCX"""
    relative_path = get_relative_path(docx_path)
    return Path(OUTPUT_IMAGE_FOLDER) / IMAGE_FOLDER / relative_path


def get_markdown_path(docx_path):
    """Lấy đường dẫn file markdown"""
    relative_path = docx_path.relative_to(Path(INPUT_FOLDER))
    return Path(OUTPUT_MD_FOLDER) / relative_path.parent / f"{docx_path.stem}.md"


def delete_old_images(docx_path):
    """Xóa tất cả ảnh cũ của file DOCX"""
    image_folder = get_image_folder_path(docx_path)
    docx_base_name = docx_path.stem.replace(" ", "-")

    deleted_count = 0

    if image_folder.exists():
        # Xóa các file ảnh có prefix là tên file docx
        for img_file in image_folder.glob(f"{docx_base_name}_*"):
            if img_file.is_file():
                print(f"    Deleting: {img_file.name}")
                img_file.unlink()
                deleted_count += 1

    return deleted_count


def delete_old_markdown(docx_path):
    """Xóa file markdown cũ"""
    md_path = get_markdown_path(docx_path)

    if md_path.exists():
        print(f"    Deleting MD: {md_path.name}")
        md_path.unlink()
        return True
    return False


def main():
    print("=" * 70)
    print("DANGEROUS FILES PROCESSOR")
    print("Convert 6 files with images in tables")
    print("=" * 70)
    print(f"\nTimestamp: {datetime.now().isoformat()}")
    print(f"Input folder: {INPUT_FOLDER}")
    print(f"Output MD: {Path(OUTPUT_MD_FOLDER).absolute()}")
    print(f"Output Images: {Path(OUTPUT_IMAGE_FOLDER, IMAGE_FOLDER).absolute()}")
    print("-" * 70)

    # Import docx_to_markdown functions
    from step2_to_markdown.docx_to_md import (
        convert_docx_to_markdown_with_images,
        load_processed_files,
        save_processed_files
    )

    processed_files = load_processed_files()

    success_count = 0
    error_count = 0
    total_deleted_images = 0
    total_new_images = 0

    for idx, docx_file_str in enumerate(DANGEROUS_FILES, 1):
        docx_path = Path(docx_file_str)

        if not docx_path.exists():
            print(f"\n[{idx}/6] ❌ File not found: {docx_path}")
            error_count += 1
            continue

        print(f"\n[{idx}/6] Processing: {docx_path.name}")

        # Step 1: Show info
        rel_path = get_relative_path(docx_path)
        image_folder = get_image_folder_path(docx_path)
        md_path = get_markdown_path(docx_path)

        print(f"  Relative path: {rel_path}")
        print(f"  Image folder: {image_folder}")
        print(f"  MD file: {md_path}")

        # Step 2: Delete old images
        print(f"\n  🗑️  Deleting old images...")
        deleted = delete_old_images(docx_path)
        total_deleted_images += deleted
        print(f"    Deleted {deleted} images")

        # Step 3: Delete old markdown
        print(f"  🗑️  Deleting old markdown...")
        delete_old_markdown(docx_path)

        # Step 4: Remove from processed log to force re-processing
        file_key = str(docx_path.absolute())
        if file_key in processed_files:
            del processed_files[file_key]

        # Step 5: Convert docx to markdown with new images
        print(f"\n  🔄 Converting DOCX to Markdown...")
        md_file, char_count, image_count = convert_docx_to_markdown_with_images(
            docx_path, OUTPUT_MD_FOLDER
        )

        # Update processed log
        processed_files[file_key] = {
            "processed_at": datetime.now().isoformat(),
            "success": bool(md_file),
            "output_file": md_file if md_file else None,
            "char_count": char_count,
            "image_count": image_count,
            "dangerous_file": True
        }

        if md_file:
            success_count += 1
            total_new_images += image_count
            print(f"  ✅ Success: {char_count:,} chars, {image_count} images")
        else:
            error_count += 1
            print(f"  ❌ Failed!")

    # Save progress
    save_processed_files(processed_files)

    # Summary
    print("\n" + "=" * 70)
    print("SUMMARY")
    print("=" * 70)
    print(f"✅ Successfully converted: {success_count}/6 files")
    print(f"❌ Failed: {error_count}/6 files")
    print(f"🗑️  Total images deleted: {total_deleted_images}")
    print(f"🖼️  Total new images created: {total_new_images}")
    print("=" * 70)


if __name__ == "__main__":
    main()
