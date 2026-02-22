#!/usr/bin/env python3
"""
Script để quét và fix các file Markdown có dòng quá dài do:
- Các ô bảng có quá nhiều trailing spaces (padding vô nghĩa)
- Các hàng bảng không xuống dòng đúng
"""

import os
import re
import argparse
from pathlib import Path


# Ngưỡng để coi là dòng "quá dài" (ký tự)
LONG_LINE_THRESHOLD = 10000


def check_file(file_path: str, threshold: int) -> list[tuple[int, int]]:
    """
    Kiểm tra file có dòng quá dài không.
    Returns: list of (line_number, line_length) cho các dòng vượt ngưỡng
    """
    long_lines = []
    try:
        with open(file_path, 'r', encoding='utf-8') as f:
            for i, line in enumerate(f, 1):
                line_len = len(line)
                if line_len > threshold:
                    long_lines.append((i, line_len))
    except Exception as e:
        print(f"  [ERROR] Không đọc được file: {e}")
    return long_lines


def fix_markdown_table_line(line: str) -> str:
    """
    Fix một dòng bảng Markdown:
    1. Trim trailing spaces trong mỗi ô
    2. Chuẩn hóa format bảng
    3. Fix separator lines (|---|---|)
    """
    # Nếu dòng không chứa | thì không phải bảng
    if '|' not in line:
        return line.rstrip()

    # Nếu là dòng bảng Markdown
    if line.strip().startswith('|'):
        # Split theo |, trim mỗi cell, join lại
        parts = line.split('|')

        # Trim mỗi cell nhưng giữ 1 space padding mỗi bên cho đẹp
        fixed_parts = []
        for i, part in enumerate(parts):
            stripped = part.strip()

            # Nếu là separator cell (chỉ chứa - và :)
            if stripped and all(c in '-:' for c in stripped):
                # Giữ separator ngắn gọn (chỉ cần 3 dấu -)
                if stripped.startswith(':') and stripped.endswith(':'):
                    fixed_parts.append(' :---: ')  # Center align
                elif stripped.startswith(':'):
                    fixed_parts.append(' :--- ')   # Left align
                elif stripped.endswith(':'):
                    fixed_parts.append(' ---: ')   # Right align
                else:
                    fixed_parts.append(' --- ')    # Default
            elif stripped:
                # Giữ format đẹp với 1 space mỗi bên
                fixed_parts.append(f' {stripped} ')
            elif i == 0 or i == len(parts) - 1:
                # Đầu và cuối dòng (trước | đầu và sau | cuối)
                fixed_parts.append('')
            else:
                # Cell rỗng
                fixed_parts.append('  ')

        return '|'.join(fixed_parts)

    return line.rstrip()


def fix_long_lines(content: str, threshold: int = 500) -> str:
    """Fix long lines in markdown content string. Returns cleaned content."""
    lines = content.split('\n')
    fixed_lines = []
    for line in lines:
        if len(line) > threshold:
            fixed_lines.append(fix_markdown_table_line(line))
        else:
            fixed_lines.append(line)
    return '\n'.join(fixed_lines)


def fix_file(file_path: str, threshold: int, dry_run: bool = False) -> bool:
    """
    Fix file có dòng quá dài.
    Returns: True nếu file được fix, False nếu không cần fix hoặc lỗi
    """
    try:
        with open(file_path, 'r', encoding='utf-8') as f:
            lines = f.readlines()

        fixed_lines = []
        changed = False
        total_saved = 0

        for i, line in enumerate(lines):
            original_len = len(line)

            if original_len > threshold:
                # Fix dòng này
                fixed_line = fix_markdown_table_line(line)
                new_len = len(fixed_line)

                if new_len < original_len:
                    changed = True
                    saved = original_len - new_len
                    total_saved += saved
                    print(f"  [FIX] Dòng {i+1}: {original_len:,} -> {new_len:,} ký tự (giảm {saved:,})")

                fixed_lines.append(fixed_line)
            else:
                fixed_lines.append(line.rstrip('\n'))

        if changed:
            print(f"  [TOTAL] Giảm được {total_saved:,} ký tự ({total_saved/1024/1024:.2f} MB)")

            if not dry_run:
                with open(file_path, 'w', encoding='utf-8') as f:
                    f.write('\n'.join(fixed_lines))
                return True

        return changed

    except Exception as e:
        print(f"  [ERROR] Lỗi khi fix file: {e}")
        return False


def scan_directory(directory: str, threshold: int, fix: bool = False, dry_run: bool = False):
    """
    Quét thư mục để tìm và optionally fix các file MD có vấn đề.
    """
    dir_path = Path(directory)
    if not dir_path.exists():
        print(f"[ERROR] Thư mục không tồn tại: {directory}")
        return

    md_files = list(dir_path.rglob("*.md"))
    print(f"Tìm thấy {len(md_files)} file .md trong {directory}")
    print(f"Ngưỡng: {threshold:,} ký tự")
    print("=" * 60)

    problem_files = []
    fixed_files = []

    for md_file in md_files:
        long_lines = check_file(str(md_file), threshold)

        if long_lines:
            rel_path = md_file.relative_to(dir_path)
            print(f"\n[PROBLEM] {rel_path}")
            for line_num, line_len in long_lines:
                print(f"  - Dòng {line_num}: {line_len:,} ký tự")

            problem_files.append((md_file, long_lines))

            if fix:
                print(f"  {'[DRY-RUN] ' if dry_run else ''}Đang fix...")
                if fix_file(str(md_file), threshold, dry_run):
                    fixed_files.append(md_file)
                    print(f"  [OK] {'Sẽ fix' if dry_run else 'Đã fix'} file")

    # Summary
    print("\n" + "=" * 60)
    print("TỔNG KẾT:")
    print(f"  - Tổng số file .md: {len(md_files)}")
    print(f"  - File có vấn đề: {len(problem_files)}")

    if fix:
        print(f"  - File đã fix: {len(fixed_files)}")
        if dry_run:
            print("  (Chế độ dry-run, không có file nào bị thay đổi)")

    if problem_files and not fix:
        print("\nSử dụng --fix để tự động sửa các file có vấn đề")
        print("Sử dụng --fix --dry-run để xem trước mà không thay đổi file")


def main():
    parser = argparse.ArgumentParser(
        description="Quét và fix các file Markdown có dòng quá dài (ô bảng có padding dư thừa)"
    )
    parser.add_argument(
        "directory",
        help="Thư mục chứa các file .md cần quét"
    )
    parser.add_argument(
        "--fix",
        action="store_true",
        help="Tự động fix các file có vấn đề"
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Chạy thử mà không thay đổi file (kết hợp với --fix)"
    )
    parser.add_argument(
        "--threshold",
        type=int,
        default=10000,
        help="Ngưỡng độ dài dòng (mặc định: 10000)"
    )

    args = parser.parse_args()

    scan_directory(
        args.directory,
        threshold=args.threshold,
        fix=args.fix,
        dry_run=args.dry_run
    )


if __name__ == "__main__":
    main()
