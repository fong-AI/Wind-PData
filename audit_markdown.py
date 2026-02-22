#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Comprehensive audit of all docx-sourced markdown files.
Checks for broken syntax, corruption, truncation, and other issues.
"""

import os
import re
import json
from pathlib import Path
from collections import defaultdict

# Paths
DATA_PROJECT_DIR = Path(r"D:\py\Tiền xử lí data\data_project\929-Odoo - Hino")
OUTPUT_DIR = Path(r"D:\py\Tiền xử lí data\output\step3_cleaned\929-Odoo - Hino")

def find_docx_files(base_dir):
    """Find all .docx/.DOCX files recursively."""
    docx_files = []
    for root, dirs, files in os.walk(base_dir):
        for file in files:
            if file.lower().endswith('.docx') and not file.startswith('~$'):
                docx_files.append(Path(root) / file)
    return docx_files

def get_md_path(docx_path, data_dir, output_dir):
    """Get corresponding markdown path for a docx file."""
    rel_path = docx_path.relative_to(data_dir)
    md_rel_path = rel_path.with_suffix('.md')
    return output_dir / md_rel_path

def check_unclosed_bold(content):
    """Check for unclosed bold markers."""
    issues = []
    lines = content.split('\n')

    for i, line in enumerate(lines, 1):
        # Count ** markers in line
        count = line.count('**')
        if count % 2 != 0:
            issues.append(f"Line {i}: Unclosed bold marker (odd number of **)")

    return issues

def check_unclosed_links(content):
    """Check for unclosed or malformed links."""
    issues = []
    lines = content.split('\n')

    for i, line in enumerate(lines, 1):
        # Check for orphaned opening brackets
        open_brackets = line.count('[')
        close_brackets = line.count(']')
        if open_brackets != close_brackets:
            issues.append(f"Line {i}: Mismatched brackets ([ vs ])")

        # Check for malformed links: [text]( with space or [text] not followed by (
        if re.search(r'\[([^\]]+)\]\s+\(', line):
            issues.append(f"Line {i}: Link with space between ]( ")

        # Check for orphaned [text] not followed by (url)
        orphaned = re.findall(r'\[([^\]]+)\](?!\()', line)
        # Filter out valid markdown like [^footnote] or [[wikilink]]
        orphaned = [o for o in orphaned if not line[line.index(f'[{o}]')-1:line.index(f'[{o}]')] == '[' and not o.startswith('^')]
        if orphaned and not re.search(r'\[.*?\]\[.*?\]', line):  # Not a reference-style link
            issues.append(f"Line {i}: Orphaned bracket text (no URL)")

    return issues

def check_malformed_images(content):
    """Check for malformed image references."""
    issues = []
    lines = content.split('\n')

    for i, line in enumerate(lines, 1):
        # Check for image syntax without proper ![
        if '](knowledgehub' in line or '](http' in line:
            if not re.search(r'!\[', line):
                issues.append(f"Line {i}: Link looks like image but missing ![")

        # Check for broken image syntax
        broken_imgs = re.findall(r'!\[([^\]]*)\]\(([^)]*)\)', line)
        for alt, url in broken_imgs:
            if not url.strip():
                issues.append(f"Line {i}: Image with empty URL")
            elif '\\' in url:
                issues.append(f"Line {i}: Image URL contains backslashes")
            elif url.startswith('http') and ' ' in url:
                issues.append(f"Line {i}: Image URL contains spaces")

    return issues

def check_garbled_text(content):
    """Check for garbled or corrupted text."""
    issues = []
    lines = content.split('\n')

    for i, line in enumerate(lines, 1):
        # Skip code blocks and URLs
        if line.strip().startswith('```') or 'http' in line:
            continue

        # Check for excessive non-ASCII characters in a short span
        words = line.split()
        for word in words:
            if len(word) > 20:
                # Count strange character patterns
                strange_chars = len(re.findall(r'[^\w\s\-.,;:!?()áàảãạăắằẳẵặâấầẩẫậéèẻẽẹêếềểễệíìỉĩịóòỏõọôốồổỗộơớờởỡợúùủũụưứừửữựýỳỷỹỵđ]', word, re.UNICODE))
                if strange_chars > 5:
                    issues.append(f"Line {i}: Possible garbled text: {word[:50]}")

    return issues

def check_truncation(content):
    """Check if file ends abruptly."""
    issues = []
    lines = content.strip().split('\n')

    if not lines:
        return issues

    last_line = lines[-1].strip()

    # Check if last line ends mid-sentence
    if last_line and not last_line[-1] in '.!?)"\'':
        # Check if it's not a header or list item ending naturally
        if not (last_line.startswith('#') or last_line.startswith('-') or last_line.startswith('*')):
            issues.append(f"File may be truncated: last line doesn't end with punctuation")

    # Check if last line is suspiciously short (potential cut-off)
    if last_line and len(last_line) < 10 and not last_line.startswith('#'):
        issues.append(f"File may be truncated: very short last line")

    return issues

def check_duplicate_lines(content):
    """Check for duplicate consecutive lines."""
    issues = []
    lines = content.split('\n')

    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line:  # Skip empty lines
            i += 1
            continue

        count = 1
        j = i + 1
        while j < len(lines) and lines[j].strip() == line:
            count += 1
            j += 1

        if count >= 3:
            issues.append(f"Lines {i+1}-{j}: Same line repeated {count} times")

        i = j if count > 1 else i + 1

    return issues

def check_long_lines(content):
    """Check for excessively long lines."""
    issues = []
    lines = content.split('\n')

    for i, line in enumerate(lines, 1):
        if len(line) > 5000:
            issues.append(f"Line {i}: Extremely long line ({len(line)} chars) - possible formatting issue")

    return issues

def check_leaked_python(content):
    """Check for leaked Python 'None' values."""
    issues = []
    lines = content.split('\n')

    for i, line in enumerate(lines, 1):
        # Look for standalone "None" that's not in code blocks
        if re.search(r'\bNone\b', line) and not line.strip().startswith('```'):
            issues.append(f"Line {i}: Leaked Python 'None' value")

    return issues

def check_raw_html(content):
    """Check for raw HTML tags."""
    issues = []
    lines = content.split('\n')

    # Common HTML tags that shouldn't be in markdown
    html_tags = ['<div>', '<span>', '<p>', '<table>', '<tr>', '<td>', '<br>', '<img>', '<a>']

    for i, line in enumerate(lines, 1):
        for tag in html_tags:
            if tag in line.lower():
                issues.append(f"Line {i}: Raw HTML tag found: {tag}")
                break

    return issues

def count_markdown_elements(content):
    """Count markdown elements."""
    stats = {
        'total_lines': len(content.split('\n')),
        'non_empty_lines': len([l for l in content.split('\n') if l.strip()]),
        'images': len(re.findall(r'!\[', content)),
        'bold_markers': content.count('**') // 2,  # Pairs
        'links': len(re.findall(r'\[([^\]]+)\]\(([^)]+)\)', content)),
        'headers': len(re.findall(r'^#+\s', content, re.MULTILINE)),
        'file_size_chars': len(content),
    }
    return stats

def audit_file(md_path):
    """Audit a single markdown file."""
    try:
        with open(md_path, 'r', encoding='utf-8') as f:
            content = f.read()
    except Exception as e:
        return {'error': f"Failed to read file: {e}"}

    issues = {}

    # Check for empty or near-empty files
    if len(content.strip()) < 200:
        issues['empty_file'] = [f"File is nearly empty ({len(content)} chars)"]

    # Run all checks
    issues['unclosed_bold'] = check_unclosed_bold(content)
    issues['unclosed_links'] = check_unclosed_links(content)
    issues['malformed_images'] = check_malformed_images(content)
    issues['garbled_text'] = check_garbled_text(content)
    issues['truncation'] = check_truncation(content)
    issues['duplicate_lines'] = check_duplicate_lines(content)
    issues['long_lines'] = check_long_lines(content)
    issues['leaked_python'] = check_leaked_python(content)
    issues['raw_html'] = check_raw_html(content)

    # Get stats
    stats = count_markdown_elements(content)

    return {
        'stats': stats,
        'issues': {k: v for k, v in issues.items() if v}
    }

def main():
    print("=" * 80)
    print("MARKDOWN QUALITY AUDIT: 929-Odoo - Hino Project")
    print("=" * 80)
    print()

    # Find all docx files
    docx_files = find_docx_files(DATA_PROJECT_DIR)
    print(f"Found {len(docx_files)} DOCX files")
    print()

    # Track results
    all_issues = defaultdict(list)
    files_with_issues = 0
    files_missing = 0
    files_checked = 0

    for docx_path in sorted(docx_files):
        md_path = get_md_path(docx_path, DATA_PROJECT_DIR, OUTPUT_DIR)

        rel_docx = docx_path.relative_to(DATA_PROJECT_DIR)

        if not md_path.exists():
            print(f"[MISSING] {rel_docx}")
            print(f"  Expected: {md_path}")
            print()
            files_missing += 1
            all_issues['missing_files'].append(str(rel_docx))
            continue

        # Audit the markdown file
        result = audit_file(md_path)
        files_checked += 1

        if 'error' in result:
            print(f"[ERROR] {rel_docx}")
            print(f"  {result['error']}")
            print()
            all_issues['read_errors'].append(str(rel_docx))
            files_with_issues += 1
            continue

        # Check if there are any issues
        has_issues = bool(result['issues'])

        if has_issues:
            files_with_issues += 1
            print(f"[ISSUES] {rel_docx}")
        else:
            print(f"[OK] {rel_docx}")

        # Print stats
        stats = result['stats']
        print(f"  Lines: {stats['total_lines']} ({stats['non_empty_lines']} non-empty)")
        print(f"  Size: {stats['file_size_chars']} chars")
        print(f"  Images: {stats['images']}, Bold: {stats['bold_markers']}, Links: {stats['links']}, Headers: {stats['headers']}")

        # Print issues
        if has_issues:
            for issue_type, issue_list in result['issues'].items():
                print(f"  [{issue_type.upper()}]")
                for issue in issue_list[:5]:  # Show first 5
                    print(f"    - {issue}")
                if len(issue_list) > 5:
                    print(f"    ... and {len(issue_list) - 5} more")

                # Track for summary
                all_issues[issue_type].append({
                    'file': str(rel_docx),
                    'count': len(issue_list)
                })

        print()

    # Print summary
    print("=" * 80)
    print("SUMMARY")
    print("=" * 80)
    print(f"Total DOCX files: {len(docx_files)}")
    print(f"Markdown files checked: {files_checked}")
    print(f"Missing markdown files: {files_missing}")
    print(f"Files with issues: {files_with_issues}")
    print(f"Files without issues: {files_checked - files_with_issues}")
    print()

    if all_issues:
        print("ISSUES BY TYPE:")
        print("-" * 80)
        for issue_type, occurrences in sorted(all_issues.items()):
            if issue_type == 'missing_files':
                print(f"\n{issue_type.upper()}: {len(occurrences)} files")
                for file in occurrences[:10]:
                    print(f"  - {file}")
                if len(occurrences) > 10:
                    print(f"  ... and {len(occurrences) - 10} more")
            elif issue_type == 'read_errors':
                print(f"\n{issue_type.upper()}: {len(occurrences)} files")
                for file in occurrences:
                    print(f"  - {file}")
            else:
                total_count = sum(occ['count'] for occ in occurrences)
                print(f"\n{issue_type.upper()}: {total_count} issues across {len(occurrences)} files")
                for occ in sorted(occurrences, key=lambda x: x['count'], reverse=True)[:10]:
                    print(f"  - {occ['file']}: {occ['count']} issues")
                if len(occurrences) > 10:
                    print(f"  ... and {len(occurrences) - 10} more files")
    else:
        print("No issues found!")

    print()
    print("=" * 80)
    print("AUDIT COMPLETE")
    print("=" * 80)

if __name__ == '__main__':
    main()
