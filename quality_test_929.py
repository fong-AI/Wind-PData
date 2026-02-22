#!/usr/bin/env python3
"""
Quality Test for 929-Odoo - Hino: compare source files vs converted markdown output.
Checks: paragraph preservation, images, tables, HTML entities, broken bold, Vietnamese text.
"""

import os
import re
import sys
import json
from pathlib import Path

# Optional: python-docx for DOCX comparison
try:
    from docx import Document
    from docx.oxml.table import CT_Tbl
    from docx.oxml.text.paragraph import CT_P
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

# Directories
SOURCE_DIR = Path(r"D:\py\Tiền xử lí data\data_project\929-Odoo - Hino")
OUTPUT_DIR = Path(r"D:\py\Tiền xử lí data\output\step2_markdown\929-Odoo - Hino")
CLEANED_DIR = Path(r"D:\py\Tiền xử lí data\output\step3_cleaned\929-Odoo - Hino")


def normalize(text):
    """Normalize text for comparison."""
    t = text.strip()
    t = re.sub(r'\s+', ' ', t)
    return t


def check_broken_bold(content):
    """Detect broken bold patterns in markdown content.

    Returns list of (line_num, pattern_type, line_text) tuples.
    """
    issues = []
    lines = content.split('\n')

    for i, line in enumerate(lines, 1):
        # Pattern 1: "** text**" - space after opening **
        # Only match opening ** (preceded by start-of-line or whitespace), not closing **
        if re.search(r'(?:^|\s)\*\*\s+\S', line):
            issues.append((i, 'space_after_open', line.strip()[:120]))

        # Pattern 2: "**text **" - space before closing **
        if re.search(r'\S\s+\*\*', line):
            # Check if it's actually a broken bold (not a list item like "- **text**")
            if re.search(r'[a-zA-Zàáạảãăắằẳẵặâấầẩẫậéèẻẽẹêếềểễệíìỉĩịóòỏõọôốồổỗộơớờởỡợúùủũụưứừửữựýỳỷỹỵđ]\s+\*\*(?!\s*\w)', line):
                issues.append((i, 'space_before_close', line.strip()[:120]))

        # Pattern 3: "***text***" - triple asterisks
        if re.search(r'\*{3,}[^*]+\*{3,}', line):
            issues.append((i, 'triple_asterisk', line.strip()[:120]))

        # Pattern 4: Unmatched ** (odd number of **)
        bold_markers = re.findall(r'\*\*', line)
        if len(bold_markers) % 2 != 0 and len(bold_markers) > 0:
            # Filter out horizontal rules and list markers
            stripped = line.strip()
            if not stripped.startswith('---') and not stripped.startswith('***') and stripped != '**':
                issues.append((i, 'unmatched_bold', line.strip()[:120]))

        # Pattern 5: "** text****" - mixed asterisk counts
        if re.search(r'\*{2}\s+\w.*?\*{3,}', line):
            issues.append((i, 'mixed_asterisks', line.strip()[:120]))

        # Pattern 6: "-**text" - missing space after dash before bold
        if re.search(r'^-\*\*[^\s]', line.strip()):
            issues.append((i, 'dash_bold_nospace', line.strip()[:120]))

    return issues


def check_alternating_images(content):
    """Detect alternating image patterns (sign of extraction issues).

    Returns count of suspicious patterns where images alternate with very short text.
    """
    lines = content.split('\n')
    pattern_count = 0

    for i in range(2, len(lines)):
        # Check: image -> short text -> image
        if (re.match(r'!\[.*?\]\(', lines[i].strip()) and
            re.match(r'!\[.*?\]\(', lines[i-2].strip()) and
            lines[i-1].strip() and
            len(lines[i-1].strip()) < 30 and
            not lines[i-1].strip().startswith('#')):
            pattern_count += 1

    return pattern_count


def check_wide_tables(content):
    """Detect excessively wide tables (ColN issue).

    Returns list of (line_num, column_count) for tables with >50 columns.
    """
    issues = []
    lines = content.split('\n')

    for i, line in enumerate(lines, 1):
        if line.strip().startswith('|') and line.strip().endswith('|'):
            cols = line.count('|') - 1  # Subtract 1 for edge pipes
            if cols > 50:
                issues.append((i, cols))

    return issues


def analyze_markdown_file(md_path):
    """Comprehensive analysis of a single markdown file."""
    with open(md_path, 'r', encoding='utf-8') as f:
        content = f.read()

    result = {
        'file': md_path.name,
        'path': str(md_path),
        'char_count': len(content),
        'line_count': len(content.split('\n')),
        'issues': {},
        'rating': 'PERFECT',
    }

    # 1. Broken bold check
    broken_bold = check_broken_bold(content)
    if broken_bold:
        result['issues']['broken_bold'] = {
            'count': len(broken_bold),
            'samples': broken_bold[:10]
        }

    # 2. Alternating images check
    alt_images = check_alternating_images(content)
    if alt_images > 5:
        result['issues']['alternating_images'] = {'count': alt_images}

    # 3. Wide tables check
    wide_tables = check_wide_tables(content)
    if wide_tables:
        result['issues']['wide_tables'] = {
            'count': len(wide_tables),
            'max_cols': max(cols for _, cols in wide_tables),
            'samples': wide_tables[:5]
        }

    # 4. HTML entities check
    html_entities = re.findall(r'&(?:amp|gt|lt|nbsp|quot);', content)
    if html_entities:
        result['issues']['html_entities'] = {
            'count': len(html_entities),
            'types': list(set(html_entities))
        }

    # 5. Escaped underscores
    escaped_count = content.count('\\_')
    if escaped_count > 0:
        result['issues']['escaped_underscores'] = {'count': escaped_count}

    # 6. Image count
    images = re.findall(r'!\[.*?\]\(.*?\)', content)
    result['image_count'] = len(images)

    # 7. Table count
    table_lines = [l for l in content.split('\n') if l.strip().startswith('|') and l.strip().endswith('|')]
    result['table_lines'] = len(table_lines)

    # 8. Vietnamese diacritics check
    vn_chars = re.findall(r'[àáạảãăắằẳẵặâấầẩẫậéèẻẽẹêếềểễệíìỉĩịóòỏõọôốồổỗộơớờởỡợúùủũụưứừửữựýỳỷỹỵđ]', content, re.IGNORECASE)
    result['vietnamese_chars'] = len(vn_chars)

    # 9. Duplicate consecutive lines
    lines = content.split('\n')
    dup_count = 0
    for j in range(1, len(lines)):
        if lines[j].strip() and lines[j].strip() == lines[j-1].strip() and len(lines[j].strip()) > 10:
            dup_count += 1
    if dup_count > 0:
        result['issues']['duplicate_lines'] = {'count': dup_count}

    # Calculate rating
    issue_severity = 0
    if 'broken_bold' in result['issues']:
        issue_severity += min(result['issues']['broken_bold']['count'], 50)
    if 'wide_tables' in result['issues']:
        issue_severity += result['issues']['wide_tables']['count'] * 10
    if 'html_entities' in result['issues']:
        issue_severity += min(result['issues']['html_entities']['count'], 20)
    if 'escaped_underscores' in result['issues']:
        issue_severity += min(result['issues']['escaped_underscores']['count'] // 10, 10)
    if 'alternating_images' in result['issues']:
        issue_severity += result['issues']['alternating_images']['count']
    if 'duplicate_lines' in result['issues']:
        issue_severity += result['issues']['duplicate_lines']['count']

    if issue_severity == 0:
        result['rating'] = 'PERFECT'
    elif issue_severity <= 5:
        result['rating'] = 'GOOD'
    elif issue_severity <= 20:
        result['rating'] = 'MODERATE'
    else:
        result['rating'] = 'POOR'

    return result


def compare_docx_with_md(docx_path, md_path):
    """Compare DOCX source with markdown output (requires python-docx)."""
    if not HAS_DOCX:
        return None

    try:
        doc = Document(str(docx_path))
    except Exception as e:
        return {'error': str(e)}

    with open(md_path, 'r', encoding='utf-8') as f:
        md_content = f.read()

    # Extract DOCX paragraphs
    paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]

    # Check paragraph preservation
    found = 0
    missing = []
    for para in paras:
        norm_para = normalize(para)
        if len(norm_para) < 3:
            found += 1
            continue

        norm_md = normalize(md_content)
        md_clean = re.sub(r'[#*_\[\]()!`|>\\]', '', norm_md)
        md_clean = re.sub(r'\s+', ' ', md_clean)
        para_clean = re.sub(r'\s+', ' ', norm_para)

        if norm_para in norm_md or para_clean in md_clean:
            found += 1
        elif len(para_clean) > 40 and para_clean[:40] in md_clean:
            found += 1
        else:
            # Word-level match (80% threshold)
            words = para_clean.split()
            if len(words) >= 3:
                found_words = sum(1 for w in words if w in md_clean)
                if found_words / len(words) >= 0.8:
                    found += 1
                else:
                    missing.append(para[:100])
            else:
                missing.append(para[:100])

    # Image comparison
    docx_image_count = 0
    for rel in doc.part.rels.values():
        if "image" in rel.reltype:
            docx_image_count += 1

    md_image_count = len(re.findall(r'!\[.*?\]\(.*?\)', md_content))

    # Table comparison
    docx_table_count = len(doc.tables)

    return {
        'paragraphs': {
            'total': len(paras),
            'found': found,
            'missing_count': len(missing),
            'missing_samples': missing[:10],
            'percentage': round(found / len(paras) * 100, 1) if paras else 100
        },
        'images': {
            'docx': docx_image_count,
            'markdown': md_image_count,
            'match': docx_image_count == md_image_count
        },
        'tables': {
            'docx': docx_table_count,
        }
    }


def find_all_md_files(output_dir):
    """Find all markdown files in output directory."""
    md_files = []
    if output_dir.exists():
        for md_file in sorted(output_dir.rglob('*.md')):
            md_files.append(md_file)
    return md_files


def find_source_file(md_file, source_dir):
    """Find the corresponding source DOCX/XLSX file for a markdown output."""
    stem = md_file.stem
    rel_path = md_file.parent

    # Try to find relative to output dir
    try:
        rel = md_file.relative_to(OUTPUT_DIR)
        source_base = source_dir / rel.parent
    except ValueError:
        try:
            rel = md_file.relative_to(CLEANED_DIR)
            source_base = source_dir / rel.parent
        except ValueError:
            source_base = source_dir

    # Search for matching source file
    for ext in ['.docx', '.DOCX', '.xlsx', '.XLSX', '.pptx', '.pdf']:
        candidate = source_base / f"{stem}{ext}"
        if candidate.exists():
            return candidate

    # Fuzzy search - the stem might have been modified
    if source_base.exists():
        for f in source_base.iterdir():
            if f.stem == stem and f.suffix.lower() in ['.docx', '.xlsx', '.pptx', '.pdf']:
                return f

    return None


def main():
    print("=" * 100)
    print("QUALITY TEST: 929-Odoo - Hino")
    print("=" * 100)

    # Find output markdown files
    md_files_step2 = find_all_md_files(OUTPUT_DIR)
    md_files_step3 = find_all_md_files(CLEANED_DIR)

    # Use step3 (cleaned) if available, otherwise step2
    if md_files_step3:
        md_files = md_files_step3
        print(f"\nUsing CLEANED output (step3): {CLEANED_DIR}")
    elif md_files_step2:
        md_files = md_files_step2
        print(f"\nUsing RAW output (step2): {OUTPUT_DIR}")
    else:
        print(f"\nERROR: No output files found!")
        print(f"  Checked: {OUTPUT_DIR}")
        print(f"  Checked: {CLEANED_DIR}")
        return

    print(f"Found {len(md_files)} markdown files\n")

    all_results = []
    total_broken_bold = 0
    total_wide_tables = 0
    total_alt_images = 0

    for md_file in md_files:
        print(f"\n{'─' * 80}")
        print(f"  {md_file.name}")
        print(f"{'─' * 80}")

        # Analyze markdown quality
        result = analyze_markdown_file(md_file)

        # Compare with source if DOCX
        source_file = find_source_file(md_file, SOURCE_DIR)
        if source_file and source_file.suffix.lower() == '.docx' and HAS_DOCX:
            comparison = compare_docx_with_md(source_file, md_file)
            if comparison and 'error' not in comparison:
                result['comparison'] = comparison
                para_pct = comparison['paragraphs']['percentage']
                print(f"  Paragraphs: {comparison['paragraphs']['found']}/{comparison['paragraphs']['total']} ({para_pct}%)")
                if comparison['paragraphs']['missing_samples']:
                    for sample in comparison['paragraphs']['missing_samples'][:3]:
                        print(f"    MISSING: \"{sample}\"")
                print(f"  Images: DOCX={comparison['images']['docx']}, MD={comparison['images']['markdown']}")
                print(f"  Tables: DOCX={comparison['tables']['docx']}")
        elif source_file:
            print(f"  Source: {source_file.name} ({source_file.suffix})")
        else:
            print(f"  Source: NOT FOUND")

        # Print issues
        print(f"  Size: {result['char_count']:,} chars, {result['line_count']} lines")
        print(f"  Images: {result['image_count']}, Table lines: {result['table_lines']}")
        print(f"  Vietnamese chars: {result['vietnamese_chars']}")

        if result['issues']:
            for issue_type, issue_data in result['issues'].items():
                print(f"  !! {issue_type}: {issue_data.get('count', 'N/A')}")
                if issue_type == 'broken_bold':
                    total_broken_bold += issue_data['count']
                    for ln, ptype, text in issue_data['samples'][:3]:
                        print(f"     L{ln} [{ptype}]: {text}")
                elif issue_type == 'wide_tables':
                    total_wide_tables += issue_data['count']
                    print(f"     Max columns: {issue_data['max_cols']}")
                elif issue_type == 'alternating_images':
                    total_alt_images += issue_data['count']

        print(f"  RATING: {result['rating']}")
        all_results.append(result)

    # Summary
    print(f"\n\n{'=' * 100}")
    print("SUMMARY")
    print(f"{'=' * 100}")

    rating_counts = {}
    for r in all_results:
        rating_counts[r['rating']] = rating_counts.get(r['rating'], 0) + 1

    for rating in ['PERFECT', 'GOOD', 'MODERATE', 'POOR']:
        if rating in rating_counts:
            symbol = {'PERFECT': '+', 'GOOD': 'o', 'MODERATE': '~', 'POOR': 'x'}[rating]
            print(f"  [{symbol}] {rating}: {rating_counts[rating]} files")

    print(f"\n  Total broken bold issues: {total_broken_bold}")
    print(f"  Total wide table issues: {total_wide_tables}")
    print(f"  Total alternating image issues: {total_alt_images}")

    # File-level summary
    print(f"\n{'─' * 100}")
    for r in all_results:
        symbol = {'PERFECT': '+', 'GOOD': 'o', 'MODERATE': '~', 'POOR': 'x'}[r['rating']]
        issues_str = ', '.join(f"{k}({v.get('count','?')})" for k, v in r['issues'].items()) if r['issues'] else 'none'
        print(f"  [{symbol}] {r['file'][:60]:<62} {r['rating']:<10} Issues: {issues_str}")

    print(f"{'=' * 100}")

    # Save report
    report_path = Path(r"D:\py\Tiền xử lí data\output\quality_report_929.json")
    report_path.parent.mkdir(parents=True, exist_ok=True)

    report = {
        'total_files': len(all_results),
        'ratings': rating_counts,
        'total_broken_bold': total_broken_bold,
        'total_wide_tables': total_wide_tables,
        'total_alternating_images': total_alt_images,
        'files': [{
            'file': r['file'],
            'rating': r['rating'],
            'char_count': r['char_count'],
            'image_count': r['image_count'],
            'issues': {k: v.get('count', 0) for k, v in r['issues'].items()},
        } for r in all_results]
    }

    with open(report_path, 'w', encoding='utf-8') as f:
        json.dump(report, f, ensure_ascii=False, indent=2)

    print(f"\nReport saved to: {report_path}")


if __name__ == '__main__':
    main()
