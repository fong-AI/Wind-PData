#!/usr/bin/env python3
"""Deep comparison of 10 DOCX files: original vs converted markdown."""
import os
import re
import sys
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT

ORIG_BASE = "/home/phong/PROJECT/ai-knowledge-hub/data_projectname/data_project/929-Odoo - Hino/"
CONV_BASE = "/home/phong/PROJECT/ai-knowledge-hub/Tiền xử lí data/test_output_929_kv/929-Odoo - Hino/"

FILES = [
    ("BA questionaire /Odoo - HINO - BA  - Q&A.docx",
     "BA questionaire /Odoo - HINO - BA  - Q&A.md"),
    ("BA questionaire /Odoo - HINO - BA - Q&A - part2.docx",
     "BA questionaire /Odoo - HINO - BA - Q&A - part2.md"),
    ("BluePrint/BLUE PRINT - Odoo - Hino - Check luồng hoạt động của Hino Mobile APP.docx",
     "BluePrint/BLUE PRINT - Odoo - Hino - Check luồng hoạt động của Hino Mobile APP.md"),
    ("BluePrint/Blueprint - Kịch bản tư vấn - Odoo - Hino.docx",
     "BluePrint/Blueprint - Kịch bản tư vấn - Odoo - Hino.md"),
    ("BluePrint/Odoo Hino - Blueprint - 29112021.docx",
     "BluePrint/Odoo Hino - Blueprint - 29112021.md"),
    ("Mockup/Odoo - Hino - Mockup những phần khách hàng muốn thay đổi sau demo (31_05).docx",
     "Mockup/Odoo - Hino - Mockup những phần khách hàng muốn thay đổi sau demo (31_05).md"),
    ("Tài liệu tester/Odoo - Hino - Report tính năng mặc định.docx",
     "Tài liệu tester/Odoo - Hino - Report tính năng mặc định.md"),
    ("Tài liệu tester/Odoo - Hino - Tester -  Tài liệu hướng dẫn theo task trong test plan.docx",
     "Tài liệu tester/Odoo - Hino - Tester -  Tài liệu hướng dẫn theo task trong test plan.md"),
    ("Tài liệu tester/Odoo - Hino - Tester - Lưu ý trước khi thực hiện Test.docx",
     "Tài liệu tester/Odoo - Hino - Tester - Lưu ý trước khi thực hiện Test.md"),
    ("Tổng hợp tài liệu/Data dự án/10. Data from HMV/00. Q_A/Meeting notes ITP-HMV-0604.docx",
     "Tổng hợp tài liệu/Data dự án/10. Data from HMV/00. Q_A/Meeting notes ITP-HMV-0604.md"),
]

def normalize(text):
    """Normalize text for comparison: strip whitespace, remove extra spaces."""
    t = text.strip()
    t = re.sub(r'\s+', ' ', t)
    return t

def get_docx_paragraphs(path):
    doc = Document(path)
    paras = []
    for p in doc.paragraphs:
        t = p.text.strip()
        if t:
            paras.append(t)
    return paras

def get_docx_images(path):
    """Count images in DOCX by checking image relationships."""
    doc = Document(path)
    count = 0
    for rel in doc.part.rels.values():
        if "image" in rel.reltype:
            count += 1
    # Also check inline shapes
    inline_count = 0
    for p in doc.paragraphs:
        for run in p.runs:
            if run._element.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}drawing'):
                inline_count += 1
            if run._element.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pict'):
                inline_count += 1
    return count, inline_count

def get_docx_tables(path):
    doc = Document(path)
    tables_data = []
    for table in doc.tables:
        rows = []
        for row in table.rows:
            cells = [cell.text.strip() for cell in row.cells]
            rows.append(cells)
        tables_data.append(rows)
    return tables_data

def check_paragraph_in_md(para_text, md_content):
    """Check if paragraph text exists in markdown content."""
    norm_para = normalize(para_text)
    norm_md = normalize(md_content)

    if len(norm_para) < 3:
        return True  # Skip very short texts

    # Direct check
    if norm_para in norm_md:
        return True

    # Check without markdown formatting
    md_clean = re.sub(r'[#*_\[\]()!`|>\\]', '', norm_md)
    md_clean = re.sub(r'\s+', ' ', md_clean)
    para_clean = re.sub(r'\s+', ' ', norm_para)

    if para_clean in md_clean:
        return True

    # Check first 40 chars (in case of minor differences)
    if len(para_clean) > 40:
        chunk = para_clean[:40]
        if chunk in md_clean:
            return True

    # Check with words (at least 80% of words found)
    words = para_clean.split()
    if len(words) >= 3:
        found_words = sum(1 for w in words if w in md_clean)
        if found_words / len(words) >= 0.8:
            return True

    return False

def analyze_file(idx, orig_rel, conv_rel):
    orig_path = os.path.join(ORIG_BASE, orig_rel)
    conv_path = os.path.join(CONV_BASE, conv_rel)

    print(f"\n{'='*80}")
    print(f"FILE {idx+1}: {orig_rel}")
    print(f"{'='*80}")

    if not os.path.exists(orig_path):
        print(f"  ERROR: Original not found: {orig_path}")
        return
    if not os.path.exists(conv_path):
        print(f"  ERROR: Converted not found: {conv_path}")
        return

    # 1. Extract paragraphs
    paras = get_docx_paragraphs(orig_path)

    # 2. Read markdown
    with open(conv_path, 'r', encoding='utf-8') as f:
        md_content = f.read()
    md_lines = md_content.split('\n')

    # 3. Check each paragraph
    found = 0
    missing = []
    for p in paras:
        if check_paragraph_in_md(p, md_content):
            found += 1
        else:
            missing.append(p)

    print(f"\n  PARAGRAPHS: {found}/{len(paras)} found in markdown")
    if missing:
        print(f"  MISSING PARAGRAPHS ({len(missing)}):")
        for i, m in enumerate(missing):
            display = m[:150] + "..." if len(m) > 150 else m
            print(f"    [{i+1}] \"{display}\"")

    # 4. Images
    img_rel_count, img_inline_count = get_docx_images(orig_path)
    md_img_refs = re.findall(r'!\[.*?\]', md_content)
    print(f"\n  IMAGES: {img_rel_count} image relationships in DOCX, {len(md_img_refs)} ![...] refs in markdown")
    if md_img_refs:
        for ref in md_img_refs[:10]:
            print(f"    {ref}")
        if len(md_img_refs) > 10:
            print(f"    ... and {len(md_img_refs)-10} more")

    # 5. Tables
    tables = get_docx_tables(orig_path)
    print(f"\n  TABLES: {len(tables)} tables in original DOCX")

    # Check if tables are converted to KV format
    kv_patterns = re.findall(r'^[^#\n].+?:\s+.+$', md_content, re.MULTILINE)
    pipe_tables = re.findall(r'^\|.+\|$', md_content, re.MULTILINE)
    print(f"    KV-style lines in markdown: {len(kv_patterns)}")
    print(f"    Pipe table lines in markdown: {len(pipe_tables)}")

    if tables:
        # Check table data preservation
        total_cells = 0
        found_cells = 0
        for table in tables:
            for row in table:
                for cell in row:
                    cell_text = cell.strip()
                    if cell_text and len(cell_text) > 2:
                        total_cells += 1
                        if normalize(cell_text) in normalize(md_content) or cell_text in md_content:
                            found_cells += 1
        if total_cells > 0:
            print(f"    Table cell content: {found_cells}/{total_cells} cells found in markdown ({found_cells*100//total_cells}%)")

    # 6. HTML entities check
    html_entities = []
    for i, line in enumerate(md_lines, 1):
        if '&amp;' in line:
            html_entities.append((i, '&amp;', line.strip()[:100]))
        if '&gt;' in line:
            html_entities.append((i, '&gt;', line.strip()[:100]))
        if '&lt;' in line:
            html_entities.append((i, '&lt;', line.strip()[:100]))
        if '&nbsp;' in line:
            html_entities.append((i, '&nbsp;', line.strip()[:100]))

    print(f"\n  HTML ENTITIES: {len(html_entities)} found")
    for ln, ent, content in html_entities[:10]:
        print(f"    Line {ln}: {ent} in \"{content}\"")

    # 7. Escaped characters check
    escaped_underscores = re.findall(r'\\_', md_content)
    print(f"\n  ESCAPED UNDERSCORES (\\_): {len(escaped_underscores)} occurrences")

    # Check for duplicate escaped lines (e.g., STATUS\_CODE and STATUS_CODE)
    esc_lines = []
    for i, line in enumerate(md_lines, 1):
        if '\\_' in line:
            esc_lines.append((i, line.strip()[:120]))
    if esc_lines:
        print(f"  Lines with escaped underscores:")
        for ln, content in esc_lines[:15]:
            print(f"    Line {ln}: {content}")
        if len(esc_lines) > 15:
            print(f"    ... and {len(esc_lines)-15} more")

    # Check for duplicate lines
    seen = {}
    duplicates = []
    for i, line in enumerate(md_lines, 1):
        stripped = line.strip()
        if stripped and len(stripped) > 10:
            if stripped in seen:
                duplicates.append((i, seen[stripped], stripped[:100]))
            else:
                seen[stripped] = i

    print(f"\n  DUPLICATE LINES: {len(duplicates)} found")
    for ln, first_ln, content in duplicates[:10]:
        print(f"    Line {ln} duplicates line {first_ln}: \"{content}\"")
    if len(duplicates) > 10:
        print(f"    ... and {len(duplicates)-10} more")

    # 8. Short paragraph preservation check
    short_paras = [p for p in paras if len(p) < 20]
    short_found = sum(1 for p in short_paras if check_paragraph_in_md(p, md_content))
    print(f"\n  SHORT PARAGRAPHS (<20 chars): {short_found}/{len(short_paras)} preserved")
    short_missing = [p for p in short_paras if not check_paragraph_in_md(p, md_content)]
    if short_missing:
        for p in short_missing[:10]:
            print(f"    Missing short: \"{p}\"")

    # Quality assessment
    para_pct = (found / len(paras) * 100) if paras else 100
    issues = len(html_entities) + len(duplicates) + len(missing)

    if para_pct >= 98 and issues == 0:
        quality = "PERFECT"
    elif para_pct >= 95 and issues <= 3:
        quality = "GOOD"
    elif para_pct >= 85:
        quality = "MODERATE"
    else:
        quality = "POOR"

    print(f"\n  >>> QUALITY: {quality} (paragraphs: {para_pct:.1f}%, issues: {issues})")

if __name__ == "__main__":
    print("DEEP CONTENT COMPARISON OF 10 DOCX FILES")
    print("=" * 80)

    for i, (orig, conv) in enumerate(FILES):
        try:
            analyze_file(i, orig, conv)
        except Exception as e:
            print(f"\n  ERROR processing file {i+1}: {e}")
            import traceback
            traceback.print_exc()

    print("\n" + "=" * 80)
    print("COMPARISON COMPLETE")
