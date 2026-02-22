#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Investigate Google Docs URL corruption patterns in markdown files.
"""

import re
from pathlib import Path

OUTPUT_DIR = Path(r"D:\py\Tiền xử lí data\output\step3_cleaned\929-Odoo - Hino")

def find_google_urls(content):
    """Find all Google Docs/Sheets URLs and check for corruption."""
    results = []

    # Pattern for Google Docs/Sheets URLs (including those with spaces in doc ID)
    # Match up to ) for markdown links or whitespace/end of line
    google_pattern = r'https?://docs\.google\.com/[^\)]*?(?=[\)\s]|$)'

    lines = content.split('\n')
    for i, line in enumerate(lines, 1):
        matches = re.findall(google_pattern, line, re.IGNORECASE)
        for url in matches:
            # Check if URL has spaces in the document ID
            doc_id_match = re.search(r'/d/([^/]+)/', url)
            if doc_id_match:
                doc_id = doc_id_match.group(1)
                if ' ' in doc_id:
                    results.append({
                        'line': i,
                        'url': url,
                        'doc_id': doc_id,
                        'has_spaces': True,
                        'context': line.strip()[:200]
                    })
                else:
                    results.append({
                        'line': i,
                        'url': url,
                        'doc_id': doc_id,
                        'has_spaces': False,
                        'context': line.strip()[:200]
                    })

    return results

def scan_all_files():
    """Scan all markdown files for Google URLs."""
    all_results = {}

    for md_file in OUTPUT_DIR.rglob('*.md'):
        try:
            with open(md_file, 'r', encoding='utf-8') as f:
                content = f.read()

            results = find_google_urls(content)
            if results:
                rel_path = md_file.relative_to(OUTPUT_DIR)
                all_results[str(rel_path)] = results
        except Exception as e:
            print(f"Error reading {md_file}: {e}")

    return all_results

def main():
    print("=" * 80)
    print("GOOGLE DOCS URL CORRUPTION INVESTIGATION")
    print("=" * 80)
    print()

    results = scan_all_files()

    if not results:
        print("No Google Docs/Sheets URLs found.")
        return

    total_urls = 0
    corrupted_urls = 0

    for file_path, urls in sorted(results.items()):
        print(f"\n{'=' * 80}")
        print(f"FILE: {file_path}")
        print('=' * 80)

        for url_info in urls:
            total_urls += 1
            if url_info['has_spaces']:
                corrupted_urls += 1
                print(f"\n[CORRUPTED] Line {url_info['line']}")
                print(f"  Document ID: '{url_info['doc_id']}'")
                print(f"  Full URL: {url_info['url']}")
                print(f"  Context: {url_info['context']}")

                # Show corrected version
                corrected_id = url_info['doc_id'].replace(' ', '')
                corrected_url = url_info['url'].replace(url_info['doc_id'], corrected_id)
                print(f"  CORRECTED ID: '{corrected_id}'")
                print(f"  CORRECTED URL: {corrected_url}")
            else:
                print(f"\n[OK] Line {url_info['line']}")
                print(f"  Document ID: '{url_info['doc_id']}'")
                print(f"  Context: {url_info['context'][:80]}...")

    print("\n" + "=" * 80)
    print("SUMMARY")
    print("=" * 80)
    print(f"Total Google Docs/Sheets URLs found: {total_urls}")
    print(f"Corrupted URLs (with spaces): {corrupted_urls}")
    print(f"Clean URLs: {total_urls - corrupted_urls}")
    print(f"Corruption rate: {corrupted_urls / total_urls * 100:.1f}%" if total_urls > 0 else "N/A")
    print()

if __name__ == '__main__':
    main()
