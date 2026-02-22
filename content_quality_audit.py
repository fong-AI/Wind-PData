"""
Deep content quality audit for markdown files
Checks for various data quality, structure, and formatting issues
"""
import os
import re
import json
from pathlib import Path
from collections import defaultdict
from datetime import datetime

# Vietnamese diacritics test words
VIETNAMESE_TEST_WORDS = ['được', 'thông', 'không', 'người', 'việc', 'công', 'các', 'này', 'từ', 'có']

class ContentAuditor:
    def __init__(self):
        self.issues = defaultdict(list)
        self.stats = defaultdict(int)

    def check_key_value_format_issues(self, content, filepath):
        """Check for key-value format issues in xlsx-sourced files"""
        # Find all record blocks (lines starting with '- **Key**:')
        record_pattern = r'^- \*\*(.+?)\*\*:\s*(.*)$'

        current_record = []
        record_start_line = 0

        lines = content.split('\n')
        for i, line in enumerate(lines, 1):
            match = re.match(record_pattern, line)
            if match:
                current_record.append((match.group(1), match.group(2), i))
            else:
                # End of record
                if current_record:
                    self._analyze_record(current_record, filepath, record_start_line)
                    current_record = []
                    record_start_line = i + 1

        # Check last record
        if current_record:
            self._analyze_record(current_record, filepath, record_start_line)

    def _analyze_record(self, record, filepath, start_line):
        """Analyze a single record for issues"""
        if not record:
            return

        keys = [k for k, v, _ in record]
        values = [v for k, v, _ in record]

        # Check 1: All fields have same key prefix (repeated header bug)
        if len(keys) >= 2:
            # Extract common prefix
            prefixes = []
            for key in keys:
                # Try to find if key has repeated structure like "Tên dự án Tên dự án"
                words = key.split()
                if len(words) >= 2:
                    half = len(words) // 2
                    first_half = ' '.join(words[:half])
                    second_half = ' '.join(words[half:2*half])
                    if first_half == second_half:
                        prefixes.append(first_half)
                    else:
                        prefixes.append(key)
                else:
                    prefixes.append(key)

            # Check if all keys are exactly the same
            if len(set(keys)) == 1:
                self.issues['key_value_format'].append({
                    'file': filepath,
                    'line': record[0][2],
                    'issue': 'All fields have identical key',
                    'key': keys[0],
                    'record_size': len(keys)
                })
                self.stats['repeated_key_bug'] += 1

        # Check 2: Single field record (possible data loss)
        if len(record) == 1:
            key, value, line = record[0]
            # If the value is substantial, might be missing structure
            if len(value) > 50 or '\n' in value:
                self.issues['key_value_format'].append({
                    'file': filepath,
                    'line': line,
                    'issue': 'Single-field record with substantial content',
                    'key': key,
                    'value_length': len(value)
                })
                self.stats['single_field_record'] += 1

        # Check 3: ColN keys (unnamed columns)
        for key, value, line in record:
            if re.search(r'\bCol\d+\b', key):
                self.issues['key_value_format'].append({
                    'file': filepath,
                    'line': line,
                    'issue': 'Unnamed column (ColN pattern)',
                    'key': key
                })
                self.stats['coln_keys'] += 1
                break  # Only report once per record

    def check_duplicate_records(self, content, filepath):
        """Check for exact duplicate records"""
        # Split content into potential record blocks
        record_pattern = r'(?:^|\n)((?:- \*\*.+?\*\*:.*\n)+)'
        records = re.findall(record_pattern, content, re.MULTILINE)

        seen = {}
        for record in records:
            record_clean = record.strip()
            if record_clean in seen:
                self.issues['key_value_format'].append({
                    'file': filepath,
                    'issue': 'Duplicate record found',
                    'first_occurrence': seen[record_clean],
                    'content_preview': record_clean[:100]
                })
                self.stats['duplicate_records'] += 1
            else:
                # Store first line number where this record appears
                seen[record_clean] = content[:content.find(record_clean)].count('\n') + 1

    def check_section_structure(self, content, filepath):
        """Check for section/structure issues"""
        lines = content.split('\n')

        for i, line in enumerate(lines, 1):
            # Check for sheet headers with no content
            if line.startswith('## ') and line.strip() != '##':
                # Check if there's content after this header
                next_content = False
                next_header = False
                for j in range(i, min(i + 10, len(lines))):
                    next_line = lines[j].strip()
                    if next_line and not next_line.startswith('#'):
                        next_content = True
                        break
                    if next_line.startswith('##') and j > i:
                        next_header = True
                        break

                if not next_content:
                    self.issues['section_structure'].append({
                        'file': filepath,
                        'line': i,
                        'issue': 'Sheet header with no content',
                        'header': line.strip()
                    })
                    self.stats['empty_sheet_headers'] += 1

            # Check for orphaned section headers
            if line.startswith('### ') and line.strip() != '###':
                next_content = False
                for j in range(i, min(i + 5, len(lines))):
                    next_line = lines[j].strip()
                    if next_line and not next_line.startswith('#'):
                        next_content = True
                        break

                if not next_content:
                    self.issues['section_structure'].append({
                        'file': filepath,
                        'line': i,
                        'issue': 'Orphaned section header',
                        'header': line.strip()
                    })
                    self.stats['orphaned_headers'] += 1

        # Check for very long unbroken text blocks
        paragraphs = content.split('\n\n')
        for i, para in enumerate(paragraphs):
            if len(para) > 2000 and '\n' not in para:
                line_num = content[:content.find(para)].count('\n') + 1
                self.issues['section_structure'].append({
                    'file': filepath,
                    'line': line_num,
                    'issue': 'Very long unbroken text block',
                    'length': len(para),
                    'preview': para[:100]
                })
                self.stats['long_text_blocks'] += 1

    def check_data_quality(self, content, filepath):
        """Check for data quality issues"""
        lines = content.split('\n')

        for i, line in enumerate(lines, 1):
            # Python repr artifacts
            if re.search(r'datetime\.datetime\(|datetime\.date\(', line):
                self.issues['data_quality'].append({
                    'file': filepath,
                    'line': i,
                    'issue': 'Python datetime repr found',
                    'content': line.strip()[:100]
                })
                self.stats['python_repr'] += 1

            if re.search(r'\bNone\b|\bTrue\b|\bFalse\b', line):
                # Only flag if it looks like Python value, not normal text
                if re.search(r':\s*(None|True|False)\s*$', line):
                    self.issues['data_quality'].append({
                        'file': filepath,
                        'line': i,
                        'issue': 'Python boolean/None value',
                        'content': line.strip()
                    })
                    self.stats['python_bool_none'] += 1

            # Check for wrong date formats (not YYYY-MM-DD)
            # Look for dates in key-value pairs
            date_match = re.search(r'\*\*.*?(?:date|ngày|thời gian|Date|Ngày).*?\*\*:\s*(.+?)(?:\n|$)', line, re.IGNORECASE)
            if date_match:
                date_value = date_match.group(1).strip()
                if date_value and date_value not in ['', 'N/A', 'None', '-']:
                    # Check if it's NOT in YYYY-MM-DD format
                    if not re.match(r'^\d{4}-\d{2}-\d{2}', date_value):
                        # But IS a date-like value
                        if re.search(r'\d{1,4}[/-]\d{1,2}[/-]\d{1,4}|\d{1,2}/\d{1,2}/\d{2,4}', date_value):
                            self.issues['data_quality'].append({
                                'file': filepath,
                                'line': i,
                                'issue': 'Date not in YYYY-MM-DD format',
                                'value': date_value
                            })
                            self.stats['wrong_date_format'] += 1

            # Unicode replacement character
            if '\ufffd' in line:
                self.issues['data_quality'].append({
                    'file': filepath,
                    'line': i,
                    'issue': 'Unicode replacement character (encoding issue)',
                    'content': line.strip()[:100]
                })
                self.stats['unicode_replacement'] += 1

            # Literal escaped newlines
            if '\\n' in line and not line.strip().startswith('```'):
                self.issues['data_quality'].append({
                    'file': filepath,
                    'line': i,
                    'issue': 'Literal escaped newline (\\n)',
                    'content': line.strip()[:100]
                })
                self.stats['escaped_newlines'] += 1

            # Empty bullet points
            if re.match(r'^\s*-\s*$', line):
                self.issues['data_quality'].append({
                    'file': filepath,
                    'line': i,
                    'issue': 'Empty bullet point',
                    'content': line
                })
                self.stats['empty_bullets'] += 1

    def check_vietnamese_text(self, content, filepath):
        """Check Vietnamese text quality"""
        # Check if Vietnamese diacritics are preserved
        has_vietnamese = False
        for word in VIETNAMESE_TEST_WORDS:
            if word in content:
                has_vietnamese = True
                break

        # If filename or path suggests Vietnamese content but no Vietnamese found
        if not has_vietnamese:
            # Check if there are Vietnamese-looking patterns without diacritics
            common_words_no_diacritic = ['duoc', 'khong', 'nguoi', 'viec', 'cong', 'tu']
            has_suspicious = any(word in content.lower() for word in common_words_no_diacritic)

            if has_suspicious:
                self.issues['vietnamese_text'].append({
                    'file': filepath,
                    'issue': 'Possible missing Vietnamese diacritics',
                    'note': 'Found Vietnamese-like words without diacritics'
                })
                self.stats['missing_diacritics'] += 1

        # Check for mojibake patterns
        # Common mojibake: Ä, Æ, Ã patterns where Vietnamese should be
        mojibake_pattern = r'[Ä|Æ|Ã]{2,}'
        if re.search(mojibake_pattern, content):
            matches = re.findall(r'.{0,20}[Ä|Æ|Ã]{2,}.{0,20}', content)
            for match in matches[:3]:  # Report first 3
                line_num = content[:content.find(match)].count('\n') + 1
                self.issues['vietnamese_text'].append({
                    'file': filepath,
                    'line': line_num,
                    'issue': 'Possible mojibake (garbled text)',
                    'content': match.strip()
                })
                self.stats['mojibake'] += 1

    def audit_file(self, filepath):
        """Audit a single markdown file"""
        try:
            with open(filepath, 'r', encoding='utf-8') as f:
                content = f.read()

            rel_path = str(filepath)

            # Run all checks
            self.check_key_value_format_issues(content, rel_path)
            self.check_duplicate_records(content, rel_path)
            self.check_section_structure(content, rel_path)
            self.check_data_quality(content, rel_path)
            self.check_vietnamese_text(content, rel_path)

            return True
        except Exception as e:
            print(f"Error reading {filepath}: {e}")
            return False

    def audit_directory(self, directory):
        """Audit all markdown files in directory recursively"""
        directory = Path(directory)
        md_files = list(directory.rglob('*.md'))

        print(f"Found {len(md_files)} markdown files to audit\n")
        print("=" * 80)

        files_checked = 0
        files_with_issues = 0

        for md_file in sorted(md_files):
            issues_before = sum(len(v) for v in self.issues.values())

            if self.audit_file(md_file):
                files_checked += 1

                issues_after = sum(len(v) for v in self.issues.values())
                if issues_after > issues_before:
                    files_with_issues += 1

        return files_checked, files_with_issues

    def print_report(self, files_checked, files_with_issues):
        """Print detailed findings report"""
        print("\n" + "=" * 80)
        print("DETAILED FINDINGS BY FILE")
        print("=" * 80 + "\n")

        # Group issues by file
        file_issues = defaultdict(lambda: defaultdict(list))
        for category, issue_list in self.issues.items():
            for issue in issue_list:
                file_issues[issue['file']][category].append(issue)

        # Print issues for each file
        for filepath in sorted(file_issues.keys()):
            print(f"\n📄 {filepath}")
            print("-" * 80)

            for category, issues in file_issues[filepath].items():
                print(f"\n  {category.upper().replace('_', ' ')}:")
                for issue in issues:
                    print(f"    • Line {issue.get('line', 'N/A')}: {issue['issue']}")
                    # Print relevant details
                    for key, value in issue.items():
                        if key not in ['file', 'line', 'issue']:
                            if isinstance(value, str) and len(value) > 80:
                                value = value[:77] + "..."
                            print(f"      {key}: {value}")

        # Print summary
        print("\n" + "=" * 80)
        print("SUMMARY")
        print("=" * 80)
        print(f"\nTotal files checked: {files_checked}")
        print(f"Files with issues: {files_with_issues}")
        print(f"Files without issues: {files_checked - files_with_issues}")

        print("\n\nISSUE COUNT BY CATEGORY:")
        print("-" * 80)

        categories = {
            'KEY-VALUE FORMAT ISSUES': [
                ('repeated_key_bug', 'All fields have identical key'),
                ('single_field_record', 'Single-field records'),
                ('coln_keys', 'ColN unnamed columns'),
                ('duplicate_records', 'Duplicate records')
            ],
            'SECTION/STRUCTURE ISSUES': [
                ('empty_sheet_headers', 'Empty sheet headers'),
                ('orphaned_headers', 'Orphaned section headers'),
                ('long_text_blocks', 'Long unbroken text blocks')
            ],
            'DATA QUALITY ISSUES': [
                ('python_repr', 'Python datetime repr'),
                ('python_bool_none', 'Python bool/None values'),
                ('wrong_date_format', 'Wrong date format'),
                ('unicode_replacement', 'Unicode replacement chars'),
                ('escaped_newlines', 'Literal \\n escapes'),
                ('empty_bullets', 'Empty bullet points')
            ],
            'VIETNAMESE TEXT ISSUES': [
                ('missing_diacritics', 'Missing diacritics'),
                ('mojibake', 'Mojibake (garbled text)')
            ]
        }

        total_issues = 0
        for category_name, stat_list in categories.items():
            category_total = sum(self.stats[stat] for stat, _ in stat_list)
            if category_total > 0:
                print(f"\n{category_name}: {category_total}")
                for stat, description in stat_list:
                    count = self.stats[stat]
                    if count > 0:
                        print(f"  • {description}: {count}")
                total_issues += category_total

        print(f"\n{'='*80}")
        print(f"TOTAL ISSUES FOUND: {total_issues}")
        print(f"{'='*80}")


if __name__ == "__main__":
    target_dir = r"D:\py\Tiền xử lí data\output\step3_cleaned\929-Odoo - Hino"

    auditor = ContentAuditor()
    files_checked, files_with_issues = auditor.audit_directory(target_dir)
    auditor.print_report(files_checked, files_with_issues)
