#!/usr/bin/env python3
"""Test the URL space removal fix."""
import re

def _fix_url_spaces(text):
    """Remove spaces from within URLs (path and query string portions).

    Handles:
    - Markdown links: [text](https://example.com/path with spaces?key=val ue)
    - Bare URLs: https://example.com/path with spaces?key=val ue
    - URLs followed by punctuation, end of line, or whitespace

    Examples of broken URLs that get fixed:
    - https://docs.google.com/document/d/1e8Wqj Y3_a YHrvwyt_nl EBc/edit
      → https://docs.google.com/document/d/1e8WqjY3_aYHrvwyt_nlEBc/edit
    - view_type=form cids=1 → view_type=form&cids=1
    """
    # Step 1: Fix URLs in markdown links [text](URL)
    # This handles URLs inside parentheses in markdown link syntax
    text = re.sub(
        r'(\[[^\]]*\]\()(https?://[^)]+)\)',
        lambda m: m.group(1) + m.group(2).replace(' ', '') + ')',
        text
    )

    # Step 2: Fix bare URLs (not in markdown links)
    # Match: https://domain/path with spaces?query with spaces
    # Strategy: Match protocol + URL parts that may have spaces, then remove spaces
    # But avoid matching URLs already in markdown link parentheses
    #
    # Pattern breakdown:
    # - (?<!\]\() - negative lookbehind: not preceded by ]( (markdown link)
    # - (https?://) - capture protocol
    # - ([^\s)]+) - URL start: non-space, non-) chars (domain and initial path)
    # - (\s+[^\s)]+)* - zero or more: space(s) + non-space chars (broken URL parts)
    # - (?=\s|$|:) - lookahead: followed by space, end of line, or : (separator)
    #
    # The (?=\s|$|:) prevents matching ": text" after URL like "https://site.com/: info"
    def _remove_spaces_from_bare_url(match):
        protocol = match.group(1)
        # Combine all URL parts and remove spaces
        url_parts = ''.join(g for g in match.groups()[1:] if g)
        return protocol + url_parts.replace(' ', '')

    text = re.sub(
        r'(?<!\]\()(https?://)([^\s)]+)(\s+[^\s)]+)*(?=\s|$|:)',
        _remove_spaces_from_bare_url,
        text
    )

    return text


# Test cases
test_cases = [
    # === REAL-WORLD EXAMPLES FROM THE ACTUAL FILES ===

    # 1. Real broken Google Docs URL (bare URL with spaces in path)
    (
        "https://docs.google.com/document/d/1e8Wqj Y3_a YHrvwyt_nl EBc RFwc9p0EUmx2y M8T7s VAI/edit#",
        "https://docs.google.com/document/d/1e8WqjY3_aYHrvwyt_nlEBcRFwc9p0EUmx2yM8T7sVAI/edit#"
    ),

    # 2. Real broken Hino URL (bare URL with missing & before cids)
    (
        "https://hino.hungnamecommerce.com/web#id=61&action=446&model=quy.trinh.cpa&view_type=form cids=1&menu_id=325",
        "https://hino.hungnamecommerce.com/web#id=61&action=446&model=quy.trinh.cpa&view_type=form&cids=1&menu_id=325"
    ),

    # 3. Markdown link with spaces in URL
    (
        "[Link](https://docs.google.com/spreadsheets/d/1A0g FTk3Emt RVg8V-j EMbmb6l N68q5RFKKGx RWXRhr QY/edit#gid=1026349802)",
        "[Link](https://docs.google.com/spreadsheets/d/1A0gFTk3EmtRVg8V-jEMbmb6lN68q5RFKKGxRWXRhrQY/edit#gid=1026349802)"
    ),

    # === GENERAL TEST CASES ===

    # 4. Markdown links with spaces
    (
        "[Click here](https://docs.google.com/spreadsheets/d/1DtL2HHyQzp2TRDN maQWGVSMiGkYt50w/edit?usp=sharing&ouid=113173155523148430427)",
        "[Click here](https://docs.google.com/spreadsheets/d/1DtL2HHyQzp2TRDNmaQWGVSMiGkYt50w/edit?usp=sharing&ouid=113173155523148430427)"
    ),

    # 5. Bare URLs with spaces in path
    (
        "Visit https://example.com/path with spaces/file.html for more info",
        "Visit https://example.com/pathwithspaces/file.html for more info"
    ),

    # 6. URL at end of line
    (
        "Check this URL: https://example.com/path with spaces",
        "Check this URL: https://example.com/pathwithspaces"
    ),

    # 7. Multiple URLs (markdown links)
    (
        "[Link1](https://site1.com/path one) and [Link2](https://site2.com/path two)",
        "[Link1](https://site1.com/pathone) and [Link2](https://site2.com/pathtwo)"
    ),

    # 8. URL with query parameters containing spaces
    (
        "[Search](https://example.com/search?q=hello world&page=1)",
        "[Search](https://example.com/search?q=helloworld&page=1)"
    ),

    # 9. Bare URL followed by text
    (
        "Visit https://example.com/page test to see more",
        "Visit https://example.com/pagetest to see more"
    ),

    # 10. Mixed: markdown link + bare URL
    (
        "[Report](https://docs.google.com/spreadsheets/d/1SoqvrYQym7JG355 Kca2qzH NDL4Cblr/edit) and https://example.com/path with spaces",
        "[Report](https://docs.google.com/spreadsheets/d/1SoqvrYQym7JG355Kca2qzHNDL4Cblr/edit) and https://example.com/pathwithspaces"
    ),

    # 11. URL should NOT remove space after colon (this is credentials, not part of URL)
    # The URL ends at .com/, the rest is separate text
    (
        "- https://hino.hungnamecommerce.com/: admin/admin",
        "- https://hino.hungnamecommerce.com/: admin/admin"
    ),

    # 12. Multiple bare URLs with spaces
    (
        "https://site1.com/path one\n\nhttps://site2.com/path two",
        "https://site1.com/pathone\n\nhttps://site2.com/pathtwo"
    ),
]

print("Testing URL space removal fix...\n")
print("=" * 80)

all_passed = True
for i, (input_text, expected) in enumerate(test_cases, 1):
    result = _fix_url_spaces(input_text)
    passed = result == expected
    all_passed = all_passed and passed

    status = "✓ PASS" if passed else "✗ FAIL"
    print(f"\nTest {i}: {status}")
    print(f"Input:    {input_text}")
    print(f"Expected: {expected}")
    print(f"Got:      {result}")

    if not passed:
        print(f"MISMATCH!")

print("\n" + "=" * 80)
if all_passed:
    print("✓ All tests passed!")
else:
    print("✗ Some tests failed!")

print("\n" + "=" * 80)
