#!/usr/bin/env python3
"""
Fix markdown links where display text is a URL but differs from the actual URL.

Docling sometimes drops characters (especially '&') from the display text
of hyperlinks while keeping the actual URL correct. This module fixes that
by replacing the display text with the actual URL when they should match.

Example:
    Before: [https://example.com/a=1bcids=2](https://example.com/a=1&b&cids=2)
    After:  [https://example.com/a=1&b&cids=2](https://example.com/a=1&b&cids=2)
"""

import re


def _fix_url_spaces(content: str) -> str:
    """Remove spaces from within URLs and fix broken link formats.

    Docling sometimes inserts spaces into URLs (especially Google Docs
    document IDs) during DOCX conversion. Also fixes:
    - Backslashes in URLs (https:\\path -> https://path)
    - Broken links like [URL) missing ]( separator

    Example:
        Before: [text](https://docs.google.com/spreadsheets/d/1P7zgy CLUn MWLZs/edit)
        After:  [text](https://docs.google.com/spreadsheets/d/1P7zgyCLUnMWLZs/edit)
    """
    # Step 1: Fix broken markdown links [URL) → [URL](URL)
    # These are links where ]( separator is missing, producing [url)
    def _fix_broken_link(m):
        url = m.group(1).replace(' ', '').replace('\\', '/')
        return f'[{url}]({url})'

    content = re.sub(
        r'\[(https?://[^\]\)]+)\)',
        _fix_broken_link,
        content
    )

    # Step 2: Fix URLs in proper markdown links [text](URL)
    # Remove spaces and fix backslashes in the URL part
    def _fix_link_url(m):
        prefix = m.group(1)  # [text](
        url = m.group(2).replace(' ', '').replace('\\', '/')
        return prefix + url + ')'

    content = re.sub(
        r'(\[[^\]]*\]\()(https?://[^)]+)\)',
        _fix_link_url,
        content
    )
    return content


def fix_markdown_links(content: str) -> str:
    """Fix markdown links: remove URL spaces, fix mangled display text.

    For links like [display_url](actual_url) where display_url looks like
    a URL but has missing characters compared to actual_url, replace
    display_url with actual_url.
    """
    # Step 1: Remove spaces from URLs (e.g. Google Docs doc IDs)
    content = _fix_url_spaces(content)

    # Step 2: Fix display text that is a mangled URL
    def _fix_link(match):
        display = match.group(1)
        url = match.group(2)

        # Only fix if display text looks like a URL
        if not re.match(r'https?://', display):
            return match.group(0)

        # If they're already identical, no fix needed
        if display == url:
            return match.group(0)

        # Display text is a URL but differs from actual URL -> use actual URL
        return f'[{url}]({url})'

    # Match markdown links: [text](url)
    # Be careful not to match image links ![alt](src)
    pattern = r'(?<!!)\[([^\]]+)\]\((https?://[^\)]+)\)'
    return re.sub(pattern, _fix_link, content)
