#!/usr/bin/env python3
"""
Standalone markdown chunker for RAG.

Extracted from backend/app/services/document_service.py with:
- Token-based splitting (tiktoken or fallback character-based)
- Sentence-aware boundaries for large paragraphs
- Protects markdown image links from being split
- Section-aware chunking with header hierarchy context

Usage:
    from step4_chunk.chunker import MarkdownChunker
    chunker = MarkdownChunker(chunk_size=2000, overlap=200)
    chunks = chunker.chunk_with_context(text, document_title="My Doc")
"""

import re
from typing import List

# Try to use tiktoken for accurate token counting, fallback to char-based
try:
    import tiktoken
    _tokenizer = tiktoken.get_encoding("cl100k_base")

    def _count_tokens(text: str) -> int:
        return len(_tokenizer.encode(text))
except ImportError:
    _tokenizer = None

    def _count_tokens(text: str) -> int:
        # Rough approximation: ~4 chars per token
        return len(text) // 4


class MarkdownChunker:
    """Chunk markdown text for RAG, preserving image links and section context."""

    def __init__(self, chunk_size: int = 2000, overlap: int = 200):
        """
        Args:
            chunk_size: Max tokens per chunk
            overlap: Tokens to overlap between chunks
        """
        self.chunk_size = chunk_size
        self.overlap = overlap
        self._img_pattern = re.compile(r'!\[[^\]]*\]\([^)]+\)')

    def simple_chunk(self, text: str) -> List[str]:
        """
        Simple text chunking with overlap.
        Protects markdown image links and URLs from being cut in the middle.
        """
        if not text or not text.strip():
            return []

        chunks = []
        start = 0
        text_length = len(text)

        while start < text_length:
            end = start + self.chunk_size
            chunk = text[start:end]

            # Try to break at newline to avoid cutting mid-sentence
            if end < text_length:
                last_newline = chunk.rfind('\n')
                if last_newline > self.chunk_size * 0.7:
                    end = start + last_newline + 1
                    chunk = text[start:end]

            # PROTECT IMAGE LINKS: Adjust end position
            if end < text_length:
                end = self._adjust_boundary_for_images(text, start, end)
                chunk = text[start:end]

            if chunk.strip():
                chunks.append(chunk.strip())

            # Move start with overlap
            start = end - self.overlap
            if start <= 0:
                start = end

        return chunks

    def chunk_with_context(
        self,
        text: str,
        document_title: str = "",
        add_context: bool = True,
    ) -> List[dict]:
        """
        Split text into chunks with contextual metadata.

        Returns list of dicts:
            [{"text": "...", "context": "...", "section": "...", "index": 0, "has_images": bool}, ...]
        """
        if not text.strip():
            return []

        sections = self._extract_sections(text)
        chunks = []
        chunk_index = 0

        for section in sections:
            section_title = section["title"]
            section_content = section["content"]
            parent_headers = section["parent_headers"]

            section_chunks = self._chunk_section(section_content)

            for i, chunk_content in enumerate(section_chunks):
                if not chunk_content.strip():
                    continue

                # Build context prefix
                context_parts = []
                if add_context:
                    if document_title:
                        context_parts.append(f"[Tài liệu: {document_title}]")
                    if parent_headers:
                        context_parts.append(f"[Phần: {' > '.join(parent_headers)}]")
                    if section_title:
                        context_parts.append(f"[Mục: {section_title}]")
                    if len(section_chunks) > 1:
                        context_parts.append(f"[Phần {i+1}/{len(section_chunks)}]")

                context = "\n".join(context_parts)
                full_text = f"{context}\n\n{chunk_content}" if context else chunk_content

                has_images = bool(self._img_pattern.search(chunk_content))

                chunks.append({
                    "index": chunk_index,
                    "text": full_text,
                    "context": context,
                    "section": section_title,
                    "parent_headers": parent_headers,
                    "has_images": has_images,
                })
                chunk_index += 1

        return chunks

    def _adjust_boundary_for_images(self, text: str, start: int, end: int) -> int:
        """Adjust chunk end position to avoid cutting markdown image links."""
        window_start = max(start, end - 300)
        window_end = min(len(text), end + 300)

        for match in self._img_pattern.finditer(text[window_start:window_end]):
            img_start = window_start + match.start()
            img_end = window_start + match.end()

            if img_start < end < img_end:
                # Include full image if it doesn't make chunk too big (50% overflow)
                if img_end - start <= self.chunk_size * 1.5:
                    return img_end
                # Otherwise cut before the image
                else:
                    return img_start

        return end

    def _extract_sections(self, text: str) -> List[dict]:
        """Extract sections from markdown based on headers, tracking hierarchy."""
        lines = text.split('\n')
        sections = []
        current_section = {
            "title": "",
            "content": [],
            "parent_headers": [],
            "level": 0,
        }
        header_stack = []

        for line in lines:
            header_match = re.match(r'^(#{1,6})\s+(.+)$', line)

            if header_match:
                # Save previous section
                if current_section["content"]:
                    section_text = '\n'.join(current_section["content"]).strip()
                    if section_text:
                        sections.append({
                            "title": current_section["title"],
                            "content": section_text,
                            "parent_headers": current_section["parent_headers"].copy(),
                        })

                level = len(header_match.group(1))
                title = header_match.group(2).strip()

                while header_stack and header_stack[-1][0] >= level:
                    header_stack.pop()

                parent_headers = [h[1] for h in header_stack]
                header_stack.append((level, title))

                current_section = {
                    "title": title,
                    "content": [line],
                    "parent_headers": parent_headers,
                    "level": level,
                }
            else:
                current_section["content"].append(line)

        # Last section
        if current_section["content"]:
            section_text = '\n'.join(current_section["content"]).strip()
            if section_text:
                sections.append({
                    "title": current_section["title"],
                    "content": section_text,
                    "parent_headers": current_section["parent_headers"].copy(),
                })

        if not sections:
            sections.append({"title": "", "content": text, "parent_headers": []})

        return sections

    def _get_overlap_text(self, text: str, overlap_tokens: int) -> str:
        """Get last N tokens worth of text for overlap."""
        if not text:
            return ""
        # Approximate: take last overlap_tokens * 4 chars
        chars = overlap_tokens * 4
        if len(text) <= chars:
            return text
        # Try to break at a sentence or newline
        overlap_text = text[-chars:]
        newline_pos = overlap_text.find('\n')
        if newline_pos > 0 and newline_pos < len(overlap_text) * 0.5:
            overlap_text = overlap_text[newline_pos + 1:]
        return overlap_text

    def _chunk_section(self, text: str) -> List[str]:
        """
        Chunk a section's content with overlap.
        Token-based splitting with sentence awareness for large paragraphs.
        Extracted from document_service.py.
        """
        if not text.strip():
            return []

        paragraphs = re.split(r'\n\s*\n', text)
        chunks = []
        current_chunk = ""
        current_tokens = 0

        for para in paragraphs:
            para = para.strip()
            if not para:
                continue

            para_tokens = _count_tokens(para)

            # If single paragraph exceeds chunk size, split by sentences
            if para_tokens > self.chunk_size:
                if current_chunk.strip():
                    chunks.append(current_chunk.strip())
                    current_chunk = ""
                    current_tokens = 0

                sentences = re.split(r'(?<=[.!?。！？])\s+', para)
                for sentence in sentences:
                    sentence = sentence.strip()
                    if not sentence:
                        continue

                    sent_tokens = _count_tokens(sentence)

                    if current_tokens + sent_tokens > self.chunk_size:
                        if current_chunk.strip():
                            chunks.append(current_chunk.strip())
                        overlap_text = self._get_overlap_text(current_chunk, self.overlap)
                        current_chunk = overlap_text + sentence + " "
                        current_tokens = _count_tokens(current_chunk)
                    else:
                        current_chunk += sentence + " "
                        current_tokens += sent_tokens
                continue

            # Check if adding paragraph exceeds chunk size
            if current_tokens + para_tokens > self.chunk_size:
                if current_chunk.strip():
                    chunks.append(current_chunk.strip())
                overlap_text = self._get_overlap_text(current_chunk, self.overlap)
                current_chunk = overlap_text + para + "\n\n"
                current_tokens = _count_tokens(current_chunk)
            else:
                current_chunk += para + "\n\n"
                current_tokens += para_tokens

        if current_chunk.strip():
            chunks.append(current_chunk.strip())

        return chunks
