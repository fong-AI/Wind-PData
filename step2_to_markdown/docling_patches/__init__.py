"""
Monkey-patch Docling's serializer to preserve short paragraphs.

Docling filters out paragraphs that serialize to empty text via truthy checks,
which causes short Vietnamese UI navigation text like "Chọn Menu", "Cấu hình"
to be silently dropped when they appear as standalone paragraphs.

Patches applied:
1. common.py get_parts(): Remove `if part.text` filter so all parts are kept.
2. markdown.py inline/fallback serializers: Change `if p.text` to `if p.text is not None`
   so empty strings are preserved in joins.

Usage:
    from step2_to_markdown.docling_patches import apply_patches
    apply_patches()  # Call once before using Docling
"""

_applied = False


def apply_patches():
    """Apply patches to Docling serializer to not filter short paragraphs."""
    global _applied
    if _applied:
        return
    _applied = True

    from docling_core.transforms.serializer import common as common_mod
    from docling_core.transforms.serializer import markdown as md_mod

    # --- Patch 1: common.py BaseDocSerializer.get_parts ---
    # Remove the `if part.text or not add_content` filter on line 520.
    _orig_get_parts = common_mod.BaseDocSerializer.get_parts

    def _patched_get_parts(self, item=None, *, traverse_pictures=False,
                           list_level=0, is_inline_scope=False,
                           visited=None, **kwargs):
        parts = []
        my_visited = visited if visited is not None else set()
        params = self.params.merge_with_patch(patch=kwargs)

        from docling_core.transforms.serializer.common import _iterate_items
        for node, lvl in _iterate_items(
            node=item,
            doc=self.doc,
            layers=params.layers,
            traverse_pictures=params.traverse_pictures,
            add_page_breaks=self.requires_page_break(),
        ):
            if node.self_ref in my_visited:
                continue
            else:
                my_visited.add(node.self_ref)

            part = self.serialize(
                item=node,
                list_level=list_level,
                is_inline_scope=is_inline_scope,
                visited=my_visited,
                **(dict(level=lvl) | kwargs),
            )
            # PATCHED: always append, do not filter by truthy part.text
            parts.append(part)

        return parts

    common_mod.BaseDocSerializer.get_parts = _patched_get_parts

    # --- Patch 2: markdown.py MarkdownInlineSerializer.serialize ---
    _orig_inline_serialize = md_mod.MarkdownInlineSerializer.serialize

    def _patched_inline_serialize(self, *, item, doc_serializer, doc,
                                  list_level=0, visited=None, **kwargs):
        my_visited = visited if visited is not None else set()
        parts = doc_serializer.get_parts(
            item=item,
            list_level=list_level,
            is_inline_scope=True,
            visited=my_visited,
            **kwargs,
        )
        # PATCHED: use `is not None` instead of truthy check
        text_res = " ".join([p.text for p in parts if p.text is not None])
        from docling_core.transforms.serializer.common import create_ser_result
        return create_ser_result(text=text_res, span_source=parts)

    md_mod.MarkdownInlineSerializer.serialize = _patched_inline_serialize

    # --- Patch 3: markdown.py MarkdownFallbackSerializer.serialize ---
    _orig_fallback_serialize = md_mod.MarkdownFallbackSerializer.serialize

    def _patched_fallback_serialize(self, *, item, doc_serializer, doc, **kwargs):
        from docling_core.transforms.serializer.common import create_ser_result
        from docling_core.types.doc.document import GroupItem, DocItem
        if isinstance(item, GroupItem):
            parts = doc_serializer.get_parts(item=item, **kwargs)
            # PATCHED: use `is not None` instead of truthy check
            text_res = "\n\n".join([p.text for p in parts if p.text is not None])
            return create_ser_result(text=text_res, span_source=parts)
        else:
            return create_ser_result(
                text="<!-- missing-text -->",
                span_source=item if isinstance(item, DocItem) else [],
            )

    md_mod.MarkdownFallbackSerializer.serialize = _patched_fallback_serialize

    print("[docling_patches] Applied paragraph absorption fix to Docling serializer.")
