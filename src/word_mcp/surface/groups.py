"""Which tool each op lives on: the measured grouping, unchanged.

The grouping comes from 596 measured model runs over the surface; membership is
unchanged. Order within a tool is most-used first: ops
sorted by how often those runs called them (3,568 run files), ties
and never-called ops in the shim's order. It is the order the op lines
appear in the tool description, so the ops a model needs most are read
first and never fall past the 2,048-character cut into the op parameter.

word_help is generated from the registry and holds no ops.
"""

from __future__ import annotations

HELP_TOOL = "word_help"

GROUPS: dict[str, tuple[str, ...]] = {
    "word_read": (
        "get_text", "get_document_view", "find_text", "list_elements",
        "get_headers_footers", "get_document_info", "com_word_status", "validate",
        "diagnose_document", "get_workflows", "get_styles", "get_outline", "get_table",
        "get_comments", "get_tracked_changes", "get_server_info", "structured_diff",
        "get_paragraph_format", "word_count", "get_revision_report", "comment_report",
        "get_protection", "detect_citation_system", "parse_references",
    ),
    "word_edit": (
        "insert_paragraphs", "search_and_replace", "delete_paragraphs", "insert_break",
        "apply_edits", "delete_element", "stamp_anchors", "set_paragraph_text",
        "redact_text",
    ),
    "word_format": (
        "define_style", "apply_style", "format_text", "set_paragraph_format",
        "change_heading_level", "apply_manuscript_format",
    ),
    "word_structure": (
        "set_header_footer", "set_section_properties", "insert_list", "create_table",
        "set_table_properties", "set_cells", "delete_table", "modify_table_structure",
        "format_cells", "sort_table", "import_table", "set_list_numbering",
        "set_page_numbers", "setup_chapter_headers", "move_section",
    ),
    "word_media": (
        "insert_image", "insert_field", "set_image", "export_images", "insert_chart",
        "set_chart_data", "insert_equation", "set_textbox_text", "insert_hyperlink",
        "insert_content_control", "set_content_control", "set_form_fields",
    ),
    "word_review": (
        "manage_comment", "resolve_revisions", "anonymize_for_review",
        "deanonymize_document", "prepare_for_submission", "set_track_changes",
        "retrack_changes",
    ),
    "word_references": (
        "manage_note", "insert_caption", "insert_reference_list", "insert_bookmark",
        "convert_notes", "insert_cross_reference", "mark_index_entry",
        "insert_citation", "insert_zotero_citation", "search_zotero_library",
        "manage_source", "set_bibliography_style", "convert_citation_style",
    ),
    "word_document": (
        "insert_document", "copy_document", "create_document", "manage_backups",
        "set_document_properties", "split_document", "copy_table", "apply_template",
        "fill_template", "mail_merge", "assemble_front_matter",
        "set_document_protection", "set_watermark", "fix_accessibility", "export_table",
    ),
    "word_app": (
        "com_save_document", "live_insert_at_cursor", "live_set_track_changes",
        "com_refresh_fields", "com_validate_opens_clean", "com_multi_document",
        "com_import_pdf", "com_export_pdf", "live_scroll_to", "live_repair",
        "com_proofing_errors", "com_readability_statistics", "update_now",
        "update_notices",
    ),
}

READ_ONLY_GROUPS = frozenset({"word_read"})

TOOL_NAMES: tuple[str, ...] = tuple(GROUPS) + (HELP_TOOL,)

OP_GROUP: dict[str, str] = {op: tool for tool, ops in GROUPS.items() for op in ops}


def group_of(op: str) -> str | None:
    return OP_GROUP.get(op)
