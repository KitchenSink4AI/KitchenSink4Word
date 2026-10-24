"""One real, valid call per op.

word_help's example for every op comes from here, and the op sweep
(tests/unit/test_family_op_sweep.py) runs EXACTLY these calls through each
op's tool over real stdio and requires each to succeed or refuse only for the
fixture's or the machine's state. So an example can never drift out of date:
an example that stops working fails the sweep.

Placeholders in braces are file names: word_help shows the realistic names in
EXAMPLE_FILES, and the sweep substitutes real paths. Ops outside NO_FILE also
take file_path (the document they work on).
"""

from __future__ import annotations

import copy as _copy
from typing import Any

BETA = {"search": {"text": "Beta paragraph"}}

#: op -> args.
EXAMPLES: dict[str, dict] = {
    "get_document_info": {}, "get_document_view": {}, "get_outline": {}, "get_text": {},
    "find_text": {"query": "Alpha"}, "get_table": {"table_index": 0},
    "list_elements": {"type": "tables"}, "get_headers_footers": {},
    "get_paragraph_format": {"start": 0}, "get_styles": {"names": ["Normal"]},
    "get_comments": {}, "get_tracked_changes": {}, "get_revision_report": {},
    "comment_report": {"files": ["{doc}"]},
    "structured_diff": {"old_path": "{doc}", "new_path": "{other}"},
    "get_protection": {}, "detect_citation_system": {}, "parse_references": {},
    "word_count": {}, "validate": {}, "diagnose_document": {}, "get_workflows": {},
    "get_server_info": {}, "com_word_status": {},
    "insert_paragraphs": {"paragraphs": [{"text": "New paragraph."}]},
    "set_paragraph_text": {"location": BETA, "new_text": "Rewritten."},
    "delete_paragraphs": {"start": 2, "end": 3},
    "search_and_replace": {"replacements": [{"find": "Beta", "replace": "Gamma"}]},
    "apply_edits": {"edits": [{"op": "insert", "location": BETA, "markdown": "Added."}]},
    "delete_element": {"type": "bookmark", "id": "sweep_bm"},
    "insert_break": {"type": "page", "location": BETA},
    "redact_text": {"targets": [{"find": "Beta"}]},
    "stamp_anchors": {},
    "apply_style": {"style": "Emphasis", "target": {"search": {"text": "Beta"}}},
    "define_style": {"style_id": "SweepStyle", "name": "Sweep Style"},
    "format_text": {"formatting": {"bold": True}, "find": "Beta"},
    "set_paragraph_format": {"indices": [1], "formatting": {"alignment": "center"}},
    "change_heading_level": {"delta": 1, "heading_text": "Methods"},
    "apply_manuscript_format": {"style": "apa7"},
    "create_table": {"data": [["a", "b"], ["c", "d"]]},
    "set_cells": {"table_index": 0, "edits": [{"row": 0, "cell": 0, "text": "x"}]},
    "delete_table": {"table_index": 0},
    "modify_table_structure": {"table_index": 0, "action": "insert", "target": "rows", "at": 0},
    "format_cells": {"table_index": 0, "targets": [{"row": 0, "cell": 0}],
                     "formatting": {"shading": "D9D9D9"}},
    "set_table_properties": {"table_index": 0, "header_row_repeat": True},
    "sort_table": {"table_index": 0, "column": 0},
    "import_table": {"data": "{csv}"},
    "insert_list": {"items": ["one", "two"]},
    "set_list_numbering": {"num_id": 1, "restart_at": 1},
    "set_section_properties": {"orientation": "landscape"},
    "set_header_footer": {"part": "header", "text": "Header text"},
    "set_page_numbers": {"position": "footer"},
    "setup_chapter_headers": {},
    "move_section": {"heading_text": "Methods", "at_end": True},
    "insert_image": {"image_path": "{png}"},
    "set_image": {"image_id": 0, "alt_text": "alt"},
    "export_images": {"output_dir": "{dir}"},
    "insert_chart": {"chart_type": "bar", "data": {"categories": ["a", "b"],
                                                    "series": [{"name": "s", "values": [1, 2]}]}},
    "set_chart_data": {"chart_id": 0, "data": {"categories": ["a"],
                                               "series": [{"name": "s", "values": [3]}]}},
    "insert_equation": {"latex": "x^2"},
    "set_textbox_text": {"box_index": 0, "text": "t"},
    "insert_hyperlink": {"at_text": "Beta", "url": "https://example.com"},
    "insert_field": {"field_code": "DATE", "location": BETA},
    "insert_content_control": {"tag": "sweep_cc2", "after_text": "Beta"},
    "set_content_control": {"value": "v", "tag": "sweep_cc"},
    "set_form_fields": {"file_path": "{form}", "values": {"applicant": "Jane"}},
    "manage_comment": {"action": "add", "text": "note", "location": {"search": {"text": "Beta"}}},
    "resolve_revisions": {"action": "accept"},
    "set_track_changes": {"enabled": True},
    "retrack_changes": {"baseline": "{other}"},
    "anonymize_for_review": {"author_names": ["Sweep Author"]},
    "deanonymize_document": {"mapping_path": "{out_json}"},
    "prepare_for_submission": {},
    "insert_reference_list": {"type": "toc"},
    "manage_note": {"action": "insert", "text": "A note.", "location": {"search": {"text": "Beta"}}},
    "convert_notes": {"direction": "footnotes_to_endnotes"},
    "insert_caption": {"text": "A table.", "table_index": 0},
    "insert_bookmark": {"name": "sweep_bm2", "at_text": "Beta"},
    "insert_cross_reference": {"to_bookmark": "sweep_bm", "location": {"search": {"text": "Beta"}}},
    "mark_index_entry": {"entry": "Beta", "location": {"search": {"text": "Beta"}}},
    "insert_citation": {"tag": "SweepFix2026", "location": {"search": {"text": "Beta"}}},
    "insert_zotero_citation": {"item_keys": ["AAAA1111"], "location": {"search": {"text": "Beta"}},
                               "db_path": "{zdb}"},
    "search_zotero_library": {"query": "vexley", "db_path": "{zdb}"},
    "manage_source": {"action": "add", "tag": "Sweep2026", "source_type": "Book",
                      "title": "A Book", "year": "2026", "authors": [{"last": "Doe", "first": "Jane"}]},
    "set_bibliography_style": {"style": "APA"},
    "convert_citation_style": {"target_style": "apa", "dry_run": True},
    "create_document": {"file_path": "{out}"},
    "copy_document": {"dest_path": "{out}"},
    "insert_document": {"target_path": "{doc}", "source_path": "{other}"},
    "split_document": {"output_dir": "{dir}"},
    "copy_table": {"target_path": "{other}", "source_path": "{doc}", "table_index": 0, "at_end": True},
    "apply_template": {"reference_path": "{other}"},
    "fill_template": {"data": {"name": "x"}},
    "mail_merge": {"template_path": "{doc}", "data_rows": [{"name": "x"}], "output_dir": "{dir}"},
    "assemble_front_matter": {"spec": {"sections": [{"kind": "title_page", "lines": ["T"]}]}},
    "manage_backups": {"action": "list", "file_path": "{doc}"},
    "set_document_protection": {"protection": "read_only"},
    "set_watermark": {"watermark": {"text": "DRAFT"}},
    "set_document_properties": {"title": "T"},
    "fix_accessibility": {"heading_skips": True, "dry_run": True},
    "export_table": {"table_index": 0, "output_path": "{out_csv}"},
    "com_save_document": {},
    "live_insert_at_cursor": {"text": "x"},
    "live_set_track_changes": {"enabled": True},
    "live_scroll_to": {"paragraph_index": 0},
    "live_repair": {},
    "com_export_pdf": {"pdf_path": "{out_pdf}"},
    "com_import_pdf": {"pdf_path": "{absent_pdf}", "output_path": "{out}"},
    "com_multi_document": {"action": "compare", "files": ["{doc}", "{other}"],
                           "output_path": "{out}"},
    "com_refresh_fields": {},
    "com_proofing_errors": {"limit": 5},
    "com_readability_statistics": {},
    "com_validate_opens_clean": {},
    "update_now": {},
    "update_notices": {"action": "status"},
}

#: Ops that take no file_path (the dispatcher must not get one).
NO_FILE = frozenset({"get_workflows", "get_server_info", "com_word_status", "comment_report",
           "structured_diff", "manage_backups", "live_repair", "insert_document",
           "copy_table", "mail_merge", "com_import_pdf", "com_multi_document",
           "search_zotero_library", "update_now", "update_notices"})


#: What each placeholder reads as in word_help.
EXAMPLE_FILES: dict[str, Any] = {
    "doc": "document.docx", "other": "other.docx", "out": "output.docx",
    "out_csv": "table.csv", "out_pdf": "document.pdf", "out_json": "document.anonymization.json",
    "dir": "output-folder", "png": "figure.png", "csv": "rows.csv",
    "absent_pdf": "scan.pdf", "zdb": "zotero.sqlite", "form": "form.docx",
}


def substitute(value: Any, files: dict[str, Any]) -> Any:
    if isinstance(value, str) and value.startswith("{") and value.endswith("}")             and value[1:-1] in files:
        return files[value[1:-1]]
    if isinstance(value, list):
        return [substitute(v, files) for v in value]
    if isinstance(value, dict):
        return {k: substitute(v, files) for k, v in value.items()}
    return value


def example_args(op: str, files: dict[str, Any] | None = None) -> dict[str, Any] | None:
    """The op's example arguments with placeholders filled (word_help's
    realistic names by default), file_path included; None for an op with no
    example."""
    if op not in EXAMPLES:
        return None
    files = EXAMPLE_FILES if files is None else files
    args = substitute(_copy.deepcopy(EXAMPLES[op]), files)
    if op not in NO_FILE and "file_path" not in args:
        args = {"file_path": files["doc"], **args}
    return args
