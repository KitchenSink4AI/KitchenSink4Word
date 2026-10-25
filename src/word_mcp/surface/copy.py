"""Customer-facing copy: every string a model or a person reads on the MCP
surface that the family migration adds or moves.

Filled for the 3.0 build. The starting point was
the wording measured against real model runs (GUIDE, TITLES, HELP_DESC,
LOCATION_HELP and the word_app ordering sentence), tightened, corrected against the code, and
carrying three fixes from weaker-model runs: paragraph numbering, JSON text for
nested lists (handled by the dispatcher), and switch tracking on before
editing, save last.

Strings that are NOT here are the product's own shipped English, carried
over unchanged: the refusal hints that existed before (envelope HINTS) and
each op's line, which is the first sentence of the op's own docstring
unless OP_LINES below overrides it.

The owner-test ship gate (scripts/build_editions.py --owner-test and
scripts/smoke_editions.py --owner-test) fails on any unfilled slot, so
`_slot` stays defined for the next product surface to use and no value
below calls it.
"""

from __future__ import annotations

from ..core.authorship import HOW_TO_SIGN as AUTHOR_HOW

#: Prefix every unfilled slot carries. Written as two literals so this
#: definition is not itself a hit once the slots are filled.
SLOT = "COPY" "_SLOT:"
FACTS = "FACTS" " TO CONVEY:"


def _slot(facts: str) -> str:
    return f"{SLOT} {FACTS} {facts}"


# ------------------------------------------------------------ instructions

#: The server instructions. The licensing adapter puts its introduction
#: (product name, PyPI name, suite) in front of this text and its licensing
#: guidance after it, so neither is repeated here. Kept short enough that
#: the whole assembled text stays under Claude Code's 2,048-character cap on
#: server instructions (adapter introduction 73 + this + guidance 941).
INSTRUCTIONS = (
    "Edits Word .docx files. Each tool takes {op, args}: op is one of the operations "
    "listed in that tool's description, and args holds the op's arguments, including "
    "file_path (the absolute path of the .docx). word_help with an op returns that op's "
    "arguments and an example call; word_help with topic='location' explains the location "
    "object that positional ops take (one selector: paragraph, after_heading, outline, "
    "bookmark, search, anchor or cursor, plus a position). Text that matches in more than one place is refused "
    "with every candidate listed. Every edit to a closed file backs it up first (in a "
    "hidden .ks4w-backups folder beside it) and saves atomically. A "
    "document open in Word is edited live and stays unsaved until word_app "
    "com_save_document; ops with no live route refuse an open document. word_read never "
    "changes a file. Example: word_edit {\"op\": \"insert_paragraphs\", \"args\": "
    "{\"file_path\": \"C:/docs/report.docx\", \"location\": {\"paragraph\": 0}, "
    "\"paragraphs\": [{\"text\": \"Goes after paragraph 0, the title.\"}]}}."
)

#: the worked call above replaced the sentence about launch
#: settings (a NOT_AVAILABLE refusal names them where it matters), to stay
#: under the 2,048-character cap.


# ----------------------------------------------------------- the tool list

#: One entry per tool: title, and the description head (when to use it,
#: naming neighbouring tools; what it does to files). The per-op lines are
#: appended by the surface.
TOOLS: dict[str, dict[str, str]] = {
    "word_read": {
        "title": "Read Word Document",
        "description": (
            "Read-only: inspect, search, list, count and check a .docx before changing it. "
            "Never changes a file. To change anything use word_edit, word_format, "
            "word_structure, word_media, word_review, word_references, word_document or "
            "word_app. get_document_info, get_outline, get_text, find_text, get_comments and "
            "word_count read a document open in Word live; get_document_view reads its last "
            "saved state; the other reads of a file need it closed in Word."),
    },
    "word_edit": {
        "title": "Edit Word Text",
        "description": (
            "Change body text: insert, rewrite, delete, find and replace, page and section "
            "breaks, redaction, the anchored batch editor (apply_edits) and anchor stamping. "
            "Tables and lists are word_structure; styles and formatting are word_format. In "
            "any text an op writes, \\n is a line break and \\t a tab. Ops "
            "that take track=true record the change as a tracked change. " + AUTHOR_HOW
            + " Every edit to a "
            "closed file backs it up first and saves atomically, and a failed validation "
            "changes nothing. A document open in Word is edited live and stays unsaved until "
            "word_app com_save_document; ops with no live route refuse it."),
    },
    "word_format": {
        "title": "Word Formatting and Styles",
        "description": (
            "How text looks: apply or define styles, character and paragraph formatting, "
            "heading levels and manuscript format. To change the words themselves use "
            "word_edit. Every edit backs the file up first and saves atomically. format_text "
            "(formatting, not case) and set_paragraph_format edit a document open in Word "
            "live; the other ops refuse it."),
    },
    "word_structure": {
        "title": "Word Tables, Lists and Layout",
        "description": (
            "Tables, lists and page layout: create and change tables and lists, sections, "
            "page setup, headers and footers, and page numbers. Body text is word_edit. Every "
            "edit backs the file up first and saves atomically. set_cells edits a document "
            "open in Word live; the other ops refuse it."),
    },
    "word_media": {
        "title": "Word Media, Fields and Forms",
        "description": (
            "Embedded objects: images, charts, equations, text boxes, hyperlinks, fields, form "
            "fields and content controls. Plain text is word_edit and tables are "
            "word_structure. Every edit backs the file up first and saves atomically. These "
            "ops refuse a document open in Word."),
    },
    "word_review": {
        "title": "Word Comments and Review",
        "description": (
            "Review state: add, reply to, resolve and delete comments, accept or reject "
            "tracked changes, switch Track Changes on or off in a closed file, anonymize a "
            "manuscript for blind review and restore it, and clean a manuscript for "
            "submission. To read comments or tracked changes use "
            "word_read; to make tracked edits use word_edit with track=true. "
            "resolve_revisions and prepare_for_submission can be undone only from the "
            "automatic backup. These ops refuse a document open in Word."),
    },
    "word_references": {
        "title": "Word References and Notes",
        "description": (
            "Generated lists and scholarly apparatus: TOC and lists of figures and tables, "
            "footnotes and endnotes, captions, bookmarks, cross-references, index, citations, "
            "bibliography and Zotero. Plain text is word_edit. Every edit backs the file up "
            "first and saves atomically, and these ops refuse a document open in Word. Field "
            "results (TOC entries, page numbers, Word citations) fill in when Word updates "
            "fields, for example through word_app com_refresh_fields."),
    },
    "word_document": {
        "title": "Word Files and Assembly",
        "description": (
            "Whole files: create, copy, assemble, split, templates, mail merge, backups, "
            "protection, watermark, document properties, accessibility fixes and table "
            "export. Edits inside one document belong to the other tools. Writes only the "
            "files named in args; manage_backups lists, restores and snapshots the automatic "
            "backups."),
    },
    "word_app": {
        "title": "Word Application and Open Documents",
        "description": (
            "Needs Microsoft Word itself: save or close a document open in Word, insert at "
            "the user's cursor, switch track changes on an open document, scroll Word to a "
            "spot, export to and import from PDF, compare, combine or merge documents, "
            "refresh fields, Word's proofing and readability statistics, the opens-clean "
            "check, and repair after a crashed live edit. Text edits to an open document go "
            "through word_edit and reads through word_read. Live edits stay unsaved until "
            "com_save_document; the other com_ ops work in a private hidden Word and never "
            "change the source file, except com_refresh_fields, which saves it in place."),
    },
    "word_help": {
        "title": "Word Tool Help",
        "description": (
            "Read-only help. Call it when an op's arguments are unclear or after a BAD_PARAMS "
            "refusal. With no arguments it lists every tool and its ops; with op it returns "
            "that op's full arguments, an example call and the tool that runs it; "
            "topic='location' explains the location object. Reads no document."),
    },
}

#: word_edit head addition (paragraph numbering). Checked
#: against core/locate.py and ops/read.body_items: numbers count top-level
#: body paragraphs from 0 (tables and their cells are not counted);
#: get_document_view shows anchors, not numbers; get_text and get_outline
#: show the numbers.
WORD_PARAGRAPH_NUMBERING = (
    "Paragraph numbers count body paragraphs from 0, tables not included, so the first "
    "paragraph (usually the title) is paragraph 0; get_text and get_outline show the numbers. "
    "An insert at {\"paragraph\": N} goes after paragraph N (position \"before\" puts it in "
    "front). When a heading or phrase marks the spot, use after_heading, search or anchor "
    "instead of a number.")

#: word_app head addition.
WORD_APP_ORDERING = (
    "On a document open in Word, switch track changes on (live_set_track_changes) before "
    "editing, and save (com_save_document) last.")

#: Appended to define_style's op line. ops/structure
#: define_style matches the existing style by w:styleId.
WORD_BUILTIN_STYLE_IDS = (
    "style_id is the style's id (Heading1, Normal, Title), not its display name, so a "
    "built-in style can be restyled without reading the style list first.")

#: Appended to get_styles' op line: the list is filtered and paged.
GET_STYLES_PAGE_NOTE = (
    "names, type and include_formatting=false narrow the list; a list over the output limit "
    "comes back cut, with a note of what was left out.")

#: Per-op line suffixes (facts added to a docstring-derived line).
OP_LINE_SUFFIX: dict[str, str] = {
    "define_style": WORD_BUILTIN_STYLE_IDS,
    "get_styles": GET_STYLES_PAGE_NOTE,
    # A model that wants a different first page reaches for a section break;
    # ref_type is named in the signature but never explained there.
    "set_header_footer": "ref_type 'first' is a different first page, no section break needed.",
    # Guidance the 2.2.1 descriptions carried that 3.0 dropped.
    "redact_text": "targets: [{find, regex?}].",
    "get_document_view": 'detail="full" shows revisions and comments.',
    "set_paragraph_text": "Pass expect to refuse if the index shifted.",
    "com_refresh_fields": (
        "Header/footer PAGE and NUMPAGES keep their cached values; Word recomputes them at "
        "layout."),
    # Asked to add a sentence right after another one, a model used
    # insert_paragraphs, which made a new paragraph after the whole
    # paragraph, and told the user it went right after the sentence.
    "insert_paragraphs": (
        "Each item becomes a new paragraph; to add words inside an existing paragraph, use "
        "search_and_replace."),
    "search_and_replace": (
        "To add words inside a paragraph, replace the words just before the spot with the same "
        "words plus the new ones; with track=true only the new words are marked. Not for "
        "removing sensitive text: to remove a name or code everywhere before sharing a "
        "document, use redact_text, which also cleans charts, properties and hidden places "
        "and confirms the result. If redact_text refuses a replacement, ask the user what to use "
        "instead of replacing here."),
    # A model also switched the document's Track Changes on, unasked, before
    # one tracked edit.
    "set_track_changes": "One tracked edit needs only track=true on that op.",
}

#: The one-line schema description of the `op` parameter on every group tool.
OP_PARAM = "The operation to run: one of the ops listed in this tool's description."

#: The one-line schema description of the `args` parameter.
ARGS_PARAM = (
    "The op's arguments as an object. Include file_path (the absolute .docx path) unless the "
    "op's line names other paths or the op reads no document; unknown keys are refused. "
    "word_help lists every argument.")

#: word_help's parameter descriptions.
HELP_OP_PARAM = ("An op name, for that op's arguments and an example; leave it out to list "
                 "every tool and op.")
HELP_TOPIC_PARAM = "'location' explains the location object that positional ops take."

#: The heading line above the per-op list in each tool description.
OPS_HEADING = (
    "Ops, one per line, as name(required; opt optional): what it does. file_path, live and "
    "backup are not repeated; word_help shows them:")

#: Layout: the description ends with OPS_CONTINUED when some op lines
#: moved to the op parameter, whose description starts with OP_PARAM_CONTINUED.
OPS_CONTINUED = "More ops follow, in the same format, in the op parameter's description."
OP_PARAM_CONTINUED = (
    "The operation to run: an op listed in this tool's description, or one of these, in the "
    "same format:")

#: Per-op line overrides (target at most about 110 characters, verb first,
#: with the one surprise a caller needs). An op not listed keeps its own
#: docstring first sentence verbatim: those lines were measured
#: and read well. Each override is written from the op's full
#: docstring and code.
OP_LINES: dict[str, str] = {
    # word_read
    "get_document_info": (
        "Read a one-call overview: paragraph, table, note, comment and revision counts, "
        "sections and package parts."),
    "get_text": (
        "Read body paragraphs as [{index, text, style, ...}]; start and end are paragraph "
        "numbers, end exclusive."),
    "list_elements": (
        "List one kind of element (tables, images, charts, bookmarks, notes, fields, lists, "
        "sources, ...) with the ids other ops take."),
    "get_headers_footers": (
        "Read every header and footer in every section: its text, its type, and whether it "
        "holds a page-number field."),
    "get_paragraph_format": (
        "Read the effective paragraph formatting of paragraphs start to end (inclusive), each "
        "value with where it comes from."),
    "get_styles": (
        "List the document's styles with their explicitly set formatting, in the shape "
        "define_style accepts."),
    "get_comments": (
        "Read comments with author, anchored text, replies and resolved state; author filters "
        "to one reviewer."),
    "get_tracked_changes": (
        "List every tracked change with its type, author, date, text and paragraph; author "
        "filters to one reviewer."),
    "get_revision_report": (
        "Summarize tracked changes by author and type (mode='summary'), or by author and "
        "section in detail (mode='analytics')."),
    "comment_report": (
        "Build the reviewer matrix of comment threads for one file, or merged across copies "
        "of one draft (files is a list)."),
    "structured_diff": (
        "Compare two saved drafts paragraph by paragraph without Word; not a redline "
        "(com_multi_document compare makes one)."),
    "get_protection": (
        "Read the document's editing restriction: its mode, whether a password is set, and "
        "formatting restrictions."),
    "detect_citation_system": (
        "Detect which citation systems the document uses (Word, Zotero, Mendeley, EndNote or "
        "plain text); run it before citation work."),
    "parse_references": (
        "Parse the reference list and in-text citations into a structured model, with a "
        "parse confidence for each entry."),
    "validate": (
        "Run read-only check batteries (checks, default ['core']; also accessibility, notes, "
        "citation_parity and more) and return one report."),
    "diagnose_document": (
        "Report the saved file's structural health (relationships, fields, notes, styles, "
        "bookmarks): the deeper companion to validate."),
    "com_word_status": (
        "Check whether Word is ready, busy or blocked by a dialog, and which open documents "
        "have unsaved changes; use before live edits."),
    # word_edit
    "search_and_replace": (
        "Find and replace a list of {find, replace, regex?} items in one call, safe across "
        "Word's split runs; preview=true changes nothing."),
    "delete_element": (
        "Delete one equation, image, chart, bookmark, hyperlink, caption, reference list or "
        "content control (type picks which)."),
    "insert_break": (
        "Insert a page break or a section break after the located paragraph (omit location "
        "for the document end)."),
    "stamp_anchors": (
        "Write durable paragraph anchors into the file so later edits can address paragraphs "
        "by anchor; the writing form of get_document_view."),
    # word_format
    "apply_style": (
        "Apply a paragraph style to a range of paragraphs, or a character style to the text "
        "that target matches."),
    "define_style": (
        "Create a paragraph or character style, or update one in place, replacing only the "
        "properties given."),
    "apply_manuscript_format": (
        "Apply a style guide's page conventions (apa7, apa7-professional, mla9, chicago17); "
        "choices the guides leave open are listed, not applied."),
    # word_structure
    "modify_table_structure": (
        "Insert or delete rows or columns, or merge, unmerge or split one table (action picks "
        "which; extra arguments are refused)."),
    "set_section_properties": (
        "Set one section's page size, orientation, margins, columns and line numbering; with "
        "no changes it returns the current values."),
    "set_page_numbers": (
        "Add a page-number field to the header or footer, and set a section's number format "
        "and starting number."),
    "setup_chapter_headers": (
        "Put the current chapter title in each page's running header with a STYLEREF field; "
        "other header content is replaced."),
    # word_media
    "insert_image": (
        "Insert a PNG, JPEG, GIF, BMP or TIFF image at a location, inline by default or "
        "floating with wrap; aspect ratio is kept."),
    "set_image": (
        "Change one image (image_id from list_elements): swap the file (a tracked swap with "
        "track=true), resize, set alt text or wrapping; anything not named stays."),
    "export_images": (
        "Save every image in the document as files in output_dir; existing files are refused "
        "and the document is not changed."),
    "set_chart_data": (
        "Replace a chart's data in place (chart_id from list_elements), keeping its "
        "formatting; the number of series must stay the same."),
    "insert_hyperlink": (
        "Turn existing text (the occurrence-th match of at_text) into an external "
        "hyperlink; text already in a link is refused."),
    "insert_field": (
        "Insert a Word field (DATE, PAGE, NUMPAGES, SEQ, ...) at a location; codes outside "
        "the safe allowlist are refused."),
    "insert_content_control": (
        "Insert a plain-text content control with a unique tag right after after_text; "
        "other control types are refused."),
    # word_review
    "manage_comment": (
        "Add a comment at a location, or reply to, resolve or delete one by comment_id. "
        + AUTHOR_HOW),
    "resolve_revisions": (
        "Accept or reject tracked changes in bulk, for every author or one (author); undo is "
        "from the automatic backup only."),
    "anonymize_for_review": (
        "Heuristic: review the flagged items rather than trusting silently. Anonymize a "
        "manuscript for blind review, reversibly; writes a private mapping file and flags "
        "identifying prose for you to check."),
    "prepare_for_submission": (
        "Accept all tracked changes, delete all comments and scrub identifying metadata in one "
        "call; footnotes, fields and citations stay."),
    "set_track_changes": (
        "Turn Track Changes on or off in a closed document, so Word and ops that take track "
        "record later edits (live_set_track_changes for an open one)."),
    "retrack_changes": (
        "Mark edits made with Track Changes off as tracked changes against an earlier copy. "
        + AUTHOR_HOW),
    # word_references
    "insert_reference_list": (
        "Insert a generated list (type): bibliography, TOC, list of figures, tables or "
        "equations, index, or glossary."),
    "manage_note": (
        "Insert, edit or delete a footnote or endnote, or remove orphaned note definitions "
        "(action)."),
    "insert_bookmark": (
        "Bookmark a text range by name, for cross-references, hyperlinks and the {bookmark: "
        "name} location; duplicate names are refused."),
    "mark_index_entry": (
        "Mark an index entry with a hidden XE field at a location; insert_reference_list "
        "type='index' compiles the index."),
    "insert_citation": (
        "Insert a CITATION field for a stored source (tag from manage_source) at a location; "
        "it shows a placeholder until fields update."),
    "manage_source": (
        "Add or delete a Word bibliography source by tag (action); deleting a cited source is "
        "refused unless force=true."),
    "set_bibliography_style": (
        "Set the style Word's own citation and bibliography fields render in (APA, Chicago, "
        "MLA, IEEE, Turabian and others)."),
    "convert_citation_style": (
        "Convert plain-text citations and the reference list to another style; anything not "
        "fully parsed is left as is and flagged."),
    # word_document
    "create_document": (
        "Create a new blank .docx, optionally with a title property; an existing file is "
        "refused."),
    "copy_document": (
        "Copy a document byte for byte to dest_path; an existing destination is refused unless "
        "overwrite=true."),
    "copy_table": (
        "Copy one table from source_path into target_path, reconciling styles, numbering, "
        "images and notes; the source is not changed."),
    "assemble_front_matter": (
        "Insert front matter (title page, abstract, TOC, lists) at the start, numbered in "
        "roman numerals before the body."),
    "manage_backups": (
        "List, restore, purge or snapshot the automatic backups (prev and anchor slots); purge "
        "is a dry run unless dry_run=false."),
    # word_app
    "com_save_document": (
        "Save or close a document open in Word, or save an encrypted copy; close with "
        "save=false discards unsaved changes."),
    "live_set_track_changes": (
        "Turn track changes on or off in the open document; the setting stays unsaved until "
        "com_save_document (set_track_changes for a closed file)."),
    "live_repair": (
        "Repair Word after a crashed live edit (screen updating off, alerts off, an open undo "
        "record); safe to run at any time."),
    "com_multi_document": (
        "Compare two drafts into a redline, combine two reviewers' changes, or merge documents "
        "into one new file (action)."),
    "com_refresh_fields": (
        "Update every field (TOC, page references, captions, cross-references) in a hidden "
        "Word; this saves the file in place."),
    "com_proofing_errors": (
        "List Word's spelling and grammar errors with context and suggestions; the file must "
        "be closed in Word."),
    "com_readability_statistics": (
        "Read Word's readability statistics (Flesch scores, counts and averages); the file "
        "must be closed in Word."),
    "com_validate_opens_clean": (
        "Open the file in a hidden Word and report whether it opens clean, with Word's own "
        "error if it does not."),
}

#: The usage line word_help returns when called with no op.
HELP_USAGE = (
    "Call a tool as {op, args}. word_help with op gives that op's arguments and an example; "
    "topic='location' explains the location object.")

#: word_help(topic='location'): the location-object explainer
#: (LOCATION_HELP). Facts from core/locate.py.
LOCATION_HELP = (
    "A location object has exactly one selector and an optional position. Selectors: "
    "{\"paragraph\": 15} (the 0-based body paragraph number; the first paragraph, usually the "
    "title, is 0; get_text shows the numbers), {\"after_heading\": {\"text\": \"Methods\", "
    "\"occurrence\": 1, \"match\": \"exact\"}} (match may be \"contains\"), {\"outline\": \"3.2\"}, "
    "{\"bookmark\": \"name\"}, {\"search\": {\"text\": \"exact phrase\", \"occurrence\": 1}}, "
    "{\"anchor\": \"a3f9\"} (from word_read get_document_view), {\"cursor\": true} (a document "
    "open in Word only). position: before, after (the default), replace, start or end; an "
    "insert at {\"paragraph\": 2} goes AFTER paragraph 2 unless position is \"before\". An op "
    "whose location is optional acts at the end of the document when it is left out. Text "
    "that matches more than once is refused with every candidate; add occurrence. A range is "
    "{\"start\": <location or paragraph number>, \"end\": <location or paragraph number>}. "
    "insert_paragraphs, insert_image and create_table also put content in a header or footer: "
    "{\"header\": {\"section\": 0, \"ref_type\": \"default\"}} (or \"footer\"; both keys "
    "optional; ref_type default, first or even) adds it at the end of that header, "
    "position \"start\" puts it at the top, and a selector beside it, like "
    "{\"header\": {}, \"paragraph\": 0}, is resolved inside the header. The header is created "
    "when the section has none.")

# ------------------------------------------------------------------ hints

#: Recovery lines for the refusal codes the surface adds or newly reaches,
#: and for the codes that had none before (the hint table is total).
#: envelope.HINTS keeps the shipped hints for the older codes.
NEW_HINTS: dict[str, str] = {
    "NOT_AVAILABLE": (
        "This server's launch settings turned this off, usually by IT; no tool call can turn "
        "it back on."),
    # Only the call deadline raises TIMEOUT, and a safe save refuses once the
    # deadline is cancelled. Ops that save through Word itself
    # (com_refresh_fields, live edits) are not under that commit check, so
    # the hint does not promise more than a file edit guarantees.
    "TIMEOUT": (
        "The call ran past its time limit and was stopped. A file edit that times out saves "
        "nothing; work handed to Word may still finish, so check the document before retrying."),
    "INTERNAL_ERROR": (
        "Something inside the server failed; the arguments were not the cause. Try once more, "
        "and if it repeats, report it with the version from word_read get_server_info."),
    "LIMIT_EXCEEDED": (
        "The answer would pass the output limit; narrow the request (a scope, start and end, "
        "names or a filter)."),
    "BAD_PARAMS": (
        "The request did not fit this op; the message says what. word_help with this op gives "
        "its arguments and an example; when the op belongs to another tool, details.tool names "
        "it."),
    "UNSUPPORTED_CONTENT": (
        "The document holds something this op does not handle, or is protected or damaged; the "
        "message names it, and the file was not changed."),
    "PROTECTED": (
        "The document's editing restriction, or the file's read-only setting, does not allow "
        "this change, and nothing was changed; the message says which. An editing restriction "
        "is lifted with word_document set_document_protection protection='none' (with its "
        "password when it has one); a read-only file is cleared in its Properties, or copied "
        "with copy_document and the copy edited; then tell the user the copy's name and "
        "why."),
    "GUARD_TRIPPED": (
        "A safety check you passed (expect, expect_start, expect_end or max_replacements) did "
        "not hold, so nothing was changed. Read the document again and resend with values that "
        "match it."),
    "CONFLICT": (
        "The target already exists or holds content this call would remove, or the document "
        "open in Word changed or disconnected during the call; the message says which and how "
        "to go ahead. Nothing was changed by a refused call."),
}

#: The hint on BAD_PARAMS when a file argument names a folder.
FOLDER_GIVEN_HINT = ("Give the full path of a file, including its name and extension (for "
                     "example a path ending in report.docx), not a folder.")

#: The same refusal, saying what the folder holds, because no tool lists a
#: folder and a model without a shell hits a dead end. {files} is up to five
#: Word file names (core/folders.py).
FOLDER_HOLDS_HINT = ("These tools cannot list a folder. It holds: {files}. Pass one with its "
                     "full path, or ask the user which file is meant.")
FOLDER_EMPTY_HINT = ("These tools cannot list a folder, and this one holds no Word files. Give "
                     "the full path of a file, including its name and extension, or ask the "
                     "user which file is meant.")

#: NOT_FOUND for X.docx when a folder X is there. {path} is the path that was
#: given, {name} the folder's name, {files} its Word files.
FOLDER_BESIDE_MISSING = ("No file at {path}. There is a folder named {name} there, and it "
                         "holds: {files}.")
FOLDER_BESIDE_MISSING_EMPTY = ("No file at {path}. There is a folder named {name} there, and "
                               "it holds no Word files.")
FOLDER_CHOOSE_HINT = ("These tools cannot list a folder. Pass the full path of one of the "
                      "files it holds, or ask the user which file is meant.")

#: The close of every refusal that only the person can clear. "And retry" at
#: the end of these invited repeated identical retries, scripts the model
#: could not run, and a rebuilt document copied over the original.
NEEDS_THE_PERSON = (
    "No tool clears this. Do not retry, and do not copy or rebuild the file to get round "
    "it. Tell the user what to do in Word; retry only when they say it is done.")

#: The hint on NOT_FOUND for an op name that does not exist:
#: the document hint cannot help there; word_help lists every op.
UNKNOWN_OP_HINT = (
    "No op has that name. word_help with no arguments lists every tool and its ops.")

#: The `decided_by` text for a forbidden or read-only refusal and in
#: get_server_info.
SETTINGS_OWNER = (
    "This server's launch settings, usually set by IT; they are fixed until the server "
    "restarts, and no tool call changes them.")

#: One stderr line, and no start, when a retired setting that LIMITED the
#: tools (or is not understood) is present (fail closed).
#: {name} is replaced with the variable's name.
RETIRED_LOCK_REFUSAL = (
    "{name} is set to a value that limited the tools in an earlier version. This version "
    "does not read it, so the server stops here instead of starting without that limit. "
    "Remove {name} and use KS4W_READ_ONLY=1 (reading tools only) or "
    "KS4W_FORBID=<tool or op names> instead.")

#: One stderr line per start when old default settings are present.
#: {names} is replaced with the ignored variable names, joined by ", ".
LEGACY_SETTING_NOTICE = (
    "Ignored old settings: {names}. This version lists every tool from the start, and the "
    "server started normally. To limit the tools, use KS4W_READ_ONLY=1 or "
    "KS4W_FORBID=<tool or op names>. Remove these settings to stop this notice.")


def slots_in(text: str) -> bool:
    return SLOT in text


def all_strings() -> list[str]:
    """Every copy string, for the ship gate and the slot test."""
    out = [INSTRUCTIONS, WORD_PARAGRAPH_NUMBERING, WORD_APP_ORDERING, WORD_BUILTIN_STYLE_IDS,
           GET_STYLES_PAGE_NOTE, OP_PARAM, ARGS_PARAM, HELP_OP_PARAM, HELP_TOPIC_PARAM,
           OPS_HEADING, OPS_CONTINUED, OP_PARAM_CONTINUED, HELP_USAGE, LOCATION_HELP,
           SETTINGS_OWNER, LEGACY_SETTING_NOTICE, UNKNOWN_OP_HINT, FOLDER_GIVEN_HINT,
           FOLDER_HOLDS_HINT, FOLDER_EMPTY_HINT, FOLDER_BESIDE_MISSING,
           FOLDER_BESIDE_MISSING_EMPTY, FOLDER_CHOOSE_HINT, NEEDS_THE_PERSON,
           *NEW_HINTS.values(),
           *OP_LINES.values(), *OP_LINE_SUFFIX.values()]
    for slot in TOOLS.values():
        out += [slot["title"], slot["description"]]
    return out
