"""Workflow guidance: recommended tool sequences for common multi-step tasks.

With over a hundred operations, discoverability is a real problem for both agents and
integrators. This module holds the curated sequences as
plain data; get_workflows serves them. Every tool named in a step MUST be a
registered tool on the server (tests assert this against the live registry),
so a workflow can never point at a tool that does not exist.

The sequences are recommendations, not scripts: steps marked optional can be
skipped, and the notes carry the judgment calls a caller should know about.
"""

from __future__ import annotations

from ..core.errors import WordMcpError

# Tools named in steps that are DECLARED but not yet registered. Empty
# since the view/batch layer landed (get_document_view and
# apply_edits are registered); the registry test (test_absorptions.py)
# treats entries here as pending rather than missing.
PENDING_TOOLS: set[str] = set()

# task -> {summary, steps: [{tool, why, optional?}], notes: [...]}
WORKFLOWS: dict[str, dict] = {
    "process-feedback": {
        "summary": (
            "Work through advisor/reviewer feedback: read tracked changes "
            "and comments, act on them, verify nothing broke."
        ),
        "steps": [
            {"tool": "get_tracked_changes",
             "why": "see every insertion/deletion with author, date, and text"},
            {"tool": "get_revision_report",
             "why": "counts by author and type (mode='summary') before "
                    "deciding what to accept"},
            {"tool": "comment_report",
             "why": "all comments with their anchored text, threading, and resolved state"},
            {"tool": "resolve_revisions",
             "why": "action='accept' applies changes (filter by author); "
                    "action='reject' is the mirror"},
            {"tool": "manage_comment",
             "why": "action='resolve' marks handled comments so the "
                    "remaining work stays visible"},
            {"tool": "validate",
             "why": "confirm note and field structure survived the revision "
                    "pass (default checks=['core'])"},
        ],
        "notes": [
            "Work on a fresh copy (see the heavy-editing workflow) when the "
            "original must stay untouched for comparison.",
            "structured_diff compares the before/after files if you kept both.",
        ],
    },
    "prepare-submission": {
        "summary": (
            "Pre-submission quality gate: snapshot, validate structure and "
            "citations, check accessibility, then clean for submission."
        ),
        "steps": [
            {"tool": "manage_backups",
             "why": "action='snapshot': permanent DTG-stamped keeper before "
                    "any submission surgery"},
            {"tool": "validate",
             "why": "one battery: checks=['core', 'citation_parity', "
                    "'reference_fields', 'cross_references', "
                    "'accessibility']"},
            {"tool": "word_count",
             "why": "journal-style count via exclusions=['references', "
                    "'captions', ...]"},
            {"tool": "prepare_for_submission",
             "why": "the cleanup pass itself: comments, revisions, metadata"},
            {"tool": "anonymize_for_review", "optional": True,
             "why": "blind-review venues only; deanonymize_document reverses it"},
        ],
        "notes": [
            "Run the validate battery again AFTER prepare_for_submission; the "
            "cleanup itself is a mutation.",
        ],
    },
    "format-citations": {
        "summary": (
            "Citation work without breaking the reference manager: detect "
            "which system owns the citations first, then act within it."
        ),
        "steps": [
            {"tool": "detect_citation_system",
             "why": "learn which system (Word native, Zotero, Mendeley, EndNote, "
                    "plain text) owns the citations BEFORE touching them; mixing "
                    "systems creates a split-brain bibliography"},
            {"tool": "list_elements",
             "why": "type='reference_fields' inventories every manager field "
                    "with location and cached text"},
            {"tool": "validate",
             "why": "checks=['citation_parity'] finds cited-but-not-listed "
                    "and listed-but-never-cited entries"},
            {"tool": "convert_citation_style", "optional": True,
             "why": "plain-text style conversion (APA/Chicago/etc.) when the "
                    "document is NOT manager-managed"},
            {"tool": "validate",
             "why": "checks=['reference_fields'] after editing: no field "
                    "pair was orphaned"},
        ],
        "notes": [
            "If detect_citation_system reports split_brain=true, stop and "
            "resolve it with the user before adding any citation.",
            "insert_citation / manage_source are Word-native; "
            "insert_zotero_citation is Zotero. Use the family the document "
            "already uses.",
        ],
    },
    "build-from-template": {
        "summary": (
            "Produce a document from an institutional template without "
            "contaminating the template itself."
        ),
        "steps": [
            {"tool": "copy_document",
             "why": "never build inside the template file; work on a copy"},
            {"tool": "list_elements",
             "why": "type='template_placeholders': every {{placeholder}} "
                    "the template expects"},
            {"tool": "fill_template",
             "why": "fill the placeholders from a values map"},
            {"tool": "apply_template", "optional": True,
             "why": "import styles/formatting from a reference document when the "
                    "content came from elsewhere"},
            {"tool": "validate",
             "why": "checks=['template'] (with options.template rules) plus "
                    "the default core check before handing the file over"},
        ],
        "notes": [
            "Templates using content controls instead of {{placeholders}}: "
            "use list_elements(type='form_fields') + set_form_fields.",
        ],
    },
    "heavy-editing": {
        "summary": (
            "Sustained editing sessions (tester-recommended pattern): the "
            "user keeps the document open in Word for reading while the "
            "agent works on a fresh DTG-stamped copy with full file-mode "
            "tool access, no COM round-trips, no lock conflicts."
        ),
        "steps": [
            {"tool": "copy_document",
             "why": "make the fresh DTG-named working copy (YYYYMMDD_HHMM_Name."
                    "docx); manage_backups action='snapshot' automates the "
                    "DTG naming"},
            {"tool": "get_outline",
             "why": "orient on the document's structure before editing"},
            {"tool": "get_text",
             "why": "read the sections being edited (slice with start/end)"},
            {"tool": "search_and_replace",
             "why": "bulk text edits on the copy at full file-mode speed"},
            {"tool": "validate",
             "why": "structural check after the editing pass"},
            {"tool": "word_count",
             "why": "sanity-check the result against expectations"},
        ],
        "notes": [
            "The original stays open in Word untouched; the user opens the new "
            "file when the pass is done. This is the safest pattern for large "
            "editing passes.",
            "Every mutation on the copy still auto-backs up to .ks4w-backups/, "
            "so even the working copy has prev/anchor rollback.",
        ],
    },
    "live-editing": {
        "summary": (
            "Edit a document while it is OPEN in Word (the Option C save "
            "model): live edits land in the window unsaved; anchors and "
            "views read the last SAVED state, so save before any "
            "anchor-addressed step. Word COM calls within one server process "
            "are serialized. Live calls and passwordless save or close "
            "also use a machine-local cross-process lock; a concurrent "
            "caller receives APP_BUSY before touching Word and nothing is "
            "queued."
        ),
        "steps": [
            {"tool": "com_word_status",
             "why": "confirm Word is responsive, the document is open, and "
                    "no modal dialog or running COM operation blocks it "
                    "(pending_dialogs / com_serialization)"},
            {"tool": "get_text",
             "why": "read the open document live (dual-mode tools "
                    "auto-route; reads reflect the live state)"},
            {"tool": "search_and_replace",
             "why": "make live edits (also insert_paragraphs, "
                    "set_paragraph_text, format_text, set_cells...); each "
                    "call is one Ctrl+Z step, unsaved until saved"},
            {"tool": "com_save_document",
             "why": "REQUIRED before anchor work: live edits stay unsaved, "
                    "and get_document_view/apply_edits anchors resolve "
                    "from the last saved state"},
            {"tool": "get_document_view",
             "why": "take fresh anchors from the just-saved state (on an "
                    "open document the view says live:true + saved-state "
                    "note)"},
            {"tool": "apply_edits",
             "why": "batch anchor-addressed edits; on the open document "
                    "the batch runs live in one undo group with all "
                    "validation before any write"},
            {"tool": "live_scroll_to",
             "why": "optional: show the user what changed without moving "
                    "their cursor"},
        ],
        "notes": [
            "The chain live edit -> stale view -> STALE_ANCHOR is the "
            "documented trap: a view taken before com_save_document does "
            "not see live edits. Save first, then view, then apply_edits.",
            "diagnose_document has no live route (reads saved XML); "
            "com_validate_opens_clean checks the open copy instead.",
            "If a save fails repeatedly or Word stops answering, "
            "com_word_status reports pending dialogs a human must "
            "dismiss; live_repair fixes crashed-client state.",
        ],
    },
    "comment-partner": {
        "summary": (
            "PREVIEW recipe using shipped tools only: collaborate through "
            "Word comments on an open document; poll for comments "
            "addressed to the AI, fix as tracked changes, reply/resolve "
            "after saving (manage_comment works on the saved file)."
        ),
        "steps": [
            {"tool": "get_comments",
             "why": "poll the open document live for new unresolved "
                    "comments addressed to the AI (filter by text "
                    "convention, e.g. '@ai' or a name prefix)"},
            {"tool": "get_text",
             "why": "read the anchored_text's surrounding context live "
                    "before acting"},
            {"tool": "search_and_replace",
             "why": "make the requested fix as a TRACKED change "
                    "(track=true, author='assistant' to sign as 'AI Assistant "
                    "via KS4Word', or no author for the user's own name) so "
                    "the human keeps accept/reject control; "
                    "set_paragraph_text and insert_paragraphs work the same "
                    "way"},
            {"tool": "com_save_document",
             "why": "persist the tracked edits; comment management below "
                    "is file-mode and reads the saved state"},
            {"tool": "manage_comment",
             "why": "reply to the comment describing what was done, then "
                    "action='resolve' it (file mode: the document must be "
                    "saved and closed in Word)"},
        ],
        "notes": [
            "Etiquette: act ONLY on comments addressed to the AI; leave "
            "the humans' discussion threads alone.",
            "Every edit goes in tracked, attributed to the AI author; "
            "the human reviews with accept/reject as usual.",
            "An ambiguous comment gets a REPLY asking for clarification, "
            "never a guessed edit.",
            "manage_comment needs the file saved (and briefly closed if "
            "Word holds the lock: com_save_document close=true, then the "
            "user reopens).",
        ],
    },
    "migrate-from-v1": {
        "summary": (
            "Translate v1.x call sites to the v2 surface using the shipped "
            "migration map (no capability was lost; 189 v1 tools map onto "
            "the consolidated v2 set)."
        ),
        "steps": [],
        "notes": [
            "migration/v1_to_v2.json (shipped in the repo and the package) "
            "has one entry per v1.6 tool: 'to' names the v2 tool, 'inject' "
            "gives literal v2 params reproducing the v1 behavior, 'params' "
            "maps old param names to new paths (dot notation into nested "
            "objects like the location object).",
            "Positioning params (after_index / after_anchor / at_end) became "
            "the v2 location object: omit location for document end, "
            "{'search': {'text': ...}} for anchors, {'paragraph': N} for "
            "indices.",
            "Enumerators (list_*) merged into list_elements(type=...); "
            "validators and checkers merged into validate(checks=[...]); "
            "note/comment/source lifecycles merged into manage_note / "
            "manage_comment / manage_source.",
            "The narrative guide (docs/MIGRATION_V2.md in the repo) "
            "carries the details, including "
            "the insert_document indexing caveat (v1 after_index counted "
            "paragraphs AND tables; location.paragraph counts paragraphs "
            "only).",
        ],
    },
    "migrate-from-v2": {
        "summary": (
            "Translate 2.x calls (one tool per operation) to 3.0 (ten tools, "
            "each taking {op, args}); map lists every released 2.2.1 tool."
        ),
        "steps": [],
        "notes": [
            "Every 2.x tool is now an op: call its 3.0 tool with "
            "{\"op\": <the 2.x tool name>, \"args\": <the same arguments>}. "
            "map gives the tool for each name and any argument that changed.",
            "Every op is available from the start: the two 2.x tools that "
            "switched groups of tools on and off are gone (the map rows with "
            "no op).",
            "get_document_view with stamp_anchors=true is now word_edit "
            "stamp_anchors; word_read get_document_view only reads.",
            "Values are snake_case: set_document_protection takes read_only "
            "and tracked_changes; list formats are lower_letter, upper_roman "
            "and so on. The old spellings still work.",
            "Arguments that held search text no longer say anchor: "
            "anchor_text is at_text and after_anchor is after_text (the old "
            "names still work); anchor means a get_document_view paragraph "
            "id everywhere.",
        ],
        "generated_map": True,
    },
    "bulk-edit": {
        "summary": (
            "Many edits across one document in as few calls as possible."
        ),
        "steps": [
            {"tool": "get_document_view",
             "why": "one call returns the text plus stable anchor ids for "
                    "every block (scope to one section to save tokens)"},
            {"tool": "apply_edits",
             "why": "apply the whole edit list in one transaction (one "
                    "lock, one backup, one save), addressed by the view's "
                    "anchors; a stale anchor refuses the whole batch"},
            {"tool": "search_and_replace",
             "why": "pattern edits across the document; preview=true "
                    "dry-runs the batch and yields the count for "
                    "max_replacements"},
            {"tool": "set_paragraph_text",
             "why": "surgical fallback for single-paragraph rewrites when a "
                    "find string would be unwieldy"},
            {"tool": "validate",
             "why": "structural check after the pass"},
        ],
        "notes": [
            "Heuristic: three or more text edits in one section, use view "
            "+ apply_edits; otherwise the fine-grained tools.",
            "Every mutation still auto-backs up, so a bad batch rolls back "
            "via manage_backups restore.",
        ],
    },
    "merge-chapters": {
        "summary": (
            "Assemble several chapter files into one manuscript with the "
            "source formatting intact, then rebuild the generated lists."
        ),
        "steps": [
            {"tool": "copy_document",
             "why": "the base of the merged file is a DTG-stamped copy of "
                    "one chapter, never one of the sources in place"},
            {"tool": "get_document_info",
             "why": "run it on every source: paragraph counts to check the "
                    "insertion against afterwards"},
            {"tool": "delete_paragraphs",
             "why": "per-chapter reference lists come out before the merge "
                    "if the manuscript takes one combined list"},
            {"tool": "insert_document",
             "why": "one call per chapter, formatting='source', inserting "
                    "back to front so the earlier insertion points keep "
                    "their indices; read document_defaults in the result"},
            {"tool": "get_paragraph_format",
             "why": "sample inserted paragraphs from each chapter: spacing "
                    "and indents against the ones they had in the source"},
            {"tool": "format_text",
             "why": "a range per inserted block fixes character formatting "
                    "the merge reconciled away; add find to reach a "
                    "substring inside one run instead"},
            {"tool": "set_paragraph_format",
             "why": "outline_level tags chapter and section headings when "
                    "the sources style headings directly"},
            {"tool": "insert_reference_list",
             "why": "type='toc' (and 'table_list' / 'figure_list') after "
                    "the content is in place"},
            {"tool": "com_refresh_fields",
             "why": "fills the TOC and every field with real page numbers; "
                    "reports the field count per story"},
            {"tool": "validate",
             "why": "checks=['core', 'citation_parity', 'cross_references'] "
                    "on the assembled file"},
        ],
        "notes": [
            "insert_document's document_defaults block names the properties "
            "whose resolved value differed between source and target and "
            "the shared style names responsible; read it every time.",
            "Insert back to front (last chapter first) so each insertion "
            "point index stays valid for the next call.",
            "com_refresh_fields recomputes PAGE and NUMPAGES at layout "
            "time, so the cached values inside headers and footers stay as "
            "they were; the printed output is still correct.",
            "com_refresh_fields walks every story range and then updates "
            "each TablesOfContents and TablesOfFigures MEMBER. Under late "
            "binding the collection itself has no Update, so a script "
            "calling doc.TablesOfContents.Update() fails; iterate "
            "1..Count and update each one.",
        ],
    },
    "build-lists-without-heading-styles": {
        "summary": (
            "Build a TOC or a caption list on a document that formats its "
            "headings directly instead of using Heading styles."
        ),
        "steps": [
            {"tool": "get_outline",
             "why": "detect_formatted=true returns heading CANDIDATES with "
                    "a confidence and an inferred level, not a declared "
                    "outline; read it before acting on it"},
            {"tool": "set_paragraph_format",
             "why": "outline_level per candidate makes the structure "
                    "durable: Word's navigation pane and the TOC field "
                    "both honor it without restyling the text"},
            {"tool": "define_style",
             "why": "a caption list keys on a paragraph style, so define "
                    "one for the captions the list should collect"},
            {"tool": "apply_style",
             "why": "apply that style to the caption paragraphs"},
            {"tool": "insert_caption",
             "why": "SEQ-numbered captions are what a caption list "
                    "collects; plain bold text is not"},
            {"tool": "insert_reference_list",
             "why": "type='toc' reads outline levels; 'table_list' / "
                    "'figure_list' read the SEQ captions"},
            {"tool": "com_refresh_fields",
             "why": "the lists stay empty until a field update runs"},
            {"tool": "list_elements",
             "why": "type='toc' shows each field's own cached entries, so "
                    "check what each list actually collected"},
        ],
        "notes": [
            "The heuristic infers levels from formatting: centered bold "
            "scores level 1 with high confidence, bold level 2, italic "
            "level 3, centered alone level 1 with low confidence. Numbered "
            "captions are excluded.",
            "outline_level changes structure only; the text keeps the "
            "formatting the author gave it.",
            "com_refresh_fields updates each TablesOfContents and "
            "TablesOfFigures member in turn: the collection has no Update "
            "method under late binding.",
        ],
    },
    "merge-reference-lists": {
        "summary": (
            "Combine several chapters' reference lists into one list "
            "without losing run formatting or duplicating entries."
        ),
        "steps": [
            {"tool": "get_text",
             "why": "per chapter, the reference block as plain text for "
                    "comparison and dedupe"},
            {"tool": "parse_references",
             "why": "the parsed entries per chapter, for spotting the same "
                    "work cited in two chapters"},
            {"tool": "insert_document",
             "why": "carry a chapter's reference block into the combined "
                    "list with its italics and hanging indents intact; "
                    "harvesting the text and retyping it loses both"},
            {"tool": "apply_edits",
             "why": "one batch of delete ops removes the duplicates, and "
                    "move ops re-alphabetise entries verbatim"},
            {"tool": "set_paragraph_format",
             "why": "one hanging-indent pass over the combined list; "
                    "first_line_indent_pt clears the opposite attribute"},
            {"tool": "validate",
             "why": "checks=['citation_parity'] on the merged manuscript: "
                    "missing_references is the actionable list, "
                    "missing_references_unparsed holds the authors the "
                    "heuristic could not resolve"},
        ],
        "notes": [
            "Entries carry run-level formatting (italic journal titles), "
            "so move and insert them as elements; never rebuild them from "
            "harvested text.",
            "citation_parity keys on an author phrase, so organizational "
            "authors resolve, but check missing_references_unparsed before "
            "treating the list as clean.",
        ],
    },
}


def _step(step: dict) -> dict:
    """A recipe step on the family surface: the recipe data names the op
    (its old tool name); the served step names the tool that holds it and
    the op, so a caller can make the call exactly as written."""
    from ..surface.groups import OP_GROUP

    op = step["tool"]
    out = {"tool": OP_GROUP.get(op), "op": op}
    out.update({k: v for k, v in step.items() if k != "tool"})
    return out


def get_workflows(task: str | None = None) -> dict:
    """No task: list available tasks with summaries. With a task: the
    recommended sequence, one why-line per step, plus notes. Each step names
    the tool and the op to call."""
    if task is None:
        return {
            "tasks": [
                {"task": name, "summary": wf["summary"]}
                for name, wf in WORKFLOWS.items()
            ],
            "note": (
                "call again with task='<name>' for the step-by-step "
                "sequence."
            ),
        }
    wf = WORKFLOWS.get(task)
    if wf is None:
        raise WordMcpError(
            f"unknown task {task!r}; available tasks: {sorted(WORKFLOWS)}"
        )
    out = {"task": task, **{k: v for k, v in wf.items() if k != "generated_map"},
           "steps": [_step(step) for step in wf["steps"]]}
    if wf.get("generated_map"):
        out["map"] = migration_map_v2()
    return out


#: Released tool names with no 3.0 op.
REMOVED_IN_V3 = ("enable_tools", "disable_tools")


def migration_map_v2() -> list[dict]:
    """The 2.x -> 3.0 map, generated from the live registry and the
    surface's own rename tables, so it cannot drift from what the server
    accepts (scripts/generate_surface_map.py writes the same facts to
    migration/v2_to_v3.json; a test checks both against the released 2.2.1
    tool list)."""
    from .. import registry
    from ..surface import normalize
    from ..surface.groups import OP_GROUP

    rows: list[dict] = []
    for op in sorted(registry.public_ops()):
        if op == "stamp_anchors":
            continue  # new in 3.0: the writing half of get_document_view (row below)
        row: dict = {"old": op, "tool": OP_GROUP.get(op), "op": op}
        changed = dict(normalize.RENAMED_ARGS.get(op, {}))
        for (vop, arg), values in normalize.VALUE_RENAMES.items():
            if vop == op:
                changed.update({f"{arg}={a}": f"{arg}={b}" for a, b in values.items()})
        if changed:
            row["changed"] = changed
        rows.append(row)
    rows.append({"old": "get_document_view (stamp_anchors=true)", "tool": OP_GROUP.get(
        "stamp_anchors"), "op": "stamp_anchors"})
    rows += [{"old": name, "tool": None, "op": None} for name in REMOVED_IN_V3]
    return rows
