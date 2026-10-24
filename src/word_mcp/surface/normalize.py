"""Lenient on routing and shape, strict on meaning.

Every call is normalized BEFORE validation, and every change is echoed in the
result as `normalized_from` ({what: what was sent}) so the model learns the
canonical form. Nothing here changes what an op does once it runs: each rule
maps a spelling or a shape onto the ONE canonical value it unambiguously
names, and anything that does not map exactly is left for strict validation
to refuse as before.

C1  op names: case-insensitive, separators ignored ("InsertParagraphs",
    "insertParagraphs", "insert-paragraphs" route to insert_paragraphs), plus
    the released 2.2.1 tool names from the migration map. EXACT on the
    normalized key only; a test proves no two ops share a key. Anything
    fuzzier is a suggestion, never a route.
C2  flat arguments: an op's own canonical argument names sent beside `op`
    instead of inside `args` are moved into `args`; `path` and `file` are
    accepted for the op's file argument. Unknown keys are still refused.
C3  did you mean: an unknown op refuses NOT_FOUND (nothing ran) with at most
    three suggestions, each with its tool and one-line purpose; a destructive
    op is never suggested for a name that does not itself carry that verb.
E2  near-miss values and shapes: enum values matched without regard to case
    or separators, plus a short list of exact synonyms; {"search": "text"}
    for {"search": {"text": "text"}}; redact targets as plain strings;
    a watermark as a plain string; modify_table_structure "insert_rows".
S3  value casing is snake_case everywhere (set_document_protection now
    takes read_only and tracked_changes; readOnly and trackedChanges still
    work), and text-search arguments no longer say "anchor": after_anchor is
    after_text and anchor_text is at_text (the old names still work).
"""

from __future__ import annotations

import copy as _copy
import re
from typing import Any

#: The released 2.2.1 tool names that differ from their op. Every other
#: released tool name IS its op name (migration/v2_to_v3.json).
OLD_OP_NAMES: dict[str, str] = {}

#: renamed arguments, old name -> new name, per op.
RENAMED_ARGS: dict[str, dict[str, str]] = {
    "insert_content_control": {"after_anchor": "after_text"},
    "insert_caption": {"after_anchor": "after_text"},
    "insert_bookmark": {"anchor_text": "at_text"},
    "insert_hyperlink": {"anchor_text": "at_text"},
    "insert_equation": {"anchor_text": "at_text"},
    "import_table": {"after_anchor": "after_text"},
    "copy_table": {"after_anchor": "after_text"},
}

#: values renamed to snake_case, per (op, argument): old -> new. The old
#: values fold onto the new ones, so they keep working.
VALUE_RENAMES: dict[tuple[str, str], dict[str, str]] = {
    ("set_document_protection", "protection"): {"readOnly": "read_only",
                                                "trackedChanges": "tracked_changes"},
    ("insert_list", "levels[].format"): {"lowerLetter": "lower_letter",
                                         "upperLetter": "upper_letter",
                                         "lowerRoman": "lower_roman",
                                         "upperRoman": "upper_roman",
                                         "decimalZero": "decimal_zero"},
    ("set_list_numbering", "levels[].format"): {"lowerLetter": "lower_letter",
                                                "upperLetter": "upper_letter",
                                                "lowerRoman": "lower_roman",
                                                "upperRoman": "upper_roman",
                                                "decimalZero": "decimal_zero"},
}

#: Synonyms for the file argument.
FILE_SYNONYMS = ("path", "file")

#: Enum vocabularies of string arguments validated inside the ops:
#: (op, argument) -> the canonical values.
VOCAB: dict[tuple[str, str], tuple[str, ...]] = {
    ("insert_list", "kind"): ("bullet", "number"),
    ("insert_break", "type"): ("page", "section_next", "section_continuous",
                               "section_even", "section_odd"),
    ("modify_table_structure", "action"): ("insert", "delete", "merge", "unmerge", "split"),
    ("modify_table_structure", "target"): ("rows", "columns"),
    ("set_document_protection", "protection"): ("read_only", "comments", "tracked_changes",
                                                "forms", "none"),
    ("delete_element", "type"): ("equation", "image", "chart", "bookmark", "hyperlink",
                                 "caption", "reference_list", "content_control"),
    ("insert_reference_list", "type"): ("bibliography", "toc", "figure_list", "table_list",
                                        "equation_list", "index", "glossary"),
    ("manage_comment", "action"): ("add", "reply", "resolve", "delete"),
    ("manage_note", "action"): ("insert", "edit", "delete", "cleanup_orphans"),
    ("manage_source", "action"): ("add", "delete"),
    ("manage_backups", "action"): ("list", "restore", "purge", "snapshot"),
    ("resolve_revisions", "action"): ("accept", "reject"),
    ("com_multi_document", "action"): ("compare", "combine", "merge"),
    ("get_document_view", "detail"): ("structure", "text", "full"),
    ("stamp_anchors", "detail"): ("structure", "text", "full"),
    ("get_revision_report", "mode"): ("summary", "analytics"),
    ("convert_notes", "direction"): ("footnotes_to_endnotes", "endnotes_to_footnotes"),
    ("format_text", "case"): ("upper", "lower", "title", "sentence"),
    ("insert_chart", "chart_type"): ("bar", "column", "line", "pie", "scatter"),
    ("search_and_replace", "scope"): ("body", "footnotes", "headers", "all"),
    ("redact_text", "scope"): ("body", "headers", "footnotes", "all"),
    ("set_header_footer", "part"): ("header", "footer"),
    ("set_header_footer", "ref_type"): ("default", "first", "even"),
    ("set_page_numbers", "position"): ("header", "footer"),
    ("set_section_properties", "orientation"): ("portrait", "landscape"),
    ("list_elements", "type"): ("tables", "images", "charts", "equations", "bookmarks",
                                "sources", "sections", "section_blocks", "footnotes",
                                "endnotes", "fields", "reference_fields", "form_fields",
                                "content_controls", "template_placeholders",
                                "index_entries", "lists", "toc"),
}

#: Exact synonyms (after case/separator folding) that name a canonical value.
SYNONYMS: dict[tuple[str, str], dict[str, str]] = {
    ("insert_list", "kind"): {"numbered": "number", "numbers": "number", "bulleted": "bullet",
                              "bullets": "bullet"},
    ("insert_break", "type"): {"sectionnextpage": "section_next", "nextpage": "section_next",
                               "sectionbreak": "section_next", "section": "section_next",
                               "continuous": "section_continuous",
                               "sectionevenpage": "section_even",
                               "sectionoddpage": "section_odd", "pagebreak": "page"},
    ("modify_table_structure", "target"): {"row": "rows", "column": "columns",
                                           "col": "columns", "cols": "columns"},
}

#: modify_table_structure's combined action words.
_MTS_COMBINED = {"insertrows": ("insert", "rows"), "insertrow": ("insert", "rows"),
                 "insertcolumns": ("insert", "columns"), "insertcolumn": ("insert", "columns"),
                 "deleterows": ("delete", "rows"), "deleterow": ("delete", "rows"),
                 "deletecolumns": ("delete", "columns"), "deletecolumn": ("delete", "columns")}

#: Keys of a formatting object (format_text, set_paragraph_format, define_style,
#: apply_edits format ops), matched without regard to case or separators,
#: plus exact synonyms (a weaker model sent fontSize for size_pt).
def _format_keys() -> frozenset:
    """The engine's own formatting keys (ops/text.py), so this list cannot drift."""
    from ..ops.text import _CHAR_FMT_KEYS, _PARA_FMT_KEYS
    return frozenset(_CHAR_FMT_KEYS | _PARA_FMT_KEYS)


FORMAT_SYNONYMS = {"fontsize": "size_pt", "size": "size_pt", "fontsizept": "size_pt",
                   "sizept": "size_pt", "fontname": "font", "fontfamily": "font",
                   "align": "alignment", "fontcolor": "color", "colour": "color",
                   "textcolor": "color", "fontcolour": "color", "textcolour": "color"}

#: Option keys inside insert_reference_list's options, with synonyms.
REFLIST_OPTION_SYNONYMS = {"headinglevels": "levels", "toclevels": "levels"}

#: Location-object selectors whose value may be sent as a bare string.
_TEXT_SELECTORS = ("search", "after_heading")

#: Words that make an op destructive for C3's suggestion rule.
DESTRUCTIVE_VERBS = ("delete", "clear", "redact", "anonymiz", "purge", "overwrite")


def fold(value: str) -> str:
    """Case and separators folded: 'Tracked_Changes' -> 'trackedchanges'."""
    return re.sub(r"[\s_\-]+", "", value).lower()


# ------------------------------------------------------------------ op names

def op_keys(ops) -> dict[str, str]:
    """folded key -> canonical op, for every op and old name. Raises when two
    names would share a key (a test runs this over the registry)."""
    keys: dict[str, str] = {}
    for name in [*ops, *OLD_OP_NAMES]:
        target = OLD_OP_NAMES.get(name, name)
        k = fold(name)
        if k in keys and keys[k] != target:
            raise ValueError(f"op names {keys[k]} and {name} fold to the same key {k}")
        keys[k] = target
    return keys


def route_op(op: str, ops) -> str | None:
    """The canonical op for `op`, by EXACT folded key; None when there is none."""
    if op in ops:
        return op
    return op_keys(ops).get(fold(op))


def _distance(a: str, b: str) -> int:
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cur.append(min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb)))
        prev = cur
    return prev[-1]


def suggestions(op: str, ops, limit: int = 3) -> list[str]:
    """Up to `limit` op names closest to `op`, never a destructive op
    for a name without that verb."""
    q = fold(op)
    scored = []
    for name in sorted({*ops, *OLD_OP_NAMES.values()}):
        f = fold(name)
        if any(v in f for v in DESTRUCTIVE_VERBS) and not any(
                v in f and v in q for v in DESTRUCTIVE_VERBS):
            continue
        d = _distance(q, f)
        if q and (q in f or f in q):
            d = min(d, abs(len(f) - len(q)) // 2)
        scored.append((d, name))
    scored.sort()
    cut = max(3, len(q) // 2)
    return [n for d, n in scored if d <= cut][:limit]


# ------------------------------------------------------------- args and shapes

def flatten(arguments: dict[str, Any], fields) -> tuple[dict[str, Any], list[str]]:
    """C2: canonical argument names (and the file synonyms) sent beside `op`
    move into args. Returns (arguments, moved names). Anything else stays
    where it is, to be refused."""
    extra = [k for k in arguments if k not in ("op", "args")]
    movable = [k for k in extra if k in fields or k in FILE_SYNONYMS]
    if not movable:
        return arguments, []
    args = dict(arguments.get("args") or {}) if isinstance(arguments.get("args"), dict) else None
    if args is None and arguments.get("args") is not None:
        return arguments, []
    args = args or {}
    out = {k: v for k, v in arguments.items() if k not in movable}
    for k in movable:
        if k in args:
            return arguments, []  # the same name twice: leave it to be refused
        args[k] = arguments[k]
    out["args"] = args
    return out, movable


def _file_arg(fields) -> str | None:
    for name in ("file_path", "target_path", "template_path"):
        if name in fields:
            return name
    return None


def normalize_args(op: str, args: dict[str, Any], fields) -> tuple[dict[str, Any], dict]:
    """E2 and S3 value and shape rules for one op. Returns (args, {what: sent})."""
    sent: dict[str, Any] = {}
    out = dict(args)
    # the file synonyms.
    target = _file_arg(fields)
    for syn in FILE_SYNONYMS:
        if syn in out and syn not in fields and target and target not in out:
            sent[syn] = out[syn]
            out[target] = out.pop(syn)
    # renamed arguments.
    for old, new in RENAMED_ARGS.get(op, {}).items():
        if old in out and new not in out and new in fields:
            sent[old] = out[old]
            out[new] = out.pop(old)
    # modify_table_structure "insert_rows".
    if op == "modify_table_structure" and isinstance(out.get("action"), str):
        combo = _MTS_COMBINED.get(fold(out["action"]))
        if combo and "target" not in out:
            sent["action"] = out["action"]
            out["action"], out["target"] = combo
    # Enum values: case and separators, plus exact synonyms.
    for name, value in list(out.items()):
        vocab = VOCAB.get((op, name))
        if not vocab or not isinstance(value, str) or value in vocab:
            continue
        hit = {fold(v): v for v in vocab}.get(fold(value)) or SYNONYMS.get(
            (op, name), {}).get(fold(value))
        if hit:
            sent.setdefault(name, value)
            out[name] = hit
    # redact_text: targets as plain strings.
    if op == "redact_text" and isinstance(out.get("targets"), list) and any(
            isinstance(t, str) for t in out["targets"]):
        sent["targets"] = _copy.deepcopy(out["targets"])
        out["targets"] = [{"find": t} if isinstance(t, str) else t for t in out["targets"]]
    # the column key of a table cell address is "cell"; "col" and
    # "column" are accepted and echoed.
    cell_list = {"format_cells": "targets", "set_cells": "edits"}.get(op)
    for key in ([cell_list] if cell_list else []):
        items = out.get(key)
        if isinstance(items, list) and any(
                isinstance(t, dict) and "cell" not in t and ({"col", "column"} & set(t))
                for t in items):
            sent[key] = _copy.deepcopy(items)
            fixed = []
            for t in items:
                if isinstance(t, dict) and "cell" not in t:
                    t = dict(t)
                    for alias in ("col", "column"):
                        if alias in t:
                            t["cell"] = t.pop(alias)
                            break
                fixed.append(t)
            out[key] = fixed
    # apply_style: a range sent as a bare paragraph number or a list of one
    # or two ("Input should be a valid dictionary").
    if op == "apply_style":
        r = out.get("range")
        ints = (isinstance(r, list) and 1 <= len(r) <= 2
                and all(isinstance(x, int) and not isinstance(x, bool) for x in r))
        if (isinstance(r, int) and not isinstance(r, bool)) or ints:
            sent["range"] = _copy.deepcopy(r)
            first, last = (r, r) if isinstance(r, int) else (r[0], r[-1])
            out["range"] = {"start": first, "end": last}
    # set_watermark: a plain string is the text ("none" keeps removing).
    if op == "set_watermark" and isinstance(out.get("watermark"), str):
        w = out["watermark"]
        if fold(w) == "none":
            if w != "none":
                sent["watermark"] = w
                out["watermark"] = "none"
        else:
            sent["watermark"] = w
            out["watermark"] = {"text": w}
    # Formatting objects: key spelling (fontSize -> size_pt), also inside
    # define_style's two formatting objects.
    for key in ("formatting", "format", "character_formatting", "paragraph_formatting"):
        if isinstance(out.get(key), dict):
            fixed = _fix_format_keys(out[key])
            if fixed != out[key]:
                sent.setdefault(key, _copy.deepcopy(out[key]))
                out[key] = fixed
    if op == "apply_edits" and isinstance(out.get("edits"), list):
        edits = []
        for e in out["edits"]:
            if isinstance(e, dict):
                e = {**e, **{k: _fix_format_keys(e[k]) for k in ("formatting", "format")
                             if isinstance(e.get(k), dict)}}
            edits.append(e)
        if edits != out["edits"]:
            sent.setdefault("edits", _copy.deepcopy(out["edits"]))
            out["edits"] = edits
    # insert_reference_list: TOC levels sent beside options, or as heading_levels.
    if op == "insert_reference_list":
        opts = dict(out.get("options") or {}) if isinstance(out.get("options") or {}, dict) else None
        if opts is not None:
            moved = False
            for key in list(out):
                if key not in fields and fold(key) in ("levels", *REFLIST_OPTION_SYNONYMS):
                    sent.setdefault(key, out[key])
                    opts.setdefault("levels", out.pop(key))
                    moved = True
            for key in list(opts):
                canon = REFLIST_OPTION_SYNONYMS.get(fold(key))
                if canon and canon not in opts:
                    sent.setdefault(f"options.{key}", opts[key])
                    opts[canon] = opts.pop(key)
                    moved = True
            if moved:
                out["options"] = opts
    # Location objects: {"search": "text"}, {"after_heading": "Methods"},
    # {"header": 0}. Only the arguments that hold a location are rewritten:
    # the same words are ordinary keys elsewhere (fill_template's data,
    # margins_pt's header and footer, move_section's after_heading text).
    for key in _LOCATION_ARGS + (("edits",) if op == "apply_edits" else ()):
        if key in out:
            fixed = _fix_locations(out[key])
            if fixed != out[key]:
                sent.setdefault(key, _copy.deepcopy(out[key]))
                out[key] = fixed
    return out, sent


#: The arguments whose value is a location object, or holds some (a range's
#: start and end, apply_style's target, each apply_edits edit).
_LOCATION_ARGS = ("location", "range", "target")


def _fix_format_keys(fmt: dict) -> dict:
    keys = _format_keys()
    known = {fold(k): k for k in keys}
    out = {}
    for k, v in fmt.items():
        if k in keys:
            out[k] = v
            continue
        canon = known.get(fold(k)) or FORMAT_SYNONYMS.get(fold(k))
        out[canon if canon and canon not in fmt else k] = v
    # A size or spacing sent as text with its unit ("14pt") is read as points;
    # the original is kept in normalized_from.
    from ..ops.text import coerce_point_texts
    return coerce_point_texts(out)


def _fix_locations(value: Any) -> Any:
    if isinstance(value, list):
        return [_fix_locations(v) for v in value]
    if not isinstance(value, dict):
        return value
    out = {k: _fix_locations(v) for k, v in value.items()}
    for sel in _TEXT_SELECTORS:
        if isinstance(out.get(sel), str):
            out[sel] = {"text": out[sel]}
    for part in ("header", "footer"):  # header and footer shorthands
        if part in out:
            out[part] = _fix_story_spec(out[part])
    return out


#: ref_type spellings for a header/footer location (Word's own names for
#: the default part are "odd" and "primary").
_REF_TYPE_SYNONYMS = {"odd": "default", "primary": "default", "firstpage": "first",
                      "evenpage": "even", "evenpages": "even", "oddpages": "default"}


def _fix_ref_type(value: Any) -> Any:
    if not isinstance(value, str):
        return value
    f = fold(value)
    if f in ("default", "first", "even"):
        return f
    return _REF_TYPE_SYNONYMS.get(f, value)


def _fix_story_spec(spec: Any) -> Any:
    """{"header": 0} (a section), {"header": "first"} (a ref_type),
    {"header": true}, and "type" for "ref_type" inside the object."""
    if spec is True:
        return {}
    if isinstance(spec, int) and not isinstance(spec, bool):
        return {"section": spec}
    if isinstance(spec, str):
        return {"ref_type": _fix_ref_type(spec)}
    if isinstance(spec, dict):
        spec = dict(spec)
        if "type" in spec and "ref_type" not in spec:
            spec["ref_type"] = spec.pop("type")
        if "ref_type" in spec:
            spec["ref_type"] = _fix_ref_type(spec["ref_type"])
    return spec


# ------------------------------------------- schema enums (Literal arguments)

def enum_fix(schema: dict[str, Any], args: dict[str, Any]) -> tuple[dict[str, Any], dict]:
    """Case-insensitive matching for arguments whose schema is an enum."""
    props = schema.get("properties") or {}
    sent: dict[str, Any] = {}
    out = dict(args)
    for name, value in args.items():
        if not isinstance(value, str) or name not in props:
            continue
        values = _enum_values(props[name], schema)
        if values and value not in values:
            hit = {fold(v): v for v in values if isinstance(v, str)}.get(fold(value))
            if hit:
                sent[name] = value
                out[name] = hit
    return out, sent


def _enum_values(prop: dict, root: dict) -> list:
    if "$ref" in prop:
        prop = (root.get("$defs") or {}).get(prop["$ref"].rsplit("/", 1)[-1], {})
    if "enum" in prop:
        return list(prop["enum"])
    for key in ("anyOf", "oneOf"):
        for sub in prop.get(key) or []:
            vals = _enum_values(sub, root)
            if vals:
                return vals
    return []
