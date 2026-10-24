"""word/settings.xml switches, placed where the schema puts them.

CT_Settings is a sequence: Word reads its children in that order, and a
switch written out of order may be ignored or flagged. ensure_setting()
inserts a child at its schema position (ECMA-376 Part 1, 17.15.1.78),
whatever subset of the sequence the document already carries.
"""

from __future__ import annotations

from lxml import etree

from ..core.package import qn

#: CT_Settings child order (the elements this server can write, and every
#: element that may precede or follow them).
ORDER = (
    "writeProtection", "view", "zoom", "removePersonalInformation",
    "removeDateAndTime", "doNotDisplayPageBoundaries", "displayBackgroundShape",
    "printPostScriptOverText", "printFractionalCharacterWidth", "printFormsData",
    "embedTrueTypeFonts", "embedSystemFonts", "saveSubsetFonts", "saveFormsData",
    "mirrorMargins", "alignBordersAndEdges", "bordersDoNotSurroundHeader",
    "bordersDoNotSurroundFooter", "gutterAtTop", "hideSpellingErrors",
    "hideGrammaticalErrors", "activeWritingStyle", "proofState", "formsDesign",
    "attachedTemplate", "linkStyles", "stylePaneFormatFilter",
    "stylePaneSortMethod", "documentType", "mailMerge", "revisionView",
    "trackRevisions", "doNotTrackMoves", "doNotTrackFormatting",
    "documentProtection", "autoFormatOverride", "styleLockTheme",
    "styleLockQFSet", "defaultTabStop", "autoHyphenation",
    "consecutiveHyphenLimit", "hyphenationZone", "doNotHyphenateCaps",
    "showEnvelope", "summaryLength", "clickAndTypeStyle", "defaultTableStyle",
    "evenAndOddHeaders", "bookFoldRevPrinting", "bookFoldPrinting",
    "bookFoldPrintingSheets", "drawingGridHorizontalSpacing",
    "drawingGridVerticalSpacing", "displayHorizontalDrawingGridEvery",
    "displayVerticalDrawingGridEvery", "doNotUseMarginsForDrawingGridOrigin",
    "drawingGridHorizontalOrigin", "drawingGridVerticalOrigin",
    "doNotShadeFormData", "noPunctuationKerning", "characterSpacingControl",
    "printTwoOnOne", "strictFirstAndLastChars", "noLineBreaksAfter",
    "noLineBreaksBefore", "savePreviewPicture", "doNotValidateAgainstSchema",
    "saveInvalidXml", "ignoreMixedContent", "alwaysShowPlaceholderText",
    "doNotDemarcateInvalidXml", "saveXmlDataOnly", "useXSLTWhenSaving",
    "saveThroughXslt", "showXMLTags", "alwaysMergeEmptyNamespace",
    "updateFields", "hdrShapeDefaults", "footnotePr", "endnotePr", "compat",
    "docVars", "rsids", "mathPr", "attachedSchema", "themeFontLang",
    "clrSchemeMapping", "doNotIncludeSubdocsInStats",
    "doNotAutoCompressPictures", "forceUpgrade", "captions",
    "readModeInkLockDown", "smartTagType", "schemaLibrary",
    "shapeDefaults", "doNotEmbedSmartTags", "decimalSymbol", "listSeparator",
)
_RANK = {name: i for i, name in enumerate(ORDER)}
_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_M = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def ensure_setting(root: etree._Element, local: str, val: str | None = None) -> etree._Element:
    """The w:<local> child of w:settings, created at its schema position
    when absent. val, when given, is written as w:val."""
    el = root.find(qn(f"w:{local}"))
    if el is None:
        el = etree.Element(qn(f"w:{local}"))
        mine = _RANK[local]
        for child in root:
            if not isinstance(child.tag, str):
                continue  # comments and processing instructions
            q = etree.QName(child)
            if q.namespace == _M and q.localname == "mathPr":
                rank = _RANK["mathPr"]  # the one non-w: member of the sequence
            elif q.namespace == _W:
                rank = _RANK.get(q.localname, -1)
            else:
                rank = len(ORDER)  # extensions (w14:, w15:, ...) trail it
            if rank > mine:
                child.addprevious(el)
                break
        else:
            root.append(el)
    if val is not None:
        el.set(qn("w:val"), val)
    return el


def remove_setting(root: etree._Element, local: str) -> bool:
    el = root.find(qn(f"w:{local}"))
    if el is None:
        return False
    root.remove(el)
    return True


def set_track_revisions(pkg, enabled: bool) -> dict:
    """Word's Track Changes switch, w:trackRevisions, on or off. On is the
    bare element (a w:val="false" left by another program is dropped); off
    removes it. Returns {"track_changes", "was"}; the part is marked
    changed only when the switch actually changes."""
    if not pkg.has_part("word/settings.xml"):
        if not enabled:
            return {"track_changes": False, "was": False}
        from .protection import _create_settings_part

        _create_settings_part(pkg)
    root = pkg.root("word/settings.xml")
    was = on_off(root, "trackRevisions")
    el = root.find(qn("w:trackRevisions"))
    if enabled:
        if el is None or el.get(qn("w:val")) is not None:
            el = ensure_setting(root, "trackRevisions")
            el.attrib.pop(qn("w:val"), None)
            pkg.mark_dirty("word/settings.xml")
    elif el is not None:
        remove_setting(root, "trackRevisions")
        pkg.mark_dirty("word/settings.xml")
    return {"track_changes": enabled, "was": was}


def on_off(root: etree._Element, local: str) -> bool:
    """An on/off switch read the way Word reads it (present and not
    val=false/0/off)."""
    el = root.find(qn(f"w:{local}"))
    if el is None:
        return False
    return (el.get(qn("w:val")) or "true").lower() not in ("false", "0", "off")
