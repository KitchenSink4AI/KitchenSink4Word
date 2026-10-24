"""The document data a content control is bound to (w:dataBinding).

A bound control shows a value kept in a data store of the package, addressed
by an XPath: a custom XML part, or one of Word's two built-in stores for the
document properties (the core properties such as Title and Subject, and the
extended ones such as Company), which Word keeps in docProps/core.xml and
docProps/app.xml. Word fills the control from that value every time it opens
the file, so text written into the control and not into the data is replaced
on open: the edit is silently undone, tracked or not (measured in Word on
made-up files). set_content_control_value and fill_form_fields write the data
too, and the save path refuses any other change to a bound control's text
that the data does not hold: for a date, drop-down or check box, the text
Word shows from the data (shown_for). Word also writes a control's new value
into its data as it tracks an edit there, and its Reject All puts the old
value back from the restored text (data_for).
"""

from __future__ import annotations

import copy
import re

from lxml import etree

from . import xmlsafe
from .package import qn

_DS = "http://schemas.openxmlformats.org/officeDocument/2006/customXml"
_SDT, _SDTPR, _SDTC = qn("w:sdt"), qn("w:sdtPr"), qn("w:sdtContent")
_BINDING = qn("w:dataBinding")
_ITEM = re.compile(r"customXml/item(\d+)\.xml")
_PREFIX = re.compile(r"""xmlns:([\w.-]+)\s*=\s*(['"])(.*?)\2""")


def binding(sdt: etree._Element) -> tuple[str, str, dict] | None:
    """(store item id, xpath, prefixes) of a bound control, else None."""
    pr = sdt.find(_SDTPR)
    el = pr.find(_BINDING) if pr is not None else None
    if el is None or not el.get(qn("w:xpath")):
        return None
    prefixes = {m.group(1): m.group(3) for m in _PREFIX.finditer(el.get(qn("w:prefixMappings")) or "")}
    return (el.get(qn("w:storeItemID")) or "").strip().upper(), el.get(qn("w:xpath")), prefixes


def _props_part(pkg, item: str) -> str | None:
    rels = item.replace("customXml/", "customXml/_rels/") + ".rels"
    if pkg.has_part(rels):
        root = xmlsafe.fromstring(pkg.raw_part(rels), part=rels)
        for rel in root:
            if (rel.get("Type") or "").endswith("/customXmlProps"):
                target = rel.get("Target") or ""
                name = "customXml/" + target.rsplit("/", 1)[-1]
                if pkg.has_part(name):
                    return name
    # another editor may drop the item's relationships part; Word's own
    # naming pairs itemN.xml with itemPropsN.xml
    m = _ITEM.fullmatch(item)
    name = f"customXml/itemProps{m.group(1)}.xml" if m else None
    return name if name and pkg.has_part(name) else None


#: Word's built-in data stores for the document properties: a control bound
#: to one shows a core property (Title, Subject, Author...) or an extended
#: one (Company, Manager...), kept in these parts rather than in customXml.
CORE_PROPERTIES = "{6C3C8BC8-F283-45AE-878A-BAB7291924A1}"
EXTENDED_PROPERTIES = "{6668398D-A668-4E3E-A5EB-62B293D839F1}"
_BUILT_IN = {CORE_PROPERTIES: "docProps/core.xml", EXTENDED_PROPERTIES: "docProps/app.xml"}


def property_store(store_id: str) -> bool:
    """Whether the store is one of Word's document property stores."""
    return store_id in _BUILT_IN


#: the names Word's Info pane gives the properties its controls bind to
_PROPERTY_NAMES = {"title": "Title", "subject": "Subject", "creator": "Author", "keywords": "Keywords",
                   "description": "Comments", "category": "Category", "contentStatus": "Status",
                   "Company": "Company", "Manager": "Manager"}


def property_name(sdt: etree._Element) -> str | None:
    """The document property a control is bound to (Title, Company...), or
    None for a control bound to a custom XML part (or not bound)."""
    found = binding(sdt)
    if found is None or not property_store(found[0]):
        return None
    last = found[1].rstrip("/").rsplit("/", 1)[-1].split("[", 1)[0].rsplit(":", 1)[-1]
    return _PROPERTY_NAMES.get(last, last)


#: the core properties that name a person as the document's author
_AUTHOR_PROPERTIES = ("creator", "lastModifiedBy")


def author_property(sdt: etree._Element) -> bool:
    """Whether the control is bound to the document's Author (dc:creator)
    or Last Modified By property, which never takes an email address."""
    found = binding(sdt)
    if found is None or found[0] != CORE_PROPERTIES:
        return False
    last = found[1].rstrip("/").rsplit("/", 1)[-1].split("[", 1)[0].rsplit(":", 1)[-1]
    return last in _AUTHOR_PROPERTIES


def data_day(data: str | None) -> str | None:
    """The day an ISO date or date-time in a control's data names, as
    YYYY-MM-DD, else None."""
    m = _ISO_DAY.fullmatch(data or "")
    return m.group(1) if m else None


def store_part(pkg, store_id: str) -> str | None:
    """The part holding this store: the document property part for Word's
    built-in stores, else the custom XML part whose properties carry the id."""
    built_in = _BUILT_IN.get(store_id)
    if built_in is not None:
        return built_in if pkg.has_part(built_in) else None
    for name in pkg.part_names():
        if not _ITEM.fullmatch(name):
            continue
        props = _props_part(pkg, name)
        if props is None:
            continue
        root = xmlsafe.fromstring(pkg.raw_part(props), part=props)
        if (root.get(f"{{{_DS}}}itemID") or "").strip().upper() == store_id:
            return name
    return None


def _target(pkg, sdt, before: bool = False):
    found = binding(sdt)
    if found is None:
        return None
    store_id, xpath, prefixes = found
    part = store_part(pkg, store_id)
    if part is None:
        return None
    try:
        root = xmlsafe.fromstring(pkg.raw_part(part), part=part) if before else pkg.root(part)
        hits = root.xpath(xpath, namespaces=prefixes)
    except (etree.XPathError, etree.XMLSyntaxError, ValueError):
        return None
    if not isinstance(hits, list) or len(hits) != 1:
        return None
    return part, hits[0]


def value(pkg, sdt: etree._Element, *, before: bool = False) -> str | None:
    """The data's current value for a bound control (None when the binding
    cannot be followed: then Word cannot fill the control either). before:
    the value the data part held when the file was opened."""
    target = _target(pkg, sdt, before=before)
    if target is None:
        return "" if _absent_property(pkg, sdt, before) else None
    _part, hit = target
    if isinstance(hit, etree._Element):
        return "".join(hit.itertext())
    return str(hit)


_STEP = re.compile(r"([\w.-]+):([\w.-]+)\[1\]")


def _absent_property(pkg, sdt: etree._Element, before: bool) -> bool:
    """Whether the control is bound to a document property its part does not
    hold: Word reads that as an empty property and shows the control empty
    (measured: a Subject control over a core part with no subject element)."""
    found = binding(sdt)
    if found is None or not property_store(found[0]):
        return False
    part = store_part(pkg, found[0])
    if part is None:
        return False
    try:
        root = xmlsafe.fromstring(pkg.raw_part(part), part=part) if before else pkg.root(part)
        return root.xpath(found[1], namespaces=found[2]) == []
    except (etree.XPathError, etree.XMLSyntaxError, ValueError):
        return False


def _new_property(pkg, sdt: etree._Element):
    """For a control bound to a document property the part does not hold yet
    (no dc:subject element, say), the new element at the binding's path, as
    Word adds it when the control is filled; None for any other binding."""
    found = binding(sdt)
    if found is None or not property_store(found[0]):
        return None
    store_id, xpath, prefixes = found
    part = store_part(pkg, store_id)
    steps = xpath.split("/")
    if part is None or len(steps) < 3 or steps[0]:
        return None
    last = _STEP.fullmatch(steps[-1])
    if last is None or last.group(1) not in prefixes:
        return None
    try:
        if pkg.root(part).xpath(xpath, namespaces=prefixes):
            return None                  # there, but not a single plain element
        hits = pkg.root(part).xpath("/".join(steps[:-1]), namespaces=prefixes)
    except (etree.XPathError, ValueError):
        return None
    if not isinstance(hits, list) or len(hits) != 1 or not isinstance(hits[0], etree._Element):
        return None
    el = etree.SubElement(hits[0], f"{{{prefixes[last.group(1)]}}}{last.group(2)}")
    return part, el


def set_value(pkg, sdt: etree._Element, text: str) -> bool:
    """Write a bound control's value into its data; False when the binding
    cannot be followed or the value is not plain text (an element with
    child elements). A document property the part lacks is added."""
    target = _target(pkg, sdt) or _new_property(pkg, sdt)
    if target is None:
        return False
    part, hit = target
    if isinstance(hit, etree._Element):
        if len(hit):
            return False
        hit.text = text
    elif getattr(hit, "is_attribute", False):
        hit.getparent().set(hit.attrname, text)
    else:
        return False
    pkg.mark_dirty(part)
    return True


def shown_text(sdt: etree._Element) -> str:
    """The control's text as Word shows it with every change accepted."""
    from ..ops.read import paragraph_text

    content = sdt.find(_SDTC)
    if content is None:
        return ""
    paras = list(content.iter(qn("w:p")))
    if paras:
        return "\n".join(paragraph_text(p) for p in paras)
    holder = etree.Element(qn("w:p"))
    for child in content:
        holder.append(copy.deepcopy(child))
    return paragraph_text(holder)


def data_is_text(sdt: etree._Element) -> bool:
    """Whether the control's data holds its shown text (plain text, rich
    text, combo box); a date, check box, drop-down or picture keeps another
    form of the value there."""
    return control_kind(sdt) == "text"


_KINDS = {"date": "date", "dropDownList": "dropdown", "checkbox": "checkbox", "picture": "picture"}
_ISO_DAY = re.compile(r"\s*(\d{4}-\d{2}-\d{2})(?:T[\d:.]+(?:Z|[+-]\d{2}:\d{2})?)?\s*")


def control_kind(sdt: etree._Element) -> str:
    """'date', 'dropdown', 'checkbox', 'picture', or 'text' for a control
    whose data holds its shown text (plain text, rich text, combo box)."""
    pr = sdt.find(_SDTPR)
    if pr is not None:
        for child in pr:
            if isinstance(child.tag, str) and etree.QName(child).localname in _KINDS:
                return _KINDS[etree.QName(child).localname]
    return "text"


_MONTHS = ("January", "February", "March", "April", "May", "June", "July", "August",
           "September", "October", "November", "December")
_WEEKDAYS = ("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday")


def _date_fields(fmt: str) -> list[tuple[str, str | int]] | None:
    """A Word date format as ("lit", text) and (letter, run length) items for
    its day, month and year fields; None for any other field (hours, AM/PM,
    eras...)."""
    out: list = []
    i = 0
    while i < len(fmt):
        c = fmt[i]
        if c == "'":
            j = fmt.find("'", i + 1)
            j = len(fmt) if j < 0 else j
            out.append(("lit", fmt[i + 1:j]))
            i = j + 1
            continue
        if c in "dMy":
            j = i
            while j < len(fmt) and fmt[j] == c:
                j += 1
            run = j - i
            if (c == "d" and run > 4) or (c == "M" and run > 4) or (c == "y" and run not in (2, 4)):
                return None
            out.append((c, run))
            i = j
            continue
        if c.isalpha():
            return None
        out.append(("lit", c))
        i += 1
    return out


def names_are_english(sdt: etree._Element) -> bool:
    """Whether a date control writes day and month names in English (its
    language is English or not given), the only names read and written
    here."""
    el = sdt.find(f"{_SDTPR}/{qn('w:date')}/{qn('w:lid')}")
    lid = (el.get(qn("w:val")) or "") if el is not None else ""
    return not lid or lid.lower().startswith("en")


def format_date(day, fmt: str, *, names: bool = False) -> str | None:
    """``day`` written in a Word date format (dd/MM/yyyy, M.d.yy, d MMMM yyyy,
    dddd, MMMM d, yyyy...). Day and month names are written in English, and
    only when ``names``; None for a format this cannot write."""
    fields = _date_fields(fmt)
    if fields is None:
        return None
    out = []
    for c, run in fields:
        if c == "lit":
            out.append(run)
        elif c == "d" and run <= 2:
            out.append("%0*d" % (run, day.day))
        elif c == "M" and run <= 2:
            out.append("%0*d" % (run, day.month))
        elif c == "y":
            out.append("%04d" % day.year if run == 4 else "%02d" % (day.year % 100))
        elif not names:
            return None
        elif c == "d":
            name = _WEEKDAYS[day.weekday()]
            out.append(name[:3] if run == 3 else name)
        else:
            name = _MONTHS[day.month - 1]
            out.append(name[:3] if run == 3 else name)
    return "".join(out)


def parse_date(text: str, fmt: str, *, names: bool = False):
    """``text`` read as a date in a Word date format, or None: the reverse
    of format_date. A two-digit year is read as Word reads it, 1930 to 2029.
    A weekday name is read but not checked against the date."""
    import datetime

    fields = _date_fields(fmt)
    if fields is None:
        return None
    pattern, kinds = "", []
    for c, run in fields:
        if c == "lit":
            pattern += re.escape(run)
        elif c in "dM" and run <= 2:
            pattern += r"(\d{1,2})"
            kinds.append(c)
        elif c == "y":
            pattern += r"(\d{4})" if run == 4 else r"(\d{2})"
            kinds.append("y%d" % run)
        elif not names:
            return None
        else:
            pattern += r"([^\W\d_]+\.?)"
            kinds.append("weekday" if c == "d" else "month")
    m = re.fullmatch(pattern, (text or "").strip(), re.IGNORECASE)
    if m is None:
        return None
    day = month = year = None
    for kind, got in zip(kinds, m.groups()):
        if kind == "d":
            day = int(got)
        elif kind == "M":
            month = int(got)
        elif kind == "y4":
            year = int(got)
        elif kind == "y2":
            year = int(got) + (1900 if int(got) >= 30 else 2000)
        elif kind == "month":
            word = got.rstrip(".").lower()
            hits = [i for i, name in enumerate(_MONTHS, 1)
                    if name.lower() == word or (len(word) >= 3 and name.lower().startswith(word))]
            if len(hits) != 1:
                return None
            month = hits[0]
        elif not any(name.lower().startswith(got.rstrip(".").lower()) for name in _WEEKDAYS):
            return None
    if None in (day, month, year):
        return None
    try:
        return datetime.date(year, month, day)
    except ValueError:
        return None


def shown_for(sdt: etree._Element, data: str) -> str | None:
    """What Word shows in a bound date, drop-down or check box control that
    it fills from ``data``: the date in the control's own format, the list
    item whose value the data holds, the box the data ticks. None when that
    cannot be told here (a picture; a date format with names in a language
    other than English; a value no list item has)."""
    import datetime

    pr = sdt.find(_SDTPR)
    kind = control_kind(sdt)
    if pr is None:
        return None
    if kind == "dropdown":
        found = pr.find(qn("w:dropDownList"))
        for item in found.findall(qn("w:listItem")) if found is not None else ():
            if item.get(qn("w:value")) == data:
                return item.get(qn("w:displayText")) or data
        return None
    if kind == "checkbox":
        box = pr.find(qn("w14:checkbox"))
        if box is None:
            return None
        ticked = data.strip().lower() in ("true", "1")
        state = box.find(qn("w14:checkedState" if ticked else "w14:uncheckedState"))
        code = state.get(qn("w14:val")) if state is not None else None
        try:
            return chr(int(code, 16)) if code else ("☒" if ticked else "☐")
        except ValueError:
            return None
    if kind == "date":
        el = pr.find(qn("w:date"))
        if el is None:
            return None
        mapped = el.find(qn("w:storeMappedDataAs"))
        if mapped is not None and mapped.get(qn("w:val")) == "text":
            return data
        fmt = el.find(qn("w:dateFormat"))
        m = _ISO_DAY.fullmatch(data)
        if fmt is None or not fmt.get(qn("w:val")) or m is None:
            return None
        try:
            day = datetime.date.fromisoformat(m.group(1))
        except ValueError:
            return None
        return format_date(day, fmt.get(qn("w:val")), names=names_are_english(sdt))
    return None


def _glyph(box: etree._Element, ticked: bool) -> str | None:
    state = box.find(qn("w14:checkedState" if ticked else "w14:uncheckedState"))
    code = state.get(qn("w14:val")) if state is not None else None
    try:
        return chr(int(code, 16)) if code else ("☒" if ticked else "☐")
    except ValueError:
        return None


def data_for(sdt: etree._Element, text: str, current: str | None):
    """What Word writes into a bound control's data when the control comes
    to show ``text``: Word pushes a control's content into its data as it
    changes, and its Reject All does so for the text it restores (measured
    in Word on made-up forms). Returns (data, sync), where sync(sdt) brings
    the control's own copy of the value in step (a date's w:fullDate, a
    list's w:lastValue, a box's w14:checked), or None when that cannot be
    told here: a picture, a rich text control whose data holds a whole
    document, list text that is no item, a glyph that is neither box.

    A date is read in the control's format; one Word could not read either
    (names in another language) is kept as text with no stored date, as
    Word keeps it. ``current`` is the data's value now."""
    pr = sdt.find(_SDTPR)
    kind = control_kind(sdt)
    if pr is None or kind == "picture":
        return None
    if kind == "text":
        if current is not None and current.lstrip().startswith(("<?xml", "<pkg:")):
            return None

        def sync_text(el: etree._Element) -> None:
            box = el.find(f"{_SDTPR}/{qn('w:comboBox')}")
            if box is None:
                return
            item = next((i for i in box.findall(qn("w:listItem"))
                         if (i.get(qn("w:displayText")) or i.get(qn("w:value"))) == text), None)
            value = item.get(qn("w:value")) if item is not None else None
            box.set(qn("w:lastValue"), value if value is not None else text)
        return text, sync_text
    if kind == "dropdown":
        found = pr.find(qn("w:dropDownList"))
        items = found.findall(qn("w:listItem")) if found is not None else []
        hits = ([i for i in items if i.get(qn("w:displayText")) == text]
                or [i for i in items if not i.get(qn("w:displayText")) and i.get(qn("w:value")) == text])
        if len(hits) != 1:
            return None
        value = hits[0].get(qn("w:value"))
        value = value if value is not None else text

        def sync_list(el: etree._Element) -> None:
            el.find(f"{_SDTPR}/{qn('w:dropDownList')}").set(qn("w:lastValue"), value)
        return value, sync_list
    if kind == "checkbox":
        box = pr.find(qn("w14:checkbox"))
        if box is None:
            return None
        if text == _glyph(box, True):
            ticked = True
        elif text == _glyph(box, False):
            ticked = False
        else:
            return None

        def sync_box(el: etree._Element) -> None:
            box_el = el.find(f"{_SDTPR}/{qn('w14:checkbox')}")
            checked = box_el.find(qn("w14:checked"))
            if checked is None:
                checked = etree.SubElement(box_el, qn("w14:checked"))
                box_el.insert(0, checked)
            checked.set(qn("w14:val"), "1" if ticked else "0")
        return ("true" if ticked else "false"), sync_box
    date_el = pr.find(qn("w:date"))
    if date_el is None:
        return None
    fmt_el = date_el.find(qn("w:dateFormat"))
    mapped_el = date_el.find(qn("w:storeMappedDataAs"))
    mapped = mapped_el.get(qn("w:val")) if mapped_el is not None else "dateTime"
    day = (parse_date(text, fmt_el.get(qn("w:val")) or "", names=names_are_english(sdt))
           if fmt_el is not None else None)
    if mapped == "text" or day is None:
        data = text
    elif mapped == "date":
        data = day.isoformat()
    else:
        data = day.isoformat() + "T00:00:00"

    def sync_date(el: etree._Element) -> None:
        d = el.find(f"{_SDTPR}/{qn('w:date')}")
        if day is not None:
            d.set(qn("w:fullDate"), day.isoformat() + "T00:00:00Z")
        else:
            d.attrib.pop(qn("w:fullDate"), None)
    return data, sync_date


def bound_controls(root: etree._Element):
    for sdt in root.iter(_SDT):
        if binding(sdt) is not None:
            yield sdt
