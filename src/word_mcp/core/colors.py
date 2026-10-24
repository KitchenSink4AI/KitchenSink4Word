"""One rule for colour arguments.

Every op that takes a colour accepts the same spellings: six hex digits
with or without a leading "#" ("C0C0C0", "#c0c0c0") and a short list of
plain colour names. Each sink then gets the form it needs: WordprocessingML
attributes (w:color, w:fill) take the bare hex; VML (the watermark shape)
takes "#RRGGBB". VML read a bare "C0C0C0" as an unknown colour name and Word
painted the watermark white, invisible on every page, while the call
answered ok.
"""

from __future__ import annotations

import re

from .errors import WordMcpError

_HEX = re.compile(r"#?([0-9A-Fa-f]{6})")

#: Plain names, the CSS basic set plus grey spellings.
NAMED = {
    "black": "000000", "white": "FFFFFF", "red": "FF0000", "green": "008000",
    "blue": "0000FF", "yellow": "FFFF00", "silver": "C0C0C0", "gray": "808080",
    "grey": "808080", "lightgray": "D3D3D3", "lightgrey": "D3D3D3",
    "darkgray": "A9A9A9", "darkgrey": "A9A9A9", "maroon": "800000",
    "olive": "808000", "lime": "00FF00", "aqua": "00FFFF", "teal": "008080",
    "navy": "000080", "fuchsia": "FF00FF", "purple": "800080", "orange": "FFA500",
}


def hex6(value, *, what: str = "color", allow_auto: bool = False) -> str:
    """The colour as six upper-case hex digits (or "auto" when allowed)."""
    if isinstance(value, str):
        v = value.strip()
        if allow_auto and v.lower() == "auto":
            return "auto"
        m = _HEX.fullmatch(v)
        if m:
            return m.group(1).upper()
        named = NAMED.get(v.lower().replace(" ", "").replace("_", ""))
        if named:
            return named
    raise WordMcpError(
        f"{what} takes a hex colour like '1F4E79' or '#1F4E79'"
        + (" or 'auto'" if allow_auto else "")
        + f" (or a plain name such as silver or navy); got {value!r}"
    )


def vml(value, *, what: str = "color") -> str:
    """The colour as VML writes it: "#RRGGBB"."""
    return "#" + hex6(value, what=what)
