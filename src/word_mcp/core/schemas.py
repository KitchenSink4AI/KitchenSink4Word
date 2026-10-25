"""core/schemas.py: shared JSON Schema for parameters several tools take.

THE DEFECT THIS CLOSES. ``live`` is declared fourteen times as a bare
``live: str = "auto"``. FastMCP derives the advertised schema from the bare
annotation, so every one of those parameters reaches the client as
``{"type": "string", "default": "auto"}``: a string, with no vocabulary and
no sentence saying what it selects. The only place the three legal values
are written down is the ValueError in server._route_live, which a caller
reads after a failed call. A field test spent two calls on it
(``live="false"`` then ``live="file"``, both refused with
``BAD_PARAMS: live must be auto|force|off``) before the refusal taught what
the schema should have.

THE APPROACH, PORTED FROM KitchenSink4XL. Validation behavior does not
change. ``WithJsonSchema`` replaces the ADVERTISED schema while pydantic
keeps coercing the underlying Python type, so ``live`` still arrives as the
plain str ``_route_live`` has always taken and ``_route_live`` keeps
raising its own refusal for a value outside the set. An enum is worth its
tokens here because the set is closed, three items long, and impossible to
guess.

WHAT IS DELIBERATELY NOT HERE: ``location``. Eighteen tools take one, and
the selector vocabulary was measured in the sibling repo at about 270
tokens on each parameter that carries it, roughly 9.5k tokens billed to
every session to describe keys most sessions never use
(the Excel editor's core/schemas.py LOCATION_SCHEMA does the same). The doctrine
is pay on error, not on load, so the vocabulary lives in the server
instructions, each tool's own description, core/locate.py's module
docstring, and above all core/locate.py's refusals, which name every
selector, every position and every candidate they found at the moment a
caller gets one wrong. A validator could never say that much. This repo
keeps the same rule, and ``location`` stays annotated ``dict | None``.

Schemas are DEREFERENCED (FastMCP's default), not written with ``$ref``:
the clients this kind of typing exists for have the weakest schema parsers,
and Gemini's function-calling subset does not resolve ``$ref`` at all, so a
shared definition would reintroduce the same class of skip in a new form.
The schema below is therefore repeated inline on each parameter that takes
one, which is why its text is kept to one line.
"""

from __future__ import annotations

from typing import Annotated, Any

from pydantic import BeforeValidator, Field
from pydantic.json_schema import WithJsonSchema

from .authorship import ASSISTANT_LABEL, HOW_TO_SIGN

# ------------------------------------------------------------------- live

#: The dual-mode route selector every tool with a live path takes. The
#: values are the ones server._route_live enforces; keep the two in step.
#:
#: FORTY-FOUR CHARACTERS, and that is the budget, not a style choice. This
#: is billed on fourteen parameters, twelve of them on the lite surface,
#: so every character here costs about twelve times what it looks like.
#: The enum alone takes lite from 9,909 to about 10,011 tokens against the
#: 10,200 ceiling test_pack_bills_cost_aware holds; what is left buys
#: roughly one short clause. The enum is the part that closes the defect
#: (a caller can no longer invent a value), so the sentence only has to
#: say which way each value routes. What each route MEANS in full is in
#: the server instructions, which a client receives once at handshake
#: instead of once per parameter: the same pay-on-load arithmetic that
#: keeps the location grammar out of the schema.
LIVE_SCHEMA: dict[str, Any] = {
    "type": "string",
    "enum": ["auto", "force", "off"],
    "description": "auto: file or live; force: live; off: refuse",
}

Live = Annotated[str, WithJsonSchema(LIVE_SCHEMA)]

# ----------------------------------------------------------------- points


def points_arg(value: Any) -> Any:
    """Read a typed points argument before the schema's own check: text
    such as "72pt" is read as points, and true or false refuses instead of
    being taken as 1 or 0. A number, None or anything else passes through
    to the schema's own check. The advertised schema stays "number"."""
    if isinstance(value, (bool, str)):
        from .errors import WordMcpError
        from ..ops.text import _shown, as_points

        try:
            return as_points("value", value)
        except WordMcpError:
            # Pydantic names the field; this says what it needs.
            raise ValueError("must be a number of points (for example 12 or 11.5), "
                             f"got {_shown(value)}") from None
    return value


#: A typed argument that is a number of points.
Points = Annotated[float, BeforeValidator(points_arg)]

# ----------------------------------------------------------------- author

#: The `author` of an op that signs a tracked change or a comment. Its
#: description is what word_help shows for the argument, so the one sentence
#: about how to sign sits where an op's arguments are looked up, and costs
#: nothing in the tool list (the per-op schemas are not part of it).
Author = Annotated[str | None, Field(description=HOW_TO_SIGN)]

#: compare's and combine's `author` names the label on the changes they sign.
CompareAuthor = Annotated[str | None, Field(description=(
    "The label on the changes compare makes, and on the differences combine finds that "
    "no reviewer had tracked. Leave it out to use the user's own name, the same one "
    "every other edit signs with. "
    f'Pass author="assistant" to label them "{ASSISTANT_LABEL}". '
    "Revisions that already carry an author keep it."))]

#: The `author` of an op that only FINDS what people signed (get_comments,
#: get_tracked_changes, resolve_revisions): a filter, not a signature.
AuthorFilter = Annotated[str | None, Field(description=(
    'Only what this name signed. author="assistant" finds what was signed '
    f'"{ASSISTANT_LABEL}" (and "assistant" itself, as earlier versions wrote it).'))]

#: set_document_properties' `author` is the document's Author property, not a
#: signature: it is written as given, except an email address.
PropertyAuthor = Annotated[str | None, Field(description=(
    "The document's Author property, written as given. An email address is never "
    "written: the user's own name is set instead and the answer says so (author_note)."))]

#: What set_content_control and set_form_fields write. A control bound to the
#: document's Author shows that property, so the rule of PropertyAuthor holds
#: there too.
_AUTHOR_CONTROL = ("In a control bound to the document's Author an email address is never written: "
                   "the user's own name is set instead and the answer says so (author_note).")
ControlValue = Annotated[str | bool, Field(description=(
    "Text for a text, rich-text, combo or date control, true or false for a check box, one of a "
    "drop-down's options. " + _AUTHOR_CONTROL))]
FormValues = Annotated[dict, Field(description="{field name, tag or alias: value}. " + _AUTHOR_CONTROL)]

__all__ = ["LIVE_SCHEMA", "Live", "Points", "points_arg", "Author", "AuthorFilter",
           "CompareAuthor", "PropertyAuthor", "ControlValue", "FormValues"]
