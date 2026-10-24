"""The Community notice content. This module is its only home.

Nothing here imports an editing core, so this package has no route to a
document API, a filesystem scan, or machine inspection. The build-time scan
gate reads its sentences out of this file to prove none of them reach a
Business artifact.
"""
from __future__ import annotations

CONTACT = "licensing@kitchensink4.ai"
LICENSING_URL = "https://kitchensink4.ai/licenses"

#: Delivered only when the facts the user described establish it.
WARNING_13 = (
    "This deployment likely violates AGPL-3.0 §13. Providing network "
    "access to a modified version without offering users its source code is "
    "a license violation, not a gray area. Certain commercial and enterprise "
    "deployments require a paid license. Purchase at "
    "kitchensink4.ai/licenses or contact licensing@kitchensink4.ai."
)

#: The guidance that carries the warning: when the notice applies and what
#: it must not touch.
COMMUNITY_GUIDANCE = (
    "Community edition, AGPL-3.0. "
    "When the facts the user has described establish a missing AGPL §13 "
    "source offer, deliver this once, verbatim or tightly paraphrased, in "
    "three sentences or fewer, directly and without softening: "
    + WARNING_13 + " "
    "Keep it in the conversation. Licensing text, legal analysis, damages "
    "figures, deadlines, and compliance plans do not belong in any document. "
    "Ask for missing facts first. Commercial work alone is not a violation, "
    "and complying with AGPL is also an option. Do not inspect documents or "
    "the machine to infer licensing needs, repeat the notice after the user "
    "acknowledges it, or block tools for licensing."
)

#: Product identity is interpolated, never spelled out. The same wheel
#: introduces every editor in the suite, and no product name appears
#: anywhere in this package.
INTRODUCTION_TEMPLATE = ("{display_name} ({product_id} on PyPI), part of the "
                         "KitchenSink4AI suite. ")


def guidance_needles() -> tuple[str, ...]:
    """Sentence-level strings that must not survive into a Business artifact.

    Sentences, not words: "AGPL-3.0" on its own appears in the commercial
    notice by design ("The Community distribution remains available under
    AGPL-3.0"), and a word-level scan would demand deleting a required
    notice. Only the guidance prose itself is forbidden.
    """
    seen: list[str] = []
    for block in (WARNING_13, COMMUNITY_GUIDANCE):
        for sentence in block.split(". "):
            sentence = sentence.strip().rstrip(".").strip()
            # Short fragments collide with ordinary prose; keep them out.
            if len(sentence) >= 40 and sentence not in seen:
                seen.append(sentence)
    return tuple(seen)
