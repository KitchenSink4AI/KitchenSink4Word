"""Word-level differences between two pieces of text.

A tracked replace records only the words that change, and structured_diff
reports changed words rather than character fragments. Both read text
through the one tokenizer below, so the two describe the same edit the same
way: "predicts" -> "forecasts" is one changed word, never the fragments
"p" -> "fo", "di" and "as", and "8427" -> "8445" is never "27" -> "45".

A token is a word (letters and digits, with apostrophes inside it, as in
"don't"), a number written with separators ("8,427", "3.14"), one Chinese
or Japanese character (those scripts do not separate words with spaces),
a run of whitespace, or any other single character (punctuation).
Joining the tokens of a text always gives the text back.
"""

from __future__ import annotations

import difflib
import re

#: Chinese and Japanese characters: one token each.
_CJK = "\u3040-\u30ff\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff"
_WORD = rf"[^\W{_CJK}]+"
_TOKEN = re.compile(
    rf"\d+(?:[.,]\d+)+"              # 8,427 / 3.14
    rf"|[{_CJK}]"                   # one CJK character
    rf"|{_WORD}(?:['\u2019]{_WORD})*"  # a word, apostrophes inside it allowed
    r"|\s+"                         # whitespace
    r"|.",                          # anything else, one character at a time
    re.S,
)


def tokens(text: str) -> list[str]:
    """The tokens of text, in order; "".join(tokens(t)) == t."""
    return _TOKEN.findall(text or "")


def common_affixes(old: str, new: str) -> tuple[int, int]:
    """(prefix, suffix): how many leading and trailing CHARACTERS old and
    new share, counted in whole tokens and never overlapping, so that
    old[prefix:len(old) - suffix] and new[prefix:len(new) - suffix] are the
    words that actually change."""
    a, b = tokens(old), tokens(new)
    n = 0
    while n < len(a) and n < len(b) and a[n] == b[n]:
        n += 1
    m = 0
    while m < len(a) - n and m < len(b) - n and a[-1 - m] == b[-1 - m]:
        m += 1
    prefix = sum(len(t) for t in a[:n])
    suffix = sum(len(t) for t in a[len(a) - m:]) if m else 0
    return prefix, suffix


def changed_middle(old: str, new: str) -> tuple[int, str, str]:
    """(offset, old_words, new_words): the one stretch that changes,
    found by trimming the shared words at both ends. offset is where it
    starts in old (and in new). Empty old_words is a pure insertion,
    empty new_words a pure deletion; both empty means no change."""
    prefix, suffix = common_affixes(old, new)
    return prefix, old[prefix:len(old) - suffix], new[prefix:len(new) - suffix]


def word_opcodes(old: str, new: str) -> list[tuple[str, int, int, int, int]]:
    """difflib-style opcodes (tag, i1, i2, j1, j2) over CHARACTER offsets,
    computed on tokens. Changes separated only by whitespace merge into one
    ("read through" -> "coded as" rather than two changes split at the
    space), so each change reads as written."""
    a, b = tokens(old), tokens(new)
    ops = [list(o) for o in
           difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes()]

    def blank_gap(k: int) -> bool:
        return (ops[k][0] == "equal"
                and all(t.isspace() for t in a[ops[k][1]:ops[k][2]]))

    merged: list[list] = []
    k = 0
    while k < len(ops):
        cur = ops[k]
        k += 1
        if cur[0] == "equal":
            merged.append(cur)
            continue
        cur = cur[:]
        while k < len(ops):
            if ops[k][0] != "equal":
                cur[2], cur[4] = ops[k][2], ops[k][4]
                k += 1
            elif k + 1 < len(ops) and blank_gap(k) and ops[k + 1][0] != "equal":
                cur[2], cur[4] = ops[k + 1][2], ops[k + 1][4]
                k += 2
            else:
                break
        merged.append(cur)
    # Token indices -> character offsets.
    a_at = [0]
    for t in a:
        a_at.append(a_at[-1] + len(t))
    b_at = [0]
    for t in b:
        b_at.append(b_at[-1] + len(t))
    out = []
    for tag, i1, i2, j1, j2 in merged:
        if tag != "equal":
            if i1 == i2:
                tag = "insert"
            elif j1 == j2:
                tag = "delete"
            else:
                tag = "replace"
        out.append((tag, a_at[i1], a_at[i2], b_at[j1], b_at[j2]))
    return out
