"""Split mixed right-to-left / left-to-right text into direction runs.

Word decides how digits, spaces and punctuation are ordered from the run they
sit in: a run carries ``w:rtl`` (complex script, right-to-left) or not. Text
written as one run per paragraph (what python-docx does) therefore comes out
with brackets mirrored, numbers jumping sides and full stops at the wrong end.

:func:`bidi_segments` reproduces the parts of the Unicode Bidirectional
Algorithm (UAX #9) that matter here, so every run can be given the direction
the reader expects:

* strong classes: Hebrew / Arabic / Syriac letters are R, Latin, Greek and
  Cyrillic letters are L;
* rule W7: a digit run takes L when the nearest preceding strong letter is L
  (or it touches a Latin letter), else R;
* rule N0: a bracket pair goes with the letters inside it (``Section 4(a)``
  keeps both brackets in the Latin run, ``(סעיף 12)`` in the Hebrew one);
* rules N1/N2: a stretch of neutrals (spaces, punctuation, brackets) takes the
  direction of its neighbours when both agree, otherwise the paragraph base.
"""
from __future__ import annotations

import re

#: Hebrew, Arabic, Syriac, Arabic Supplement and the presentation forms
RTL_CHARS = re.compile("[\u0590-\u05FF\uFB1D-\uFB4F\u0600-\u06FF\u0700-\u074F"
                       "\u0750-\u077F\uFB50-\uFDFF\uFE70-\uFEFF]")
LTR_CHARS = re.compile("[A-Za-z\u00C0-\u024F\u0370-\u03FF\u0400-\u04FF]")
DIGITS = re.compile("[0-9\u0660-\u0669\u06F0-\u06F9]")
_LATIN_WORD = re.compile(r"[A-Za-z]{2,}")


def has_rtl(text: str) -> bool:
    """True if ``text`` holds at least one right-to-left letter."""
    return bool(RTL_CHARS.search(text or ""))


def has_latin(text: str) -> bool:
    """True if ``text`` holds a Latin word (two letters or more)."""
    return bool(_LATIN_WORD.search(text or ""))


def _classes(text: str) -> list[str]:
    out = []
    for ch in text:
        if RTL_CHARS.match(ch):
            out.append("R")
        elif LTR_CHARS.match(ch):
            out.append("L")
        elif DIGITS.match(ch):
            out.append("D")
        else:
            out.append("N")
    return out


def _resolve_digits(cls: list[str], base: str) -> None:
    n = len(cls)
    i = 0
    while i < n:
        if cls[i] != "D":
            i += 1
            continue
        j = i
        while j < n and cls[j] == "D":
            j += 1
        prev_strong = next((cls[k] for k in range(i - 1, -1, -1) if cls[k] in ("R", "L")), base)
        touches_latin = (i > 0 and cls[i - 1] == "L") or (j < n and cls[j] == "L")
        cls[i:j] = ["L" if (prev_strong == "L" or touches_latin) else "R"] * (j - i)
        i = j


_BRACKETS = {"(": ")", "[": "]", "{": "}"}
_CLOSERS = {v: k for k, v in _BRACKETS.items()}


def _bracket_pairs(text: str) -> list[tuple[int, int]]:
    """Matched bracket pairs (UAX #9, BD16), sorted by opening position."""
    stack: list[tuple[str, int]] = []
    pairs = []
    for i, ch in enumerate(text):
        if ch in _BRACKETS:
            if len(stack) == 63:
                break
            stack.append((ch, i))
        elif ch in _CLOSERS:
            for depth in range(len(stack) - 1, -1, -1):
                if stack[depth][0] == _CLOSERS[ch]:
                    pairs.append((stack[depth][1], i))
                    del stack[depth:]
                    break
    return sorted(pairs)


def _resolve_brackets(text: str, cls: list[str], base: str) -> None:
    """Rule N0: a bracket pair takes the base direction if a strong letter of
    that direction is inside it; else, if only opposite-direction letters are
    inside and the text before the opening bracket is also opposite, it takes
    the opposite direction. So ``Section 4(a)`` keeps both brackets with the
    Latin text, and ``(סעיף 12)`` keeps them with the Hebrew."""
    opposite = "L" if base == "R" else "R"
    for start, end in _bracket_pairs(text):
        inside = set(cls[start + 1:end]) & {"L", "R"}
        if base in inside:
            direction = base
        elif opposite in inside:
            before = next((cls[k] for k in range(start - 1, -1, -1) if cls[k] in ("L", "R")), base)
            direction = opposite if before == opposite else base
        else:
            continue
        cls[start] = cls[end] = direction


def _resolve_neutrals(cls: list[str], base: str) -> None:
    n = len(cls)
    i = 0
    while i < n:
        if cls[i] != "N":
            i += 1
            continue
        j = i
        while j < n and cls[j] == "N":
            j += 1
        before = cls[i - 1] if i > 0 else None
        after = cls[j] if j < n else None
        cls[i:j] = [before if (before is not None and before == after) else base] * (j - i)
        i = j


def bidi_segments(text: str, base: str = "R") -> list[tuple[bool, str]]:
    """Split ``text`` into ``(is_rtl, chunk)`` pairs, in logical order.

    ``base`` is the paragraph direction, ``"R"`` (default) or ``"L"``; it
    decides neutrals that sit between opposite directions and at the edges.

    >>> bidi_segments("פרק 3 of the Act (2020).")
    [(True, 'פרק 3 '), (False, 'of the Act (2020)'), (True, '.')]

    Joining the chunks always gives back ``text`` unchanged.
    """
    if base not in ("R", "L"):
        raise ValueError("base must be 'R' or 'L', not %r" % (base,))
    if not text:
        return []
    cls = _classes(text)
    _resolve_digits(cls, base)
    _resolve_brackets(text, cls, base)
    _resolve_neutrals(cls, base)
    segments = []
    start = 0
    for i in range(1, len(cls) + 1):
        if i == len(cls) or cls[i] != cls[start]:
            segments.append((cls[start] == "R", text[start:i]))
            start = i
    return segments
