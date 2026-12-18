import pytest

from hebrew_docx import bidi_segments, has_latin, has_rtl


def test_pure_hebrew_is_one_rtl_run():
    assert bidi_segments("שלום עולם.") == [(True, "שלום עולם.")]


def test_brackets_and_full_stop_stay_with_hebrew():
    # python-docx would write this as one run without w:rtl: the brackets
    # flip and the full stop jumps to the wrong end.
    assert bidi_segments("ראו (סעיף 12) לעיל.") == [(True, "ראו (סעיף 12) לעיל.")]


def test_english_phrase_gets_its_own_ltr_run():
    assert bidi_segments("לפי the Supreme Court בפסק") == [
        (True, "לפי "), (False, "the Supreme Court"), (True, " בפסק")]


def test_number_after_latin_goes_ltr_rule_w7():
    # digits take the direction of the preceding strong letter; the bracket
    # pair goes with them (rule N0), the closing full stop with the Hebrew
    assert bidi_segments("פרק 3 of the Act (2020).") == [
        (True, "פרק 3 "), (False, "of the Act (2020)"), (True, ".")]


def test_bracket_pair_rule_n0():
    # without N0 the closing bracket would fall into the Hebrew run and show
    # mirrored on the wrong side: "(Section 4(a"
    assert bidi_segments("ראו Section 4(a) כאן") == [
        (True, "ראו "), (False, "Section 4(a)"), (True, " כאן")]
    # Hebrew inside the pair: in a right-to-left paragraph the brackets go
    # with the Hebrew; in a left-to-right one they take the paragraph's
    # direction, as UAX #9 N0 says
    assert bidi_segments("the rule (כלל) here") == [
        (False, "the rule"), (True, " (כלל) "), (False, "here")]
    assert bidi_segments("the rule (כלל) here", base="L") == [
        (False, "the rule ("), (True, "כלל"), (False, ") here")]
    # unmatched brackets are plain neutrals
    assert bidi_segments("abc) אבג") == [(False, "abc"), (True, ") אבג")]


def test_number_after_hebrew_stays_rtl():
    assert bidi_segments("עמוד 15 מתוך 20") == [(True, "עמוד 15 מתוך 20")]


def test_neutrals_between_opposite_directions_take_the_base():
    assert bidi_segments("abc - אבג") == [(False, "abc"), (True, " - אבג")]
    assert bidi_segments("abc - אבג", base="L") == [(False, "abc - "), (True, "אבג")]


def test_arabic_is_rtl():
    assert bidi_segments("مرحبا world") == [(True, "مرحبا "), (False, "world")]


def test_empty_and_neutral_only():
    assert bidi_segments("") == []
    assert bidi_segments("(1)") == [(True, "(1)")]
    assert bidi_segments("(1)", base="L") == [(False, "(1)")]


@pytest.mark.parametrize("text", [
    "שלום world 123 (abc) [ד] {e} - !?",
    "a",
    "א",
    "2020",
    "קוד ISO-639 he, ar ו-fa.",
    "מספרים: 1,234.56 ו-7/8",
])
def test_segments_join_back_to_the_text(text):
    segs = bidi_segments(text)
    assert "".join(chunk for _, chunk in segs) == text
    # adjacent segments always alternate direction
    assert all(a[0] != b[0] for a, b in zip(segs, segs[1:]))


def test_bad_base_is_refused():
    with pytest.raises(ValueError):
        bidi_segments("x", base="X")


def test_detectors():
    assert has_rtl("abc ש") and not has_rtl("abc 12")
    assert has_latin("ab שלום") and not has_latin("a שלום")
