"""A tracked replace on a document open in Word marks only the changed words.

The closed-file route records only the words that change; the live
route used to assign the whole replacement to the whole match, so Word
struck the whole match and typed it again. These tests drive the live
replace loop against a fake Word story that records what Word would mark:
a tracked Range.Text assignment inserts the new text at the range start and
keeps the old text, marked deleted, right after it (the order Word uses).
"""

from __future__ import annotations

import pytest

from word_mcp.com import live_ops


class _Rev:
    def __init__(self, kind: int, start: int, end: int):
        self.Type = kind  # 1 insertion, 2 deletion

        class _R:
            pass

        self.Range = _R()
        self.Range.Start = start
        self.Range.End = end


class _Find:
    def __init__(self, rng):
        self._rng = rng
        self.Text = ""
        self.Forward = True
        self.Wrap = 0
        self.MatchWildcards = False
        self.MatchCase = True

    def ClearFormatting(self):
        pass

    def Execute(self):
        story = self._rng._story
        i = story.text.find(self.Text, self._rng.Start)
        if i < 0:
            return False
        self._rng.SetRange(i, i + len(self.Text))
        return True


class _Range:
    def __init__(self, story, start, end):
        self._story = story
        self.Start = start
        self.End = end

    def SetRange(self, start, end):
        self.Start, self.End = start, end

    @property
    def Duplicate(self):
        return _Range(self._story, self.Start, self.End)

    @property
    def Find(self):
        return _Find(self)

    @property
    def Text(self):
        return self._story.text[self.Start:self.End]

    @Text.setter
    def Text(self, value):
        self._story.assign(self, value)

    @property
    def Revisions(self):
        return self._story.revisions_for(self.Start, self.End)

    @property
    def ParentContentControl(self):
        return None


class MarkingStory(_Range):
    """A Word story with Track Changes on: text keeps deleted characters
    (still findable, as in Word), and every insertion and deletion is
    recorded so the test can read what Word would show marked."""

    def __init__(self, text: str, *, tracked: bool = True):
        self._story = self
        self.text = text
        self.tracked = tracked
        self.marks: list[list] = []  # [kind, start, end], kind "ins" | "del"
        self.assigned: list[tuple[str, str]] = []  # (old text, new text)

    @property
    def Start(self):
        return 0

    @Start.setter
    def Start(self, v):
        pass

    @property
    def End(self):
        return len(self.text)

    @End.setter
    def End(self, v):
        pass

    @property
    def Fields(self):
        return []

    def _shift(self, at: int, by: int) -> None:
        for m in self.marks:
            if m[1] >= at:
                m[1] += by
            if m[2] > at or (m[2] == at and m[1] >= at):
                m[2] += by

    def assign(self, rng, value):
        old = self.text[rng.Start:rng.End]
        self.assigned.append((old, value))
        if not self.tracked:
            self.text = self.text[:rng.Start] + value + self.text[rng.End:]
            rng.End = rng.Start + len(value)
            return
        at = rng.Start
        self.text = self.text[:at] + value + self.text[at:]
        self._shift(at, len(value))
        if value:
            self.marks.append(["ins", at, at + len(value)])
        if old:
            self.marks.append(["del", at + len(value), at + len(value) + len(old)])
        rng.End = at + len(value)

    def revisions_for(self, start, end):
        kinds = {"ins": 1, "del": 2}
        return [_Rev(kinds[k], s, e) for k, s, e in self.marks if s < end and e > start]

    def view(self, keep: str) -> str:
        """The text with every 'ins' (keep='accept': with every 'del')
        revision left out."""
        drop = "del" if keep == "accept" else "ins"
        gone = set()
        for k, s, e in self.marks:
            if k == drop:
                gone.update(range(s, e))
        return "".join(c for i, c in enumerate(self.text) if i not in gone)

    def marked(self) -> list[tuple[str, str]]:
        return sorted(((k, self.text[s:e]) for k, s, e in self.marks),
                      key=lambda kv: self.text.find(kv[1]))


SENTENCE = " The model applies to every case in the sample."


def test_an_append_after_a_sentence_is_one_insertion_and_nothing_struck():
    story = MarkingStory("The sample is small, a limit addressed later. Future work follows.")
    done, skipped, skipped_del = live_ops._replace_literal(
        story, "a limit addressed later.", "a limit addressed later." + SENTENCE,
        tracked=True)
    assert (done, skipped, skipped_del) == (1, 0, 0)
    assert story.marked() == [("ins", SENTENCE)]
    assert story.view("accept") == (
        "The sample is small, a limit addressed later." + SENTENCE + " Future work follows.")
    assert story.view("reject") == "The sample is small, a limit addressed later. Future work follows."


def test_a_one_word_change_inside_a_phrase_marks_that_word_only():
    story = MarkingStory("The results show a clear trend in the data.")
    live_ops._replace_literal(story, "show a clear trend", "show a weak trend", tracked=True)
    assert sorted(story.marked()) == [("del", "clear"), ("ins", "weak")]
    assert story.view("accept") == "The results show a weak trend in the data."
    assert story.view("reject") == "The results show a clear trend in the data."


def test_a_cut_from_the_end_of_a_phrase_is_one_deletion():
    story = MarkingStory("We thank the funders and the editor for comments.")
    live_ops._replace_literal(story, "the funders and the editor", "the funders",
                              tracked=True)
    assert story.marked() == [("del", " and the editor")]
    assert story.view("accept") == "We thank the funders for comments."


def test_every_occurrence_is_narrowed_and_none_is_matched_twice():
    text = ("Cases rose in 2019. Cases fell in 2020. Cases rose in 2019 again.")
    story = MarkingStory(text)
    done, _, _ = live_ops._replace_literal(story, "rose in 2019", "rose sharply in 2019",
                                           tracked=True)
    assert done == 2
    # The same split the closed-file route makes: "rose [sharply ]in 2019".
    assert story.marked() == [("ins", "sharply "), ("ins", "sharply ")]
    assert story.view("accept") == (
        "Cases rose sharply in 2019. Cases fell in 2020. Cases rose sharply in 2019 again.")
    assert story.view("reject") == text


def test_a_replacement_that_contains_its_find_still_stops():
    """The replacement holds the find text after the narrowed insertion; the
    search resumes past the whole original match, so nothing re-matches."""
    story = MarkingStory("roadmap one roadmap two")
    done, _, _ = live_ops._replace_literal(story, "roadmap", "roadmap roadmap",
                                           tracked=True)
    assert done == 2
    assert story.view("accept") == "roadmap roadmap one roadmap roadmap two"
    assert [k for k, _ in story.marked()] == ["ins", "ins"]


def test_a_replacement_equal_to_the_match_changes_nothing():
    story = MarkingStory("Nothing changes here.")
    done, _, _ = live_ops._replace_literal(story, "changes", "changes", tracked=True)
    assert done == 1
    assert story.marks == [] and story.assigned == []


def test_numbers_change_as_whole_numbers():
    story = MarkingStory("A total of 8,427 cases.")
    live_ops._replace_literal(story, "total of 8,427", "total of 8,445", tracked=True)
    assert sorted(story.marked()) == [("del", "8,427"), ("ins", "8,445")]


def test_a_range_that_does_not_read_back_falls_back_to_the_whole_match(monkeypatch):
    """A character Word counts but the text does not show shifts the narrowed
    range: it must not write in the wrong place, so the whole match goes."""
    story = MarkingStory("The value is high today.")
    real = _Range.Text.fget

    def drifting(self):
        if self.End - self.Start == len("high"):
            return "xxxx"
        return real(self)
    monkeypatch.setattr(_Range, "Text", property(drifting, _Range.Text.fset))
    live_ops._replace_literal(story, "is high today", "is low today", tracked=True)
    monkeypatch.undo()
    assert sorted(story.marked()) == [("del", "is high today"), ("ins", "is low today")]
    assert story.view("accept") == "The value is low today."


def test_untracked_replace_is_unchanged():
    story = MarkingStory("The results show a clear trend.", tracked=False)
    live_ops._replace_literal(story, "show a clear trend", "show a weak trend", tracked=False)
    assert story.assigned == [("show a clear trend", "show a weak trend")]
    assert story.text == "The results show a weak trend."


def test_the_marked_words_are_collected_for_the_result():
    story = MarkingStory("See the table above and the figure below.")
    marked: list = []
    live_ops._replace_literal(story, "the table above", "the table below", tracked=True,
                              marked=marked)
    assert marked == [{"deleted": "above", "inserted": "below",
                       "where": 'right after "See the table "'}]


def test_regex_tracked_replace_is_narrowed_too():
    story = MarkingStory("In 2019 the rate was 4%. In 2020 the rate was 5%.")
    marked: list = []
    done, drift = live_ops._replace_regex(story, r"rate was (\d)%", r"rate was \1.0%",
                                          tracked=True, marked=marked)
    assert (done, drift) == (2, 0)
    assert story.view("accept") == "In 2019 the rate was 4.0%. In 2020 the rate was 5.0%."
    assert story.view("reject") == "In 2019 the rate was 4%. In 2020 the rate was 5%."
    assert marked == [
        {"deleted": "4", "inserted": "4.0", "where": 'right after "In 2019 the rate was "'},
        {"deleted": "5", "inserted": "5.0",
         "where": 'right after "...the rate was 4%. In 2020 the rate was "'}]


# ------------------------------------------------------- the search_and_replace body


class _Guard:
    def __init__(self):
        self.calls = []

    def set(self, obj, name, value):
        self.calls.append((name, value))
        setattr(obj, name, value)


class _Doc:
    def __init__(self, story, track_on: bool):
        self.TrackRevisions = track_on
        self._story = story

    @property
    def Revisions(self):
        return []

    class _App:
        UserName = "Office User"

    Application = _App()


class _Session:
    def __init__(self, doc):
        self.doc = doc
        self.guard = _Guard()


@pytest.fixture
def live_session(monkeypatch):
    holder = {}

    def run_live(path, name, body):
        return body(holder["session"])

    def stories(doc, scope):
        return [doc._story]

    monkeypatch.setattr(live_ops, "run_live", run_live)
    monkeypatch.setattr(live_ops, "_stories", stories)

    def make(text: str, track_on: bool):
        story = MarkingStory(text, tracked=True)
        holder["session"] = _Session(_Doc(story, track_on))
        return story
    return make


def test_a_document_tracking_changes_gets_the_narrowed_replace(live_session):
    """track not given, the open document has Track Changes on: Word records
    the edit, and only the changed words are marked."""
    story = live_session("The sample is small, a limit addressed later.", track_on=True)
    out = live_ops.search_and_replace(
        "C:/x.docx", [{"find": "addressed later.", "replace": "addressed later." + SENTENCE}],
        "body", None, None, None)
    assert out["total"] == 1 and out["tracked"] is True
    assert out["track_from_document_setting"] is True
    assert story.marked() == [("ins", SENTENCE)]
    assert out["tracked_changes"] == [{
        "where": 'right after "...is small, a limit addressed later."',
        "deleted": "", "inserted": SENTENCE}]


def test_an_explicit_tracked_replace_reports_the_marked_words(live_session):
    story = live_session("The results show a clear trend.", track_on=False)
    out = live_ops.search_and_replace(
        "C:/x.docx", [{"find": "a clear trend", "replace": "a weak trend"}],
        "body", None, True, None)
    assert out["tracked_changes"] == [{"where": 'right after "The results show a "',
                                       "deleted": "clear", "inserted": "weak"}]
    assert sorted(story.marked()) == [("del", "clear"), ("ins", "weak")]
