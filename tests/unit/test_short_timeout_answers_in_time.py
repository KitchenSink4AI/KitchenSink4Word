"""A hidden-Word call with a short timeout used to answer long after it.

_run_bounded waits the bound and then a grace wait, so that work finishing in
the grace window is returned as a success and never reported as a false
timeout. For a timeout of 20 s or less the grace used to be a
full 10 s on top of it, so the shortest allowed timeout, 5 s, answered at
15 s: three times the bound it was given.

The rule now: the grace is never longer than the timeout, so the total wait
is at most timeout + min(10 s, timeout). A 5 s call answers by 10 s. Above 20
s the two waits still add up to the timeout itself, as before.

When the answer is a refusal, it also says truthfully whether the output was
saved: nothing yet and still possible, a save already under way, or no save
possible any more.
"""

from __future__ import annotations

import threading
import time

import pytest

from word_mcp.com import bridge, dialogs
from word_mcp.core import deadline as _deadline
from word_mcp.core.errors import WordBlocked


class _Waits:
    """_run_bounded's completion event, with its waits recorded and not slept.

    The first wait returns once fn has provably started (so the caller takes
    the grace path, not the abandon-the-queue path); `at_grace` runs at the
    second wait. Nothing here depends on how fast the machine is."""

    def __init__(self, started: threading.Event, at_grace=None):
        self._inner = threading.Event()
        self._started = started
        self._at_grace = at_grace
        self.waits: list[float] = []

    def set(self):
        self._inner.set()

    def is_set(self):
        return self._inner.is_set()

    def wait(self, timeout=None):
        self.waits.append(timeout)
        if len(self.waits) == 1:
            assert self._started.wait(30), "fn never started"
        elif len(self.waits) == 2 and self._at_grace is not None:
            self._at_grace(self)
        return self._inner.is_set()

    def finish(self, release: threading.Event):
        release.set()
        assert self._inner.wait(30), "the worker never signalled"


def _join(name: str) -> None:
    for t in threading.enumerate():
        if t.name == f"ks4w-{name}":
            t.join(30)


@pytest.fixture(autouse=True)
def no_dialogs(monkeypatch):
    monkeypatch.setattr(dialogs, "pending_dialogs", lambda pids=None: [])


def _stuck_run(monkeypatch, timeout, *, body=None, at_grace_finishes=False, cancel=None):
    """_run_bounded on an operation that never answers (unless asked to finish
    in the grace window). Returns (waits, outcome) where outcome is the value
    or the WordBlocked raised."""
    release, started = threading.Event(), threading.Event()
    staged = _Waits(started, at_grace=(lambda s: s.finish(release)) if at_grace_finishes else None)
    monkeypatch.setattr(bridge, "_COMPLETION_EVENT_FACTORY", lambda: staged)
    if cancel is not None:
        monkeypatch.setattr(bridge, "_cancel_hung_call", cancel)

    def stuck():
        started.set()
        if body:
            body()
        release.wait(30)
        return {"done": True}

    try:
        try:
            outcome = bridge._run_bounded("m-d", timeout, stuck)
        except WordBlocked as exc:
            outcome = exc
    finally:
        release.set()
        _join("m-d")
    return staged.waits, outcome


# --------------------------------------------------------------- the bound

def test_the_5_second_call_answers_by_10_seconds_not_15(monkeypatch):
    """With a flat 10 s grace the waits were [5, 10]."""
    waits, outcome = _stuck_run(monkeypatch, 5)
    assert isinstance(outcome, WordBlocked), outcome
    assert waits == [5, 5], waits
    assert sum(waits) <= 10


@pytest.mark.parametrize("timeout", [5, 6, 7.5, 9, 10, 15, 20, 21, 30, 90, 300])
def test_the_grace_is_never_longer_than_the_timeout_and_the_total_is_capped(
        monkeypatch, timeout):
    waits, outcome = _stuck_run(monkeypatch, timeout)
    assert isinstance(outcome, WordBlocked), outcome
    first, grace = waits
    assert grace <= timeout, waits
    assert grace <= bridge.TIMEOUT_GRACE_SECONDS, waits
    assert first + grace <= timeout + min(bridge.TIMEOUT_GRACE_SECONDS, timeout), waits
    if timeout > 2 * bridge.TIMEOUT_GRACE_SECONDS:
        assert first + grace == timeout, waits  # the caller hears back within what it asked for


def test_work_that_finishes_in_the_grace_window_is_still_a_success_at_5_seconds(monkeypatch):
    """The deadline cancels nothing, so a worker that finishes
    while the refusal is being considered has succeeded."""
    waits, outcome = _stuck_run(monkeypatch, 5, at_grace_finishes=True)
    assert outcome == {"done": True}, outcome
    assert waits == [5, 5], waits


def test_a_real_5_second_call_answers_inside_ten_seconds(monkeypatch):
    """The same, in real time (a compare with timeout=5 answered at 15.3 s)."""
    release = threading.Event()

    def stuck():
        release.wait(30)

    t0 = time.monotonic()
    try:
        with pytest.raises(WordBlocked) as exc:
            bridge._run_bounded("m-d-real", 5, stuck)
        took = time.monotonic() - t0
    finally:
        release.set()
        _join("m-d-real")
    assert 9.5 <= took < 12.5, took
    assert "did not answer within 5 s" in str(exc.value)


# ---------------------------------------------- what the answer says was saved

def test_an_uncancelled_call_says_nothing_was_saved_so_far_but_it_may_still_be(monkeypatch):
    waits, outcome = _stuck_run(monkeypatch, 5)
    msg = str(outcome)
    assert "Nothing had been saved" in msg and "may still finish and save its output" in msg, msg
    assert "was NOT cancelled" in msg and "Do not retry yet" in msg, msg
    assert outcome.details == {"cancelled": False, "saved": False, "may_still_save": True}, outcome.details


def test_a_call_that_had_begun_saving_says_the_save_started(monkeypatch):
    """Word hung inside its own Save: the file may exist, and "nothing was
    saved" would be false."""
    waits, outcome = _stuck_run(monkeypatch, 5, body=lambda: _deadline.commit_or_raise("the save"))
    msg = str(outcome)
    assert "save had already started" in msg and "may exist" in msg, msg
    assert "Nothing had been saved" not in msg and "nothing was saved" not in msg.lower(), msg
    assert outcome.details == {"cancelled": False, "saved": None, "may_still_save": True}, outcome.details


def test_a_call_stopped_from_saving_says_nothing_will_be_saved(monkeypatch):
    """The deadline was cancelled (a save can no longer start) but the hidden
    Word could not be ended: the operation may run on, and it cannot save."""
    def cancel_without_ending(name, tid, call_deadline, done):
        assert call_deadline.cancel() is True
        return []

    waits, outcome = _stuck_run(monkeypatch, 5, cancel=cancel_without_ending)
    msg = str(outcome)
    assert "Nothing was saved" in msg and "can no longer save" in msg, msg
    assert "may still finish and save" not in msg, msg
    assert outcome.details == {"cancelled": False, "saved": False, "may_still_save": False}, outcome.details
