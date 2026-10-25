"""The child-process half of the suite's no-Word rule (tests/conftest.py).

A server the harness starts runs in a process of its own, where the
conftest's session guard does not reach. family_harness's launcher calls
install() first, so a server started by a test cannot start or attach to
Microsoft Word unless the run opted in with KS4W_ALLOW_WORD=1. The call
fails with a message naming the switch instead; the test that caused it
should be marked live or hidden_word."""

import os

ALLOW_ENV = "KS4W_ALLOW_WORD"


def _names_word(progid) -> bool:
    return isinstance(progid, str) and progid.strip().lower().startswith("word.")


def install() -> None:
    if os.environ.get(ALLOW_ENV) == "1":
        return
    try:
        import win32com.client as client
    except ImportError:
        return
    targets = [(client, "Dispatch"), (client, "DispatchEx"), (client, "GetActiveObject")]
    gencache = getattr(client, "gencache", None)
    if gencache is not None:
        targets.append((gencache, "EnsureDispatch"))
    for owner, name in targets:
        real = getattr(owner, name, None)
        if real is None:
            continue

        def guarded(progid, *args, _real=real, _name=name, **kwargs):
            if _names_word(progid):
                raise RuntimeError(f"test guard: this server may not start or attach to Microsoft "
                                   f"Word ({_name}) unless the run sets {ALLOW_ENV}=1; mark the test "
                                   "live or hidden_word")
            return _real(progid, *args, **kwargs)

        setattr(owner, name, guarded)
