"""Child for test_a_merge_where_permissions_cannot_change.py. Runs ON A PRIVATE DESKTOP only.

Makes a folder where users may write but not change permissions (OWNER RIGHTS: Modify), merges
two documents into it with com_multi_document's route, then makes one more Word call.
  permissions_folder_child.py TREE WORK OUT.json"""
import json, os, subprocess, sys, threading, time
TREE, WORK, OUT = sys.argv[1:4]
sys.path[:0] = [os.path.join(TREE, "tests", "unit"), os.path.join(TREE, "tests"), os.path.join(TREE, "src")]
import importlib.util
_s = importlib.util.spec_from_file_location("_c", os.path.join(TREE, "tests", "conftest.py"))
_m = importlib.util.module_from_spec(_s); _s.loader.exec_module(_m)
import hidden_word as hw
from word_mcp import server as srv
from word_mcp.com import bridge

res = {}
orf = os.path.join(WORK, "share")
os.makedirs(orf, exist_ok=True)
user = os.environ["USERNAME"]
subprocess.run(["icacls", orf, "/inheritance:r", "/grant:r", f"{user}:(OI)(CI)(M)", "/grant:r", "*S-1-3-4:(OI)(CI)(M)",
                "/grant:r", "*S-1-5-18:(OI)(CI)(F)"], capture_output=True, stdin=subprocess.DEVNULL, creationflags=0x08000000)
a, b, out = (os.path.join(orf, n) for n in ("A.docx", "B.docx", "Merged.docx"))
for p, t in ((a, "Alpha"), (b, "Bravo")):
    srv.create_document(p, title=t)
    srv.insert_paragraphs(p, [{"text": f"{t} {i}"} for i in range(3)])
started = {}
real_token = bridge._acquisition_token


def rec(bf, af):
    c = real_token(bf, af)
    for pid in (c or {}):
        started[pid] = bridge._creation_time(pid)
    return c


bridge._acquisition_token = rec
try:
    with hw.guard(WORK):
        t0 = time.time()
        try:
            r = bridge.merge_documents([a, b], out, timeout=20)
            res["merge"] = {"ok": True, "output_exists": os.path.exists(out)}
        except Exception as exc:
            res["merge"] = {"ok": False, "error": f"{type(exc).__name__}: {str(exc)[:300]}"}
        res["merge_secs"] = round(time.time() - t0, 1)
        t1 = time.time()
        try:
            v = bridge.validate_opens_clean(a, timeout=15)
            res["next_com_call"] = {"ok": True, "opens_clean": v.get("opens_clean")}
        except Exception as exc:
            res["next_com_call"] = {"ok": False, "error": f"{type(exc).__name__}: {str(exc)[:200]}"}
        res["next_secs"] = round(time.time() - t1, 1)
        res["merge_worker_still_running"] = any(t.name.startswith("ks4w-com_multi_document") and t.is_alive()
                                                for t in threading.enumerate())
except Exception:
    import traceback
    res["error"] = traceback.format_exc()
finally:
    subprocess.run(["icacls", orf, "/grant", f"{user}:(OI)(CI)(F)"], capture_output=True, stdin=subprocess.DEVNULL,
                   creationflags=0x08000000)
    alive = {p: c for p, c in started.items() if c is not None and bridge._creation_time(p) == c}
    if alive:
        res["ended_my_words"] = bridge._end_owned_word_at_exit(alive)
    with open(OUT, "w", encoding="utf8") as f:
        json.dump(res, f, indent=1, default=str)
    os._exit(0)   # the merge's worker may still be spinning in mkdtemp; this child ends it
