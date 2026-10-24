"""Child for test_another_servers_hidden_word_is_never_edited.py. Runs ON A PRIVATE DESKTOP only.

Server A (a real stdio server) runs a Word route that opens document X read-only in its hidden
Word (com_validate_opens_clean or com_export_pdf), slowed by the suite's own _open seam.
Meanwhile server B (in-process, under hidden_word.guard(WORK): GetActiveObject and the ROT
confined to WORK) edits X with live='auto'. Writes B's answer and whether the edit is in X.
  hidden_copy_child.py TREE WORK OUT.json OP(validate|export)"""
import json, os, queue, subprocess, sys, threading, time, zipfile
TREE, WORK, OUT, OP = sys.argv[1:5]
sys.path[:0] = [os.path.join(TREE, "tests", "unit"), os.path.join(TREE, "tests"), os.path.join(TREE, "src")]
import importlib.util
_s = importlib.util.spec_from_file_location("_c", os.path.join(TREE, "tests", "conftest.py"))
_m = importlib.util.module_from_spec(_s); _s.loader.exec_module(_m)
import family_harness as fh
import hidden_word as hw
from word_mcp import server as srv

MARK = "EDIT-BY-SERVER-B"
res = {"op": OP}
os.makedirs(WORK, exist_ok=True)
x = os.path.join(WORK, "X.docx")
srv.create_document(x, title="X")
srv.insert_paragraphs(x, [{"text": f"para {i}"} for i in range(4)])
flag = os.path.join(WORK, "opened.flag")
prelude = os.path.join(WORK, "seam.py")
with open(prelude, "w", encoding="utf8") as f:
    f.write("import time\nfrom word_mcp.com import bridge as _b\n_o = _b._open\n"
            "def _slow(*a, **k):\n    d = _o(*a, **k)\n"
            f"    open({flag!r}, 'w').write('x')\n    time.sleep(25)\n    return d\n_b._open = _slow\n")
launch = fh.LAUNCH.replace("from ks4word_community_launch import main",
                           f"exec(open({prelude!r}, encoding='utf-8').read()); from ks4word_community_launch import main")
cmd = fh.launch_cmd()
cmd[-1] = launch.format(paths=[*fh.PKG_SRC, os.path.join(TREE, "tests", "unit")])
proc = None
try:
    with open(os.path.join(WORK, "a_stderr.txt"), "wb") as errf:
        proc = subprocess.Popen(cmd, stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=errf,
                                creationflags=0x08000000, env=fh._env({"KS4W_TEST_ROT_ROOT": WORK}))
        lines = queue.Queue()
        threading.Thread(target=lambda: [lines.put(z) for z in iter(proc.stdout.readline, b"")], daemon=True).start()

        def send(mm):
            proc.stdin.write((json.dumps(mm) + "\n").encode()); proc.stdin.flush()
        send({"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {
            "protocolVersion": "2025-06-18", "capabilities": {}, "clientInfo": {"name": "A", "version": "0"}}})
        lines.get(timeout=120)
        send({"jsonrpc": "2.0", "method": "notifications/initialized"})
        if OP == "validate":
            name, args = "com_validate_opens_clean", {"file_path": x, "timeout": 120}
        else:
            name, args = "com_export_pdf", {"file_path": x, "pdf_path": os.path.join(WORK, "X.pdf")}
        send({"jsonrpc": "2.0", "id": 2, "method": "tools/call",
              "params": {"name": "word_app", "arguments": {"op": name, "args": args}}})
        end = time.time() + 90
        while time.time() < end and not os.path.exists(flag):
            time.sleep(0.2)
        res["a_opened"] = os.path.exists(flag)
        h = fh.start()
        with hw.guard(WORK):
            p, err, _ = h.call("word_edit", {"op": "insert_paragraphs", "args": {
                "file_path": x, "paragraphs": [{"text": MARK}], "live": "auto"}})
        res["b_answer"] = p
        res["b_is_error"] = err
        res["a_answer"] = json.loads(lines.get(timeout=150))
        proc.stdin.close()
        proc.wait(120)
    with zipfile.ZipFile(x) as z:
        res["edit_in_file"] = MARK.encode() in z.read("word/document.xml")
except Exception:
    import traceback
    res["error"] = traceback.format_exc()
    if proc is not None and proc.poll() is None:
        proc.kill()
finally:
    with open(OUT, "w", encoding="utf8") as f:
        json.dump(res, f, indent=1, default=str)
