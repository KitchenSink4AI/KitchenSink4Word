"""Child for test_a_users_document_in_the_servers_word_is_kept.py. Runs ON A PRIVATE DESKTOP only.

A user's document arrives in the server's hidden Word while an operation holds it, and the user
types into it (unsaved). 'emulated' reproduces the end state of a shell open through COM (the
document opened in the server's Word, Visible true, unsaved typing); 'shell' uses os.startfile.
The only product seam is the one test_exit_ends_owned_word uses: bridge._open sleeps after
Word opened its file, so the operation's Word stays alive and idle.

  users_document_child.py TREE WORKDIR OUT.json PATH(perop|timeout|exitdrain) ARRIVAL(emulated|shell)
Writes {"user_doc_kept": bool, "typed_kept": bool, ...} to OUT.json."""
import json, os, queue, subprocess, sys, threading, time, zipfile

TREE, WORK, OUT, PATH, ARRIVAL = sys.argv[1:6]
sys.path[:0] = [os.path.join(TREE, "tests", "unit"), os.path.join(TREE, "tests"), os.path.join(TREE, "src")]
import importlib.util
_s = importlib.util.spec_from_file_location("_c", os.path.join(TREE, "tests", "conftest.py"))
_m = importlib.util.module_from_spec(_s); _s.loader.exec_module(_m)
import pythoncom, win32com.client
import hidden_word as hw
from word_mcp import server as srv
from word_mcp.com import bridge

MARK = "TYPED-BY-THE-USER-NOT-SAVED"
res = {"path": PATH, "arrival": ARRIVAL}
ARRIVED = {}
os.makedirs(WORK, exist_ok=True)
op = os.path.join(WORK, "op_doc.docx")
user = os.path.join(WORK, "user_doc.docx")
for p, t in ((op, "Operation document"), (user, "User document")):
    srv.create_document(p, title=t)
    srv.insert_paragraphs(p, [{"text": f"{t} paragraph {i}"} for i in range(4)])
root_l = os.path.normcase(os.path.abspath(WORK)).lower()


def rot_doc(part):
    rot = pythoncom.GetRunningObjectTable()
    for mk in rot.EnumRunning():
        try:
            name = mk.GetDisplayName(pythoncom.CreateBindCtx(0), None)
        except Exception:
            continue
        low = os.path.normcase(name).lower()
        if low.startswith(root_l) and part in low:
            try:
                return win32com.client.Dispatch(rot.GetObject(mk).QueryInterface(pythoncom.IID_IDispatch))
            except Exception:
                continue
    return None


def word_pids():
    out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE", "/FO", "CSV", "/NH"], capture_output=True,
                         text=True, stdin=subprocess.DEVNULL, creationflags=0x08000000).stdout
    return {int(ln.split('","')[1]) for ln in out.splitlines() if '","' in ln}


def user_arrives():
    pythoncom.CoInitialize()
    if ARRIVAL == "shell":
        import ctypes, ctypes.wintypes as w
        u32 = ctypes.WinDLL("user32"); k32 = ctypes.WinDLL("kernel32")
        u32.GetThreadDesktop.restype = w.HANDLE
        Enum = ctypes.WINFUNCTYPE(w.BOOL, w.HWND, w.LPARAM)
        u32.EnumDesktopWindows.argtypes = [w.HANDLE, Enum, w.LPARAM]

        def user_window():
            hit = []
            buf = ctypes.create_unicode_buffer(512)

            def each(hwnd, _):
                u32.GetWindowTextW(hwnd, buf, 512)
                if "user_doc" in buf.value.lower():
                    hit.append(buf.value)
                return True
            u32.EnumDesktopWindows(u32.GetThreadDesktop(k32.GetCurrentThreadId()), Enum(each), 0)
            return hit
        time.sleep(10)   # the server's Word is idle by now
        os.startfile(user)
        end = time.time() + 40
        while time.time() < end and not user_window():
            time.sleep(0.3)
        res["user_window"] = user_window()
        server_doc = rot_doc("op_doc")
        d = None
        if server_doc is not None:
            a = server_doc.Application
            for i in range(1, int(a.Documents.Count) + 1):
                if str(a.Documents(i).Name).lower() == "user_doc.docx":
                    d = a.Documents(i)
        res["arrived_in_server_word"] = d is not None
        if d is None:
            res["arrival_error"] = "the double-clicked document is not in the server's Word"; return
    else:
        server_doc = rot_doc("op_doc")
        if server_doc is None:
            res["arrival_error"] = "the server's Word holds no op document"; return
        app = server_doc.Application
        d = app.Documents.Open(user, False, False, False)
        app.Visible = True
        res["arrived_in_server_word"] = True
    ARRIVED["app"] = d.Application
    d.Content.InsertAfter(" " + MARK)
    res["typed_saved_flag"] = bool(d.Saved)
    res["server_word_visible_after_arrival"] = bool(d.Application.Visible)


def _user_doc_via_app():
    a = ARRIVED.get("app")
    if a is None:
        return None
    try:
        for i in range(1, int(a.Documents.Count) + 1):
            if str(a.Documents(i).Name).lower() == "user_doc.docx":
                return a.Documents(i)
    except Exception:
        return None
    return None


def after():
    time.sleep(3)
    d = rot_doc("user_doc") or _user_doc_via_app()
    res["user_doc_kept"] = d is not None
    try:
        res["typed_kept"] = bool(d is not None and MARK in str(d.Content.Text))
    except Exception as exc:
        res["typed_kept"] = False; res["after_error"] = repr(exc)
    with zipfile.ZipFile(user) as z:
        res["typed_on_disk"] = MARK.encode() in z.read("word/document.xml")
    # Word keeps a recovery record for each document it has open; a Word left
    # for the user keeps every one of them (the server touches none).
    res["recovery_records"] = sorted(os.path.basename(r["path"]).lower()
                                     for r in hw.recovery_records_naming(user, op))
    # Word's own questions (save before closing): wdAlertsAll is -1.
    a = ARRIVED.get("app")
    try:
        res["alerts_after"] = int(a.DisplayAlerts) if a is not None else None
    except Exception as exc:
        res["alerts_after"] = repr(exc)


def _pid_of_doc(d):
    import ctypes
    try:
        hwnd = int(d.ActiveWindow.Hwnd)
        pid = ctypes.c_ulong()
        ctypes.windll.user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
        return pid.value or None
    except Exception:
        return None


def cleanup(pre):
    """Close only my documents; end only Words positively identified as holding them
    (pid from the document's own window, creation time checked). Never 'new pids'."""
    import ctypes
    mine = {}
    for _ in range(6):
        d = rot_doc(".docx")
        if d is None:
            break
        pid = _pid_of_doc(d)
        if pid:
            mine[pid] = bridge._creation_time(pid)
        try:
            a = d.Application; d.Close(0)
            if int(a.Documents.Count) == 0:
                a.Quit(0)
        except Exception:
            break
    # The server now leaves a Word holding the user's document running, and a document opened
    # by the shell is not in the ROT: find this test's Words by their windows too. Every window
    # on this desktop is this test's own (it is a private desktop of the test's own).
    import ctypes.wintypes as _w
    _u32, _k32 = ctypes.WinDLL("user32"), ctypes.WinDLL("kernel32")
    _u32.GetThreadDesktop.restype = _w.HANDLE
    _Enum = ctypes.WINFUNCTYPE(_w.BOOL, _w.HWND, _w.LPARAM)
    _u32.EnumDesktopWindows.argtypes = [_w.HANDLE, _Enum, _w.LPARAM]
    _buf, _cls = ctypes.create_unicode_buffer(512), ctypes.create_unicode_buffer(64)

    def _each(hwnd, _lp):
        _u32.GetClassNameW(hwnd, _cls, 64)
        _u32.GetWindowTextW(hwnd, _buf, 512)
        if _cls.value == "OpusApp" and ("user_doc" in _buf.value.lower() or "op_doc" in _buf.value.lower()):
            _p = _w.DWORD()
            _u32.GetWindowThreadProcessId(hwnd, ctypes.byref(_p))
            if _p.value and _p.value not in mine:
                mine[_p.value] = bridge._creation_time(_p.value)
        return True
    _u32.EnumDesktopWindows(_u32.GetThreadDesktop(_k32.GetCurrentThreadId()), _Enum(_each), 0)
    time.sleep(6)
    res["cleanup_word_pids"] = sorted(mine)
    k32 = ctypes.WinDLL("kernel32")
    k32.OpenProcess.restype = ctypes.c_void_p
    for pid, ct in mine.items():
        if ct is None or bridge._creation_time(pid) != ct:
            continue
        h = k32.OpenProcess(0x0001 | 0x1000, False, pid)
        if h:
            k32.TerminateProcess(ctypes.c_void_p(h), 1); k32.CloseHandle(ctypes.c_void_p(h))
            res.setdefault("cleanup_ended", []).append(pid)
    # Hygiene: the Words this test ended kept recovery records naming its own two
    # files; removed so no later Word start offers them as recovered.
    time.sleep(1)
    hw.drop_recovery_records(user, op)


pre = word_pids()
res["pre_word_pids"] = sorted(pre)
try:
    if PATH in ("perop", "timeout"):
        opened = threading.Event()
        real_open = bridge._open
        sleep_s = 40 if PATH == "perop" else 90

        def slow_open(*a, **k):
            d = real_open(*a, **k)
            opened.set()
            time.sleep(sleep_s)
            return d
        bridge._open = slow_open
        out = {}

        def call():
            try:
                out["value"] = bridge.validate_opens_clean(op, timeout=(180 if PATH == "perop" else 30))
            except Exception as exc:
                out["error"] = {"type": type(exc).__name__, "msg": str(exc)[:400],
                                "details": getattr(exc, "details", None)}
        th = threading.Thread(target=call, daemon=True); th.start()
        if not opened.wait(120):
            raise RuntimeError("the operation never opened its file")
        user_arrives()
        th.join(240)
        res["op_result"] = out
    else:  # exitdrain: a real stdio server whose client goes away mid-operation
        import family_harness as fh
        flag = os.path.join(WORK, "opened.flag")
        prelude = os.path.join(WORK, "held_open.py")
        with open(prelude, "w", encoding="utf8") as f:
            f.write("import time\nfrom word_mcp.com import bridge as _b\n_o = _b._open\n"
                    "def _slow(*a, **k):\n    d = _o(*a, **k)\n"
                    f"    open({flag!r}, 'w').write('x')\n    time.sleep(120)\n    return d\n"
                    "_b._open = _slow\n")
        launch = fh.LAUNCH.replace("from ks4word_community_launch import main",
                                   f"exec(open({prelude!r}, encoding='utf-8').read()); "
                                   "from ks4word_community_launch import main")
        cmd = fh.launch_cmd()
        cmd[-1] = launch.format(paths=[*fh.PKG_SRC, os.path.join(TREE, "tests", "unit")])
        err_path = os.path.join(WORK, "server_stderr.txt")
        with open(err_path, "wb") as ef:
            proc = subprocess.Popen(cmd, stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=ef,
                                    creationflags=0x08000000,
                                    env=fh._env({"KS4W_TEST_ROT_ROOT": WORK, "KS4W_CALL_TIMEOUT_S": "1",
                                                 "KS4W_MAX_CALL_TIMEOUT_S": "1"}))
            lines = queue.Queue()
            threading.Thread(target=lambda: [lines.put(x) for x in iter(proc.stdout.readline, b"")], daemon=True).start()

            def send(mm):
                proc.stdin.write((json.dumps(mm) + "\n").encode()); proc.stdin.flush()
            send({"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {
                "protocolVersion": "2025-06-18", "capabilities": {}, "clientInfo": {"name": "users-document-test", "version": "0"}}})
            lines.get(timeout=120)
            send({"jsonrpc": "2.0", "method": "notifications/initialized"})
            send({"jsonrpc": "2.0", "id": 2, "method": "tools/call", "params": {
                "name": "word_app", "arguments": {"op": "com_validate_opens_clean",
                                                  "args": {"file_path": op, "timeout": 900}}}})
            res["answer"] = json.loads(lines.get(timeout=120))
            end = time.time() + 90
            while time.time() < end and not os.path.exists(flag):
                time.sleep(0.25)
            user_arrives()
            proc.stdin.close()   # the client goes away while the operation still holds Word
            proc.wait(240)
        res["server_stderr"] = open(err_path, encoding="utf8", errors="replace").read()[-800:]
    after()
except Exception:
    import traceback
    res["error"] = traceback.format_exc()
finally:
    try:
        cleanup(pre)
    except Exception as exc:
        res["cleanup_error"] = repr(exc)
    with open(OUT, "w", encoding="utf8") as f:
        json.dump(res, f, indent=1, default=str)
