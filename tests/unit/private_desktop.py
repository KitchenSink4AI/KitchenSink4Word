"""Run a test's Word work on a PRIVATE Windows desktop.

A hidden Word that shows a modal dialog shows it on its client's desktop,
where DisplayAlerts does not reach. A test that could make Word ask
something (a password prompt, a crash-record question) therefore runs the server in a child
process started on a desktop of its own (CreateDesktop, CreateProcess with
lpDesktop): the Word that child starts lands there too, so a dialog becomes
a test failure and never appears on the screen of whoever runs the suite.

The desktop is never switched to and never shown. `windows()` lists the
top-level windows of the current thread's desktop, so the child can watch
its own Word for dialogs.
"""

from __future__ import annotations

import os
import subprocess
import sys

DESKTOP = "ks4w-tests"


def available() -> bool:
    return sys.platform == "win32"


def _api():
    import ctypes
    from ctypes import wintypes as w

    u32 = ctypes.WinDLL("user32", use_last_error=True)
    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    u32.CreateDesktopW.restype = w.HANDLE
    u32.CreateDesktopW.argtypes = [w.LPCWSTR, w.LPCWSTR, ctypes.c_void_p, w.DWORD, w.DWORD,
                                   ctypes.c_void_p]
    u32.OpenDesktopW.restype = w.HANDLE
    u32.OpenDesktopW.argtypes = [w.LPCWSTR, w.DWORD, w.BOOL, w.DWORD]
    u32.GetThreadDesktop.restype = w.HANDLE
    u32.CloseDesktop.argtypes = [w.HANDLE]
    k32.CloseHandle.argtypes = [w.HANDLE]
    k32.WaitForSingleObject.argtypes = [w.HANDLE, w.DWORD]
    k32.TerminateProcess.argtypes = [w.HANDLE, w.UINT]
    k32.GetExitCodeProcess.argtypes = [w.HANDLE, ctypes.POINTER(w.DWORD)]
    k32.SetHandleInformation.argtypes = [w.HANDLE, w.DWORD, w.DWORD]
    return ctypes, w, u32, k32


def windows() -> list[dict]:
    """Top-level windows of this thread's desktop: hwnd, pid, visible,
    title, class."""
    ctypes, w, u32, k32 = _api()
    desk = u32.GetThreadDesktop(k32.GetCurrentThreadId())
    out: list[dict] = []
    title = ctypes.create_unicode_buffer(256)
    cls = ctypes.create_unicode_buffer(256)
    proc = ctypes.WINFUNCTYPE(w.BOOL, w.HWND, w.LPARAM)

    def each(hwnd, _lp):
        pid = w.DWORD()
        u32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
        u32.GetWindowTextW(hwnd, title, 256)
        u32.GetClassNameW(hwnd, cls, 256)
        out.append({"hwnd": hwnd, "pid": pid.value, "visible": bool(u32.IsWindowVisible(hwnd)),
                    "title": title.value, "class": cls.value})
        return True

    u32.EnumDesktopWindows(desk, proc(each), 0)
    return out


def run(cmd: list[str], out_path: str, timeout: float, cwd: str | None = None) -> tuple[int, bool]:
    """Run cmd on the private desktop, stdout and stderr to out_path, stdin
    closed. Returns (exit code, timed out). A child still running at the
    timeout is ended (it is this call's own process, by handle)."""
    ctypes, w, u32, k32 = _api()
    import msvcrt

    GENERIC_ALL = 0x10000000
    desk = u32.OpenDesktopW(DESKTOP, 0, False, GENERIC_ALL) or \
        u32.CreateDesktopW(DESKTOP, None, None, 0, GENERIC_ALL, None)
    if not desk:
        raise OSError(ctypes.get_last_error(), "could not create the private desktop")

    class STARTUPINFO(ctypes.Structure):
        _fields_ = [("cb", w.DWORD), ("lpReserved", w.LPWSTR), ("lpDesktop", w.LPWSTR),
                    ("lpTitle", w.LPWSTR), ("dwX", w.DWORD), ("dwY", w.DWORD),
                    ("dwXSize", w.DWORD), ("dwYSize", w.DWORD), ("dwXCountChars", w.DWORD),
                    ("dwYCountChars", w.DWORD), ("dwFillAttribute", w.DWORD),
                    ("dwFlags", w.DWORD), ("wShowWindow", w.WORD), ("cbReserved2", w.WORD),
                    ("lpReserved2", ctypes.c_void_p), ("hStdInput", w.HANDLE),
                    ("hStdOutput", w.HANDLE), ("hStdError", w.HANDLE)]

    class PROCINFO(ctypes.Structure):
        _fields_ = [("hProcess", w.HANDLE), ("hThread", w.HANDLE), ("dwProcessId", w.DWORD),
                    ("dwThreadId", w.DWORD)]

    sink = open(out_path, "wb")
    nul = open(os.devnull, "rb")
    try:
        h_out = msvcrt.get_osfhandle(sink.fileno())
        h_in = msvcrt.get_osfhandle(nul.fileno())
        for handle in (h_out, h_in):
            k32.SetHandleInformation(w.HANDLE(handle), 1, 1)  # inheritable
        si = STARTUPINFO()
        si.cb = ctypes.sizeof(si)
        si.lpDesktop = DESKTOP
        si.dwFlags = 0x100 | 0x1  # STARTF_USESTDHANDLES | STARTF_USESHOWWINDOW
        si.wShowWindow = 0
        si.hStdInput, si.hStdOutput, si.hStdError = h_in, h_out, h_out
        pi = PROCINFO()
        line = ctypes.create_unicode_buffer(subprocess.list2cmdline(cmd))
        if not k32.CreateProcessW(None, line, None, None, True, 0x08000000, None, cwd,
                                  ctypes.byref(si), ctypes.byref(pi)):
            raise OSError(ctypes.get_last_error(), "could not start the child")
        try:
            timed_out = k32.WaitForSingleObject(pi.hProcess, int(timeout * 1000)) != 0
            if timed_out:
                k32.TerminateProcess(pi.hProcess, 99)
                k32.WaitForSingleObject(pi.hProcess, 5000)
            code = w.DWORD()
            k32.GetExitCodeProcess(pi.hProcess, ctypes.byref(code))
            return code.value, timed_out
        finally:
            k32.CloseHandle(pi.hThread)
            k32.CloseHandle(pi.hProcess)
    finally:
        sink.close()
        nul.close()
        u32.CloseDesktop(desk)
