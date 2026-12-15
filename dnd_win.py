"""エクスプローラーからのファイルのドラッグ＆ドロップを受け取る（Windows 専用・追加ライブラリなし）。

Tk の各ウィジェットは Windows のウィンドウを持っているので、そのウィンドウで
DragAcceptFiles を有効にし、WM_DROPFILES を横取りしてファイル名を取り出す。
ドロップは、カーソルの下のウィンドウから親へたどって最初に受け付けたウィンドウに届く。
"""
from __future__ import annotations

import sys
from collections import deque
from typing import Callable

_ENABLED = sys.platform == "win32"
_keep: list = []  # コールバックがガベージコレクションで消えないよう保持する
# ドロップされたファイル。Windows から呼ばれる処理の中で Tk を呼ぶと Python が落ちるため、
# ここに積んでおき、Tk 側の定期処理（_pump）で取り出して画面に反映する。
_pending: deque = deque()
_POLL_MS = 100

if _ENABLED:
    import ctypes
    from ctypes import wintypes

    WM_DROPFILES = 0x0233
    WM_COPYDATA = 0x004A
    WM_COPYGLOBALDATA = 0x0049
    MSGFLT_ALLOW = 1
    LRESULT = ctypes.c_ssize_t
    UINT_PTR = ctypes.c_size_t

    SUBCLASSPROC = ctypes.WINFUNCTYPE(
        LRESULT, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM, UINT_PTR, UINT_PTR
    )
    _comctl32 = ctypes.windll.comctl32
    _shell32 = ctypes.windll.shell32
    _user32 = ctypes.windll.user32

    _comctl32.SetWindowSubclass.argtypes = [wintypes.HWND, SUBCLASSPROC, UINT_PTR, UINT_PTR]
    _comctl32.SetWindowSubclass.restype = wintypes.BOOL
    _comctl32.DefSubclassProc.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
    _comctl32.DefSubclassProc.restype = LRESULT
    _shell32.DragAcceptFiles.argtypes = [wintypes.HWND, wintypes.BOOL]
    _shell32.DragQueryFileW.argtypes = [ctypes.c_void_p, wintypes.UINT, wintypes.LPWSTR, wintypes.UINT]
    _shell32.DragQueryFileW.restype = wintypes.UINT
    _shell32.DragFinish.argtypes = [ctypes.c_void_p]
    try:
        _user32.ChangeWindowMessageFilterEx.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.DWORD, ctypes.c_void_p]
    except AttributeError:
        pass

    def _query_files(hdrop) -> list[str]:
        count = _shell32.DragQueryFileW(hdrop, 0xFFFFFFFF, None, 0)
        files = []
        for i in range(count):
            n = _shell32.DragQueryFileW(hdrop, i, None, 0)
            buf = ctypes.create_unicode_buffer(n + 1)
            _shell32.DragQueryFileW(hdrop, i, buf, n + 1)
            files.append(buf.value)
        return files


def available() -> bool:
    return _ENABLED


def enable_drop(widget, on_drop: Callable[[list[str]], None]) -> bool:
    """widget（とその中の部品）へのドロップで on_drop(ファイルの一覧) を呼ぶ。成功したら True。"""
    if not _ENABLED:
        return False
    try:
        widget.update_idletasks()
        hwnd = widget.winfo_id()

        def proc(h, msg, wparam, lparam, uid, ref):
            if msg == WM_DROPFILES:
                # ここでは Tk（tkinter）を一切呼ばないこと。Python の内部状態が壊れて落ちる
                try:
                    _pending.append((on_drop, _query_files(wparam)))
                except Exception:
                    pass
                finally:
                    _shell32.DragFinish(wparam)
                return 0
            return _comctl32.DefSubclassProc(h, msg, wparam, lparam)

        cb = SUBCLASSPROC(proc)
        if not _comctl32.SetWindowSubclass(hwnd, cb, id(cb) & 0xFFFFFFFF, 0):
            return False
        _keep.append(cb)
        _start_pump(widget.winfo_toplevel())
        _shell32.DragAcceptFiles(hwnd, True)
        # 管理者として実行したときも、エクスプローラーからのドロップを受け付ける
        for m in (WM_DROPFILES, WM_COPYDATA, WM_COPYGLOBALDATA):
            try:
                _user32.ChangeWindowMessageFilterEx(hwnd, m, MSGFLT_ALLOW, None)
            except Exception:
                pass
        return True
    except Exception:
        return False


_pumping: set = set()


def _start_pump(top) -> None:
    """積まれたドロップを Tk の通常の処理の中で取り出す定期処理を、ウィンドウごとに1つ動かす。"""
    key = str(top)
    if key in _pumping:
        return
    _pumping.add(key)

    def pump():
        while _pending:
            handler, files = _pending.popleft()
            try:
                handler(files)
            except Exception:
                import traceback

                traceback.print_exc()
        try:
            top.after(_POLL_MS, pump)
        except Exception:  # ウィンドウが閉じられた
            _pumping.discard(key)

    top.after(_POLL_MS, pump)
    top.bind("<Destroy>", lambda e: _pumping.discard(key) if e.widget is top else None, add="+")


def simulate_drop(widget, paths: list[str]) -> None:
    """テスト用: エクスプローラーと同じ形式のドロップを widget に送る。"""
    import struct

    GMEM_MOVEABLE_ZEROINIT = 0x0042
    k32 = ctypes.windll.kernel32
    k32.GlobalAlloc.restype = ctypes.c_void_p
    k32.GlobalAlloc.argtypes = [wintypes.UINT, ctypes.c_size_t]
    k32.GlobalLock.restype = ctypes.c_void_p
    k32.GlobalLock.argtypes = [ctypes.c_void_p]
    k32.GlobalUnlock.argtypes = [ctypes.c_void_p]
    names = ("\0".join(paths) + "\0\0").encode("utf-16-le")
    header = struct.pack("<IiiII", 20, 0, 0, 0, 1)  # DROPFILES: pFiles, pt.x, pt.y, fNC, fWide
    data = header + names
    h = k32.GlobalAlloc(GMEM_MOVEABLE_ZEROINIT, len(data))
    p = k32.GlobalLock(h)
    ctypes.memmove(p, data, len(data))
    k32.GlobalUnlock(h)
    # 実際のドロップと同じく、メッセージを置いておき Tk の待ち受け処理の中で受け取らせる
    _user32.PostMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
    _user32.PostMessageW(widget.winfo_id(), WM_DROPFILES, h, 0)
