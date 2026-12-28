"""High-fidelity Office-to-PDF converter (MS Office COM + WPS fallback + LibreOffice).

Features:
- Separate lazy per-kind warm COM workers (word vs ppt) with print-quality Word PDF
  export (OptimizeFor=0, crisp 220-300 DPI embedded charts/diagrams) and hidden PPT
  slide preservation across both COM and LibreOffice.
- Win32 Job Object process-tree cleanup for LibreOffice (`soffice.exe` + `soffice.bin`)
  and safe invisible-window-verified orphan PID cleanup for DCOM timeout recovery.
- Pure-Python OLE2 CFBF encrypted file detection with zero false positives.
- Validated `.venv` interpreter fallback so cross-machine deployments never fail.
"""

from __future__ import annotations

import argparse
import atexit
from collections import deque
import ctypes
import ctypes.wintypes
import json
import os
import queue
import shutil
import site
import subprocess
import sys
import tempfile
import threading
import time
import urllib.parse
from pathlib import Path
from typing import Any

SERVER_DIR = Path(__file__).resolve().parent
PLUGIN_ROOT = SERVER_DIR.parent
VENV_SITE = PLUGIN_ROOT / ".venv" / "Lib" / "site-packages"
if VENV_SITE.is_dir():
    site.addsitedir(str(VENV_SITE))
if str(SERVER_DIR) not in sys.path:
    sys.path.insert(0, str(SERVER_DIR))

from com_worker import (
    EncryptedDocumentError,
    _extract_local_server_exe as _extract_local_server_exe,
    _is_non_retryable_doc_error,
    _is_password_error,
    _resolve_com_progid_exe,
    _safe_word_doc_close,
    _safe_word_quit,
    detect_encrypted_office_file,
)

WORD_EXTS = {".docx", ".doc", ".docm", ".rtf", ".odt"}
PPT_EXTS = {".pptx", ".ppt", ".pptm", ".ppsx", ".pps", ".odp"}
SUPPORTED_EXTS = WORD_EXTS | PPT_EXTS

_ENGINES_CACHE: dict[str, Any] | None = None
_ENGINES_LOCK = threading.Lock()
_PREFERRED_PY_CACHE: str | None = None


def classify_extension(ext: str) -> str:
    ext = ext.lower()
    if ext in WORD_EXTS:
        return "word"
    if ext in PPT_EXTS:
        return "ppt"
    return "unknown"


def _preferred_python_exe() -> str:
    """Return plugin .venv python only if it actually launches cleanly; else sys.executable."""
    global _PREFERRED_PY_CACHE
    if _PREFERRED_PY_CACHE is not None:
        return _PREFERRED_PY_CACHE

    venv_py = PLUGIN_ROOT / ".venv" / "Scripts" / "python.exe"
    if venv_py.is_file():
        try:
            creationflags = subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0
            probe = subprocess.run(
                [str(venv_py), "-c", "import sys; print(sys.version_info[:2])"],
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                timeout=5,
                creationflags=creationflags,
            )
            if probe.returncode == 0:
                _PREFERRED_PY_CACHE = str(venv_py)
                return _PREFERRED_PY_CACHE
        except Exception:
            pass

    _PREFERRED_PY_CACHE = sys.executable
    return _PREFERRED_PY_CACHE


def find_libreoffice() -> str | None:
    """Locate soffice.exe / soffice across Windows, macOS, and Linux."""
    candidates: list[str] = []

    env_path = os.environ.get("LIBREOFFICE_PATH", "").strip()
    if env_path:
        candidates.append(env_path)

    which_exe = shutil.which("soffice.exe") or shutil.which("soffice")
    if which_exe:
        p = Path(which_exe)
        if p.suffix.lower() == ".com" and p.with_suffix(".exe").exists():
            candidates.append(str(p.with_suffix(".exe")))
        candidates.append(str(p))

    if sys.platform == "win32":
        candidates.extend(
            [
                r"C:\Program Files\LibreOffice\program\soffice.exe",
                r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
            ]
        )
    elif sys.platform == "darwin":
        candidates.append("/Applications/LibreOffice.app/Contents/MacOS/soffice")
    else:
        candidates.extend(["/usr/bin/soffice", "/usr/local/bin/soffice"])

    for c in candidates:
        if c and os.path.isfile(c):
            return c
    return None


def _check_com_progid(prog_id: str) -> bool:
    return _resolve_com_progid_exe(prog_id) is not None


def detect_engines(refresh: bool = False) -> dict[str, Any]:
    """Detect available high-fidelity conversion engines on this machine (cached)."""
    global _ENGINES_CACHE
    with _ENGINES_LOCK:
        if _ENGINES_CACHE is not None and not refresh:
            return _ENGINES_CACHE

        has_win32com = False
        if sys.platform == "win32":
            try:
                import win32com.client  # noqa: F401
                import pythoncom  # noqa: F401

                has_win32com = True
            except Exception:
                has_win32com = False

        word_prog_exe = _resolve_com_progid_exe("Word.Application") if has_win32com else None
        ppt_prog_exe = _resolve_com_progid_exe("PowerPoint.Application") if has_win32com else None
        kwps_exe = (
            (_resolve_com_progid_exe("KWPS.Application") or _resolve_com_progid_exe("WPS.Application"))
            if has_win32com
            else None
        )
        kwpp_exe = (
            (_resolve_com_progid_exe("KWPP.Application") or _resolve_com_progid_exe("WPP.Application"))
            if has_win32com
            else None
        )

        # Classify strictly by verified executable basename (prevents 32-bit WPS hijacking MS Office label)
        ms_word = word_prog_exe == "winword.exe"
        ms_ppt = ppt_prog_exe == "powerpnt.exe"
        wps_word = (word_prog_exe == "wps.exe") or (kwps_exe == "wps.exe")
        wps_ppt = (ppt_prog_exe in {"wpp.exe", "wps.exe"}) or (
            kwpp_exe in {"wpp.exe", "wps.exe"}
        )

        word_com = ms_word or wps_word
        ppt_com = ms_ppt or wps_ppt
        soffice = find_libreoffice()

        office_label = (
            "Microsoft Office (COM)"
            if (ms_word or ms_ppt)
            else ("WPS Office (COM)" if (wps_word or wps_ppt) else "Microsoft Office (COM)")
        )

        _ENGINES_CACHE = {
            "office": {
                "available": word_com or ppt_com,
                "word": word_com,
                "powerpoint": ppt_com,
                "label": office_label,
            },
            "libreoffice": {
                "available": bool(soffice),
                "path": soffice or "",
                "label": "LibreOffice Headless",
            },
        }
        return _ENGINES_CACHE


# ---------- Win32 Process-Tree Job Object & Safe Orphan Cleanup (64-bit safe) ----------
_KERNEL32: Any = None
_USER32: Any = None
_WNDENUMPROC = (
    ctypes.WINFUNCTYPE(ctypes.wintypes.BOOL, ctypes.wintypes.HWND, ctypes.wintypes.LPARAM)
    if sys.platform == "win32"
    else None
)


def _get_kernel32() -> Any:
    global _KERNEL32
    if _KERNEL32 is None and sys.platform == "win32":
        k32 = ctypes.WinDLL("kernel32", use_last_error=True)
        k32.CreateJobObjectW.argtypes = [ctypes.c_void_p, ctypes.wintypes.LPCWSTR]
        k32.CreateJobObjectW.restype = ctypes.wintypes.HANDLE
        k32.SetInformationJobObject.argtypes = [
            ctypes.wintypes.HANDLE,
            ctypes.c_int,
            ctypes.c_void_p,
            ctypes.wintypes.DWORD,
        ]
        k32.SetInformationJobObject.restype = ctypes.wintypes.BOOL
        k32.AssignProcessToJobObject.argtypes = [
            ctypes.wintypes.HANDLE,
            ctypes.wintypes.HANDLE,
        ]
        k32.AssignProcessToJobObject.restype = ctypes.wintypes.BOOL
        k32.OpenProcess.argtypes = [
            ctypes.wintypes.DWORD,
            ctypes.wintypes.BOOL,
            ctypes.wintypes.DWORD,
        ]
        k32.OpenProcess.restype = ctypes.wintypes.HANDLE
        k32.QueryFullProcessImageNameW.argtypes = [
            ctypes.wintypes.HANDLE,
            ctypes.wintypes.DWORD,
            ctypes.wintypes.LPWSTR,
            ctypes.POINTER(ctypes.wintypes.DWORD),
        ]
        k32.QueryFullProcessImageNameW.restype = ctypes.wintypes.BOOL
        k32.TerminateProcess.argtypes = [ctypes.wintypes.HANDLE, ctypes.wintypes.UINT]
        k32.TerminateProcess.restype = ctypes.wintypes.BOOL
        k32.CloseHandle.argtypes = [ctypes.wintypes.HANDLE]
        k32.CloseHandle.restype = ctypes.wintypes.BOOL
        _KERNEL32 = k32
    return _KERNEL32


def _get_user32() -> Any:
    global _USER32
    if _USER32 is None and sys.platform == "win32":
        u32 = ctypes.WinDLL("user32", use_last_error=True)
        u32.EnumWindows.argtypes = [_WNDENUMPROC, ctypes.wintypes.LPARAM]
        u32.EnumWindows.restype = ctypes.wintypes.BOOL
        u32.IsWindowVisible.argtypes = [ctypes.wintypes.HWND]
        u32.IsWindowVisible.restype = ctypes.wintypes.BOOL
        u32.GetWindowThreadProcessId.argtypes = [
            ctypes.wintypes.HWND,
            ctypes.POINTER(ctypes.wintypes.DWORD),
        ]
        u32.GetWindowThreadProcessId.restype = ctypes.wintypes.DWORD
        _USER32 = u32
    return _USER32


class _Win32JobGuard:
    """Assigns a child process tree to a Kill-On-Close Win32 Job Object (no breakaway)."""

    def __init__(self) -> None:
        self._handle: int | None = None
        if sys.platform != "win32":
            return
        try:
            k32 = _get_kernel32()
            if k32 is None:
                return
            h = k32.CreateJobObjectW(None, None)
            if not h:
                return

            class IO_COUNTERS(ctypes.Structure):
                _fields_ = [(n, ctypes.c_uint64) for n in (
                    "ReadOperationCount",
                    "WriteOperationCount",
                    "OtherOperationCount",
                    "ReadTransferCount",
                    "WriteTransferCount",
                    "OtherTransferCount",
                )]

            class JOBOBJECT_BASIC_LIMIT_INFORMATION(ctypes.Structure):
                _fields_ = [
                    ("PerProcessUserTimeLimit", ctypes.c_int64),
                    ("PerJobUserTimeLimit", ctypes.c_int64),
                    ("LimitFlags", ctypes.wintypes.DWORD),
                    ("MinimumWorkingSetSize", ctypes.c_size_t),
                    ("MaximumWorkingSetSize", ctypes.c_size_t),
                    ("ActiveProcessLimit", ctypes.wintypes.DWORD),
                    ("Affinity", ctypes.c_size_t),
                    ("PriorityClass", ctypes.wintypes.DWORD),
                    ("SchedulingClass", ctypes.wintypes.DWORD),
                ]

            class JOBOBJECT_EXTENDED_LIMIT_INFORMATION(ctypes.Structure):
                _fields_ = [
                    ("BasicLimitInformation", JOBOBJECT_BASIC_LIMIT_INFORMATION),
                    ("IoInfo", IO_COUNTERS),
                    ("ProcessMemoryLimit", ctypes.c_size_t),
                    ("JobMemoryLimit", ctypes.c_size_t),
                    ("PeakProcessMemoryUsed", ctypes.c_size_t),
                    ("PeakJobMemoryUsed", ctypes.c_size_t),
                ]

            JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE = 0x00002000
            JobObjectExtendedLimitInformation = 9
            info = JOBOBJECT_EXTENDED_LIMIT_INFORMATION()
            info.BasicLimitInformation.LimitFlags = JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
            ok = k32.SetInformationJobObject(
                h,
                JobObjectExtendedLimitInformation,
                ctypes.byref(info),
                ctypes.sizeof(info),
            )
            if ok:
                self._handle = int(h)
            else:
                k32.CloseHandle(h)
        except Exception:
            self._handle = None

    def assign(self, proc: subprocess.Popen[Any]) -> bool:
        if not self._handle or sys.platform != "win32":
            return False
        try:
            k32 = _get_kernel32()
            proc_handle = int(getattr(proc, "_handle", 0))
            if not proc_handle or k32 is None:
                return False
            return bool(k32.AssignProcessToJobObject(self._handle, proc_handle))
        except Exception:
            return False

    def close(self) -> None:
        if self._handle and sys.platform == "win32":
            try:
                k32 = _get_kernel32()
                if k32 is not None:
                    k32.CloseHandle(self._handle)
            except Exception:
                pass
            self._handle = None


def _kill_process_tree(pid: int) -> None:
    if pid <= 0:
        return
    if sys.platform == "win32":
        try:
            subprocess.run(
                ["taskkill", "/PID", str(pid), "/T", "/F"],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                timeout=8,
                creationflags=subprocess.CREATE_NO_WINDOW,
            )
        except Exception:
            pass


def _pid_has_visible_window(pid: int) -> bool:
    """Return True if the given PID owns any visible top-level window on Win32."""
    if sys.platform != "win32" or pid <= 0 or _WNDENUMPROC is None:
        return True
    try:
        user32 = _get_user32()
        if user32 is None:
            return True
        found = False

        def _cb(hwnd: int, _lparam: int) -> bool:
            nonlocal found
            if not user32.IsWindowVisible(hwnd):
                return True
            win_pid = ctypes.wintypes.DWORD(0)
            user32.GetWindowThreadProcessId(hwnd, ctypes.byref(win_pid))
            if int(win_pid.value) == pid:
                found = True
                return False
            return True

        user32.EnumWindows(_WNDENUMPROC(_cb), 0)
        return found
    except Exception:
        return True


def _terminate_invisible_office_orphan(pid: int, expected_exe: str) -> None:
    """Safely kill a verified headless Office orphan PID (never touches visible user windows)."""
    if sys.platform != "win32" or pid <= 0:
        return
    allowed = {"winword.exe", "powerpnt.exe", "wps.exe", "wpp.exe"}
    if expected_exe.lower() not in allowed:
        return
    try:
        PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
        PROCESS_TERMINATE = 0x0001
        k32 = _get_kernel32()
        if k32 is None:
            return
        h = k32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION | PROCESS_TERMINATE, False, pid)
        if not h:
            return
        try:
            buf = ctypes.create_unicode_buffer(512)
            size = ctypes.wintypes.DWORD(512)
            if not k32.QueryFullProcessImageNameW(h, 0, buf, ctypes.byref(size)):
                return
            actual_exe = Path(buf.value).name.lower()
            if actual_exe != expected_exe.lower():
                return
            if _pid_has_visible_window(pid):
                return
            k32.TerminateProcess(h, 1)
        finally:
            k32.CloseHandle(h)
    except Exception:
        pass


# ---------- Direct Subprocess Conversion Implementations ----------
def _convert_word_com(temp_src: Path, temp_pdf: Path) -> str:
    import pythoncom
    import pywintypes
    import win32com.client

    pythoncom.CoInitialize()
    word = None
    doc = None
    prog_used = ""
    try:
        last_exc: Exception | None = None
        for prog_id in ("Word.Application", "KWPS.Application", "WPS.Application"):
            try:
                word = win32com.client.DispatchEx(prog_id)
                prog_used = prog_id
                break
            except Exception as exc:
                last_exc = exc
        if word is None:
            raise RuntimeError(f"无法启动 Word COM: {last_exc}")

        try:
            word.Visible = False
        except Exception:
            pass
        for attr, val in (("DisplayAlerts", 0), ("AutomationSecurity", 3)):
            try:
                setattr(word, attr, val)
            except Exception:
                pass
        for opt_attr, val in (("ConfirmConversions", False), ("UpdateLinksAtOpen", False)):
            try:
                setattr(word.Options, opt_attr, val)
            except Exception:
                pass

        resolved_exe = _resolve_com_progid_exe(prog_used)
        is_wps = prog_used != "Word.Application" or resolved_exe == "wps.exe"
        try:
            doc = word.Documents.Open(
                str(temp_src),
                ConfirmConversions=False,
                ReadOnly=True,
                AddToRecentFiles=False,
                PasswordDocument="\x01__no_password__",
                PasswordTemplate="\x01__no_tpl__",
                WritePasswordDocument="\x01__no_write__",
                Visible=False,
                OpenAndRepair=False,
                NoEncodingDialog=True,
            )
        except (TypeError, pywintypes.com_error) as open_exc:
            if _is_password_error(open_exc) or _is_non_retryable_doc_error(open_exc):
                raise
            is_wps = True
            doc = word.Documents.Open(str(temp_src), False, True)

        try:
            doc.ExportAsFixedFormat(
                OutputFileName=str(temp_pdf),
                ExportFormat=17,
                OpenAfterExport=False,
                OptimizeFor=0,  # Print quality: crisp 220-300 DPI embedded charts/images
                Range=0,
                Item=0,
                IncludeDocProps=True,
                KeepIRM=True,
                CreateBookmarks=1,
                DocStructureTags=True,
                BitmapMissingFonts=True,
                UseISO19005_1=False,
            )
        except (TypeError, pywintypes.com_error) as exp_exc:
            if _is_password_error(exp_exc):
                raise
            is_wps = True
            doc.ExportAsFixedFormat(str(temp_pdf), 17)

        return "wps-office" if is_wps else "microsoft-office"
    except Exception as exc:
        if _is_password_error(exc):
            raise EncryptedDocumentError("该 Word 文档已加密受保护，暂不支持直接预览。") from exc
        raise
    finally:
        if doc is not None:
            _safe_word_doc_close(doc)
        if word is not None:
            _safe_word_quit(word)
        pythoncom.CoUninitialize()


def _convert_ppt_com(temp_src: Path, temp_pdf: Path) -> str:
    import pythoncom
    import pywintypes
    import win32com.client

    pythoncom.CoInitialize()
    ppt = None
    pres = None
    already_running = False
    prev_alerts = None
    prev_sec = None
    prog_used = ""
    try:
        try:
            ppt = win32com.client.GetActiveObject("PowerPoint.Application")
            already_running = True
            prog_used = "PowerPoint.Application"
        except Exception:
            last_exc: Exception | None = None
            for prog_id in ("PowerPoint.Application", "KWPP.Application", "WPP.Application"):
                try:
                    ppt = win32com.client.DispatchEx(prog_id)
                    prog_used = prog_id
                    break
                except Exception as exc:
                    last_exc = exc
            if ppt is None:
                raise RuntimeError(f"无法启动 PowerPoint COM: {last_exc}") from last_exc

        try:
            prev_alerts = ppt.DisplayAlerts
        except Exception:
            pass
        try:
            prev_sec = ppt.AutomationSecurity
        except Exception:
            pass
        try:
            ppt.DisplayAlerts = 1
        except Exception:
            pass
        try:
            ppt.AutomationSecurity = 3
        except Exception:
            pass

        resolved_exe = _resolve_com_progid_exe(prog_used)
        is_wps = prog_used != "PowerPoint.Application" or resolved_exe in {"wpp.exe", "wps.exe"}
        try:
            pres = ppt.Presentations.Open(
                str(temp_src),
                ReadOnly=True,
                Untitled=True,
                WithWindow=False,
            )
        except (TypeError, pywintypes.com_error) as open_exc:
            if _is_password_error(open_exc) or _is_non_retryable_doc_error(open_exc):
                raise
            is_wps = True
            pres = ppt.Presentations.Open(str(temp_src), True, True, False)

        # Unhide slides in temp copy so all slides (including hidden & all-hidden decks) export cleanly
        try:
            for slide in pres.Slides:
                try:
                    slide.SlideShowTransition.Hidden = 0
                except Exception:
                    pass
        except Exception:
            pass

        pres.SaveAs(str(temp_pdf), 32)
        try:
            pres.Saved = -1
        except Exception:
            pass
        return "wps-office" if is_wps else "microsoft-office"
    except Exception as exc:
        if _is_password_error(exc):
            raise EncryptedDocumentError("该 PowerPoint 文档已加密受保护，暂不支持直接预览。") from exc
        raise
    finally:
        if pres is not None:
            try:
                pres.Saved = -1
            except Exception:
                pass
            try:
                pres.Close()
            except Exception:
                pass
        if ppt is not None:
            if prev_alerts is not None:
                try:
                    ppt.DisplayAlerts = prev_alerts
                except Exception:
                    pass
            if prev_sec is not None:
                try:
                    ppt.AutomationSecurity = prev_sec
                except Exception:
                    pass
            if not already_running:
                try:
                    is_visible = bool(ppt.Visible)
                except Exception:
                    is_visible = False
                try:
                    if not is_visible and ppt.Presentations.Count == 0:
                        ppt.Quit()
                except Exception:
                    pass
        pythoncom.CoUninitialize()


def _convert_libreoffice(
    temp_src: Path,
    out_dir: Path,
    soffice_exe: str,
    kind: str = "word",
    timeout_sec: int = 135,
) -> Path:
    profile_dir = out_dir / "lo_profile"
    profile_dir.mkdir(parents=True, exist_ok=True)
    profile_uri = "file:///" + urllib.parse.quote(
        str(profile_dir.resolve()).replace("\\", "/"), safe="/:"
    )

    convert_filter = (
        'pdf:impress_pdf_Export:{"ExportHiddenSlides":{"type":"boolean","value":"true"}}'
        if kind == "ppt"
        else "pdf"
    )

    cmd = [
        soffice_exe,
        "--headless",
        "--nologo",
        "--nodefault",
        "--nofirststartwizard",
        f"-env:UserInstallation={profile_uri}",
        "--convert-to",
        convert_filter,
        "--outdir",
        str(out_dir),
        str(temp_src),
    ]

    creationflags = subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0
    job = _Win32JobGuard()
    proc: subprocess.Popen[str] | None = None
    try:
        proc = subprocess.Popen(
            cmd,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding="utf-8",
            errors="replace",
            creationflags=creationflags,
        )
        job.assign(proc)
        try:
            stdout_data, stderr_data = proc.communicate(timeout=max(15, int(timeout_sec)))
        except subprocess.TimeoutExpired:
            _kill_process_tree(proc.pid)
            job.close()
            try:
                proc.kill()
            except Exception:
                pass
            raise RuntimeError(f"LibreOffice 转换超时（超过 {timeout_sec} 秒）。") from None
    finally:
        job.close()

    produced = out_dir / f"{temp_src.stem}.pdf"
    if proc.returncode != 0 or not produced.is_file() or produced.stat().st_size == 0:
        err = (stderr_data or stdout_data or "").strip()
        raise RuntimeError(
            f"LibreOffice conversion failed (code {proc.returncode}): {err}"
        )
    return produced


def convert_to_pdf(
    input_path: str | Path,
    output_pdf: str | Path,
    engine: str = "auto",
    skip_encrypt_check: bool = False,
    timeout_sec: int = 135,
) -> dict[str, Any]:
    """Convert an Office document to output_pdf (used by subprocess fallback)."""
    t0 = time.perf_counter()
    src = Path(input_path).resolve()
    dst = Path(output_pdf).resolve()
    dst.parent.mkdir(parents=True, exist_ok=True)

    if not src.is_file():
        return {"ok": False, "error": f"找不到文件: {src}"}

    ext = src.suffix.lower()
    kind = classify_extension(ext)
    if kind == "unknown":
        return {"ok": False, "error": f"不支持的文件格式: {ext}"}

    if not skip_encrypt_check and detect_encrypted_office_file(src):
        return {
            "ok": False,
            "error": "该文档已加密受保护，暂不支持直接预览，请先解密后再打开。",
            "encrypted": True,
        }

    engines = detect_engines()
    warnings: list[str] = []

    if engine == "office":
        order = ["office"]
    elif engine == "libreoffice":
        order = ["libreoffice"]
    else:
        if ext in {".odt", ".odp"}:
            order = ["libreoffice", "office"]
        else:
            order = ["office", "libreoffice"]

    with tempfile.TemporaryDirectory(
        prefix="office_preview_", ignore_cleanup_errors=True
    ) as tmp:
        tmp_dir = Path(tmp)
        temp_src = tmp_dir / f"source{ext}"
        temp_pdf = tmp_dir / "output.pdf"

        for copy_attempt in range(3):
            try:
                shutil.copy2(src, temp_src)
                break
            except PermissionError:
                if copy_attempt == 2:
                    raise
                time.sleep(0.3)

        errors: list[str] = []
        for candidate in order:
            if candidate == "office":
                can_run = (
                    engines["office"]["word"]
                    if kind == "word"
                    else engines["office"]["powerpoint"]
                )
                if not can_run:
                    errors.append("Office COM is not available for this file type.")
                    continue
                try:
                    engine_used = (
                        _convert_word_com(temp_src, temp_pdf)
                        if kind == "word"
                        else _convert_ppt_com(temp_src, temp_pdf)
                    )
                    if temp_pdf.is_file() and temp_pdf.stat().st_size > 0:
                        tmp_dst = dst.with_suffix(".pdf.tmp")
                        shutil.copy2(temp_pdf, tmp_dst)
                        tmp_dst.replace(dst)
                        return {
                            "ok": True,
                            "engine_used": engine_used,
                            "elapsed_ms": int((time.perf_counter() - t0) * 1000),
                            "warnings": warnings,
                        }
                    raise RuntimeError("Office COM produced an empty PDF file.")
                except EncryptedDocumentError as exc:
                    return {
                        "ok": False,
                        "error": str(exc),
                        "encrypted": True,
                        "elapsed_ms": int((time.perf_counter() - t0) * 1000),
                    }
                except Exception as exc:
                    msg = f"Office COM failed: {exc}"
                    errors.append(msg)
                    warnings.append(msg)
                    if temp_pdf.exists():
                        try:
                            temp_pdf.unlink()
                        except OSError:
                            pass

            elif candidate == "libreoffice":
                soffice = engines["libreoffice"]["path"]
                if not soffice:
                    errors.append("LibreOffice (soffice) is not available.")
                    continue
                try:
                    rem = max(15, int(timeout_sec - (time.perf_counter() - t0)))
                    produced = _convert_libreoffice(
                        temp_src, tmp_dir, soffice, kind=kind, timeout_sec=rem
                    )
                    tmp_dst = dst.with_suffix(".pdf.tmp")
                    shutil.copy2(produced, tmp_dst)
                    tmp_dst.replace(dst)
                    return {
                        "ok": True,
                        "engine_used": "libreoffice",
                        "elapsed_ms": int((time.perf_counter() - t0) * 1000),
                        "warnings": warnings,
                    }
                except Exception as exc:
                    msg = f"LibreOffice failed: {exc}"
                    errors.append(msg)
                    warnings.append(msg)

        return {
            "ok": False,
            "error": " | ".join(errors) if errors else "No conversion engine available.",
            "warnings": warnings,
            "elapsed_ms": int((time.perf_counter() - t0) * 1000),
        }


class _WarmComClient:
    """Manages a lazy persistent com_worker.py process with graceful stop & multi-PID orphan cleanup."""

    def __init__(self, label: str) -> None:
        self._label = label
        self._lock = threading.Lock()
        self._pid_lock = threading.Lock()
        self._proc: subprocess.Popen[str] | None = None
        self._resp_q: queue.Queue[str | None] = queue.Queue()
        self._stderr_tail: deque[str] = deque(maxlen=40)
        self._owned_office_procs: dict[str, dict[int, str]] = {}

    def _handle_stderr_line(
        self, proc: subprocess.Popen[str], line: str, err_ref: deque[str]
    ) -> None:
        s = line.strip()
        if not s:
            return
        if s.startswith("OFFICE_PID_CLEAR:"):
            kind_part = s.split(":", 1)[1].strip().lower()
            with self._pid_lock:
                if self._proc is proc:
                    if kind_part:
                        self._owned_office_procs.pop(kind_part, None)
                    else:
                        self._owned_office_procs.clear()
            return
        if s.startswith("OFFICE_PID:"):
            parts = s.split(":")
            if len(parts) >= 4:
                try:
                    kind_part = parts[1].strip().lower()
                    pid_val = int(parts[2])
                    exe_val = parts[3].strip().lower()
                    if pid_val > 0 and exe_val:
                        with self._pid_lock:
                            if self._proc is proc:
                                self._owned_office_procs.setdefault(
                                    kind_part, {}
                                )[pid_val] = exe_val
                except ValueError:
                    pass
            return
        with self._pid_lock:
            if self._proc is proc:
                err_ref.append(s)

    def _spawn_locked(self) -> None:
        self._kill_locked(kill_orphan_office=False)
        worker_py = Path(__file__).resolve().parent / "com_worker.py"
        creationflags = subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0
        self._resp_q = queue.Queue()
        self._stderr_tail = deque(maxlen=40)

        proc = subprocess.Popen(
            [_preferred_python_exe(), str(worker_py)],
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding="utf-8",
            errors="replace",
            bufsize=1,
            creationflags=creationflags,
        )
        with self._pid_lock:
            self._proc = proc
            self._owned_office_procs.clear()
        q_ref = self._resp_q
        err_ref = self._stderr_tail

        def _stdout_reader() -> None:
            try:
                assert proc.stdout is not None
                for line in proc.stdout:
                    q_ref.put(line)
            finally:
                q_ref.put(None)

        def _stderr_reader() -> None:
            try:
                assert proc.stderr is not None
                for line in proc.stderr:
                    self._handle_stderr_line(proc, line, err_ref)
            except Exception:
                pass

        threading.Thread(
            target=_stdout_reader, daemon=True, name=f"com-out-{self._label}"
        ).start()
        threading.Thread(
            target=_stderr_reader, daemon=True, name=f"com-err-{self._label}"
        ).start()

    def _stderr_summary(self) -> str:
        if not self._stderr_tail:
            return ""
        return " | stderr: " + " / ".join(list(self._stderr_tail)[-5:])

    def _kill_locked(self, kill_orphan_office: bool = False) -> None:
        with self._pid_lock:
            proc = self._proc
            self._proc = None
            orphans: list[tuple[int, str]] = [
                (pid, exe)
                for by_pid in self._owned_office_procs.values()
                for pid, exe in by_pid.items()
            ]
            self._owned_office_procs.clear()

        if proc is not None:
            try:
                if proc.stdin and not proc.stdin.closed:
                    proc.stdin.close()
            except Exception:
                pass
            exited = False
            try:
                proc.wait(timeout=3)
                exited = True
            except Exception:
                pass
            if not exited:
                try:
                    proc.terminate()
                    proc.wait(timeout=3)
                except Exception:
                    try:
                        proc.kill()
                    except Exception:
                        pass

        if kill_orphan_office and orphans:
            for orphan_pid, orphan_exe in orphans:
                _terminate_invisible_office_orphan(orphan_pid, orphan_exe)

    def _request_locked(self, payload: dict[str, Any], timeout_sec: float) -> dict[str, Any]:
        if self._proc is None or self._proc.poll() is not None:
            self._spawn_locked()

        proc = self._proc
        assert proc is not None and proc.stdin is not None
        try:
            proc.stdin.write(json.dumps(payload, ensure_ascii=False) + "\n")
            proc.stdin.flush()
        except Exception:
            self._spawn_locked()
            proc = self._proc
            assert proc is not None and proc.stdin is not None
            proc.stdin.write(json.dumps(payload, ensure_ascii=False) + "\n")
            proc.stdin.flush()

        try:
            line = self._resp_q.get(timeout=max(1.0, timeout_sec))
        except queue.Empty:
            diag = self._stderr_summary()
            self._kill_locked(kill_orphan_office=True)
            return {
                "ok": False,
                "error": f"Warm Office worker ({self._label}) timed out after {int(timeout_sec)}s.{diag}",
            }

        if line is None:
            diag = self._stderr_summary()
            self._kill_locked(kill_orphan_office=True)
            return {
                "ok": False,
                "error": f"Warm Office worker ({self._label}) exited unexpectedly.{diag}",
            }

        try:
            return json.loads(line)
        except json.JSONDecodeError:
            # Restart worker immediately so stdout queue never desynchronizes
            self._kill_locked(kill_orphan_office=False)
            return {"ok": False, "error": f"Malformed worker response: {line[:120]}"}

    def convert(
        self,
        input_path: str | Path,
        output_pdf: str | Path,
        kind: str,
        timeout_sec: float = 90,
        skip_encrypt_check: bool = True,
    ) -> dict[str, Any]:
        deadline = time.monotonic() + timeout_sec
        acquired = self._lock.acquire(timeout=max(1.0, timeout_sec))
        if not acquired:
            return {
                "ok": False,
                "error": f"Warm Office worker ({self._label}) busy for over {int(timeout_sec)}s.",
            }
        try:
            rem = deadline - time.monotonic()
            if rem <= 2.0:
                return {
                    "ok": False,
                    "error": f"Warm Office worker ({self._label}) queue wait exceeded timeout.",
                }
            return self._request_locked(
                {
                    "cmd": "convert",
                    "input": str(Path(input_path).resolve()),
                    "output": str(Path(output_pdf).resolve()),
                    "kind": kind,
                    "skip_encrypt_check": skip_encrypt_check,
                },
                timeout_sec=rem,
            )
        except Exception as exc:
            self._kill_locked(kill_orphan_office=False)
            return {"ok": False, "error": f"Warm Office worker error: {exc}"}
        finally:
            self._lock.release()

    def shutdown(self) -> None:
        if not self._lock.acquire(timeout=4.0):
            return
        try:
            if self._proc is not None and self._proc.poll() is None:
                try:
                    self._request_locked({"cmd": "shutdown"}, timeout_sec=3)
                except Exception:
                    pass
            self._kill_locked(kill_orphan_office=False)
        finally:
            self._lock.release()


_WARM_CLIENTS: dict[str, _WarmComClient] = {
    "word": _WarmComClient("word"),
    "ppt": _WarmComClient("ppt"),
}


def _shutdown_all_workers() -> None:
    for client in _WARM_CLIENTS.values():
        client.shutdown()


atexit.register(_shutdown_all_workers)


def run_conversion_subprocess(
    input_path: str | Path,
    output_pdf: str | Path,
    engine: str = "auto",
    timeout_sec: int = 160,
) -> dict[str, Any]:
    """Convert to PDF using the lazy warm COM worker first, falling back to LibreOffice."""
    t_start = time.monotonic()
    src = Path(input_path).resolve()
    dst = Path(output_pdf).resolve()
    ext = src.suffix.lower()
    kind = classify_extension(ext)

    if kind == "unknown":
        return {"ok": False, "error": f"不支持的文件格式: {ext}"}

    if detect_encrypted_office_file(src):
        return {
            "ok": False,
            "error": "该文档已加密受保护，暂不支持直接预览，请先解密后再打开。",
            "encrypted": True,
        }

    upstream_warnings: list[str] = []

    use_warm_office = (
        sys.platform == "win32"
        and kind in _WARM_CLIENTS
        and engine in {"auto", "office"}
        and not (engine == "auto" and ext in {".odt", ".odp"})
    )
    if use_warm_office:
        engines = detect_engines()
        can_office = (
            engines["office"]["word"] if kind == "word" else engines["office"]["powerpoint"]
        )
        if can_office:
            try:
                warm_res = _WARM_CLIENTS[kind].convert(
                    src,
                    dst,
                    kind,
                    timeout_sec=min(timeout_sec, 90),
                    skip_encrypt_check=True,
                )
            except Exception as exc:
                warm_res = {"ok": False, "error": str(exc)}

            if warm_res.get("ok") or warm_res.get("encrypted"):
                return warm_res
            if engine == "office":
                return warm_res
            upstream_warnings.append(
                f"Office COM failed: {warm_res.get('error', 'unknown error')}"
            )
            engine = "libreoffice"

    remaining = max(25, int(timeout_sec - (time.monotonic() - t_start)))
    cmd = [
        _preferred_python_exe(),
        str(Path(__file__).resolve()),
        "--input",
        str(src),
        "--output",
        str(dst),
        "--engine",
        engine,
        "--skip-encrypt-check",
        "--timeout",
        str(max(15, remaining - 5)),
    ]
    creationflags = subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0
    job = _Win32JobGuard()
    proc: subprocess.Popen[str] | None = None
    try:
        proc = subprocess.Popen(
            cmd,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding="utf-8",
            errors="replace",
            creationflags=creationflags,
        )
        job.assign(proc)
        try:
            stdout_data, stderr_data = proc.communicate(timeout=remaining)
        except subprocess.TimeoutExpired:
            _kill_process_tree(proc.pid)
            job.close()
            try:
                proc.kill()
            except Exception:
                pass
            return {
                "ok": False,
                "error": f"文档转换超时（超过 {timeout_sec} 秒）。",
                "warnings": upstream_warnings,
            }
    finally:
        job.close()

    raw = (stdout_data or "").strip()
    if raw:
        for line in reversed(raw.splitlines()):
            line = line.strip()
            if line.startswith("{") and line.endswith("}"):
                try:
                    parsed = json.loads(line)
                    if upstream_warnings:
                        parsed["warnings"] = upstream_warnings + list(
                            parsed.get("warnings") or []
                        )
                    return parsed
                except json.JSONDecodeError:
                    pass
    return {
        "ok": False,
        "error": (stderr_data or raw or f"Converter exited with code {proc.returncode}").strip(),
        "warnings": upstream_warnings,
    }


def _main() -> None:
    parser = argparse.ArgumentParser(description="Office-to-PDF high-fidelity converter")
    parser.add_argument("--input", required=True)
    parser.add_argument("--output", required=True)
    parser.add_argument("--engine", default="auto", choices=["auto", "office", "libreoffice"])
    parser.add_argument("--skip-encrypt-check", action="store_true")
    parser.add_argument("--timeout", type=int, default=135)
    args = parser.parse_args()

    result = convert_to_pdf(
        args.input,
        args.output,
        args.engine,
        skip_encrypt_check=args.skip_encrypt_check,
        timeout_sec=args.timeout,
    )
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    print(json.dumps(result, ensure_ascii=False))
    sys.exit(0 if result.get("ok") else 1)


if __name__ == "__main__":
    _main()
