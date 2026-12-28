"""Persistent warm Office COM worker process (MS Office primary + lightweight WPS fallback).

Runs COM strictly on the STA main thread while a daemon thread reads line-delimited
JSON requests from stdin into a Queue. The STA main thread polls the Queue with a
1-second interval so it can pump Windows COM messages and release idle Word/PowerPoint
COM handles safely on the owning STA thread.
"""

from __future__ import annotations

import ctypes
import ctypes.wintypes
import json
import os
import queue
import re
import shlex
import shutil
import site
import struct
import sys
import tempfile
import threading
import time
import zipfile
from pathlib import Path
from typing import Any

# Use site.addsitedir so pywin32.pth executes properly in clean Python environments
SERVER_DIR = Path(__file__).resolve().parent
PLUGIN_ROOT = SERVER_DIR.parent
VENV_SITE = PLUGIN_ROOT / ".venv" / "Lib" / "site-packages"
if VENV_SITE.is_dir():
    site.addsitedir(str(VENV_SITE))

IDLE_RELEASE_SEC = 180  # Release idle COM instances after 3 minutes to save ~150-250 MB RAM
POLL_INTERVAL_SEC = 1.0
OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
MAX_ODF_MANIFEST_BYTES = 512 * 1024

_FREESECT = 0xFFFFFFFF
_ENDOFCHAIN = 0xFFFFFFFE
_FATSECT = 0xFFFFFFFD
_DIFSECT = 0xFFFFFFFC


class EncryptedDocumentError(RuntimeError):
    """Raised when Office COM detects a password-protected document."""


def _ole2_parse_encrypted(file_path: Path, ext: str) -> bool:
    """Parse OLE2 CFBF header, FAT, and directory entries with O(KB) memory.

    Checks exact directory stream names and structured headers instead of scanning raw
    document body bytes (eliminating both false positives and false negatives).
    """
    try:
        file_size = file_path.stat().st_size
        if file_size < 512:
            return False
        with file_path.open("rb") as f:
            header = f.read(512)
            if len(header) < 512 or header[:8] != OLE2_MAGIC:
                return False

            sector_shift = struct.unpack_from("<H", header, 30)[0]
            if sector_shift not in (9, 12):  # 512 or 4096 bytes
                return False
            sec_size = 1 << sector_shift
            mini_shift = struct.unpack_from("<H", header, 32)[0]
            mini_sec_size = 1 << mini_shift if 4 <= mini_shift <= 9 else 64
            first_dir_sec = struct.unpack_from("<I", header, 48)[0]
            mini_cutoff = struct.unpack_from("<I", header, 56)[0] or 4096
            first_mini_fat_sec = struct.unpack_from("<I", header, 60)[0]
            first_difat_sec = struct.unpack_from("<I", header, 68)[0]
            num_difat_secs = min(struct.unpack_from("<I", header, 72)[0], 256)

            def _read_sector(sec_id: int) -> bytes:
                off = (sec_id + 1) * sec_size
                if off < 0 or off >= file_size:
                    return b""
                f.seek(off)
                return f.read(sec_size)

            # Collect FAT sector IDs from header DIFAT (109 entries) + extra DIFAT chain
            fat_sec_ids: list[int] = [
                sid
                for sid in struct.unpack_from("<109I", header, 76)
                if sid < _DIFSECT
            ]
            difat_cur = first_difat_sec
            difat_seen: set[int] = set()
            entries_per_sec = sec_size // 4
            for _ in range(num_difat_secs):
                if difat_cur >= _DIFSECT or difat_cur in difat_seen:
                    break
                difat_seen.add(difat_cur)
                raw_d = _read_sector(difat_cur)
                if len(raw_d) < sec_size:
                    break
                vals = struct.unpack_from(f"<{entries_per_sec}I", raw_d, 0)
                for sid in vals[:-1]:
                    if sid < _DIFSECT:
                        fat_sec_ids.append(sid)
                difat_cur = vals[-1]

            # Load FAT table (capped at 1024 FAT sectors = up to ~64M file sectors)
            fat: list[int] = []
            for fsid in fat_sec_ids[:1024]:
                raw_f = _read_sector(fsid)
                if len(raw_f) < sec_size:
                    break
                fat.extend(struct.unpack_from(f"<{entries_per_sec}I", raw_f, 0))

            def _read_chain(start_sec: int, max_bytes: int) -> bytes:
                out = bytearray()
                cur = start_sec
                seen: set[int] = set()
                while cur < _DIFSECT and cur not in seen and len(out) < max_bytes:
                    seen.add(cur)
                    chunk = _read_sector(cur)
                    if not chunk:
                        break
                    out.extend(chunk)
                    if cur < len(fat):
                        cur = fat[cur]
                    else:
                        break
                return bytes(out[:max_bytes])

            # Walk Directory entries (128 bytes each, capped at 512 directory sectors)
            dir_bytes = _read_chain(first_dir_sec, min(512 * sec_size, 512 * 1024))
            entries: dict[str, tuple[int, int]] = {}
            root_start = _ENDOFCHAIN
            root_size = 0

            for off in range(0, len(dir_bytes) - 127, 128):
                obj_type = dir_bytes[off + 66]
                if obj_type not in (1, 2, 5):  # storage, stream, root
                    continue
                name_len = struct.unpack_from("<H", dir_bytes, off + 64)[0]
                if name_len < 2 or name_len > 64:
                    continue
                try:
                    name = dir_bytes[off : off + name_len - 2].decode("utf-16le", errors="ignore")
                except Exception:
                    continue
                start_sec = struct.unpack_from("<I", dir_bytes, off + 116)[0]
                size_val = struct.unpack_from("<I", dir_bytes, off + 120)[0]
                if obj_type == 5:
                    root_start = start_sec
                    root_size = size_val
                elif obj_type == 2:
                    entries[name] = (start_sec, size_val)

            # 1. Standard encryption streams (OOXML-in-OLE2 & CryptoAPI legacy Office)
            for enc_stream in (
                "EncryptedPackage",
                "EncryptionInfo",
                "EncryptedSummary",
                "CryptSession10",
            ):
                if enc_stream in entries:
                    return True

            if ext not in {".doc", ".ppt", ".pps"}:
                return False

            # Helper to read up to `max_bytes` from either regular FAT or mini-stream
            mini_fat: list[int] | None = None
            mini_stream_cache: bytes | None = None

            def _read_stream_head(start_sec: int, stream_size: int, max_bytes: int) -> bytes:
                nonlocal mini_fat, mini_stream_cache
                want = min(stream_size, max_bytes)
                if want <= 0:
                    return b""
                if stream_size >= mini_cutoff or root_start >= _DIFSECT:
                    return _read_chain(start_sec, want)
                # Read from mini-stream
                if mini_fat is None:
                    mf_raw = _read_chain(first_mini_fat_sec, 64 * 1024)
                    mini_fat = list(struct.unpack_from(f"<{len(mf_raw) // 4}I", mf_raw, 0))
                if mini_stream_cache is None:
                    mini_stream_cache = _read_chain(root_start, min(root_size, 2 * 1024 * 1024))
                out = bytearray()
                cur = start_sec
                seen: set[int] = set()
                while cur < _DIFSECT and cur not in seen and len(out) < want:
                    seen.add(cur)
                    m_off = cur * mini_sec_size
                    if m_off >= len(mini_stream_cache):
                        break
                    out.extend(mini_stream_cache[m_off : m_off + mini_sec_size])
                    cur = mini_fat[cur] if cur < len(mini_fat) else _ENDOFCHAIN
                return bytes(out[:want])

            # 2. Legacy .doc: inspect exact WordDocument stream FIB header (offset 0)
            if ext == ".doc" and "WordDocument" in entries:
                s_sec, s_len = entries["WordDocument"]
                wd_head = _read_stream_head(s_sec, s_len, 32)
                if len(wd_head) >= 12:
                    w_ident = struct.unpack_from("<H", wd_head, 0)[0]
                    flags = struct.unpack_from("<H", wd_head, 10)[0]
                    # 0xA5EC = Word 97-2003 FIB, 0xA5DC = Word 6.0/95 FIB; bit 0x0100 = fEncrypted
                    if w_ident in (0xA5EC, 0xA5DC) and (flags & 0x0100):
                        return True

            # 3. Legacy .ppt / .pps: inspect Current User headerToken (MS-PPT spec)
            if ext in {".ppt", ".pps"}:
                if "Current User" in entries:
                    cu_sec, cu_len = entries["Current User"]
                    cu_head = _read_stream_head(cu_sec, cu_len, 32)
                    # RecordHeader (8 bytes) + size (4 bytes) + headerToken (4 bytes at offset 12)
                    if len(cu_head) >= 16:
                        hdr_token = struct.unpack_from("<I", cu_head, 12)[0]
                        if hdr_token == 0xF3D1C4DF:
                            return True
                        if hdr_token == 0xE391C05F:
                            return False
                elif "PowerPoint Document" in entries:
                    # Fallback only when Current User stream is absent:
                    # Exact CryptSession10Container header (recVer=0xF, recInstance=0x000, recType=0x2F14)
                    pd_sec, pd_len = entries["PowerPoint Document"]
                    pd_head = _read_stream_head(pd_sec, pd_len, 65536)
                    pos = 0
                    while True:
                        idx = pd_head.find(b"\x0f\x00\x14\x2f", pos)
                        if idx == -1:
                            break
                        if idx + 8 <= len(pd_head):
                            rec_len = struct.unpack_from("<I", pd_head, idx + 4)[0]
                            remaining = pd_len - (idx + 8)
                            if 0 < rec_len <= min(remaining, 1024 * 1024):
                                return True
                        pos = idx + 4
    except Exception:
        return False
    return False


def detect_encrypted_office_file(file_path: Path) -> bool:
    """Fast pure-Python check for password-protected Office documents.

    Prevents headless Word/PowerPoint COM from hanging 90s on a hidden password dialog.
    """
    ext = file_path.suffix.lower()
    try:
        with file_path.open("rb") as f:
            head = f.read(16)
    except OSError:
        return False

    if not head:
        return False

    # 1. OLE2 container (encrypted OOXML wrapped in OLE2, or legacy .doc/.ppt/.pps)
    if head.startswith(OLE2_MAGIC) and ext in {
        ".docx",
        ".docm",
        ".pptx",
        ".pptm",
        ".ppsx",
        ".doc",
        ".ppt",
        ".pps",
    }:
        return _ole2_parse_encrypted(file_path, ext)

    # 2. ODF (.odt/.odp) encrypted files declare <manifest:encryption-data> in META-INF/manifest.xml
    if ext in {".odt", ".odp"} and head.startswith(b"PK"):
        try:
            with zipfile.ZipFile(file_path, "r") as zf:
                info = zf.getinfo("META-INF/manifest.xml")
                if info.file_size <= MAX_ODF_MANIFEST_BYTES:
                    manifest = zf.read(info)
                    if b"encryption-data" in manifest:
                        return True
        except Exception:
            pass
    return False


# ---------- Win32 Registry COM ProgID Resolution (64-bit & 32-bit views) ----------
_EXE_BOUNDARY_RE = re.compile(r"(?i)\.exe(?=$|\s|/|-)")


def _extract_local_server_exe(raw_server: str) -> Path | None:
    """Extract real executable path from a COM LocalServer32 string and verify it exists on disk."""
    s = os.path.expandvars(str(raw_server or "").strip())
    if not s:
        return None

    # 1. Quoted path: "C:\Path With Spaces\wps.exe" /arg
    if s.startswith('"'):
        end_quote = s.find('"', 1)
        if end_quote > 1:
            candidate = s[1:end_quote].strip()
            if candidate and os.path.isfile(candidate):
                return Path(candidate)

    # 2. Exact path without arguments
    if os.path.isfile(s):
        return Path(s)

    # 3. Unquoted path with spaces + flags (e.g. C:\Program Files\...\WINWORD.EXE /Automation)
    for match in _EXE_BOUNDARY_RE.finditer(s):
        candidate = s[: match.end()].strip().strip('"')
        if candidate and os.path.isfile(candidate):
            return Path(candidate)

    # 4. Fallback token split
    try:
        tokens = shlex.split(s, posix=False)
        if tokens:
            candidate = tokens[0].strip('"')
            if candidate and os.path.isfile(candidate):
                return Path(candidate)
    except ValueError:
        pass
    return None


def _resolve_com_progid_exe(prog_id: str) -> str | None:
    """Resolve COM ProgID across 64-bit & 32-bit registry views and return verified exe basename."""
    if sys.platform != "win32":
        return None
    try:
        import winreg

        views = (
            (winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY)
            if struct.calcsize("P") == 8
            else (winreg.KEY_WOW64_32KEY, winreg.KEY_WOW64_64KEY)
        )

        clsids: list[str] = []
        for view in views:
            try:
                with winreg.OpenKey(
                    winreg.HKEY_CLASSES_ROOT,
                    f"{prog_id}\\CLSID",
                    0,
                    winreg.KEY_READ | view,
                ) as key:
                    clsid, _ = winreg.QueryValueEx(key, "")
                    clsid_str = str(clsid or "").strip()
                    if clsid_str and clsid_str not in clsids:
                        clsids.append(clsid_str)
            except OSError:
                continue

        for clsid_str in clsids:
            for view in views:
                try:
                    with winreg.OpenKey(
                        winreg.HKEY_CLASSES_ROOT,
                        f"CLSID\\{clsid_str}\\LocalServer32",
                        0,
                        winreg.KEY_READ | view,
                    ) as key:
                        srv, _ = winreg.QueryValueEx(key, "")
                        exe_path = _extract_local_server_exe(str(srv or ""))
                        if exe_path is not None:
                            return exe_path.name.lower()
                except OSError:
                    continue
    except OSError:
        return None
    return None


# ---------- Win32 Process Snapshot Helper (64-bit safe argtypes/restype) ----------
_KERNEL32: Any = None


def _get_kernel32() -> Any:
    global _KERNEL32
    if _KERNEL32 is None and sys.platform == "win32":
        k32 = ctypes.WinDLL("kernel32", use_last_error=True)
        k32.CreateToolhelp32Snapshot.argtypes = [
            ctypes.wintypes.DWORD,
            ctypes.wintypes.DWORD,
        ]
        k32.CreateToolhelp32Snapshot.restype = ctypes.wintypes.HANDLE
        k32.Process32FirstW.argtypes = [ctypes.wintypes.HANDLE, ctypes.c_void_p]
        k32.Process32FirstW.restype = ctypes.wintypes.BOOL
        k32.Process32NextW.argtypes = [ctypes.wintypes.HANDLE, ctypes.c_void_p]
        k32.Process32NextW.restype = ctypes.wintypes.BOOL
        k32.CloseHandle.argtypes = [ctypes.wintypes.HANDLE]
        k32.CloseHandle.restype = ctypes.wintypes.BOOL
        _KERNEL32 = k32
    return _KERNEL32


def _snapshot_pids_by_exe(exe_names: set[str]) -> dict[int, str]:
    """Return {pid: exe_name_lower} currently running matching any lowercase exe name (Win32)."""
    if sys.platform != "win32":
        return {}
    try:
        TH32CS_SNAPPROCESS = 0x00000002

        class PROCESSENTRY32W(ctypes.Structure):
            _fields_ = [
                ("dwSize", ctypes.wintypes.DWORD),
                ("cntUsage", ctypes.wintypes.DWORD),
                ("th32ProcessID", ctypes.wintypes.DWORD),
                ("th32DefaultHeapID", ctypes.c_size_t),
                ("th32ModuleID", ctypes.wintypes.DWORD),
                ("cntThreads", ctypes.wintypes.DWORD),
                ("th32ParentProcessID", ctypes.wintypes.DWORD),
                ("pcPriClassBase", ctypes.c_long),
                ("dwFlags", ctypes.wintypes.DWORD),
                ("szExeFile", ctypes.c_wchar * 260),
            ]

        kernel32 = _get_kernel32()
        if kernel32 is None:
            return {}
        snap = kernel32.CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0)
        invalid_handle = ctypes.c_void_p(-1).value
        if not snap or snap == invalid_handle:
            return {}
        try:
            entry = PROCESSENTRY32W()
            entry.dwSize = ctypes.sizeof(PROCESSENTRY32W)
            procs: dict[int, str] = {}
            if kernel32.Process32FirstW(snap, ctypes.byref(entry)):
                while True:
                    exe_lower = entry.szExeFile.lower()
                    if exe_lower in exe_names:
                        procs[int(entry.th32ProcessID)] = exe_lower
                    if not kernel32.Process32NextW(snap, ctypes.byref(entry)):
                        break
            return procs
        finally:
            kernel32.CloseHandle(snap)
    except Exception:
        return {}


def _emit_pid_marker(kind: str, pid: int, exe_hint: str) -> None:
    """Report newly-spawned owned DCOM PID + real exe to parent converter via stderr."""
    if pid > 0 and exe_hint:
        try:
            sys.stderr.write(f"OFFICE_PID:{kind}:{pid}:{exe_hint}\n")
            sys.stderr.flush()
        except Exception:
            pass


def _emit_pid_clear(kind: str) -> None:
    """Clear tracked DCOM PIDs for `kind` on parent converter after release/retry."""
    try:
        sys.stderr.write(f"OFFICE_PID_CLEAR:{kind}\n")
        sys.stderr.flush()
    except Exception:
        pass


def _safe_word_doc_close(doc: Any) -> None:
    """Close a Word/WPS Document cleanly, falling back from named kwargs to positional/no-arg."""
    for call in (
        lambda: doc.Close(SaveChanges=0),
        lambda: doc.Close(0),
        lambda: doc.Close(),
    ):
        try:
            call()
            return
        except Exception:
            pass


def _safe_word_quit(word: Any) -> None:
    """Quit a Word/WPS Application cleanly, falling back from named kwargs to positional/no-arg."""
    for call in (
        lambda: word.Quit(SaveChanges=0),
        lambda: word.Quit(0),
        lambda: word.Quit(),
    ):
        try:
            call()
            return
        except Exception:
            pass


def _is_password_error(exc: Exception) -> bool:
    msg = str(exc).lower()
    return (
        isinstance(exc, EncryptedDocumentError)
        or "password" in msg
        or "密码" in msg
        or "-2146822880" in msg
        or "-2146823015" in msg
    )


def _is_non_retryable_doc_error(exc: Exception) -> bool:
    msg = str(exc).lower()
    return _is_password_error(exc) or any(
        k in msg
        for k in (
            "corrupt",
            "damaged",
            "损坏",
            "cannot open",
            "无法打开",
            "-2146822492",  # Word file corrupt
            "-2146823114",  # Word unsupported format
        )
    )


class WarmOfficeWorker:
    def __init__(self) -> None:
        self._word: Any = None
        self._word_progid: str = ""
        self._word_is_wps: bool = False
        self._ppt: Any = None
        self._ppt_progid: str = ""
        self._ppt_owned: bool = False
        self._ppt_is_wps: bool = False
        self._last_used: float = time.monotonic()

    def _ensure_word(self) -> tuple[Any, str, bool]:
        import win32com.client

        if self._word is not None:
            try:
                _ = self._word.Version
                return self._word, self._word_progid, self._word_is_wps
            except Exception:
                self._word = None
                self._word_progid = ""
                self._word_is_wps = False
                _emit_pid_clear("word")

        target_exes = {"winword.exe", "wps.exe"}
        before_procs = _snapshot_pids_by_exe(target_exes)

        word = None
        prog_used = ""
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

        after_procs = _snapshot_pids_by_exe(target_exes)
        new_procs = {
            pid: exe for pid, exe in after_procs.items() if pid not in before_procs
        }
        _emit_pid_clear("word")
        for pid, exe_name in sorted(new_procs.items()):
            _emit_pid_marker("word", pid, exe_name)

        resolved_exe = _resolve_com_progid_exe(prog_used)
        is_wps = (
            prog_used != "Word.Application"
            or resolved_exe == "wps.exe"
            or any(exe == "wps.exe" for exe in new_procs.values())
        )

        try:
            word.Visible = False
        except Exception:
            pass
        for attr, val in (
            ("DisplayAlerts", 0),
            ("AutomationSecurity", 3),
            ("ScreenUpdating", False),
        ):
            try:
                setattr(word, attr, val)
            except Exception:
                pass
        for opt_attr, val in (
            ("ConfirmConversions", False),
            ("UpdateLinksAtOpen", False),
        ):
            try:
                setattr(word.Options, opt_attr, val)
            except Exception:
                pass

        self._word = word
        self._word_progid = prog_used
        self._word_is_wps = is_wps
        return word, prog_used, is_wps

    def _ensure_ppt(self) -> tuple[Any, bool, str, bool]:
        import win32com.client

        if self._ppt is not None:
            try:
                _ = self._ppt.Version
                return self._ppt, self._ppt_owned, self._ppt_progid, self._ppt_is_wps
            except Exception:
                self._ppt = None
                self._ppt_owned = False
                self._ppt_progid = ""
                self._ppt_is_wps = False
                _emit_pid_clear("ppt")

        # Try attaching to an existing PowerPoint instance first (single-instance COM app)
        try:
            ppt = win32com.client.GetActiveObject("PowerPoint.Application")
            active_exe = _resolve_com_progid_exe("PowerPoint.Application")
            active_is_wps = active_exe in {"wpp.exe", "wps.exe"}
            self._ppt = ppt
            self._ppt_owned = False
            self._ppt_progid = "PowerPoint.Application"
            self._ppt_is_wps = active_is_wps
            return ppt, False, self._ppt_progid, active_is_wps
        except Exception:
            pass

        # Include wps.exe because KWPP launches 1 wps.exe launcher + 1 wpp.exe host
        target_exes = {"powerpnt.exe", "wpp.exe", "wps.exe"}
        before_procs = _snapshot_pids_by_exe(target_exes)

        ppt = None
        prog_used = ""
        last_exc: Exception | None = None
        for prog_id in ("PowerPoint.Application", "KWPP.Application", "WPP.Application"):
            try:
                ppt = win32com.client.DispatchEx(prog_id)
                prog_used = prog_id
                break
            except Exception as exc:
                last_exc = exc

        if ppt is None:
            raise RuntimeError(f"无法启动 PowerPoint COM: {last_exc}")

        after_procs = _snapshot_pids_by_exe(target_exes)
        new_procs = {
            pid: exe for pid, exe in after_procs.items() if pid not in before_procs
        }
        _emit_pid_clear("ppt")
        for pid, exe_name in sorted(new_procs.items()):
            _emit_pid_marker("ppt", pid, exe_name)

        resolved_exe = _resolve_com_progid_exe(prog_used)
        is_wps = (
            prog_used != "PowerPoint.Application"
            or resolved_exe in {"wpp.exe", "wps.exe"}
            or any(exe in {"wpp.exe", "wps.exe"} for exe in new_procs.values())
        )

        self._ppt = ppt
        self._ppt_owned = True
        self._ppt_progid = prog_used
        self._ppt_is_wps = is_wps
        return ppt, True, prog_used, is_wps

    def convert(
        self,
        input_path: str,
        output_pdf: str,
        kind: str,
        skip_encrypt_check: bool = False,
    ) -> dict[str, Any]:
        t0 = time.perf_counter()
        src = Path(input_path).resolve()
        dst = Path(output_pdf).resolve()
        dst.parent.mkdir(parents=True, exist_ok=True)
        if not src.is_file():
            return {"ok": False, "error": f"找不到文件: {src}"}

        if not skip_encrypt_check and detect_encrypted_office_file(src):
            return {
                "ok": False,
                "error": "该文档已加密受保护，暂不支持直接预览，请先解密后再打开。",
                "encrypted": True,
            }

        self._last_used = time.monotonic()
        with tempfile.TemporaryDirectory(
            prefix="office_warm_", ignore_cleanup_errors=True
        ) as tmp:
            tmp_dir = Path(tmp)
            temp_src = tmp_dir / f"source{src.suffix.lower()}"
            temp_pdf = tmp_dir / "output.pdf"

            for copy_attempt in range(3):
                try:
                    shutil.copy2(src, temp_src)
                    break
                except PermissionError:
                    if copy_attempt == 2:
                        raise
                    time.sleep(0.3)

            if kind == "word":
                engine_used = self._convert_word(temp_src, temp_pdf)
            elif kind == "ppt":
                engine_used = self._convert_ppt(temp_src, temp_pdf)
            else:
                return {"ok": False, "error": f"Unsupported kind: {kind}"}

            if not temp_pdf.is_file() or temp_pdf.stat().st_size == 0:
                return {"ok": False, "error": "Office COM produced an empty PDF."}

            tmp_dst = dst.with_suffix(".pdf.tmp")
            shutil.copy2(temp_pdf, tmp_dst)
            tmp_dst.replace(dst)

        self._last_used = time.monotonic()
        return {
            "ok": True,
            "engine_used": engine_used,
            "elapsed_ms": int((time.perf_counter() - t0) * 1000),
            "warnings": [],
        }

    def _convert_word(self, temp_src: Path, temp_pdf: Path) -> str:
        import pywintypes

        last_err: Exception | None = None
        for attempt in range(2):
            doc = None
            try:
                word, _prog_id, is_wps = self._ensure_word()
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
                    # Fallback when WPS rejects MS-only named kwargs
                    is_wps = True
                    self._word_is_wps = True
                    doc = word.Documents.Open(str(temp_src), False, True)

                # ExportFormat=17 (PDF), OptimizeFor=0 (wdExportOptimizeForPrint -> crisp 220-300 DPI images!)
                try:
                    doc.ExportAsFixedFormat(
                        OutputFileName=str(temp_pdf),
                        ExportFormat=17,
                        OpenAfterExport=False,
                        OptimizeFor=0,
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
                    self._word_is_wps = True
                    doc.ExportAsFixedFormat(str(temp_pdf), 17)

                return "wps-office" if is_wps else "microsoft-office"
            except Exception as exc:
                if _is_password_error(exc):
                    raise EncryptedDocumentError(
                        "该 Word 文档已加密受保护，暂不支持直接预览。"
                    ) from exc
                last_err = exc
                if doc is not None:
                    _safe_word_doc_close(doc)
                    doc = None
                if _is_non_retryable_doc_error(exc) or attempt == 1:
                    raise
                self._release_word()
            finally:
                if doc is not None:
                    _safe_word_doc_close(doc)
                    doc = None
        if last_err:
            raise last_err
        return "microsoft-office"

    def _convert_ppt(self, temp_src: Path, temp_pdf: Path) -> str:
        import pywintypes

        last_err: Exception | None = None
        for attempt in range(2):
            prev_alerts = None
            prev_sec = None
            ppt = None
            pres = None
            try:
                ppt, _owned, _prog_id, is_wps = self._ensure_ppt()

                # Always save & restore settings (protects users who open a deck into our owned instance)
                try:
                    prev_alerts = ppt.DisplayAlerts
                except Exception:
                    pass
                try:
                    prev_sec = ppt.AutomationSecurity
                except Exception:
                    pass
                try:
                    ppt.DisplayAlerts = 1  # ppAlertsNone
                except Exception:
                    pass
                try:
                    ppt.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
                except Exception:
                    pass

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
                    self._ppt_is_wps = True
                    pres = ppt.Presentations.Open(str(temp_src), True, True, False)

                # Unhide all slides in the temp copy so PDF page numbers match true slide numbers
                # and all-hidden decks export cleanly instead of crashing.
                try:
                    for slide in pres.Slides:
                        try:
                            slide.SlideShowTransition.Hidden = 0
                        except Exception:
                            pass
                except Exception:
                    pass

                # 32 = ppSaveAsPDF
                pres.SaveAs(str(temp_pdf), 32)
                try:
                    pres.Saved = -1  # Prevent any dirty-save prompt on Close()
                except Exception:
                    pass
                return "wps-office" if is_wps else "microsoft-office"
            except Exception as exc:
                if _is_password_error(exc):
                    raise EncryptedDocumentError(
                        "该 PowerPoint 文档已加密受保护，暂不支持直接预览。"
                    ) from exc
                last_err = exc
                # CRITICAL: close `pres` BEFORE `_release_ppt()` so Presentations.Count reaches 0
                if pres is not None:
                    try:
                        pres.Saved = -1
                    except Exception:
                        pass
                    try:
                        pres.Close()
                    except Exception:
                        pass
                    pres = None
                if _is_non_retryable_doc_error(exc) or attempt == 1:
                    raise
                self._release_ppt()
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
                    pres = None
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
        if last_err:
            raise last_err
        return "microsoft-office"

    def _release_word(self) -> None:
        if self._word is not None:
            _safe_word_quit(self._word)
            self._word = None
            self._word_progid = ""
            self._word_is_wps = False
            _emit_pid_clear("word")

    def _release_ppt(self) -> None:
        if self._ppt is not None:
            try:
                is_visible = False
                try:
                    is_visible = bool(self._ppt.Visible)
                except Exception:
                    pass
                if self._ppt_owned and not is_visible and self._ppt.Presentations.Count == 0:
                    self._ppt.Quit()
            except Exception:
                pass
            self._ppt = None
            self._ppt_owned = False
            self._ppt_progid = ""
            self._ppt_is_wps = False
            _emit_pid_clear("ppt")

    def release_all(self) -> None:
        self._release_word()
        self._release_ppt()

    def release_if_idle(self) -> None:
        if (self._word is not None or self._ppt is not None) and (
            time.monotonic() - self._last_used >= IDLE_RELEASE_SEC
        ):
            self.release_all()


def main() -> None:
    import pythoncom

    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stdin.reconfigure(encoding="utf-8", errors="replace")

    req_q: queue.Queue[str | None] = queue.Queue()

    def _stdin_reader() -> None:
        try:
            for raw_line in sys.stdin:
                req_q.put(raw_line)
        finally:
            req_q.put(None)

    threading.Thread(target=_stdin_reader, daemon=True, name="com-stdin-reader").start()

    pythoncom.CoInitialize()
    worker = WarmOfficeWorker()
    last_idle_check = time.monotonic()
    try:
        while True:
            try:
                raw_line = req_q.get(timeout=POLL_INTERVAL_SEC)
            except queue.Empty:
                try:
                    pythoncom.PumpWaitingMessages()
                except Exception:
                    pass
                now = time.monotonic()
                if now - last_idle_check >= 30.0:
                    last_idle_check = now
                    worker.release_if_idle()
                continue

            if raw_line is None:
                break

            line = raw_line.strip()
            if not line:
                continue

            try:
                req = json.loads(line)
            except json.JSONDecodeError as exc:
                resp: dict[str, Any] = {"ok": False, "error": f"Invalid JSON: {exc}"}
            else:
                cmd = req.get("cmd")
                if cmd == "ping":
                    worker.release_if_idle()
                    resp = {"ok": True, "pong": True}
                elif cmd == "convert":
                    try:
                        resp = worker.convert(
                            str(req.get("input", "")),
                            str(req.get("output", "")),
                            str(req.get("kind", "")),
                            skip_encrypt_check=bool(req.get("skip_encrypt_check", False)),
                        )
                    except EncryptedDocumentError as exc:
                        resp = {"ok": False, "error": str(exc), "encrypted": True}
                    except Exception as exc:
                        resp = {"ok": False, "error": str(exc)}
                elif cmd == "shutdown":
                    worker.release_all()
                    print(json.dumps({"ok": True}, ensure_ascii=False), flush=True)
                    break
                else:
                    resp = {"ok": False, "error": f"Unknown cmd: {cmd}"}

            print(json.dumps(resp, ensure_ascii=False), flush=True)
    finally:
        worker.release_all()
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
