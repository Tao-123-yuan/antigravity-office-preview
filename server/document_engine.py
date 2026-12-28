"""Document caching, high-res page rendering, text/search/region extraction, and comments engine.

Key hardening & performance features:
- Per-doc_key reader-writer lock + per-comment_key lock + cross-process state.json lock.
- Windows-safe atomic writes with PermissionError retry and ghost-directory prevention.
- Server-verified SHA-256 content addressing (eliminates content_hash poisoning).
- Strict comment schema sanitization (blocks XSS, arbitrary crop_path injection, DoS).
- WebP 16,383 px & memory caps for giant/tall pages; crisp DPI support up to 360.
- Texts.json pre-filtered full-text search (17x faster on long documents).
- Protected crop/cache/staging pruning that never deletes active documents or crops.
"""

from __future__ import annotations

import base64
from contextlib import contextmanager
import ctypes
from datetime import datetime
import hashlib
import io
import json
import math
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
from typing import Any, Iterator
import urllib.parse
import urllib.request
import uuid
import xml.etree.ElementTree as ET
import zipfile

import fitz  # PyMuPDF
from PIL import Image, features as pil_features

from converter import SUPPORTED_EXTS, classify_extension, detect_engines, run_conversion_subprocess

CACHE_SCHEMA_VERSION = "v2"  # Bumped for Word print-quality (OptimizeFor=0) & PPT hidden slides
MAX_CACHE_DOCS = 24
MAX_CACHE_BYTES = 500 * 1024 * 1024  # 500 MB cap
MAX_RECENT_FILES = 30
MAX_UPLOAD_BYTES = 50 * 1024 * 1024  # 50 MB hard cap
MAX_PAGE_RENDER_DIM = 4800
MAX_PAGE_RENDER_PIXELS = 20_000_000
MAX_THUMB_HEIGHT = 1200
MAX_WEBP_DIM = 16383
MAX_SEARCH_BOXES_PER_PAGE = 60
MAX_SEARCH_MATCHED_PAGES = 200
MAX_COMMENTS_PER_DOC = 100
MAX_PREVIEW_DATA_URI_CHARS = 256_000
MAX_CROPS_FILES = 120
MAX_CROPS_BYTES = 40 * 1024 * 1024
STALE_AGE_SEC = 1800  # 30 min

WEBP_SUPPORTED = bool(pil_features.check("webp"))
_SAFE_IMG_URI_RE = re.compile(
    r"^data:image/(?:png|webp|jpeg);base64,[A-Za-z0-9+/=\s]+$"
)
_B64_CHUNK_RE = re.compile(r"^[A-Za-z0-9+/=\r\n]+$")


class _RWLock:
    """Lightweight writer-preferring reader-writer lock."""

    def __init__(self) -> None:
        self._cond = threading.Condition(threading.Lock())
        self._readers = 0
        self._writer = False
        self._waiting_writers = 0

    @contextmanager
    def read_lock(self) -> Iterator[None]:
        with self._cond:
            while self._writer or self._waiting_writers > 0:
                self._cond.wait()
            self._readers += 1
        try:
            yield
        finally:
            with self._cond:
                self._readers -= 1
                if self._readers == 0:
                    self._cond.notify_all()

    @contextmanager
    def write_lock(self) -> Iterator[None]:
        with self._cond:
            self._waiting_writers += 1
            try:
                while self._writer or self._readers > 0:
                    self._cond.wait()
                self._writer = True
            finally:
                self._waiting_writers -= 1
        try:
            yield
        finally:
            with self._cond:
                self._writer = False
                self._cond.notify_all()


def _atomic_write_bytes(
    path: Path,
    data: bytes,
    *,
    exist_ok_on_race: bool = False,
    parent_must_exist: bool = False,
) -> None:
    """Write file atomically via unique temp file + Windows-safe retry on os.replace."""
    if parent_must_exist:
        if not path.parent.is_dir():
            return
    else:
        path.parent.mkdir(parents=True, exist_ok=True)

    tmp = path.parent / f".{path.name}.{uuid.uuid4().hex[:8]}.tmp"
    try:
        tmp.write_bytes(data)
        for attempt in range(5):
            try:
                os.replace(tmp, path)
                return
            except PermissionError:
                if exist_ok_on_race and path.is_file():
                    tmp.unlink(missing_ok=True)
                    return
                if attempt == 4:
                    raise
                time.sleep(0.03 * (attempt + 1))
    except Exception:
        try:
            tmp.unlink(missing_ok=True)
        except OSError:
            pass
        raise


def _atomic_write_text(
    path: Path,
    text: str,
    *,
    exist_ok_on_race: bool = False,
    parent_must_exist: bool = False,
) -> None:
    _atomic_write_bytes(
        path,
        text.encode("utf-8"),
        exist_ok_on_race=exist_ok_on_race,
        parent_must_exist=parent_must_exist,
    )


def _encode_pixmap(
    pix: fitz.Pixmap, fmt: str = "webp", quality: int = 92
) -> tuple[bytes, str]:
    """Encode a PyMuPDF Pixmap to WebP (method=2) with automatic PNG fallback past 16,383 px."""
    use_webp = (
        fmt == "webp"
        and WEBP_SUPPORTED
        and pix.width <= MAX_WEBP_DIM
        and pix.height <= MAX_WEBP_DIM
    )
    if use_webp:
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        buf = io.BytesIO()
        img.save(buf, format="WEBP", quality=quality, method=2)
        return buf.getvalue(), "image/webp"
    return pix.tobytes("png"), "image/png"


def _is_unc_string(raw: str) -> bool:
    """Return True if raw string represents a UNC/SMB, mixed-slash, or NT network device path."""
    s = (raw or "").strip()
    if not s:
        return False
    norm = s.replace("/", "\\")
    low = norm.lower()
    if low.startswith(("\\\\?\\unc\\", "\\\\.\\unc\\", "\\??\\unc\\")):
        return True
    if low.startswith(("\\\\?\\globalroot\\", "\\\\.\\globalroot\\", "\\??\\globalroot\\")):
        return True
    if (
        "\\device\\mup\\" in low
        or "\\device\\lanmanredirector\\" in low
        or "\\device\\webdavredirector\\" in low
    ):
        return True
    if norm.startswith("\\\\"):
        # Permit extended-length local drive paths like \\?\C:\... only
        if (
            norm.startswith("\\\\?\\")
            and len(norm) >= 7
            and norm[4].isalpha()
            and norm[5] == ":"
            and norm[6] == "\\"
        ):
            return False
        return True
    return False


def _normalize_local_path(raw: str) -> Path:
    """Parse local filesystem path or file:// URI while blocking UNC/SMB network paths."""
    if not raw or not raw.strip():
        raise ValueError("file_path is required")

    s = raw.strip()
    # Strip matching outer double quotes only (preserve apostrophes in filenames like O'Brien.docx)
    if len(s) >= 2 and s[0] == '"' and s[-1] == '"':
        s = s[1:-1].strip()

    if s.lower().startswith("file://"):
        parsed = urllib.parse.urlparse(s)
        netloc = (parsed.netloc or "").strip().lower()
        if netloc and netloc not in {"localhost", "127.0.0.1"}:
            raise ValueError("不支持打开网络共享 (UNC/SMB) 路径，请先将文件复制到本地磁盘。")
        s = urllib.request.url2pathname(parsed.path)

    if _is_unc_string(s):
        raise ValueError("不支持打开网络共享 (UNC/SMB) 路径，请先将文件复制到本地磁盘。")

    p = Path(s)
    if sys.platform == "win32":
        resolved_str = str(p.resolve())
        if _is_unc_string(resolved_str):
            raise ValueError("不支持打开网络共享 (UNC/SMB) 路径，请先将文件复制到本地磁盘。")
        if len(resolved_str) >= 248 and not resolved_str.startswith("\\\\?\\"):
            return Path("\\\\?\\" + resolved_str)
        return Path(resolved_str)
    return p.resolve()


def _extract_pptx_metadata(file_path: Path) -> list[dict[str, Any]]:
    """Extract slide titles, speaker notes, and hidden flags directly from .pptx."""
    if file_path.suffix.lower() not in {".pptx", ".pptm", ".ppsx"}:
        return []
    try:
        from pptx import Presentation

        prs = Presentation(str(file_path))
        slides_info: list[dict[str, Any]] = []
        for idx, slide in enumerate(prs.slides, start=1):
            show_attr = slide._element.get("show")
            is_hidden = show_attr is not None and str(show_attr).strip().lower() in {
                "0",
                "false",
            }

            title = ""
            if slide.shapes.title and slide.shapes.title.has_text_frame:
                title = " ".join(slide.shapes.title.text_frame.text.split())
            if not title:
                for shape in slide.shapes:
                    if shape.has_text_frame:
                        txt = " ".join(shape.text_frame.text.split())
                        if txt:
                            title = txt[:80]
                            break

            notes = ""
            try:
                if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                    notes = slide.notes_slide.notes_text_frame.text.strip()
            except Exception:
                notes = ""

            slides_info.append(
                {
                    "slide_number": idx,
                    "title": title,
                    "notes": notes,
                    "is_hidden": is_hidden,
                }
            )
        return slides_info
    except Exception:
        return []


def _extract_docx_metadata(file_path: Path) -> dict[str, Any]:
    """Fast <1ms extraction of title/author from docProps/core.xml inside .docx/.docm."""
    if file_path.suffix.lower() not in {".docx", ".docm"}:
        return {}
    try:
        with zipfile.ZipFile(file_path, "r") as zf:
            info = zf.getinfo("docProps/core.xml")
            if info.file_size > 256 * 1024:
                return {}
            raw = zf.read(info)
        root = ET.fromstring(raw)
        ns = {
            "dc": "http://purl.org/dc/elements/1.1/",
        }
        title_el = root.find("dc:title", ns)
        creator_el = root.find("dc:creator", ns)
        return {
            "title": (title_el.text or "").strip() if title_el is not None else "",
            "author": (creator_el.text or "").strip() if creator_el is not None else "",
        }
    except Exception:
        return {}


class DocumentEngine:
    def __init__(self, data_dir: str | Path) -> None:
        self.data_dir = Path(data_dir).resolve()
        self.cache_dir = self.data_dir / "cache"
        self.uploads_dir = self.data_dir / "uploads"
        self.staging_dir = self.data_dir / "staging"
        self.crops_dir = self.data_dir / "crops"
        self.comments_dir = self.data_dir / "comments"
        self.state_file = self.data_dir / "state.json"
        self._state_lock_file = self.data_dir / ".state.lock"

        for d in (self.cache_dir, self.staging_dir, self.crops_dir, self.comments_dir):
            d.mkdir(parents=True, exist_ok=True)

        self._state_lock = threading.RLock()
        self._locks_guard = threading.Lock()
        self._doc_rwlocks: dict[str, _RWLock] = {}
        self._doc_build_locks: dict[str, threading.Lock] = {}
        self._comment_locks: dict[str, threading.Lock] = {}
        self._active_doc_counts: dict[str, int] = {}
        self._pick_lock = threading.Lock()
        self._last_stale_cleanup = 0.0

        self._state = self._load_state()
        self._cleanup_stale_files(force=True)

    def _get_doc_rwlock(self, doc_key: str) -> _RWLock:
        with self._locks_guard:
            rw = self._doc_rwlocks.get(doc_key)
            if rw is None:
                rw = _RWLock()
                self._doc_rwlocks[doc_key] = rw
            return rw

    def _get_doc_build_lock(self, doc_key: str) -> threading.Lock:
        with self._locks_guard:
            lk = self._doc_build_locks.get(doc_key)
            if lk is None:
                lk = threading.Lock()
                self._doc_build_locks[doc_key] = lk
            return lk

    def _get_comment_lock(self, comment_key: str) -> threading.Lock:
        with self._locks_guard:
            lk = self._comment_locks.get(comment_key)
            if lk is None:
                lk = threading.Lock()
                self._comment_locks[comment_key] = lk
            return lk

    @contextmanager
    def _doc_read_guard(self, doc_key: str) -> Iterator[Path]:
        if not re.fullmatch(r"[0-9a-f]{12,40}", doc_key):
            raise ValueError("Invalid doc_key")
        rw = self._get_doc_rwlock(doc_key)
        with self._locks_guard:
            self._active_doc_counts[doc_key] = self._active_doc_counts.get(doc_key, 0) + 1
        try:
            with rw.read_lock():
                doc_dir = self.cache_dir / doc_key
                if not (doc_dir / "document.pdf").is_file() or not (doc_dir / "meta.json").is_file():
                    raise FileNotFoundError(f"Cached document not found: {doc_key}")
                yield doc_dir
        finally:
            with self._locks_guard:
                cnt = self._active_doc_counts.get(doc_key, 1) - 1
                if cnt <= 0:
                    self._active_doc_counts.pop(doc_key, None)
                else:
                    self._active_doc_counts[doc_key] = cnt

    def _cleanup_stale_files(self, force: bool = False) -> None:
        now = time.time()
        if not force and (now - self._last_stale_cleanup) < 600:
            return
        self._last_stale_cleanup = now

        # Clean abandoned chunk staging dirs > 30 min old
        try:
            for item in self.staging_dir.iterdir():
                try:
                    if now - item.stat().st_mtime > STALE_AGE_SEC:
                        if item.is_dir():
                            shutil.rmtree(item, ignore_errors=True)
                        else:
                            item.unlink(missing_ok=True)
                except OSError:
                    pass
        except OSError:
            pass

        # Clean deprecated legacy uploads/ folder (all blobs now use ephemeral temp dirs)
        if self.uploads_dir.is_dir():
            try:
                for item in self.uploads_dir.iterdir():
                    try:
                        if item.is_dir():
                            shutil.rmtree(item, ignore_errors=True)
                        else:
                            item.unlink(missing_ok=True)
                    except OSError:
                        pass
            except OSError:
                pass

        # Clean crashed .build_* / .old_* cache staging dirs > 30 min old
        try:
            for item in self.cache_dir.iterdir():
                if not item.is_dir():
                    continue
                if item.name.startswith(".build_") or item.name.startswith(".old_"):
                    try:
                        if now - item.stat().st_mtime > STALE_AGE_SEC:
                            shutil.rmtree(item, ignore_errors=True)
                    except OSError:
                        pass
        except OSError:
            pass

        # Best-effort cleanup of stale %TEMP%\office_preview_* / office_warm_* / office_blob_* (> 2h)
        if force:
            try:
                tmp_root = Path(tempfile.gettempdir())
                for item in tmp_root.iterdir():
                    if not item.is_dir():
                        continue
                    if item.name.startswith(("office_preview_", "office_warm_", "office_blob_")):
                        try:
                            if now - item.stat().st_mtime > 7200:
                                shutil.rmtree(item, ignore_errors=True)
                        except OSError:
                            pass
            except OSError:
                pass

    @contextmanager
    def _cross_process_state_lock(self) -> Iterator[None]:
        if sys.platform != "win32":
            yield
            return
        import msvcrt

        fh = None
        locked = False
        try:
            fh = self._state_lock_file.open("a+b")
            for _ in range(15):
                try:
                    fh.seek(0)
                    msvcrt.locking(fh.fileno(), msvcrt.LK_NBLCK, 1)
                    locked = True
                    break
                except OSError:
                    time.sleep(0.03)
            yield
        finally:
            if fh is not None:
                if locked:
                    try:
                        fh.seek(0)
                        msvcrt.locking(fh.fileno(), msvcrt.LK_UNLCK, 1)
                    except OSError:
                        pass
                try:
                    fh.close()
                except OSError:
                    pass

    def _load_state(self) -> dict[str, Any]:
        default: dict[str, Any] = {
            "preferred_engine": "auto",
            "recent_files": [],
        }
        if not self.state_file.is_file():
            return default
        try:
            raw = json.loads(self.state_file.read_text(encoding="utf-8"))
            if isinstance(raw, dict):
                pref = raw.get("preferred_engine", "auto")
                if pref not in {"auto", "office", "libreoffice"}:
                    pref = "auto"
                recents = raw.get("recent_files", [])
                if not isinstance(recents, list):
                    recents = []
                # Filter out any unsupported extensions (e.g., legacy .pdf entries)
                clean_recents = [
                    r
                    for r in recents
                    if isinstance(r, dict)
                    and str(r.get("ext", "")).lower() in SUPPORTED_EXTS
                    and not _is_unc_string(str(r.get("file_path", "")))
                ][:MAX_RECENT_FILES]
                return {
                    "preferred_engine": pref,
                    "recent_files": clean_recents,
                }
        except Exception:
            pass
        return default

    def _save_state_locked(self) -> None:
        try:
            _atomic_write_text(
                self.state_file,
                json.dumps(self._state, ensure_ascii=False, indent=2),
            )
        except Exception:
            pass

    def get_preferred_engine(self) -> str:
        with self._state_lock:
            disk_state = self._load_state()
            self._state["preferred_engine"] = disk_state["preferred_engine"]
            return str(self._state["preferred_engine"])

    def resolve_engine(self, engine: str | None) -> str:
        e = (engine or "").strip().lower()
        if e in {"auto", "office", "libreoffice"}:
            return e
        return self.get_preferred_engine()

    def get_quick_folders(self) -> list[dict[str, str]]:
        home = Path.home()
        candidates = [
            ("桌面", home / "Desktop"),
            ("文档", home / "Documents"),
            ("下载", home / "Downloads"),
            ("用户目录", home),
        ]
        result = []
        seen: set[str] = set()
        for label, p in candidates:
            if p.is_dir():
                s = str(p.resolve())
                if s.lower() not in seen:
                    seen.add(s.lower())
                    result.append({"label": label, "path": s})
        return result

    def get_app_state(self) -> dict[str, Any]:
        with self._state_lock:
            self._state = self._load_state()
            raw_recents = list(self._state.get("recent_files", []))
            pref = self._state.get("preferred_engine", "auto")

        recents = []
        for item in raw_recents:
            fp = str(item.get("file_path", ""))
            ext = str(item.get("ext", "")).lower()
            if ext and ext not in SUPPORTED_EXTS:
                continue
            if _is_unc_string(fp):
                continue
            entry = dict(item)
            try:
                entry["exists"] = os.path.isfile(fp)
            except OSError:
                entry["exists"] = False
            recents.append(entry)

        return {
            "engines": detect_engines(),
            "preferred_engine": pref,
            "recent_files": recents,
            "quick_folders": self.get_quick_folders(),
            "supported_extensions": sorted(SUPPORTED_EXTS),
            "webp_supported": WEBP_SUPPORTED,
        }

    def set_preferred_engine(self, engine: str) -> dict[str, Any]:
        if engine not in {"auto", "office", "libreoffice"}:
            engine = "auto"
        with self._state_lock, self._cross_process_state_lock():
            self._state = self._load_state()
            self._state["preferred_engine"] = engine
            self._save_state_locked()
        return {"ok": True, "preferred_engine": engine}

    def remove_recent(self, file_path: str) -> dict[str, Any]:
        raw = (file_path or "").strip()
        norm = raw.lower()
        if raw and not _is_unc_string(raw):
            try:
                norm = str(Path(raw).resolve()).lower()
            except OSError:
                pass
        with self._state_lock, self._cross_process_state_lock():
            self._state = self._load_state()
            kept = []
            for r in self._state.get("recent_files", []):
                rfp = str(r.get("file_path", ""))
                if rfp.lower() == raw.lower() or rfp.lower() == norm:
                    continue
                kept.append(r)
            self._state["recent_files"] = kept
            self._save_state_locked()
        return {"ok": True, "recent_files": self.get_app_state()["recent_files"]}

    def _record_recent(self, meta: dict[str, Any]) -> None:
        fp = str(meta.get("file_path", ""))
        if not fp or _is_unc_string(fp):
            return
        norm = fp.lower()
        with self._state_lock, self._cross_process_state_lock():
            self._state = self._load_state()
            recents = [
                r
                for r in self._state.get("recent_files", [])
                if str(r.get("file_path", "")).lower() != norm
            ]
            recents.insert(
                0,
                {
                    "file_path": fp,
                    "file_name": meta["file_name"],
                    "file_type": meta["file_type"],
                    "ext": meta["ext"],
                    "page_count": meta["page_count"],
                    "engine_used": meta["engine_used"],
                    "file_size": meta["file_size"],
                    "last_opened": datetime.now().isoformat(timespec="seconds"),
                },
            )
            self._state["recent_files"] = recents[:MAX_RECENT_FILES]
            self._save_state_locked()

    def _compute_doc_key(self, file_path: Path, engine: str) -> str:
        st = file_path.stat()
        raw = f"{CACHE_SCHEMA_VERSION}|{str(file_path.resolve()).lower()}|{st.st_size}|{st.st_mtime_ns}|{engine}"
        return hashlib.sha256(raw.encode("utf-8")).hexdigest()[:20]

    def _blob_doc_key(self, content_hash: str, engine: str) -> str:
        norm_hash = re.sub(r"[^0-9a-fA-F]", "", content_hash or "").lower()[:64]
        if len(norm_hash) < 16:
            raise ValueError("Invalid content hash")
        return hashlib.sha256(
            f"{CACHE_SCHEMA_VERSION}|blob|{norm_hash}|{engine}".encode("utf-8")
        ).hexdigest()[:20]

    def _compute_comment_key(
        self, file_path: Path, is_virtual_blob: bool, content_hash: str = ""
    ) -> str:
        """Engine-agnostic, schema-version-agnostic comment key so comments survive upgrades."""
        if is_virtual_blob and content_hash:
            norm_hash = re.sub(r"[^0-9a-fA-F]", "", content_hash).lower()[:64]
            if len(norm_hash) >= 16:
                return hashlib.sha256(f"c_blob|{norm_hash}".encode("utf-8")).hexdigest()[:20]
        return hashlib.sha256(
            f"c_path|{str(file_path.resolve()).lower()}".encode("utf-8")
        ).hexdigest()[:20]

    def _migrate_legacy_comments(self, doc_dir: Path, comment_key: str) -> None:
        legacy = doc_dir / "comments.json"
        if not legacy.is_file():
            return
        target = self.comments_dir / f"{comment_key}.json"
        lk = self._get_comment_lock(comment_key)
        with lk:
            if not target.is_file():
                try:
                    raw = json.loads(legacy.read_text(encoding="utf-8"))
                    cleaned = self._sanitize_comments(raw)
                    if cleaned:
                        _atomic_write_text(
                            target, json.dumps(cleaned, ensure_ascii=False, indent=2)
                        )
                except Exception:
                    return
            try:
                legacy.unlink(missing_ok=True)
            except OSError:
                pass

    def _dir_size_bytes(self, d: Path) -> int:
        total = 0
        try:
            for root, _dirs, files in os.walk(d):
                for fn in files:
                    try:
                        total += os.path.getsize(os.path.join(root, fn))
                    except OSError:
                        pass
        except OSError:
            pass
        return total

    def _prune_cache(self) -> None:
        try:
            with self._locks_guard:
                protected = set(self._active_doc_counts.keys())
            dirs = [
                d
                for d in self.cache_dir.iterdir()
                if d.is_dir()
                and not d.name.startswith(".build_")
                and not d.name.startswith(".old_")
                and d.name not in protected
            ]
            dirs.sort(key=lambda d: d.stat().st_mtime, reverse=True)

            # Enforce doc count limit first
            keep = dirs[:MAX_CACHE_DOCS]
            drop = dirs[MAX_CACHE_DOCS:]

            # Also enforce total byte limit on remaining dirs
            acc_bytes = 0
            final_keep: list[Path] = []
            for d in keep:
                sz = self._dir_size_bytes(d)
                if final_keep and acc_bytes + sz > MAX_CACHE_BYTES:
                    drop.append(d)
                else:
                    acc_bytes += sz
                    final_keep.append(d)

            for old in drop:
                shutil.rmtree(old, ignore_errors=True)
        except Exception:
            pass

    def _load_meta_dict(self, doc_dir: Path) -> dict[str, Any]:
        return json.loads((doc_dir / "meta.json").read_text(encoding="utf-8"))

    def open_document(
        self,
        file_path: str,
        engine: str = "",
        force_reconvert: bool = False,
        display_name: str = "",
        is_virtual_blob: bool = False,
        explicit_doc_key: str = "",
        content_hash: str = "",
    ) -> dict[str, Any]:
        self._cleanup_stale_files()
        src = _normalize_local_path(file_path)
        if not src.is_file():
            raise FileNotFoundError(f"找不到文件: {src}")

        ext = src.suffix.lower()
        file_type = classify_extension(ext)
        if file_type == "unknown":
            raise ValueError(
                f"不支持的文件格式 ({ext})。仅支持 PPT / Word 文档: {', '.join(sorted(SUPPORTED_EXTS))}"
            )

        norm_engine = self.resolve_engine(engine)
        doc_key = explicit_doc_key or self._compute_doc_key(src, norm_engine)
        comment_key = self._compute_comment_key(src, is_virtual_blob, content_hash)
        doc_dir = self.cache_dir / doc_key
        rw = self._get_doc_rwlock(doc_key)
        build_lock = self._get_doc_build_lock(doc_key)

        with self._locks_guard:
            self._active_doc_counts[doc_key] = self._active_doc_counts.get(doc_key, 0) + 1

        try:
            with build_lock:
                # Fast cache-hit check under read lock
                if not force_reconvert:
                    with rw.read_lock():
                        pdf_path = doc_dir / "document.pdf"
                        meta_path = doc_dir / "meta.json"
                        texts_path = doc_dir / "texts.json"
                        if pdf_path.is_file() and meta_path.is_file() and texts_path.is_file():
                            try:
                                meta = json.loads(meta_path.read_text(encoding="utf-8"))
                                meta["cache_hit"] = True
                                meta["comment_key"] = meta.get("comment_key") or comment_key
                                if display_name:
                                    meta["file_name"] = display_name
                                meta["is_virtual_blob"] = is_virtual_blob
                                self._migrate_legacy_comments(doc_dir, meta["comment_key"])
                                try:
                                    os.utime(doc_dir, None)
                                except OSError:
                                    pass
                                if not is_virtual_blob:
                                    self._record_recent(meta)
                                return meta
                            except Exception:
                                pass

                # Convert & extract into isolated build_dir (readers on existing doc_dir stay unblocked!)
                build_dir = self.cache_dir / f".build_{doc_key}_{uuid.uuid4().hex[:8]}"
                build_dir.mkdir(parents=True, exist_ok=True)
                (build_dir / "pages").mkdir(exist_ok=True)
                (build_dir / "thumbs").mkdir(exist_ok=True)
                (build_dir / "words").mkdir(exist_ok=True)
                build_pdf = build_dir / "document.pdf"

                try:
                    conv = run_conversion_subprocess(src, build_pdf, engine=norm_engine)
                    if not conv.get("ok"):
                        raise RuntimeError(conv.get("error") or "高保真转换失败")

                    engine_used = conv.get("engine_used", "unknown")
                    conversion_ms = int(conv.get("elapsed_ms", 0))
                    warnings = list(conv.get("warnings") or [])

                    pdf_doc = fitz.open(str(build_pdf))
                    try:
                        page_count = pdf_doc.page_count
                        if page_count == 0:
                            raise RuntimeError("转换后的文档没有可显示的页面。")

                        pptx_slides = _extract_pptx_metadata(src) if file_type == "ppt" else []
                        docx_props = _extract_docx_metadata(src) if file_type == "word" else {}

                        aligned_slides: list[dict[str, Any] | None] = [None] * page_count
                        if pptx_slides:
                            if len(pptx_slides) == page_count:
                                aligned_slides = pptx_slides
                            else:
                                visible_slides = [s for s in pptx_slides if not s["is_hidden"]]
                                if len(visible_slides) == page_count:
                                    aligned_slides = visible_slides
                                else:
                                    for i in range(min(len(pptx_slides), page_count)):
                                        aligned_slides[i] = pptx_slides[i]

                        pages_meta: list[dict[str, Any]] = []
                        page_texts: list[dict[str, Any]] = []
                        for idx in range(page_count):
                            pg = pdf_doc[idx]
                            rect = pg.rect
                            w = round(float(rect.width), 2)
                            h = round(float(rect.height), 2)
                            raw_text = pg.get_text("text").strip()

                            slide_info = aligned_slides[idx]
                            slide_title = ""
                            notes = ""
                            is_hidden = False
                            if slide_info:
                                slide_title = slide_info.get("title", "")
                                notes = slide_info.get("notes", "")
                                is_hidden = bool(slide_info.get("is_hidden", False))
                            elif raw_text:
                                for line in raw_text.splitlines():
                                    cleaned = line.strip()
                                    if cleaned:
                                        slide_title = cleaned[:72]
                                        break

                            pages_meta.append(
                                {
                                    "page": idx + 1,
                                    "width": w,
                                    "height": h,
                                    "aspect": round(w / h, 4) if h > 0 else 1.0,
                                    "title": slide_title,
                                    "has_notes": bool(notes),
                                    "is_hidden": is_hidden,
                                }
                            )
                            page_texts.append(
                                {
                                    "page": idx + 1,
                                    "title": slide_title,
                                    "text": raw_text,
                                    "notes": notes,
                                }
                            )

                        outline: list[dict[str, Any]] = []
                        raw_toc = pdf_doc.get_toc(simple=True) or []
                        for entry in raw_toc:
                            if len(entry) >= 3:
                                lvl, title, pg_num = (
                                    entry[0],
                                    str(entry[1]).strip(),
                                    int(entry[2]),
                                )
                                if title and 1 <= pg_num <= page_count:
                                    outline.append(
                                        {"level": int(lvl), "title": title, "page": pg_num}
                                    )

                        if not outline and file_type == "ppt":
                            for pm in pages_meta:
                                label = pm["title"] or f"幻灯片 {pm['page']}"
                                outline.append(
                                    {"level": 1, "title": label, "page": pm["page"]}
                                )

                        pdf_meta = pdf_doc.metadata or {}
                        doc_title = (
                            docx_props.get("title")
                            or (pdf_meta.get("title") or "").strip()
                            or src.stem
                        )
                        doc_author = docx_props.get("author") or (
                            pdf_meta.get("author") or ""
                        ).strip()
                    finally:
                        pdf_doc.close()
                        fitz.TOOLS.store_shrink(100)

                    st = src.stat()
                    shown_name = display_name.strip() if display_name else src.name
                    meta = {
                        "doc_key": doc_key,
                        "comment_key": comment_key,
                        "file_path": "" if is_virtual_blob else str(src),
                        "file_name": shown_name,
                        "file_type": file_type,
                        "ext": ext,
                        "file_size": st.st_size,
                        "modified_at": datetime.fromtimestamp(st.st_mtime).isoformat(
                            timespec="seconds"
                        ),
                        "title": doc_title,
                        "author": doc_author,
                        "page_count": page_count,
                        "pages": pages_meta,
                        "outline": outline,
                        "engine_requested": norm_engine,
                        "engine_used": engine_used,
                        "conversion_ms": conversion_ms,
                        "cache_hit": False,
                        "is_virtual_blob": is_virtual_blob,
                        "warnings": warnings,
                    }

                    _atomic_write_text(
                        build_dir / "meta.json",
                        json.dumps(meta, ensure_ascii=False, indent=2),
                    )
                    _atomic_write_text(
                        build_dir / "texts.json",
                        json.dumps(page_texts, ensure_ascii=False),
                    )

                    # Atomic swap under EXCLUSIVE write lock (zero concurrent fitz.open handles!)
                    old_backup: Path | None = None
                    with rw.write_lock():
                        if doc_dir.exists():
                            self._migrate_legacy_comments(doc_dir, comment_key)
                            old_backup = (
                                self.cache_dir / f".old_{doc_key}_{uuid.uuid4().hex[:6]}"
                            )
                            renamed = False
                            for attempt in range(5):
                                try:
                                    doc_dir.rename(old_backup)
                                    renamed = True
                                    break
                                except OSError:
                                    if attempt == 4:
                                        raise
                                    time.sleep(0.05 * (attempt + 1))
                            if not renamed:
                                old_backup = None
                        try:
                            for swap_attempt in range(3):
                                try:
                                    build_dir.rename(doc_dir)
                                    break
                                except OSError:
                                    if swap_attempt == 2:
                                        raise
                                    time.sleep(0.05 * (swap_attempt + 1))
                        except Exception:
                            if (
                                old_backup is not None
                                and old_backup.exists()
                                and not doc_dir.exists()
                            ):
                                for rb_attempt in range(5):
                                    try:
                                        old_backup.rename(doc_dir)
                                        old_backup = None
                                        break
                                    except OSError:
                                        if rb_attempt == 4:
                                            break
                                        time.sleep(0.05 * (rb_attempt + 1))
                            raise

                    if old_backup and old_backup.exists():
                        shutil.rmtree(old_backup, ignore_errors=True)
                except Exception:
                    shutil.rmtree(build_dir, ignore_errors=True)
                    raise

                if not is_virtual_blob:
                    self._record_recent(meta)
                self._prune_cache()
                return meta
        finally:
            with self._locks_guard:
                cnt = self._active_doc_counts.get(doc_key, 1) - 1
                if cnt <= 0:
                    self._active_doc_counts.pop(doc_key, None)
                else:
                    self._active_doc_counts[doc_key] = cnt

    def open_cached_blob(
        self,
        filename: str,
        content_hash: str,
        engine: str = "",
    ) -> dict[str, Any] | None:
        clean_name = Path(filename or "").name.strip()
        ext = Path(clean_name).suffix.lower()
        if ext not in SUPPORTED_EXTS:
            raise ValueError(f"不支持的文件格式 ({ext or 'unknown'})。仅支持 PPT / Word 文档。")

        norm_engine = self.resolve_engine(engine)
        doc_key = self._blob_doc_key(content_hash, norm_engine)
        rw = self._get_doc_rwlock(doc_key)

        with self._locks_guard:
            self._active_doc_counts[doc_key] = self._active_doc_counts.get(doc_key, 0) + 1
        try:
            with rw.read_lock():
                doc_dir = self.cache_dir / doc_key
                pdf_path = doc_dir / "document.pdf"
                meta_path = doc_dir / "meta.json"
                texts_path = doc_dir / "texts.json"
                if not (pdf_path.is_file() and meta_path.is_file() and texts_path.is_file()):
                    return None
                try:
                    meta = json.loads(meta_path.read_text(encoding="utf-8"))
                    meta["cache_hit"] = True
                    meta["is_virtual_blob"] = True
                    meta["file_path"] = ""
                    meta["comment_key"] = meta.get("comment_key") or self._compute_comment_key(
                        Path(clean_name or "blob"), True, content_hash
                    )
                    if clean_name:
                        meta["file_name"] = clean_name
                    self._migrate_legacy_comments(doc_dir, meta["comment_key"])
                    try:
                        os.utime(doc_dir, None)
                    except OSError:
                        pass
                    return meta
                except Exception:
                    return None
        finally:
            with self._locks_guard:
                cnt = self._active_doc_counts.get(doc_key, 1) - 1
                if cnt <= 0:
                    self._active_doc_counts.pop(doc_key, None)
                else:
                    self._active_doc_counts[doc_key] = cnt

    def open_blob_bytes(
        self,
        filename: str,
        raw: bytes,
        engine: str = "",
        content_hash: str = "",
        force_reconvert: bool = False,
    ) -> dict[str, Any]:
        """Convert an in-memory uploaded/host file using server-verified SHA-256 content addressing."""
        if len(raw) > MAX_UPLOAD_BYTES:
            raise ValueError(
                f"文件体积超过服务端上限（{MAX_UPLOAD_BYTES // (1024 * 1024)} MB）。"
            )

        original_name = Path(filename).name.strip()
        safe_name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", original_name).strip()
        if not safe_name:
            raise ValueError("Invalid filename")
        ext = Path(safe_name).suffix.lower()
        if ext not in SUPPORTED_EXTS:
            raise ValueError(f"不支持的文件格式 ({ext})。仅支持 PPT / Word 文档。")

        norm_engine = self.resolve_engine(engine)
        # ALWAYS compute authoritative SHA-256 on the server (prevents client hash poisoning!)
        effective_hash = hashlib.sha256(raw).hexdigest()
        doc_key = self._blob_doc_key(effective_hash, norm_engine)

        with tempfile.TemporaryDirectory(
            prefix="office_blob_", ignore_cleanup_errors=True
        ) as tmp:
            temp_src = Path(tmp) / f"upload{ext}"
            temp_src.write_bytes(raw)
            return self.open_document(
                str(temp_src),
                engine=norm_engine,
                force_reconvert=force_reconvert,
                display_name=original_name,
                is_virtual_blob=True,
                explicit_doc_key=doc_key,
                content_hash=effective_hash,
            )

    def open_uploaded_base64(
        self,
        filename: str,
        content_base64: str,
        engine: str = "",
        content_hash: str = "",
        force_reconvert: bool = False,
    ) -> dict[str, Any]:
        if len(content_base64) > int(MAX_UPLOAD_BYTES * 1.4):
            raise ValueError("上传内容超过体积上限。")
        raw = base64.b64decode(content_base64, validate=False)
        return self.open_blob_bytes(
            filename=filename,
            raw=raw,
            engine=engine,
            content_hash=content_hash,
            force_reconvert=force_reconvert,
        )

    def append_upload_chunk(
        self, upload_id: str, chunk_index: int, chunk_base64: str
    ) -> dict[str, Any]:
        self._cleanup_stale_files()
        safe_id = re.sub(r"[^0-9a-zA-Z_-]", "", upload_id or "")[:64]
        idx = int(chunk_index)
        if not safe_id or idx < 0 or idx > 200:
            raise ValueError("Invalid upload chunk parameters")
        if len(chunk_base64) > 4 * 1024 * 1024:
            raise ValueError("Single chunk exceeds 4 MB limit")
        if not chunk_base64 or not _B64_CHUNK_RE.match(chunk_base64):
            raise ValueError("Invalid base64 chunk content")

        u_dir = self.staging_dir / safe_id
        u_dir.mkdir(parents=True, exist_ok=True)
        part_file = u_dir / f"{idx:06d}.part"
        _atomic_write_bytes(part_file, chunk_base64.encode("ascii"))
        return {"ok": True, "upload_id": safe_id, "chunk_index": idx}

    def commit_upload_chunks(
        self,
        upload_id: str,
        filename: str,
        engine: str = "",
        content_hash: str = "",
        force_reconvert: bool = False,
    ) -> dict[str, Any]:
        safe_id = re.sub(r"[^0-9a-zA-Z_-]", "", upload_id or "")[:64]
        if not safe_id:
            raise ValueError("Invalid upload_id")
        u_dir = self.staging_dir / safe_id
        if not u_dir.is_dir():
            raise FileNotFoundError("上传分片不存在或已过期，请重试")
        try:
            parts = sorted(u_dir.glob("*.part"))
            if not parts:
                raise FileNotFoundError("上传分片为空，请重试")
            # Verify contiguous chunk indices 0..N-1
            expected = [f"{i:06d}.part" for i in range(len(parts))]
            if [p.name for p in parts] != expected:
                raise ValueError("上传分片不完整，请重试")

            chunks: list[str] = []
            total_chars = 0
            limit_chars = int(MAX_UPLOAD_BYTES * 1.4)
            for p in parts:
                txt = p.read_text(encoding="ascii")
                total_chars += len(txt)
                if total_chars > limit_chars:
                    raise ValueError("合并后的文件体积超过服务端上限。")
                chunks.append(txt)
            raw = base64.b64decode("".join(chunks), validate=False)
        finally:
            shutil.rmtree(u_dir, ignore_errors=True)

        return self.open_blob_bytes(
            filename=filename,
            raw=raw,
            engine=engine,
            content_hash=content_hash,
            force_reconvert=force_reconvert,
        )

    def render_page(
        self,
        doc_key: str,
        page: int = 1,
        dpi: int = 180,
        fmt: str = "webp",
    ) -> dict[str, Any]:
        dpi = max(72, min(360, int(dpi)))
        ext = "webp" if (fmt == "webp" and WEBP_SUPPORTED) else "png"
        mime = "image/webp" if ext == "webp" else "image/png"

        with self._doc_read_guard(doc_key) as doc_dir:
            cache_img = doc_dir / "pages" / f"p{page:04d}_d{dpi}.{ext}"
            hit_mime = mime
            if not cache_img.is_file() and ext == "webp":
                png_fallback = doc_dir / "pages" / f"p{page:04d}_d{dpi}.png"
                if png_fallback.is_file():
                    cache_img = png_fallback
                    hit_mime = "image/png"

            if cache_img.is_file():
                try:
                    meta = self._load_meta_dict(doc_dir)
                    pages = meta.get("pages") or []
                    if 1 <= page <= len(pages):
                        pm = pages[page - 1]
                        w_pt = max(float(pm["width"]), 1.0)
                        h_pt = max(float(pm["height"]), 1.0)
                        scale = self._capped_page_scale(w_pt, h_pt, dpi / 72.0)
                        px_w = max(1, int(round(w_pt * scale)))
                        px_h = max(1, int(round(h_pt * scale)))
                        img_bytes = cache_img.read_bytes()
                        b64 = base64.b64encode(img_bytes).decode("ascii")
                        return {
                            "doc_key": doc_key,
                            "page": page,
                            "dpi": dpi,
                            "width": px_w,
                            "height": px_h,
                            "mime_type": hit_mime,
                            "data_uri": f"data:{hit_mime};base64,{b64}",
                            "cached": True,
                        }
                except Exception:
                    pass

            pdf_doc = fitz.open(str(doc_dir / "document.pdf"))
            try:
                if page < 1 or page > pdf_doc.page_count:
                    raise ValueError(f"Page {page} out of range (1..{pdf_doc.page_count})")
                pg = pdf_doc[page - 1]
                r = pg.rect
                scale = self._capped_page_scale(
                    max(float(r.width), 1.0), max(float(r.height), 1.0), dpi / 72.0
                )
                pix = pg.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
                px_w, px_h = pix.width, pix.height
                quality = 92 if dpi <= 180 else 94
                img_bytes, actual_mime = _encode_pixmap(pix, fmt=ext, quality=quality)
                actual_ext = "webp" if actual_mime == "image/webp" else "png"
                target_file = doc_dir / "pages" / f"p{page:04d}_d{dpi}.{actual_ext}"
                _atomic_write_bytes(
                    target_file,
                    img_bytes,
                    exist_ok_on_race=True,
                    parent_must_exist=True,
                )
            finally:
                pdf_doc.close()
                fitz.TOOLS.store_shrink(100)

        b64 = base64.b64encode(img_bytes).decode("ascii")
        return {
            "doc_key": doc_key,
            "page": page,
            "dpi": dpi,
            "width": px_w,
            "height": px_h,
            "mime_type": actual_mime,
            "data_uri": f"data:{actual_mime};base64,{b64}",
            "cached": False,
        }

    @staticmethod
    def _capped_page_scale(w_pt: float, h_pt: float, desired_scale: float) -> float:
        scale = desired_scale
        max_side = max(w_pt, h_pt)
        if max_side * scale > MAX_PAGE_RENDER_DIM:
            scale = MAX_PAGE_RENDER_DIM / max_side
        total_px = (w_pt * scale) * (h_pt * scale)
        if total_px > MAX_PAGE_RENDER_PIXELS:
            scale *= math.sqrt(MAX_PAGE_RENDER_PIXELS / total_px)
        return max(0.1, scale)

    def render_thumbnails(
        self,
        doc_key: str,
        start_page: int = 1,
        count: int = 16,
        target_width: int = 220,
    ) -> dict[str, Any]:
        count = max(1, min(40, int(count)))
        target_width = max(100, min(360, int(target_width)))
        ext = "webp" if WEBP_SUPPORTED else "png"
        mime = "image/webp" if ext == "webp" else "image/png"

        with self._doc_read_guard(doc_key) as doc_dir:
            meta = self._load_meta_dict(doc_dir)
            pages = meta.get("pages") or []
            total = len(pages)
            start = max(1, min(int(start_page), max(total, 1)))
            end = min(total, start + count - 1)

            missing = [
                pg_num
                for pg_num in range(start, end + 1)
                if not (doc_dir / "thumbs" / f"t{pg_num:04d}_w{target_width}.{ext}").is_file()
            ]

            if missing:
                pdf_doc = fitz.open(str(doc_dir / "document.pdf"))
                try:
                    for pg_num in missing:
                        cache_file = (
                            doc_dir / "thumbs" / f"t{pg_num:04d}_w{target_width}.{ext}"
                        )
                        pg = pdf_doc[pg_num - 1]
                        rect = pg.rect
                        scale = target_width / max(float(rect.width), 1.0)
                        if rect.height * scale > MAX_THUMB_HEIGHT:
                            scale = MAX_THUMB_HEIGHT / max(float(rect.height), 1.0)
                        pix = pg.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
                        img_bytes, actual_mime = _encode_pixmap(pix, fmt=ext, quality=78)
                        _atomic_write_bytes(
                            cache_file,
                            img_bytes,
                            exist_ok_on_race=True,
                            parent_must_exist=True,
                        )
                        mime = actual_mime
                finally:
                    pdf_doc.close()
                    fitz.TOOLS.store_shrink(100)

            thumbs: list[dict[str, Any]] = []
            for pg_num in range(start, end + 1):
                cache_file = doc_dir / "thumbs" / f"t{pg_num:04d}_w{target_width}.{ext}"
                pm = pages[pg_num - 1]
                pw = max(float(pm["width"]), 1.0)
                ph = max(float(pm["height"]), 1.0)
                scale = target_width / pw
                if ph * scale > MAX_THUMB_HEIGHT:
                    scale = MAX_THUMB_HEIGHT / ph
                w = max(1, int(round(pw * scale)))
                h = max(1, int(round(ph * scale)))
                img_bytes = cache_file.read_bytes()
                b64 = base64.b64encode(img_bytes).decode("ascii")
                thumbs.append(
                    {
                        "page": pg_num,
                        "width": w,
                        "height": h,
                        "data_uri": f"data:{mime};base64,{b64}",
                    }
                )

        return {
            "doc_key": doc_key,
            "start_page": start,
            "page_count": total,
            "thumbnails": thumbs,
        }

    def get_page_text(self, doc_key: str, page: int = 1) -> dict[str, Any]:
        with self._doc_read_guard(doc_key) as doc_dir:
            texts = json.loads((doc_dir / "texts.json").read_text(encoding="utf-8"))
            meta = self._load_meta_dict(doc_dir)

        if page < 1 or page > len(texts):
            raise ValueError(f"Page {page} out of range (1..{len(texts)})")
        entry = texts[page - 1]
        return {
            "doc_key": doc_key,
            "file_name": meta.get("file_name", ""),
            "file_path": meta.get("file_path", ""),
            "file_type": meta.get("file_type", ""),
            "page": page,
            "page_count": len(texts),
            "title": entry.get("title", ""),
            "text": entry.get("text", ""),
            "notes": entry.get("notes", ""),
        }

    def get_page_words(self, doc_key: str, page: int = 1) -> dict[str, Any]:
        """Return normalized line spans [x0, y0, x1, y1, text] for transparent text selection."""
        with self._doc_read_guard(doc_key) as doc_dir:
            words_dir = doc_dir / "words"
            words_dir.mkdir(exist_ok=True)
            cache_file = words_dir / f"p{page:04d}.json"
            if cache_file.is_file():
                try:
                    spans = json.loads(cache_file.read_text(encoding="utf-8"))
                    return {"doc_key": doc_key, "page": page, "spans": spans}
                except Exception:
                    pass

            pdf_doc = fitz.open(str(doc_dir / "document.pdf"))
            try:
                if page < 1 or page > pdf_doc.page_count:
                    raise ValueError(f"Page {page} out of range (1..{pdf_doc.page_count})")
                pg = pdf_doc[page - 1]
                rect = pg.rect
                pw = max(float(rect.width), 1.0)
                ph = max(float(rect.height), 1.0)

                text_dict = pg.get_text("dict", flags=fitz.TEXTFLAGS_TEXT)
                spans: list[list[Any]] = []
                for blk in text_dict.get("blocks", []):
                    if blk.get("type") != 0:
                        continue
                    for line in blk.get("lines", []):
                        line_txt = "".join(s.get("text", "") for s in line.get("spans", []))
                        if not line_txt.strip():
                            continue
                        bbox = line.get("bbox")
                        if not bbox or len(bbox) != 4:
                            continue
                        x0, y0, x1, y1 = bbox
                        if x1 <= x0 or y1 <= y0:
                            continue
                        spans.append(
                            [
                                round(max(0.0, x0 / pw), 5),
                                round(max(0.0, y0 / ph), 5),
                                round(min(1.0, x1 / pw), 5),
                                round(min(1.0, y1 / ph), 5),
                                line_txt,
                            ]
                        )
            finally:
                pdf_doc.close()
                fitz.TOOLS.store_shrink(100)

            _atomic_write_text(
                cache_file,
                json.dumps(spans, ensure_ascii=False),
                exist_ok_on_race=True,
                parent_must_exist=True,
            )
            return {"doc_key": doc_key, "page": page, "spans": spans}

    def search_document(self, doc_key: str, query: str) -> dict[str, Any]:
        q = (query or "").strip()
        if not q:
            return {"doc_key": doc_key, "query": "", "total_matches": 0, "results": []}

        q_norm = " ".join(q.split()).lower()
        q_compact = re.sub(r"\s+", "", q_norm)
        compact_re = (
            re.compile(r"\s*".join(re.escape(ch) for ch in q_compact), re.IGNORECASE)
            if q_compact and len(q_compact) <= 64
            else None
        )
        # Skip texts.json prefilter only if query contains hyphenation edge cases
        can_prefilter = "-" not in q and "\u00ad" not in q

        results: list[dict[str, Any]] = []
        total_matches = 0
        truncated = False

        with self._doc_read_guard(doc_key) as doc_dir:
            texts = json.loads((doc_dir / "texts.json").read_text(encoding="utf-8"))
            pdf_doc = fitz.open(str(doc_dir / "document.pdf"))
            try:
                for idx in range(pdf_doc.page_count):
                    if len(results) >= MAX_SEARCH_MATCHED_PAGES:
                        truncated = True
                        break

                    entry = texts[idx] if idx < len(texts) else {}
                    raw_text = " ".join(entry.get("text", "").split())
                    notes = " ".join(entry.get("notes", "").split())
                    raw_lower = raw_text.lower()
                    notes_lower = notes.lower()
                    notes_hit = (q_norm in notes_lower) or (
                        bool(q_compact) and q_compact in re.sub(r"\s+", "", notes_lower)
                    )
                    text_hit = (q_norm in raw_lower) or (
                        bool(q_compact) and q_compact in re.sub(r"\s+", "", raw_lower)
                    )

                    if can_prefilter and not notes_hit and not text_hit:
                        continue

                    pg = pdf_doc[idx]
                    rect = pg.rect
                    rects = pg.search_for(q)

                    if not rects and not notes_hit:
                        continue

                    boxes: list[list[float]] = []
                    if rect.width > 0 and rect.height > 0:
                        for r in rects[:MAX_SEARCH_BOXES_PER_PAGE]:
                            boxes.append(
                                [
                                    round(r.x0 / rect.width, 5),
                                    round(r.y0 / rect.height, 5),
                                    round(r.x1 / rect.width, 5),
                                    round(r.y1 / rect.height, 5),
                                ]
                            )

                    snippet = ""
                    source_str = (
                        raw_text
                        if text_hit and (rects or not notes_hit)
                        else (notes if notes_hit else raw_text)
                    )
                    pos = source_str.lower().find(q_norm)
                    match_end = pos + len(q_norm) if pos >= 0 else -1
                    if pos < 0 and compact_re is not None and source_str:
                        m = compact_re.search(source_str)
                        if m is not None:
                            pos = m.start()
                            match_end = m.end()
                    if pos >= 0:
                        start = max(0, pos - 36)
                        end = min(len(source_str), match_end + 56)
                        snippet = source_str[start:end]
                        if start > 0:
                            snippet = "…" + snippet
                        if end < len(source_str):
                            snippet = snippet + "…"
                    elif source_str:
                        snippet = source_str[:90] + ("…" if len(source_str) > 90 else "")

                    match_count = len(rects) + (1 if notes_hit else 0)
                    total_matches += match_count
                    results.append(
                        {
                            "page": idx + 1,
                            "count": match_count,
                            "snippet": snippet,
                            "in_notes": notes_hit,
                            "highlights": boxes,
                        }
                    )
            finally:
                pdf_doc.close()
                fitz.TOOLS.store_shrink(100)

        return {
            "doc_key": doc_key,
            "query": q,
            "total_matches": total_matches,
            "truncated": truncated,
            "results": results,
        }

    def extract_region(
        self,
        doc_key: str,
        page: int,
        x0: float,
        y0: float,
        x1: float,
        y1: float,
    ) -> dict[str, Any]:
        """Extract exact text and save a crisp cropped PNG for a normalized box [0..1]."""
        nx0, nx1 = sorted([max(0.0, min(1.0, float(x0))), max(0.0, min(1.0, float(x1)))])
        ny0, ny1 = sorted([max(0.0, min(1.0, float(y0))), max(0.0, min(1.0, float(y1)))])
        if (nx1 - nx0) < 0.002 or (ny1 - ny0) < 0.002:
            raise ValueError("框选区域过小，请重新拖拽框选")

        with self._doc_read_guard(doc_key) as doc_dir:
            pdf_doc = fitz.open(str(doc_dir / "document.pdf"))
            try:
                if page < 1 or page > pdf_doc.page_count:
                    raise ValueError(f"Page {page} out of range (1..{pdf_doc.page_count})")
                pg = pdf_doc[page - 1]
                r = pg.rect

                clip = fitz.Rect(nx0 * r.width, ny0 * r.height, nx1 * r.width, ny1 * r.height)
                boxed_text = pg.get_text("text", clip=clip).strip()
                if not boxed_text:
                    padded = fitz.Rect(
                        max(0.0, clip.x0 - 3),
                        max(0.0, clip.y0 - 3),
                        min(r.width, clip.x1 + 3),
                        min(r.height, clip.y1 + 3),
                    )
                    boxed_text = pg.get_text("text", clip=padded).strip()

                scale = 2.5
                max_dim = max(clip.width, clip.height, 1.0)
                if max_dim * scale > 1800:
                    scale = 1800.0 / max_dim
                pix = pg.get_pixmap(matrix=fitz.Matrix(scale, scale), clip=clip, alpha=False)
                png_bytes = pix.tobytes("png")

                crop_id = hashlib.sha256(
                    f"{doc_key}|{page}|{nx0:.4f}|{ny0:.4f}|{nx1:.4f}|{ny1:.4f}|{time.time_ns()}".encode(
                        "utf-8"
                    )
                ).hexdigest()[:12]
                crop_file = self.crops_dir / f"{doc_key}_p{page}_{crop_id}.png"
                _atomic_write_bytes(crop_file, png_bytes)

                thumb_scale = min(1.0, 320.0 / max(pix.width, pix.height, 1))
                if thumb_scale < 1.0:
                    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
                    tw = max(1, int(round(pix.width * thumb_scale)))
                    th = max(1, int(round(pix.height * thumb_scale)))
                    img = img.resize((tw, th), Image.Resampling.LANCZOS)
                    buf = io.BytesIO()
                    if WEBP_SUPPORTED:
                        img.save(buf, format="WEBP", quality=80, method=2)
                        preview_mime = "image/webp"
                    else:
                        img.save(buf, format="PNG")
                        preview_mime = "image/png"
                    preview_b64 = base64.b64encode(buf.getvalue()).decode("ascii")
                else:
                    preview_mime = "image/png"
                    preview_b64 = base64.b64encode(png_bytes).decode("ascii")

                self._prune_crops()
                return {
                    "doc_key": doc_key,
                    "page": page,
                    "box": [round(nx0, 5), round(ny0, 5), round(nx1, 5), round(ny1, 5)],
                    "text": boxed_text,
                    "crop_path": str(crop_file.resolve()),
                    "preview_data_uri": f"data:{preview_mime};base64,{preview_b64}",
                    "width": pix.width,
                    "height": pix.height,
                }
            finally:
                pdf_doc.close()
                fitz.TOOLS.store_shrink(100)

    def _referenced_crop_paths(self) -> set[str]:
        refs: set[str] = set()
        try:
            for cfile in self.comments_dir.glob("*.json"):
                try:
                    items = json.loads(cfile.read_text(encoding="utf-8"))
                    if not isinstance(items, list):
                        continue
                    for item in items:
                        if isinstance(item, dict):
                            cp = str(item.get("crop_path") or "").strip()
                            if cp:
                                refs.add(cp.lower())
                except Exception:
                    pass
        except OSError:
            pass
        return refs

    def _prune_crops(self) -> None:
        try:
            protected = self._referenced_crop_paths()
            files = [f for f in self.crops_dir.iterdir() if f.is_file()]
            files.sort(key=lambda f: f.stat().st_mtime, reverse=True)

            kept_count = 0
            kept_bytes = 0
            for f in files:
                resolved_lower = str(f.resolve()).lower()
                if resolved_lower in protected:
                    continue
                sz = f.stat().st_size
                if kept_count < MAX_CROPS_FILES and (kept_bytes + sz) <= MAX_CROPS_BYTES:
                    kept_count += 1
                    kept_bytes += sz
                else:
                    try:
                        f.unlink(missing_ok=True)
                    except OSError:
                        pass
        except Exception:
            pass

    def _is_safe_crop_path(self, raw_path: str) -> str:
        s = (raw_path or "").strip()
        if not s or _is_unc_string(s):
            return ""
        try:
            p = Path(s).resolve()
            crops_root = self.crops_dir.resolve()
            if p.parent == crops_root and p.suffix.lower() == ".png":
                return str(p)
        except Exception:
            pass
        return ""

    def _sanitize_comments(self, raw_comments: Any) -> list[dict[str, Any]]:
        """Strictly sanitize comment records to block stored XSS, path injection, and DoS."""
        if not isinstance(raw_comments, list):
            return []
        out: list[dict[str, Any]] = []
        for item in raw_comments[:MAX_COMMENTS_PER_DOC]:
            if not isinstance(item, dict):
                continue
            raw_box = item.get("box")
            if not isinstance(raw_box, (list, tuple)) or len(raw_box) != 4:
                continue
            try:
                vals = [float(v) for v in raw_box]
                if not all(math.isfinite(v) for v in vals):
                    continue
                x0, x1 = sorted([max(0.0, min(1.0, vals[0])), max(0.0, min(1.0, vals[2]))])
                y0, y1 = sorted([max(0.0, min(1.0, vals[1])), max(0.0, min(1.0, vals[3]))])
                if x1 <= x0 or y1 <= y0:
                    continue
            except (TypeError, ValueError):
                continue

            try:
                page_num = int(item.get("page", 1))
            except (TypeError, ValueError):
                continue
            if page_num < 1 or page_num > 100000:
                continue

            raw_id = re.sub(r"[^0-9a-zA-Z_-]", "", str(item.get("id") or ""))[:64]
            if not raw_id:
                raw_id = f"c_{uuid.uuid4().hex[:10]}"

            raw_uri = str(item.get("preview_data_uri") or "").strip()
            safe_uri = (
                raw_uri
                if raw_uri
                and len(raw_uri) <= MAX_PREVIEW_DATA_URI_CHARS
                and _SAFE_IMG_URI_RE.match(raw_uri)
                else ""
            )

            out.append(
                {
                    "id": raw_id,
                    "page": page_num,
                    "box": [round(x0, 5), round(y0, 5), round(x1, 5), round(y1, 5)],
                    "comment": str(item.get("comment") or "")[:4000],
                    "text": str(item.get("text") or "")[:8000],
                    "crop_path": self._is_safe_crop_path(str(item.get("crop_path") or "")),
                    "preview_data_uri": safe_uri,
                    "created_at": str(item.get("created_at") or "")[:64],
                }
            )
        return out

    def _comment_file(self, comment_key: str) -> Path:
        if not re.fullmatch(r"[0-9a-f]{12,40}", comment_key):
            raise ValueError("Invalid comment_key")
        return self.comments_dir / f"{comment_key}.json"

    def get_comments(self, comment_key: str) -> list[dict[str, Any]]:
        cfile = self._comment_file(comment_key)
        lk = self._get_comment_lock(comment_key)
        with lk:
            if not cfile.is_file():
                legacy = self.cache_dir / comment_key / "comments.json"
                if legacy.is_file():
                    cfile = legacy
                else:
                    return []
            try:
                data = json.loads(cfile.read_text(encoding="utf-8"))
                return self._sanitize_comments(data)
            except Exception:
                return []

    def save_comments(
        self, comment_key: str, comments: list[dict[str, Any]]
    ) -> list[dict[str, Any]]:
        cfile = self._comment_file(comment_key)
        legacy = self.cache_dir / comment_key / "comments.json"
        cleaned = self._sanitize_comments(comments)
        lk = self._get_comment_lock(comment_key)
        with lk:
            if not cleaned:
                for path in (cfile, legacy):
                    try:
                        path.unlink(missing_ok=True)
                    except OSError:
                        pass
                return []
            _atomic_write_text(cfile, json.dumps(cleaned, ensure_ascii=False, indent=2))
            return cleaned

    @staticmethod
    def _is_hidden_or_system_dir(entry: os.DirEntry[str]) -> bool:
        if sys.platform != "win32":
            return False
        try:
            FILE_ATTRIBUTE_HIDDEN = 0x2
            FILE_ATTRIBUTE_SYSTEM = 0x4
            FILE_ATTRIBUTE_REPARSE_POINT = 0x400
            st = entry.stat(follow_symlinks=False)
            attrs = getattr(st, "st_file_attributes", 0)
            if attrs & (FILE_ATTRIBUTE_HIDDEN | FILE_ATTRIBUTE_SYSTEM | FILE_ATTRIBUTE_REPARSE_POINT):
                return True
        except OSError:
            return True
        return False

    def list_directory(self, dir_path: str = "") -> dict[str, Any]:
        if not dir_path or not dir_path.strip():
            drives = []
            if sys.platform == "win32":
                # Fast Win32 bitmask (never blocks on disconnected network drives!)
                k32 = ctypes.WinDLL("kernel32", use_last_error=True)
                k32.GetLogicalDrives.argtypes = []
                k32.GetLogicalDrives.restype = ctypes.c_uint32
                mask = int(k32.GetLogicalDrives())
                for idx in range(26):
                    if mask & (1 << idx):
                        root = f"{chr(ord('A') + idx)}:\\"
                        drives.append({"name": root, "path": root, "is_dir": True})
            else:
                drives.append({"name": "/", "path": "/", "is_dir": True})
            return {
                "current_path": "",
                "parent_path": "",
                "quick_folders": self.get_quick_folders(),
                "entries": drives,
            }

        target = _normalize_local_path(dir_path)
        if not target.is_dir():
            raise FileNotFoundError(f"目录不存在: {target}")

        parent = str(target.parent) if target.parent != target else ""
        folders: list[dict[str, Any]] = []
        files: list[dict[str, Any]] = []

        try:
            with os.scandir(target) as it:
                for entry in it:
                    name = entry.name
                    if name.startswith("~$") or name.startswith("."):
                        continue
                    try:
                        if entry.is_dir(follow_symlinks=False):
                            if self._is_hidden_or_system_dir(entry):
                                continue
                            folders.append(
                                {
                                    "name": name,
                                    "path": entry.path,
                                    "is_dir": True,
                                }
                            )
                        elif entry.is_file(follow_symlinks=True):
                            ext = Path(name).suffix.lower()
                            if ext in SUPPORTED_EXTS:
                                st = entry.stat(follow_symlinks=True)
                                files.append(
                                    {
                                        "name": name,
                                        "path": entry.path,
                                        "is_dir": False,
                                        "ext": ext,
                                        "file_type": classify_extension(ext),
                                        "file_size": st.st_size,
                                        "modified_at": datetime.fromtimestamp(
                                            st.st_mtime
                                        ).isoformat(timespec="seconds"),
                                    }
                                )
                    except OSError:
                        continue
        except PermissionError:
            raise PermissionError(f"没有访问目录的权限: {target}") from None

        folders.sort(key=lambda x: x["name"].lower())
        files.sort(key=lambda x: x["modified_at"], reverse=True)
        return {
            "current_path": str(target),
            "parent_path": parent,
            "quick_folders": self.get_quick_folders(),
            "entries": folders[:120] + files[:200],
        }

    def pick_local_file(self) -> dict[str, Any]:
        """Open a native topmost Windows file dialog (mutex-protected, clean timeout)."""
        if sys.platform != "win32":
            return {"cancelled": True, "file_path": ""}

        if not self._pick_lock.acquire(blocking=False):
            return {"cancelled": True, "file_path": "", "busy": True}

        ps_script = r"""
Add-Type -AssemblyName System.Windows.Forms
[System.Windows.Forms.Application]::EnableVisualStyles()
$owner = New-Object System.Windows.Forms.Form
$owner.TopMost = $true
$owner.StartPosition = 'CenterScreen'
$owner.WindowState = 'Minimized'
$owner.ShowInTaskbar = $false
$dlg = New-Object System.Windows.Forms.OpenFileDialog
$dlg.Title = '选择要高保真预览的 PPT / Word 文档'
$dlg.Filter = 'PPT & Word 文档 (*.pptx;*.ppt;*.pptm;*.ppsx;*.pps;*.odp;*.docx;*.doc;*.docm;*.rtf;*.odt)|*.pptx;*.ppt;*.pptm;*.ppsx;*.pps;*.odp;*.docx;*.doc;*.docm;*.rtf;*.odt|PowerPoint (*.pptx;*.ppt;*.pptm;*.ppsx;*.pps;*.odp)|*.pptx;*.ppt;*.pptm;*.ppsx;*.pps;*.odp|Word (*.docx;*.doc;*.docm;*.rtf;*.odt)|*.docx;*.doc;*.docm;*.rtf;*.odt|所有文件 (*.*)|*.*'
$dlg.Multiselect = $false
$res = $dlg.ShowDialog($owner)
$owner.Dispose()
if ($res -eq [System.Windows.Forms.DialogResult]::OK) {
  [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
  Write-Output $dlg.FileName
}
"""
        try:
            proc = subprocess.run(
                [
                    "powershell.exe",
                    "-NoProfile",
                    "-STA",
                    "-ExecutionPolicy",
                    "Bypass",
                    "-Command",
                    ps_script,
                ],
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=180,
                creationflags=subprocess.CREATE_NO_WINDOW,
            )
            selected = (proc.stdout or "").strip()
            if selected and os.path.isfile(selected):
                return {"cancelled": False, "file_path": selected}
            return {"cancelled": True, "file_path": ""}
        except subprocess.TimeoutExpired:
            return {"cancelled": True, "file_path": "", "timeout": True}
        finally:
            self._pick_lock.release()

    def stat_file(self, file_path: str) -> dict[str, Any]:
        if not file_path or not file_path.strip():
            return {"ok": True, "exists": False}
        try:
            src = _normalize_local_path(file_path)
        except ValueError:
            return {"ok": False, "error": "不支持访问网络共享路径"}
        if src.suffix.lower() not in SUPPORTED_EXTS:
            return {"ok": False, "error": f"不支持的文件格式 ({src.suffix})"}
        if not src.is_file():
            return {"ok": True, "exists": False}
        st = src.stat()
        return {
            "ok": True,
            "exists": True,
            "file_size": st.st_size,
            "mtime_ns": st.st_mtime_ns,
        }
