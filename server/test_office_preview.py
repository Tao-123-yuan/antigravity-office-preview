"""Comprehensive automated regression & security verification suite for office-preview v1.2.0."""

from __future__ import annotations

import asyncio
import base64
import hashlib
import shutil
import site
import struct
import sys
import tempfile
import time
import zipfile
from pathlib import Path

SERVER_DIR = Path(__file__).resolve().parent
PLUGIN_ROOT = SERVER_DIR.parent
VENV_SITE = PLUGIN_ROOT / ".venv" / "Lib" / "site-packages"
if VENV_SITE.is_dir():
    site.addsitedir(str(VENV_SITE))
if str(SERVER_DIR) not in sys.path:
    sys.path.insert(0, str(SERVER_DIR))

import docx
from docx.shared import Inches as DocxInches
import fitz
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.util import Inches

from com_worker import (
    OLE2_MAGIC,
    _snapshot_pids_by_exe,
    detect_encrypted_office_file,
)
from converter import _extract_local_server_exe, detect_engines
from document_engine import DocumentEngine, _is_unc_string
from server import _progress_heartbeat


def _build_minimal_ole2(streams: list[tuple[str, bytes]]) -> bytes:
    """Build a valid minimal 512-byte-sector OLE2 CFBF file for encryption detector tests."""
    sec_size = 512
    # Layout: sector 0 = FAT, sector 1 = Directory, sectors 2+ = stream data
    stream_sectors: list[tuple[str, int, int, bytes]] = []
    next_sec = 2
    data_blobs = bytearray()
    fat: list[int] = [0xFFFFFFFD, 0xFFFFFFFE]  # sec0=FATSECT, sec1=Dir ENDOFCHAIN

    for name, content in streams:
        padded_len = max(sec_size, ((len(content) + sec_size - 1) // sec_size) * sec_size)
        # Ensure >= 4096 bytes so regular FAT (not mini-stream) is used cleanly
        if len(content) < 4096:
            padded_len = 4096
        n_secs = padded_len // sec_size
        start_sec = next_sec
        for i in range(n_secs):
            fat.append(start_sec + i + 1 if i + 1 < n_secs else 0xFFFFFFFE)
        next_sec += n_secs
        chunk = content + b"\x00" * (padded_len - len(content))
        data_blobs.extend(chunk)
        stream_sectors.append((name, start_sec, len(content), chunk))

    while len(fat) < sec_size // 4:
        fat.append(0xFFFFFFFF)

    fat_bytes = struct.pack(f"<{sec_size // 4}I", *fat[: sec_size // 4])

    def _dir_entry(name: str, obj_type: int, start_sec: int, size: int) -> bytes:
        entry = bytearray(128)
        enc = name.encode("utf-16le") + b"\x00\x00"
        entry[0 : len(enc)] = enc
        struct.pack_into("<H", entry, 64, len(enc))
        entry[66] = obj_type
        entry[67] = 1  # black
        struct.pack_into("<III", entry, 68, 0xFFFFFFFF, 0xFFFFFFFF, 0xFFFFFFFF)
        struct.pack_into("<II", entry, 116, start_sec, size)
        return bytes(entry)

    dir_sec = bytearray()
    dir_sec.extend(_dir_entry("Root Entry", 5, 0xFFFFFFFE, 0))
    for name, start_sec, orig_len, _ in stream_sectors:
        dir_sec.extend(_dir_entry(name, 2, start_sec, max(orig_len, 4096)))
    while len(dir_sec) < sec_size:
        dir_sec.extend(b"\x00" * 128)

    header = bytearray(512)
    header[0:8] = OLE2_MAGIC
    struct.pack_into("<HH", header, 24, 0x003E, 0x0003)
    struct.pack_into("<H", header, 28, 0xFFFE)
    struct.pack_into("<HH", header, 30, 9, 6)  # 512 / 64
    struct.pack_into("<I", header, 44, 1)  # 1 FAT sector
    struct.pack_into("<I", header, 48, 1)  # first dir sector = 1
    struct.pack_into("<I", header, 56, 4096)  # mini stream cutoff
    struct.pack_into("<I", header, 60, 0xFFFFFFFE)
    struct.pack_into("<I", header, 68, 0xFFFFFFFE)
    struct.pack_into("<I", header, 72, 0)
    struct.pack_into("<I", header, 76, 0)  # DIFAT[0] = FAT sector 0
    for i in range(1, 109):
        struct.pack_into("<I", header, 76 + i * 4, 0xFFFFFFFF)

    return bytes(header) + fat_bytes + bytes(dir_sec[:sec_size]) + bytes(data_blobs)


async def run_suite() -> None:
    tmp = Path(tempfile.mkdtemp(prefix="office_preview_regression_"))
    try:
        # 1. Pure-Python OLE2 CFBF encrypted detection (no false positives, no false negatives!)
        enc_docx = tmp / "secret.docx"
        enc_docx.write_bytes(_build_minimal_ole2([("EncryptedPackage", b"cipher"), ("EncryptionInfo", b"info")]))
        assert detect_encrypted_office_file(enc_docx) is True, "Encrypted OOXML not detected"

        # Normal .doc whose body contains ASCII "EncryptedPackage" + unencrypted WordDocument FIB -> MUST be False!
        benign_doc = tmp / "benign.doc"
        unenc_fib = bytearray(64)
        struct.pack_into("<H", unenc_fib, 0, 0xA5EC)
        struct.pack_into("<H", unenc_fib, 10, 0x0000)  # fEncrypted = 0
        benign_doc.write_bytes(
            _build_minimal_ole2(
                [("OtherStream", b"Discussion of EncryptedPackage and EncryptionInfo"), ("WordDocument", bytes(unenc_fib))]
            )
        )
        assert detect_encrypted_office_file(benign_doc) is False, "Benign .doc falsely flagged as encrypted!"

        # Real encrypted .doc even with decoy unencrypted \xec\xa5 earlier in another stream -> MUST be True!
        enc_doc = tmp / "locked.doc"
        enc_fib = bytearray(64)
        struct.pack_into("<H", enc_fib, 0, 0xA5EC)
        struct.pack_into("<H", enc_fib, 10, 0x0100)  # fEncrypted = 1
        enc_doc.write_bytes(
            _build_minimal_ole2(
                [("DecoyImg", b"\xec\xa5" + b"\x00" * 16), ("WordDocument", bytes(enc_fib))]
            )
        )
        assert detect_encrypted_office_file(enc_doc) is True, "Encrypted .doc with decoy bytes missed!"

        # Encrypted ODF
        enc_odt = tmp / "locked.odt"
        with zipfile.ZipFile(enc_odt, "w") as zf:
            zf.writestr("META-INF/manifest.xml", "<manifest><encryption-data/></manifest>")
        assert detect_encrypted_office_file(enc_odt) is True, "Encrypted ODF not detected"

        # 1b. Legacy .ppt/.pps Current User 0xE391C05F unencrypted guard + strict fallback (P1-4)
        cu_unenc = bytearray(32)
        struct.pack_into("<I", cu_unenc, 12, 0xE391C05F)  # MS-PPT unencrypted headerToken
        decoy_crypt_rec = b"\x0f\x00\x14\x2f" + struct.pack("<I", 64) + b"\x00" * 64
        benign_ppt = tmp / "benign_unencrypted.ppt"
        benign_ppt.write_bytes(
            _build_minimal_ole2(
                [("Current User", bytes(cu_unenc)), ("PowerPoint Document", decoy_crypt_rec)]
            )
        )
        assert detect_encrypted_office_file(benign_ppt) is False, (
            "Unencrypted .ppt with 0xE391C05F falsely flagged as encrypted!"
        )

        cu_enc = bytearray(32)
        struct.pack_into("<I", cu_enc, 12, 0xF3D1C4DF)  # MS-PPT encrypted headerToken
        locked_ppt = tmp / "locked_cu.ppt"
        locked_ppt.write_bytes(_build_minimal_ole2([("Current User", bytes(cu_enc))]))
        assert detect_encrypted_office_file(locked_ppt) is True, "Encrypted .ppt (0xF3D1C4DF) missed!"

        # Missing Current User fallback: strict b"\x0f\x00\x14\x2f" + valid recLen check
        bad_reclen_ppt = tmp / "bad_reclen.ppt"
        bad_reclen_ppt.write_bytes(
            _build_minimal_ole2(
                [("PowerPoint Document", b"\x0f\x00\x14\x2f" + struct.pack("<I", 0x7FFFFFFF) + b"\x00" * 32)]
            )
        )
        assert detect_encrypted_office_file(bad_reclen_ppt) is False, (
            "Invalid out-of-bounds recLen in fallback scan falsely flagged as encrypted!"
        )

        bad_inst_ppt = tmp / "bad_inst.ppt"
        bad_inst_ppt.write_bytes(
            _build_minimal_ole2(
                [("PowerPoint Document", b"\x1f\x00\x14\x2f" + struct.pack("<I", 64) + b"\x00" * 64)]
            )
        )
        assert detect_encrypted_office_file(bad_inst_ppt) is False, (
            "Non-zero recInstance in fallback scan falsely flagged as encrypted!"
        )

        fallback_enc_ppt = tmp / "fallback_locked.pps"
        fallback_enc_ppt.write_bytes(
            _build_minimal_ole2([("PowerPoint Document", b"\x00" * 16 + decoy_crypt_rec)])
        )
        assert detect_encrypted_office_file(fallback_enc_ppt) is True, (
            "Fallback CryptSession10Container in .pps without Current User missed!"
        )
        print("[PASS] Pure-Python OLE2/ODF/.ppt encryption detector (0 FP, 0 FN)")

        # 1c. LocalServer32 exe path extraction + 64-bit Win32 process snapshot + progress heartbeat
        spaced_dir = tmp / "Program Files Test" / "Office16"
        spaced_dir.mkdir(parents=True, exist_ok=True)
        fake_winword = spaced_dir / "WINWORD.EXE"
        fake_winword.write_bytes(b"MZ")
        assert _extract_local_server_exe(f'"{fake_winword}" /Automation') == fake_winword
        assert _extract_local_server_exe(f"{fake_winword} /Automation") == fake_winword
        assert _extract_local_server_exe(r"C:\NonExistent_Office_Dir\WINWORD.EXE /Automation") is None
        eng_info = detect_engines(refresh=True)
        assert "office" in eng_info and "libreoffice" in eng_info

        # 1c-2. 32-bit WPS hijacking Word.Application / PowerPoint.Application must be labeled WPS (not MS Office)
        import com_worker as _cw
        import converter as _conv

        orig_resolve_conv = _conv._resolve_com_progid_exe
        orig_resolve_cw = _cw._resolve_com_progid_exe
        try:
            def _mock_wps_hijack(prog_id: str) -> str | None:
                return {
                    "Word.Application": "wps.exe",
                    "PowerPoint.Application": "wpp.exe",
                    "KWPS.Application": "wps.exe",
                    "KWPP.Application": "wps.exe",
                }.get(prog_id)

            _conv._resolve_com_progid_exe = _mock_wps_hijack  # type: ignore[assignment]
            _cw._resolve_com_progid_exe = _mock_wps_hijack  # type: ignore[assignment]
            hijacked = _conv.detect_engines(refresh=True)
            assert hijacked["office"]["available"] is True
            assert hijacked["office"]["word"] is True
            assert hijacked["office"]["powerpoint"] is True
            assert hijacked["office"]["label"] == "WPS Office (COM)", hijacked

            # Also verify WarmOfficeWorker._ensure_word() / _ensure_ppt() classify hijacked WPS even when
            # new_procs is empty (reused process) or GetActiveObject attaches to running WPS
            if sys.platform == "win32":
                import pywintypes as _pywintypes
                import win32com.client as _w32c

                orig_disp = _w32c.DispatchEx
                orig_get = _w32c.GetActiveObject
                orig_snap = _cw._snapshot_pids_by_exe
                try:
                    class _DummyApp:
                        Version = "12.0"
                        Visible = False
                        DisplayAlerts = 0
                        AutomationSecurity = 3
                        ScreenUpdating = False

                        class Options:
                            ConfirmConversions = False
                            UpdateLinksAtOpen = False

                    _w32c.DispatchEx = lambda _pid: _DummyApp()  # type: ignore[assignment]
                    _w32c.GetActiveObject = lambda _pid: _DummyApp()  # type: ignore[assignment]
                    _cw._snapshot_pids_by_exe = lambda _exes: {}  # type: ignore[assignment]

                    ww = _cw.WarmOfficeWorker()
                    _, prog_w, is_wps_w = ww._ensure_word()
                    assert prog_w == "Word.Application" and is_wps_w is True
                    _, owned_p, prog_p, is_wps_p = ww._ensure_ppt()
                    assert owned_p is False and prog_p == "PowerPoint.Application" and is_wps_p is True

                    # Also verify _convert_ppt_com converts password com_error to EncryptedDocumentError
                    class _PwdPresCol:
                        def Open(self, *a, **kw):
                            raise _pywintypes.com_error(
                                -2147352567,
                                "Exception occurred.",
                                (0, "Microsoft PowerPoint", "Presentations.Open : Invalid password.", None, 0, -2147467259),
                                None,
                            )

                    class _PwdPPT:
                        DisplayAlerts = 1
                        AutomationSecurity = 1
                        Visible = False
                        Presentations = _PwdPresCol()

                        def Quit(self) -> None:
                            pass

                    _w32c.GetActiveObject = lambda _pid: (_ for _ in ()).throw(RuntimeError("none"))  # type: ignore[assignment]
                    _w32c.DispatchEx = lambda _pid: _PwdPPT()  # type: ignore[assignment]
                    got_enc = False
                    try:
                        _conv._convert_ppt_com(tmp / "fake.ppt", tmp / "fake.pdf")
                    except _cw.EncryptedDocumentError:
                        got_enc = True
                    assert got_enc, "_convert_ppt_com failed to convert password error to EncryptedDocumentError!"
                finally:
                    _w32c.DispatchEx = orig_disp  # type: ignore[assignment]
                    _w32c.GetActiveObject = orig_get  # type: ignore[assignment]
                    _cw._snapshot_pids_by_exe = orig_snap  # type: ignore[assignment]
        finally:
            _conv._resolve_com_progid_exe = orig_resolve_conv  # type: ignore[assignment]
            _cw._resolve_com_progid_exe = orig_resolve_cw  # type: ignore[assignment]
            _conv.detect_engines(refresh=True)

        if sys.platform == "win32":
            import os as _os

            my_exe = Path(sys.executable).name.lower()
            snap_map = _snapshot_pids_by_exe({my_exe})
            assert snap_map.get(_os.getpid()) == my_exe, f"64-bit snapshot failed: {snap_map}"

        # Verify progress heartbeat emits periodic ticks and survives missing-token errors
        ticks: list[tuple[float, str | None]] = []

        class _MockCtx:
            async def report_progress(
                self, progress: float, total: float | None = None, message: str | None = None
            ) -> None:
                ticks.append((progress, message))
                if progress >= 2.0:
                    raise RuntimeError("no progress token")

        async with _progress_heartbeat(_MockCtx(), message="hb", interval_sec=0.04):  # type: ignore[arg-type]
            await asyncio.sleep(0.14)
        assert len(ticks) >= 2 and ticks[0] == (1.0, "hb"), f"Unexpected heartbeat ticks: {ticks}"

        # 1d. _WarmComClient multi-PID tracking, OFFICE_PID_CLEAR, and stale-proc race guard
        from collections import deque as _deque
        from converter import _WarmComClient

        wc = _WarmComClient("test-pid")
        err_buf: _deque[str] = _deque(maxlen=10)
        proc_old = object()
        proc_new = object()
        with wc._pid_lock:
            wc._proc = proc_new  # type: ignore[assignment]
        # Stale proc lines MUST be ignored (race guard for both PID markers and stderr)
        wc._handle_stderr_line(proc_old, "OFFICE_PID:ppt:999:wps.exe\n", err_buf)  # type: ignore[arg-type]
        wc._handle_stderr_line(proc_old, "stale error line\n", err_buf)  # type: ignore[arg-type]
        assert wc._owned_office_procs == {}, "Stale proc overwrote owned_office_procs!"
        assert list(err_buf) == [], "Stale proc polluted stderr tail!"
        # Current proc multi-PID tracking (KWPP: 1 wps.exe + 1 wpp.exe)
        wc._handle_stderr_line(proc_new, "OFFICE_PID:ppt:111:wps.exe\n", err_buf)  # type: ignore[arg-type]
        wc._handle_stderr_line(proc_new, "OFFICE_PID:ppt:222:wpp.exe\n", err_buf)  # type: ignore[arg-type]
        assert wc._owned_office_procs.get("ppt") == {111: "wps.exe", 222: "wpp.exe"}
        # Stale proc CLEAR MUST NOT wipe active proc's tracked PIDs
        wc._handle_stderr_line(proc_old, "OFFICE_PID_CLEAR:ppt\n", err_buf)  # type: ignore[arg-type]
        assert wc._owned_office_procs.get("ppt") == {111: "wps.exe", 222: "wpp.exe"}
        # Active proc CLEAR removes tracked PIDs
        wc._handle_stderr_line(proc_new, "OFFICE_PID_CLEAR:ppt\n", err_buf)  # type: ignore[arg-type]
        assert "ppt" not in wc._owned_office_procs
        print("[PASS] LocalServer32 parser, 64-bit Win32 snapshot, multi-PID tracking & heartbeat OK")

        # Build test PPTX with REAL hidden slide (slide 2 show='0') + speaker notes + cross-line text
        pptx_path = tmp / "demo_hidden.pptx"
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        for i in range(1, 4):
            s = prs.slides.add_slide(prs.slide_layouts[1])
            s.shapes.title.text = f"测试标题 第{i}页"
            s.placeholders[1].text = f"跨行前半段\n高保真后半段{i}"
            if i == 1:
                s.notes_slide.notes_text_frame.text = "演讲备注：开场\n说明与核心\n结论"
            if i == 2:
                s._element.set("show", "0")  # Real hidden slide!
        prs.save(str(pptx_path))

        # Build ALL-HIDDEN PPTX (2 slides both hidden -> must NOT crash!)
        all_hidden_pptx = tmp / "all_hidden.pptx"
        prs_ah = Presentation()
        for i in range(1, 3):
            s = prs_ah.slides.add_slide(prs_ah.slide_layouts[1])
            s.shapes.title.text = f"全隐藏页 {i}"
            s._element.set("show", "0")
        prs_ah.save(str(all_hidden_pptx))

        # Build Word DOCX with crisp high-res 1200x800 embedded chart PNG (tests OptimizeFor=0!)
        chart_png = tmp / "chart.png"
        img = Image.new("RGB", (1200, 800), (255, 255, 255))
        draw = ImageDraw.Draw(img)
        for x in range(0, 1200, 40):
            draw.line([(x, 0), (x, 800)], fill=(200, 210, 230), width=2)
        draw.rectangle([100, 100, 1100, 700], outline=(30, 80, 200), width=4)
        img.save(str(chart_png), format="PNG")

        docx_path = tmp / "report_highres.docx"
        d = docx.Document()
        d.add_heading("第一章 研究设计", level=1)
        d.add_paragraph(
            "这是一份用于回归测试的高清工程图表说明书。"
            " alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu nu xi omicron pi rho sigma tau upsilon."
        )
        d.add_picture(str(chart_png), width=DocxInches(5.5))
        d.save(str(docx_path))

        fake_pdf = tmp / "not_supported.pdf"
        fake_pdf.write_bytes(b"%PDF-1.4\n%%EOF\n")

        data_dir = tmp / "data"
        srv_py = str(SERVER_DIR / "server.py")
        params = StdioServerParameters(
            command=sys.executable, args=[srv_py, f"--data-dir={data_dir}"]
        )

        async with stdio_client(params) as (read, write):
            async with ClientSession(read, write) as session:
                await session.initialize()
                tools = {t.name: t for t in (await session.list_tools()).tools}
                assert "open_office_preview" in tools
                assert "view_office_file" in tools
                assert "app_get_page_words" in tools
                assert "app_stat_file" in tools
                assert "app_open_external" not in tools, "Dead app_open_external should be removed"
                for hb_tool in (
                    "open_office_preview",
                    "app_open_file",
                    "app_open_uploaded_file",
                    "app_upload_commit",
                    "app_pick_local_file",
                ):
                    props = (tools[hb_tool].input_schema or {}).get("properties", {})
                    assert "ctx" not in props, f"Context parameter leaked into {hb_tool} schema!"
                print(f"[PASS] MCP init & tool surface verified ({len(tools)} tools, ctx hidden, app_open_external removed)")

                # 2. PDF exclusion + UNC blocking (standard, mixed-slash, GLOBALROOT\Device\Mup)
                pdf_res = await session.call_tool("app_open_file", {"file_path": str(fake_pdf)})
                assert pdf_res.structured_content["ok"] is False
                pdf_stat = await session.call_tool("app_stat_file", {"file_path": str(fake_pdf)})
                assert pdf_stat.structured_content["ok"] is False
                for bad_unc in (
                    r"\\127.0.0.1\share\evil.docx",
                    r"//127.0.0.1/share/evil.docx",
                    r"/\127.0.0.1\share\evil.docx",
                    r"\/127.0.0.1/share/evil.docx",
                    r"\\?\UNC\127.0.0.1\share\evil.docx",
                    r"//?/UNC/127.0.0.1/share/evil.docx",
                    r"\\?\GLOBALROOT\Device\Mup\127.0.0.1\share\evil.docx",
                    r"\\.\GLOBALROOT\Device\Mup\127.0.0.1\share\evil.docx",
                    r"\??\UNC\127.0.0.1\share\evil.docx",
                    r"\??\GLOBALROOT\Device\Mup\127.0.0.1\share\evil.docx",
                    r"\\?\C:relative_evil.docx",
                ):
                    assert _is_unc_string(bad_unc) is True, f"UNC not blocked: {bad_unc}"
                    unc_res = await session.call_tool("app_open_file", {"file_path": bad_unc})
                    assert unc_res.structured_content["ok"] is False, f"MCP opened UNC: {bad_unc}"
                    assert "UNC" in unc_res.structured_content["error"] or "共享" in unc_res.structured_content["error"]
                assert _is_unc_string(r"\\?\C:\Users\demo\long_path\report.docx") is False, (
                    "Valid local extended-length path falsely flagged as UNC!"
                )
                print("[PASS] PDF excluded & UNC/mixed-slash/GLOBALROOT paths blocked")

                # 3. Encrypted file blocked instantaneously
                t0 = time.perf_counter()
                enc_res = await session.call_tool("app_open_file", {"file_path": str(enc_docx)})
                enc_ms = (time.perf_counter() - t0) * 1000
                assert enc_res.structured_content["ok"] is False
                assert "加密" in enc_res.structured_content["error"]
                assert enc_ms < 2000
                print(f"[PASS] Encrypted doc blocked in {enc_ms:.1f}ms")

                # 4. Real hidden PPTX (3 slides w/ slide 2 show="0") + All-hidden PPTX (2 slides)
                op1 = await session.call_tool(
                    "app_open_file",
                    {"file_path": str(pptx_path), "initial_page": 2, "dpi": 180},
                )
                sc1 = op1.structured_content
                assert sc1["ok"] is True, sc1
                doc1 = sc1["document"]
                doc_key = doc1["doc_key"]
                comment_key = doc1["comment_key"]
                assert doc1["page_count"] == 3, f"Expected 3 slides incl. hidden, got {doc1['page_count']}"
                assert doc1["pages"][1]["is_hidden"] is True, "Slide 2 hidden flag missing!"
                assert doc1["pages"][0]["has_notes"] is True

                op_ah = await session.call_tool("app_open_file", {"file_path": str(all_hidden_pptx)})
                assert op_ah.structured_content["ok"] is True, op_ah.structured_content
                assert op_ah.structured_content["document"]["page_count"] == 2
                print("[PASS] Hidden PPT slides preserved (mixed 3/3 + all-hidden 2/2)")

                # 5. Word print-quality export (OptimizeFor=0 -> embedded chart DPI >> 96 DPI!)
                op_doc = await session.call_tool(
                    "app_open_file", {"file_path": str(docx_path), "initial_page": 1, "dpi": 180}
                )
                assert op_doc.structured_content["ok"] is True, op_doc.structured_content
                word_doc_key = op_doc.structured_content["document"]["doc_key"]
                word_pdf = fitz.open(str(data_dir / "cache" / word_doc_key / "document.pdf"))
                try:
                    imgs = word_pdf[0].get_images(full=True)
                    assert len(imgs) >= 1, "Embedded Word chart missing in PDF!"
                    img_w = imgs[0][2]
                    rect = word_pdf[0].get_image_rects(imgs[0][0])[0]
                    eff_dpi = img_w / (rect.width / 72.0)
                    assert eff_dpi >= 160.0, f"Word chart crushed to low DPI: {eff_dpi:.1f}"
                    print(f"[PASS] Word print-quality embedded chart verified ({img_w}px, {eff_dpi:.1f} DPI)")
                finally:
                    word_pdf.close()

                # 6. Comment schema sanitization (XSS, crop_path injection, missing box, empty delete)
                bad_comments = [
                    {
                        "id": "good1",
                        "page": 2,
                        "box": [0.1, 0.1, 0.5, 0.4],
                        "comment": "合法批注",
                        "text": "测试",
                        "crop_path": r"C:\Windows\System32\drivers\etc\hosts",  # Must be stripped!
                        "preview_data_uri": '"><img src=x onerror=alert(1)>',  # Must be stripped!
                        "created_at": "2026-12-28T16:00:00",
                    },
                    {
                        "id": "broken_no_box",
                        "page": 1,
                        "comment": "缺少 box 必须被丢弃",
                    },
                ]
                saved = (
                    await session.call_tool(
                        "app_save_comments", {"comment_key": comment_key, "comments": bad_comments}
                    )
                ).structured_content
                assert saved["ok"] is True
                assert len(saved["comments"]) == 1
                assert saved["comments"][0]["crop_path"] == "", "Unsafe crop_path was not stripped!"
                assert saved["comments"][0]["preview_data_uri"] == "", "XSS preview_data_uri was not stripped!"

                # 7. Concurrent force_reconvert + simultaneous readers (Windows RWLock stress!)
                reconv_task = session.call_tool(
                    "app_open_file",
                    {"file_path": str(pptx_path), "force_reconvert": True, "initial_page": 2, "dpi": 240},
                )
                read_tasks = [
                    session.call_tool("app_render_page", {"doc_key": doc_key, "page": 1, "dpi": 180}),
                    session.call_tool("app_render_page", {"doc_key": doc_key, "page": 2, "dpi": 180}),
                    session.call_tool("app_render_thumbnails", {"doc_key": doc_key, "start_page": -5, "count": 3}),
                    session.call_tool("app_get_page_words", {"doc_key": doc_key, "page": 1}),
                ]
                results_conc = await asyncio.gather(reconv_task, *read_tasks)
                assert results_conc[0].structured_content["ok"] is True, results_conc[0].structured_content
                assert results_conc[3].structured_content["start_page"] == 1, "start_page not clamped!"
                # Comment survived force_reconvert
                c_after = (
                    await session.call_tool("app_get_comments", {"comment_key": comment_key})
                ).structured_content
                assert len(c_after["comments"]) == 1
                # Clearing comments deletes file
                await session.call_tool("app_save_comments", {"comment_key": comment_key, "comments": []})
                assert not (data_dir / "comments" / f"{comment_key}.json").exists()
                print("[PASS] Concurrent force_reconvert + RWLock + comment sanitization & cleanup OK")

                # 8. Real cross-line search + speaker notes search + texts.json prefilter
                sr = (
                    await session.call_tool(
                        "app_search_document", {"doc_key": doc_key, "query": "高保真后半段"}
                    )
                ).structured_content
                assert sr["ok"] is True and sr["total_matches"] >= 3, sr
                assert all(bool(r["snippet"]) for r in sr["results"])

                sr_notes = (
                    await session.call_tool(
                        "app_search_document", {"doc_key": doc_key, "query": "开场说明"}
                    )
                ).structured_content
                assert sr_notes["ok"] is True and sr_notes["results"][0]["in_notes"] is True
                assert sr_notes["results"][0]["snippet"], "CJK cross-line notes snippet missing!"

                sr_notes_cjk2 = (
                    await session.call_tool(
                        "app_search_document", {"doc_key": doc_key, "query": "核心结论"}
                    )
                ).structured_content
                assert sr_notes_cjk2["ok"] is True and len(sr_notes_cjk2["results"]) == 1
                assert sr_notes_cjk2["results"][0]["in_notes"] is True
                assert "核心" in sr_notes_cjk2["results"][0]["snippet"]

                # Verify real wrapped-line query in Word paragraph matches cleanly
                sr_wrap = (
                    await session.call_tool(
                        "app_search_document", {"doc_key": word_doc_key, "query": "iota kappa lambda"}
                    )
                ).structured_content
                assert sr_wrap["ok"] is True and sr_wrap["total_matches"] >= 1, sr_wrap
                assert sr_wrap["results"][0]["snippet"]
                print("[PASS] Search (cross-line wrap + notes + texts.json prefilter) OK")

                # 8b. Tall narrow PDF page (50x5000pt -> must NOT crash WebP 16383px limit!)
                eng_unit = DocumentEngine(tmp / "unit_data")
                tall_key = "a" * 20
                tall_dir = eng_unit.cache_dir / tall_key
                (tall_dir / "pages").mkdir(parents=True, exist_ok=True)
                (tall_dir / "thumbs").mkdir(parents=True, exist_ok=True)
                tall_pdf = fitz.open()
                tall_pdf.new_page(width=50, height=5000)
                tall_pdf.save(str(tall_dir / "document.pdf"))
                tall_pdf.close()
                (tall_dir / "meta.json").write_text(
                    '{"doc_key":"' + tall_key + '","pages":[{"page":1,"width":50,"height":5000,"aspect":0.01,"title":"","has_notes":false,"is_hidden":false}]}',
                    encoding="utf-8",
                )
                (tall_dir / "texts.json").write_text('[{"page":1,"title":"","text":"","notes":""}]', encoding="utf-8")
                tall_th = eng_unit.render_thumbnails(tall_key, start_page=-3, count=1, target_width=220)
                assert tall_th["start_page"] == 1
                assert tall_th["thumbnails"][0]["height"] <= 1200
                tall_pg = eng_unit.render_page(tall_key, page=1, dpi=360)
                assert max(tall_pg["width"], tall_pg["height"]) <= 4800

                # 8c. save_comments([]) removes legacy cache/<key>/comments.json (no resurrection!)
                legacy_key = "b" * 20
                legacy_dir = eng_unit.cache_dir / legacy_key
                legacy_dir.mkdir(parents=True, exist_ok=True)
                legacy_cfile = legacy_dir / "comments.json"
                legacy_cfile.write_text(
                    '[{"id":"old1","page":1,"box":[0.1,0.1,0.5,0.5],"comment":"旧批注","text":"","crop_path":"","preview_data_uri":"","created_at":""}]',
                    encoding="utf-8",
                )
                assert len(eng_unit.get_comments(legacy_key)) == 1
                eng_unit.save_comments(legacy_key, [])
                assert not legacy_cfile.exists(), "Legacy cache/<key>/comments.json was not deleted!"
                assert eng_unit.get_comments(legacy_key) == [], "Cleared legacy comments resurrected!"

                # 8d. _is_safe_crop_path blocks UNC/GLOBALROOT before resolve()
                for unc_crop in (
                    r"\\127.0.0.1\share\x.png",
                    r"/\127.0.0.1\share\x.png",
                    r"\\?\GLOBALROOT\Device\Mup\127.0.0.1\share\x.png",
                ):
                    assert eng_unit._is_safe_crop_path(unc_crop) == ""

                # 8e. open_document() atomic swap rollback restores old_backup when build_dir.rename fails
                rb_doc_key = "c" * 20
                rb_dir = eng_unit.cache_dir / rb_doc_key
                rb_dir.mkdir(parents=True, exist_ok=True)
                (rb_dir / "document.pdf").write_bytes(b"%PDF-1.4\n%%EOF\n")
                (rb_dir / "meta.json").write_text('{"sentinel":"keep_old_cache"}', encoding="utf-8")
                (rb_dir / "texts.json").write_text("[]", encoding="utf-8")

                orig_rename = Path.rename

                def _failing_build_rename(self_p: Path, target_p: Path) -> Path:
                    if self_p.name.startswith(f".build_{rb_doc_key}_") and target_p == rb_dir:
                        raise PermissionError("simulated rename failure")
                    return orig_rename(self_p, target_p)

                Path.rename = _failing_build_rename  # type: ignore[method-assign]
                try:
                    failed_as_expected = False
                    try:
                        eng_unit.open_document(
                            str(docx_path),
                            engine="auto",
                            force_reconvert=True,
                            explicit_doc_key=rb_doc_key,
                        )
                    except PermissionError:
                        failed_as_expected = True
                    assert failed_as_expected, "Expected simulated rename failure!"
                finally:
                    Path.rename = orig_rename  # type: ignore[method-assign]

                assert rb_dir.is_dir(), "doc_dir vanished after failed atomic swap!"
                assert '"keep_old_cache"' in (rb_dir / "meta.json").read_text(encoding="utf-8"), (
                    "old_backup was not rolled back into doc_dir!"
                )
                print("[PASS] Tall page caps, legacy comments cleanup, crop UNC guard & atomic rollback OK")

                # 9. Empty upload_id safety (must NOT delete staging/ or sibling upload!)
                await session.call_tool(
                    "app_upload_chunk", {"upload_id": "keep_me", "chunk_index": 0, "chunk_base64": "AAAA"}
                )
                bad_commit = (
                    await session.call_tool(
                        "app_upload_commit", {"upload_id": "....", "filename": "report.docx"}
                    )
                ).structured_content
                assert bad_commit["ok"] is False
                assert (data_dir / "staging" / "keep_me").is_dir(), "staging/ sibling wiped by empty upload_id!"
                shutil.rmtree(data_dir / "staging" / "keep_me", ignore_errors=True)
                print("[PASS] commit_upload_chunks empty safe_id guard OK")

                # 10. Chunked upload + authoritative SHA-256 app_open_cached_blob hit + PDF rejected on cached blob
                raw = docx_path.read_bytes()
                b64 = base64.b64encode(raw).decode("ascii")
                mid = len(b64) // 2
                real_sha = hashlib.sha256(raw).hexdigest()
                await session.call_tool(
                    "app_upload_chunk", {"upload_id": "up1", "chunk_index": 0, "chunk_base64": b64[:mid]}
                )
                await session.call_tool(
                    "app_upload_chunk", {"upload_id": "up1", "chunk_index": 1, "chunk_base64": b64[mid:]}
                )
                cm = (
                    await session.call_tool(
                        "app_upload_commit",
                        {
                            "upload_id": "up1",
                            "filename": docx_path.name,
                            "content_hash": "0000000000000000",  # Poisoned hash -> server must use real_sha!
                            "initial_page": 1,
                            "dpi": 180,
                        },
                    )
                ).structured_content
                assert cm["ok"] is True
                assert list((data_dir / "staging").iterdir()) == []

                hit = (
                    await session.call_tool(
                        "app_open_cached_blob",
                        {"filename": docx_path.name, "content_hash": real_sha, "dpi": 180},
                    )
                ).structured_content
                assert hit["ok"] is True and hit["hit"] is True, "Server SHA-256 cache lookup missed!"

                pdf_hit = (
                    await session.call_tool(
                        "app_open_cached_blob",
                        {"filename": "evil.pdf", "content_hash": real_sha},
                    )
                ).structured_content
                assert pdf_hit["ok"] is False, "open_cached_blob must reject .pdf!"
                print("[PASS] Authoritative SHA-256 blob cache + .pdf rejection OK")

                # 11. preferred_engine honored by open_office_preview when engine_mode omitted
                await session.call_tool("app_set_engine", {"engine_mode": "libreoffice"})
                lo_open = (
                    await session.call_tool(
                        "open_office_preview", {"file_path": str(docx_path)}
                    )
                ).structured_content
                assert lo_open["ok"] is True
                assert lo_open["document"]["engine_requested"] == "libreoffice", lo_open["document"]
                await session.call_tool("app_set_engine", {"engine_mode": "auto"})
                print("[PASS] preferred_engine honored by open_office_preview")

                # 12. Region extraction + hot-reload stat check
                reg = (
                    await session.call_tool(
                        "app_extract_region",
                        {"doc_key": doc_key, "page": 1, "x0": 0.05, "y0": 0.05, "x1": 0.95, "y1": 0.95},
                    )
                ).structured_content
                assert reg["ok"] is True
                assert max(reg["width"], reg["height"]) <= 1800
                assert Path(reg["crop_path"]).is_file()
                print("[PASS] Region extraction & dimension cap OK")

        print("\nALL_REGRESSION_TESTS_PASSED")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    asyncio.run(run_suite())
