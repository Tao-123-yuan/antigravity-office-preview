"""Antigravity MCP App server for high-fidelity Word & PowerPoint side-pane preview."""

from __future__ import annotations

import argparse
import asyncio
from collections.abc import AsyncIterator
from contextlib import asynccontextmanager
import html
import os
import site
import sys
from pathlib import Path
from typing import Any

# Use site.addsitedir so pywin32.pth executes properly in clean Python environments
SERVER_DIR = Path(__file__).resolve().parent
PLUGIN_ROOT = SERVER_DIR.parent
VENV_SITE = PLUGIN_ROOT / ".venv" / "Lib" / "site-packages"
if VENV_SITE.is_dir():
    site.addsitedir(str(VENV_SITE))
if str(SERVER_DIR) not in sys.path:
    sys.path.insert(0, str(SERVER_DIR))

from mcp import types
from mcp.server.mcpserver import Context, MCPServer

from document_engine import DocumentEngine

APP_URI = "ui://office-preview/app.html"

PANE_META: dict[str, Any] = {
    "ui": {"resourceUri": APP_URI},
    "com.google.antigravity/ui": {
        "entrypoints": [
            {
                "type": "aux_pane",
                "title": "Office 预览",
                "hideFloatingComposer": True,
            },
        ]
    },
}

FILE_VIEWER_META: dict[str, Any] = {
    "ui": {"resourceUri": APP_URI},
    "com.google.antigravity/ui": {
        "entrypoints": [
            {
                "type": "file",
                "title": "Office 高保真预览",
                "extensions": [
                    ".pptx",
                    ".ppt",
                    ".pptm",
                    ".ppsx",
                    ".pps",
                    ".odp",
                    ".docx",
                    ".doc",
                    ".docm",
                    ".rtf",
                    ".odt",
                ],
            }
        ]
    },
}

APP_ONLY_META: dict[str, Any] = {
    "ui": {"visibility": ["app"]},
}


def _ok_result(summary_text: str, payload: dict[str, Any]) -> types.CallToolResult:
    return types.CallToolResult(
        content=[types.TextContent(type="text", text=summary_text)],
        structured_content=payload,
    )


def _err_result(message: str, extra: dict[str, Any] | None = None) -> types.CallToolResult:
    payload: dict[str, Any] = {"ok": False, "error": message}
    if extra:
        payload.update(extra)
    return types.CallToolResult(
        content=[types.TextContent(type="text", text=f"Error: {message}")],
        structured_content=payload,
        is_error=False,
    )


def _format_size(num_bytes: int) -> str:
    if num_bytes < 1024:
        return f"{num_bytes} B"
    if num_bytes < 1024 * 1024:
        return f"{num_bytes / 1024:.1f} KB"
    return f"{num_bytes / (1024 * 1024):.1f} MB"


@asynccontextmanager
async def _progress_heartbeat(
    ctx: Context | None,
    message: str = "正在转换并渲染文档…",
    interval_sec: float = 15.0,
) -> AsyncIterator[None]:
    """Emit periodic MCP progress notifications to prevent client timeouts on slow conversions."""
    if ctx is None:
        yield
        return

    stop_evt = asyncio.Event()

    async def _loop() -> None:
        step = 0
        while not stop_evt.is_set():
            try:
                await asyncio.wait_for(stop_evt.wait(), timeout=interval_sec)
                break
            except TimeoutError:
                step += 1
                try:
                    await ctx.report_progress(progress=float(step), message=message)
                except Exception:
                    # Compatible with clients/tests without a progress token or closed sessions
                    pass

    task = asyncio.create_task(_loop())
    try:
        yield
    finally:
        stop_evt.set()
        task.cancel()
        try:
            await task
        except (asyncio.CancelledError, Exception):
            pass


def build_server(data_dir: Path, html_path: Path) -> MCPServer:
    engine = DocumentEngine(data_dir=data_dir)
    mcp = MCPServer(
        name="office-preview",
        title="Office 高保真预览",
        description="High-fidelity PowerPoint and Word previewer for Antigravity side pane.",
        version="1.2.0",
    )

    @mcp.resource(
        APP_URI,
        name="Office Preview App",
        title="Office 高保真预览界面",
        description="Interactive side-pane document viewer for PowerPoint and Word files.",
        mime_type="text/html;profile=mcp-app",
        meta={"ui": {"prefersBorder": False}},
    )
    def app_html() -> str:
        override = os.environ.get("OFFICE_PREVIEW_HTML", "").strip()
        target = Path(override) if override else html_path
        if not target.is_file():
            safe_target = html.escape(str(target))
            return (
                "<!doctype html><html><body style='font-family:sans-serif;padding:24px'>"
                "<h3>Office Preview UI bundle not found</h3>"
                f"<p>Expected: {safe_target}</p></body></html>"
            )
        return target.read_text(encoding="utf-8")

    @mcp.tool(
        name="open_office_preview",
        title="Office 预览",
        description=(
            "Open the high-fidelity Office document previewer in the side pane. "
            "Use ONLY for PowerPoint (.pptx/.ppt/.pptm/.ppsx/.pps/.odp) and "
            "Word (.docx/.doc/.docm/.rtf/.odt) files. "
            "Do NOT use this tool for PDF (.pdf) files—Antigravity has its own built-in native PDF viewer. "
            "Leave file_path empty to open the recent documents and local file picker home view."
        ),
        meta=PANE_META,
    )
    async def open_office_preview(
        file_path: str = "",
        page: int = 1,
        engine_mode: str = "",
        search_query: str = "",
        force_reconvert: bool = False,
        ctx: Context | None = None,
    ) -> types.CallToolResult:
        if not file_path or not file_path.strip():
            try:
                state = await asyncio.to_thread(engine.get_app_state)
                recent_count = len(state.get("recent_files", []))
                return _ok_result(
                    f"已打开 Office 高保真预览面板（最近记录 {recent_count} 个文档）。可在侧边栏选择本地 PPT/Word 文件或拖拽预览。",
                    {"ok": True, "mode": "home", "state": state},
                )
            except Exception as exc:
                return _err_result(str(exc), {"mode": "home"})

        try:
            async with _progress_heartbeat(ctx, "正在高保真转换文档…"):
                doc_meta = await asyncio.to_thread(
                    engine.open_document,
                    file_path,
                    engine_mode,
                    force_reconvert,
                )
                file_stat = await asyncio.to_thread(engine.stat_file, doc_meta["file_path"])
                state = await asyncio.to_thread(engine.get_app_state)
            clamped_page = max(1, min(int(page or 1), doc_meta["page_count"]))

            engine_label = {
                "microsoft-office": "Microsoft Office 原生高保真",
                "wps-office": "WPS Office 原生高保真",
                "libreoffice": "LibreOffice 高保真",
            }.get(doc_meta["engine_used"], doc_meta["engine_used"])

            outline_preview = ""
            if doc_meta.get("outline"):
                top_items = [
                    f"  - P{o['page']}: {o['title']}"
                    for o in doc_meta["outline"][:10]
                ]
                outline_preview = "\n目录/大纲预览:\n" + "\n".join(top_items)

            timing_note = (
                "（命中缓存）"
                if doc_meta.get("cache_hit")
                else f"（转换耗时 {doc_meta.get('conversion_ms', 0)} ms）"
            )
            summary = (
                f"已在侧边栏打开高保真预览: {doc_meta['file_name']}\n"
                f"- 路径: {doc_meta['file_path']}\n"
                f"- 类型: {doc_meta['file_type'].upper()} ({_format_size(doc_meta['file_size'])})\n"
                f"- 总页数: {doc_meta['page_count']} 页（当前定位第 {clamped_page} 页）\n"
                f"- 渲染引擎: {engine_label}{timing_note}"
                f"{outline_preview}"
            )
            return _ok_result(
                summary,
                {
                    "ok": True,
                    "mode": "document",
                    "document": doc_meta,
                    "file_stat": file_stat,
                    "initial_page": clamped_page,
                    "explicit_page": page != 1,
                    "search_query": search_query or "",
                    "state": state,
                },
            )
        except Exception as exc:
            try:
                state = await asyncio.to_thread(engine.get_app_state)
            except Exception:
                state = {}
            return _err_result(
                str(exc),
                {"mode": "home", "state": state, "attempted_path": file_path},
            )

    @mcp.tool(
        name="view_office_file",
        title="Office 高保真预览",
        description=(
            "Custom Antigravity file viewer for PowerPoint (.pptx/.ppt/.pptm/.ppsx/.pps/.odp) "
            "and Word (.docx/.doc/.docm/.rtf/.odt) files opened from chat links or the workspace file tree."
        ),
        meta=FILE_VIEWER_META,
    )
    async def view_office_file(
        file: dict[str, Any] | None = None,
    ) -> types.CallToolResult:
        try:
            state = await asyncio.to_thread(engine.get_app_state)
        except Exception:
            state = {}
        file_info = file if isinstance(file, dict) else {}
        name = str(file_info.get("name") or "")
        return _ok_result(
            f"正在高保真预览 {name or 'Office 文档'}",
            {
                "ok": True,
                "mode": "host_file",
                "file": file_info,
                "state": state,
            },
        )

    @mcp.tool(name="app_get_state", meta=APP_ONLY_META)
    async def app_get_state() -> types.CallToolResult:
        try:
            state = await asyncio.to_thread(engine.get_app_state)
            return _ok_result("ok", {"ok": True, "state": state})
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(name="app_set_engine", meta=APP_ONLY_META)
    async def app_set_engine(engine_mode: str = "auto") -> types.CallToolResult:
        try:
            res = await asyncio.to_thread(engine.set_preferred_engine, engine_mode)
            state = await asyncio.to_thread(engine.get_app_state)
            return _ok_result("ok", {"ok": True, **res, "state": state})
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(name="app_open_file", meta=APP_ONLY_META)
    async def app_open_file(
        file_path: str,
        engine_mode: str = "",
        force_reconvert: bool = False,
        initial_page: int = 1,
        dpi: int = 180,
        ctx: Context | None = None,
    ) -> types.CallToolResult:
        try:
            async with _progress_heartbeat(ctx, "正在转换并渲染文档…"):
                doc_meta = await asyncio.to_thread(
                    engine.open_document,
                    file_path,
                    engine_mode,
                    force_reconvert,
                )
                pg = max(1, min(int(initial_page or 1), doc_meta["page_count"]))
                first_page = await asyncio.to_thread(
                    engine.render_page, doc_meta["doc_key"], pg, int(dpi or 180)
                )
                stat = await asyncio.to_thread(engine.stat_file, doc_meta["file_path"])
                state = await asyncio.to_thread(engine.get_app_state)
            return _ok_result(
                f"Opened {doc_meta['file_name']}",
                {
                    "ok": True,
                    "document": doc_meta,
                    "first_page": first_page,
                    "file_stat": stat,
                    "state": state,
                },
            )
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(name="app_open_cached_blob", meta=APP_ONLY_META)
    async def app_open_cached_blob(
        filename: str,
        content_hash: str,
        engine_mode: str = "",
        initial_page: int = 1,
        dpi: int = 180,
    ) -> types.CallToolResult:
        try:
            doc_meta = await asyncio.to_thread(
                engine.open_cached_blob, filename, content_hash, engine_mode
            )
            if doc_meta is None:
                return _ok_result("miss", {"ok": True, "hit": False})
            pg = max(1, min(int(initial_page or 1), doc_meta["page_count"]))
            first_page = await asyncio.to_thread(
                engine.render_page, doc_meta["doc_key"], pg, int(dpi or 180)
            )
            return _ok_result(
                f"Cache hit for {doc_meta['file_name']}",
                {"ok": True, "hit": True, "document": doc_meta, "first_page": first_page},
            )
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(name="app_open_uploaded_file", meta=APP_ONLY_META)
    async def app_open_uploaded_file(
        filename: str,
        content_base64: str,
        engine_mode: str = "",
        content_hash: str = "",
        force_reconvert: bool = False,
        initial_page: int = 1,
        dpi: int = 180,
        ctx: Context | None = None,
    ) -> types.CallToolResult:
        try:
            async with _progress_heartbeat(ctx, "正在转换上传的文档…"):
                doc_meta = await asyncio.to_thread(
                    engine.open_uploaded_base64,
                    filename,
                    content_base64,
                    engine_mode,
                    content_hash,
                    force_reconvert,
                )
                pg = max(1, min(int(initial_page or 1), doc_meta["page_count"]))
                first_page = await asyncio.to_thread(
                    engine.render_page, doc_meta["doc_key"], pg, int(dpi or 180)
                )
                state = await asyncio.to_thread(engine.get_app_state)
            return _ok_result(
                f"Opened uploaded file {doc_meta['file_name']}",
                {"ok": True, "document": doc_meta, "first_page": first_page, "state": state},
            )
        except Exception as exc:
            try:
                state = await asyncio.to_thread(engine.get_app_state)
            except Exception:
                state = {}
            return _err_result(str(exc), {"state": state})

    @mcp.tool(name="app_upload_chunk", meta=APP_ONLY_META)
    async def app_upload_chunk(
        upload_id: str,
        chunk_index: int,
        chunk_base64: str,
    ) -> types.CallToolResult:
        try:
            res = await asyncio.to_thread(
                engine.append_upload_chunk, upload_id, chunk_index, chunk_base64
            )
            return _ok_result("ok", res)
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(name="app_upload_commit", meta=APP_ONLY_META)
    async def app_upload_commit(
        upload_id: str,
        filename: str,
        engine_mode: str = "",
        content_hash: str = "",
        force_reconvert: bool = False,
        initial_page: int = 1,
        dpi: int = 180,
        ctx: Context | None = None,
    ) -> types.CallToolResult:
        try:
            async with _progress_heartbeat(ctx, "正在合并并转换文档…"):
                doc_meta = await asyncio.to_thread(
                    engine.commit_upload_chunks,
                    upload_id,
                    filename,
                    engine_mode,
                    content_hash,
                    force_reconvert,
                )
                pg = max(1, min(int(initial_page or 1), doc_meta["page_count"]))
                first_page = await asyncio.to_thread(
                    engine.render_page, doc_meta["doc_key"], pg, int(dpi or 180)
                )
                state = await asyncio.to_thread(engine.get_app_state)
            return _ok_result(
                f"Opened chunked file {doc_meta['file_name']}",
                {"ok": True, "document": doc_meta, "first_page": first_page, "state": state},
            )
        except Exception as exc:
            try:
                state = await asyncio.to_thread(engine.get_app_state)
            except Exception:
                state = {}
            return _err_result(str(exc), {"state": state})

    @mcp.tool(name="app_render_page", meta=APP_ONLY_META)
    async def app_render_page(
        doc_key: str,
        page: int = 1,
        dpi: int = 180,
    ) -> types.CallToolResult:
        try:
            rendered = await asyncio.to_thread(engine.render_page, doc_key, page, dpi)
            return _ok_result(
                f"Rendered page {page} at {dpi} DPI",
                {"ok": True, **rendered},
            )
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(name="app_render_thumbnails", meta=APP_ONLY_META)
    async def app_render_thumbnails(
        doc_key: str,
        start_page: int = 1,
        count: int = 16,
        target_width: int = 220,
    ) -> types.CallToolResult:
        try:
            res = await asyncio.to_thread(
                engine.render_thumbnails, doc_key, start_page, count, target_width
            )
            return _ok_result("ok", {"ok": True, **res})
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(name="app_get_page_text", meta=APP_ONLY_META)
    async def app_get_page_text(doc_key: str, page: int = 1) -> types.CallToolResult:
        try:
            res = await asyncio.to_thread(engine.get_page_text, doc_key, page)
            return _ok_result("ok", {"ok": True, **res})
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(name="app_get_page_words", meta=APP_ONLY_META)
    async def app_get_page_words(doc_key: str, page: int = 1) -> types.CallToolResult:
        try:
            res = await asyncio.to_thread(engine.get_page_words, doc_key, page)
            return _ok_result("ok", {"ok": True, **res})
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(name="app_search_document", meta=APP_ONLY_META)
    async def app_search_document(doc_key: str, query: str) -> types.CallToolResult:
        try:
            res = await asyncio.to_thread(engine.search_document, doc_key, query)
            return _ok_result("ok", {"ok": True, **res})
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(name="app_list_directory", meta=APP_ONLY_META)
    async def app_list_directory(dir_path: str = "") -> types.CallToolResult:
        try:
            res = await asyncio.to_thread(engine.list_directory, dir_path)
            return _ok_result("ok", {"ok": True, **res})
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(name="app_pick_local_file", meta=APP_ONLY_META)
    async def app_pick_local_file(ctx: Context | None = None) -> types.CallToolResult:
        try:
            async with _progress_heartbeat(ctx, "等待选择本地文件…"):
                res = await asyncio.to_thread(engine.pick_local_file)
            return _ok_result("ok", {"ok": True, **res})
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(name="app_remove_recent", meta=APP_ONLY_META)
    async def app_remove_recent(file_path: str) -> types.CallToolResult:
        try:
            res = await asyncio.to_thread(engine.remove_recent, file_path)
            return _ok_result("ok", res)
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(name="app_extract_region", meta=APP_ONLY_META)
    async def app_extract_region(
        doc_key: str,
        page: int,
        x0: float,
        y0: float,
        x1: float,
        y1: float,
    ) -> types.CallToolResult:
        try:
            res = await asyncio.to_thread(
                engine.extract_region, doc_key, page, x0, y0, x1, y1
            )
            return _ok_result("ok", {"ok": True, **res})
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(name="app_get_comments", meta=APP_ONLY_META)
    async def app_get_comments(
        doc_key: str = "", comment_key: str = ""
    ) -> types.CallToolResult:
        try:
            key = comment_key or doc_key
            items = await asyncio.to_thread(engine.get_comments, key)
            return _ok_result("ok", {"ok": True, "comments": items})
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(name="app_save_comments", meta=APP_ONLY_META)
    async def app_save_comments(
        comments: list[dict[str, Any]],
        doc_key: str = "",
        comment_key: str = "",
    ) -> types.CallToolResult:
        try:
            key = comment_key or doc_key
            saved = await asyncio.to_thread(engine.save_comments, key, comments)
            return _ok_result("ok", {"ok": True, "comments": saved})
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(name="app_stat_file", meta=APP_ONLY_META)
    async def app_stat_file(file_path: str) -> types.CallToolResult:
        try:
            res = await asyncio.to_thread(engine.stat_file, file_path)
            return _ok_result("ok", res)
        except Exception as exc:
            return _err_result(str(exc))

    return mcp


def main() -> None:
    parser = argparse.ArgumentParser(description="Office Preview MCP App Server")
    base_dir = Path(os.environ.get("LOCALAPPDATA") or Path.home())
    default_data = base_dir / "office-preview-data"
    parser.add_argument("--data-dir", default=str(default_data))
    parser.add_argument(
        "--html-path", default=str(PLUGIN_ROOT / "app" / "index.html")
    )
    args = parser.parse_args()

    server = build_server(
        data_dir=Path(args.data_dir),
        html_path=Path(args.html_path),
    )
    server.run(transport="stdio")


if __name__ == "__main__":
    main()
