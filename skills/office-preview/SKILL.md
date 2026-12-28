---
name: office-preview
description: >-
  High-fidelity side-pane previewer exclusively for PowerPoint (.pptx, .ppt,
  .pptm, .ppsx, .pps, .odp) and Word (.docx, .doc, .docm, .rtf, .odt)
  documents. Do NOT activate for PDF files (Antigravity's built-in PDF viewer
  handles .pdf natively).
---

# Office 高保真预览

Use the `open_office_preview` MCP tool (from the `office-preview` plugin's
`viewer` server) **only** when the user wants to visually preview a PowerPoint
or Word document in Antigravity's side pane.

- **Never use this tool for `.pdf` files** — let Antigravity's built-in native
  PDF viewer handle `.pdf` files.
- **Open a specific PPT/Word document:** call `open_office_preview` with:
  - `file_path`: absolute path to the `.pptx`, `.ppt`, `.pptm`, `.ppsx`, `.pps`,
    `.odp`, `.docx`, `.doc`, `.docm`, `.rtf`, or `.odt` file.
  - `page` (optional, 1-based): jump straight to a specific slide or page.
  - `search_query` (optional): immediately highlight matching text on open.
  - `engine_mode` (optional): omit (or `""`) to use user's saved preference, or
    explicitly pass `"auto"`, `"office"`, or `"libreoffice"`.
  - `force_reconvert` (optional): set `true` after modifying a file on disk if
    you need to refresh the cached render immediately.
- **Open the file picker / recent documents view:** call `open_office_preview`
  with `{}` (empty arguments).
