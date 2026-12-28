# Office 高保真侧边栏预览规则

`office-preview` 插件仅为 PowerPoint（`.pptx` / `.ppt` / `.pptm` / `.ppsx` / `.pps` / `.odp`）和 Word（`.docx` / `.doc` / `.docm` / `.rtf` / `.odt`）注册了自定义文件查看器（`file` 入口），用户直接点击链接或工作区文件栏即可高保真渲染。

- **不要对 `.pdf` 文件调用 `open_office_preview`**——PDF 文档继续交由 Antigravity 自带原生 PDF 预览器处理。
- 仅当用户明确要求由助手打开 PPT / Word、跳转到指定页码、搜索高亮，或 PPT / Word 体积超过 10 MB 需要从磁盘直连渲染时，调用 `office-preview_viewer` 的 `open_office_preview`。
- 当用户的消息或附带上下文包含 `[Office 框选批注]` 时：
  - 若框内提取文本已完整表达问题，直接基于框内文本简明高效作答，避免多余的整份文件读取；
  - 若用户询问的是图表、公式、配图、视觉排版，或框内提取文本为空/不完整，可使用 `read_file` 查看批注中提供的 `局部截图` PNG 文件以精准看图回答。
