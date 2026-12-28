# Office 高保真预览 (`office-preview`) v1.2.0

一个面向 **Google Antigravity** 的右侧辅助面板（Side Pane）高保真 Office 文档预览插件，支持 PowerPoint 与 Word 共 11 种常见格式直接点击预览、透明划词复制、钢笔框选批注并与对话助手联动，同时完全保留 Antigravity 原生内置的 `.pdf` 预览器。

> **English Summary**: A high-fidelity side-pane Office document preview plugin (MCP App) for Google Antigravity. Supports PowerPoint (`.pptx`, `.ppt`, `.pptm`, `.ppsx`, `.pps`, `.odp`) and Word (`.docx`, `.doc`, `.docm`, `.rtf`, `.odt`) via native Microsoft Office / WPS Office / LibreOffice print-quality rendering, with a native-PDF-style floating toolbar, text selection, box-select annotations linked to chat, and automatic live reload on save.

---

## 核心特性

- **原生文件查看器直开**：接管 `.pptx` / `.ppt` / `.pptm` / `.ppsx` / `.pps` / `.odp` / `.docx` / `.doc` / `.docm` / `.rtf` / `.odt` 共 11 种后缀，在 Antigravity 对话或工作区文件栏中点击即可直接在右侧标签内高保真渲染（不占用左侧主菜单栏，不接管 `.pdf`）。
- **打印级高分辨率渲染**：Word 采用打印级导出（`OptimizeFor=0`，清晰保留内嵌工程图/图表 220–300 DPI 细节），PPT 完整保留隐藏幻灯片并准确对齐页码；前端按缩放档位自适应 `180 / 240 / 300 / 360 DPI` 超清渲染。
- **懒启动独立 COM 进程池 + 多引擎容灾**：
  - Windows 优先调用本机 **Microsoft Office** COM，自动兼容 **WPS Office** 轻量化回落与 **LibreOffice Headless** 兜底；
  - Word / PowerPoint 按需独立启动，闲置 3 分钟自动释放 COM 进程，日常空闲 CPU 为 0%；
  - 内置纯 Python OLE2 CFBF 加密文档预检，防密码弹窗卡死；支持 Win32 Job Object 与超时孤儿进程回收。
- **极简居中调节条与自适应缩放**：集成 `< [ 1 ] / N >` 翻页、`- [ 100% ] +` 缩放，以及按页面比例智能在「适合页面 / 适合宽度 / 适合高度」间切换的一键适配按钮；右上角极简保留演讲者备注（仅含备注的 PPT 显示）、钢笔框选批注与重新渲染。
- **页面透明划词复制 & 钢笔框选批注**：支持直接在页面上划词复制，也支持点击钢笔图标（或按 `P` / `Shift+拖拽`）拉框评论，自动附带框内文字与高清局部截图发送至对话；文档在外部或被助手修改保存后，后台自动原位无闪烁刷新，并清除已处理的旧批注。
- **纯本地离线运行**：前端单文件打包零外部网络请求（严格 CSP），不上传任何文档到第三方服务器，且内置 UNC/SMB 路径防护与缓存大小上限（LRU 自动淘汰）。

---

## 环境要求

1. **Google Antigravity**（桌面端）
2. **Python >= 3.10**（确保终端中 `python` 命令可用）
3. 至少安装以下**任一**本机办公/转换引擎：
   - **Windows（推荐）**：Microsoft Office（Word / PowerPoint）、WPS Office 或 LibreOffice
   - **macOS / Linux**：LibreOffice（`soffice`）

> 普通用户安装**无需 Node.js**：本仓库已包含预编译好的前端产物 [`app/index.html`](app/index.html)。

---

## 快速安装

### 方式一：Git 克隆安装（推荐，Windows PowerShell）

```powershell
# 1. 克隆到 Antigravity 插件目录
git clone https://github.com/Tao-123-yuan/antigravity-office-preview.git "$env:USERPROFILE\.gemini\config\plugins\office-preview"

# 2. 创建插件专属 Python 虚拟环境并安装依赖（服务端会自动加载 .venv）
cd "$env:USERPROFILE\.gemini\config\plugins\office-preview"
python -m venv .venv
.\.venv\Scripts\pip install -r requirements.txt
```

### 方式二：下载压缩包安装（无需 Git）

1. 前往本仓库的 **[Releases](https://github.com/Tao-123-yuan/antigravity-office-preview/releases)** 页面下载最新版 `office-preview-v1.2.0.zip`（或点击页面右上角 **Code → Download ZIP**）。
2. 将压缩包解压到 Antigravity 插件目录：
   - Windows：`%USERPROFILE%\.gemini\config\plugins\office-preview\`（确保 `plugin.json` 直接位于该目录下）
3. 在该目录打开终端，创建虚拟环境并安装依赖：
   ```powershell
   python -m venv .venv
   .\.venv\Scripts\pip install -r requirements.txt
   ```

### macOS / Linux（通过 LibreOffice）

```bash
git clone https://github.com/Tao-123-yuan/antigravity-office-preview.git ~/.gemini/config/plugins/office-preview
cd ~/.gemini/config/plugins/office-preview
pip install -r requirements.txt
# 并确保系统已安装 LibreOffice（soffice 在 PATH 或 /Applications/LibreOffice.app 中）
```
> 若 macOS/Linux 系统仅有 `python3` 而无 `python` 命令，请将 `mcp_config.json` 中的 `"command": "python"` 修改为 `"python3"`（或虚拟环境中的 `python3` 绝对路径）。

### 启用插件

安装完成后，刷新或重启 Antigravity 桌面端，在 **Plugins / 插件** 中确认 **Office 高保真预览** 已启用，随后直接点击对话或文件栏中的 `.pptx` / `.docx` 等文件即可在右侧面板高保真预览。

---

## 常用快捷键

| 快捷键 | 功能 |
| --- | --- |
| `←` / `→` / `PageUp` / `PageDown` / `Space` / `Shift+Space` | 翻页（单页模式） |
| `Home` / `End` | 跳转到首页 / 末页 |
| `+` / `-` / `Ctrl+滚轮` | 放大 / 缩小 |
| `0` | 智能切换适合页面 / 适合宽度 / 适合高度 |
| `Ctrl+F` | 全文搜索（`Enter` 下一处、`Shift+Enter` 上一处） |
| `B` | 展开 / 收起左侧缩略图与大纲抽屉 |
| `P` 或 `Shift+拖拽` | 进入钢笔框选批注模式（`Esc` 退出） |

---

## 目录结构

```text
office-preview/
├── plugin.json                # Antigravity 插件清单
├── mcp_config.json            # MCP Server 启动配置
├── requirements.txt           # Python 依赖清单
├── app/
│   └── index.html             # 预编译单文件 MCP App 前端界面（零外部依赖）
├── assets/
│   └── logo.svg               # 插件图标
├── rules/
│   └── AGENTS.md              # 配套助手路由与批注响应规则
├── skills/
│   └── office-preview/
│       └── SKILL.md           # 配套技能说明
├── server/
│   ├── server.py              # MCP Server 与工具注册入口
│   ├── document_engine.py     # 文档缓存、高分渲染、搜索与批注引擎
│   ├── converter.py           # 多引擎转换调度与进程池管理
│   ├── com_worker.py          # Windows STA COM 独立渲染工作进程
│   └── test_office_preview.py # 自动化回归测试套件
└── ui/                        # 前端 TypeScript + Vite 源码（二次开发用）
```

---

## 二次开发与测试

### 重新编译前端 UI（需要 Node.js >= 20.11）

```bash
cd ui
npm install
npm run build
```

构建产物会自动输出到 `app/index.html`（也可以通过环境变量 `OFFICE_PREVIEW_OUT_DIR` 指定输出目录）。

### 运行后端回归测试

```powershell
python server/test_office_preview.py
```

---

## License

[MIT](LICENSE)
