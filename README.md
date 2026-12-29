# Word Sidepane Studio (`antigravity-word-sidepane`)

在 **Google Antigravity** 侧边栏（`aux_pane`）内直接阅读、所见即所得编辑本地 Word（`.docx`）文档，并与大模型实时双向同步协作写作的开源 **MCP App 插件**。

> An open-source **Google Antigravity MCP App plugin** that embeds a local WYSIWYG Word (`.docx`) editor right inside Antigravity's side pane (`aux_pane`) for real-time human + AI collaborative writing with native OOXML tracked changes and comments.

---

## 核心特性 / Features

- **单窗口侧边栏双向协作**：左侧对话框与模型沟通，右侧侧边栏实时阅读与手动修改同一个本地 `.docx` 文档，完全离线本地运行（零云端上传）。
- **原生 OOXML 无损编辑与修订**：
  - 支持 **编辑 / 修订（Tracked Changes）/ 查看** 三种模式切换；
  - 模型既可通过 `word_sidepane_review_edit` 做精准修订与侧边批注，也可通过 `word_sidepane_write_paragraphs` 直接改写或插入大片章节（支持标题层级、中文字体与西文字体分离、默认修订标红）。
- **实时同步 + 并发冲突保护**：
  - 手动编辑支持 `Ctrl + S` / 保存按钮（自动保存默认不勾选，可按需开启）；
  - 每 1.5 秒基于 SHA-256 哈希自动检测磁盘变动：模型改完自动热重载并高亮变动段；若本地有未保存编辑则弹出冲突条，一键选择「拉取 AI 最新版」或「以我的内容覆盖」，不丢稿。
- **划词联动对话框**：在侧边栏 Word 中划选任意文字，点击 **「引用到对话」**（注入 Antigravity 上下文胶囊）或一键 **「润色 / 扩写 / 加批注」**，保存最新改动后直接发送给模型原地改写。
- **深度中文办公与论文适配**：
  - 完整简体中文界面 + 全工具栏极速中文悬浮注释（带快捷键提示）；
  - 内置 **16 级标准 Word 中文字号**（`初号` ～ `八号`，精确到 `0.5pt` 半磅，如 `五号 10.5pt`、`小四 12pt`，支持直接输入中文或磅值）；
  - **自动扫描本机 Windows 已安装字体**（支持 `宋体`、`仿宋_GB2312`、`方正小标宋简体`、`华文中宋`、`微软雅黑`、`Times New Roman`、`Cambria` 等分组展示，新装中文字体自动发现）；
  - **原生高分屏中文文件管理器弹窗**：点击「浏览本地文件」调用 Per-Monitor DPI v2 高清、纯简体中文的 Windows 原生资源管理器挑选 `.docx`（macOS 支持原生 Finder 弹窗），直接拿到真实本地路径实现双向保存。

---

## 一键安装 / Quick Install

### 前置要求
- 已安装 **Google Antigravity**（桌面端）
- **Node.js >= 20** 与 `git`

### Windows（PowerShell 一键安装）

```powershell
git clone https://github.com/Ver3ce/antigravity-word-sidepane.git "$HOME\.gemini\config\plugins\word-sidepane"
Set-Location "$HOME\.gemini\config\plugins\word-sidepane"
npm install
```

### macOS / Linux（一键安装）

```bash
git clone https://github.com/Ver3ce/antigravity-word-sidepane.git ~/.gemini/config/plugins/word-sidepane && cd ~/.gemini/config/plugins/word-sidepane && npm install
```

> `npm install` 会通过 `postinstall` 自动完成依赖安装与前端单文件打包（`ui/dist/index.html`），通常耗时 15–30 秒。安装完成后 Antigravity 会自动发现该本地插件，无需手动编辑配置文件。

---

## 使用方式 / Usage

1. **打开侧边栏**：
   - **手动入口**：点击 Antigravity 右侧边栏的 **`+`** 菜单（或左侧全局侧边栏），选择 **「Word 协作」**；
   - **对话唤起**：直接在聊天框输入 *“在侧边栏打开我的 Word 文档”* 或 *“帮我在桌面新建一个 `方案.docx` 并在侧边栏打开”*。
2. **挑选本地文件**：点击顶栏文件名按钮 → **「浏览本地文件（打开文件管理器）」**，直接选取任意目录的 `.docx` 文档。
3. **开始人机协同写作**：
   - 你在侧边栏直接敲字排版，按 `Ctrl + S` 保存（或勾选「自动保存」）；
   - 划选段落点 **「引用到对话」** / **「润色」**，或直接在对话框里让模型改写整章、加批注、调格式；
   - 模型改完落盘后，侧边栏自动同步并高亮变动段落。

> **小提示（Windows 文件锁）**：如果同一个 `.docx` 文件同时被桌面版 Microsoft Word 打开锁定，侧边栏保存时会提示文件被占用——只需先关闭桌面 Word 窗口即可在侧边栏正常保存。

---

## MCP 工具一览

| 工具名 | 面向对象 | 说明 |
| :--- | :--- | :--- |
| `word_sidepane_open` | 模型 & 侧边栏入口 | 在 `aux_pane` / 全局侧栏打开或切换 `.docx`，支持定位高亮 `paraId` |
| `word_sidepane_read` | 模型 | 读取段落（含索引、`paraId`）、修订记录与批注 |
| `word_sidepane_review_edit` | 模型 | 批量应用原生 OOXML 修订（替换/插入/删除）、批注、接受/拒绝修订 |
| `word_sidepane_write_paragraphs` | 模型 | 大片段落/章节改写、插入、追加、删除（支持标题层级、中英字体分离、修订模式） |
| `word_sidepane_create` | 模型 | 新建 `.docx` 文档并设为当前活跃文档 |
| `word_sidepane_list_files` | 模型 | 列出桌面/指定目录与最近打开的 `.docx` 文件 |
| `app_*`（8 个） | 仅前端 UI | 二进制安全传输（绕开对话 1 MiB 轨迹限制）、哈希同步检测、冲突检测保存、系统字体扫描、原生文件管理器弹窗 |

---

## 开发与二次修改 / Development

```bash
# 类型检查
npm run typecheck

# 重新打包侧边栏单文件 HTML（服务端每次打开实时读取，无需重启 Antigravity）
npm run build:ui
```

项目结构：
```text
antigravity-word-sidepane/
├── plugin.json                  # Antigravity 插件清单
├── mcp_config.json              # MCP 服务端启动配置
├── assets/logo.svg              # 插件图标
├── skills/word-sidepane/        # 配套 Agent 协作规范 Skill
├── server/index.mjs             # Node.js MCP Server（stdio + OOXML + 本地同步 + 系统弹窗）
└── ui/                          # Vite + React + vite-plugin-singlefile 侧边栏前端
    ├── vite.config.ts           # 单文件打包 + 中文字号增强插件
    └── src/
        ├── App.tsx              # 双向同步、划词联动、文件选择、字体与中文提示
        ├── preflight.css        # Tailwind Preflight 重置
        └── styles.css           # 侧边栏视觉精修与深浅色适配
```

---

## 致谢与开源协议 / License & Credits

本项目基于 **Apache License 2.0** 开源（详见 [LICENSE](./LICENSE) 与 [NOTICE](./NOTICE)），底层复用了以下优秀开源项目：

- [eigenpal/docx-editor](https://github.com/eigenpal/docx-editor)（Apache-2.0）：提供 ProseMirror OOXML 渲染编辑器、选择性增量保存与无头修订引擎；
- [modelcontextprotocol/ext-apps](https://github.com/modelcontextprotocol/ext-apps) & [typescript-sdk](https://github.com/modelcontextprotocol/typescript-sdk)（MIT）：提供 SEP-1865 MCP Apps 交互协议与服务端 SDK。
