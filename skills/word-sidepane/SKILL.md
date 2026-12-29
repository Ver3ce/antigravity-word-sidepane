---
name: word-sidepane
description: >-
  Collaborate with the user on local Microsoft Word (.docx) documents directly
  inside Antigravity's side pane (Word Sidepane Studio). Use when the user asks
  to open, read, edit, rewrite large sections, add comments, or collaborate on
  a Word file inside Antigravity's sidebar.
---

# Word Sidepane Studio 协作流程

当用户希望在 **Antigravity 侧边栏**里一边对话一边实时阅读、手动修改并让模型改写 Word (`.docx`) 文档时，使用 `word-sidepane_studio` MCP 服务：

1. **打开侧边栏视图**：调用 `word_sidepane_open`（传入 `path` 或空 `{}` 打开最近文档/文件选择器），自动在右侧 `aux_pane` 打开所见即所得 Word 编辑器。
2. **先读再改**：修改前务必调用 `word_sidepane_read` 获取精确的 0-based 段落索引、`paraId` 和当前内容（因为用户可能刚在侧边栏手改并自动落盘）。
3. **局部润色 / 批注**：调用 `word_sidepane_review_edit` 批量插入原生 Word 修订（`replacements` / `insertions` / `deletions`）与批注（`comments`）。
4. **大片章节改写 / 扩写**：调用 `word_sidepane_write_paragraphs`（支持 `replace_range`、`insert_after`、`append`、标题层级、中文字体 `fontEastAsia` 如 `宋体`、西文字体 `fontAscii` 如 `Times New Roman`，默认开启 `trackChanges: true` 方便用户审阅）。
5. **实时同步**：写入磁盘后，侧边栏会在约 1.5 秒内自动刷新并高亮最新改动段落；必要时也可再次调用 `word_sidepane_open(path, scrollToParaId)` 立即定位滚动。
6. **与方案一（`word-mcp-live`）并存**：如果同一个 `.docx` 正在被桌面 Microsoft Word 打开锁定，磁盘写入会提示文件被占用——此时要么关闭桌面 Word 用侧边栏编辑，要么直接切换到 `word-mcp-live` 工具进行桌面 Word 实时联动。
