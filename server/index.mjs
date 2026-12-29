import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import crypto from 'node:crypto';
import { execFile, execFileSync } from 'node:child_process';
import { promisify } from 'node:util';
import { fileURLToPath } from 'node:url';

const execFileAsync = promisify(execFile);
import { Server } from '@modelcontextprotocol/sdk/server/index.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import {
  CallToolRequestSchema,
  ListResourcesRequestSchema,
  ListToolsRequestSchema,
  ReadResourceRequestSchema,
} from '@modelcontextprotocol/sdk/types.js';
import {
  createEmptyDocument,
  createDocx,
  parseDocx,
  repackDocx,
} from '@eigenpal/docx-editor-core/headless';
import { DocxReviewer } from '@eigenpal/docx-editor-agents/server';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const PLUGIN_ROOT = path.resolve(__dirname, '..');
const APP_URI = 'ui://word-sidepane/app.html';
const APP_MIME = 'text/html;profile=mcp-app';

function getDataDir() {
  const arg = process.argv.find((a) => a.startsWith('--data-dir='));
  if (arg) return arg.slice('--data-dir='.length);
  return path.join(PLUGIN_ROOT, '.data');
}

const DATA_DIR = getDataDir();
const STATE_PATH = path.join(DATA_DIR, 'state.json');

function ensureDir(dir) {
  fs.mkdirSync(dir, { recursive: true });
}

function loadState() {
  try {
    if (fs.existsSync(STATE_PATH)) {
      return JSON.parse(fs.readFileSync(STATE_PATH, 'utf-8'));
    }
  } catch {
    // fallback to default state
  }
  return {
    activePath: '',
    recent: [],
    lastAiNote: '',
    lastEditedParaId: '',
  };
}

function saveState(state) {
  try {
    ensureDir(DATA_DIR);
    fs.writeFileSync(STATE_PATH, JSON.stringify(state, null, 2), 'utf-8');
  } catch {
    // non-fatal
  }
}

function getDesktopDir() {
  const home = os.homedir();
  const candidates = [
    path.join(home, 'Desktop'),
    path.join(home, 'OneDrive', 'Desktop'),
    path.join(home, 'OneDrive', '桌面'),
  ];
  for (const dir of candidates) {
    if (fs.existsSync(dir)) return dir;
  }
  return home;
}

function resolveDocxPath(inputPath, { allowMissing = false } = {}) {
  let raw = (inputPath || '').trim();
  if (!raw) {
    const st = loadState();
    raw = st.activePath || '';
  }
  if (!raw) {
    throw new Error('未指定 Word 文档路径，且当前没有已打开的文档。请先传入本地 .docx 路径。');
  }
  // Strip wrapping quotes if user pasted a Windows quoted path
  raw = raw.replace(/^["']|["']$/g, '');
  if (!path.isAbsolute(raw)) {
    raw = path.join(getDesktopDir(), raw);
  }
  if (!raw.toLowerCase().endsWith('.docx')) {
    raw += '.docx';
  }
  const resolved = path.resolve(raw);
  if (!allowMissing && !fs.existsSync(resolved)) {
    throw new Error(`找不到文档：${resolved}`);
  }
  return resolved;
}

function sha256Buffer(buf) {
  return crypto.createHash('sha256').update(buf).digest('hex');
}

function readFileAsArrayBuffer(filePath) {
  const nodeBuf = fs.readFileSync(filePath);
  const ab = nodeBuf.buffer.slice(nodeBuf.byteOffset, nodeBuf.byteOffset + nodeBuf.byteLength);
  return { nodeBuf, ab, hash: sha256Buffer(nodeBuf), stat: fs.statSync(filePath) };
}

function atomicWriteBuffer(filePath, data) {
  const nodeBuf = Buffer.isBuffer(data) ? data : Buffer.from(data);
  ensureDir(path.dirname(filePath));
  const tmpPath = `${filePath}.antigravity-tmp-${process.pid}-${Date.now()}`;
  try {
    fs.writeFileSync(tmpPath, nodeBuf);
    try {
      fs.renameSync(tmpPath, filePath);
    } catch (renameErr) {
      // On Windows, fallback to direct write if cross-device or lock race
      try {
        fs.unlinkSync(tmpPath);
      } catch {
        // ignore cleanup error
      }
      if (renameErr && (renameErr.code === 'EBUSY' || renameErr.code === 'EPERM' || renameErr.code === 'EACCES')) {
        throw new Error(
          `无法写入 ${path.basename(filePath)}：文件正被 Microsoft Word 或其他程序锁定。请先关闭桌面 Word 窗口（或改用方案一 word-mcp-live 实时编辑）后再试。`,
        );
      }
      fs.writeFileSync(filePath, nodeBuf);
    }
  } catch (err) {
    try {
      if (fs.existsSync(tmpPath)) fs.unlinkSync(tmpPath);
    } catch {
      // ignore
    }
    if (err && (err.code === 'EBUSY' || err.code === 'EPERM' || err.code === 'EACCES')) {
      throw new Error(
        `无法写入 ${path.basename(filePath)}：文件正被 Microsoft Word 或其他程序锁定。请先关闭桌面 Word 窗口（或改用方案一 word-mcp-live 实时编辑）后再试。`,
      );
    }
    throw err;
  }
  return { hash: sha256Buffer(nodeBuf), stat: fs.statSync(filePath) };
}

function recordActiveFile(filePath, opts = {}) {
  const st = loadState();
  st.activePath = filePath;
  const list = Array.isArray(st.recent) ? st.recent.filter((p) => p !== filePath) : [];
  list.unshift(filePath);
  st.recent = list.slice(0, 15);
  if (opts.lastAiNote !== undefined) st.lastAiNote = opts.lastAiNote;
  if (opts.lastEditedParaId !== undefined) st.lastEditedParaId = opts.lastEditedParaId;
  saveState(st);
  return st;
}

function listDocxInDir(dirPath) {
  const results = [];
  if (!dirPath || !fs.existsSync(dirPath)) return results;
  try {
    const entries = fs.readdirSync(dirPath, { withFileTypes: true });
    for (const entry of entries) {
      if (!entry.isFile()) continue;
      if (!entry.name.toLowerCase().endsWith('.docx')) continue;
      if (entry.name.startsWith('~$')) continue;
      const full = path.join(dirPath, entry.name);
      try {
        const stat = fs.statSync(full);
        results.push({
          path: full,
          name: entry.name,
          size: stat.size,
          mtimeMs: stat.mtimeMs,
        });
      } catch {
        // skip unreadable file
      }
    }
  } catch {
    // ignore
  }
  results.sort((a, b) => b.mtimeMs - a.mtimeMs);
  return results.slice(0, 40);
}

let cachedSystemFonts = null;

function getInstalledSystemFonts() {
  if (cachedSystemFonts) return cachedSystemFonts;
  const families = new Set();
  if (process.platform === 'win32') {
    try {
      const psCmd =
        "[Console]::OutputEncoding=[System.Text.Encoding]::UTF8; $r=@(); foreach($k in 'HKLM:\\SOFTWARE\\Microsoft\\Windows NT\\CurrentVersion\\Fonts','HKCU:\\SOFTWARE\\Microsoft\\Windows NT\\CurrentVersion\\Fonts'){ if(Test-Path $k){ (Get-ItemProperty $k).PSObject.Properties | Where-Object { $_.Name -notlike 'PS*' } | ForEach-Object { $r += $_.Name } } }; $r | ConvertTo-Json -Compress";
      const out = execFileSync('powershell.exe', ['-NoProfile', '-NonInteractive', '-Command', psCmd], {
        encoding: 'utf-8',
        windowsHide: true,
        timeout: 6000,
      });
      const parsed = JSON.parse(out || '[]');
      const entries = Array.isArray(parsed) ? parsed : [parsed];
      for (const rawEntry of entries) {
        if (typeof rawEntry !== 'string') continue;
        const entry = rawEntry.replace(/\s*\((?:TrueType|OpenType|All res|Type 1)\)\s*$/i, '').trim();
        for (const part of entry.split('&')) {
          let fam = part.trim();
          fam = fam
            .replace(
              /\s+(?:Bold|Italic|Oblique|Regular|Light|Semilight|Semibold|DemiBold|Demi|Medium|Black|Heavy|Thin|ExtraLight|UltraLight|ExtraBold|Narrow|Condensed|Extended|Roman|常规|粗体|斜体|细体|中等)(\s+(?:Bold|Italic|Oblique|Regular|Light|Semilight|Semibold|Medium|Black|Heavy|常规|粗体|斜体))*$/i,
              '',
            )
            .trim();
          if (fam && !fam.startsWith('@')) {
            families.add(fam);
          }
        }
      }
    } catch {
      // Ignore font scan errors; UI falls back cleanly to curated defaults
    }
  }
  cachedSystemFonts = Array.from(families).sort((a, b) => a.localeCompare(b, 'zh-CN'));
  return cachedSystemFonts;
}

async function openWindowsFileDialog({ mode = 'open', initialDir, defaultFileName = '新建协作文档.docx' } = {}) {
  const startDir = initialDir && fs.existsSync(initialDir) ? initialDir : getDesktopDir();

  if (process.platform === 'darwin') {
    const safeDir = startDir.replace(/"/g, '\\"');
    const safeName = (defaultFileName || '新建协作文档.docx').replace(/"/g, '\\"');
    const osaScript =
      mode === 'save'
        ? `POSIX path of (choose file name with prompt "新建 Word 文档并选择保存位置" default location POSIX file "${safeDir}" default name "${safeName}")`
        : `POSIX path of (choose file with prompt "选择要协作编辑的 Word 文档" of type {"org.openxmlformats.wordprocessingml.document", "docx"} default location POSIX file "${safeDir}")`;
    try {
      const { stdout } = await execFileAsync('osascript', ['-e', osaScript], {
        encoding: 'utf-8',
        timeout: 300000,
      });
      return (stdout || '').trim() || null;
    } catch {
      return null;
    }
  }

  if (process.platform !== 'win32') {
    throw new Error('原生文件管理器选择目前支持 Windows 与 macOS，Linux 请直接粘贴本地 .docx 路径打开。');
  }
  const safeDir = startDir.replace(/'/g, "''");
  const safeName = (defaultFileName || '新建协作文档.docx').replace(/'/g, "''");

  const dialogBody =
    mode === 'save'
      ? `
$dlg = New-Object System.Windows.Forms.SaveFileDialog
$dlg.Title = '新建 Word 文档并选择保存位置'
$dlg.Filter = 'Word 文档 (*.docx)|*.docx|所有文件 (*.*)|*.*'
$dlg.DefaultExt = 'docx'
$dlg.AddExtension = $true
$dlg.InitialDirectory = '${safeDir}'
$dlg.FileName = '${safeName}'
`
      : `
$dlg = New-Object System.Windows.Forms.OpenFileDialog
$dlg.Title = '选择要协作编辑的 Word 文档'
$dlg.Filter = 'Word 文档 (*.docx)|*.docx|所有文件 (*.*)|*.*'
$dlg.InitialDirectory = '${safeDir}'
$dlg.CheckFileExists = $true
`;

  const psScript = `
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$nativeCode = @"
using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Threading;
public static class AntigravityDialogNative {
    [DllImport("user32.dll", SetLastError = true)]
    public static extern bool SetProcessDpiAwarenessContext(IntPtr value);
    [DllImport("user32.dll")]
    public static extern bool SetProcessDPIAware();
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
    public static extern bool SetThreadPreferredUILanguages(uint dwFlags, IntPtr buf, out uint n);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
    public static extern bool SetProcessPreferredUILanguages(uint dwFlags, IntPtr buf, out uint n);
    [DllImport("kernel32.dll")]
    public static extern ushort SetThreadUILanguage(ushort langId);

    public static void InitHiDpiAndZhCn() {
        try {
            if (!SetProcessDpiAwarenessContext(new IntPtr(-4))) {
                SetProcessDPIAware();
            }
        } catch {
            try { SetProcessDPIAware(); } catch {}
        }
        try {
            uint n;
            // Clear PowerShell's default en-US MUI_CONSOLE_FILTER before any Shell/ComDlg loads
            SetThreadPreferredUILanguages(0x001, IntPtr.Zero, out n);
            SetThreadPreferredUILanguages(0, IntPtr.Zero, out n);
            SetProcessPreferredUILanguages(0, IntPtr.Zero, out n);
            IntPtr zhPtr = Marshal.StringToHGlobalUni("zh-CN\\0\\0");
            try {
                SetProcessPreferredUILanguages(8, zhPtr, out n);
                SetThreadPreferredUILanguages(8, zhPtr, out n);
            } finally {
                Marshal.FreeHGlobal(zhPtr);
            }
            SetThreadUILanguage(0x0804);
        } catch {}
        try {
            var zh = CultureInfo.GetCultureInfo("zh-CN");
            Thread.CurrentThread.CurrentUICulture = zh;
            Thread.CurrentThread.CurrentCulture = zh;
        } catch {}
    }
}
"@
Add-Type -TypeDefinition $nativeCode
[AntigravityDialogNative]::InitHiDpiAndZhCn()
Add-Type -AssemblyName System.Windows.Forms
[System.Windows.Forms.Application]::EnableVisualStyles()
$owner = New-Object System.Windows.Forms.Form
$owner.TopMost = $true
$owner.ShowInTaskbar = $false
$owner.Opacity = 0
$owner.StartPosition = 'Manual'
$owner.Location = New-Object System.Drawing.Point(-32000, -32000)
$owner.Show()
${dialogBody}
$res = $dlg.ShowDialog($owner)
$owner.Close()
$owner.Dispose()
if ($res -eq [System.Windows.Forms.DialogResult]::OK) { Write-Output $dlg.FileName }
`;

  const encoded = Buffer.from(psScript, 'utf16le').toString('base64');
  const { stdout } = await execFileAsync(
    'powershell.exe',
    ['-STA', '-NoProfile', '-NonInteractive', '-OutputFormat', 'Text', '-EncodedCommand', encoded],
    {
      encoding: 'utf-8',
      windowsHide: true,
      timeout: 300000,
    },
  );
  const picked = (stdout || '').trim();
  return picked || null;
}

function getRecentEntries() {
  const st = loadState();
  const out = [];
  for (const p of st.recent || []) {
    if (!p || !fs.existsSync(p)) continue;
    try {
      const stat = fs.statSync(p);
      out.push({
        path: p,
        name: path.basename(p),
        size: stat.size,
        mtimeMs: stat.mtimeMs,
        source: 'recent',
      });
    } catch {
      // skip
    }
  }
  return out;
}

function randomParaId() {
  return crypto.randomBytes(4).toString('hex').toUpperCase();
}

function nextRevisionId(doc) {
  let maxId = 0;
  const scan = (node) => {
    if (!node || typeof node !== 'object') return;
    if ((node.type === 'insertion' || node.type === 'deletion') && node.info?.id) {
      const n = Number(node.info.id);
      if (Number.isFinite(n) && n > maxId) maxId = n;
    }
    if (Array.isArray(node.content)) {
      for (const child of node.content) scan(child);
    }
    if (Array.isArray(node.rows)) {
      for (const r of node.rows) {
        if (Array.isArray(r.cells)) {
          for (const c of r.cells) scan(c);
        }
      }
    }
  };
  scan(doc?.package?.document);
  return maxId + 1;
}

function buildParagraphNode(spec, { trackChanges = false, author = 'Antigravity', revIdCounter }) {
  const text = typeof spec === 'string' ? spec : String(spec?.text ?? '');
  const headingLevel = typeof spec === 'object' ? spec?.headingLevel : undefined;
  const styleId =
    (typeof spec === 'object' && spec?.styleId) ||
    (headingLevel ? `Heading${headingLevel}` : undefined);

  const runFormatting = {};
  if (typeof spec === 'object') {
    if (spec.bold !== undefined) runFormatting.bold = Boolean(spec.bold);
    if (spec.italic !== undefined) runFormatting.italic = Boolean(spec.italic);
    if (spec.fontSizePt !== undefined) runFormatting.fontSize = Math.round(Number(spec.fontSizePt) * 2);
    if (spec.fontEastAsia || spec.fontAscii) {
      runFormatting.fontFamily = {};
      if (spec.fontEastAsia) runFormatting.fontFamily.eastAsia = spec.fontEastAsia;
      if (spec.fontAscii) {
        runFormatting.fontFamily.ascii = spec.fontAscii;
        runFormatting.fontFamily.hAnsi = spec.fontAscii;
      }
    }
  }

  const run = {
    type: 'run',
    ...(Object.keys(runFormatting).length > 0 ? { formatting: runFormatting } : {}),
    content: text ? [{ type: 'text', text }] : [],
  };

  let content = text ? [run] : [];
  if (trackChanges && text) {
    const id = revIdCounter.next();
    content = [
      {
        type: 'insertion',
        info: {
          id,
          author,
          date: new Date().toISOString(),
        },
        content: [run],
      },
    ];
  }

  const p = {
    type: 'paragraph',
    paraId: randomParaId(),
    ...(styleId ? { formatting: { styleId } } : {}),
    content,
  };
  return p;
}

function wrapParagraphAsDeleted(para, { author = 'Antigravity', revIdCounter }) {
  const runs = [];
  const collectRuns = (items) => {
    for (const item of items || []) {
      if (item.type === 'run') {
        runs.push(item);
      } else if (item.type === 'insertion' && Array.isArray(item.content)) {
        collectRuns(item.content);
      }
    }
  };
  collectRuns(para.content);
  if (runs.length === 0) return para;
  const id = revIdCounter.next();
  return {
    ...para,
    content: [
      {
        type: 'deletion',
        info: {
          id,
          author,
          date: new Date().toISOString(),
        },
        content: runs,
      },
    ],
  };
}

async function createBlankOrTextDocx(targetPath, { title, paragraphs, fontEastAsia } = {}) {
  const doc = createEmptyDocument();
  const revIdCounter = { cur: 1, next() { return this.cur++; } };
  const body = [];
  if (title) {
    body.push(
      buildParagraphNode(
        { text: title, headingLevel: 1, bold: true, fontEastAsia },
        { trackChanges: false, revIdCounter },
      ),
    );
  }
  if (Array.isArray(paragraphs) && paragraphs.length > 0) {
    for (const p of paragraphs) {
      const spec = typeof p === 'string' ? { text: p, fontEastAsia } : { ...p, fontEastAsia: p.fontEastAsia || fontEastAsia };
      body.push(buildParagraphNode(spec, { trackChanges: false, revIdCounter }));
    }
  }
  if (body.length === 0) {
    body.push(buildParagraphNode({ text: '', fontEastAsia }, { trackChanges: false, revIdCounter }));
  }
  doc.package.document.content = body;
  const buf = await createDocx(doc);
  return atomicWriteBuffer(targetPath, buf);
}

function readUiHtml() {
  const htmlPath = process.env.WORD_SIDEPANE_HTML || path.join(PLUGIN_ROOT, 'ui', 'dist', 'index.html');
  if (!fs.existsSync(htmlPath)) {
    throw new Error(`UI bundle missing at ${htmlPath}. Run "npm run build:ui" inside ${PLUGIN_ROOT}.`);
  }
  return fs.readFileSync(htmlPath, 'utf-8');
}

const TOOLS = [
  // ---- Model-facing tools ----
  {
    name: 'word_sidepane_open',
    title: 'Word 协作侧边栏',
    description:
      'Open or switch a local Word (.docx) document inside the Antigravity side pane (aux_pane) for real-time collaborative reading and WYSIWYG editing alongside chat. All arguments are optional; calling with {} opens the last active document or a file picker.',
    inputSchema: {
      type: 'object',
      properties: {
        path: {
          type: 'string',
          description: 'Optional absolute path (or Desktop filename) to a local .docx file.',
        },
        scrollToParaId: {
          type: 'string',
          description: 'Optional Word paragraph paraId to scroll to and briefly highlight.',
        },
      },
    },
    _meta: {
      ui: { resourceUri: APP_URI },
      'com.google.antigravity/ui': {
        entrypoints: [
          { type: 'aux_pane', title: 'Word 协作' },
          { type: 'global', title: 'Word 协作' },
        ],
      },
    },
  },
  {
    name: 'word_sidepane_read',
    title: 'Read Word Document',
    description:
      'Read the current (or specified) local Word (.docx) document with 0-based paragraph indices, paraIds, tracked changes, and comments. Always read before editing so paragraph indices and exact text match.',
    inputSchema: {
      type: 'object',
      properties: {
        path: { type: 'string', description: 'Optional .docx path (defaults to active sidepane document).' },
        startParagraph: { type: 'integer', description: 'Optional 0-based start paragraph index.' },
        endParagraph: { type: 'integer', description: 'Optional 0-based end paragraph index (inclusive).' },
      },
    },
  },
  {
    name: 'word_sidepane_review_edit',
    title: 'Tracked Changes & Comments Edit',
    description:
      'Apply native Word OOXML tracked changes (replacements, insertions, deletions), margin comments, comment replies, or accept/reject existing revisions on a local .docx file. Changes auto-sync to the open side pane within ~1.5 seconds.',
    inputSchema: {
      type: 'object',
      properties: {
        path: { type: 'string', description: 'Optional .docx path (defaults to active sidepane document).' },
        author: { type: 'string', description: 'Reviewer author name (default: Antigravity).' },
        replacements: {
          type: 'array',
          description: 'Tracked text replacements within existing paragraphs.',
          items: {
            type: 'object',
            properties: {
              paragraphIndex: { type: 'integer' },
              search: { type: 'string' },
              replaceWith: { type: 'string' },
            },
            required: ['paragraphIndex', 'search', 'replaceWith'],
          },
        },
        insertions: {
          type: 'array',
          description: 'Tracked text insertions inside a paragraph.',
          items: {
            type: 'object',
            properties: {
              paragraphIndex: { type: 'integer' },
              text: { type: 'string' },
              afterText: { type: 'string', description: 'Optional anchor phrase to insert after.' },
            },
            required: ['paragraphIndex', 'text'],
          },
        },
        deletions: {
          type: 'array',
          description: 'Tracked text deletions inside a paragraph.',
          items: {
            type: 'object',
            properties: {
              paragraphIndex: { type: 'integer' },
              search: { type: 'string' },
            },
            required: ['paragraphIndex', 'search'],
          },
        },
        comments: {
          type: 'array',
          description: 'Add native Word margin comments.',
          items: {
            type: 'object',
            properties: {
              paragraphIndex: { type: 'integer' },
              text: { type: 'string' },
              search: { type: 'string', description: 'Optional phrase inside paragraph to anchor comment.' },
            },
            required: ['paragraphIndex', 'text'],
          },
        },
        acceptChangeIds: { type: 'array', items: { type: 'integer' } },
        rejectChangeIds: { type: 'array', items: { type: 'integer' } },
        acceptAll: { type: 'boolean' },
        rejectAll: { type: 'boolean' },
        summary: { type: 'string', description: 'Short Chinese summary shown in sidepane sync toast.' },
      },
    },
  },
  {
    name: 'word_sidepane_write_paragraphs',
    title: 'Rewrite or Insert Large Sections',
    description:
      'Rewrite, insert, append, or delete whole paragraphs/chapters in a local .docx file while preserving styles, headers, footers, and other OOXML parts. Ideal for rewriting large sections or drafting multi-paragraph chapters. Supports optional tracked changes and Chinese/Latin font assignment.',
    inputSchema: {
      type: 'object',
      properties: {
        path: { type: 'string', description: 'Optional .docx path (defaults to active sidepane document).' },
        operation: {
          type: 'string',
          enum: ['replace_range', 'insert_after', 'insert_before', 'append', 'delete_range'],
          description: 'Structural operation on top-level paragraphs.',
        },
        startParagraph: {
          type: 'integer',
          description: '0-based top-level paragraph index (required except for append).',
        },
        endParagraph: {
          type: 'integer',
          description: '0-based inclusive end paragraph index for replace_range / delete_range.',
        },
        paragraphs: {
          type: 'array',
          description: 'New paragraphs to insert or replace with.',
          items: {
            type: 'object',
            properties: {
              text: { type: 'string' },
              headingLevel: { type: 'integer', enum: [1, 2, 3] },
              styleId: { type: 'string' },
              bold: { type: 'boolean' },
              italic: { type: 'boolean' },
              fontEastAsia: { type: 'string', description: 'e.g. "宋体", "黑体", "微软雅黑"' },
              fontAscii: { type: 'string', description: 'e.g. "Times New Roman", "Calibri"' },
              fontSizePt: { type: 'number', description: 'Font size in points, e.g. 12' },
            },
            required: ['text'],
          },
        },
        trackChanges: {
          type: 'boolean',
          description: 'Wrap inserted/deleted paragraphs as Word tracked changes (default: true).',
        },
        author: { type: 'string', description: 'Author name (default: Antigravity).' },
        summary: { type: 'string', description: 'Short Chinese summary shown in sidepane sync toast.' },
      },
      required: ['operation'],
    },
  },
  {
    name: 'word_sidepane_create',
    title: 'Create New Word Document',
    description: 'Create a new local .docx document with optional title and initial paragraphs, and set it as the active sidepane document.',
    inputSchema: {
      type: 'object',
      properties: {
        path: { type: 'string', description: 'Filename (saved to Desktop) or full absolute .docx path.' },
        title: { type: 'string', description: 'Optional Heading 1 title.' },
        paragraphs: { type: 'array', items: { type: 'string' }, description: 'Optional initial body paragraphs.' },
        fontEastAsia: { type: 'string', description: 'Optional default Chinese font, e.g. "宋体".' },
      },
      required: ['path'],
    },
  },
  {
    name: 'word_sidepane_list_files',
    title: 'List Local Word Documents',
    description: 'List .docx files in a directory (default: Desktop) and recently opened documents.',
    inputSchema: {
      type: 'object',
      properties: {
        dir: { type: 'string', description: 'Optional directory path to scan.' },
      },
    },
  },

  // ---- App-only tools (hidden from model, called by sidepane UI) ----
  {
    name: 'app_get_initial_state',
    description: 'App-only: get active file path and recent/desktop file list.',
    inputSchema: { type: 'object', properties: {} },
    _meta: { ui: { visibility: ['app'] } },
  },
  {
    name: 'app_load_docx',
    description: 'App-only: load a local .docx file as base64 with SHA-256 hash.',
    inputSchema: {
      type: 'object',
      properties: { path: { type: 'string' } },
      required: ['path'],
    },
    _meta: { ui: { visibility: ['app'] } },
  },
  {
    name: 'app_save_docx',
    description: 'App-only: save edited .docx base64 atomically with conflict detection.',
    inputSchema: {
      type: 'object',
      properties: {
        path: { type: 'string' },
        base64: { type: 'string' },
        expectedHash: { type: 'string' },
        force: { type: 'boolean' },
      },
      required: ['path', 'base64'],
    },
    _meta: { ui: { visibility: ['app'] } },
  },
  {
    name: 'app_check_sync',
    description: 'App-only: check if disk file hash changed since knownHash.',
    inputSchema: {
      type: 'object',
      properties: {
        path: { type: 'string' },
        knownHash: { type: 'string' },
      },
      required: ['path'],
    },
    _meta: { ui: { visibility: ['app'] } },
  },
  {
    name: 'app_list_docx',
    description: 'App-only: list recent and directory .docx files.',
    inputSchema: {
      type: 'object',
      properties: { dir: { type: 'string' } },
    },
    _meta: { ui: { visibility: ['app'] } },
  },
  {
    name: 'app_create_docx',
    description: 'App-only: create a blank .docx file and open it.',
    inputSchema: {
      type: 'object',
      properties: { path: { type: 'string' } },
      required: ['path'],
    },
    _meta: { ui: { visibility: ['app'] } },
  },
  {
    name: 'app_browse_docx',
    description: 'App-only: open native Windows File Explorer dialog to pick a local .docx file.',
    inputSchema: {
      type: 'object',
      properties: { initialDir: { type: 'string' } },
    },
    _meta: { ui: { visibility: ['app'] } },
  },
  {
    name: 'app_browse_save_docx',
    description: 'App-only: open native Windows Save File dialog to create a new .docx file.',
    inputSchema: {
      type: 'object',
      properties: {
        initialDir: { type: 'string' },
        defaultFileName: { type: 'string' },
      },
    },
    _meta: { ui: { visibility: ['app'] } },
  },
];

function okJson(summaryText, structured) {
  return {
    content: [{ type: 'text', text: summaryText }],
    structuredContent: structured,
  };
}

function appOk(data) {
  return {
    content: [{ type: 'text', text: JSON.stringify(data) }],
    structuredContent: data,
  };
}

function errResult(message) {
  return {
    isError: true,
    content: [{ type: 'text', text: message }],
    structuredContent: { error: message },
  };
}

async function handleTool(name, args = {}) {
  try {
    switch (name) {
      case 'word_sidepane_open': {
        const st = loadState();
        const candidate = (args.path || '').trim() || st.activePath;
        if (!candidate) {
          const files = listDocxInDir(getDesktopDir());
          return okJson(
            `已打开 Word 协作侧边栏（文件选择页）。桌面检测到 ${files.length} 个 .docx 文件。`,
            { action: 'picker', desktopCount: files.length },
          );
        }
        const resolved = resolveDocxPath(candidate);
        recordActiveFile(resolved);
        const stat = fs.statSync(resolved);
        const filename = path.basename(resolved);
        return okJson(
          `已在 Antigravity 侧边栏打开 Word 文档：${filename}\n路径：${resolved}（${stat.size} 字节）`,
          {
            path: resolved,
            filename,
            size: stat.size,
            mtimeMs: stat.mtimeMs,
            scrollToParaId: args.scrollToParaId || undefined,
          },
        );
      }

      case 'word_sidepane_read': {
        const resolved = resolveDocxPath(args.path);
        const { ab, hash, stat } = readFileAsArrayBuffer(resolved);
        const reviewer = await DocxReviewer.fromBuffer(ab, 'Antigravity');
        const allBlocks = reviewer.getContent();
        const start = Math.max(0, Number(args.startParagraph ?? 0));
        const end =
          args.endParagraph !== undefined
            ? Math.min(allBlocks.length - 1, Number(args.endParagraph))
            : Math.min(allBlocks.length - 1, start + 199);

        const lines = [];
        for (const blk of allBlocks) {
          if (blk.index < start || blk.index > end) continue;
          const idTag = blk.paraId ? ` (paraId=${blk.paraId})` : '';
          if (blk.type === 'table') {
            lines.push(`[${blk.index}]${idTag} [TABLE] ${JSON.stringify(blk.rows || blk.text || '')}`);
          } else {
            const prefix = blk.type === 'heading' ? `H${blk.level || 1}: ` : '';
            lines.push(`[${blk.index}]${idTag} ${prefix}${blk.text ?? ''}`);
          }
        }
        const changes = reviewer.getChanges();
        const comments = reviewer.getComments();
        const textOut = [
          `文档：${path.basename(resolved)}（${resolved}）`,
          `总块数：${allBlocks.length}，当前返回：${start}..${end}，修订数：${changes.length}，批注数：${comments.length}`,
          '--- 正文 ---',
          lines.join('\n'),
          changes.length > 0 ? `\n--- 修订记录 (${changes.length}) ---\n${JSON.stringify(changes.slice(0, 50))}` : '',
          comments.length > 0 ? `\n--- 批注 (${comments.length}) ---\n${JSON.stringify(comments.slice(0, 50))}` : '',
        ]
          .filter(Boolean)
          .join('\n');

        return okJson(textOut, {
          path: resolved,
          filename: path.basename(resolved),
          hash,
          mtimeMs: stat.mtimeMs,
          totalBlocks: allBlocks.length,
          changeCount: changes.length,
          commentCount: comments.length,
        });
      }

      case 'word_sidepane_review_edit': {
        const resolved = resolveDocxPath(args.path);
        const author = args.author || 'Antigravity';
        const { ab } = readFileAsArrayBuffer(resolved);
        const reviewer = await DocxReviewer.fromBuffer(ab, author);
        const errors = [];
        let applied = 0;
        let lastParaId = '';

        const blocks = reviewer.getContent();
        const findParaId = (idx) => blocks.find((b) => b.index === idx)?.paraId || '';

        if (args.acceptAll) {
          applied += reviewer.acceptAll();
        }
        if (args.rejectAll) {
          applied += reviewer.rejectAll();
        }
        for (const id of args.acceptChangeIds || []) {
          try {
            reviewer.acceptChange(id);
            applied++;
          } catch (e) {
            errors.push(`acceptChange(${id}): ${e.message}`);
          }
        }
        for (const id of args.rejectChangeIds || []) {
          try {
            reviewer.rejectChange(id);
            applied++;
          } catch (e) {
            errors.push(`rejectChange(${id}): ${e.message}`);
          }
        }
        for (const rep of args.replacements || []) {
          try {
            reviewer.replace({
              paragraphIndex: rep.paragraphIndex,
              search: rep.search,
              replaceWith: rep.replaceWith,
              author,
            });
            applied++;
            lastParaId = findParaId(rep.paragraphIndex) || lastParaId;
          } catch (e) {
            errors.push(`replace[${rep.paragraphIndex}]: ${e.message}`);
          }
        }
        for (const ins of args.insertions || []) {
          try {
            reviewer.proposeInsertion({
              paragraphIndex: ins.paragraphIndex,
              text: ins.text,
              after: ins.afterText,
              author,
            });
            applied++;
            lastParaId = findParaId(ins.paragraphIndex) || lastParaId;
          } catch (e) {
            errors.push(`insert[${ins.paragraphIndex}]: ${e.message}`);
          }
        }
        for (const del of args.deletions || []) {
          try {
            reviewer.proposeDeletion({
              paragraphIndex: del.paragraphIndex,
              search: del.search,
              author,
            });
            applied++;
            lastParaId = findParaId(del.paragraphIndex) || lastParaId;
          } catch (e) {
            errors.push(`delete[${del.paragraphIndex}]: ${e.message}`);
          }
        }
        for (const cmt of args.comments || []) {
          try {
            reviewer.addComment({
              paragraphIndex: cmt.paragraphIndex,
              text: cmt.text,
              search: cmt.search,
              author,
            });
            applied++;
            lastParaId = findParaId(cmt.paragraphIndex) || lastParaId;
          } catch (e) {
            errors.push(`comment[${cmt.paragraphIndex}]: ${e.message}`);
          }
        }

        const outBuf = await reviewer.toBuffer();
        const { hash, stat } = atomicWriteBuffer(resolved, outBuf);
        const note = args.summary || `AI 已应用 ${applied} 处修订/批注`;
        recordActiveFile(resolved, { lastAiNote: note, lastEditedParaId: lastParaId });

        return okJson(
          `${note}（文件：${path.basename(resolved)}）${errors.length ? `\n部分条目警告：${errors.join('; ')}` : ''}`,
          {
            path: resolved,
            filename: path.basename(resolved),
            applied,
            errors,
            hash,
            mtimeMs: stat.mtimeMs,
            scrollToParaId: lastParaId || undefined,
          },
        );
      }

      case 'word_sidepane_write_paragraphs': {
        const resolved = resolveDocxPath(args.path);
        const author = args.author || 'Antigravity';
        const trackChanges = args.trackChanges !== false;
        const { ab } = readFileAsArrayBuffer(resolved);
        const doc = await parseDocx(ab);
        const content = doc.package.document.content;

        // Map top-level paragraph positions in doc.package.document.content
        const topParaSlots = [];
        for (let i = 0; i < content.length; i++) {
          if (content[i]?.type === 'paragraph') {
            topParaSlots.push(i);
          }
        }

        let revSeq = nextRevisionId(doc);
        const revIdCounter = { next: () => revSeq++ };
        const newNodes = (args.paragraphs || []).map((spec) =>
          buildParagraphNode(spec, { trackChanges, author, revIdCounter }),
        );
        let firstInsertedParaId = newNodes[0]?.paraId || '';

        const op = args.operation;
        if (op === 'append') {
          content.push(...newNodes);
        } else {
          const sp = Number(args.startParagraph);
          if (!Number.isInteger(sp) || sp < 0 || sp >= topParaSlots.length) {
            return errResult(
              `startParagraph=${sp} 超出范围（当前顶级段落数为 ${topParaSlots.length}，索引 0..${Math.max(0, topParaSlots.length - 1)}）。`,
            );
          }
          const startSlot = topParaSlots[sp];

          if (op === 'insert_before') {
            content.splice(startSlot, 0, ...newNodes);
          } else if (op === 'insert_after') {
            content.splice(startSlot + 1, 0, ...newNodes);
          } else if (op === 'replace_range' || op === 'delete_range') {
            const ep = args.endParagraph !== undefined ? Number(args.endParagraph) : sp;
            if (!Number.isInteger(ep) || ep < sp || ep >= topParaSlots.length) {
              return errResult(`endParagraph=${ep} 无效（需满足 ${sp} <= endParagraph < ${topParaSlots.length}）。`);
            }
            const endSlot = topParaSlots[ep];
            if (trackChanges) {
              // Mark existing paragraphs in range as deleted (preserving non-paragraph blocks), then insert new paragraphs right after
              const replacementSlice = [];
              for (let slot = startSlot; slot <= endSlot; slot++) {
                const blk = content[slot];
                if (blk?.type === 'paragraph') {
                  replacementSlice.push(wrapParagraphAsDeleted(blk, { author, revIdCounter }));
                } else {
                  replacementSlice.push(blk);
                }
              }
              if (op === 'replace_range') {
                replacementSlice.push(...newNodes);
              }
              if (!firstInsertedParaId && replacementSlice[0]?.paraId) {
                firstInsertedParaId = replacementSlice[0].paraId;
              }
              content.splice(startSlot, endSlot - startSlot + 1, ...replacementSlice);
            } else {
              const delCount = endSlot - startSlot + 1;
              if (op === 'replace_range') {
                content.splice(startSlot, delCount, ...newNodes);
              } else {
                content.splice(startSlot, delCount);
              }
            }
          } else {
            return errResult(`不支持的 operation: ${op}`);
          }
        }

        const outBuf = await repackDocx(doc, ab);
        const { hash, stat } = atomicWriteBuffer(resolved, outBuf);
        const note =
          args.summary ||
          `AI 已执行 ${op}（写入 ${newNodes.length} 段${trackChanges ? '，修订模式' : ''}）`;
        recordActiveFile(resolved, { lastAiNote: note, lastEditedParaId: firstInsertedParaId });

        return okJson(`${note}\n文件：${resolved}`, {
          path: resolved,
          filename: path.basename(resolved),
          operation: op,
          insertedCount: newNodes.length,
          trackChanges,
          hash,
          mtimeMs: stat.mtimeMs,
          scrollToParaId: firstInsertedParaId || undefined,
        });
      }

      case 'word_sidepane_create': {
        const resolved = resolveDocxPath(args.path, { allowMissing: true });
        const { hash, stat } = await createBlankOrTextDocx(resolved, {
          title: args.title,
          paragraphs: args.paragraphs,
          fontEastAsia: args.fontEastAsia,
        });
        recordActiveFile(resolved, { lastAiNote: '已新建 Word 文档' });
        return okJson(`已创建 Word 文档：${resolved}`, {
          path: resolved,
          filename: path.basename(resolved),
          hash,
          mtimeMs: stat.mtimeMs,
        });
      }

      case 'word_sidepane_list_files': {
        const dir = args.dir ? path.resolve(args.dir) : getDesktopDir();
        const files = listDocxInDir(dir);
        const recent = getRecentEntries();
        const st = loadState();
        const summary = [
          st.activePath ? `当前侧边栏文档：${st.activePath}` : '当前侧边栏未打开文档',
          `扫描目录（${dir}）找到 ${files.length} 个 .docx 文件：`,
          ...files.slice(0, 15).map((f) => `- ${f.name} (${f.path})`),
        ].join('\n');
        return okJson(summary, { activePath: st.activePath || '', dir, recent, files });
      }

      // ---- App-only tool handlers ----
      case 'app_get_initial_state': {
        const st = loadState();
        const activePath = st.activePath && fs.existsSync(st.activePath) ? st.activePath : '';
        return appOk({
          activePath,
          recent: getRecentEntries(),
          files: listDocxInDir(getDesktopDir()),
          systemFonts: getInstalledSystemFonts(),
        });
      }

      case 'app_load_docx': {
        const resolved = resolveDocxPath(args.path);
        const { nodeBuf, hash, stat } = readFileAsArrayBuffer(resolved);
        recordActiveFile(resolved);
        return appOk({
          path: resolved,
          filename: path.basename(resolved),
          base64: nodeBuf.toString('base64'),
          hash,
          mtimeMs: stat.mtimeMs,
          size: stat.size,
        });
      }

      case 'app_save_docx': {
        const resolved = resolveDocxPath(args.path, { allowMissing: true });
        if (!args.force && args.expectedHash && fs.existsSync(resolved)) {
          const current = readFileAsArrayBuffer(resolved);
          if (current.hash !== args.expectedHash) {
            return appOk({
              saved: false,
              conflict: true,
              diskHash: current.hash,
              mtimeMs: current.stat.mtimeMs,
              message: '磁盘上的文档刚刚被 AI 或外部修改，请先决定拉取最新版或覆盖保存。',
            });
          }
        }
        const buf = Buffer.from(args.base64, 'base64');
        const { hash, stat } = atomicWriteBuffer(resolved, buf);
        recordActiveFile(resolved, { lastAiNote: '' });
        return appOk({
          saved: true,
          conflict: false,
          hash,
          mtimeMs: stat.mtimeMs,
        });
      }

      case 'app_check_sync': {
        const resolved = resolveDocxPath(args.path, { allowMissing: true });
        if (!fs.existsSync(resolved)) {
          return appOk({ exists: false, changed: false });
        }
        const { hash, stat } = readFileAsArrayBuffer(resolved);
        const st = loadState();
        const changed = Boolean(args.knownHash && hash !== args.knownHash);
        return appOk({
          exists: true,
          changed,
          hash,
          mtimeMs: stat.mtimeMs,
          lastAiNote: st.activePath === resolved ? st.lastAiNote || '' : '',
          lastEditedParaId: st.activePath === resolved ? st.lastEditedParaId || '' : '',
        });
      }

      case 'app_list_docx': {
        const dir = args.dir ? path.resolve(args.dir) : getDesktopDir();
        return appOk({
          dir,
          recent: getRecentEntries(),
          files: listDocxInDir(dir),
        });
      }

      case 'app_create_docx': {
        const resolved = resolveDocxPath(args.path, { allowMissing: true });
        await createBlankOrTextDocx(resolved, { fontEastAsia: '宋体' });
        recordActiveFile(resolved, { lastAiNote: '' });
        return appOk({
          path: resolved,
          filename: path.basename(resolved),
        });
      }

      case 'app_browse_docx': {
        const st = loadState();
        const defaultDir =
          args.initialDir ||
          (st.activePath && fs.existsSync(path.dirname(st.activePath)) ? path.dirname(st.activePath) : getDesktopDir());
        const picked = await openWindowsFileDialog({ mode: 'open', initialDir: defaultDir });
        if (!picked) {
          return appOk({ cancelled: true });
        }
        return appOk({
          cancelled: false,
          path: picked,
          filename: path.basename(picked),
        });
      }

      case 'app_browse_save_docx': {
        const st = loadState();
        const defaultDir =
          args.initialDir ||
          (st.activePath && fs.existsSync(path.dirname(st.activePath)) ? path.dirname(st.activePath) : getDesktopDir());
        const picked = await openWindowsFileDialog({
          mode: 'save',
          initialDir: defaultDir,
          defaultFileName: args.defaultFileName || '新建协作文档.docx',
        });
        if (!picked) {
          return appOk({ cancelled: true });
        }
        const resolved = resolveDocxPath(picked, { allowMissing: true });
        await createBlankOrTextDocx(resolved, { fontEastAsia: '宋体' });
        recordActiveFile(resolved, { lastAiNote: '' });
        return appOk({
          cancelled: false,
          path: resolved,
          filename: path.basename(resolved),
        });
      }

      default:
        return errResult(`Unknown tool: ${name}`);
    }
  } catch (err) {
    return errResult(err instanceof Error ? err.message : String(err));
  }
}

const server = new Server(
  { name: 'word-sidepane', version: '1.0.0' },
  {
    capabilities: {
      tools: {},
      resources: {},
    },
  },
);

server.setRequestHandler(ListToolsRequestSchema, async () => ({
  tools: TOOLS,
}));

server.setRequestHandler(CallToolRequestSchema, async (request) => {
  const { name, arguments: args } = request.params;
  return await handleTool(name, args || {});
});

server.setRequestHandler(ListResourcesRequestSchema, async () => ({
  resources: [
    {
      uri: APP_URI,
      name: 'Word Sidepane Studio',
      description: 'Interactive WYSIWYG Word (.docx) collaborative editor for Antigravity side pane.',
      mimeType: APP_MIME,
      _meta: {
        ui: {
          prefersBorder: false,
        },
      },
    },
  ],
}));

server.setRequestHandler(ReadResourceRequestSchema, async (request) => {
  if (request.params.uri !== APP_URI) {
    throw new Error(`Unknown resource: ${request.params.uri}`);
  }
  const html = readUiHtml();
  return {
    contents: [
      {
        uri: APP_URI,
        mimeType: APP_MIME,
        text: html,
        _meta: {
          ui: {
            prefersBorder: false,
          },
        },
      },
    ],
  };
});

const transport = new StdioServerTransport();
await server.connect(transport);
