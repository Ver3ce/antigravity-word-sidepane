import React, { useCallback, useEffect, useRef, useState } from 'react';
import {
  App as McpApp,
  applyDocumentTheme,
  applyHostStyleVariables,
} from '@modelcontextprotocol/ext-apps';
import {
  DocxEditor,
  type DocxEditorRef,
  type EditorMode,
} from '@eigenpal/docx-editor-react';
import zhCN from '@eigenpal/docx-editor-i18n/zh-CN';

interface CuratedFontOption {
  name: string;
  fontFamily: string;
  category: 'serif' | 'sans-serif' | 'monospace' | 'other';
  matchKeys?: string[];
  alwaysShow?: boolean;
}

const CURATED_FONTS: CuratedFontOption[] = [
  // ---- 中文衬线 / 论文与公文标准 ----
  { name: '宋体', fontFamily: '"宋体", "SimSun", serif', category: 'serif', matchKeys: ['simsun', '宋体'], alwaysShow: true },
  { name: '新宋体', fontFamily: '"新宋体", "NSimSun", serif', category: 'serif', matchKeys: ['nsimsun', '新宋体'] },
  { name: '仿宋', fontFamily: '"仿宋", "FangSong", serif', category: 'serif', matchKeys: ['fangsong', '仿宋'], alwaysShow: true },
  { name: '仿宋_GB2312', fontFamily: '"仿宋_GB2312", "仿宋", serif', category: 'serif', matchKeys: ['仿宋_gb2312', 'fangsong_gb2312'] },
  { name: '楷体', fontFamily: '"楷体", "KaiTi", serif', category: 'serif', matchKeys: ['kaiti', '楷体'], alwaysShow: true },
  { name: '楷体_GB2312', fontFamily: '"楷体_GB2312", "楷体", serif', category: 'serif', matchKeys: ['楷体_gb2312', 'kaiti_gb2312'] },
  { name: '方正小标宋简体', fontFamily: '"方正小标宋简体", "宋体", serif', category: 'serif', matchKeys: ['方正小标宋简体', '小标宋'] },
  { name: '华文中宋', fontFamily: '"华文中宋", "STZhongsong", serif', category: 'serif', matchKeys: ['华文中宋', 'stzhongsong'] },
  { name: '华文宋体', fontFamily: '"华文宋体", "STSong", serif', category: 'serif', matchKeys: ['华文宋体', 'stsong'] },
  { name: '华文仿宋', fontFamily: '"华文仿宋", "STFangsong", serif', category: 'serif', matchKeys: ['华文仿宋', 'stfangsong'] },
  { name: '华文楷体', fontFamily: '"华文楷体", "STKaiti", serif', category: 'serif', matchKeys: ['华文楷体', 'stkaiti'] },
  { name: 'Noto Serif SC', fontFamily: '"Noto Serif SC", "思源宋体", serif', category: 'serif', matchKeys: ['noto serif sc', '思源宋体'] },
  { name: 'Source Han Serif SC', fontFamily: '"Source Han Serif SC", "Noto Serif SC", serif', category: 'serif', matchKeys: ['source han serif sc'] },
  { name: '隶书', fontFamily: '"隶书", "LiSu", serif', category: 'serif', matchKeys: ['隶书', 'lisu'] },
  { name: '华文行楷', fontFamily: '"华文行楷", "STXingkai", serif', category: 'serif', matchKeys: ['华文行楷', 'stxingkai'] },
  { name: '华文隶书', fontFamily: '"华文隶书", "STLiti", serif', category: 'serif', matchKeys: ['华文隶书', 'stliti'] },
  { name: '华文新魏', fontFamily: '"华文新魏", "STXinwei", serif', category: 'serif', matchKeys: ['华文新魏', 'stxinwei'] },
  { name: '方正舒体', fontFamily: '"方正舒体", "FZShuTi", serif', category: 'serif', matchKeys: ['方正舒体', 'fzshuti'] },
  { name: '方正姚体', fontFamily: '"方正姚体", "FZYaoti", serif', category: 'serif', matchKeys: ['方正姚体', 'fzyaoti'] },
  // ---- 西文衬线 / 学术期刊 ----
  { name: 'Times New Roman', fontFamily: '"Times New Roman", Times, serif', category: 'serif', matchKeys: ['times new roman'], alwaysShow: true },
  { name: 'Cambria', fontFamily: 'Cambria, Georgia, serif', category: 'serif', matchKeys: ['cambria'] },
  { name: 'Georgia', fontFamily: 'Georgia, serif', category: 'serif', matchKeys: ['georgia'], alwaysShow: true },
  { name: 'Garamond', fontFamily: 'Garamond, serif', category: 'serif', matchKeys: ['garamond'] },
  { name: 'Palatino Linotype', fontFamily: '"Palatino Linotype", Georgia, serif', category: 'serif', matchKeys: ['palatino linotype'] },
  { name: 'Book Antiqua', fontFamily: '"Book Antiqua", Georgia, serif', category: 'serif', matchKeys: ['book antiqua'] },
  { name: 'Century Schoolbook', fontFamily: '"Century Schoolbook", serif', category: 'serif', matchKeys: ['century schoolbook'] },

  // ---- 中文无衬线 / 现代办公 ----
  { name: '微软雅黑', fontFamily: '"微软雅黑", "Microsoft YaHei", sans-serif', category: 'sans-serif', matchKeys: ['microsoft yahei', '微软雅黑'], alwaysShow: true },
  { name: '黑体', fontFamily: '"黑体", "SimHei", sans-serif', category: 'sans-serif', matchKeys: ['simhei', '黑体'], alwaysShow: true },
  { name: '等线', fontFamily: '"等线", "DengXian", sans-serif', category: 'sans-serif', matchKeys: ['dengxian', '等线'], alwaysShow: true },
  { name: '华文细黑', fontFamily: '"华文细黑", "STXihei", sans-serif', category: 'sans-serif', matchKeys: ['华文细黑', 'stxihei'] },
  { name: '方正粗黑宋简体', fontFamily: '"方正粗黑宋简体", "黑体", sans-serif', category: 'sans-serif', matchKeys: ['方正粗黑宋简体'] },
  { name: '幼圆', fontFamily: '"幼圆", "YouYuan", sans-serif', category: 'sans-serif', matchKeys: ['幼圆', 'youyuan'] },
  { name: 'Noto Sans SC', fontFamily: '"Noto Sans SC", "思源黑体", sans-serif', category: 'sans-serif', matchKeys: ['noto sans sc', '思源黑体'] },
  // ---- 西文无衬线 ----
  { name: 'Calibri', fontFamily: 'Calibri, sans-serif', category: 'sans-serif', matchKeys: ['calibri'], alwaysShow: true },
  { name: 'Arial', fontFamily: 'Arial, Helvetica, sans-serif', category: 'sans-serif', matchKeys: ['arial'], alwaysShow: true },
  { name: 'Segoe UI', fontFamily: '"Segoe UI", sans-serif', category: 'sans-serif', matchKeys: ['segoe ui'] },
  { name: 'Inter', fontFamily: 'Inter, sans-serif', category: 'sans-serif', matchKeys: ['inter'] },
  { name: 'Roboto', fontFamily: 'Roboto, sans-serif', category: 'sans-serif', matchKeys: ['roboto'] },
  { name: 'Verdana', fontFamily: 'Verdana, sans-serif', category: 'sans-serif', matchKeys: ['verdana'] },
  { name: 'Tahoma', fontFamily: 'Tahoma, sans-serif', category: 'sans-serif', matchKeys: ['tahoma'] },
  { name: 'Trebuchet MS', fontFamily: '"Trebuchet MS", sans-serif', category: 'sans-serif', matchKeys: ['trebuchet ms'] },
  { name: 'Century Gothic', fontFamily: '"Century Gothic", sans-serif', category: 'sans-serif', matchKeys: ['century gothic'] },

  // ---- 等宽 / 代码字体 ----
  { name: 'Consolas', fontFamily: 'Consolas, monospace', category: 'monospace', matchKeys: ['consolas'], alwaysShow: true },
  { name: 'Courier New', fontFamily: '"Courier New", monospace', category: 'monospace', matchKeys: ['courier new'], alwaysShow: true },
  { name: 'Lucida Console', fontFamily: '"Lucida Console", monospace', category: 'monospace', matchKeys: ['lucida console'] },
];

const DEFAULT_FONT_FAMILIES = CURATED_FONTS.map(({ name, fontFamily, category }) => ({
  name,
  fontFamily,
  category,
}));

function buildFontFamiliesFromSystem(systemFonts: string[]) {
  if (!systemFonts || systemFonts.length === 0) {
    return DEFAULT_FONT_FAMILIES;
  }
  const lowerSet = new Set(systemFonts.map((f) => f.toLowerCase()));
  const matchedCurated: Array<{ name: string; fontFamily: string; category: 'serif' | 'sans-serif' | 'monospace' | 'other' }> = [];
  const usedLower = new Set<string>();

  for (const item of CURATED_FONTS) {
    const keys = item.matchKeys || [item.name.toLowerCase()];
    const isInstalled = keys.some((k) => lowerSet.has(k.toLowerCase()));
    if (item.alwaysShow || isInstalled) {
      matchedCurated.push({
        name: item.name,
        fontFamily: item.fontFamily,
        category: item.category,
      });
      usedLower.add(item.name.toLowerCase());
      for (const k of keys) usedLower.add(k.toLowerCase());
    }
  }

  // Auto-append any extra locally installed Chinese fonts (e.g. 方正/霞鹜/阿里/自定义中文字体)
  for (const fam of systemFonts) {
    const low = fam.toLowerCase();
    if (usedLower.has(low)) continue;
    if (/[\u4e00-\u9fff]/.test(fam)) {
      usedLower.add(low);
      matchedCurated.push({
        name: fam,
        fontFamily: `"${fam}", sans-serif`,
        category: 'other',
      });
    }
  }

  return matchedCurated;
}

// Fill in all 26 null/English keys from @eigenpal/docx-editor-i18n/zh-CN
const ZH_CN_LOCALE = {
  ...(zhCN as Record<string, unknown>),
  toolbar: {
    ...((zhCN as Record<string, Record<string, unknown>>).toolbar || {}),
    break: '分隔符',
    sectionBreakContinuous: '分节符（连续）',
    sectionBreakNextPage: '分节符（下一页）',
  },
  formattingBar: {
    ...((zhCN as Record<string, Record<string, unknown>>).formattingBar || {}),
    commentsAndChanges: '批注与修订',
    moreItems: '更多工具',
  },
  lineSpacing: {
    ...((zhCN as Record<string, Record<string, unknown>>).lineSpacing || {}),
    label: '行距与段距',
  },
  font: {
    ...((zhCN as Record<string, Record<string, unknown>>).font || {}),
    sansSerif: '无衬线字体（黑体 / 雅黑 / 西文）',
    serif: '衬线字体（宋体 / 仿宋 / 楷体 / 学术）',
    monospace: '等宽字体（代码）',
    other: '本机其他中文字体',
    documentFonts: '文档已用字体',
  },
  zoom: {
    ...((zhCN as Record<string, Record<string, unknown>>).zoom || {}),
    zoomIn: '放大视图',
    zoomOut: '缩小视图',
    zoomLevel: '视图缩放比例',
  },
};

const TOOLBAR_TIP_MAP: Record<string, string> = {
  撤销: '撤销 (Ctrl+Z)',
  恢复: '重做 (Ctrl+Y)',
  加粗: '加粗 (Ctrl+B)',
  倾斜: '斜体 (Ctrl+I)',
  下划线: '下划线 (Ctrl+U)',
  删除线: '删除线',
  字体颜色: '字体颜色',
  文本突出显示颜色: '文字高亮底色',
  插入链接: '插入超链接 (Ctrl+K)',
  上标: '上标 (Ctrl+Shift+=)',
  下标: '下标 (Ctrl+=)',
  项目符号: '项目符号列表',
  编号: '编号列表',
  减少缩进: '减少缩进',
  增加缩进: '增加缩进',
  清除格式: '清除文字格式',
  切换批注侧边栏: '批注与修订侧边栏',
  选择段落样式: '段落样式（正文 / 标题）',
  选择字体: '选择字体',
  减小字号: '减小字号',
  增大字号: '增大字号',
  字号: '字号（支持中文字号如五号/小四，或输入磅值）',
  放大视图: '放大页面视图',
  缩小视图: '缩小页面视图',
  视图缩放比例: '选择页面缩放比例',
  'Zoom in': '放大页面视图',
  'Zoom out': '缩小页面视图',
  'Zoom level': '选择页面缩放比例',
  左对齐: '文字对齐方式（左/中/右/两端）',
  居中: '文字对齐方式（左/中/右/两端）',
  右对齐: '文字对齐方式（左/中/右/两端）',
  两端对齐: '文字对齐方式（左/中/右/两端）',
  对齐: '文字对齐方式（左/中/右/两端）',
};

function resolveChineseToolbarTip(el: HTMLElement): string | null {
  // Don't show toolbar tooltip on items inside an open popup/dropdown menu
  if (el.closest('div[style*="position: fixed"], [role="menu"], [role="listbox"]')) {
    return null;
  }
  const origTitle = el.getAttribute('data-ws-tip-orig') || el.getAttribute('title') || '';
  const aria = el.getAttribute('aria-label') || '';
  const raw = (aria || origTitle).trim();
  if (raw && TOOLBAR_TIP_MAP[raw]) {
    return TOOLBAR_TIP_MAP[raw];
  }
  if (raw) {
    if (raw.startsWith('缩放:') || raw.startsWith('Zoom')) return `页面缩放（${raw.replace(/^.*?:\s*/, '')}）`;
    if (raw.startsWith('行距') || raw.toLowerCase().includes('line spacing')) return `行距与段距（${raw}）`;
    if (raw.includes('编辑') && raw.includes('Ctrl+Shift+E')) return '切换编辑 / 修订 / 查看模式 (Ctrl+Shift+E)';
    if (raw.includes('修订') && raw.includes('Ctrl+Shift+E')) return '切换编辑 / 修订 / 查看模式 (Ctrl+Shift+E)';
    if (raw.includes('查看') && raw.includes('Ctrl+Shift+E')) return '切换编辑 / 修订 / 查看模式 (Ctrl+Shift+E)';
    return raw;
  }
  const group = el.closest('[role="group"]')?.getAttribute('aria-label') || '';
  if (group === '对齐') return '文字对齐方式（左/中/右/两端）';
  if (group === '缩放') return '页面视图缩放';
  if (group === '样式') return '段落样式（正文 / 标题）';
  if (group === '字体') return el.tagName === 'INPUT' ? '字号大小（磅）' : '字体与字号';
  if (group === '列表格式') return '行距与段距';
  return null;
}
import {
  FileText,
  FolderOpen,
  Save,
  RefreshCw,
  Plus,
  Sparkles,
  Paperclip,
  AlertTriangle,
  X,
  Check,
} from 'lucide-react';

interface DocxFileEntry {
  path: string;
  name: string;
  size: number;
  mtimeMs: number;
  source?: string;
}

interface SelectionSnapshot {
  paraId: string | null;
  selectedText: string;
  paragraphText: string;
}

function arrayBufferToBase64(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  const parts: string[] = [];
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const slice = bytes.subarray(i, Math.min(i + chunkSize, bytes.length));
    parts.push(String.fromCharCode.apply(null, Array.from(slice)));
  }
  return btoa(parts.join(''));
}

function base64ToArrayBuffer(b64: string): ArrayBuffer {
  const binary = atob(b64);
  const len = binary.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes.buffer;
}

function formatSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function formatTime(ms: number): string {
  if (!ms) return '';
  try {
    return new Date(ms).toLocaleString('zh-CN', {
      month: '2-digit',
      day: '2-digit',
      hour: '2-digit',
      minute: '2-digit',
    });
  } catch {
    return '';
  }
}

async function callServerJson<T = Record<string, unknown>>(
  app: McpApp,
  name: string,
  args: Record<string, unknown> = {},
  timeoutMs?: number,
): Promise<T> {
  const res = await app.callServerTool(
    { name, arguments: args },
    timeoutMs ? { timeout: timeoutMs } : undefined,
  );
  if (res.structuredContent && typeof res.structuredContent === 'object') {
    const sc = res.structuredContent as Record<string, unknown>;
    if (res.isError) {
      throw new Error(String(sc.error || '工具执行失败'));
    }
    return sc as T;
  }
  const textBlock = res.content?.find((c): c is { type: 'text'; text: string } => c.type === 'text');
  const raw = textBlock?.text ?? '';
  if (res.isError) {
    throw new Error(raw || '工具执行失败');
  }
  if (!raw) return {} as T;
  return JSON.parse(raw) as T;
}

export default function App() {
  const appRef = useRef<McpApp | null>(null);
  const editorRef = useRef<DocxEditorRef | null>(null);

  const [connected, setConnected] = useState(false);
  const [connectError, setConnectError] = useState<string | null>(null);
  const [theme, setTheme] = useState<'light' | 'dark'>('light');
  const [canMessage, setCanMessage] = useState(false);
  const [canUpdateContext, setCanUpdateContext] = useState(false);

  const [currentPath, setCurrentPath] = useState<string>('');
  const [currentName, setCurrentName] = useState<string>('');
  const [docBuffer, setDocBuffer] = useState<ArrayBuffer | null>(null);
  const [editorKey, setEditorKey] = useState<number>(0);
  const [mode, setMode] = useState<EditorMode>('editing');

  const [isDirty, setIsDirty] = useState(false);
  const [isSaving, setIsSaving] = useState(false);
  const [autoSave, setAutoSave] = useState(false);
  const [conflictNotice, setConflictNotice] = useState<string | null>(null);
  const [errorBanner, setErrorBanner] = useState<string | null>(null);
  const [toast, setToast] = useState<string | null>(null);

  const [pickerOpen, setPickerOpen] = useState(false);
  const [isBrowsing, setIsBrowsing] = useState(false);
  const [recentFiles, setRecentFiles] = useState<DocxFileEntry[]>([]);
  const [suggestedFiles, setSuggestedFiles] = useState<DocxFileEntry[]>([]);
  const [pathInput, setPathInput] = useState('');
  const [newFileInput, setNewFileInput] = useState('');

  const [selection, setSelection] = useState<SelectionSnapshot | null>(null);
  const [aiPrompt, setAiPrompt] = useState('');
  const [hoverTip, setHoverTip] = useState<{ text: string; x: number; y: number } | null>(null);
  const [fontFamilies, setFontFamilies] = useState(DEFAULT_FONT_FAMILIES);

  // Mutable refs for timers & sync loops
  const currentPathRef = useRef('');
  const diskHashRef = useRef('');
  const isDirtyRef = useRef(false);
  const isSavingRef = useRef(false);
  const suppressDirtyUntilRef = useRef(0);
  const autoSaveTimerRef = useRef<number | null>(null);
  const toastTimerRef = useRef<number | null>(null);
  const tipTimerRef = useRef<number | null>(null);
  const pendingScrollParaRef = useRef<string | null>(null);

  currentPathRef.current = currentPath;
  isDirtyRef.current = isDirty;
  isSavingRef.current = isSaving;

  const showToast = useCallback((msg: string) => {
    setToast(msg);
    if (toastTimerRef.current) window.clearTimeout(toastTimerRef.current);
    toastTimerRef.current = window.setTimeout(() => setToast(null), 2600);
  }, []);

  const refreshFileLists = useCallback(async (dir?: string) => {
    const app = appRef.current;
    if (!app) return;
    try {
      const data = await callServerJson<{
        recent: DocxFileEntry[];
        files: DocxFileEntry[];
      }>(app, 'app_list_docx', dir ? { dir } : {});
      setRecentFiles(data.recent || []);
      setSuggestedFiles(data.files || []);
    } catch {
      // Ignore listing errors silently
    }
  }, []);

  const loadDocumentFromPath = useCallback(
    async (targetPath: string, opts?: { silent?: boolean; scrollToParaId?: string }) => {
      const app = appRef.current;
      if (!app || !targetPath) return;
      setErrorBanner(null);
      try {
        const res = await callServerJson<{
          path: string;
          filename: string;
          base64: string;
          hash: string;
          mtimeMs: number;
          size: number;
        }>(app, 'app_load_docx', { path: targetPath });

        const buf = base64ToArrayBuffer(res.base64);
        const sameFile = currentPathRef.current === res.path;
        suppressDirtyUntilRef.current = Date.now() + 800;
        diskHashRef.current = res.hash;
        setCurrentPath(res.path);
        setCurrentName(res.filename);
        setIsDirty(false);
        setConflictNotice(null);
        setPickerOpen(false);
        if (opts?.scrollToParaId) {
          pendingScrollParaRef.current = opts.scrollToParaId;
        }

        if (sameFile && editorRef.current?.loadDocumentBuffer) {
          await editorRef.current.loadDocumentBuffer(buf);
          suppressDirtyUntilRef.current = Date.now() + 700;
          if (opts?.scrollToParaId) {
            window.setTimeout(() => {
              editorRef.current?.scrollToParaId(opts.scrollToParaId!, {
                highlight: { color: 'rgba(59, 130, 246, 0.3)', durationMs: 1800 },
              });
            }, 250);
          }
        } else {
          setDocBuffer(buf);
          setEditorKey((k) => k + 1);
        }

        if (!opts?.silent) {
          showToast(`已打开：${res.filename}`);
        }
      } catch (err) {
        const msg = err instanceof Error ? err.message : String(err);
        setErrorBanner(msg);
      }
    },
    [showToast],
  );

  const saveDocument = useCallback(
    async (opts?: { force?: boolean; silent?: boolean }): Promise<boolean> => {
      const app = appRef.current;
      const ed = editorRef.current;
      const targetPath = currentPathRef.current;
      if (!app || !ed || !targetPath || isSavingRef.current) return false;

      if (autoSaveTimerRef.current) {
        window.clearTimeout(autoSaveTimerRef.current);
        autoSaveTimerRef.current = null;
      }

      setIsSaving(true);
      isSavingRef.current = true;
      setErrorBanner(null);

      try {
        const savedBuf = await ed.save({ selective: true });
        if (!savedBuf) {
          return false;
        }
        const b64 = arrayBufferToBase64(savedBuf);
        const res = await callServerJson<{
          saved?: boolean;
          conflict?: boolean;
          hash?: string;
          diskHash?: string;
          message?: string;
        }>(app, 'app_save_docx', {
          path: targetPath,
          base64: b64,
          expectedHash: opts?.force ? '' : diskHashRef.current,
          force: Boolean(opts?.force),
        });

        if (res.conflict) {
          setConflictNotice(
            res.message || '检测到 AI 或外部刚刚修改了磁盘上的文件，请选择拉取最新版或覆盖保存。',
          );
          return false;
        }

        if (res.hash) {
          diskHashRef.current = res.hash;
        }
        setIsDirty(false);
        setConflictNotice(null);
        if (!opts?.silent) {
          showToast('已保存到本地 Word 文件');
        }
        return true;
      } catch (err) {
        const msg = err instanceof Error ? err.message : String(err);
        setErrorBanner(`保存失败：${msg}`);
        return false;
      } finally {
        setIsSaving(false);
        isSavingRef.current = false;
      }
    },
    [showToast],
  );

  const scheduleAutoSave = useCallback(() => {
    if (!autoSave) return;
    if (autoSaveTimerRef.current) {
      window.clearTimeout(autoSaveTimerRef.current);
    }
    autoSaveTimerRef.current = window.setTimeout(() => {
      if (isDirtyRef.current && !isSavingRef.current) {
        void saveDocument({ silent: true });
      }
    }, 1400);
  }, [autoSave, saveDocument]);

  const handleEditorChange = useCallback(() => {
    if (Date.now() < suppressDirtyUntilRef.current) return;
    setIsDirty(true);
    scheduleAutoSave();
  }, [scheduleAutoSave]);

  const handleSelectionChange = useCallback(() => {
    const info = editorRef.current?.getSelectionInfo();
    if (!info) {
      setSelection(null);
      return;
    }
    const text = (info.selectedText || '').trim();
    if (!text) {
      setSelection(null);
      return;
    }
    setSelection({
      paraId: info.paraId,
      selectedText: text,
      paragraphText: info.paragraphText || '',
    });
  }, []);

  const attachSelectionToChat = useCallback(async () => {
    const app = appRef.current;
    if (!app || !canUpdateContext) return;
    if (isDirtyRef.current) {
      await saveDocument({ silent: true });
    }
    const info = editorRef.current?.getSelectionInfo();
    const selText = (info?.selectedText || selection?.selectedText || '').trim();
    const paraText = (info?.paragraphText || selection?.paragraphText || '').trim();
    const paraId = info?.paraId || selection?.paraId || '';
    const snippet = selText || paraText;

    const contextText = [
      `当前 Word 侧边栏打开的文档：${currentPathRef.current}`,
      paraId ? `定位段落 paraId：${paraId}` : '',
      selText ? `用户选中的内容：\n"""\n${selText}\n"""` : '',
      paraText && paraText !== selText ? `所在完整段落：\n"""\n${paraText}\n"""` : '',
    ]
      .filter(Boolean)
      .join('\n');

    try {
      await app.updateModelContext({
        content: [
          {
            type: 'text',
            text: contextText,
            _meta: {
              'com.google.antigravity/ui': {
                label: `Word 选区 · ${currentName || '文档'}`,
                description: snippet.slice(0, 120),
              },
            },
          } as never,
        ],
      });
      showToast('已附加到下一条对话上下文');
    } catch (err) {
      setErrorBanner(err instanceof Error ? err.message : String(err));
    }
  }, [canUpdateContext, currentName, saveDocument, selection, showToast]);

  const sendRewriteRequest = useCallback(
    async (instruction: string) => {
      const app = appRef.current;
      if (!app || !canMessage || !currentPathRef.current) return;
      if (isDirtyRef.current) {
        const ok = await saveDocument({ silent: true });
        if (!ok) return;
      }
      const info = editorRef.current?.getSelectionInfo();
      const selText = (info?.selectedText || selection?.selectedText || '').trim();
      const paraText = (info?.paragraphText || selection?.paragraphText || '').trim();
      const paraId = info?.paraId || selection?.paraId || '';

      const promptLines = [
        `请直接修改我当前在侧边栏打开的 Word 文档（路径：${currentPathRef.current}）。`,
        paraId ? `目标段落 paraId：${paraId}` : '',
        selText ? `我选中的原文：\n"""\n${selText}\n"""` : paraText ? `光标所在段落：\n"""\n${paraText}\n"""` : '',
        `修改要求：${instruction}`,
        `请使用 word_sidepane 的编辑工具直接修改保存，改完后侧边栏会自动同步。`,
      ].filter(Boolean);

      try {
        await app.sendMessage({
          role: 'user',
          content: [{ type: 'text', text: promptLines.join('\n') }],
        });
        setAiPrompt('');
        showToast('已发送给模型，改完将自动同步');
      } catch (err) {
        setErrorBanner(err instanceof Error ? err.message : String(err));
      }
    },
    [canMessage, saveDocument, selection, showToast],
  );

  const handleCreateNewDoc = useCallback(async () => {
    const app = appRef.current;
    if (!app) return;
    const raw = newFileInput.trim() || '新建协作文档.docx';
    try {
      const res = await callServerJson<{ path: string; filename: string }>(app, 'app_create_docx', {
        path: raw,
      });
      setNewFileInput('');
      await loadDocumentFromPath(res.path);
      await refreshFileLists();
    } catch (err) {
      setErrorBanner(err instanceof Error ? err.message : String(err));
    }
  }, [loadDocumentFromPath, newFileInput, refreshFileLists]);

  const handleBrowseOpen = useCallback(async () => {
    const app = appRef.current;
    if (!app || isBrowsing) return;
    setIsBrowsing(true);
    setErrorBanner(null);
    try {
      const res = await callServerJson<{ cancelled?: boolean; path?: string; filename?: string }>(
        app,
        'app_browse_docx',
        {},
        240000,
      );
      if (!res.cancelled && res.path) {
        await loadDocumentFromPath(res.path);
        await refreshFileLists();
      }
    } catch (err) {
      setErrorBanner(err instanceof Error ? err.message : String(err));
    } finally {
      setIsBrowsing(false);
    }
  }, [isBrowsing, loadDocumentFromPath, refreshFileLists]);

  const handleBrowseCreate = useCallback(async () => {
    const app = appRef.current;
    if (!app || isBrowsing) return;
    setIsBrowsing(true);
    setErrorBanner(null);
    try {
      const res = await callServerJson<{ cancelled?: boolean; path?: string; filename?: string }>(
        app,
        'app_browse_save_docx',
        { defaultFileName: newFileInput.trim() || '新建协作文档.docx' },
        240000,
      );
      if (!res.cancelled && res.path) {
        setNewFileInput('');
        await loadDocumentFromPath(res.path);
        await refreshFileLists();
      }
    } catch (err) {
      setErrorBanner(err instanceof Error ? err.message : String(err));
    } finally {
      setIsBrowsing(false);
    }
  }, [isBrowsing, loadDocumentFromPath, newFileInput, refreshFileLists]);

  // Connect MCP App once on mount (register handlers BEFORE connect!)
  useEffect(() => {
    let cancelled = false;
    const app = new McpApp({ name: 'Word Sidepane Studio', version: '1.0.0' }, {});
    appRef.current = app;

    const applyHostCtx = (ctx: ReturnType<McpApp['getHostContext']>) => {
      if (!ctx) return;
      if (ctx.theme) {
        applyDocumentTheme(ctx.theme);
        setTheme(ctx.theme === 'dark' ? 'dark' : 'light');
      }
      if (ctx.styles?.variables) {
        applyHostStyleVariables(ctx.styles.variables);
      }
    };

    app.onhostcontextchanged = (ctx) => {
      applyHostCtx(ctx);
    };

    app.ontoolresult = (result) => {
      const sc = result?.structuredContent as
        | { path?: string; scrollToParaId?: string; action?: string }
        | undefined;
      if (sc?.path) {
        void loadDocumentFromPath(sc.path, {
          silent: true,
          scrollToParaId: sc.scrollToParaId,
        });
      }
    };

    (async () => {
      try {
        await app.connect();
        if (cancelled) return;
        setConnected(true);
        applyHostCtx(app.getHostContext());
        const caps = app.getHostCapabilities();
        setCanMessage(Boolean(caps?.message));
        setCanUpdateContext(Boolean(caps?.updateModelContext));

        const state = await callServerJson<{
          activePath?: string;
          recent?: DocxFileEntry[];
          files?: DocxFileEntry[];
          systemFonts?: string[];
        }>(app, 'app_get_initial_state', {});

        if (cancelled) return;
        setRecentFiles(state.recent || []);
        setSuggestedFiles(state.files || []);
        if (Array.isArray(state.systemFonts) && state.systemFonts.length > 0) {
          setFontFamilies(buildFontFamiliesFromSystem(state.systemFonts));
        }
        if (state.activePath && !currentPathRef.current) {
          await loadDocumentFromPath(state.activePath, { silent: true });
        }
      } catch (err) {
        if (!cancelled) {
          setConnectError(err instanceof Error ? err.message : String(err));
        }
      }
    })();

    return () => {
      cancelled = true;
      if (autoSaveTimerRef.current) window.clearTimeout(autoSaveTimerRef.current);
      if (toastTimerRef.current) window.clearTimeout(toastTimerRef.current);
      if (tipTimerRef.current) window.clearTimeout(tipTimerRef.current);
    };
  }, [loadDocumentFromPath]);

  const handleToolbarPointerOver = useCallback((e: React.MouseEvent<HTMLDivElement>) => {
    const rawTarget = e.target as HTMLElement | null;
    if (!rawTarget) return;
    const bar = rawTarget.closest('[data-testid="formatting-bar"]');
    if (!bar) {
      if (tipTimerRef.current) window.clearTimeout(tipTimerRef.current);
      setHoverTip(null);
      return;
    }
    const ctrl = rawTarget.closest('button, [role="combobox"], input') as HTMLElement | null;
    if (!ctrl || !bar.contains(ctrl)) {
      if (tipTimerRef.current) window.clearTimeout(tipTimerRef.current);
      setHoverTip(null);
      return;
    }
    const tipText = resolveChineseToolbarTip(ctrl);
    if (!tipText) {
      if (tipTimerRef.current) window.clearTimeout(tipTimerRef.current);
      setHoverTip(null);
      return;
    }
    // Preserve native title in data attr & clear native title so OS tooltip doesn't double up
    if (ctrl.hasAttribute('title')) {
      ctrl.setAttribute('data-ws-tip-orig', ctrl.getAttribute('title') || '');
      ctrl.removeAttribute('title');
    }
    const rect = ctrl.getBoundingClientRect();
    const clampedX = Math.max(72, Math.min(window.innerWidth - 72, rect.left + rect.width / 2));
    const y = rect.bottom + 6;
    if (tipTimerRef.current) window.clearTimeout(tipTimerRef.current);
    tipTimerRef.current = window.setTimeout(() => {
      setHoverTip({ text: tipText, x: clampedX, y });
    }, 120);
  }, []);

  const hideToolbarTip = useCallback(() => {
    if (tipTimerRef.current) window.clearTimeout(tipTimerRef.current);
    setHoverTip(null);
  }, []);

  // Live disk sync polling (1.5s) — detects AI or external edits automatically!
  useEffect(() => {
    if (!connected || !currentPath) return;
    const timer = window.setInterval(async () => {
      const app = appRef.current;
      if (!app || !currentPathRef.current || isSavingRef.current) return;
      try {
        const res = await callServerJson<{
          exists: boolean;
          changed: boolean;
          hash?: string;
          lastAiNote?: string;
          lastEditedParaId?: string;
        }>(app, 'app_check_sync', {
          path: currentPathRef.current,
          knownHash: diskHashRef.current,
        });
        if (!res.exists) return;
        if (res.changed) {
          if (!isDirtyRef.current) {
            await loadDocumentFromPath(currentPathRef.current, {
              silent: true,
              scrollToParaId: res.lastEditedParaId,
            });
            showToast(res.lastAiNote ? `✨ ${res.lastAiNote}` : '✨ 已实时同步最新修改');
          } else {
            setConflictNotice(
              res.lastAiNote
                ? `AI 刚刚更新了文档（${res.lastAiNote}），而你有未保存的本地编辑`
                : '检测到磁盘文件已被 AI 或外部修改，而你有未保存的本地编辑',
            );
          }
        }
      } catch {
        // Transient poll error; retry next tick
      }
    }, 1500);
    return () => window.clearInterval(timer);
  }, [connected, currentPath, loadDocumentFromPath, showToast]);

  // Keyboard Ctrl+S handler
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') {
        e.preventDefault();
        void saveDocument();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [saveDocument]);

  // Scroll to target paraId after fresh mount
  useEffect(() => {
    const targetPara = pendingScrollParaRef.current;
    if (!targetPara || !docBuffer) return;
    pendingScrollParaRef.current = null;
    const t = window.setTimeout(() => {
      editorRef.current?.scrollToParaId(targetPara, {
        highlight: { color: 'rgba(59, 130, 246, 0.3)', durationMs: 1800 },
      });
    }, 450);
    return () => window.clearTimeout(t);
  }, [docBuffer, editorKey]);

  const statusBadge = isSaving ? (
    <span className="ws-status ws-status-saving">
      <span className="ws-dot" />
      保存中…
    </span>
  ) : conflictNotice ? (
    <span className="ws-status ws-status-error">
      <span className="ws-dot" />
      存在版本冲突
    </span>
  ) : isDirty ? (
    <span className="ws-status ws-status-dirty">
      <span className="ws-dot" />
      编辑中（待保存）
    </span>
  ) : (
    <span className="ws-status ws-status-synced">
      <span className="ws-dot" />
      实时同步中
    </span>
  );

  return (
    <div className="ws-shell">
      {/* Compact Collaborative Header */}
      <header className="ws-header">
        <div className="ws-header-left">
          <button
            type="button"
            className="ws-file-btn"
            title={currentPath || '选择或打开本地 Word 文档'}
            onClick={() => {
              void refreshFileLists();
              setPickerOpen(true);
            }}
          >
            <FileText size={14} />
            <span className="ws-file-name">{currentName || '选择 Word 文档'}</span>
            <FolderOpen size={13} style={{ opacity: 0.7, flexShrink: 0 }} />
          </button>
          {currentPath && statusBadge}
        </div>

        <div className="ws-header-right">
          {currentPath && (
            <>
              <div className="ws-seg" title="切换协作模式">
                <button
                  type="button"
                  className={mode === 'editing' ? 'active' : ''}
                  onClick={() => setMode('editing')}
                >
                  编辑
                </button>
                <button
                  type="button"
                  className={mode === 'suggesting' ? 'active' : ''}
                  onClick={() => setMode('suggesting')}
                >
                  修订
                </button>
                <button
                  type="button"
                  className={mode === 'viewing' ? 'active' : ''}
                  onClick={() => setMode('viewing')}
                >
                  阅读
                </button>
              </div>

              <label className="ws-checkbox-label" title="停止输入 1.4 秒后自动落盘同步给模型">
                <input
                  type="checkbox"
                  checked={autoSave}
                  onChange={(e) => setAutoSave(e.target.checked)}
                />
                自动保存
              </label>

              <button
                type="button"
                className="ws-btn ws-btn-primary"
                disabled={isSaving || !currentPath}
                onClick={() => void saveDocument()}
                title="立即保存 (Ctrl+S)"
              >
                <Save size={12} />
                保存
              </button>

              <button
                type="button"
                className="ws-btn"
                onClick={() => void loadDocumentFromPath(currentPath)}
                title="从磁盘强制刷新最新内容"
              >
                <RefreshCw size={12} />
              </button>
            </>
          )}
        </div>
      </header>

      {/* Conflict Banner */}
      {conflictNotice && (
        <div className="ws-banner ws-banner-conflict">
          <span style={{ display: 'inline-flex', alignItems: 'center', gap: 6 }}>
            <AlertTriangle size={14} />
            {conflictNotice}
          </span>
          <div style={{ display: 'flex', gap: 6 }}>
            <button
              type="button"
              className="ws-btn ws-btn-primary"
              onClick={() => void loadDocumentFromPath(currentPath)}
            >
              拉取 AI 最新版
            </button>
            <button
              type="button"
              className="ws-btn ws-btn-warn"
              onClick={() => void saveDocument({ force: true })}
            >
              以我的内容覆盖
            </button>
          </div>
        </div>
      )}

      {/* Error Banner */}
      {(errorBanner || connectError) && (
        <div className="ws-banner ws-banner-error">
          <span>{errorBanner || connectError}</span>
          <button
            type="button"
            className="ws-btn"
            onClick={() => {
              setErrorBanner(null);
              setConnectError(null);
            }}
          >
            <X size={12} />
          </button>
        </div>
      )}

      {/* Selection-to-Chat Collaboration Strip (appears cleanly only when text is selected) */}
      {currentPath && selection?.selectedText && (canUpdateContext || canMessage) && (
        <div className="ws-collab-bar">
          <div className="ws-sel-preview" title={selection.selectedText}>
            已选中：「{selection.selectedText.slice(0, 36)}
            {selection.selectedText.length > 36 ? '…' : ''}」
          </div>
          <div className="ws-collab-actions">
            {canUpdateContext && (
              <button
                type="button"
                className="ws-btn"
                onClick={() => void attachSelectionToChat()}
                title="把当前选区附加到下一条对话"
              >
                <Paperclip size={12} />
                引用到对话
              </button>
            )}
            {canMessage && (
              <>
                <button
                  type="button"
                  className="ws-btn ws-btn-primary"
                  onClick={() => void sendRewriteRequest('请以修订模式润色这段文字，使表达更清晰专业')}
                >
                  <Sparkles size={12} />
                  润色
                </button>
                <button
                  type="button"
                  className="ws-btn"
                  onClick={() => void sendRewriteRequest('请以修订模式扩写并丰富这段内容的论证细节')}
                >
                  扩写
                </button>
                <button
                  type="button"
                  className="ws-btn"
                  onClick={() => void sendRewriteRequest('请审阅这段内容并在文档中直接添加修改建议批注')}
                >
                  加批注
                </button>
              </>
            )}
          </div>
        </div>
      )}

      {/* Main Editor OR Welcome File Picker */}
      {docBuffer && currentPath ? (
        <div
          className="ws-editor-wrap"
          onMouseOver={handleToolbarPointerOver}
          onMouseLeave={hideToolbarTip}
          onMouseDown={hideToolbarTip}
        >
          <DocxEditor
            key={editorKey}
            ref={editorRef}
            documentBuffer={docBuffer}
            mode={mode}
            onModeChange={setMode}
            author="用户"
            colorMode={theme}
            i18n={ZH_CN_LOCALE as never}
            fontFamilies={fontFamilies}
            showToolbar={true}
            showFileOpen={false}
            showHelpMenu={false}
            showZoomControl={true}
            showOutlineButton={true}
            initialZoom={0.85}
            renderLogo={() => <span />}
            renderTitleBarRight={() =>
              canUpdateContext ? (
                <button
                  type="button"
                  className="ws-btn ws-btn-ghost"
                  onClick={() => void attachSelectionToChat()}
                  title="把当前光标段落/选区附加到下一条对话上下文"
                >
                  <Paperclip size={12} />
                  引用当前段
                </button>
              ) : null
            }
            onChange={handleEditorChange}
            onSelectionChange={handleSelectionChange}
            onSave={() => {
              void saveDocument();
            }}
            onError={(err) => setErrorBanner(err.message)}
          />
        </div>
      ) : (
        <div className="ws-welcome">
          <div className="ws-card">
            <h3>打开本地 Word 文档（.docx）</h3>
            <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
              <button
                type="button"
                className="ws-btn ws-btn-primary"
                disabled={isBrowsing}
                onClick={() => void handleBrowseOpen()}
              >
                <FolderOpen size={13} />
                {isBrowsing ? '正在打开文件管理器…' : '从文件管理器挑选 Word 文档…'}
              </button>
              <button
                type="button"
                className="ws-btn"
                disabled={isBrowsing}
                onClick={() => void handleBrowseCreate()}
              >
                <Plus size={13} />
                新建并选择保存位置…
              </button>
            </div>
            <div className="ws-input-row">
              <input
                className="ws-input"
                value={pathInput}
                onChange={(e) => setPathInput(e.target.value)}
                placeholder="或直接粘贴本地 .docx 完整路径，回车打开"
                onKeyDown={(e) => {
                  if (e.key === 'Enter' && pathInput.trim()) {
                    void loadDocumentFromPath(pathInput.trim());
                  }
                }}
              />
              <button
                type="button"
                className="ws-btn"
                disabled={!pathInput.trim()}
                onClick={() => void loadDocumentFromPath(pathInput.trim())}
              >
                打开路径
              </button>
            </div>
          </div>

          <div className="ws-card">
            <h3>快速新建空白文档（默认存桌面）</h3>
            <div className="ws-input-row">
              <input
                className="ws-input"
                value={newFileInput}
                onChange={(e) => setNewFileInput(e.target.value)}
                placeholder="输入文件名，如 方案草稿.docx"
                onKeyDown={(e) => {
                  if (e.key === 'Enter') void handleCreateNewDoc();
                }}
              />
              <button
                type="button"
                className="ws-btn"
                onClick={() => void handleCreateNewDoc()}
              >
                <Plus size={12} />
                新建并打开
              </button>
            </div>
          </div>

          {(recentFiles.length > 0 || suggestedFiles.length > 0) && (
            <div className="ws-card">
              <h3>最近 / 桌面 Word 文档</h3>
              <div className="ws-file-list">
                {[...recentFiles, ...suggestedFiles]
                  .filter((item, idx, arr) => arr.findIndex((x) => x.path === item.path) === idx)
                  .map((f) => (
                    <button
                      key={f.path}
                      type="button"
                      className="ws-file-item"
                      onClick={() => void loadDocumentFromPath(f.path)}
                    >
                      <div style={{ minWidth: 0 }}>
                        <div style={{ fontWeight: 600, fontSize: 12.5 }}>{f.name}</div>
                        <div className="ws-file-item-meta">{f.path}</div>
                      </div>
                      <div className="ws-file-item-meta" style={{ flexShrink: 0 }}>
                        {formatSize(f.size)} · {formatTime(f.mtimeMs)}
                      </div>
                    </button>
                  ))}
              </div>
            </div>
          )}
        </div>
      )}

      {/* File Switcher Modal */}
      {pickerOpen && (
        <div className="ws-modal-backdrop" onClick={() => setPickerOpen(false)}>
          <div className="ws-modal" onClick={(e) => e.stopPropagation()}>
            <div className="ws-modal-header">
              <h3>切换或新建 Word 文档</h3>
              <button type="button" className="ws-btn" onClick={() => setPickerOpen(false)}>
                <X size={13} />
              </button>
            </div>

            <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
              <button
                type="button"
                className="ws-btn ws-btn-primary"
                disabled={isBrowsing}
                onClick={() => void handleBrowseOpen()}
                style={{ flex: 1, justifyContent: 'center', padding: '7px 10px' }}
              >
                <FolderOpen size={14} />
                {isBrowsing ? '等待文件管理器选择…' : '浏览本地文件（打开文件管理器）'}
              </button>
              <button
                type="button"
                className="ws-btn"
                disabled={isBrowsing}
                onClick={() => void handleBrowseCreate()}
                style={{ padding: '7px 10px' }}
              >
                <Plus size={13} />
                新建并选路径…
              </button>
            </div>

            <div className="ws-input-row">
              <input
                className="ws-input"
                value={pathInput}
                onChange={(e) => setPathInput(e.target.value)}
                placeholder="或手动粘贴本地 .docx 完整路径"
                onKeyDown={(e) => {
                  if (e.key === 'Enter' && pathInput.trim()) {
                    void loadDocumentFromPath(pathInput.trim());
                  }
                }}
              />
              <button
                type="button"
                className="ws-btn"
                disabled={!pathInput.trim()}
                onClick={() => void loadDocumentFromPath(pathInput.trim())}
              >
                打开
              </button>
            </div>

            <div className="ws-input-row">
              <input
                className="ws-input"
                value={newFileInput}
                onChange={(e) => setNewFileInput(e.target.value)}
                placeholder="新建文件名（默认存桌面），如 协作稿.docx"
                onKeyDown={(e) => {
                  if (e.key === 'Enter') void handleCreateNewDoc();
                }}
              />
              <button
                type="button"
                className="ws-btn"
                onClick={() => void handleCreateNewDoc()}
              >
                <Plus size={12} />
                新建
              </button>
            </div>

            {canMessage && currentPath && (
              <div className="ws-input-row">
                <input
                  className="ws-input"
                  value={aiPrompt}
                  onChange={(e) => setAiPrompt(e.target.value)}
                  placeholder="直接给模型发一条针对当前文档的修改指令…"
                  onKeyDown={(e) => {
                    if (e.key === 'Enter' && aiPrompt.trim()) {
                      setPickerOpen(false);
                      void sendRewriteRequest(aiPrompt.trim());
                    }
                  }}
                />
                <button
                  type="button"
                  className="ws-btn ws-btn-primary"
                  disabled={!aiPrompt.trim()}
                  onClick={() => {
                    setPickerOpen(false);
                    void sendRewriteRequest(aiPrompt.trim());
                  }}
                >
                  <Check size={12} />
                  发送
                </button>
              </div>
            )}

            <div className="ws-file-list">
              {[...recentFiles, ...suggestedFiles]
                .filter((item, idx, arr) => arr.findIndex((x) => x.path === item.path) === idx)
                .map((f) => (
                  <button
                    key={f.path}
                    type="button"
                    className="ws-file-item"
                    onClick={() => void loadDocumentFromPath(f.path)}
                  >
                    <div style={{ minWidth: 0 }}>
                      <div style={{ fontWeight: 600, fontSize: 12.5 }}>{f.name}</div>
                      <div className="ws-file-item-meta">{f.path}</div>
                    </div>
                    <div className="ws-file-item-meta" style={{ flexShrink: 0 }}>
                      {formatSize(f.size)} · {formatTime(f.mtimeMs)}
                    </div>
                  </button>
                ))}
            </div>
          </div>
        </div>
      )}

      {hoverTip && (
        <div className="ws-tooltip" style={{ left: hoverTip.x, top: hoverTip.y }}>
          {hoverTip.text}
        </div>
      )}

      {toast && <div className="ws-toast">{toast}</div>}
    </div>
  );
}
