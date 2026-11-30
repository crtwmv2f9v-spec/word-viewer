import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from "@modelcontextprotocol/ext-apps";
import { renderAsync } from "docx-preview";
import { z } from "zod/v4";
import { analyzeDocx, normalizeText, type DocAnalysis } from "./ooxml";

interface FileRef {
  name: string;
  resourceUri: string;
}

interface LocalFileInfo {
  path: string;
  name: string;
  size: number;
  ext: string;
  mtimeMs?: number;
}

interface RecentEntry {
  path: string;
  name: string;
  size: number;
  ext: string;
  openedAt: number;
}

interface ServerCapabilities {
  libreOffice: boolean;
  pdftoppm: boolean;
}

interface PdfInfo {
  pdfPath: string;
  pdfUri: string;
  pageCount: number;
  cacheHit: boolean;
}

type ViewMode = "flow" | "paged" | "pdf";
type ReviewTab = "comments" | "revisions";

// ===== DOM refs =====
const elDocTitle = document.getElementById("docTitle") as HTMLSpanElement;
const elDocStats = document.getElementById("docStats") as HTMLSpanElement;
const elDocControls = document.getElementById("docControls") as HTMLDivElement;
const elStateContainer = document.getElementById("stateContainer") as HTMLDivElement;
const elPaperStage = document.getElementById("paperStage") as HTMLDivElement;
const elDocxStyles = document.getElementById("docxStyles") as HTMLDivElement;
const elDocxHost = document.getElementById("docxHost") as HTMLDivElement;
const elPdfStage = document.getElementById("pdfStage") as HTMLDivElement;
const elViewport = document.getElementById("viewport") as HTMLElement;

const elOutlineDrawer = document.getElementById("outlineDrawer") as HTMLElement;
const elOutlineBody = document.getElementById("outlineBody") as HTMLDivElement;
const elReviewDrawer = document.getElementById("reviewDrawer") as HTMLElement;
const elReviewBody = document.getElementById("reviewBody") as HTMLDivElement;

const btnOutline = document.getElementById("btnOutline") as HTMLButtonElement;
const btnCloseOutline = document.getElementById("btnCloseOutline") as HTMLButtonElement;
const btnReview = document.getElementById("btnReview") as HTMLButtonElement;
const btnCloseReview = document.getElementById("btnCloseReview") as HTMLButtonElement;
const elReviewBadge = document.getElementById("reviewBadge") as HTMLSpanElement;

const tabComments = document.getElementById("tabComments") as HTMLButtonElement;
const tabRevisions = document.getElementById("tabRevisions") as HTMLButtonElement;
const elTabCommentsCount = document.getElementById("tabCommentsCount") as HTMLSpanElement;
const elTabRevisionsCount = document.getElementById("tabRevisionsCount") as HTMLSpanElement;

const btnModeFlow = document.getElementById("btnModeFlow") as HTMLButtonElement;
const btnModePaged = document.getElementById("btnModePaged") as HTMLButtonElement;
const btnModePdf = document.getElementById("btnModePdf") as HTMLButtonElement;

const btnZoomOut = document.getElementById("btnZoomOut") as HTMLButtonElement;
const btnZoomIn = document.getElementById("btnZoomIn") as HTMLButtonElement;
const elZoomLabel = document.getElementById("zoomLabel") as HTMLSpanElement;

const btnToggleChanges = document.getElementById("btnToggleChanges") as HTMLButtonElement;
const elChangesBtnText = document.getElementById("changesBtnText") as HTMLSpanElement;
const btnFind = document.getElementById("btnFind") as HTMLButtonElement;
const btnPaperTheme = document.getElementById("btnPaperTheme") as HTMLButtonElement;
const btnReload = document.getElementById("btnReload") as HTMLButtonElement;
const btnEditInWord = document.getElementById("btnEditInWord") as HTMLButtonElement;
const btnOpenOther = document.getElementById("btnOpenOther") as HTMLButtonElement;

const elFindBar = document.getElementById("findBar") as HTMLDivElement;
const elFindInput = document.getElementById("findInput") as HTMLInputElement;
const elFindCount = document.getElementById("findCount") as HTMLSpanElement;
const btnFindPrev = document.getElementById("btnFindPrev") as HTMLButtonElement;
const btnFindNext = document.getElementById("btnFindNext") as HTMLButtonElement;
const btnFindClose = document.getElementById("btnFindClose") as HTMLButtonElement;

const elSelBar = document.getElementById("selBar") as HTMLDivElement;
const btnSelAttach = document.getElementById("btnSelAttach") as HTMLButtonElement;
const btnSelAsk = document.getElementById("btnSelAsk") as HTMLButtonElement;
const btnSelCopy = document.getElementById("btnSelCopy") as HTMLButtonElement;

const elFilePicker = document.getElementById("filePicker") as HTMLInputElement;
const elDragOverlay = document.getElementById("dragOverlay") as HTMLDivElement;
const elLightbox = document.getElementById("lightbox") as HTMLDivElement;
const elLightboxImg = document.getElementById("lightboxImg") as HTMLImageElement;
const elToast = document.getElementById("toast") as HTMLDivElement;

// ===== State =====
let currentFileName = "";
let currentFileExt = ".docx";
let currentLocalPath: string | null = null;
let currentLocalMtimeMs: number | null = null;
let currentLocalSize: number | null = null;
let currentResourceUri: string | null = null;
let currentBytes: Uint8Array | null = null;
let currentBytesHash: number | null = null;
let currentAnalysis: DocAnalysis | null = null;
let currentPdf: PdfInfo | null = null;
let pdfDpi = 145;
let pdfPageObserver: IntersectionObserver | null = null;

let isReloading = false;
let serverSupportsStatTool: boolean | null = null;
let autoWatchTimer: number | null = null;
let pendingSettleTimer: number | null = null;
let lastFocusCheckAt = 0;

let viewMode: ViewMode = "flow";
let reviewTab: ReviewTab = "comments";
let showChanges = true;
let paperDark = false;
let zoomLevel: number | "auto" = "auto";
let loadedSourceKey: string | null = null;
let resolveAppReady!: () => void;
const appReadyPromise = new Promise<void>((r) => {
  resolveAppReady = r;
});

let serverCaps: ServerCapabilities = { libreOffice: true, pdftoppm: true };
let recentFiles: RecentEntry[] = [];
let hostCanMessage = false;
let hostCanUpdateContext = false;

let searchMatches: HTMLElement[] = [];
let currentSearchIdx = -1;
let toastTimer: number | null = null;
let selectedTextCache = "";

// ===== Utilities =====
function escHtml(s: string): string {
  return s
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function base64ToUint8Array(b64: string): Uint8Array {
  const clean = b64.replace(/\s+/g, "");
  const bin = atob(clean);
  const len = bin.length;
  const out = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
    out[i] = bin.charCodeAt(i);
  }
  return out;
}

function uint8ArrayToBase64(bytes: Uint8Array): string {
  const CHUNK = 0x8000;
  const parts: string[] = [];
  for (let i = 0; i < bytes.length; i += CHUNK) {
    const slice = bytes.subarray(i, Math.min(i + CHUNK, bytes.length));
    parts.push(String.fromCharCode.apply(null, slice as unknown as number[]));
  }
  return btoa(parts.join(""));
}

function concatUint8Arrays(chunks: Uint8Array[]): Uint8Array {
  let total = 0;
  for (const c of chunks) total += c.length;
  const out = new Uint8Array(total);
  let offset = 0;
  for (const c of chunks) {
    out.set(c, offset);
    offset += c.length;
  }
  return out;
}

function fastHashBytes(bytes: Uint8Array): number {
  let h = 2166136261 >>> 0;
  h ^= bytes.length >>> 0;
  h = Math.imul(h, 16777619) >>> 0;
  for (let i = 0; i < bytes.length; i++) {
    h ^= bytes[i];
    h = Math.imul(h, 16777619) >>> 0;
  }
  return h >>> 0;
}

function showToast(msg: string, duration = 2400): void {
  elToast.textContent = msg;
  elToast.classList.remove("hidden");
  if (toastTimer) window.clearTimeout(toastTimer);
  toastTimer = window.setTimeout(() => {
    elToast.classList.add("hidden");
  }, duration);
}

async function copyToClipboard(text: string): Promise<boolean> {
  try {
    if (navigator.clipboard && navigator.clipboard.writeText) {
      await navigator.clipboard.writeText(text);
      return true;
    }
  } catch {
    // fallback
  }
  try {
    const ta = document.createElement("textarea");
    ta.value = text;
    ta.style.position = "fixed";
    ta.style.opacity = "0";
    document.body.appendChild(ta);
    ta.select();
    const ok = document.execCommand("copy");
    document.body.removeChild(ta);
    return ok;
  } catch {
    return false;
  }
}

function getExt(name: string): string {
  const idx = name.lastIndexOf(".");
  return idx >= 0 ? name.slice(idx).toLowerCase() : "";
}

// ===== MCP App Setup =====
const app = new App(
  { name: "Word Viewer", version: "1.0.0" },
  {},
  { autoResize: false }
);

function applyHostTheme(ctx: ReturnType<App["getHostContext"]>): void {
  if (!ctx) return;
  if (ctx.theme) {
    applyDocumentTheme(ctx.theme);
    document.documentElement.setAttribute("data-theme", ctx.theme);
  }
  if (ctx.styles?.variables) {
    applyHostStyleVariables(ctx.styles.variables);
  }
}

function refreshCapabilities(): void {
  const caps = app.getHostCapabilities() as Record<string, unknown> | undefined;
  hostCanMessage = Boolean(caps?.message);
  hostCanUpdateContext = Boolean(caps?.updateModelContext);
  btnSelAttach.classList.toggle("hidden", !hostCanUpdateContext);
  btnSelAsk.classList.toggle("hidden", !hostCanMessage);
}

// Register handlers BEFORE connect() so no initial notification is missed
app.onhostcontextchanged = (ctx) => {
  applyHostTheme(ctx);
};

app.ontoolinput = ({ arguments: args }) => {
  if (!args) return;
  const file = args.file as FileRef | undefined;
  const localPath = args.path as string | undefined;

  if (file?.resourceUri) {
    const key = `file:${file.resourceUri}`;
    if (loadedSourceKey !== key) {
      loadedSourceKey = key;
      void loadFromResourceUri(file);
    }
  } else if (typeof localPath === "string" && localPath.trim()) {
    // Wait for toolresult which validates path & metadata, just show loading
    showLoading(`正在读取 ${localPath.split("/").pop() || "Word 文档"}...`);
  }
};

app.ontoolresult = (result) => {
  const sc = result?.structuredContent as Record<string, unknown> | undefined;
  if (!sc) return;

  if (sc.capabilities && typeof sc.capabilities === "object") {
    serverCaps = sc.capabilities as ServerCapabilities;
    updateModeButtons();
  }
  if (Array.isArray(sc.recentFiles)) {
    recentFiles = sc.recentFiles as RecentEntry[];
  }

  const mode = sc.mode as string | undefined;
  if (mode === "file" && sc.file && typeof sc.file === "object") {
    const file = sc.file as FileRef;
    const key = `file:${file.resourceUri}`;
    if (loadedSourceKey !== key) {
      loadedSourceKey = key;
      void loadFromResourceUri(file);
    }
  } else if (mode === "local" && sc.localFile && typeof sc.localFile === "object") {
    const info = sc.localFile as LocalFileInfo;
    const key = `local:${info.path}:${info.mtimeMs ?? info.size}`;
    if (loadedSourceKey !== key) {
      loadedSourceKey = key;
      void loadFromLocalPath(info);
    }
  } else if (mode === "error") {
    showErrorCard(
      "无法打开该 Word 文件",
      String(sc.error || "文件路径无效或无权访问。"),
      true
    );
  } else if (mode === "empty" && !currentBytes && !currentPdf) {
    showEmptyPicker();
  }
};

// ===== State Views =====
function setDocControlsVisible(visible: boolean): void {
  elDocControls.style.visibility = visible ? "visible" : "hidden";
  btnOutline.style.visibility = visible ? "visible" : "hidden";
}

function showLoading(title: string, subtitle = "", progressPct?: number): void {
  elPaperStage.classList.add("hidden");
  elPdfStage.classList.add("hidden");
  elStateContainer.classList.remove("hidden");
  elStateContainer.innerHTML = `
    <div class="center-card">
      <div class="spinner"></div>
      <h2>${escHtml(title)}</h2>
      ${subtitle ? `<p>${escHtml(subtitle)}</p>` : ""}
      ${
        typeof progressPct === "number"
          ? `<div class="progress-bar-wrap"><div class="progress-bar-fill" style="width:${Math.min(100, Math.max(0, progressPct))}%"></div></div>`
          : ""
      }
    </div>
  `;
}

function showErrorCard(title: string, message: string, showPicker = true): void {
  elPaperStage.classList.add("hidden");
  elPdfStage.classList.add("hidden");
  elStateContainer.classList.remove("hidden");
  elStateContainer.innerHTML = `
    <div class="center-card">
      <h2>${escHtml(title)}</h2>
      <p>${escHtml(message)}</p>
      ${
        showPicker
          ? `
            <div class="drop-zone" id="errDropZone">
              <strong>拖入 .docx / .doc 文件至此，或点击选择</strong>
              <div style="margin-top:4px;font-size:11.5px;color:var(--wv-text-3);">直接从本地读取，无 10 MiB 大小限制</div>
            </div>
            <form class="path-form" id="errPathForm">
              <input class="path-input" id="errPathInput" type="text" placeholder="或输入本地绝对路径（如 /Users/.../paper.docx）" />
              <button class="btn primary" type="submit">打开</button>
            </form>
          `
          : ""
      }
    </div>
  `;

  if (showPicker) {
    bindPickerEvents("errDropZone", "errPathForm", "errPathInput");
  }
}

function showEmptyPicker(): void {
  stopAutoWatch();
  currentLocalPath = null;
  currentLocalMtimeMs = null;
  currentLocalSize = null;
  currentResourceUri = null;
  currentBytesHash = null;
  setDocControlsVisible(false);
  elDocTitle.textContent = "Word Reader";
  elDocStats.textContent = "";
  elOutlineDrawer.classList.add("hidden");
  elReviewDrawer.classList.add("hidden");
  elPaperStage.classList.add("hidden");
  elPdfStage.classList.add("hidden");
  elStateContainer.classList.remove("hidden");

  const recentHtml =
    recentFiles.length > 0
      ? `
        <div class="recent-list">
          <div class="recent-title">最近阅读</div>
          ${recentFiles
            .map(
              (r, idx) => `
              <button class="recent-item" data-recent-idx="${idx}">
                <div style="min-width:0">
                  <div class="recent-name">${escHtml(r.name)}</div>
                  <div class="recent-path">${escHtml(r.path)}</div>
                </div>
                <span style="font-size:11px;color:var(--wv-text-3);flex-shrink:0">${escHtml(formatBytes(r.size))}</span>
              </button>
            `
            )
            .join("")}
        </div>
      `
      : "";

  elStateContainer.innerHTML = `
    <div class="center-card">
      <h2>在 Antigravity 右侧阅读 Word</h2>
      <p>支持 <code>.docx</code> 即时排版预览、目录大纲、批注与修订检视、划词引用到对话，以及 LibreOffice 100% 原版式 PDF 视图（含 <code>.doc</code> 旧格式）。</p>
      <div class="drop-zone" id="emptyDropZone">
        <strong>拖入 .docx / .doc 文件至此，或点击选择文件</strong>
        <div style="margin-top:4px;font-size:11.5px;color:var(--wv-text-3);">无大小限制 · 纯本地离线解析</div>
      </div>
      <form class="path-form" id="emptyPathForm">
        <input class="path-input" id="emptyPathInput" type="text" placeholder="或输入本地路径（如 ~/Documents/draft.docx）" />
        <button class="btn primary" type="submit">打开</button>
      </form>
      ${recentHtml}
    </div>
  `;

  bindPickerEvents("emptyDropZone", "emptyPathForm", "emptyPathInput");

  elStateContainer.querySelectorAll<HTMLButtonElement>("[data-recent-idx]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const idx = parseInt(btn.dataset.recentIdx || "-1", 10);
      const item = recentFiles[idx];
      if (item) {
        void openLocalPathViaServer(item.path);
      }
    });
  });
}

function bindPickerEvents(dropId: string, formId: string, inputId: string): void {
  const dz = document.getElementById(dropId);
  if (dz) {
    dz.addEventListener("click", () => elFilePicker.click());
  }
  const form = document.getElementById(formId) as HTMLFormElement | null;
  const input = document.getElementById(inputId) as HTMLInputElement | null;
  if (form && input) {
    form.addEventListener("submit", (e) => {
      e.preventDefault();
      const p = input.value.trim();
      if (p) void openLocalPathViaServer(p);
    });
  }
}

// ===== Document Loading =====
function resetDocumentState(): void {
  clearSearch();
  closeFindBar();
  hideSelectionBar();
  currentPdf = null;
  currentAnalysis = null;
  if (pdfPageObserver) {
    pdfPageObserver.disconnect();
    pdfPageObserver = null;
  }
  elDocxStyles.innerHTML = "";
  elDocxHost.innerHTML = "";
  elPdfStage.innerHTML = "";
}

async function statLocalFileCompat(localPath: string): Promise<LocalFileInfo | null> {
  if (serverSupportsStatTool !== false) {
    try {
      const res = await app.callServerTool({
        name: "stat_local_file",
        arguments: { path: localPath },
      });
      if (!res.isError) {
        serverSupportsStatTool = true;
        const sc = res.structuredContent as { localFile?: LocalFileInfo } | undefined;
        return sc?.localFile ?? null;
      }
      const errTxt =
        res.content?.[0] && "text" in res.content[0] ? String(res.content[0].text) : "";
      if (/unknown tool|not found|unsupported/i.test(errTxt)) {
        serverSupportsStatTool = false;
      } else {
        return null;
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      if (/unknown tool|not found|-32601|-32602/i.test(msg)) {
        serverSupportsStatTool = false;
      } else {
        return null;
      }
    }
  }

  try {
    const res = await app.callServerTool({
      name: "resolve_local_file",
      arguments: { path: localPath },
    });
    if (res.isError) return null;
    const sc = res.structuredContent as { localFile?: LocalFileInfo } | undefined;
    return sc?.localFile ?? null;
  } catch {
    return null;
  }
}

async function readLocalFileBytes(
  filePath: string,
  fileName: string,
  expectedSize: number,
  showProgress: boolean
): Promise<Uint8Array> {
  const CHUNK_SIZE = 524288;
  const chunks: Uint8Array[] = [];
  let offset = 0;

  while (true) {
    if (showProgress) {
      const pct = expectedSize > 0 ? Math.round((offset / expectedSize) * 100) : 0;
      showLoading(
        `正在加载 ${fileName}`,
        `${formatBytes(offset)} / ${formatBytes(expectedSize)}`,
        pct
      );
    }
    const res = await app.callServerTool({
      name: "read_local_file_chunk",
      arguments: { path: filePath, offset, length: CHUNK_SIZE },
    });
    if (res.isError) {
      throw new Error("服务端读取文件分片失败。");
    }
    const sc = res.structuredContent as {
      chunkBase64: string;
      bytesRead: number;
      totalSize: number;
      eof: boolean;
    };
    if (sc.chunkBase64) {
      chunks.push(base64ToUint8Array(sc.chunkBase64));
    }
    offset += sc.bytesRead;
    if (sc.eof || sc.bytesRead === 0) break;
  }
  return concatUint8Arrays(chunks);
}

function stopAutoWatch(): void {
  if (autoWatchTimer !== null) {
    window.clearInterval(autoWatchTimer);
    autoWatchTimer = null;
  }
  if (pendingSettleTimer !== null) {
    window.clearTimeout(pendingSettleTimer);
    pendingSettleTimer = null;
  }
}

function startAutoWatch(): void {
  stopAutoWatch();
  if (!currentLocalPath) return;
  const pollMs = serverSupportsStatTool === false ? 3500 : 2000;
  autoWatchTimer = window.setInterval(() => {
    if (document.hidden || isReloading || !currentLocalPath) return;
    void checkLocalFileModified();
  }, pollMs);
}

async function checkLocalFileModified(): Promise<void> {
  if (!currentLocalPath || isReloading) return;
  const targetPath = currentLocalPath;
  const prevServerFlag = serverSupportsStatTool;
  const info = await statLocalFileCompat(targetPath);
  if (prevServerFlag !== serverSupportsStatTool && currentLocalPath === targetPath) {
    startAutoWatch();
  }
  if (!info || currentLocalPath !== targetPath) return;

  const changed =
    (typeof info.mtimeMs === "number" && info.mtimeMs !== currentLocalMtimeMs) ||
    info.size !== currentLocalSize;
  if (!changed) return;

  if (pendingSettleTimer !== null) {
    window.clearTimeout(pendingSettleTimer);
  }
  // Brief settle window so macOS Word atomic-save rename completes cleanly
  pendingSettleTimer = window.setTimeout(() => {
    pendingSettleTimer = null;
    if (currentLocalPath === targetPath && !isReloading) {
      void reloadCurrentDocument({ manual: false });
    }
  }, 280);
}

function updateReloadButtonState(): void {
  const canReload = Boolean(currentLocalPath || currentResourceUri);
  btnReload.disabled = !canReload;
  btnReload.title = currentLocalPath
    ? "刷新文档（已开启保存后自动同步）"
    : currentResourceUri
      ? "重新读取文档最新内容"
      : "拖入文件无磁盘路径，请重新拖入或用本地路径打开";

  btnEditInWord.disabled = !currentLocalPath;
  btnEditInWord.title = currentLocalPath
    ? `在桌面版 Microsoft Word 中打开编辑（Option+点击可在 Finder 中定位）\n${currentLocalPath}`
    : "当前视图未关联本地磁盘路径，请通过路径打开或先用 Word Reader 打开";
}

async function openCurrentInWord(revealInFinder = false): Promise<void> {
  if (!currentLocalPath) {
    showToast("当前文档无本地磁盘路径，无法直接调起桌面 Word");
    return;
  }
  const targetPath = currentLocalPath;
  btnEditInWord.disabled = true;
  try {
    const res = await app.callServerTool({
      name: "open_in_word",
      arguments: { path: targetPath, reveal: revealInFinder },
    });
    if (res.isError) {
      const errTxt =
        res.content?.[0] && "text" in res.content[0] ? String(res.content[0].text) : "";
      throw new Error(errTxt || "无法调起桌面应用");
    }
    showToast(
      revealInFinder
        ? "已在 Finder 中定位该 Word 文档"
        : "已在 Microsoft Word 中打开，保存后右侧自动同步"
    );
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    const needRestart = /unknown tool|not found|-32601|-32602/i.test(msg);
    if (needRestart) {
      const cmd = `open -a "Microsoft Word" "${targetPath.replace(/"/g, '\\"')}"`;
      await copyToClipboard(cmd);
      showToast("插件服务刚升级，重载插件或重启 Antigravity 后即支持一键直开 Word（已复制终端打开命令）", 4200);
    } else {
      showToast(`打开 Word 失败：${msg}`);
    }
  } finally {
    updateReloadButtonState();
  }
}

function formatNowTime(): string {
  return new Date().toLocaleTimeString([], {
    hour: "2-digit",
    minute: "2-digit",
    second: "2-digit",
  });
}

async function reloadCurrentDocument(opts: { manual: boolean }): Promise<void> {
  if (isReloading) return;
  if (!currentLocalPath && !currentResourceUri) {
    if (opts.manual) {
      showToast("当前拖入的文件无磁盘路径，请重新拖入或通过本地路径打开");
    }
    return;
  }

  isReloading = true;
  btnReload.classList.add("spinning");
  const prevScrollTop = elViewport.scrollTop;
  const prevViewMode = viewMode;
  const targetLocalPath = currentLocalPath;
  const targetResourceUri = currentResourceUri;

  try {
    if (targetLocalPath) {
      const info = await statLocalFileCompat(targetLocalPath);
      if (!info) {
        if (opts.manual) showToast("文件暂不可访问，请确认未移动或稍后重试");
        return;
      }
      if (currentLocalPath !== targetLocalPath) return;

      if (currentFileExt === ".doc") {
        const changed =
          info.mtimeMs !== currentLocalMtimeMs || info.size !== currentLocalSize;
        if (!changed && !opts.manual) return;
        currentLocalMtimeMs = info.mtimeMs ?? null;
        currentLocalSize = info.size;
        currentPdf = null;
        loadedSourceKey = `local:${info.path}:${info.mtimeMs ?? info.size}`;
        elDocStats.textContent = `${formatBytes(info.size)} · .doc`;
        await switchToPdfMode();
        window.requestAnimationFrame(() => {
          elViewport.scrollTop = prevScrollTop;
        });
        showToast(changed ? `已同步最新修改 (${formatNowTime()})` : "已重新渲染当前文档");
        return;
      }

      const nextBytes = await readLocalFileBytes(info.path, info.name, info.size, false);
      if (currentLocalPath !== targetLocalPath || nextBytes.byteLength === 0) return;

      const nextHash = fastHashBytes(nextBytes);
      const isUnchanged =
        currentBytesHash !== null &&
        nextHash === currentBytesHash &&
        info.mtimeMs === currentLocalMtimeMs &&
        info.size === currentLocalSize;
      if (isUnchanged) {
        if (opts.manual) showToast("当前已是最新版本");
        return;
      }

      // Validate OOXML zip before swapping live DOM so mid-save transient writes never blank the view
      const nextAnalysis = await analyzeDocx(new Uint8Array(nextBytes).buffer);
      if (currentLocalPath !== targetLocalPath) return;

      currentBytes = nextBytes;
      currentBytesHash = nextHash;
      currentLocalMtimeMs = info.mtimeMs ?? null;
      currentLocalSize = info.size;
      currentAnalysis = nextAnalysis;
      currentPdf = null;
      loadedSourceKey = `local:${info.path}:${info.mtimeMs ?? info.size}`;

      if (prevViewMode === "pdf") {
        updateToolbarAndPanels();
        await switchToPdfMode();
      } else {
        const ok = await renderDocxDom(prevViewMode);
        updateToolbarAndPanels();
        if (ok) {
          elStateContainer.classList.add("hidden");
          elPdfStage.classList.add("hidden");
          elPaperStage.classList.remove("hidden");
          updateModeButtons();
          applyZoom();
        }
      }
      window.requestAnimationFrame(() => {
        elViewport.scrollTop = prevScrollTop;
      });
      showToast(`已同步最新修改 (${formatNowTime()})`);
    } else if (targetResourceUri) {
      const res = await app.readServerResource({ uri: targetResourceUri });
      const item = res?.contents?.[0];
      if (!item || !("blob" in item) || typeof item.blob !== "string") {
        if (opts.manual) showToast("无法重新读取文档内容");
        return;
      }
      if (currentResourceUri !== targetResourceUri) return;

      const nextBytes = base64ToUint8Array(item.blob);
      const nextHash = fastHashBytes(nextBytes);
      if (currentBytesHash !== null && nextHash === currentBytesHash) {
        if (opts.manual) showToast("当前已是最新版本");
        return;
      }

      const nextAnalysis =
        currentFileExt === ".docx"
          ? await analyzeDocx(new Uint8Array(nextBytes).buffer)
          : null;
      if (currentResourceUri !== targetResourceUri) return;

      currentBytes = nextBytes;
      currentBytesHash = nextHash;
      if (nextAnalysis) currentAnalysis = nextAnalysis;
      currentPdf = null;

      if (prevViewMode === "pdf" || currentFileExt === ".doc") {
        if (nextAnalysis) updateToolbarAndPanels();
        await switchToPdfMode();
      } else {
        const ok = await renderDocxDom(prevViewMode);
        updateToolbarAndPanels();
        if (ok) {
          elStateContainer.classList.add("hidden");
          elPdfStage.classList.add("hidden");
          elPaperStage.classList.remove("hidden");
          updateModeButtons();
          applyZoom();
        }
      }
      window.requestAnimationFrame(() => {
        elViewport.scrollTop = prevScrollTop;
      });
      showToast(`已同步最新修改 (${formatNowTime()})`);
    }
  } catch (err) {
    // Auto-reload silently retries on next tick if Word was mid-save; manual click informs user
    if (opts.manual) {
      const msg = err instanceof Error ? err.message : String(err);
      showToast(`刷新失败（文件正在写入或暂不可读）：${msg}`);
    }
  } finally {
    isReloading = false;
    btnReload.classList.remove("spinning");
  }
}

async function loadFromResourceUri(file: FileRef): Promise<void> {
  stopAutoWatch();
  resetDocumentState();
  currentFileName = file.name;
  currentFileExt = getExt(file.name) || ".docx";
  currentLocalPath = null;
  currentLocalMtimeMs = null;
  currentLocalSize = null;
  currentResourceUri = file.resourceUri;
  currentBytesHash = null;
  elDocTitle.textContent = file.name;
  setDocControlsVisible(false);
  showLoading(`正在打开 ${file.name}...`);

  try {
    await appReadyPromise;
    // If host passed a file:// URI, upgrade seamlessly to local-path tracking for low-overhead live sync
    if (file.resourceUri.startsWith("file://")) {
      const localInfo = await statLocalFileCompat(file.resourceUri);
      if (localInfo) {
        currentLocalPath = localInfo.path;
        currentLocalMtimeMs = localInfo.mtimeMs ?? null;
        currentLocalSize = localInfo.size;
      }
    }

    const res = await app.readServerResource({ uri: file.resourceUri });
    const item = res?.contents?.[0];
    if (!item || !("blob" in item) || typeof item.blob !== "string") {
      throw new Error("宿主未返回有效的二进制文件内容。");
    }
    const bytes = base64ToUint8Array(item.blob);
    currentBytes = bytes;
    currentBytesHash = fastHashBytes(bytes);

    // If opened via opaque antigravity-file:// URI, resolve unique local path from recent files by exact name + size
    if (!currentLocalPath) {
      try {
        if (recentFiles.length === 0) {
          const rf = await app.callServerTool({ name: "get_recent_files", arguments: {} });
          const rsc = rf.structuredContent as { recentFiles?: RecentEntry[] } | undefined;
          if (rsc?.recentFiles) recentFiles = rsc.recentFiles;
        }
        const matches = recentFiles.filter(
          (r) => r.name === file.name && r.size === bytes.byteLength
        );
        if (matches.length === 1) {
          const localInfo = await statLocalFileCompat(matches[0].path);
          if (localInfo && localInfo.size === bytes.byteLength) {
            currentLocalPath = localInfo.path;
            currentLocalMtimeMs = localInfo.mtimeMs ?? null;
            currentLocalSize = localInfo.size;
          }
        }
      } catch {
        // non-fatal
      }
    }

    await renderLoadedBytes();
    updateReloadButtonState();
    startAutoWatch();
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    const isTooLarge = /10\s*m|size|limit|large|too big/i.test(msg);
    showErrorCard(
      isTooLarge ? "文件超过 10 MiB 快速读取限额" : `无法读取 ${file.name}`,
      isTooLarge
        ? "Antigravity 文件直读接口单文件上限为 10 MiB。你可以直接将这份 Word 拖入下方区域（无大小限制），或粘贴它的本地绝对路径即可完整阅读。"
        : `读取失败：${msg}。你也可以直接拖入文件或输入本地路径打开。`,
      true
    );
  }
}

async function openLocalPathViaServer(rawPath: string): Promise<void> {
  showLoading("正在定位本地 Word 文件...", rawPath);
  try {
    const res = await app.callServerTool({
      name: "resolve_local_file",
      arguments: { path: rawPath },
    });
    if (res.isError) {
      const txt =
        (res.content?.[0] && "text" in res.content[0] ? res.content[0].text : "") ||
        "文件不存在或格式不支持";
      throw new Error(txt);
    }
    const sc = res.structuredContent as {
      localFile: LocalFileInfo;
      recentFiles?: RecentEntry[];
    };
    if (sc.recentFiles) recentFiles = sc.recentFiles;
    loadedSourceKey = `local:${sc.localFile.path}:${sc.localFile.mtimeMs ?? sc.localFile.size}`;
    await loadFromLocalPath(sc.localFile);
  } catch (err) {
    showErrorCard(
      "无法打开本地文件",
      err instanceof Error ? err.message : String(err),
      true
    );
  }
}

async function loadFromLocalPath(info: LocalFileInfo): Promise<void> {
  stopAutoWatch();
  resetDocumentState();
  currentFileName = info.name;
  currentFileExt = info.ext || getExt(info.name) || ".docx";
  currentLocalPath = info.path;
  currentLocalMtimeMs = info.mtimeMs ?? null;
  currentLocalSize = info.size;
  currentResourceUri = null;
  currentBytes = null;
  currentBytesHash = null;
  elDocTitle.textContent = info.name;
  setDocControlsVisible(false);

  // Legacy .doc: convert directly on server without downloading bytes to browser
  if (currentFileExt === ".doc") {
    elDocStats.textContent = `${formatBytes(info.size)} · .doc`;
    await switchToPdfMode();
    updateReloadButtonState();
    startAutoWatch();
    return;
  }

  try {
    const bytes = await readLocalFileBytes(info.path, info.name, info.size, true);
    currentBytes = bytes;
    currentBytesHash = fastHashBytes(bytes);
    await renderLoadedBytes();
    updateReloadButtonState();
    startAutoWatch();
  } catch (err) {
    showErrorCard(
      `加载 ${info.name} 失败`,
      err instanceof Error ? err.message : String(err),
      true
    );
  }
}

async function loadFromBrowserFile(file: File): Promise<void> {
  stopAutoWatch();
  resetDocumentState();
  currentFileName = file.name;
  currentFileExt = getExt(file.name) || ".docx";
  currentLocalPath = null;
  currentLocalMtimeMs = null;
  currentLocalSize = null;
  currentResourceUri = null;
  currentBytesHash = null;
  loadedSourceKey = `drop:${file.name}:${file.size}:${file.lastModified}`;
  elDocTitle.textContent = file.name;
  setDocControlsVisible(false);
  showLoading(`正在解析 ${file.name}...`, formatBytes(file.size));

  try {
    const ab = await file.arrayBuffer();
    currentBytes = new Uint8Array(ab);
    currentBytesHash = fastHashBytes(currentBytes);
    await renderLoadedBytes();
    updateReloadButtonState();
  } catch (err) {
    showErrorCard(
      `解析 ${file.name} 失败`,
      err instanceof Error ? err.message : String(err),
      true
    );
  }
}

async function renderLoadedBytes(): Promise<void> {
  if (!currentBytes) return;

  if (currentFileExt === ".doc") {
    elDocStats.textContent = `${formatBytes(currentBytes.byteLength)} · 旧版 .doc`;
    await switchToPdfMode();
    return;
  }

  showLoading(`正在排版 ${currentFileName}...`, formatBytes(currentBytes.byteLength));

  const ab = new Uint8Array(currentBytes).buffer;

  // Run OOXML analysis in parallel with docx-preview rendering
  const [analysis, renderedOk] = await Promise.all([
    analyzeDocx(ab),
    renderDocxDom(viewMode === "paged" ? "paged" : "flow"),
  ]);

  currentAnalysis = analysis;
  if (!renderedOk) {
    updateToolbarAndPanels();
    return;
  }
  if (viewMode === "pdf") viewMode = "flow";
  updateToolbarAndPanels();
  elStateContainer.classList.add("hidden");
  elPdfStage.classList.add("hidden");
  elPaperStage.classList.remove("hidden");
  setDocControlsVisible(true);
  updateModeButtons();
  applyZoom();

  // Auto-hint if document has comments or revisions
  const totalReview = analysis.comments.length + analysis.revisions.length;
  if (totalReview > 0) {
    elReviewBadge.textContent = String(totalReview);
    elReviewBadge.classList.remove("hidden");
    elReviewBadge.classList.add("warn");
  }
}

async function renderDocxDom(targetMode: "flow" | "paged"): Promise<boolean> {
  if (!currentBytes) return false;
  clearSearch();
  elDocxStyles.innerHTML = "";
  elDocxHost.innerHTML = "";

  const isFlow = targetMode === "flow";
  elPaperStage.classList.toggle("mode-flow", isFlow);
  elPaperStage.classList.toggle("mode-paged", !isFlow);
  elPaperStage.classList.toggle("paper-dark", paperDark);
  elDocxHost.classList.toggle("hide-changes", !showChanges);

  const ab = new Uint8Array(currentBytes).buffer;

  try {
    await renderAsync(ab, elDocxHost, elDocxStyles, {
      className: "docx",
      inWrapper: !isFlow,
      ignoreWidth: isFlow,
      ignoreHeight: isFlow,
      ignoreFonts: false,
      breakPages: !isFlow,
      ignoreLastRenderedPageBreak: true,
      experimental: false,
      trimXmlDeclaration: true,
      useBase64URL: true,
      renderHeaders: !isFlow,
      renderFooters: !isFlow,
      renderFootnotes: true,
      renderEndnotes: true,
      renderComments: true,
      renderChanges: true,
      debug: false,
    });
  } catch (err) {
    // Fallback gracefully to LibreOffice PDF mode if docx-preview fails on exotic OOXML
    if (serverCaps.libreOffice) {
      showToast("前端解析受限，正在切换 LibreOffice 原版式预览...");
      await switchToPdfMode();
      return false;
    }
    throw err;
  }

  // Bind click on inline comment badges to open review drawer
  elDocxHost.querySelectorAll<HTMLElement>(".docx-comment-ref").forEach((refEl, idx) => {
    refEl.title = "点击在审阅面板查看批注";
    refEl.addEventListener("click", (e) => {
      e.stopPropagation();
      reviewTab = "comments";
      openReviewDrawer();
      const card = elReviewBody.querySelector<HTMLElement>(`[data-comment-idx="${idx}"]`);
      if (card) {
        card.scrollIntoView({ behavior: "smooth", block: "center" });
        flashElement(card);
      }
    });
  });

  // Bind click on embedded images to open lightbox
  elDocxHost.querySelectorAll<HTMLImageElement>("img").forEach((img) => {
    img.addEventListener("click", () => {
      if (img.src) openLightbox(img.src);
    });
  });

  // Make external hyperlinks open via host app.openLink
  elDocxHost.querySelectorAll<HTMLAnchorElement>("a[href]").forEach((a) => {
    const href = a.getAttribute("href") || "";
    if (/^https?:\/\//i.test(href)) {
      a.addEventListener("click", (e) => {
        e.preventDefault();
        void app.openLink({ url: href }).catch(() => {
          showToast("链接已阻止：" + href);
        });
      });
    }
  });
  return true;
}

// ===== PDF Fidelity Mode (LibreOffice) =====
async function uploadBytesForPdf(): Promise<string> {
  if (!currentBytes) throw new Error("没有可转换的文档数据。");
  const CHUNK_SIZE = 480000; // 480 KB raw -> ~640 KB base64 (< 1 MiB safe)
  const totalChunks = Math.max(1, Math.ceil(currentBytes.length / CHUNK_SIZE));
  const uploadId = `wv_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 10)}`;

  let tempPath = "";
  for (let i = 0; i < totalChunks; i++) {
    const start = i * CHUNK_SIZE;
    const end = Math.min(start + CHUNK_SIZE, currentBytes.length);
    const slice = currentBytes.subarray(start, end);
    const pct = Math.round(((i + 1) / totalChunks) * 45);
    showLoading(
      "正在准备 LibreOffice 原版式转换...",
      `传输文档 (${i + 1}/${totalChunks})`,
      pct
    );

    const res = await app.callServerTool({
      name: "upload_temp_chunk",
      arguments: {
        uploadId,
        chunkIndex: i,
        totalChunks,
        chunkBase64: uint8ArrayToBase64(slice),
        fileName: currentFileName || `document${currentFileExt}`,
      },
    });
    if (res.isError) {
      throw new Error("上传文档分片至本地转换服务失败。");
    }
    const sc = res.structuredContent as { ready: boolean; tempPath: string | null };
    if (sc.ready && sc.tempPath) {
      tempPath = sc.tempPath;
    }
  }
  if (!tempPath) throw new Error("文档装配失败。");
  return tempPath;
}

async function switchToPdfMode(): Promise<void> {
  if (!serverCaps.libreOffice) {
    showToast("未检测到本机 LibreOffice (soffice)，无法转换 PDF 版式。");
    return;
  }

  viewMode = "pdf";
  updateModeButtons();
  setDocControlsVisible(true);

  if (!currentPdf) {
    try {
      let args: Record<string, unknown>;
      if (currentLocalPath) {
        showLoading("正在调用 LibreOffice 渲染原版式 PDF...", currentFileName, 60);
        args = { path: currentLocalPath, fileName: currentFileName };
      } else {
        const tempPath = await uploadBytesForPdf();
        showLoading("正在调用 LibreOffice 渲染原版式 PDF...", currentFileName, 70);
        args = { tempPath, fileName: currentFileName };
      }

      const res = await app.callServerTool({
        name: "convert_word_to_pdf",
        arguments: args,
      });
      if (res.isError) {
        const txt =
          (res.content?.[0] && "text" in res.content[0] ? res.content[0].text : "") ||
          "LibreOffice 转换失败。";
        throw new Error(txt);
      }
      currentPdf = res.structuredContent as unknown as PdfInfo;
    } catch (err) {
      showErrorCard(
        "PDF 原版式转换失败",
        err instanceof Error ? err.message : String(err),
        currentFileExt === ".doc"
      );
      if (currentFileExt === ".docx" && currentBytes) {
        viewMode = "flow";
        updateModeButtons();
        elStateContainer.classList.add("hidden");
        elPaperStage.classList.remove("hidden");
        showToast("已恢复为即时排版视图");
      }
      return;
    }
  }

  renderPdfView(currentPdf);
}

function renderPdfView(pdf: PdfInfo): void {
  elStateContainer.classList.add("hidden");
  elPaperStage.classList.add("hidden");
  elPdfStage.classList.remove("hidden");
  elPdfStage.innerHTML = "";

  if (pdfPageObserver) {
    pdfPageObserver.disconnect();
    pdfPageObserver = null;
  }

  const banner = document.createElement("div");
  banner.className = "pdf-banner";
  banner.innerHTML = `
    <div>
      <strong>LibreOffice 原版式 PDF</strong> · 共 ${pdf.pageCount} 页${pdf.cacheHit ? "（缓存秒开）" : ""}
    </div>
    <div style="display:flex;gap:6px;align-items:center;">
      <button class="btn outline" id="btnPdfDpi">${pdfDpi >= 180 ? "高清 180 DPI" : "标准 145 DPI"}</button>
      <button class="btn primary" id="btnOpenNativePdf">在内置 PDF 阅读器打开</button>
    </div>
  `;
  elPdfStage.appendChild(banner);

  banner.querySelector("#btnOpenNativePdf")?.addEventListener("click", () => {
    void openInAntigravityPdfViewer(pdf.pdfUri);
  });

  banner.querySelector("#btnPdfDpi")?.addEventListener("click", () => {
    pdfDpi = pdfDpi >= 180 ? 145 : 180;
    renderPdfView(pdf);
  });

  if (!serverCaps.pdftoppm) {
    const note = document.createElement("div");
    note.className = "center-card";
    note.innerHTML = `
      <h2>PDF 已生成（共 ${pdf.pageCount} 页）</h2>
      <p>点击上方「在内置 PDF 阅读器打开」即可在 Antigravity 原生 PDF 标签页中查看。</p>
    `;
    elPdfStage.appendChild(note);
    return;
  }

  const cards: HTMLDivElement[] = [];
  for (let p = 1; p <= pdf.pageCount; p++) {
    const card = document.createElement("div");
    card.className = "pdf-page-card";
    card.dataset.page = String(p);
    card.dataset.loaded = "0";
    card.innerHTML = `
      <div class="pdf-page-loading">正在渲染第 ${p} / ${pdf.pageCount} 页...</div>
      <span class="pdf-page-num">${p} / ${pdf.pageCount}</span>
    `;
    elPdfStage.appendChild(card);
    cards.push(card);
  }

  // Lazy-render visible pages with concurrency guard (max 2 parallel)
  const queue: HTMLDivElement[] = [];
  let inFlight = 0;

  const pump = () => {
    while (inFlight < 2 && queue.length > 0) {
      const card = queue.shift()!;
      if (card.dataset.loaded !== "queued") continue;
      card.dataset.loaded = "loading";
      const pageNum = parseInt(card.dataset.page || "1", 10);
      inFlight++;
      app
        .callServerTool({
          name: "render_pdf_page",
          arguments: { pdfPath: pdf.pdfPath, page: pageNum, dpi: pdfDpi },
        })
        .then((res) => {
          if (res.isError) throw new Error("渲染失败");
          const sc = res.structuredContent as {
            mimeType: string;
            dataBase64: string;
            page: number;
          };
          const src = `data:${sc.mimeType};base64,${sc.dataBase64}`;
          card.innerHTML = "";
          const img = document.createElement("img");
          img.src = src;
          img.alt = `Page ${pageNum}`;
          img.addEventListener("click", () => openLightbox(src));
          card.appendChild(img);
          const tag = document.createElement("span");
          tag.className = "pdf-page-num";
          tag.textContent = `${pageNum} / ${pdf.pageCount}`;
          card.appendChild(tag);
          card.dataset.loaded = "1";
        })
        .catch(() => {
          card.dataset.loaded = "err";
          card.innerHTML = `<div class="pdf-page-loading">第 ${pageNum} 页渲染失败</div>`;
        })
        .finally(() => {
          inFlight--;
          pump();
        });
    }
  };

  pdfPageObserver = new IntersectionObserver(
    (entries) => {
      for (const entry of entries) {
        if (!entry.isIntersecting) continue;
        const card = entry.target as HTMLDivElement;
        if (card.dataset.loaded === "0") {
          card.dataset.loaded = "queued";
          queue.push(card);
        }
      }
      pump();
    },
    { root: elViewport, rootMargin: "600px 0px" }
  );

  for (const c of cards) {
    pdfPageObserver.observe(c);
  }
  applyZoom();
}

async function openInAntigravityPdfViewer(pdfUri: string): Promise<void> {
  try {
    const req = {
      method: "com.google.antigravity/toggle-aux-pane",
      params: { tabType: "fileView", uri: pdfUri },
    } as unknown as Parameters<App["request"]>[0];
    const result = (await app.request(
      req,
      z.object({ isError: z.boolean().optional() }).passthrough()
    )) as { isError?: boolean };
    if (result?.isError) {
      showToast("无法自动打开内置 PDF 标签页，已留在当前高清分页视图。");
    } else {
      showToast("已在 Antigravity 内置 PDF 阅读器打开");
    }
  } catch {
    showToast("当前宿主不支持跳转 PDF 标签页，请直接浏览下方高清页图。");
  }
}

// ===== Toolbar, Outline & Review Panels =====
function updateModeButtons(): void {
  btnModeFlow.classList.toggle("active", viewMode === "flow");
  btnModePaged.classList.toggle("active", viewMode === "paged");
  btnModePdf.classList.toggle("active", viewMode === "pdf");

  const isLegacyDoc = currentFileExt === ".doc";
  btnModeFlow.disabled = isLegacyDoc;
  btnModePaged.disabled = isLegacyDoc;
  btnModePdf.disabled = !serverCaps.libreOffice;
  btnFind.disabled = viewMode === "pdf";
  updateReloadButtonState();
}

function updateToolbarAndPanels(): void {
  const a = currentAnalysis;
  if (!a) return;

  const sizeStr = currentBytes ? formatBytes(currentBytes.byteLength) : "";
  const wordParts: string[] = [];
  if (a.meta.cjkChars > 0) wordParts.push(`${a.meta.cjkChars} 字`);
  if (a.meta.latinWords > 0) wordParts.push(`${a.meta.latinWords} words`);
  if (wordParts.length === 0 && a.meta.paragraphs > 0) {
    wordParts.push(`${a.meta.paragraphs} 段`);
  }
  elDocStats.textContent = [wordParts.join(" · "), sizeStr].filter(Boolean).join(" · ");

  // Revisions toggle button
  const hasRevs = a.revisions.length > 0;
  btnToggleChanges.classList.toggle("hidden", !hasRevs);
  if (hasRevs) {
    btnToggleChanges.classList.toggle("active", showChanges);
    elChangesBtnText.textContent = showChanges
      ? `修订 (${a.revisions.length})`
      : "终稿无痕";
  }

  // Review badge
  const totalReview = a.comments.length + a.revisions.length;
  elReviewBadge.textContent = String(totalReview);
  elReviewBadge.classList.toggle("hidden", totalReview === 0);
  elTabCommentsCount.textContent = String(a.comments.length);
  elTabRevisionsCount.textContent = String(a.revisions.length);

  renderOutlineDrawer();
  renderReviewDrawer();
}

function renderOutlineDrawer(): void {
  const a = currentAnalysis;
  if (!a) {
    elOutlineBody.innerHTML = `<div class="drawer-empty">暂无大纲信息</div>`;
    return;
  }

  const m = a.meta;
  const metaRows: string[] = [];
  if (m.author) metaRows.push(`<div><strong>作者：</strong>${escHtml(m.author)}</div>`);
  if (m.lastModifiedBy && m.lastModifiedBy !== m.author) {
    metaRows.push(`<div><strong>修改：</strong>${escHtml(m.lastModifiedBy)}</div>`);
  }
  if (m.modified) metaRows.push(`<div><strong>更新：</strong>${escHtml(m.modified)}</div>`);

  const metaHtml = `
    <div class="meta-card">
      ${metaRows.join("")}
      <div class="meta-grid">
        <div class="meta-kv"><span>段落：</span>${m.paragraphs}</div>
        <div class="meta-kv"><span>表格：</span>${m.tables}</div>
        <div class="meta-kv"><span>图片：</span>${m.images}</div>
        <div class="meta-kv"><span>脚注：</span>${m.footnotes}</div>
        <div class="meta-kv"><span>批注：</span>${a.comments.length}</div>
        <div class="meta-kv"><span>修订：</span>${a.revisions.length}</div>
      </div>
    </div>
  `;

  if (a.outline.length === 0) {
    elOutlineBody.innerHTML =
      metaHtml +
      `<div class="drawer-empty">文档未使用 Word 标题样式（Heading 1–6 / 标题 1–6）。</div>`;
    return;
  }

  elOutlineBody.innerHTML =
    metaHtml +
    a.outline
      .map(
        (item, idx) => `
        <button class="outline-item lvl-${item.level}" data-outline-idx="${idx}" title="${escHtml(item.text)}">
          ${escHtml(item.text)}
        </button>
      `
      )
      .join("");

  elOutlineBody.querySelectorAll<HTMLButtonElement>("[data-outline-idx]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const idx = parseInt(btn.dataset.outlineIdx || "0", 10);
      const item = a.outline[idx];
      if (item) jumpToHeading(item.normalized);
    });
  });
}

function renderReviewDrawer(): void {
  const a = currentAnalysis;
  tabComments.classList.toggle("active", reviewTab === "comments");
  tabRevisions.classList.toggle("active", reviewTab === "revisions");

  if (!a) {
    elReviewBody.innerHTML = `<div class="drawer-empty">暂无审阅数据</div>`;
    return;
  }

  if (reviewTab === "comments") {
    if (a.comments.length === 0) {
      elReviewBody.innerHTML = `<div class="drawer-empty">当前文档没有 Word 批注。</div>`;
      return;
    }
    elReviewBody.innerHTML = a.comments
      .map(
        (c, idx) => `
        <div class="review-card ${c.done ? "resolved" : ""}" data-comment-idx="${idx}">
          <div class="review-card-head">
            <span class="review-author">${escHtml(c.author)}${c.done ? " ✓已解决" : ""}</span>
            <span class="review-date">${escHtml(c.date)}</span>
          </div>
          ${c.anchorText ? `<div class="review-anchor">“${escHtml(c.anchorText)}”</div>` : ""}
          <div class="review-text">${escHtml(c.text)}</div>
          <div class="review-actions">
            <button class="mini-btn" data-act="jump">定位</button>
            ${hostCanUpdateContext ? `<button class="mini-btn" data-act="attach">引用到对话</button>` : ""}
            ${hostCanMessage ? `<button class="mini-btn" data-act="ask">发给 AI 处理</button>` : ""}
          </div>
        </div>
      `
      )
      .join("");

    elReviewBody.querySelectorAll<HTMLDivElement>("[data-comment-idx]").forEach((card) => {
      const idx = parseInt(card.dataset.commentIdx || "0", 10);
      const c = a.comments[idx];
      if (!c) return;

      card.addEventListener("click", (e) => {
        const target = e.target as HTMLElement;
        const act = target.dataset.act;
        if (act === "attach") {
          e.stopPropagation();
          void attachCommentToChat(c);
          return;
        }
        if (act === "ask") {
          e.stopPropagation();
          void askAiAboutComment(c);
          return;
        }
        jumpToComment(idx, c.anchorText);
      });
    });
  } else {
    if (a.revisions.length === 0) {
      elReviewBody.innerHTML = `<div class="drawer-empty">当前文档没有修订（Track Changes）记录。</div>`;
      return;
    }
    elReviewBody.innerHTML = a.revisions
      .map(
        (r, idx) => `
        <div class="review-card" data-rev-idx="${idx}">
          <div class="review-card-head">
            <span class="review-author">
              <span class="rev-pill ${r.type}">${r.type === "ins" ? "插入" : "删除"}</span>
              ${escHtml(r.author)}
            </span>
            <span class="review-date">${escHtml(r.date)}</span>
          </div>
          <div class="review-text" style="${r.type === "del" ? "text-decoration:line-through;color:var(--wv-danger);" : "color:var(--wv-success);"}">${escHtml(r.text)}</div>
          <div style="margin-top:4px;font-size:11px;color:var(--wv-text-3);overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${escHtml(r.context)}</div>
        </div>
      `
      )
      .join("");

    elReviewBody.querySelectorAll<HTMLDivElement>("[data-rev-idx]").forEach((card) => {
      const idx = parseInt(card.dataset.revIdx || "0", 10);
      const r = a.revisions[idx];
      if (!r) return;
      card.addEventListener("click", () => jumpToRevision(r.type, r.domIndex, r.text));
    });
  }
}

// ===== Navigation & Jump Highlighting =====
function flashElement(el: HTMLElement): void {
  el.classList.remove("wv-flash");
  void el.offsetWidth;
  el.classList.add("wv-flash");
}

function jumpToHeading(normalizedTarget: string): void {
  if (viewMode === "pdf") {
    showToast("大纲定位仅在流式/分页视图可用");
    return;
  }
  const candidates = elDocxHost.querySelectorAll<HTMLElement>("p, h1, h2, h3, h4, h5, h6");
  let best: HTMLElement | null = null;
  for (let i = 0; i < candidates.length; i++) {
    const el = candidates[i];
    const txt = normalizeText(el.textContent || "").toLowerCase();
    if (txt === normalizedTarget) {
      best = el;
      break;
    }
    if (!best && txt && txt.includes(normalizedTarget)) {
      best = el;
    }
  }
  if (best) {
    best.scrollIntoView({ behavior: "smooth", block: "center" });
    flashElement(best);
    if (window.innerWidth <= 780) elOutlineDrawer.classList.add("hidden");
  } else {
    showToast("未在当前视图找到该标题");
  }
}

function jumpToComment(idx: number, anchorText: string): void {
  if (viewMode === "pdf") {
    showToast("批注定位请切换回流式或分页视图");
    return;
  }
  const refs = elDocxHost.querySelectorAll<HTMLElement>(".docx-comment-ref");
  if (refs[idx]) {
    refs[idx].scrollIntoView({ behavior: "smooth", block: "center" });
    flashElement((refs[idx].closest("p") as HTMLElement) || refs[idx]);
    if (window.innerWidth <= 780) elReviewDrawer.classList.add("hidden");
    return;
  }
  if (anchorText) {
    const needle = anchorText.slice(0, 40).toLowerCase();
    const ps = elDocxHost.querySelectorAll<HTMLElement>("p, td");
    for (let i = 0; i < ps.length; i++) {
      const txt = normalizeText(ps[i].textContent || "").toLowerCase();
      if (txt.includes(needle)) {
        ps[i].scrollIntoView({ behavior: "smooth", block: "center" });
        flashElement(ps[i]);
        if (window.innerWidth <= 780) elReviewDrawer.classList.add("hidden");
        return;
      }
    }
  }
  showToast("未找到批注正文锚点");
}

function jumpToRevision(type: "ins" | "del", domIndex: number, text: string): void {
  if (viewMode === "pdf") {
    showToast("修订定位请切换回流式或分页视图");
    return;
  }
  if (!showChanges) {
    showChanges = true;
    elDocxHost.classList.remove("hide-changes");
    updateToolbarAndPanels();
  }
  const els = elDocxHost.querySelectorAll<HTMLElement>(type);
  let target = els[domIndex] || null;
  if (!target) {
    const needle = text.slice(0, 30).toLowerCase();
    for (let i = 0; i < els.length; i++) {
      if (normalizeText(els[i].textContent || "").toLowerCase().includes(needle)) {
        target = els[i];
        break;
      }
    }
  }
  if (target) {
    target.scrollIntoView({ behavior: "smooth", block: "center" });
    flashElement(target);
    if (window.innerWidth <= 780) elReviewDrawer.classList.add("hidden");
  } else {
    showToast("未在正文中定位到该修订");
  }
}

// ===== Zoom =====
function computeAutoScale(): number {
  if (viewMode === "flow") return 1;
  const avail = Math.max(260, elViewport.clientWidth - 36);
  if (viewMode === "paged") {
    const firstPage = elDocxHost.querySelector<HTMLElement>("section.docx");
    const naturalW = firstPage ? firstPage.offsetWidth : 794;
    if (naturalW > 0 && naturalW > avail) {
      return Math.max(0.42, Math.min(1, avail / naturalW));
    }
    return 1;
  }
  return 1;
}

function applyZoom(): void {
  const scale = zoomLevel === "auto" ? computeAutoScale() : zoomLevel;
  const pct = Math.round(scale * 100);
  elZoomLabel.textContent = zoomLevel === "auto" ? `${pct}%` : `${pct}%`;

  if (viewMode === "pdf") {
    const widthPct = Math.round(scale * 100);
    elPdfStage.querySelectorAll<HTMLElement>(".pdf-page-card").forEach((c) => {
      c.style.maxWidth = `${Math.round(860 * scale)}px`;
    });
    elZoomLabel.textContent = `${widthPct}%`;
    return;
  }

  // Chromium / Electron native zoom keeps scrollbar & hit-testing perfectly aligned
  const target = viewMode === "flow" ? elPaperStage : elDocxHost;
  (elPaperStage.style as unknown as { zoom: string }).zoom =
    viewMode === "flow" ? String(scale) : "";
  (elDocxHost.style as unknown as { zoom: string }).zoom =
    viewMode === "paged" ? String(scale) : "";
  void target;
}

// ===== In-Document Full-Text Search =====
function clearSearch(): void {
  if (searchMatches.length === 0) return;
  for (const mark of searchMatches) {
    const parent = mark.parentNode;
    if (!parent) continue;
    parent.replaceChild(document.createTextNode(mark.textContent || ""), mark);
    parent.normalize();
  }
  searchMatches = [];
  currentSearchIdx = -1;
  elFindCount.textContent = "0/0";
}

function runSearch(query: string): void {
  clearSearch();
  const q = query.trim();
  if (!q || viewMode === "pdf") return;

  const lowerQ = q.toLowerCase();
  const textNodes: Text[] = [];
  const walker = document.createTreeWalker(elDocxHost, NodeFilter.SHOW_TEXT, {
    acceptNode(node) {
      const p = node.parentElement;
      if (!p) return NodeFilter.FILTER_REJECT;
      if (p.closest(".docx-comment-popover, style, script")) {
        return NodeFilter.FILTER_REJECT;
      }
      if (!showChanges && p.closest("del")) {
        return NodeFilter.FILTER_REJECT;
      }
      return (node.nodeValue || "").toLowerCase().includes(lowerQ)
        ? NodeFilter.FILTER_ACCEPT
        : NodeFilter.FILTER_SKIP;
    },
  });

  let n: Node | null;
  while ((n = walker.nextNode())) {
    textNodes.push(n as Text);
  }

  for (const tn of textNodes) {
    const orig = tn.nodeValue || "";
    const lower = orig.toLowerCase();
    const frag = document.createDocumentFragment();
    let pos = 0;
    let idx = lower.indexOf(lowerQ, pos);
    while (idx !== -1) {
      if (idx > pos) {
        frag.appendChild(document.createTextNode(orig.slice(pos, idx)));
      }
      const mark = document.createElement("mark");
      mark.className = "wv-mark";
      mark.textContent = orig.slice(idx, idx + q.length);
      frag.appendChild(mark);
      searchMatches.push(mark);
      pos = idx + q.length;
      idx = lower.indexOf(lowerQ, pos);
    }
    if (pos < orig.length) {
      frag.appendChild(document.createTextNode(orig.slice(pos)));
    }
    tn.parentNode?.replaceChild(frag, tn);
  }

  if (searchMatches.length > 0) {
    focusSearchMatch(0);
  } else {
    elFindCount.textContent = "0/0";
  }
}

function focusSearchMatch(index: number): void {
  if (searchMatches.length === 0) return;
  if (currentSearchIdx >= 0 && searchMatches[currentSearchIdx]) {
    searchMatches[currentSearchIdx].classList.remove("current");
  }
  currentSearchIdx = (index + searchMatches.length) % searchMatches.length;
  const cur = searchMatches[currentSearchIdx];
  cur.classList.add("current");
  cur.scrollIntoView({ behavior: "smooth", block: "center" });
  elFindCount.textContent = `${currentSearchIdx + 1}/${searchMatches.length}`;
}

function openFindBar(): void {
  if (viewMode === "pdf") {
    showToast("PDF 图片模式下暂不支持文本检索，请切回流式/分页视图或打开内置 PDF 阅读器。");
    return;
  }
  elFindBar.classList.remove("hidden");
  elFindInput.focus();
  elFindInput.select();
}

function closeFindBar(): void {
  elFindBar.classList.add("hidden");
  clearSearch();
}

// ===== Selection Quote-to-Chat =====
function hideSelectionBar(): void {
  elSelBar.classList.add("hidden");
  selectedTextCache = "";
}

function updateSelectionBar(): void {
  const sel = window.getSelection();
  if (!sel || sel.isCollapsed || sel.rangeCount === 0) {
    hideSelectionBar();
    return;
  }
  const text = sel.toString().trim();
  if (text.length < 2) {
    hideSelectionBar();
    return;
  }
  const anchorNode = sel.anchorNode;
  if (!anchorNode || !elDocxHost.contains(anchorNode)) {
    hideSelectionBar();
    return;
  }
  selectedTextCache = text;
  const rect = sel.getRangeAt(0).getBoundingClientRect();
  const top = Math.max(48, rect.top - 40);
  const left = Math.min(
    Math.max(12, rect.left + rect.width / 2 - 105),
    window.innerWidth - 230
  );
  elSelBar.style.top = `${top}px`;
  elSelBar.style.left = `${left}px`;
  elSelBar.classList.remove("hidden");
}

async function attachQuoteToChat(text: string): Promise<void> {
  const snippet = text.slice(0, 6000);
  const payload = `[摘自 Word 文档：${currentFileName || "未命名文档"}]\n> ${snippet.replace(/\n/g, "\n> ")}`;
  if (hostCanUpdateContext) {
    try {
      await app.updateModelContext({
        content: [{ type: "text", text: payload }],
      });
      showToast("已引用到左侧对话上下文，直接提问即可");
      return;
    } catch {
      // fall through
    }
  }
  const ok = await copyToClipboard(payload);
  showToast(ok ? "已复制引文到剪贴板" : "引用失败");
}

async function sendQuoteToChat(text: string): Promise<void> {
  const snippet = text.slice(0, 4000);
  const msg = `请结合左侧上下文，帮我解读/检查以下摘自 Word 文档《${currentFileName}》的段落：\n\n> ${snippet.replace(/\n/g, "\n> ")}`;
  if (hostCanMessage) {
    try {
      await app.sendMessage({
        role: "user",
        content: [{ type: "text", text: msg }],
      });
      showToast("已发送到左侧对话");
      return;
    } catch {
      // fall through
    }
  }
  await attachQuoteToChat(text);
}

async function attachCommentToChat(c: {
  author: string;
  text: string;
  anchorText: string;
}): Promise<void> {
  const lines = [
    `[Word 批注 · ${currentFileName}]`,
    `批注人：${c.author}`,
    c.anchorText ? `对应原文：“${c.anchorText}”` : "",
    `批注内容：${c.text}`,
  ].filter(Boolean);
  if (hostCanUpdateContext) {
    await app.updateModelContext({
      content: [{ type: "text", text: lines.join("\n") }],
    });
    showToast("批注已附加到左侧对话上下文");
  } else {
    await copyToClipboard(lines.join("\n"));
    showToast("批注内容已复制");
  }
}

async function askAiAboutComment(c: {
  author: string;
  text: string;
  anchorText: string;
}): Promise<void> {
  const prompt = [
    `请帮我处理 Word 文档《${currentFileName}》中的这条批注并给出具体修改建议：`,
    `- 批注人：${c.author}`,
    c.anchorText ? `- 对应原文：“${c.anchorText}”` : "",
    `- 批注意见：${c.text}`,
  ]
    .filter(Boolean)
    .join("\n");
  if (hostCanMessage) {
    await app.sendMessage({
      role: "user",
      content: [{ type: "text", text: prompt }],
    });
    showToast("已发送给 Antigravity 处理");
  } else {
    await attachCommentToChat(c);
  }
}

// ===== Drawers & Lightbox =====
function openReviewDrawer(): void {
  elReviewDrawer.classList.remove("hidden");
  btnReview.classList.add("active");
  if (window.innerWidth <= 920) {
    elOutlineDrawer.classList.add("hidden");
    btnOutline.classList.remove("active");
  }
  renderReviewDrawer();
}

function openLightbox(src: string): void {
  elLightboxImg.src = src;
  elLightbox.classList.remove("hidden");
}

// ===== Event Wiring =====
btnOutline.addEventListener("click", () => {
  const willOpen = elOutlineDrawer.classList.contains("hidden");
  elOutlineDrawer.classList.toggle("hidden", !willOpen);
  btnOutline.classList.toggle("active", willOpen);
  if (willOpen && window.innerWidth <= 920) {
    elReviewDrawer.classList.add("hidden");
    btnReview.classList.remove("active");
  }
  window.setTimeout(applyZoom, 30);
});
btnCloseOutline.addEventListener("click", () => {
  elOutlineDrawer.classList.add("hidden");
  btnOutline.classList.remove("active");
  window.setTimeout(applyZoom, 30);
});

btnReview.addEventListener("click", () => {
  const willOpen = elReviewDrawer.classList.contains("hidden");
  if (willOpen) {
    openReviewDrawer();
  } else {
    elReviewDrawer.classList.add("hidden");
    btnReview.classList.remove("active");
  }
  window.setTimeout(applyZoom, 30);
});
btnCloseReview.addEventListener("click", () => {
  elReviewDrawer.classList.add("hidden");
  btnReview.classList.remove("active");
  window.setTimeout(applyZoom, 30);
});

tabComments.addEventListener("click", () => {
  reviewTab = "comments";
  renderReviewDrawer();
});
tabRevisions.addEventListener("click", () => {
  reviewTab = "revisions";
  renderReviewDrawer();
});

btnModeFlow.addEventListener("click", async () => {
  if (viewMode === "flow" || !currentBytes || currentFileExt === ".doc") return;
  viewMode = "flow";
  zoomLevel = "auto";
  updateModeButtons();
  elPdfStage.classList.add("hidden");
  elPaperStage.classList.remove("hidden");
  await renderDocxDom("flow");
  applyZoom();
});

btnModePaged.addEventListener("click", async () => {
  if (viewMode === "paged" || !currentBytes || currentFileExt === ".doc") return;
  viewMode = "paged";
  zoomLevel = "auto";
  updateModeButtons();
  elPdfStage.classList.add("hidden");
  elPaperStage.classList.remove("hidden");
  await renderDocxDom("paged");
  applyZoom();
});

btnModePdf.addEventListener("click", () => {
  if (viewMode === "pdf") return;
  void switchToPdfMode();
});

btnZoomOut.addEventListener("click", () => {
  const cur = zoomLevel === "auto" ? computeAutoScale() : zoomLevel;
  zoomLevel = Math.max(0.5, Math.round((cur - 0.1) * 10) / 10);
  applyZoom();
});

btnZoomIn.addEventListener("click", () => {
  const cur = zoomLevel === "auto" ? computeAutoScale() : zoomLevel;
  zoomLevel = Math.min(2.0, Math.round((cur + 0.1) * 10) / 10);
  applyZoom();
});

elZoomLabel.addEventListener("click", () => {
  zoomLevel = "auto";
  applyZoom();
  showToast("已恢复适应窗口缩放");
});

btnToggleChanges.addEventListener("click", () => {
  showChanges = !showChanges;
  elDocxHost.classList.toggle("hide-changes", !showChanges);
  updateToolbarAndPanels();
  showToast(showChanges ? "显示修订标记" : "已切换为终稿无痕预览");
});

btnPaperTheme.addEventListener("click", () => {
  paperDark = !paperDark;
  elPaperStage.classList.toggle("paper-dark", paperDark);
  btnPaperTheme.classList.toggle("active", paperDark);
});

btnFind.addEventListener("click", openFindBar);
btnFindClose.addEventListener("click", closeFindBar);
btnFindNext.addEventListener("click", () => focusSearchMatch(currentSearchIdx + 1));
btnFindPrev.addEventListener("click", () => focusSearchMatch(currentSearchIdx - 1));

let searchTimer: number | null = null;
elFindInput.addEventListener("input", () => {
  if (searchTimer) window.clearTimeout(searchTimer);
  searchTimer = window.setTimeout(() => runSearch(elFindInput.value), 160);
});
elFindInput.addEventListener("keydown", (e) => {
  if (e.key === "Enter") {
    e.preventDefault();
    focusSearchMatch(currentSearchIdx + (e.shiftKey ? -1 : 1));
  } else if (e.key === "Escape") {
    closeFindBar();
  }
});

btnReload.addEventListener("click", () => {
  void reloadCurrentDocument({ manual: true });
});

btnEditInWord.addEventListener("click", (e) => {
  void openCurrentInWord(Boolean(e.altKey));
});

function triggerFocusReloadCheck(): void {
  const now = Date.now();
  if (now - lastFocusCheckAt < 1200 || isReloading) return;
  lastFocusCheckAt = now;
  if (currentLocalPath) {
    void checkLocalFileModified();
  } else if (currentResourceUri) {
    void reloadCurrentDocument({ manual: false });
  }
}

window.addEventListener("focus", triggerFocusReloadCheck);
document.addEventListener("visibilitychange", () => {
  if (!document.hidden) triggerFocusReloadCheck();
});

btnOpenOther.addEventListener("click", () => elFilePicker.click());
elFilePicker.addEventListener("change", () => {
  const file = elFilePicker.files?.[0];
  elFilePicker.value = "";
  if (file) void loadFromBrowserFile(file);
});

// Selection toolbar events
elViewport.addEventListener("mouseup", () => {
  window.setTimeout(updateSelectionBar, 15);
});
elViewport.addEventListener("scroll", hideSelectionBar, { passive: true });
document.addEventListener("mousedown", (e) => {
  if (!elSelBar.contains(e.target as Node)) {
    hideSelectionBar();
  }
});

btnSelAttach.addEventListener("click", () => {
  if (selectedTextCache) void attachQuoteToChat(selectedTextCache);
  hideSelectionBar();
});
btnSelAsk.addEventListener("click", () => {
  if (selectedTextCache) void sendQuoteToChat(selectedTextCache);
  hideSelectionBar();
});
btnSelCopy.addEventListener("click", async () => {
  if (selectedTextCache) {
    const ok = await copyToClipboard(selectedTextCache);
    showToast(ok ? "已复制选中文本" : "复制失败");
  }
  hideSelectionBar();
});

// Lightbox close
elLightbox.addEventListener("click", () => {
  elLightbox.classList.add("hidden");
  elLightboxImg.src = "";
});

// Global Drag & Drop
let dragDepth = 0;
window.addEventListener("dragenter", (e) => {
  e.preventDefault();
  dragDepth++;
  elDragOverlay.classList.remove("hidden");
});
window.addEventListener("dragover", (e) => {
  e.preventDefault();
});
window.addEventListener("dragleave", (e) => {
  e.preventDefault();
  dragDepth = Math.max(0, dragDepth - 1);
  if (dragDepth === 0) elDragOverlay.classList.add("hidden");
});
window.addEventListener("drop", (e) => {
  e.preventDefault();
  dragDepth = 0;
  elDragOverlay.classList.add("hidden");
  const file = e.dataTransfer?.files?.[0];
  if (!file) return;
  const ext = getExt(file.name);
  if (ext !== ".docx" && ext !== ".doc") {
    showToast("仅支持拖入 .docx 或 .doc 文件");
    return;
  }
  void loadFromBrowserFile(file);
});

// Global Shortcuts
window.addEventListener("keydown", (e) => {
  if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "f") {
    e.preventDefault();
    openFindBar();
  } else if (e.key === "Escape") {
    if (!elLightbox.classList.contains("hidden")) {
      elLightbox.classList.add("hidden");
      elLightboxImg.src = "";
    } else if (!elFindBar.classList.contains("hidden")) {
      closeFindBar();
    } else {
      hideSelectionBar();
    }
  }
});

// Auto-refit paged zoom on side panel resize
const resizeObs = new ResizeObserver(() => {
  if (zoomLevel === "auto" && viewMode === "paged") {
    applyZoom();
  }
});
resizeObs.observe(elViewport);

// ===== Bootstrap =====
async function bootstrap(): Promise<void> {
  showLoading("正在初始化 Word Viewer...");
  try {
    await app.connect();
    resolveAppReady();
    applyHostTheme(app.getHostContext());
    refreshCapabilities();

    // If no tool input arrives shortly (e.g. direct manual launch), show picker
    window.setTimeout(() => {
      if (!loadedSourceKey && !currentBytes && !currentPdf) {
        void app
          .callServerTool({ name: "get_recent_files", arguments: {} })
          .then((res) => {
            const sc = res.structuredContent as { recentFiles?: RecentEntry[] } | undefined;
            if (sc?.recentFiles) recentFiles = sc.recentFiles;
          })
          .catch(() => {})
          .finally(() => {
            if (!loadedSourceKey && !currentBytes && !currentPdf) {
              showEmptyPicker();
            }
          });
      }
    }, 600);
  } catch (err) {
    // Standalone browser preview fallback
    console.error("[word-viewer] connect error:", err);
    showEmptyPicker();
  }
}

void bootstrap();
