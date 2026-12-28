import {
  applyDocumentTheme,
  applyHostStyleVariables,
} from '@modelcontextprotocol/ext-apps';
import './styles.css';
import { RpcClient } from './rpc';
import {
  computeDraftPopoverCoords,
  renderHomeHtml,
  renderLoadingOverlayHtml,
  renderTextLayerInnerHtml,
  renderViewerHtml,
  type DrawerTab,
  type FitButtonState,
  type HomeTab,
  type LoadingDocKind,
  type ViewMode,
  type ZoomMode,
} from './templates';
import type {
  AppStateData,
  BoxComment,
  DirectoryListing,
  DocumentMeta,
  DocumentSource,
  DraftCommentState,
  FileStatInfo,
  HostFileRef,
  PageTextData,
  PageWordSpan,
  RegionExtractResult,
  RenderedPage,
  SearchResultData,
  ThumbnailItem,
} from './types';
import {
  ICONS,
  chooseDpi,
  cssEscape,
  esc,
  estimateInitialDpi,
  isSafeImageDataUri,
  isSupportedOfficeFile,
  sanitizeComment,
  sha256Base64,
} from './utils';

const MAX_PAGE_IMAGE_CACHE = 28;
const MAX_PAGE_WORDS_CACHE = 24;
const MAX_THUMB_CACHE = 80;
const MAX_PAGE_TEXT_CACHE = 40;
const SCROLL_MOUNT_RADIUS = 8;

type PreserveScrollMode = false | 'pixel' | 'ratio';

class OfficePreviewController {
  private rpc: RpcClient;
  private root: HTMLElement;

  // Host capabilities & lifecycle
  private connected = false;
  private canSendMessage = false;
  private canUpdateContext = false;
  private contextAttached = false;

  // Server & document state
  private appState: AppStateData | null = null;
  private doc: DocumentMeta | null = null;
  private dirListing: DirectoryListing | null = null;

  // Mutually-exclusive source state machine + generation guards
  private source: DocumentSource = { kind: 'none' };
  private activeHostFileUri = '';
  private failedHostFileUri = '';
  private pendingHostFile: HostFileRef | null = null;
  private oversizedFileName = '';
  private openSeq = 0;
  private searchSeq = 0;
  private isPickingFile = false;
  private isCommittingDraft = false;

  // Navigation & viewer state
  private screen: 'home' | 'viewer' = 'home';
  private homeTab: HomeTab = 'recent';
  private viewMode: ViewMode = 'single';
  private zoomMode: ZoomMode = 'fit';
  private zoomScale = 1.0;
  private currentPage = 1;

  // Drawer, search, notes, annotations
  private drawerOpen = false;
  private drawerTab: DrawerTab = 'thumbs';
  private searchOpen = false;
  private searchQuery = '';
  private searchResult: SearchResultData | null = null;
  private activeSearchHitIdx = 0;

  private notesOpen = false;
  private pageTextCache = new Map<string, PageTextData>();
  private pageTextInFlight = new Map<string, Promise<PageTextData | null>>();

  private boxSelectMode = false;
  private isBoxDragging = false;
  private dragCleanup: (() => void) | null = null;
  private comments: BoxComment[] = [];
  private draftPopover: DraftCommentState | null = null;
  private draftSeq = 0;
  private pendingExtractPromise: Promise<void> | null = null;

  // Overlays & status
  private loadingText = '';
  private syncStatusText = '';
  private errorMessage = '';
  private toastText = '';
  private toastIsError = false;
  private toastTimer: number | null = null;
  private dragCounter = 0;
  private isDragOver = false;

  // Auto-refresh watcher
  private isCheckingUpdate = false;
  private lastCheckAt = 0;
  private unchangedStreak = 0;
  private watchBoostUntil = 0;
  private watchTimer: number | null = null;
  private zoomDebounceTimer: number | null = null;

  // Bounded LRU image, thumbnail & text-selection caches
  private pageImageCache = new Map<string, RenderedPage>();
  private pageBestDpi = new Map<string, number>();
  private inFlightRenders = new Map<string, Promise<RenderedPage | null>>();
  private thumbCache = new Map<string, ThumbnailItem>();
  private thumbBatchInFlight = new Set<string>();
  private pageWordsCache = new Map<string, PageWordSpan[]>();
  private pageWordsInFlight = new Map<string, Promise<PageWordSpan[] | null>>();

  // Observers
  private scrollObserver: IntersectionObserver | null = null;
  private intersectingPages = new Set<number>();
  private thumbObserver: IntersectionObserver | null = null;
  private scrollSyncTimer: number | null = null;
  private resizeObserver: ResizeObserver | null = null;

  constructor(root: HTMLElement) {
    this.root = root;
    this.rpc = new RpcClient();
  }

  private get app() {
    return this.rpc.app;
  }

  private get isHostFileMode(): boolean {
    return this.source.kind === 'host_file';
  }

  async init(): Promise<void> {
    this.app.ontoolinput = ({ arguments: args }) => {
      const hostFile = this.extractHostFile(args?.file);
      if (hostFile) {
        if (hostFile.resourceUri === this.activeHostFileUri) {
          this.unchangedStreak = 0;
          if (this.connected && this.screen === 'viewer' && this.doc) {
            void this.checkForDocumentUpdate('reopen');
          }
          return;
        }
        if (
          !this.connected &&
          this.pendingHostFile?.resourceUri === hostFile.resourceUri
        ) {
          return;
        }
        this.failedHostFileUri = '';
        this.source = {
          kind: 'host_file',
          ref: hostFile,
          contentHash: '',
          blobSize: 0,
        };
        this.setLoading(`正在读取 ${hostFile.name}…`);
        if (this.connected) {
          void this.openHostFile(hostFile);
        } else {
          this.pendingHostFile = hostFile;
        }
        return;
      }
      const fp = typeof args?.file_path === 'string' ? args.file_path : '';
      if (fp) {
        const name = fp.split(/[/\\]/).pop() || fp;
        this.setLoading(`正在转换 ${name}…`);
      }
    };

    this.app.ontoolresult = (result) => {
      const sc = (result as { structuredContent?: Record<string, unknown> })
        ?.structuredContent;
      if (!sc) {
        this.setLoading('');
        return;
      }
      this.handleOpenToolResult(sc);
    };

    this.app.ontoolcancelled = () => {
      this.setLoading('');
      this.showToast('转换已取消');
    };

    this.app.onteardown = () => {
      this.dispose();
      return {};
    };

    this.app.onhostcontextchanged = (ctx) => {
      if (ctx.theme) {
        applyDocumentTheme(ctx.theme);
        document.documentElement.setAttribute('data-theme', ctx.theme);
      }
      if (ctx.styles?.variables) {
        applyHostStyleVariables(ctx.styles.variables);
      }
    };

    this.bindGlobalEvents();
    this.render();

    try {
      await this.app.connect();
      this.connected = true;
    } catch (e) {
      this.connected = true;
      this.loadingText = '';
      this.errorMessage = `连接 Antigravity 宿主失败：${e instanceof Error ? e.message : String(e)}`;
      this.screen = 'home';
      this.render();
      return;
    }

    const ctx = this.app.getHostContext();
    if (ctx?.theme) {
      applyDocumentTheme(ctx.theme);
      document.documentElement.setAttribute('data-theme', ctx.theme);
    }
    if (ctx?.styles?.variables) {
      applyHostStyleVariables(ctx.styles.variables);
    }

    const toolName = (ctx as { toolInfo?: { tool?: { name?: string } } })
      ?.toolInfo?.tool?.name;
    if (toolName === 'view_office_file' && this.source.kind === 'none') {
      this.source = {
        kind: 'host_file',
        ref: { name: '', resourceUri: '' },
        contentHash: '',
        blobSize: 0,
      };
      if (!this.loadingText) {
        this.loadingText = '正在加载高保真预览…';
      }
    }

    const caps = this.app.getHostCapabilities();
    this.canSendMessage = Boolean(caps?.message);
    this.canUpdateContext = Boolean(caps?.updateModelContext);

    if (this.pendingHostFile) {
      const hf = this.pendingHostFile;
      this.pendingHostFile = null;
      void this.openHostFile(hf);
    } else if (!this.isHostFileMode && !this.appState) {
      await this.refreshState();
    }
    if (this.screen === 'home' || !this.doc) {
      this.render();
    }
  }

  private dispose(): void {
    if (this.watchTimer !== null) {
      window.clearInterval(this.watchTimer);
      this.watchTimer = null;
    }
    if (this.zoomDebounceTimer !== null) {
      window.clearTimeout(this.zoomDebounceTimer);
      this.zoomDebounceTimer = null;
    }
    if (this.toastTimer !== null) {
      window.clearTimeout(this.toastTimer);
      this.toastTimer = null;
    }
    if (this.scrollSyncTimer !== null) {
      window.clearTimeout(this.scrollSyncTimer);
      this.scrollSyncTimer = null;
    }
    this.teardownObservers();
    this.resizeObserver?.disconnect();
    this.resizeObserver = null;
    this.dragCleanup?.();
  }

  private extractHostFile(raw: unknown): HostFileRef | null {
    if (!raw || typeof raw !== 'object') return null;
    const obj = raw as Record<string, unknown>;
    const resourceUri =
      typeof obj.resourceUri === 'string' ? obj.resourceUri.trim() : '';
    const explicitName = typeof obj.name === 'string' ? obj.name.trim() : '';
    if (!resourceUri) return null;
    let fallbackName = 'document';
    try {
      const cleanUri = resourceUri.split(/[?#]/)[0] ?? '';
      const seg = cleanUri.split('/').pop() || '';
      if (seg) fallbackName = decodeURIComponent(seg);
    } catch {
      fallbackName = resourceUri.split('/').pop() || 'document';
    }
    return {
      name: explicitName || fallbackName,
      resourceUri,
    };
  }

  private handleOpenToolResult(sc: Record<string, unknown>): void {
    if (sc.state && typeof sc.state === 'object') {
      this.appState = sc.state as AppStateData;
    }

    if (sc.mode === 'host_file') {
      const hf = this.extractHostFile(sc.file);
      if (!hf) {
        // Missing resourceUri -> exit pure host_file waiting state cleanly so screen never blanks
        this.setLoading('');
        this.source = { kind: 'none' };
        this.activeHostFileUri = '';
        this.errorMessage = '未获取到可预览的文件信息，请从下方重新选择本地文档。';
        this.screen = 'home';
        void this.refreshState().then(() => {
          if (this.screen === 'home') this.render();
        });
        this.render();
        return;
      }

      // P1-09 Fix: NEVER wipe contentHash or double-open when ontoolinput already started/finished this URI!
      if (
        hf.resourceUri === this.activeHostFileUri ||
        hf.resourceUri === this.failedHostFileUri
      ) {
        return;
      }

      this.source = {
        kind: 'host_file',
        ref: hf,
        contentHash: '',
        blobSize: 0,
      };
      if (this.connected) {
        void this.openHostFile(hf);
      } else {
        this.pendingHostFile = hf;
      }
      return;
    }

    this.setLoading('');

    if (sc.ok === false && sc.error) {
      this.errorMessage = String(sc.error);
      this.source = { kind: 'none' };
      this.activeHostFileUri = '';
      this.screen = 'home';
      this.render();
      return;
    }

    if (sc.mode === 'document' && sc.document) {
      this.openSeq++;
      this.errorMessage = '';
      this.oversizedFileName = '';
      const docMeta = sc.document as DocumentMeta;
      const fileStat = (sc.file_stat as FileStatInfo | undefined) || null;
      this.activeHostFileUri = '';
      this.failedHostFileUri = '';
      this.source = {
        kind: 'disk',
        path: docMeta.file_path,
        stat: fileStat && fileStat.exists !== false ? fileStat : null,
      };
      this.unchangedStreak = 0;
      const initialPage =
        typeof sc.initial_page === 'number' ? sc.initial_page : 1;
      const explicitPage = Boolean(sc.explicit_page);
      const query = typeof sc.search_query === 'string' ? sc.search_query : '';
      this.loadDocumentIntoViewer(docMeta, initialPage, query, !explicitPage);
    } else if (!this.isHostFileMode) {
      this.screen = 'home';
      this.render();
    }
  }

  // ---------- Document Open Flows ----------
  private async openHostFile(
    hostFile: HostFileRef,
    opts: { engineMode?: string; forceReconvert?: boolean; page?: number } = {},
  ): Promise<void> {
    const isReconvert = Boolean(opts.forceReconvert);
    if (
      !isReconvert &&
      !opts.engineMode &&
      this.activeHostFileUri === hostFile.resourceUri
    ) {
      return;
    }
    const seq = ++this.openSeq;
    const prevDoc = this.doc;
    const prevSource = this.source;
    this.activeHostFileUri = hostFile.resourceUri;
    this.failedHostFileUri = '';
    this.oversizedFileName = '';
    this.errorMessage = '';
    this.setLoading(
      isReconvert
        ? `正在重新渲染 ${hostFile.name}…`
        : `正在读取 ${hostFile.name}…`,
    );

    try {
      const b64 = await this.rpc.readHostResourceBase64(hostFile.resourceUri);
      if (seq !== this.openSeq) return;
      if (!b64) {
        throw new Error('未能从 Antigravity 读取到文件内容');
      }

      // Pass empty string when unspecified so backend respects saved preferred_engine!
      const engineMode = opts.engineMode ?? '';
      const targetPage = opts.page || 1;
      const targetDpi = this.doc
        ? this.computePageBox(targetPage).dpi
        : estimateInitialDpi(hostFile.name);

      await this.transferBlobAndOpen(hostFile.name, b64, {
        engineMode,
        forceReconvert: isReconvert,
        page: targetPage,
        dpi: targetDpi,
        silentHotReload: false,
        hostFileRef: hostFile,
        openSeq: seq,
      });
    } catch (e) {
      if (seq !== this.openSeq) return;
      this.setLoading('');
      const rawMsg = e instanceof Error ? e.message : String(e);

      // On manual reconvert failure, keep existing working view intact instead of kicking user to Home!
      if (isReconvert && prevDoc) {
        this.source = prevSource;
        this.showToast(`重新渲染失败：${rawMsg}`, true);
        return;
      }

      this.activeHostFileUri = '';
      this.failedHostFileUri = hostFile.resourceUri;
      this.source = { kind: 'none' };
      if (/10\s*mib|too large|size limit|exceeds/i.test(rawMsg)) {
        this.oversizedFileName = hostFile.name;
        this.errorMessage = `「${hostFile.name}」超过 Antigravity 文件接口 10 MB 直读上限，可点击下方按钮直接从磁盘打开（不限大小）。`;
      } else {
        this.errorMessage = `读取文件失败：${rawMsg}`;
      }
      this.screen = 'home';
      void this.refreshState().then(() => {
        if (this.screen === 'home') this.render();
      });
      this.render();
    }
  }

  private async transferBlobAndOpen(
    filename: string,
    b64: string,
    opts: {
      engineMode: string;
      forceReconvert: boolean;
      page: number;
      dpi?: number;
      silentHotReload?: boolean;
      hostFileRef?: HostFileRef;
      openSeq?: number;
      precomputedHash?: string;
    },
  ): Promise<boolean> {
    const contentHash = opts.precomputedHash || (await sha256Base64(b64));
    if (opts.openSeq !== undefined && opts.openSeq !== this.openSeq) return false;
    const targetDpi = opts.dpi || estimateInitialDpi(filename);
    const silent = Boolean(opts.silentHotReload);

    // 1. Instant SHA-256 content-hash cache hit (zero data transfer!)
    if (!opts.forceReconvert) {
      const cacheRes = await this.rpc.callTool<{
        hit?: boolean;
        document?: DocumentMeta;
        first_page?: RenderedPage;
      }>(
        'app_open_cached_blob',
        {
          filename,
          content_hash: contentHash,
          engine_mode: opts.engineMode,
          initial_page: opts.page,
          dpi: targetDpi,
        },
        { priority: 'high' },
      );
      if (opts.openSeq !== undefined && opts.openSeq !== this.openSeq) return false;
      if (cacheRes.ok && cacheRes.hit && cacheRes.document) {
        if (silent) {
          if (this.draftPopover || this.isBoxDragging) return false;
          this.updateSourceForBlob(filename, contentHash, b64.length, opts.hostFileRef);
          this.applyHotReload(cacheRes.document, cacheRes.first_page);
        } else {
          this.updateSourceForBlob(filename, contentHash, b64.length, opts.hostFileRef);
          this.seedPageImage(cacheRes.document.doc_key, cacheRes.first_page);
          this.setLoading('');
          this.loadDocumentIntoViewer(cacheRes.document, opts.page);
        }
        return true;
      }
    }

    // 2. Transfer blob (direct <= 2.6M chars / ~2 MB binary, chunked otherwise)
    let openRes: {
      ok?: boolean;
      error?: string;
      document?: DocumentMeta;
      first_page?: RenderedPage;
      state?: AppStateData;
    };

    const DIRECT_LIMIT = 2_600_000;
    const CHUNK_SIZE = 2_000_000;
    if (b64.length <= DIRECT_LIMIT) {
      if (!silent) this.setLoading(`正在渲染 ${filename}…`);
      openRes = await this.rpc.callTool<{
        document: DocumentMeta;
        first_page?: RenderedPage;
        state: AppStateData;
      }>(
        'app_open_uploaded_file',
        {
          filename,
          content_base64: b64,
          engine_mode: opts.engineMode,
          content_hash: contentHash,
          force_reconvert: opts.forceReconvert,
          initial_page: opts.page,
          dpi: targetDpi,
        },
        { priority: 'high' },
      );
    } else {
      const uploadId = `u_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`;
      const totalChunks = Math.ceil(b64.length / CHUNK_SIZE);
      for (let i = 0; i < totalChunks; i++) {
        if (opts.openSeq !== undefined && opts.openSeq !== this.openSeq) return false;
        const pct = Math.round(((i + 1) / totalChunks) * 100);
        if (!silent) this.setLoading(`正在读取 ${filename} (${pct}%)…`);
        const slice = b64.slice(i * CHUNK_SIZE, (i + 1) * CHUNK_SIZE);
        const ck = await this.rpc.callTool(
          'app_upload_chunk',
          {
            upload_id: uploadId,
            chunk_index: i,
            chunk_base64: slice,
          },
          { priority: 'high' },
        );
        if (!ck.ok) {
          throw new Error(ck.error || '文件分片传输失败');
        }
      }
      if (!silent) this.setLoading(`正在渲染 ${filename}…`);
      openRes = await this.rpc.callTool<{
        document: DocumentMeta;
        first_page?: RenderedPage;
        state: AppStateData;
      }>(
        'app_upload_commit',
        {
          upload_id: uploadId,
          filename,
          engine_mode: opts.engineMode,
          content_hash: contentHash,
          force_reconvert: opts.forceReconvert,
          initial_page: opts.page,
          dpi: targetDpi,
        },
        { priority: 'high' },
      );
    }

    if (opts.openSeq !== undefined && opts.openSeq !== this.openSeq) return false;
    if (!silent) this.setLoading('');
    if (openRes.state) this.appState = openRes.state;
    if (!openRes.ok || !openRes.document) {
      if (!silent) {
        const msg = openRes.error || '渲染失败';
        if (opts.forceReconvert && this.doc) {
          // Keep existing document intact on failed manual reconvert!
          this.showToast(msg, true);
          return false;
        }
        this.errorMessage = msg;
        if (opts.hostFileRef) {
          this.failedHostFileUri = opts.hostFileRef.resourceUri;
        }
        this.source = { kind: 'none' };
        this.activeHostFileUri = '';
        this.showToast(msg, true);
        this.screen = 'home';
        if (!openRes.state) {
          void this.refreshState().then(() => {
            if (this.screen === 'home') this.render();
          });
        }
        this.render();
      }
      return false;
    }

    if (silent) {
      if (this.draftPopover || this.isBoxDragging) return false;
      this.updateSourceForBlob(filename, contentHash, b64.length, opts.hostFileRef);
      this.applyHotReload(openRes.document, openRes.first_page);
    } else {
      // Clear old caches ONLY after new render succeeded!
      if (opts.forceReconvert && this.doc) {
        this.clearCachesForDoc(this.doc.doc_key);
      }
      this.updateSourceForBlob(filename, contentHash, b64.length, opts.hostFileRef);
      this.seedPageImage(openRes.document.doc_key, openRes.first_page);
      this.loadDocumentIntoViewer(openRes.document, opts.page);
    }
    return true;
  }

  private updateSourceForBlob(
    filename: string,
    contentHash: string,
    blobSize: number,
    hostFileRef?: HostFileRef,
  ): void {
    this.unchangedStreak = 0;
    if (hostFileRef) {
      this.source = {
        kind: 'host_file',
        ref: hostFileRef,
        contentHash,
        blobSize,
      };
    } else {
      this.activeHostFileUri = '';
      this.source = {
        kind: 'upload',
        name: filename,
        contentHash,
      };
    }
  }

  private async openFilePath(
    filePath: string,
    opts: { engineMode?: string; forceReconvert?: boolean; page?: number } = {},
  ): Promise<void> {
    const trimmed = filePath.trim();
    if (!trimmed) return;
    const seq = ++this.openSeq;
    const isReconvert = Boolean(opts.forceReconvert);
    const engineMode = opts.engineMode ?? '';
    const fileName = trimmed.split(/[/\\]/).pop() || trimmed;
    const targetPage = opts.page || 1;
    const targetDpi =
      isReconvert && this.doc
        ? this.computePageBox(targetPage).dpi
        : estimateInitialDpi(fileName);

    this.setLoading(
      isReconvert ? `正在重新渲染 ${fileName}…` : `正在转换 ${fileName}…`,
    );
    if (!isReconvert) this.errorMessage = '';

    try {
      const res = await this.rpc.callTool<{
        document: DocumentMeta;
        first_page?: RenderedPage;
        file_stat?: FileStatInfo;
        state: AppStateData;
      }>(
        'app_open_file',
        {
          file_path: trimmed,
          engine_mode: engineMode,
          force_reconvert: isReconvert,
          initial_page: targetPage,
          dpi: targetDpi,
        },
        { priority: 'high' },
      );
      if (seq !== this.openSeq) return;
      this.setLoading('');
      if (res.state) this.appState = res.state;
      if (!res.ok || !res.document) {
        const msg = res.error || '打开文档失败';
        this.showToast(msg, true);
        if (!isReconvert) {
          this.errorMessage = msg;
          this.render();
        }
        return;
      }

      if (isReconvert && this.doc) {
        this.clearCachesForDoc(this.doc.doc_key);
      }
      this.activeHostFileUri = '';
      this.failedHostFileUri = '';
      this.unchangedStreak = 0;
      this.source = {
        kind: 'disk',
        path: res.document.file_path,
        stat: res.file_stat && res.file_stat.exists !== false ? res.file_stat : null,
      };
      this.seedPageImage(res.document.doc_key, res.first_page);
      this.loadDocumentIntoViewer(res.document, targetPage);
    } catch (e) {
      if (seq !== this.openSeq) return;
      this.setLoading('');
      const msg = e instanceof Error ? e.message : String(e);
      this.showToast(msg, true);
      if (!isReconvert) {
        this.errorMessage = msg;
        this.render();
      }
    }
  }

  private async pickLocalFile(): Promise<void> {
    if (this.isPickingFile) {
      this.showToast('文件选择窗口已打开，请在系统窗口中选择');
      return;
    }
    this.isPickingFile = true;
    this.setLoading('请在系统窗口中选择 PPT / Word 文档…');
    try {
      const res = await this.rpc.callTool<{
        cancelled: boolean;
        file_path: string;
        timeout?: boolean;
      }>('app_pick_local_file', {}, { priority: 'high' });
      this.setLoading('');
      if (res.ok && !res.cancelled && res.file_path) {
        await this.openFilePath(res.file_path);
      } else if (res.timeout) {
        this.showToast('文件选择已超时，请重新点击打开');
      }
    } catch (e) {
      this.setLoading('');
      this.showToast(e instanceof Error ? e.message : '打开文件窗口失败', true);
    } finally {
      this.isPickingFile = false;
    }
  }

  private async openUploadedFile(file: File): Promise<void> {
    if (!isSupportedOfficeFile(file.name)) {
      this.showToast('仅支持 PPT / Word 文档（.pdf 由 Antigravity 原生预览处理）', true);
      return;
    }
    const maxBytes = 40 * 1024 * 1024;
    if (file.size > maxBytes) {
      this.showToast('拖入文件超过 40MB，请点击「选择本地文件」直接读取磁盘路径', true);
      return;
    }
    const seq = ++this.openSeq;
    this.setLoading(`正在读取 ${file.name}…`);
    try {
      const b64 = await new Promise<string>((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => {
          const dataUrl = String(reader.result || '');
          const comma = dataUrl.indexOf(',');
          resolve(comma >= 0 ? dataUrl.slice(comma + 1) : dataUrl);
        };
        reader.onerror = () => reject(new Error('文件读取失败'));
        reader.readAsDataURL(file);
      });
      if (seq !== this.openSeq) return;

      await this.transferBlobAndOpen(file.name, b64, {
        engineMode: '',
        forceReconvert: false,
        page: 1,
        dpi: estimateInitialDpi(file.name),
        silentHotReload: false,
        openSeq: seq,
      });
    } catch (e) {
      if (seq !== this.openSeq) return;
      this.setLoading('');
      this.showToast(e instanceof Error ? e.message : '上传预览失败', true);
    }
  }

  private async browseDirectory(dirPath = ''): Promise<void> {
    try {
      const res = await this.rpc.callTool<DirectoryListing>(
        'app_list_directory',
        { dir_path: dirPath },
        { priority: 'high' },
      );
      if (res.ok) {
        this.dirListing = res;
        if (this.screen === 'home') this.render();
      } else if (res.error) {
        this.showToast(res.error, true);
      }
    } catch (e) {
      this.showToast(e instanceof Error ? e.message : '读取目录失败', true);
    }
  }

  private async refreshState(): Promise<void> {
    try {
      const res = await this.rpc.callTool<{ state: AppStateData }>('app_get_state');
      if (res.ok && res.state) {
        this.appState = res.state;
      }
    } catch {
      // ignore initial failure
    }
  }

  // ---------- Viewer State & Hot Reload ----------
  private clearCachesForDoc(docKey: string): void {
    const prefix = docKey + ':';
    for (const k of this.pageImageCache.keys()) {
      if (k.startsWith(prefix)) this.pageImageCache.delete(k);
    }
    for (const k of this.pageBestDpi.keys()) {
      if (k.startsWith(prefix)) this.pageBestDpi.delete(k);
    }
    for (const k of this.thumbCache.keys()) {
      if (k.startsWith(prefix)) this.thumbCache.delete(k);
    }
    for (const k of this.pageTextCache.keys()) {
      if (k.startsWith(prefix)) this.pageTextCache.delete(k);
    }
    for (const k of this.pageWordsCache.keys()) {
      if (k.startsWith(prefix)) this.pageWordsCache.delete(k);
    }
  }

  private loadDocumentIntoViewer(
    docMeta: DocumentMeta,
    initialPage = 1,
    initialSearch = '',
    jumpToFirstSearchHit = true,
  ): void {
    const prevCommentKey = this.doc?.comment_key || '';
    const isSameDoc = this.doc?.doc_key === docMeta.doc_key;
    const isSameLogicalDoc =
      prevCommentKey !== '' && prevCommentKey === docMeta.comment_key;
    this.doc = docMeta;
    this.screen = 'viewer';
    this.errorMessage = '';

    if (!isSameDoc) {
      this.intersectingPages.clear();
      if (!isSameLogicalDoc) {
        this.viewMode = docMeta.file_type === 'ppt' ? 'single' : 'scroll';
        this.zoomMode = docMeta.file_type === 'ppt' ? 'fit' : 'fit-width';
        this.zoomScale = 1.0;
        this.searchResult = null;
        this.searchQuery = '';
        this.searchOpen = false;
        this.notesOpen = false;
        this.drawerTab =
          docMeta.file_type === 'word' && docMeta.outline.length > 0
            ? 'outline'
            : 'thumbs';
        this.drawerOpen = window.innerWidth >= 760;
        this.boxSelectMode = false;
        this.comments = [];
        this.draftPopover = null;
        void this.clearModelContextIfAttached();
      } else if (!docMeta.pages.some((pg) => pg.has_notes)) {
        this.notesOpen = false;
      }
      this.trimForeignCaches(docMeta.doc_key);
      void this.loadSavedComments(docMeta.comment_key || docMeta.doc_key);
    }

    this.currentPage = Math.max(1, Math.min(initialPage, docMeta.page_count));
    this.startAutoWatch();
    const deferScrollObserver =
      this.viewMode === 'scroll' && this.currentPage > 1;
    this.render({
      preserveScroll: false,
      skipScrollObserver: deferScrollObserver,
    });

    if (this.viewMode === 'single') {
      void this.ensurePageRendered(this.currentPage, 'high');
      void this.ensurePageWordsLoaded(this.currentPage);
      this.prefetchAdjacent(this.currentPage);
    } else if (deferScrollObserver) {
      this.scrollToPage(this.currentPage, 'auto');
      this.setupScrollObserver();
      void this.ensurePageRendered(this.currentPage, 'high');
      void this.ensurePageWordsLoaded(this.currentPage);
    }
    this.scheduleStageGeometryCorrection();

    if (initialSearch) {
      this.searchOpen = true;
      this.searchQuery = initialSearch;
      this.render({ preserveScroll: 'pixel' });
      void this.runSearch(initialSearch, jumpToFirstSearchHit);
    }
  }

  private applyHotReload(
    newDoc: DocumentMeta,
    renderedCurrentPage?: RenderedPage | null,
  ): void {
    const oldDocKey = this.doc?.doc_key || '';
    const oldCommentKey = this.doc?.comment_key || oldDocKey;
    const hadComments = this.comments.length > 0;

    if (oldDocKey && oldDocKey !== newDoc.doc_key) {
      this.clearCachesForDoc(oldDocKey);
    }

    this.doc = newDoc;
    this.intersectingPages.clear();
    this.currentPage = Math.max(1, Math.min(this.currentPage, newDoc.page_count));
    if (!newDoc.pages.some((pg) => pg.has_notes)) {
      this.notesOpen = false;
    }
    this.searchResult = null;
    this.draftPopover = null;
    this.setSyncStatus('');

    // Auto-clear resolved comments from previous version & clear left composer context pill
    this.comments = [];
    if (this.drawerTab === 'comments') {
      this.drawerTab = 'thumbs';
    }
    void this.clearModelContextIfAttached();

    const newCommentKey = this.activeCommentKey;
    if (oldCommentKey && oldCommentKey !== newCommentKey) {
      void this.rpc
        .callTool('app_save_comments', { comment_key: oldCommentKey, comments: [] })
        .catch(() => {});
    }
    void this.persistComments();

    this.seedPageImage(newDoc.doc_key, renderedCurrentPage);
    this.render({ preserveScroll: 'pixel' });

    if (this.viewMode === 'single') {
      void this.ensurePageRendered(this.currentPage, 'high');
      void this.ensurePageWordsLoaded(this.currentPage);
      this.prefetchAdjacent(this.currentPage);
    }

    this.showToast(hadComments ? '文档已自动更新，旧批注已清除' : '文档已自动更新');
  }

  private trimForeignCaches(keepDocKey: string): void {
    const prefix = keepDocKey + ':';
    for (const k of this.pageImageCache.keys()) {
      if (!k.startsWith(prefix)) this.pageImageCache.delete(k);
    }
    for (const k of this.pageBestDpi.keys()) {
      if (!k.startsWith(prefix)) this.pageBestDpi.delete(k);
    }
    for (const k of this.thumbCache.keys()) {
      if (!k.startsWith(prefix)) this.thumbCache.delete(k);
    }
    for (const k of this.pageWordsCache.keys()) {
      if (!k.startsWith(prefix)) this.pageWordsCache.delete(k);
    }
    for (const k of this.pageTextCache.keys()) {
      if (!k.startsWith(prefix)) this.pageTextCache.delete(k);
    }
  }

  // ---------- Adaptive Auto-Refresh Watcher ----------
  private boostWatchWindow(durationMs = 180_000): void {
    this.unchangedStreak = 0;
    this.watchBoostUntil = Math.max(this.watchBoostUntil, Date.now() + durationMs);
  }

  private startAutoWatch(): void {
    if (this.watchTimer !== null) return;
    this.watchTimer = window.setInterval(() => {
      if (this.screen !== 'viewer' || !this.doc) return;
      if (document.visibilityState !== 'visible') return;
      const now = Date.now();
      const boosted = now < this.watchBoostUntil;

      let intervalMs: number;
      if (this.source.kind === 'disk') {
        intervalMs = boosted
          ? 2500
          : Math.min(15000, 4000 * Math.pow(1.5, Math.min(this.unchangedStreak, 4)));
      } else if (this.source.kind === 'host_file') {
        if (boosted) {
          intervalMs = this.source.blobSize > 4_000_000 ? 4500 : 3000;
        } else {
          intervalMs = Math.min(30000, 6000 * Math.pow(2, Math.min(this.unchangedStreak, 3)));
        }
      } else {
        return;
      }

      if (now - this.lastCheckAt >= intervalMs) {
        void this.checkForDocumentUpdate('poll');
      }
    }, 1000);
  }

  private async checkForDocumentUpdate(reason: string): Promise<void> {
    if (
      this.screen !== 'viewer' ||
      !this.doc ||
      !this.connected ||
      this.isCheckingUpdate ||
      this.loadingText ||
      this.draftPopover ||
      this.isBoxDragging
    ) {
      return;
    }
    const now = Date.now();
    const minCooldown = reason === 'reopen' ? 400 : 1800;
    if (reason !== 'poll' && now - this.lastCheckAt < minCooldown) {
      return;
    }
    this.lastCheckAt = now;
    this.isCheckingUpdate = true;
    const snapSeq = this.openSeq;

    try {
      // Path A: Host file viewer (antigravity-file://)
      if (
        this.source.kind === 'host_file' &&
        this.source.ref.resourceUri &&
        this.source.contentHash
      ) {
        const ref = this.source.ref;
        const knownHash = this.source.contentHash;
        const b64 = await this.rpc.readHostResourceBase64(ref.resourceUri);
        if (
          !b64 ||
          snapSeq !== this.openSeq ||
          this.source.kind !== 'host_file' ||
          this.source.ref.resourceUri !== ref.resourceUri ||
          this.draftPopover ||
          this.isBoxDragging
        ) {
          return;
        }
        const newHash = await sha256Base64(b64);
        if (
          snapSeq !== this.openSeq ||
          this.source.kind !== 'host_file' ||
          this.source.ref.resourceUri !== ref.resourceUri ||
          this.draftPopover ||
          this.isBoxDragging
        ) {
          return;
        }
        if (newHash && newHash !== knownHash) {
          this.unchangedStreak = 0;
          this.setSyncStatus('检测到文档更新，正在刷新…');
          try {
            const targetDpi = this.computePageBox(this.currentPage).dpi;
            await this.transferBlobAndOpen(ref.name, b64, {
              engineMode: this.doc?.engine_requested || '',
              forceReconvert: false,
              page: this.currentPage,
              dpi: targetDpi,
              silentHotReload: true,
              hostFileRef: ref,
              openSeq: snapSeq,
              precomputedHash: newHash,
            });
          } finally {
            this.setSyncStatus('');
          }
        } else {
          this.unchangedStreak = Math.min(this.unchangedStreak + 1, 10);
        }
        return;
      }

      // Path B: Direct disk file with true 320ms write-stability comparison
      if (this.source.kind === 'disk' && this.source.path) {
        const diskPath = this.source.path;
        const st = await this.rpc.callTool<FileStatInfo>('app_stat_file', {
          file_path: diskPath,
        });
        if (
          !st.ok ||
          !st.exists ||
          typeof st.mtime_ns !== 'number' ||
          snapSeq !== this.openSeq ||
          this.source.kind !== 'disk' ||
          this.source.path !== diskPath
        ) {
          return;
        }

        if (!this.source.stat) {
          this.source.stat = { mtime_ns: st.mtime_ns, file_size: st.file_size };
          return;
        }

        if (
          st.mtime_ns !== this.source.stat.mtime_ns ||
          st.file_size !== this.source.stat.file_size
        ) {
          await new Promise((r) => window.setTimeout(r, 320));
          const stConfirm = await this.rpc.callTool<FileStatInfo>('app_stat_file', {
            file_path: diskPath,
          });
          if (
            !stConfirm.ok ||
            !stConfirm.exists ||
            snapSeq !== this.openSeq ||
            this.source.kind !== 'disk' ||
            this.source.path !== diskPath ||
            this.draftPopover ||
            this.isBoxDragging
          ) {
            return;
          }
          // If writer is still modifying the file, wait for next tick instead of reading half-flushed file
          if (
            stConfirm.mtime_ns !== st.mtime_ns ||
            stConfirm.file_size !== st.file_size
          ) {
            return;
          }

          this.unchangedStreak = 0;
          this.setSyncStatus('检测到文档更新，正在刷新…');
          try {
            const targetDpi = this.computePageBox(this.currentPage).dpi;
            const res = await this.rpc.callTool<{
              document?: DocumentMeta;
              first_page?: RenderedPage;
              file_stat?: FileStatInfo;
            }>('app_open_file', {
              file_path: diskPath,
              engine_mode: this.doc?.engine_requested || '',
              force_reconvert: false,
              initial_page: this.currentPage,
              dpi: targetDpi,
            });
            if (
              res.ok &&
              res.document &&
              snapSeq === this.openSeq &&
              this.source.kind === 'disk' &&
              this.source.path === diskPath &&
              !this.draftPopover &&
              !this.isBoxDragging
            ) {
              this.source.stat = res.file_stat || {
                mtime_ns: stConfirm.mtime_ns,
                file_size: stConfirm.file_size,
              };
              this.applyHotReload(res.document, res.first_page);
            }
          } finally {
            this.setSyncStatus('');
          }
        } else {
          this.unchangedStreak = Math.min(this.unchangedStreak + 1, 10);
        }
      }
    } catch {
      this.setSyncStatus('');
    } finally {
      this.isCheckingUpdate = false;
    }
  }

  // ---------- Deterministic Stage Geometry & Fit Logic (Zero 1-Frame Lag!) ----------
  private hasAnySpeakerNotes(): boolean {
    return Boolean(
      this.doc &&
        this.doc.file_type === 'ppt' &&
        this.doc.pages.some((pg) => pg.has_notes),
    );
  }

  private getStageContentWidth(): number {
    const rootW = this.root.clientWidth || window.innerWidth;
    const dockedDrawerW = this.drawerOpen && rootW >= 720 ? 224 : 0;
    // Reserve 36px horizontal stage padding + 7px vertical scrollbar (+1px safety) = 44px
    return Math.max(240, rootW - dockedDrawerW - 44);
  }

  private getStageContentHeight(): number {
    const rootW = this.root.clientWidth || window.innerWidth;
    const rootH = this.root.clientHeight || window.innerHeight;
    const toolbarEl = this.root.querySelector<HTMLElement>('.viewer-toolbar');
    const toolbarFallback = rootW <= 340 ? 126 : rootW <= 620 ? 88 : 54;
    const toolbarH =
      toolbarEl && toolbarEl.offsetHeight > 0
        ? toolbarEl.offsetHeight
        : toolbarFallback;
    let searchH = 0;
    if (this.searchOpen) {
      const searchEl = this.root.querySelector<HTMLElement>('.search-bar-wrap');
      searchH = searchEl && searchEl.offsetHeight > 0 ? searchEl.offsetHeight : 50;
    }
    let notesH = 0;
    if (this.notesOpen && this.hasAnySpeakerNotes()) {
      const notesEl = this.root.querySelector<HTMLElement>('.notes-sheet-wrap');
      notesH = notesEl && notesEl.offsetHeight > 0 ? notesEl.offsetHeight : 204;
    }
    // Matches .stage-single vertical padding: 16px top + 20px bottom = 36px
    return Math.max(120, rootH - toolbarH - searchH - notesH - 36);
  }

  private getStageTopPx(): number {
    const wrap = this.root.querySelector<HTMLElement>('#stage-wrapper');
    if (wrap) return Math.round(wrap.getBoundingClientRect().top);
    const rootW = this.root.clientWidth || window.innerWidth;
    const toolbarFallback = rootW <= 340 ? 126 : rootW <= 620 ? 88 : 54;
    return toolbarFallback + (this.searchOpen ? 50 : 0);
  }

  private scheduleStageGeometryCorrection(): void {
    requestAnimationFrame(() => {
      if (this.screen !== 'viewer' || !this.doc || this.isBoxDragging) return;
      const card = this.root.querySelector<HTMLElement>(
        `.page-card[data-page="${this.currentPage}"]`,
      );
      if (!card) return;
      const newBox = this.computePageBox(this.currentPage);
      const renderedW = parseInt(card.style.width, 10) || 0;
      const renderedH = parseInt(card.style.height, 10) || 0;
      if (
        Math.abs(renderedW - newBox.width) >= 2 ||
        Math.abs(renderedH - newBox.height) >= 2
      ) {
        this.render({ preserveScroll: 'ratio' });
        if (this.viewMode === 'single') {
          void this.ensurePageRendered(this.currentPage, 'high');
        }
      }
    });
  }

  private getPageFitMetrics(pageNum: number): {
    ptsW: number;
    ptsH: number;
    aspect: number;
    base96W: number;
    availW: number;
    availH: number;
    fitPageW: number;
    fitWidthW: number;
    fitHeightW: number;
  } {
    const meta = this.doc?.pages[pageNum - 1];
    const ptsW = meta?.width || 595;
    const ptsH = meta?.height || 842;
    const aspect = ptsW / Math.max(ptsH, 1);
    const base96W = ptsW * (96 / 72);
    const availW = this.getStageContentWidth();
    const availH = this.getStageContentHeight();
    const fitPageW = Math.min(availW, availH * aspect);
    const fitWidthW = availW;
    const fitHeightW = availH * aspect;
    return {
      ptsW,
      ptsH,
      aspect,
      base96W,
      availW,
      availH,
      fitPageW,
      fitWidthW,
      fitHeightW,
    };
  }

  private getAlternateFitMode(pageNum: number): 'fit-width' | 'fit-height' | 'actual' {
    const m = this.getPageFitMetrics(pageNum);
    if (Math.abs(m.fitWidthW - m.fitPageW) >= 16) return 'fit-width';
    if (Math.abs(m.fitHeightW - m.fitPageW) >= 16) return 'fit-height';
    return 'actual';
  }

  private isEffectivelyFitPage(pageNum: number): boolean {
    if (this.zoomMode === 'fit') return true;
    if (this.zoomMode === 'custom') return false;
    const m = this.getPageFitMetrics(pageNum);
    const curW = this.computePageBox(pageNum).width;
    return Math.abs(curW - Math.max(180, Math.round(m.fitPageW))) < 16;
  }

  private getFitButtonState(): FitButtonState {
    if (!this.doc) {
      return { title: '适合页面 (0)', icon: 'fitPage', active: false };
    }
    const alt = this.getAlternateFitMode(this.currentPage);
    if (this.isEffectivelyFitPage(this.currentPage)) {
      if (alt === 'fit-width') {
        return {
          title: '适合宽度（当前：适合页面）',
          icon: 'fitWidth',
          active: false,
        };
      }
      if (alt === 'fit-height') {
        return {
          title: '适合高度（当前：适合页面）',
          icon: 'fitHeight',
          active: false,
        };
      }
      const pct = this.getCurrentZoomPercent();
      const targetPct = Math.abs(pct - 100) >= 12 ? 100 : 150;
      return {
        title: `缩放至 ${targetPct}%（当前：适合页面）`,
        icon: 'fitPage',
        active: false,
      };
    }

    const modeLabel =
      this.zoomMode === 'fit-width'
        ? '适合宽度'
        : this.zoomMode === 'fit-height'
          ? '适合高度'
          : `${this.getCurrentZoomPercent()}%`;
    return {
      title: `适合页面（当前：${modeLabel}）`,
      icon: 'fitPage',
      active: this.zoomMode === 'fit-width' || this.zoomMode === 'fit-height',
    };
  }

  private computePageBox(pageNum: number): {
    width: number;
    height: number;
    dpi: number;
    pct: number;
  } {
    const m = this.getPageFitMetrics(pageNum);

    let width: number;
    if (this.zoomMode === 'fit') {
      width = Math.floor(m.fitPageW);
    } else if (this.zoomMode === 'fit-width') {
      width = Math.floor(m.fitWidthW);
    } else if (this.zoomMode === 'fit-height') {
      width = Math.floor(m.fitHeightW);
    } else {
      width = Math.round(m.base96W * this.zoomScale);
    }

    width = Math.max(180, width);
    let height = Math.max(110, Math.round(width / m.aspect));
    if (
      (this.zoomMode === 'fit' || this.zoomMode === 'fit-height') &&
      height > Math.floor(m.availH)
    ) {
      height = Math.max(110, Math.floor(m.availH));
      width = Math.max(180, Math.floor(height * m.aspect));
    }
    const pct = Math.max(10, Math.round((width / Math.max(m.base96W, 1)) * 100));
    const dpi = chooseDpi(width, m.ptsW);
    return { width, height, dpi, pct };
  }

  private getCurrentZoomPercent(): number {
    if (!this.doc) return 100;
    return this.computePageBox(this.currentPage).pct;
  }

  private shouldMountPage(pageNum: number): boolean {
    if (this.viewMode === 'single') return pageNum === this.currentPage;
    return (
      this.intersectingPages.has(pageNum) ||
      Math.abs(pageNum - this.currentPage) <= SCROLL_MOUNT_RADIUS
    );
  }

  // ---------- LRU Caches & Rendering ----------
  private seedPageImage(docKey: string, rendered?: RenderedPage | null): void {
    if (!rendered || !rendered.data_uri) return;
    const dpi = rendered.dpi || 180;
    const cacheKey = `${docKey}:${rendered.page}:${dpi}`;
    this.pageImageCache.delete(cacheKey);
    this.pageImageCache.set(cacheKey, rendered);
    this.evictLruPageImages();

    const bestKey = `${docKey}:${rendered.page}`;
    const prevBest = this.pageBestDpi.get(bestKey) || 0;
    if (dpi >= prevBest) {
      this.pageBestDpi.set(bestKey, dpi);
    }
  }

  private evictLruPageImages(): void {
    const activeDocKey = this.doc?.doc_key || '';
    const effectiveCap = Math.min(
      80,
      Math.max(MAX_PAGE_IMAGE_CACHE, this.intersectingPages.size + 10),
    );
    while (this.pageImageCache.size > effectiveCap) {
      let victimKey: string | undefined;
      for (const k of this.pageImageCache.keys()) {
        const parts = k.split(':');
        const isIntersectingActive =
          parts.length === 3 &&
          parts[0] === activeDocKey &&
          this.intersectingPages.has(Number(parts[1]));
        if (!isIntersectingActive) {
          victimKey = k;
          break;
        }
      }
      if (!victimKey) {
        if (this.pageImageCache.size <= 80) break;
        victimKey = this.pageImageCache.keys().next().value;
      }
      if (!victimKey) break;
      this.pageImageCache.delete(victimKey);
      const parts = victimKey.split(':');
      if (parts.length === 3) {
        const bestKey = `${parts[0]}:${parts[1]}`;
        const evictedDpi = Number(parts[2]);
        if (this.pageBestDpi.get(bestKey) === evictedDpi) {
          this.pageBestDpi.delete(bestKey);
        }
      }
    }
  }

  private getBestCachedImage(
    docKey: string,
    page: number,
    minDpi = 0,
  ): RenderedPage | null {
    const bestKey = `${docKey}:${page}`;
    const bestDpi = this.pageBestDpi.get(bestKey);
    if (bestDpi && bestDpi >= minDpi) {
      const key = `${docKey}:${page}:${bestDpi}`;
      const hit = this.pageImageCache.get(key);
      if (hit) {
        this.pageImageCache.delete(key);
        this.pageImageCache.set(key, hit);
        return hit;
      }
      this.pageBestDpi.delete(bestKey);
    }
    for (const d of [360, 300, 240, 180, 140]) {
      if (d < minDpi) break;
      const key = `${docKey}:${page}:${d}`;
      const hit = this.pageImageCache.get(key);
      if (hit) {
        this.pageImageCache.delete(key);
        this.pageImageCache.set(key, hit);
        this.pageBestDpi.set(bestKey, d);
        return hit;
      }
    }
    return null;
  }

  private async ensurePageRendered(
    page: number,
    priority: 'high' | 'normal' = 'normal',
  ): Promise<RenderedPage | null> {
    if (!this.doc || page < 1 || page > this.doc.page_count) return null;
    const docKey = this.doc.doc_key;
    const targetDpi = this.computePageBox(page).dpi;

    const adequate = this.getBestCachedImage(docKey, page, targetDpi);
    if (adequate) {
      this.patchPageCardDom(page, adequate);
      return adequate;
    }

    const cacheKey = `${docKey}:${page}:${targetDpi}`;
    const pending = this.inFlightRenders.get(cacheKey);
    if (pending) return pending;

    const job = (async () => {
      try {
        const res = await this.rpc.callTool<RenderedPage>(
          'app_render_page',
          { doc_key: docKey, page, dpi: targetDpi },
          { priority },
        );
        if (res.ok && res.data_uri && isSafeImageDataUri(res.data_uri)) {
          this.seedPageImage(docKey, res);
          if (this.doc?.doc_key === docKey) {
            this.patchPageCardDom(page, res);
          }
          return res;
        }
        return null;
      } catch {
        return null;
      } finally {
        this.inFlightRenders.delete(cacheKey);
      }
    })();

    this.inFlightRenders.set(cacheKey, job);
    return job;
  }

  private patchPageCardDom(page: number, rendered: RenderedPage): void {
    const surface = this.root.querySelector<HTMLElement>(
      `.page-card[data-page="${page}"] .page-surface`,
    );
    if (!surface) return;
    let img = surface.querySelector<HTMLImageElement>('img.page-img');
    if (!img) {
      surface.querySelector('.page-placeholder')?.remove();
      img = document.createElement('img');
      img.className = 'page-img';
      img.alt = `第 ${page} 页`;
      img.draggable = false;
      surface.insertBefore(img, surface.firstChild);
    }
    if (img.src !== rendered.data_uri) {
      img.src = rendered.data_uri;
    }
  }

  private reconcileMountedScrollPages(): void {
    if (this.viewMode !== 'scroll' || !this.doc) return;
    const docKey = this.doc.doc_key;
    const unmountDist = SCROLL_MOUNT_RADIUS + 2;
    this.root.querySelectorAll<HTMLElement>('.page-card[data-page]').forEach((card) => {
      const p = Number(card.dataset.page);
      if (!p) return;
      const dist = Math.abs(p - this.currentPage);
      const isIntersecting = this.intersectingPages.has(p);
      const surface = card.querySelector<HTMLElement>('.page-surface');
      if (!surface) return;

      if (dist > unmountDist && !isIntersecting) {
        const img = surface.querySelector('img.page-img');
        if (img) {
          img.remove();
          if (!surface.querySelector('.page-placeholder')) {
            const ph = document.createElement('div');
            ph.className = 'page-placeholder';
            ph.innerHTML = `<span>第 ${p} 页</span>`;
            surface.insertBefore(ph, surface.firstChild);
          }
        }
        const textLayer = surface.querySelector<HTMLElement>('.text-select-layer');
        if (textLayer && textLayer.childElementCount > 0) {
          textLayer.innerHTML = '';
        }
      } else if (isIntersecting || dist <= SCROLL_MOUNT_RADIUS) {
        const missingImg = !surface.querySelector('img.page-img');
        if (missingImg) {
          const cached = this.getBestCachedImage(docKey, p);
          if (cached) {
            this.patchPageCardDom(p, cached);
          }
          if (isIntersecting || dist <= 2) {
            void this.ensurePageRendered(p, dist <= 1 ? 'high' : 'normal');
          }
        }
        const textLayer = surface.querySelector<HTMLElement>('.text-select-layer');
        if (textLayer && textLayer.childElementCount === 0) {
          const cachedWords = this.pageWordsCache.get(`${docKey}:${p}`);
          if (cachedWords) {
            this.patchTextLayerDom(p, cachedWords);
          } else if (isIntersecting || dist <= 2) {
            void this.ensurePageWordsLoaded(p);
          }
        }
      }
    });
  }

  private async ensurePageWordsLoaded(page: number): Promise<PageWordSpan[] | null> {
    if (!this.doc || page < 1 || page > this.doc.page_count) return null;
    const docKey = this.doc.doc_key;
    const key = `${docKey}:${page}`;
    const cached = this.pageWordsCache.get(key);
    if (cached) {
      if (this.shouldMountPage(page)) this.patchTextLayerDom(page, cached);
      return cached;
    }
    const pending = this.pageWordsInFlight.get(key);
    if (pending) return pending;

    const job = (async () => {
      try {
        const res = await this.rpc.callTool<{ spans?: PageWordSpan[] }>(
          'app_get_page_words',
          { doc_key: docKey, page },
        );
        if (res.ok && Array.isArray(res.spans)) {
          this.pageWordsCache.delete(key);
          this.pageWordsCache.set(key, res.spans);
          const wordsCap = Math.min(
            80,
            Math.max(MAX_PAGE_WORDS_CACHE, this.intersectingPages.size + 8),
          );
          while (this.pageWordsCache.size > wordsCap) {
            let victim: string | undefined;
            for (const wk of this.pageWordsCache.keys()) {
              const parts = wk.split(':');
              if (
                parts.length !== 2 ||
                parts[0] !== docKey ||
                !this.intersectingPages.has(Number(parts[1]))
              ) {
                victim = wk;
                break;
              }
            }
            if (!victim) {
              if (this.pageWordsCache.size <= 80) break;
              victim = this.pageWordsCache.keys().next().value;
            }
            if (!victim) break;
            this.pageWordsCache.delete(victim);
          }
          if (this.doc?.doc_key === docKey) {
            this.patchTextLayerDom(page, res.spans);
          }
          return res.spans;
        }
        return null;
      } catch {
        return null;
      } finally {
        this.pageWordsInFlight.delete(key);
      }
    })();

    this.pageWordsInFlight.set(key, job);
    return job;
  }

  private patchTextLayerDom(page: number, spans: PageWordSpan[]): void {
    const layer = this.root.querySelector<HTMLElement>(
      `.text-select-layer[data-text-page="${page}"]`,
    );
    if (!layer || layer.childElementCount > 0) return;
    const box = this.computePageBox(page);
    layer.innerHTML = renderTextLayerInnerHtml(spans, box.height);
  }

  private prefetchAdjacent(page: number): void {
    if (!this.doc) return;
    for (const p of [page + 1, page - 1]) {
      if (p >= 1 && p <= this.doc.page_count) {
        void this.ensurePageRendered(p, 'normal');
      }
    }
  }

  private async ensureThumbnailsAround(page: number): Promise<void> {
    if (!this.doc) return;
    const docKey = this.doc.doc_key;
    const batchSize = 12;
    const batchStart = Math.floor((page - 1) / batchSize) * batchSize + 1;
    const batchKey = `${docKey}:${batchStart}`;

    const end = Math.min(this.doc.page_count, batchStart + batchSize - 1);
    let allCached = true;
    for (let p = batchStart; p <= end; p++) {
      if (!this.thumbCache.has(`${docKey}:${p}`)) {
        allCached = false;
        break;
      }
    }
    if (allCached || this.thumbBatchInFlight.has(batchKey)) return;

    this.thumbBatchInFlight.add(batchKey);
    try {
      const res = await this.rpc.callTool<{ thumbnails: ThumbnailItem[] }>(
        'app_render_thumbnails',
        {
          doc_key: docKey,
          start_page: batchStart,
          count: batchSize,
          target_width: 220,
        },
      );
      if (res.ok && Array.isArray(res.thumbnails)) {
        for (const t of res.thumbnails) {
          if (!isSafeImageDataUri(t.data_uri)) continue;
          const tk = `${docKey}:${t.page}`;
          this.thumbCache.delete(tk);
          this.thumbCache.set(tk, t);
          while (this.thumbCache.size > MAX_THUMB_CACHE) {
            const oldest = this.thumbCache.keys().next().value;
            if (!oldest) break;
            this.thumbCache.delete(oldest);
          }
          if (this.doc?.doc_key === docKey) {
            const frame = this.root.querySelector<HTMLElement>(
              `.thumb-frame[data-thumb-page="${t.page}"]`,
            );
            if (frame) {
              frame.innerHTML = `<img src="${esc(t.data_uri)}" alt="第 ${t.page} 页" draggable="false" />`;
            }
          }
        }
      }
    } catch {
      // ignore
    } finally {
      this.thumbBatchInFlight.delete(batchKey);
    }
  }

  // ---------- Navigation & Observers ----------
  private goToPage(page: number, smooth = true): void {
    if (!this.doc) return;
    const clamped = Math.max(1, Math.min(page, this.doc.page_count));
    this.currentPage = clamped;

    if (this.viewMode === 'single') {
      this.render({ preserveScroll: false });
      void this.ensurePageRendered(clamped, 'high');
      void this.ensurePageWordsLoaded(clamped);
      this.prefetchAdjacent(clamped);
    } else {
      this.updateActivePageIndicators();
      this.reconcileMountedScrollPages();
      this.scrollToPage(clamped, smooth ? 'smooth' : 'auto');
      void this.ensurePageRendered(clamped, 'high');
      void this.ensurePageWordsLoaded(clamped);
      if (this.notesOpen) {
        void this.loadPageText(clamped);
      }
    }

    if (this.drawerOpen && this.drawerTab === 'thumbs') {
      void this.ensureThumbnailsAround(clamped);
      this.root
        .querySelector<HTMLElement>(`.thumb-card[data-page="${clamped}"]`)
        ?.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    }
  }

  private scrollToPage(page: number, behavior: ScrollBehavior = 'smooth'): void {
    this.root
      .querySelector<HTMLElement>(`.page-card[data-page="${page}"]`)
      ?.scrollIntoView({ behavior, block: 'start' });
  }

  private updateActivePageIndicators(): void {
    const inp = this.root.querySelector<HTMLInputElement>('#page-num-input');
    if (inp && document.activeElement !== inp) inp.value = String(this.currentPage);
    const zInp = this.root.querySelector<HTMLInputElement>('#zoom-pct-input');
    if (zInp && document.activeElement !== zInp) {
      zInp.value = `${this.getCurrentZoomPercent()}%`;
    }
    const prevBtn = this.root.querySelector<HTMLButtonElement>('#btn-prev-page');
    const nextBtn = this.root.querySelector<HTMLButtonElement>('#btn-next-page');
    if (prevBtn) prevBtn.disabled = this.currentPage <= 1;
    if (nextBtn && this.doc) nextBtn.disabled = this.currentPage >= this.doc.page_count;

    // Sync Fit button state (handles mixed portrait/landscape pages in scroll mode)
    const fitBtn = this.root.querySelector<HTMLButtonElement>('#btn-zoom-fit');
    if (fitBtn && this.doc) {
      const fb = this.getFitButtonState();
      fitBtn.title = fb.title;
      fitBtn.setAttribute('aria-label', fb.title);
      fitBtn.classList.toggle('active', fb.active);
      fitBtn.innerHTML = ICONS[fb.icon];
    }

    // Sync speaker notes button muted state & page badge in scroll mode
    const notesBtn = this.root.querySelector<HTMLButtonElement>('#btn-toggle-notes');
    if (notesBtn && this.doc) {
      const hasNotes = Boolean(this.doc.pages[this.currentPage - 1]?.has_notes);
      notesBtn.classList.toggle('muted', !hasNotes);
      notesBtn.title = hasNotes ? '查看本页演讲者备注' : '演讲者备注（本页暂无）';
    }
    const notesBadge = this.root.querySelector<HTMLElement>('#notes-page-badge');
    if (notesBadge) notesBadge.textContent = `P${this.currentPage}`;

    this.root.querySelectorAll<HTMLElement>('.thumb-card').forEach((el) => {
      el.classList.toggle('active', Number(el.dataset.page) === this.currentPage);
    });
    this.root.querySelectorAll<HTMLElement>('.outline-item').forEach((el) => {
      el.classList.toggle('active', Number(el.dataset.page) === this.currentPage);
    });
  }

  private updateActiveSearchHitIndicators(): void {
    const countEl = this.root.querySelector<HTMLElement>('.search-count');
    if (countEl && this.searchResult) {
      countEl.textContent =
        this.searchResult.results.length > 0
          ? `${this.activeSearchHitIdx + 1}/${this.searchResult.results.length}`
          : '0';
    }
    this.root.querySelectorAll<HTMLElement>('.search-hit-item').forEach((item) => {
      item.classList.toggle(
        'active',
        Number(item.dataset.hitIdx) === this.activeSearchHitIdx,
      );
    });
  }

  private setupScrollObserver(): void {
    if (this.scrollObserver) {
      this.scrollObserver.disconnect();
      this.scrollObserver = null;
    }
    if (this.viewMode !== 'scroll' || !this.doc) {
      this.intersectingPages.clear();
      return;
    }
    const stage = this.root.querySelector<HTMLElement>('.stage-container');
    if (!stage) return;

    this.scrollObserver = new IntersectionObserver(
      (entries) => {
        for (const entry of entries) {
          const p = Number((entry.target as HTMLElement).dataset.page);
          if (!p) continue;
          if (entry.isIntersecting) {
            this.intersectingPages.add(p);
            void this.ensurePageRendered(
              p,
              Math.abs(p - this.currentPage) <= 1 ? 'high' : 'normal',
            );
            void this.ensurePageWordsLoaded(p);
          } else {
            this.intersectingPages.delete(p);
          }
        }
      },
      { root: stage, rootMargin: '420px 0px', threshold: 0.01 },
    );

    stage.querySelectorAll<HTMLElement>('.page-card').forEach((el) => {
      this.scrollObserver?.observe(el);
    });

    stage.onscroll = () => {
      if (this.scrollSyncTimer) window.clearTimeout(this.scrollSyncTimer);
      this.scrollSyncTimer = window.setTimeout(() => {
        if (!this.doc || this.viewMode !== 'scroll') return;
        let bestPage = this.currentPage;

        // Bottom-of-scroll clamp so short last pages never snap back to previous page!
        if (
          stage.scrollHeight > stage.clientHeight + 16 &&
          stage.scrollTop + stage.clientHeight >= stage.scrollHeight - 16
        ) {
          bestPage = this.doc.page_count;
        } else if (stage.scrollTop <= 8) {
          bestPage = 1;
        } else {
          const stageRect = stage.getBoundingClientRect();
          const midY = stageRect.top + stageRect.height * 0.35;
          let bestDist = Infinity;
          stage.querySelectorAll<HTMLElement>('.page-card').forEach((card) => {
            const r = card.getBoundingClientRect();
            const dist = Math.abs(r.top + r.height * 0.5 - midY);
            if (dist < bestDist) {
              bestDist = dist;
              bestPage = Number(card.dataset.page) || bestPage;
            }
          });
        }

        if (bestPage !== this.currentPage) {
          this.currentPage = bestPage;
          this.updateActivePageIndicators();
          this.reconcileMountedScrollPages();
          if (this.notesOpen) void this.loadPageText(bestPage);
        }
      }, 90);
    };
  }

  private setupThumbObserver(): void {
    if (this.thumbObserver) {
      this.thumbObserver.disconnect();
      this.thumbObserver = null;
    }
    if (!this.drawerOpen || this.drawerTab !== 'thumbs' || !this.doc) return;
    const drawerScroll = this.root.querySelector<HTMLElement>('#drawer-scroll-content');
    if (!drawerScroll) return;

    this.thumbObserver = new IntersectionObserver(
      (entries) => {
        const neededBatches = new Set<number>();
        for (const entry of entries) {
          if (entry.isIntersecting) {
            const p = Number((entry.target as HTMLElement).dataset.page);
            if (p && this.doc && !this.thumbCache.has(`${this.doc.doc_key}:${p}`)) {
              neededBatches.add(Math.floor((p - 1) / 12) * 12 + 1);
            }
          }
        }
        for (const batchStart of neededBatches) {
          void this.ensureThumbnailsAround(batchStart);
        }
      },
      { root: drawerScroll, rootMargin: '180px 0px', threshold: 0.01 },
    );

    drawerScroll.querySelectorAll<HTMLElement>('.thumb-card').forEach((card) => {
      this.thumbObserver?.observe(card);
    });
  }

  private teardownObservers(clearIntersecting = true): void {
    if (this.scrollObserver) {
      this.scrollObserver.disconnect();
      this.scrollObserver = null;
    }
    if (clearIntersecting) {
      this.intersectingPages.clear();
    }
    if (this.thumbObserver) {
      this.thumbObserver.disconnect();
      this.thumbObserver = null;
    }
  }

  // ---------- Zoom Controls ----------
  private adjustZoom(delta: number, debounceRender = false): void {
    const currentFactor = this.getCurrentZoomPercent() / 100;
    const presets = [
      0.25, 0.33, 0.5, 0.67, 0.75, 0.85, 1.0, 1.15, 1.25, 1.5, 1.75, 2.0, 2.5, 3.0, 4.0,
    ];
    let next: number;
    if (delta > 0) {
      next =
        presets.find((p) => p > currentFactor + 0.03) ??
        Math.min(4.0, Math.round((currentFactor + delta) * 100) / 100);
    } else {
      next =
        [...presets].reverse().find((p) => p < currentFactor - 0.03) ??
        Math.max(0.25, Math.round((currentFactor + delta) * 100) / 100);
    }
    this.zoomMode = 'custom';
    this.zoomScale = next;
    this.applyZoomAndRerender(debounceRender);
  }

  private setZoomPercent(percent: number): void {
    const clamped = Math.max(25, Math.min(400, Math.round(percent)));
    this.zoomMode = 'custom';
    this.zoomScale = clamped / 100;
    this.applyZoomAndRerender(false);
  }

  private toggleFitMode(): void {
    if (!this.doc) return;
    if (this.isEffectivelyFitPage(this.currentPage)) {
      const alt = this.getAlternateFitMode(this.currentPage);
      if (alt === 'fit-width') {
        this.zoomMode = 'fit-width';
        this.zoomScale = 1.0;
        this.showToast('适合宽度');
      } else if (alt === 'fit-height') {
        this.zoomMode = 'fit-height';
        this.zoomScale = 1.0;
        this.showToast('适合高度');
      } else {
        const curPct = this.getCurrentZoomPercent();
        const nextScale = Math.abs(curPct - 100) >= 12 ? 1.0 : 1.5;
        this.zoomMode = 'custom';
        this.zoomScale = nextScale;
        this.showToast(`缩放至 ${Math.round(nextScale * 100)}%`);
      }
    } else {
      this.zoomMode = 'fit';
      this.zoomScale = 1.0;
      this.showToast('适合页面');
    }
    this.applyZoomAndRerender(false);
  }

  private applyZoomAndRerender(debounceRender: boolean): void {
    // Use proportional scroll anchor so scroll mode stays on the exact reading spot!
    this.render({ preserveScroll: 'ratio', skipScrollObserver: debounceRender });
    const triggerHiDpi = (rebindObserver: boolean) => {
      if (this.viewMode === 'single') {
        void this.ensurePageRendered(this.currentPage, 'high');
      } else {
        if (rebindObserver) this.setupScrollObserver();
        void this.ensurePageRendered(this.currentPage, 'high');
      }
    };
    if (debounceRender) {
      if (this.zoomDebounceTimer) window.clearTimeout(this.zoomDebounceTimer);
      this.zoomDebounceTimer = window.setTimeout(() => triggerHiDpi(true), 160);
    } else {
      if (this.zoomDebounceTimer) {
        window.clearTimeout(this.zoomDebounceTimer);
        this.zoomDebounceTimer = null;
      }
      triggerHiDpi(false);
    }
  }

  // ---------- Search ----------
  private async runSearch(query: string, jumpToFirst = true): Promise<void> {
    if (!this.doc) return;
    const docKey = this.doc.doc_key;
    const q = query.trim();
    this.searchQuery = q;
    const seq = ++this.searchSeq;
    if (!q) {
      this.searchResult = null;
      this.render({ preserveScroll: 'pixel' });
      return;
    }
    try {
      const res = await this.rpc.callTool<SearchResultData>(
        'app_search_document',
        { doc_key: docKey, query: q },
        { priority: 'high' },
      );
      if (
        seq !== this.searchSeq ||
        this.doc?.doc_key !== docKey ||
        !this.searchOpen ||
        this.searchQuery.trim() !== q
      ) {
        return;
      }
      if (res.ok) {
        this.searchResult = res;
        const matchOnCurrent = res.results.findIndex((r) => r.page === this.currentPage);
        this.activeSearchHitIdx = matchOnCurrent >= 0 ? matchOnCurrent : 0;
        const activeHit = res.results[this.activeSearchHitIdx];
        const targetPage =
          jumpToFirst && activeHit ? activeHit.page : this.currentPage;
        const stayingSamePage = targetPage === this.currentPage;
        if (jumpToFirst && res.results.length > 0) {
          this.currentPage = targetPage;
        }
        const deferScrollJump =
          jumpToFirst && res.results.length > 0 && this.viewMode === 'scroll';
        this.render({
          preserveScroll: this.viewMode === 'scroll' || stayingSamePage ? 'pixel' : false,
          skipScrollObserver: deferScrollJump,
        });
        if (res.results.length === 0) {
          this.showToast(`未找到「${q}」`);
        } else if (jumpToFirst) {
          if (this.viewMode === 'single') {
            void this.ensurePageRendered(this.currentPage, 'high');
            void this.ensurePageWordsLoaded(this.currentPage);
          } else {
            this.scrollToPage(this.currentPage, 'auto');
            this.setupScrollObserver();
            void this.ensurePageRendered(this.currentPage, 'high');
            void this.ensurePageWordsLoaded(this.currentPage);
          }
        }
      }
    } catch (e) {
      this.showToast(e instanceof Error ? e.message : '搜索失败', true);
    }
  }

  private stepSearchResult(dir: 1 | -1): void {
    if (!this.searchResult || this.searchResult.results.length === 0) return;
    const len = this.searchResult.results.length;
    this.activeSearchHitIdx = (this.activeSearchHitIdx + dir + len) % len;
    const hit = this.searchResult.results[this.activeSearchHitIdx];
    if (!hit) return;
    const targetPage = hit.page;
    this.currentPage = targetPage;
    const isScroll = this.viewMode === 'scroll';
    this.render({
      preserveScroll: isScroll ? 'pixel' : false,
      skipScrollObserver: isScroll,
    });
    if (!isScroll) {
      void this.ensurePageRendered(targetPage, 'high');
      void this.ensurePageWordsLoaded(targetPage);
      this.prefetchAdjacent(targetPage);
    } else {
      this.scrollToPage(targetPage, 'auto');
      this.setupScrollObserver();
      void this.ensurePageRendered(targetPage, 'high');
      void this.ensurePageWordsLoaded(targetPage);
    }
  }

  private getHighlightsForPage(page: number): number[][] {
    if (!this.searchResult || !this.searchQuery) return [];
    const hit = this.searchResult.results.find((r) => r.page === page);
    return hit ? hit.highlights : [];
  }

  // ---------- Speaker Notes (Deduplicated & Bounded) ----------
  private async loadPageText(page: number): Promise<PageTextData | null> {
    if (!this.doc) return null;
    const docKey = this.doc.doc_key;
    const key = `${docKey}:${page}`;
    const cached = this.pageTextCache.get(key);
    if (cached) {
      if (this.notesOpen && this.doc?.doc_key === docKey && this.currentPage === page) {
        this.patchNotesDrawerDom(cached);
      }
      return cached;
    }
    const pending = this.pageTextInFlight.get(key);
    if (pending) return pending;

    const job = (async () => {
      try {
        const res = await this.rpc.callTool<PageTextData>('app_get_page_text', {
          doc_key: docKey,
          page,
        });
        if (res.ok) {
          this.pageTextCache.delete(key);
          this.pageTextCache.set(key, res);
          while (this.pageTextCache.size > MAX_PAGE_TEXT_CACHE) {
            const oldest = this.pageTextCache.keys().next().value;
            if (!oldest) break;
            this.pageTextCache.delete(oldest);
          }
          if (this.notesOpen && this.doc?.doc_key === docKey && this.currentPage === page) {
            this.patchNotesDrawerDom(res);
          }
          return res;
        }
      } catch {
        // ignore
      } finally {
        this.pageTextInFlight.delete(key);
      }
      return null;
    })();

    this.pageTextInFlight.set(key, job);
    return job;
  }

  private patchNotesDrawerDom(data: PageTextData): void {
    const body = this.root.querySelector<HTMLElement>('#notes-drawer-body');
    if (!body) return;
    body.textContent = data.notes || '当前幻灯片没有演讲者备注。';
    this.scheduleStageGeometryCorrection();
  }

  // ---------- Box-Select Comments & Chat Sync ----------
  private get activeCommentKey(): string {
    return this.doc?.comment_key || this.doc?.doc_key || '';
  }

  private async clearModelContextIfAttached(): Promise<void> {
    if (!this.canUpdateContext || !this.contextAttached) return;
    this.contextAttached = false;
    try {
      await this.app.updateModelContext({ content: [] });
    } catch {
      // ignore
    }
  }

  private async loadSavedComments(commentKey: string): Promise<void> {
    if (!commentKey) return;
    try {
      const res = await this.rpc.callTool<{ comments: unknown[] }>(
        'app_get_comments',
        { comment_key: commentKey },
      );
      if (this.activeCommentKey !== commentKey) return;
      const rawItems = res.ok && Array.isArray(res.comments) ? res.comments : [];
      const items = rawItems
        .map(sanitizeComment)
        .filter((x): x is BoxComment => x !== null);
      if (items.length === 0 && this.comments.length === 0) return;
      this.comments = items;
      this.render({ preserveScroll: 'pixel' });
      if (this.comments.length > 0) {
        void this.syncCommentsToModelContext();
      } else {
        void this.clearModelContextIfAttached();
      }
    } catch {
      // ignore
    }
  }

  private async persistComments(): Promise<void> {
    const key = this.activeCommentKey;
    if (!key) return;
    try {
      await this.rpc.callTool(
        'app_save_comments',
        { comment_key: key, comments: this.comments },
        { priority: 'high' },
      );
    } catch {
      // ignore
    }
  }

  private formatCommentBlock(c: BoxComment, index1: number): string {
    const fileName = this.doc?.file_name || 'Office 文档';
    const lines = [
      `[Office 框选批注 #${index1}]`,
      `文档: ${fileName} · 第 ${c.page} 页`,
    ];
    if (c.comment.trim()) lines.push(`用户批注: ${c.comment.trim()}`);
    if (c.text.trim()) {
      lines.push(`框内文本:\n${c.text.trim().slice(0, 1200)}`);
    } else if (c.crop_path) {
      lines.push(`框内文本: （无纯文本，属于图表/图片/公式区域，请用 read_file 查看局部截图）`);
    } else {
      lines.push(`框内文本: （未提取到纯文本）`);
    }
    if (c.crop_path) lines.push(`局部截图: ${c.crop_path}`);
    return lines.join('\n');
  }

  private async syncCommentsToModelContext(): Promise<void> {
    if (!this.doc || !this.canUpdateContext) return;
    if (this.comments.length === 0) {
      await this.clearModelContextIfAttached();
      return;
    }

    const docName = this.doc.file_name;
    const total = this.comments.length;
    const blocks = this.comments.map((c, idx) => {
      const num = idx + 1;
      const summary =
        c.comment.trim().slice(0, 48) ||
        c.text.trim().replace(/\s+/g, ' ').slice(0, 48) ||
        '框选区域';
      const uiMeta: Record<string, unknown> = {
        label:
          total === 1
            ? `${docName} · P${c.page} 框选批注`
            : `P${c.page} #${num}: ${summary}`,
        description: c.comment.trim() || `第 ${c.page} 页框选内容`,
      };
      if (total >= 2) {
        uiMeta.group = { label: `${docName} · ${total} 条框选批注` };
      }
      return {
        type: 'text',
        text: this.formatCommentBlock(c, num),
        _meta: { 'com.google.antigravity/ui': uiMeta },
      } as unknown as { type: 'text'; text: string };
    });

    try {
      await this.app.updateModelContext({ content: blocks });
      this.contextAttached = true;
    } catch {
      this.showToast('同步批注到左侧对话上下文失败，批注已在本地保留', true);
    }
  }

  private async sendCommentsToChat(items: BoxComment[]): Promise<boolean> {
    if (!this.doc || !this.canSendMessage || items.length === 0) return false;
    const hasVisualWithCrop = items.some((c) => !c.text.trim() && Boolean(c.crop_path));
    const hint = hasVisualWithCrop
      ? '请针对下面框选批注简明回答（如涉及图表/公式/排版细节，可用 read_file 查看附带的局部截图）：'
      : '请直接基于下面框选区域内容与批注简明回答（无需读取整份原文件）：';

    const body = items
      .map((c, idx) => this.formatCommentBlock(c, idx + 1))
      .join('\n\n---\n\n');

    try {
      const res = await this.app.sendMessage({
        role: 'user',
        content: [{ type: 'text', text: `${hint}\n\n${body}` }],
      });
      if ((res as { isError?: boolean })?.isError) {
        this.showToast('发送到对话被宿主拒绝，已保留批注', true);
        return false;
      }
      const firstItem = items[0];
      this.showToast(
        items.length === 1 && firstItem
          ? `已发送第 ${firstItem.page} 页框选批注到对话`
          : `已发送 ${items.length} 条框选批注到对话`,
      );
      return true;
    } catch {
      this.showToast('发送到对话失败，已保留批注', true);
      return false;
    }
  }

  private async startDraftFromBox(
    page: number,
    box: [number, number, number, number],
    anchorX: number,
    anchorY: number,
  ): Promise<void> {
    if (!this.doc) return;
    const docKey = this.doc.doc_key;
    const seq = ++this.draftSeq;
    this.draftPopover = {
      seq,
      mode: 'create',
      page,
      box,
      anchorX,
      anchorY,
      extracting: true,
      text: '',
      crop_path: '',
      preview_data_uri: '',
      comment: '',
    };
    this.render({ preserveScroll: 'pixel' });
    requestAnimationFrame(() => {
      this.root.querySelector<HTMLTextAreaElement>('#comment-draft-input')?.focus();
    });

    const job = (async () => {
      try {
        const res = await this.rpc.callTool<RegionExtractResult>(
          'app_extract_region',
          {
            doc_key: docKey,
            page,
            x0: box[0],
            y0: box[1],
            x1: box[2],
            y1: box[3],
          },
          { priority: 'high' },
        );
        if (
          !this.draftPopover ||
          this.draftPopover.seq !== seq ||
          this.doc?.doc_key !== docKey
        ) {
          return;
        }
        this.draftPopover.extracting = false;
        if (res.ok) {
          this.draftPopover.text = res.text || '';
          this.draftPopover.crop_path = res.crop_path || '';
          this.draftPopover.preview_data_uri = isSafeImageDataUri(
            res.preview_data_uri,
            260_000,
          )
            ? res.preview_data_uri
            : '';
        } else {
          this.draftPopover = null;
          this.render({ preserveScroll: 'pixel' });
          this.showToast(res.error || '框选区域提取失败，请拉大框选范围重试', true);
        }
      } catch (e) {
        if (this.draftPopover && this.draftPopover.seq === seq) {
          this.draftPopover = null;
          this.render({ preserveScroll: 'pixel' });
          this.showToast(e instanceof Error ? e.message : '框选提取失败', true);
        }
      }
    })();
    this.pendingExtractPromise = job;
    await job;
  }

  private openExistingCommentPopover(
    commentId: string,
    anchorX: number,
    anchorY: number,
  ): void {
    const item = this.comments.find((c) => c.id === commentId);
    if (!item) return;
    this.draftPopover = {
      seq: ++this.draftSeq,
      mode: 'edit',
      editId: item.id,
      page: item.page,
      box: item.box,
      anchorX,
      anchorY,
      extracting: false,
      text: item.text,
      crop_path: item.crop_path,
      preview_data_uri: item.preview_data_uri,
      comment: item.comment,
    };
    this.render({ preserveScroll: 'pixel' });
    requestAnimationFrame(() => {
      this.root.querySelector<HTMLTextAreaElement>('#comment-draft-input')?.focus();
    });
  }

  private async commitDraftPopover(sendImmediately: boolean): Promise<void> {
    if (this.isCommittingDraft) return;
    const d = this.draftPopover;
    if (!d || !this.doc) return;
    this.isCommittingDraft = true;
    try {
      const ta = this.root.querySelector<HTMLTextAreaElement>('#comment-draft-input');
      const commentText = (ta ? ta.value : d.comment).trim();
      if (d.extracting && this.pendingExtractPromise) {
        await this.pendingExtractPromise;
      }
      // Verify draft was not cancelled or failed while awaiting extraction!
      if (!this.draftPopover || this.draftPopover.seq !== d.seq) return;

      const item: BoxComment = {
        id:
          d.mode === 'edit' && d.editId
            ? d.editId
            : `c_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`,
        page: d.page,
        box: d.box,
        comment: commentText,
        text: d.text,
        crop_path: d.crop_path,
        preview_data_uri: d.preview_data_uri,
        created_at: new Date().toISOString(),
      };

      if (sendImmediately) {
        const sent = await this.sendCommentsToChat([item]);
        if (!sent) return;
        if (d.mode === 'edit' && d.editId) {
          this.comments = this.comments.filter((c) => c.id !== d.editId);
        }
        this.draftPopover = null;
        this.boxSelectMode = false;
        this.render({ preserveScroll: 'pixel' });
        await this.persistComments();
        await this.syncCommentsToModelContext();
        this.boostWatchWindow(180_000);
        return;
      }

      if (d.mode === 'edit' && d.editId) {
        const idx = this.comments.findIndex((c) => c.id === d.editId);
        const existing = idx >= 0 ? this.comments[idx] : undefined;
        if (existing) {
          this.comments[idx] = { ...existing, comment: commentText };
        } else {
          return;
        }
      } else {
        this.comments.push(item);
      }

      this.draftPopover = null;
      this.render({ preserveScroll: 'pixel' });
      await this.persistComments();
      await this.syncCommentsToModelContext();
      this.boostWatchWindow(180_000);
      this.showToast(
        d.mode === 'edit'
          ? '评论已更新'
          : `已添加评论 ${this.comments.length}（修改后自动刷新并清除）`,
      );
    } finally {
      this.isCommittingDraft = false;
    }
  }

  private async deleteComment(commentId: string): Promise<void> {
    this.comments = this.comments.filter((c) => c.id !== commentId);
    if (this.draftPopover?.editId === commentId) {
      this.draftPopover = null;
    }
    this.render({ preserveScroll: 'pixel' });
    await this.persistComments();
    await this.syncCommentsToModelContext();
    this.showToast('已删除批注');
  }

  private async clearAllComments(): Promise<void> {
    this.comments = [];
    this.draftPopover = null;
    if (this.drawerTab === 'comments') this.drawerTab = 'thumbs';
    this.render({ preserveScroll: 'pixel' });
    await this.persistComments();
    await this.syncCommentsToModelContext();
    this.showToast('已清空全部批注');
  }

  // ---------- Global Events ----------
  private bindGlobalEvents(): void {
    window.addEventListener('keydown', (e) => {
      if (e.isComposing) return;
      if (this.screen !== 'viewer' || !this.doc) return;
      const tag = (e.target as HTMLElement)?.tagName;
      const isInput = tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT';

      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') {
        e.preventDefault();
        this.searchOpen = true;
        this.render({ preserveScroll: 'ratio' });
        this.scheduleStageGeometryCorrection();
        requestAnimationFrame(() => {
          const inp = this.root.querySelector<HTMLInputElement>('#search-input');
          inp?.focus();
          inp?.select();
        });
        return;
      }

      if (e.key === 'Escape') {
        if (this.draftPopover) {
          this.draftPopover = null;
          this.render({ preserveScroll: 'pixel' });
        } else if (this.boxSelectMode) {
          this.boxSelectMode = false;
          this.render({ preserveScroll: 'pixel' });
        } else if (this.searchOpen) {
          this.searchOpen = false;
          this.searchQuery = '';
          this.searchResult = null;
          this.render({ preserveScroll: 'ratio' });
          this.scheduleStageGeometryCorrection();
        }
        return;
      }

      if (isInput) return;

      if (
        e.key === 'ArrowRight' ||
        e.key === 'PageDown' ||
        (e.key === ' ' && !e.shiftKey)
      ) {
        if (this.viewMode === 'single') {
          e.preventDefault();
          this.goToPage(this.currentPage + 1);
        }
      } else if (
        e.key === 'ArrowLeft' ||
        e.key === 'PageUp' ||
        (e.key === ' ' && e.shiftKey)
      ) {
        if (this.viewMode === 'single') {
          e.preventDefault();
          this.goToPage(this.currentPage - 1);
        }
      } else if (e.key === 'Home') {
        e.preventDefault();
        this.goToPage(1);
      } else if (e.key === 'End') {
        e.preventDefault();
        this.goToPage(this.doc.page_count);
      } else if (e.key === '+' || e.key === '=') {
        e.preventDefault();
        this.adjustZoom(0.15);
      } else if (e.key === '-') {
        e.preventDefault();
        this.adjustZoom(-0.15);
      } else if (e.key === '0') {
        e.preventDefault();
        this.toggleFitMode();
      } else if (!e.ctrlKey && !e.metaKey && !e.altKey && e.key.toLowerCase() === 'b') {
        e.preventDefault();
        this.drawerOpen = !this.drawerOpen;
        this.render({ preserveScroll: 'ratio' });
      } else if (
        !e.ctrlKey &&
        !e.metaKey &&
        !e.altKey &&
        e.key.toLowerCase() === 'p' &&
        (this.canUpdateContext || this.canSendMessage)
      ) {
        e.preventDefault();
        this.boxSelectMode = !this.boxSelectMode;
        if (!this.boxSelectMode) this.draftPopover = null;
        this.render({ preserveScroll: 'pixel' });
      }
    });

    const hasFiles = (e: DragEvent): boolean =>
      Array.from(e.dataTransfer?.types || []).includes('Files');

    window.addEventListener('dragenter', (e) => {
      if (!hasFiles(e)) return;
      e.preventDefault();
      this.dragCounter++;
      if (!this.isDragOver) {
        this.isDragOver = true;
        this.updateDragCover();
      }
    });
    window.addEventListener('dragover', (e) => {
      if (!hasFiles(e)) return;
      e.preventDefault();
    });
    window.addEventListener('dragleave', (e) => {
      if (!this.isDragOver) return;
      e.preventDefault();
      this.dragCounter = Math.max(0, this.dragCounter - 1);
      if (this.dragCounter === 0) {
        this.isDragOver = false;
        this.updateDragCover();
      }
    });
    window.addEventListener('drop', (e) => {
      if (!hasFiles(e)) return;
      e.preventDefault();
      this.dragCounter = 0;
      this.isDragOver = false;
      this.updateDragCover();
      const file = e.dataTransfer?.files?.[0];
      if (file) void this.openUploadedFile(file);
    });

    window.addEventListener('focus', () => {
      this.unchangedStreak = 0;
      void this.checkForDocumentUpdate('focus');
    });
    window.addEventListener('blur', () => {
      this.dragCleanup?.();
    });
    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'visible') {
        this.unchangedStreak = 0;
        void this.checkForDocumentUpdate('visible');
      }
    });
    document.addEventListener('selectstart', (e) => {
      if (this.isBoxDragging) e.preventDefault();
    });
    window.addEventListener('pagehide', () => this.dispose());

    let resizeTimer: number | null = null;
    this.resizeObserver = new ResizeObserver(() => {
      if (this.screen !== 'viewer' || !this.doc || this.isBoxDragging) return;
      if (resizeTimer) window.clearTimeout(resizeTimer);
      resizeTimer = window.setTimeout(() => {
        if (this.screen !== 'viewer' || !this.doc || this.isBoxDragging) return;
        this.render({ preserveScroll: 'ratio' });
        this.scheduleStageGeometryCorrection();
        if (this.zoomMode !== 'custom' && this.viewMode === 'single') {
          void this.ensurePageRendered(this.currentPage, 'high');
        }
      }, 120);
    });
    this.resizeObserver.observe(this.root);
  }

  private updateDragCover(): void {
    const existing = this.root.querySelector('.drag-cover');
    if (this.isDragOver && !existing) {
      const div = document.createElement('div');
      div.className = 'drag-cover';
      div.innerHTML = `<div class="drag-cover-pill">释放文件以高保真预览（PPT / Word）</div>`;
      this.root.querySelector('.root-shell')?.appendChild(div);
    } else if (!this.isDragOver && existing) {
      existing.remove();
    }
  }

  private inferLoadingKind(msg: string): LoadingDocKind {
    const lower = msg.toLowerCase();
    if (/\.(pptx|ppt|pptm|ppsx|pps|odp)\b/.test(lower)) return 'ppt';
    if (/\.(docx|doc|docm|rtf|odt)\b/.test(lower)) return 'word';
    if (this.source.kind === 'host_file' && this.source.ref.name) {
      const n = this.source.ref.name.toLowerCase();
      if (/\.(pptx|ppt|pptm|ppsx|pps|odp)$/.test(n)) return 'ppt';
      if (/\.(docx|doc|docm|rtf|odt)$/.test(n)) return 'word';
    }
    if (this.screen === 'viewer' && this.doc?.file_type === 'ppt') return 'ppt';
    if (this.screen === 'viewer' && this.doc?.file_type === 'word') return 'word';
    return 'generic';
  }

  private setLoading(msg: string): void {
    this.loadingText = msg;
    const shell = this.root.querySelector('.root-shell');
    if (!shell) return;
    const existing = shell.querySelector<HTMLElement>('.loading-overlay');
    if (msg) {
      const kind = this.inferLoadingKind(msg);
      const overViewer = this.screen === 'viewer' && Boolean(this.doc);
      const prevKind = existing?.dataset.kind as LoadingDocKind | undefined;
      const sameLayout =
        Boolean(existing) &&
        (prevKind === kind || (prevKind !== 'word' && kind !== 'word'));
      if (existing && sameLayout) {
        existing.dataset.kind = kind;
        const card = existing.querySelector<HTMLElement>('.ls-card');
        if (card) card.className = `ls-card ${kind}`;
        const runner = existing.querySelector<HTMLElement>('.ls-runner');
        if (runner) runner.className = `ls-runner ${kind}`;
        const p = existing.querySelector('.loading-msg');
        if (p) p.textContent = msg;
      } else {
        existing?.remove();
        shell.insertAdjacentHTML(
          'beforeend',
          renderLoadingOverlayHtml(msg, kind, overViewer),
        );
      }
    } else if (existing) {
      existing.remove();
    }
  }

  private setSyncStatus(msg: string): void {
    this.syncStatusText = msg;
    const wrap =
      this.root.querySelector<HTMLElement>('#stage-wrapper') ||
      this.root.querySelector<HTMLElement>('.root-shell');
    if (!wrap) return;
    const existing = wrap.querySelector('.sync-pill');
    if (msg) {
      if (existing) {
        const span = existing.querySelector('span');
        if (span) span.textContent = msg;
      } else {
        const div = document.createElement('div');
        div.className = 'sync-pill';
        div.setAttribute('role', 'status');
        div.innerHTML = `<div class="spinner spinner-sm"></div><span>${esc(msg)}</span>`;
        wrap.appendChild(div);
      }
    } else if (existing) {
      existing.remove();
    }
  }

  private showToast(msg: string, isError = false): void {
    this.toastText = msg;
    this.toastIsError = isError;
    if (this.toastTimer) window.clearTimeout(this.toastTimer);

    const shell = this.root.querySelector('.root-shell');
    if (shell) {
      shell.querySelector('.toast')?.remove();
      const el = document.createElement('div');
      el.className = `toast${isError ? ' error' : ''}`;
      el.setAttribute('role', 'status');
      el.textContent = msg;
      shell.appendChild(el);
    }

    this.toastTimer = window.setTimeout(() => {
      this.toastText = '';
      this.root.querySelector('.toast')?.remove();
    }, 2800);
  }

  private repositionDraftPopoverFromDom(): void {
    const d = this.draftPopover;
    if (!d) return;
    const popEl = this.root.querySelector<HTMLElement>('#comment-popover');
    if (!popEl) return;
    const boxEl =
      d.mode === 'edit' && d.editId
        ? this.root.querySelector<HTMLElement>(
            `.comment-box[data-comment-id="${cssEscape(d.editId)}"]`,
          )
        : this.root.querySelector<HTMLElement>(
            `.page-card[data-page="${d.page}"] .comment-box.draft-box`,
          );
    if (!boxEl) return;
    const r = boxEl.getBoundingClientRect();
    if (r.width <= 0 && r.height <= 0) return;
    d.anchorX = r.left + r.width / 2;
    d.anchorY = r.bottom;
    const { left, top } = computeDraftPopoverCoords(d, this.getStageTopPx());
    popEl.style.left = `${left}px`;
    popEl.style.top = `${top}px`;
  }

  // ---------- Main Render (Proportional Scroll & Input Focus Preservation) ----------
  private render(
    opts: { preserveScroll?: PreserveScrollMode; skipScrollObserver?: boolean } = {},
  ): void {
    const preserveScroll = opts.preserveScroll ?? false;
    const prevStage = this.root.querySelector<HTMLElement>('#stage-container');
    let savedScroll:
      | { mode: 'pixel'; left: number; top: number }
      | { mode: 'ratio'; rx: number; ry: number }
      | null = null;

    if (preserveScroll === 'pixel' && prevStage) {
      savedScroll = {
        mode: 'pixel',
        left: prevStage.scrollLeft,
        top: prevStage.scrollTop,
      };
    } else if (preserveScroll === 'ratio' && prevStage) {
      const sh = Math.max(prevStage.scrollHeight, 1);
      const sw = Math.max(prevStage.scrollWidth, 1);
      savedScroll = {
        mode: 'ratio',
        rx: (prevStage.scrollLeft + prevStage.clientWidth / 2) / sw,
        ry: (prevStage.scrollTop + prevStage.clientHeight / 2) / sh,
      };
    }

    const prevDrawer = this.root.querySelector<HTMLElement>('#drawer-scroll-content');
    const savedDrawerTop = prevDrawer ? prevDrawer.scrollTop : 0;

    const activeEl = document.activeElement as
      | HTMLInputElement
      | HTMLTextAreaElement
      | null;
    const restoreSearchFocus =
      activeEl?.id === 'search-input'
        ? {
            start: activeEl.selectionStart ?? activeEl.value.length,
            end: activeEl.selectionEnd ?? activeEl.value.length,
          }
        : null;
    const restoreDraftFocus =
      activeEl?.id === 'comment-draft-input'
        ? {
            start: activeEl.selectionStart ?? activeEl.value.length,
            end: activeEl.selectionEnd ?? activeEl.value.length,
            dir: activeEl.selectionDirection ?? undefined,
            scrollTop: activeEl.scrollTop,
          }
        : null;
    if (restoreDraftFocus && this.draftPopover && activeEl) {
      this.draftPopover.comment = activeEl.value;
    }

    // Preserve intersectingPages during same-doc scroll re-renders so visible cards never flash blank
    const keepIntersecting = this.screen === 'viewer' && Boolean(this.doc) && this.viewMode === 'scroll';
    this.teardownObservers(!keepIntersecting);

    let contentHtml: string;
    if (this.screen === 'viewer' && this.doc) {
      const cachedText = this.pageTextCache.get(
        `${this.doc.doc_key}:${this.currentPage}`,
      );
      const notesBodyText = cachedText
        ? cachedText.notes || '当前幻灯片没有演讲者备注。'
        : '正在加载演讲者备注…';

      contentHtml = renderViewerHtml({
        doc: this.doc,
        isHostFileMode: this.isHostFileMode,
        viewMode: this.viewMode,
        fitBtn: this.getFitButtonState(),
        liveZoomPct: this.getCurrentZoomPercent(),
        currentPage: this.currentPage,
        drawerOpen: this.drawerOpen,
        drawerTab: this.drawerTab,
        searchOpen: this.searchOpen,
        searchQuery: this.searchQuery,
        searchResult: this.searchResult,
        activeSearchHitIdx: this.activeSearchHitIdx,
        notesOpen: this.notesOpen,
        notesBodyText,
        boxSelectMode: this.boxSelectMode,
        comments: this.comments,
        draftPopover: this.draftPopover,
        syncStatusText: this.syncStatusText,
        canSendMessage: this.canSendMessage,
        canUpdateContext: this.canUpdateContext,
        stageTopPx: this.getStageTopPx(),
        shouldMountPage: (pg) => this.shouldMountPage(pg),
        getPageBox: (pg) => this.computePageBox(pg),
        getBestCachedImage: (dk, pg) => this.getBestCachedImage(dk, pg),
        getHighlightsForPage: (pg) => this.getHighlightsForPage(pg),
        getThumb: (dk, pg) => this.thumbCache.get(`${dk}:${pg}`),
        getPageWords: (dk, pg) => this.pageWordsCache.get(`${dk}:${pg}`),
      });
    } else if ((!this.connected || this.isHostFileMode) && !this.errorMessage) {
      contentHtml = `<div style="flex:1;background:var(--canvas-bg);"></div>`;
    } else {
      contentHtml = renderHomeHtml({
        appState: this.appState,
        homeTab: this.homeTab,
        dirListing: this.dirListing,
        errorMessage: this.errorMessage,
        oversizedFileName: this.oversizedFileName,
      });
    }

    const effectiveLoadingMsg =
      this.loadingText || (!this.connected && !this.errorMessage ? '正在准备预览…' : '');
    const loadingHtml = effectiveLoadingMsg
      ? renderLoadingOverlayHtml(
          effectiveLoadingMsg,
          this.inferLoadingKind(effectiveLoadingMsg),
          this.screen === 'viewer' && Boolean(this.doc),
        )
      : '';

    const toastHtml = this.toastText
      ? `<div class="toast${this.toastIsError ? ' error' : ''}" role="status">${esc(this.toastText)}</div>`
      : '';

    this.root.innerHTML = `<div class="root-shell">${contentHtml}${loadingHtml}${toastHtml}</div>`;
    this.wireDomEvents();

    if (savedScroll) {
      const nextStage = this.root.querySelector<HTMLElement>('#stage-container');
      if (nextStage) {
        if (savedScroll.mode === 'pixel') {
          nextStage.scrollLeft = savedScroll.left;
          nextStage.scrollTop = savedScroll.top;
        } else {
          nextStage.scrollLeft = Math.max(
            0,
            savedScroll.rx * nextStage.scrollWidth - nextStage.clientWidth / 2,
          );
          nextStage.scrollTop = Math.max(
            0,
            savedScroll.ry * nextStage.scrollHeight - nextStage.clientHeight / 2,
          );
        }
      }
    }
    if (savedDrawerTop > 0) {
      const nextDrawer = this.root.querySelector<HTMLElement>('#drawer-scroll-content');
      if (nextDrawer) nextDrawer.scrollTop = savedDrawerTop;
    }
    if (restoreSearchFocus) {
      const nextSearch = this.root.querySelector<HTMLInputElement>('#search-input');
      if (nextSearch) {
        nextSearch.focus();
        nextSearch.setSelectionRange(restoreSearchFocus.start, restoreSearchFocus.end);
      }
    }
    if (this.draftPopover) {
      this.repositionDraftPopoverFromDom();
    }
    if (restoreDraftFocus) {
      const nextDraft = this.root.querySelector<HTMLTextAreaElement>(
        '#comment-draft-input',
      );
      if (nextDraft) {
        nextDraft.focus({ preventScroll: true });
        nextDraft.setSelectionRange(
          restoreDraftFocus.start,
          restoreDraftFocus.end,
          restoreDraftFocus.dir,
        );
        nextDraft.scrollTop = restoreDraftFocus.scrollTop;
      }
    }

    if (this.screen === 'viewer' && this.doc) {
      if (this.viewMode === 'scroll' && !opts.skipScrollObserver) {
        this.setupScrollObserver();
      }
      if (this.drawerOpen && this.drawerTab === 'thumbs') this.setupThumbObserver();
      if (this.notesOpen && this.hasAnySpeakerNotes()) {
        void this.loadPageText(this.currentPage);
      }
    }
  }

  // ---------- Event Wiring ----------
  private wireDomEvents(): void {
    // Home View Events
    this.root
      .querySelector('#home-engine-select')
      ?.addEventListener('change', async (e) => {
        const val = (e.target as HTMLSelectElement).value;
        try {
          const res = await this.rpc.callTool<{ state?: AppStateData }>(
            'app_set_engine',
            { engine_mode: val },
            { priority: 'high' },
          );
          if (res.state) this.appState = res.state;
          if (!res.ok) {
            this.showToast(res.error || '更新默认转换引擎失败', true);
            if (this.screen === 'home') this.render();
            return;
          }
          this.showToast('已更新默认转换引擎');
        } catch (err) {
          this.showToast(
            err instanceof Error ? err.message : '更新默认转换引擎失败',
            true,
          );
          if (this.screen === 'home') this.render();
        }
      });

    this.root.querySelector('#btn-dismiss-err')?.addEventListener('click', () => {
      this.errorMessage = '';
      this.oversizedFileName = '';
      this.render();
    });

    this.root
      .querySelector('#btn-pick-oversized')
      ?.addEventListener('click', () => void this.pickLocalFile());
    this.root
      .querySelector('#btn-pick-native')
      ?.addEventListener('click', () => void this.pickLocalFile());

    this.root.querySelector('#btn-pick-upload')?.addEventListener('click', () => {
      this.root.querySelector<HTMLInputElement>('#hidden-file-input')?.click();
    });

    this.root
      .querySelector<HTMLInputElement>('#hidden-file-input')
      ?.addEventListener('change', (e) => {
        const file = (e.target as HTMLInputElement).files?.[0];
        if (file) void this.openUploadedFile(file);
      });

    const pathInput = this.root.querySelector<HTMLInputElement>('#path-input');
    this.root.querySelector('#btn-open-path')?.addEventListener('click', () => {
      if (pathInput?.value) void this.openFilePath(pathInput.value);
    });
    pathInput?.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' && !e.isComposing && pathInput.value) {
        void this.openFilePath(pathInput.value);
      }
    });

    this.root.querySelectorAll<HTMLElement>('[data-home-tab]').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.homeTab = btn.dataset.homeTab as HomeTab;
        this.render();
        if (this.homeTab === 'browse' && !this.dirListing) {
          void this.browseDirectory(this.appState?.quick_folders?.[0]?.path || '');
        }
      });
    });

    this.root.querySelectorAll<HTMLElement>('[data-open-path]').forEach((el) => {
      const openIt = (e: Event) => {
        if ((e.target as HTMLElement).closest('.btn-remove-recent')) return;
        const p = el.dataset.openPath;
        if (p) void this.openFilePath(p);
      };
      el.addEventListener('click', openIt);
      el.addEventListener('keydown', (e) => {
        if ((e.key === 'Enter' || e.key === ' ') && !e.isComposing) {
          e.preventDefault();
          openIt(e);
        }
      });
    });

    this.root.querySelectorAll<HTMLElement>('[data-remove-path]').forEach((el) => {
      el.addEventListener('click', async (e) => {
        e.stopPropagation();
        const p = el.dataset.removePath;
        if (!p) return;
        try {
          const res = await this.rpc.callTool<{
            recent_files?: AppStateData['recent_files'];
          }>('app_remove_recent', { file_path: p }, { priority: 'high' });
          if (!res.ok) {
            this.showToast(res.error || '移除记录失败', true);
            return;
          }
          if (this.appState && res.recent_files) {
            this.appState.recent_files = res.recent_files;
            if (this.screen === 'home') this.render();
          }
        } catch (err) {
          this.showToast(
            err instanceof Error ? err.message : '移除记录失败',
            true,
          );
        }
      });
    });

    this.root.querySelectorAll<HTMLElement>('[data-dir-path]').forEach((el) => {
      el.addEventListener('click', () => {
        void this.browseDirectory(el.dataset.dirPath || '');
      });
    });

    // Viewer Toolbar Events
    this.root.querySelector('#btn-go-home')?.addEventListener('click', () => {
      this.openSeq++;
      this.screen = 'home';
      this.doc = null;
      this.comments = [];
      this.notesOpen = false;
      this.draftPopover = null;
      this.boxSelectMode = false;
      this.source = { kind: 'none' };
      this.activeHostFileUri = '';
      this.failedHostFileUri = '';
      void this.clearModelContextIfAttached();
      void this.refreshState().then(() => {
        if (this.screen === 'home') this.render();
      });
      this.render();
    });

    this.root.querySelector('#btn-toggle-drawer')?.addEventListener('click', () => {
      this.drawerOpen = !this.drawerOpen;
      this.render({ preserveScroll: 'ratio' });
    });

    this.root.querySelector('#btn-toggle-search')?.addEventListener('click', () => {
      this.searchOpen = !this.searchOpen;
      if (!this.searchOpen) {
        this.searchQuery = '';
        this.searchResult = null;
      }
      this.render({ preserveScroll: 'ratio' });
      this.scheduleStageGeometryCorrection();
      if (this.searchOpen) {
        requestAnimationFrame(() =>
          this.root.querySelector<HTMLInputElement>('#search-input')?.focus(),
        );
      }
    });

    this.root.querySelector('#btn-toggle-viewmode')?.addEventListener('click', () => {
      this.viewMode = this.viewMode === 'single' ? 'scroll' : 'single';
      this.intersectingPages.clear();
      this.zoomMode =
        this.viewMode === 'single'
          ? 'fit'
          : this.doc?.file_type === 'word'
            ? 'fit-width'
            : 'fit';
      this.zoomScale = 1.0;
      const deferScrollObserver =
        this.viewMode === 'scroll' && this.currentPage > 1;
      this.render({
        preserveScroll: false,
        skipScrollObserver: deferScrollObserver,
      });
      if (this.viewMode === 'single') {
        void this.ensurePageRendered(this.currentPage, 'high');
        void this.ensurePageWordsLoaded(this.currentPage);
        this.prefetchAdjacent(this.currentPage);
      } else if (deferScrollObserver) {
        this.scrollToPage(this.currentPage, 'auto');
        this.setupScrollObserver();
        void this.ensurePageRendered(this.currentPage, 'high');
        void this.ensurePageWordsLoaded(this.currentPage);
      }
    });

    this.root.querySelector('#btn-reconvert')?.addEventListener('click', () => {
      if (!this.doc) return;
      const engineMode = this.doc.engine_requested || '';
      if (this.source.kind === 'host_file') {
        void this.openHostFile(this.source.ref, {
          engineMode,
          forceReconvert: true,
          page: this.currentPage,
        });
        return;
      }
      if (this.source.kind === 'disk') {
        void this.openFilePath(this.source.path, {
          engineMode,
          forceReconvert: true,
          page: this.currentPage,
        });
        return;
      }
      this.showToast('拖入的临时副本请重新拖入文件或从本地路径打开以重渲染');
    });

    // Search bar events (with IME & live sync)
    const searchInput = this.root.querySelector<HTMLInputElement>('#search-input');
    searchInput?.addEventListener('input', () => {
      this.searchQuery = searchInput.value;
    });
    searchInput?.addEventListener('keydown', (e) => {
      if (e.isComposing) return;
      if (e.key === 'Enter') {
        e.preventDefault();
        if (
          this.searchResult &&
          searchInput.value.trim() === this.searchResult.query &&
          this.searchResult.results.length > 0
        ) {
          this.stepSearchResult(e.shiftKey ? -1 : 1);
        } else {
          void this.runSearch(searchInput.value, true);
        }
      }
    });
    this.root
      .querySelector('#btn-search-prev')
      ?.addEventListener('click', () => this.stepSearchResult(-1));
    this.root
      .querySelector('#btn-search-next')
      ?.addEventListener('click', () => this.stepSearchResult(1));
    this.root.querySelector('#btn-search-close')?.addEventListener('click', () => {
      this.searchOpen = false;
      this.searchQuery = '';
      this.searchResult = null;
      this.render({ preserveScroll: 'ratio' });
      this.scheduleStageGeometryCorrection();
    });

    // Drawer events
    this.root.querySelectorAll<HTMLElement>('[data-drawer-tab]').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.drawerTab = btn.dataset.drawerTab as DrawerTab;
        this.render({ preserveScroll: 'pixel' });
      });
    });

    this.root
      .querySelectorAll<HTMLElement>('.thumb-card, .outline-item, .search-hit-item')
      .forEach((el) => {
        el.addEventListener('click', () => {
          const p = Number(el.dataset.page);
          if (!p) return;
          const isSearchHit = el.dataset.hitIdx !== undefined;
          if (isSearchHit) {
            const hi = Number(el.dataset.hitIdx);
            if (!Number.isNaN(hi)) this.activeSearchHitIdx = hi;
          }
          const shouldCloseDrawer = window.innerWidth < 720 && this.drawerOpen;
          if (shouldCloseDrawer) {
            this.drawerOpen = false;
            if (this.viewMode === 'scroll') {
              this.currentPage = p;
              this.render({ preserveScroll: 'pixel', skipScrollObserver: isSearchHit });
              if (isSearchHit) {
                this.scrollToPage(p, 'auto');
                this.setupScrollObserver();
                void this.ensurePageRendered(p, 'high');
                void this.ensurePageWordsLoaded(p);
              } else {
                requestAnimationFrame(() => {
                  this.scrollToPage(p, 'smooth');
                  void this.ensurePageRendered(p, 'high');
                  void this.ensurePageWordsLoaded(p);
                });
              }
              return;
            }
          }
          if (isSearchHit && this.viewMode === 'scroll') {
            this.updateActiveSearchHitIndicators();
          }
          this.goToPage(p, !isSearchHit);
        });
      });

    // Stage: Ctrl+Wheel zoom, Pointer Events box-select (Shift+drag 4px threshold), drag-to-pan
    const stageEl = this.root.querySelector<HTMLElement>('#stage-container');
    if (stageEl) {
      stageEl.addEventListener(
        'wheel',
        (e) => {
          const we = e as WheelEvent;
          if (!we.ctrlKey) return;
          we.preventDefault();
          this.adjustZoom(we.deltaY < 0 ? 0.15 : -0.15, true);
        },
        { passive: false },
      );

      let panning = false;
      let startX = 0;
      let startY = 0;
      let startLeft = 0;
      let startTop = 0;

      const updateCanPan = () => {
        const overflow =
          stageEl.scrollWidth > stageEl.clientWidth + 4 ||
          stageEl.scrollHeight > stageEl.clientHeight + 4;
        stageEl.classList.toggle(
          'can-pan',
          !this.boxSelectMode &&
            overflow &&
            (this.zoomMode === 'custom' || this.zoomMode === 'fit-height'),
        );
      };
      requestAnimationFrame(updateCanPan);

      stageEl.addEventListener('pointerdown', (e) => {
        if (e.button !== 0) return;
        const targetEl = e.target as HTMLElement;
        if (targetEl.closest('.comment-box')) return;

        const card = targetEl.closest<HTMLElement>('.page-card');
        const canAnnotate = this.canUpdateContext || this.canSendMessage;
        if (card && canAnnotate && (this.boxSelectMode || e.shiftKey)) {
          const pageNum = Number(card.dataset.page);
          if (!pageNum) return;

          const immediateCapture = this.boxSelectMode;
          const downClientX = e.clientX;
          const downClientY = e.clientY;
          const rect = card.getBoundingClientRect();
          const startNx = Math.max(0, Math.min(1, (e.clientX - rect.left) / rect.width));
          const startNy = Math.max(0, Math.min(1, (e.clientY - rect.top) / rect.height));
          let curNx = startNx;
          let curNy = startNy;
          let started = immediateCapture;
          let marquee: HTMLDivElement | null = null;

          const startMarquee = () => {
            started = true;
            this.isBoxDragging = true;
            stageEl.classList.add('box-dragging');
            marquee = document.createElement('div');
            marquee.className = 'marquee-box';
            card.appendChild(marquee);
            try {
              card.setPointerCapture(e.pointerId);
            } catch {
              // ignore
            }
          };

          if (immediateCapture) {
            e.preventDefault();
            startMarquee();
          }

          const updateMarquee = () => {
            if (!marquee) return;
            const x0 = Math.min(startNx, curNx);
            const y0 = Math.min(startNy, curNy);
            const x1 = Math.max(startNx, curNx);
            const y1 = Math.max(startNy, curNy);
            marquee.style.left = `${(x0 * 100).toFixed(3)}%`;
            marquee.style.top = `${(y0 * 100).toFixed(3)}%`;
            marquee.style.width = `${((x1 - x0) * 100).toFixed(3)}%`;
            marquee.style.height = `${((y1 - y0) * 100).toFixed(3)}%`;
          };

          const cleanup = () => {
            window.removeEventListener('pointermove', onMove);
            window.removeEventListener('pointerup', onUp);
            window.removeEventListener('pointercancel', onCancel);
            try {
              if (card.hasPointerCapture(e.pointerId)) {
                card.releasePointerCapture(e.pointerId);
              }
            } catch {
              // ignore
            }
            marquee?.remove();
            marquee = null;
            stageEl.classList.remove('box-dragging');
            this.isBoxDragging = false;
            this.dragCleanup = null;
          };

          const onMove = (ev: PointerEvent) => {
            if (!started) {
              const dist = Math.hypot(ev.clientX - downClientX, ev.clientY - downClientY);
              if (dist < 4) return;
              window.getSelection()?.removeAllRanges();
              startMarquee();
            }
            ev.preventDefault();
            curNx = Math.max(0, Math.min(1, (ev.clientX - rect.left) / rect.width));
            curNy = Math.max(0, Math.min(1, (ev.clientY - rect.top) / rect.height));
            updateMarquee();
          };

          const onCancel = () => cleanup();

          const onUp = () => {
            const wasStarted = started;
            const x0 = Math.min(startNx, curNx);
            const y0 = Math.min(startNy, curNy);
            const x1 = Math.max(startNx, curNx);
            const y1 = Math.max(startNy, curNy);
            cleanup();
            if (!wasStarted) return;

            const pxW = (x1 - x0) * rect.width;
            const pxH = (y1 - y0) * rect.height;
            if (pxW < 10 || pxH < 10) return;

            const anchorX = rect.left + ((x0 + x1) / 2) * rect.width;
            const anchorY = rect.top + y1 * rect.height;
            void this.startDraftFromBox(pageNum, [x0, y0, x1, y1], anchorX, anchorY);
          };

          this.dragCleanup = cleanup;
          window.addEventListener('pointermove', onMove);
          window.addEventListener('pointerup', onUp);
          window.addEventListener('pointercancel', onCancel);
          return;
        }

        if (!stageEl.classList.contains('can-pan')) return;
        if (targetEl.closest('.text-span')) return;
        panning = true;
        startX = e.clientX;
        startY = e.clientY;
        startLeft = stageEl.scrollLeft;
        startTop = stageEl.scrollTop;
        stageEl.classList.add('is-panning');
      });

      const stopPan = () => {
        if (!panning) return;
        panning = false;
        stageEl.classList.remove('is-panning');
      };

      stageEl.addEventListener('pointermove', (e) => {
        if (!panning) return;
        stageEl.scrollLeft = startLeft - (e.clientX - startX);
        stageEl.scrollTop = startTop - (e.clientY - startY);
      });
      stageEl.addEventListener('pointerup', stopPan);
      stageEl.addEventListener('pointercancel', stopPan);
      stageEl.addEventListener('mouseleave', stopPan);

      stageEl.addEventListener('dblclick', (e) => {
        if (this.boxSelectMode) return;
        const target = e.target as HTMLElement;
        if (target.closest('.comment-box') || target.closest('.text-span')) return;
        if (target.closest('.page-card')) this.toggleFitMode();
      });
    }

    // Existing comment boxes on pages
    this.root
      .querySelectorAll<HTMLElement>('.comment-box[data-comment-id]')
      .forEach((el) => {
        el.addEventListener('click', (e) => {
          e.stopPropagation();
          const cid = el.dataset.commentId;
          if (!cid) return;
          const r = el.getBoundingClientRect();
          this.openExistingCommentPopover(cid, r.left + r.width / 2, r.bottom);
        });
      });

    // Floating Comment Popover events
    const draftTa = this.root.querySelector<HTMLTextAreaElement>('#comment-draft-input');
    const syncDraftInputUi = () => {
      if (!draftTa) return;
      if (this.draftPopover) this.draftPopover.comment = draftTa.value;
      draftTa.style.height = 'auto';
      draftTa.style.height = `${Math.min(132, Math.max(38, draftTa.scrollHeight))}px`;
      const primaryBtn = this.root.querySelector<HTMLElement>('.cp-pill-primary');
      if (primaryBtn) primaryBtn.classList.toggle('soft', draftTa.value.trim().length === 0);
    };
    if (draftTa) {
      if (draftTa.value.length > 0) syncDraftInputUi();
      requestAnimationFrame(syncDraftInputUi);
      draftTa.addEventListener('input', syncDraftInputUi);
      draftTa.addEventListener('keydown', (e) => {
        if (e.isComposing) return;
        if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
          e.preventDefault();
          void this.commitDraftPopover(this.canSendMessage);
        } else if (e.key === 'Enter' && !e.shiftKey) {
          e.preventDefault();
          void this.commitDraftPopover(!this.canUpdateContext && this.canSendMessage);
        }
      });
    }

    this.root.querySelector('#cp-btn-cancel')?.addEventListener('click', () => {
      this.draftPopover = null;
      this.render({ preserveScroll: 'pixel' });
    });
    this.root
      .querySelector('#cp-btn-save')
      ?.addEventListener('click', () => void this.commitDraftPopover(false));
    this.root
      .querySelector('#cp-btn-send')
      ?.addEventListener('click', () => void this.commitDraftPopover(true));
    this.root.querySelector('#cp-btn-delete')?.addEventListener('click', () => {
      if (this.draftPopover?.editId) void this.deleteComment(this.draftPopover.editId);
    });

    // Comments drawer list actions
    this.root
      .querySelector('#btn-send-all-comments')
      ?.addEventListener('click', async () => {
        if (this.isCommittingDraft) return;
        const batch = [...this.comments];
        if (batch.length === 0) return;
        this.isCommittingDraft = true;
        try {
          const sent = await this.sendCommentsToChat(batch);
          if (!sent) return;
          this.comments = [];
          this.draftPopover = null;
          this.boxSelectMode = false;
          if (this.drawerTab === 'comments') this.drawerTab = 'thumbs';
          this.render({ preserveScroll: 'pixel' });
          await this.persistComments();
          await this.syncCommentsToModelContext();
          this.boostWatchWindow(180_000);
        } finally {
          this.isCommittingDraft = false;
        }
      });

    this.root
      .querySelector('#btn-clear-all-comments')
      ?.addEventListener('click', () => void this.clearAllComments());

    this.root.querySelectorAll<HTMLElement>('[data-del-comment]').forEach((el) => {
      el.addEventListener('click', (e) => {
        e.stopPropagation();
        const cid = el.dataset.delComment;
        if (cid) void this.deleteComment(cid);
      });
    });

    this.root.querySelectorAll<HTMLElement>('[data-jump-comment]').forEach((el) => {
      const jump = (e: Event) => {
        if ((e.target as HTMLElement).closest('.btn-del-comment')) return;
        const cid = el.dataset.jumpComment;
        const p = Number(el.dataset.page);
        const closeOverlay = window.innerWidth < 720 && this.drawerOpen;
        if (closeOverlay) this.drawerOpen = false;

        if (this.viewMode === 'scroll') {
          if (p) this.currentPage = p;
          if (closeOverlay) {
            this.render({ preserveScroll: 'pixel' });
          } else {
            this.updateActivePageIndicators();
            this.reconcileMountedScrollPages();
          }
          if (p) {
            // Use synchronous 'auto' scroll so boxEl rect is immediately accurate on-screen!
            this.scrollToPage(p, 'auto');
            void this.ensurePageRendered(p, 'high');
            void this.ensurePageWordsLoaded(p);
          }
        } else if (p) {
          this.goToPage(p, false);
        }

        if (cid) {
          requestAnimationFrame(() => {
            const boxEl = this.root.querySelector<HTMLElement>(
              `.comment-box[data-comment-id="${cssEscape(cid)}"]`,
            );
            if (boxEl) {
              boxEl.scrollIntoView({
                behavior: 'auto',
                block: 'center',
                inline: 'center',
              });
              const r = boxEl.getBoundingClientRect();
              this.openExistingCommentPopover(cid, r.left + r.width / 2, r.bottom);
            }
          });
        }
      };
      el.addEventListener('click', jump);
      el.addEventListener('keydown', (e) => {
        if ((e.key === 'Enter' || e.key === ' ') && !e.isComposing) {
          e.preventDefault();
          jump(e);
        }
      });
    });

    // Zoom & page pill events (only commit when value actually changed & not cancelled by Esc)
    const zoomInput = this.root.querySelector<HTMLInputElement>('#zoom-pct-input');
    if (zoomInput) {
      let zoomStartVal = '';
      let zoomCancelled = false;
      const commitZoomInput = () => {
        if (zoomCancelled) {
          zoomCancelled = false;
          zoomInput.value = `${this.getCurrentZoomPercent()}%`;
          return;
        }
        const trimmed = zoomInput.value.replace(/[^0-9]/g, '');
        if (!trimmed || trimmed === zoomStartVal) {
          zoomInput.value = `${this.getCurrentZoomPercent()}%`;
          return;
        }
        const num = parseInt(trimmed, 10);
        if (!Number.isNaN(num) && num >= 25 && num <= 400) {
          this.setZoomPercent(num);
        } else {
          zoomInput.value = `${this.getCurrentZoomPercent()}%`;
        }
      };
      zoomInput.addEventListener('focus', () => {
        zoomCancelled = false;
        zoomStartVal = String(this.getCurrentZoomPercent());
        zoomInput.value = zoomStartVal;
        zoomInput.select();
      });
      zoomInput.addEventListener('keydown', (e) => {
        if (e.isComposing) return;
        if (e.key === 'Enter') {
          e.preventDefault();
          commitZoomInput();
          zoomInput.blur();
        } else if (e.key === 'Escape') {
          e.preventDefault();
          e.stopPropagation();
          zoomCancelled = true;
          zoomInput.value = `${this.getCurrentZoomPercent()}%`;
          zoomInput.blur();
        }
      });
      zoomInput.addEventListener('blur', commitZoomInput);
    }

    this.root
      .querySelector('#btn-prev-page')
      ?.addEventListener('click', () => this.goToPage(this.currentPage - 1));
    this.root
      .querySelector('#btn-next-page')
      ?.addEventListener('click', () => this.goToPage(this.currentPage + 1));
    this.root
      .querySelector('#btn-float-prev')
      ?.addEventListener('click', () => this.goToPage(this.currentPage - 1));
    this.root
      .querySelector('#btn-float-next')
      ?.addEventListener('click', () => this.goToPage(this.currentPage + 1));

    const pageInput = this.root.querySelector<HTMLInputElement>('#page-num-input');
    if (pageInput) {
      let pageStartVal = '';
      let pageCancelled = false;
      const commitPageInput = () => {
        if (!this.doc) return;
        if (pageCancelled) {
          pageCancelled = false;
          pageInput.value = String(this.currentPage);
          return;
        }
        const trimmed = pageInput.value.trim();
        if (!trimmed || trimmed === pageStartVal) {
          pageInput.value = String(this.currentPage);
          return;
        }
        const num = parseInt(trimmed, 10);
        if (!Number.isNaN(num) && num !== this.currentPage) {
          this.goToPage(num);
        } else {
          pageInput.value = String(this.currentPage);
        }
      };
      pageInput.addEventListener('focus', () => {
        pageCancelled = false;
        pageStartVal = String(this.currentPage);
        pageInput.select();
      });
      pageInput.addEventListener('keydown', (e) => {
        if (e.isComposing) return;
        if (e.key === 'Enter') {
          e.preventDefault();
          commitPageInput();
          pageInput.blur();
        } else if (e.key === 'Escape') {
          e.preventDefault();
          e.stopPropagation();
          pageCancelled = true;
          pageInput.value = String(this.currentPage);
          pageInput.blur();
        }
      });
      pageInput.addEventListener('blur', commitPageInput);
    }

    this.root
      .querySelector('#btn-zoom-out')
      ?.addEventListener('click', () => this.adjustZoom(-0.15));
    this.root
      .querySelector('#btn-zoom-in')
      ?.addEventListener('click', () => this.adjustZoom(0.15));
    this.root
      .querySelector('#btn-zoom-fit')
      ?.addEventListener('click', () => this.toggleFitMode());

    // Speaker notes sheet (PPT only)
    this.root.querySelector('#btn-toggle-notes')?.addEventListener('click', () => {
      this.notesOpen = !this.notesOpen;
      this.render({ preserveScroll: 'ratio' });
      this.scheduleStageGeometryCorrection();
    });
    this.root.querySelector('#btn-close-notes')?.addEventListener('click', () => {
      this.notesOpen = false;
      this.render({ preserveScroll: 'ratio' });
      this.scheduleStageGeometryCorrection();
    });
    this.root
      .querySelector('#btn-copy-drawer-text')
      ?.addEventListener('click', async () => {
        if (!this.doc) return;
        const data = await this.loadPageText(this.currentPage);
        if (!data?.notes?.trim()) {
          this.showToast('当前页没有演讲者备注');
          return;
        }
        await this.copyText(data.notes);
      });

    // Pen box-select & comments trigger
    this.root.querySelector('#btn-box-select')?.addEventListener('click', () => {
      this.boxSelectMode = !this.boxSelectMode;
      if (!this.boxSelectMode) {
        this.draftPopover = null;
      } else {
        this.showToast('请在页面上拖拽框选区域写评论（按 Esc 退出）');
      }
      this.render({ preserveScroll: 'pixel' });
    });

    this.root.querySelector('#btn-open-comments')?.addEventListener('click', () => {
      if (this.drawerOpen && this.drawerTab === 'comments') {
        this.drawerOpen = false;
      } else {
        this.drawerOpen = true;
        this.drawerTab = 'comments';
      }
      this.render({ preserveScroll: 'ratio' });
    });
  }

  private async copyText(text: string): Promise<void> {
    if (!text.trim()) {
      this.showToast('当前页没有可复制的文本');
      return;
    }
    try {
      await navigator.clipboard.writeText(text);
      this.showToast('已复制到剪贴板');
    } catch {
      const ta = document.createElement('textarea');
      ta.value = text;
      ta.style.position = 'fixed';
      ta.style.opacity = '0';
      document.body.appendChild(ta);
      ta.select();
      document.execCommand('copy');
      ta.remove();
      this.showToast('已复制到剪贴板');
    }
  }
}

const mount = document.getElementById('app');
if (mount) {
  const controller = new OfficePreviewController(mount);
  void controller.init();
}
