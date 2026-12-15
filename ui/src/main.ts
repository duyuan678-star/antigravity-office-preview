import './style.css';
import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from '@modelcontextprotocol/ext-apps';

interface FileEntry {
  path: string;
  name: string;
  ext: string;
  kind: 'slides' | 'document' | 'pdf';
  size: number;
  mtime: number;
}

interface SubdirEntry {
  name: string;
  path: string;
}

interface ListingPayload {
  directory: string;
  parentDir: string | null;
  subdirs: SubdirEntry[];
  files: FileEntry[];
  recentFiles: FileEntry[];
  activePath?: string | null;
  initialPage?: number;
}

interface PageDim {
  index: number;
  width: number;
  height: number;
}

interface OutlineItem {
  level: number;
  title: string;
  page: number;
}

interface DocumentMeta {
  path: string;
  name: string;
  ext: string;
  kind: 'slides' | 'document' | 'pdf';
  pageCount: number;
  pages: PageDim[];
  outline: OutlineItem[];
  cached: boolean;
  convertMs: number;
  partial?: boolean;
  estimatedTotalPages?: number;
  firstPage?: RenderedPage;
}

interface PrepareStatusPayload {
  ready: boolean;
  partial?: boolean;
  estimatedTotalPages?: number | null;
  pageCount?: number;
  pages?: PageDim[];
  outline?: OutlineItem[];
  error?: string;
}

interface RenderedPage {
  path: string;
  page: number;
  pageCount: number;
  quality: 'view' | 'hd';
  width: number;
  height: number;
  bytes: number;
  dataUrl: string;
  text: string;
}

interface SearchMatch {
  page: number;
  snippet: string;
}

interface BBox {
  x: number;
  y: number;
  w: number;
  h: number;
}

interface SelectionState extends BBox {
  page: number;
}

interface CropRegionResult {
  cropId: string;
  resourceUri: string;
  imagePath: string;
  fullPageCropId: string;
  fullPageResourceUri: string;
  fullPageImagePath: string;
  fullPageBytes: number;
  path: string;
  name: string;
  page: number;
  pageCount: number;
  bbox: BBox;
  width: number;
  height: number;
  bytes: number;
  croppedText: string;
}

interface PendingRegion {
  cropId: string;
  resourceUri: string;
  imagePath: string;
  fullPageCropId: string;
  fullPageResourceUri: string;
  fullPageImagePath: string;
  docName: string;
  docPath: string;
  page: number;
  pageCount: number;
  bbox: BBox;
  croppedText: string;
  note: string;
}

type DrawerTab = 'files' | 'thumbs' | 'search';
type ViewMode = 'single' | 'scroll';
type ZoomMode = 'fit-page' | 'fit-width' | 'custom';

const app = new App({ name: 'Office Preview', version: '1.0.0' }, {});

const state = {
  directory: '',
  parentDir: null as string | null,
  subdirs: [] as SubdirEntry[],
  files: [] as FileEntry[],
  recentFiles: [] as FileEntry[],

  drawerOpen: true,
  drawerTab: 'files' as DrawerTab,

  doc: null as DocumentMeta | null,
  loadingDoc: false,
  docError: null as string | null,

  viewMode: 'scroll' as ViewMode,
  currentPage: 1,
  quality: 'view' as 'view' | 'hd',
  zoomMode: 'fit-width' as ZoomMode,
  customZoom: 1,

  pageCache: new Map<string, RenderedPage>(),
  thumbCache: new Map<number, string>(),
  thumbLoadingBatches: new Set<number>(),

  searchQuery: '',
  searchMatches: [] as SearchMatch[],
  searching: false,

  toastTimer: 0 as number | undefined,
  activeRequestToken: 0,

  displayNameOverride: null as string | null,
  externalPathOverride: null as string | null,
  handledResourceUri: null as string | null,
  fallbackCandidates: [] as FileEntry[],
  fallbackReason: null as string | null,
  docPartial: false,
  estimatedTotalPages: null as number | null,
  selectMode: false,
  activeSelection: null as SelectionState | null,
  pendingRegions: [] as PendingRegion[],
  submittingCrop: false,
};

let fileFallbackTimer: number | undefined;
let partialPollTimer: number | undefined;

let scrollObserver: IntersectionObserver | null = null;
const activeSlotFetches = new Set<number>();
const pendingSlotQueue: number[] = [];
let inFlightSlotCount = 0;

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function pageKey(path: string, page: number, quality: 'view' | 'hd'): string {
  return `${path}::${quality}::${page}`;
}

function cacheSetPage(key: string, value: RenderedPage): void {
  if (state.pageCache.size >= 40) {
    const firstKey = state.pageCache.keys().next().value;
    if (firstKey !== undefined) state.pageCache.delete(firstKey);
  }
  state.pageCache.set(key, value);
}

async function callServer<T>(name: string, args: Record<string, unknown>): Promise<T> {
  const result = await app.callServerTool({ name, arguments: args });
  if (result.isError) {
    const msg =
      (result.structuredContent as { error?: string } | undefined)?.error ||
      result.content?.map((c) => ('text' in c ? c.text : '')).join('\n') ||
      `Tool ${name} failed`;
    throw new Error(msg);
  }
  return (result.structuredContent ?? {}) as T;
}

function showToast(text: string): void {
  let el = document.getElementById('toast-el');
  if (!el) {
    el = document.createElement('div');
    el.id = 'toast-el';
    el.className = 'toast';
    document.body.appendChild(el);
  }
  el.textContent = text;
  el.style.display = 'block';
  if (state.toastTimer) window.clearTimeout(state.toastTimer);
  state.toastTimer = window.setTimeout(() => {
    if (el) el.style.display = 'none';
  }, 2400);
}

function disconnectScrollObserver(): void {
  if (scrollObserver) {
    scrollObserver.disconnect();
    scrollObserver = null;
  }
  activeSlotFetches.clear();
  pendingSlotQueue.length = 0;
  inFlightSlotCount = 0;
}

// ---------------------------------------------------------------------------
// Data operations
// ---------------------------------------------------------------------------
async function browseDirectory(dir?: string): Promise<void> {
  try {
    const data = await callServer<ListingPayload>('app_list_files', {
      directory: dir || null,
    });
    state.directory = data.directory;
    state.parentDir = data.parentDir;
    state.subdirs = data.subdirs || [];
    state.files = data.files || [];
    state.recentFiles = data.recentFiles || [];
    render();
  } catch (err) {
    showToast(err instanceof Error ? err.message : String(err));
  }
}

function stopPartialPolling(): void {
  if (partialPollTimer) {
    window.clearTimeout(partialPollTimer);
    partialPollTimer = undefined;
  }
}

function startPartialPolling(docPath: string, token: number): void {
  stopPartialPolling();
  partialPollTimer = window.setTimeout(async () => {
    if (token !== state.activeRequestToken || state.doc?.path !== docPath) return;
    try {
      const status = await callServer<PrepareStatusPayload>('app_prepare_status', {
        path: docPath,
      });
      if (token !== state.activeRequestToken || state.doc?.path !== docPath) return;

      if (status.error) {
        state.docPartial = false;
        renderToolbarOnly();
        showToast(status.error);
        return;
      }

      if (status.ready && status.pages && typeof status.pageCount === 'number') {
        const prevCount = state.doc.pageCount;
        state.doc = {
          ...state.doc,
          pageCount: status.pageCount,
          pages: status.pages,
          outline: status.outline ?? state.doc.outline,
          partial: false,
        };
        state.docPartial = false;
        state.estimatedTotalPages = null;

        if (state.viewMode === 'scroll') {
          appendScrollSlots(status.pages.slice(prevCount));
        } else if (state.viewMode === 'single') {
          const nextP = state.currentPage + 1;
          if (nextP <= status.pageCount && !state.pageCache.has(pageKey(docPath, nextP, state.quality))) {
            void fetchPage(docPath, nextP, state.quality).catch(() => {});
          }
        }
        renderToolbarOnly();
        if (state.drawerOpen && (state.drawerTab === 'thumbs' || state.drawerTab === 'search')) {
          renderDrawerPanelOnly();
          if (state.drawerTab === 'thumbs') void loadThumbnailBatch(state.currentPage);
        }
        return;
      }

      if (typeof status.estimatedTotalPages === 'number') {
        state.estimatedTotalPages = status.estimatedTotalPages;
        renderToolbarOnly();
      }
      startPartialPolling(docPath, token);
    } catch {
      startPartialPolling(docPath, token);
    }
  }, 600);
}

async function openDocument(
  filePath: string,
  opts: {
    initialPage?: number;
    forceRefresh?: boolean;
    displayName?: string | null;
    externalPath?: string | null;
  } = {},
): Promise<void> {
  const token = ++state.activeRequestToken;
  stopPartialPolling();
  disconnectScrollObserver();
  state.loadingDoc = true;
  state.docError = null;
  state.docPartial = false;
  state.estimatedTotalPages = null;
  state.activeSelection = null;
  removePopoverAndBoxes();
  state.fallbackCandidates = [];
  state.fallbackReason = null;
  state.displayNameOverride = opts.displayName ?? null;
  state.externalPathOverride = opts.externalPath ?? null;
  if (opts.forceRefresh) {
    state.pageCache.clear();
    state.thumbCache.clear();
    state.thumbLoadingBatches.clear();
  } else if (state.doc?.path !== filePath) {
    state.thumbCache.clear();
    state.thumbLoadingBatches.clear();
    state.searchMatches = [];
    state.searchQuery = '';
  }
  render();

  try {
    const reqInitialPage = opts.initialPage ?? 1;
    const meta = await callServer<DocumentMeta>('app_prepare_document', {
      path: filePath,
      force_refresh: Boolean(opts.forceRefresh),
      initial_page: reqInitialPage,
    });
    if (token !== state.activeRequestToken) return;

    if (meta.firstPage) {
      cacheSetPage(
        pageKey(meta.path, meta.firstPage.page, meta.firstPage.quality),
        meta.firstPage,
      );
    }

    state.doc = meta;
    state.loadingDoc = false;
    state.docPartial = Boolean(meta.partial);
    state.estimatedTotalPages = meta.estimatedTotalPages ?? null;
    state.viewMode = 'scroll';
    state.zoomMode = 'fit-width';
    state.customZoom = 1;
    state.currentPage = Math.max(
      1,
      Math.min(reqInitialPage, Math.max(1, meta.pageCount)),
    );

    // Refresh listing directory in background so sidebar matches real file location
    const listingSource = opts.externalPath || filePath;
    if (!opts.displayName || opts.externalPath) {
      const parent = listingSource.replace(/[/\\][^/\\]+$/, '');
      if (parent && parent !== state.directory) {
        void browseDirectory(parent);
      }
    }

    render();
    if (state.currentPage > 1) {
      const targetPage = state.currentPage;
      requestAnimationFrame(() => {
        const slot = document.querySelector(`.page-slot[data-page="${targetPage}"]`);
        if (slot) slot.scrollIntoView({ block: 'start' });
      });
    }
    if (state.docPartial) {
      startPartialPolling(meta.path, token);
    } else if (state.drawerOpen && state.drawerTab === 'thumbs') {
      void loadThumbnailBatch(Math.floor((state.currentPage - 1) / 10) * 10 + 1);
    }
  } catch (err) {
    if (token !== state.activeRequestToken) return;
    state.loadingDoc = false;
    state.docError = err instanceof Error ? err.message : String(err);
    render();
  }
}

async function fetchPage(
  docPath: string,
  page: number,
  quality: 'view' | 'hd',
): Promise<RenderedPage> {
  const key = pageKey(docPath, page, quality);
  const cached = state.pageCache.get(key);
  if (cached) return cached;
  const rendered = await callServer<RenderedPage>('app_get_page', {
    path: docPath,
    page,
    quality,
  });
  cacheSetPage(key, rendered);
  return rendered;
}

async function ensureSinglePageLoaded(page: number): Promise<void> {
  if (!state.doc) return;
  const doc = state.doc;
  const quality = state.quality;
  try {
    await fetchPage(doc.path, page, quality);
    if (state.doc?.path === doc.path && state.currentPage === page) {
      updateViewportImageOnly();
    }
    // Prefetch adjacent pages silently once full PDF is ready
    if (!state.docPartial) {
      const neighbors = [page + 1, page - 1].filter(
        (p) => p >= 1 && p <= doc.pageCount,
      );
      for (const np of neighbors) {
        if (!state.pageCache.has(pageKey(doc.path, np, quality))) {
          void fetchPage(doc.path, np, quality).catch(() => {});
        }
      }
    }
  } catch (err) {
    state.docError = err instanceof Error ? err.message : String(err);
    render();
  }
}

async function loadThumbnailBatch(startPage: number): Promise<void> {
  if (!state.doc) return;
  const docPath = state.doc.path;
  const batchStart = Math.max(1, Math.floor((startPage - 1) / 10) * 10 + 1);
  if (state.thumbLoadingBatches.has(batchStart)) return;
  state.thumbLoadingBatches.add(batchStart);

  try {
    const res = await callServer<{
      path: string;
      thumbnails: { page: number; dataUrl: string }[];
    }>('app_get_thumbnails', {
      path: docPath,
      start: batchStart,
      count: 10,
    });
    if (state.doc?.path !== docPath) return;
    for (const t of res.thumbnails) {
      state.thumbCache.set(t.page, t.dataUrl);
    }
    if (state.drawerOpen && state.drawerTab === 'thumbs') {
      renderDrawerPanelOnly();
    }
  } catch {
    // Ignore transient thumbnail errors
  } finally {
    state.thumbLoadingBatches.delete(batchStart);
  }
}

async function runSearch(query: string): Promise<void> {
  if (!state.doc) return;
  state.searchQuery = query;
  if (!query.trim()) {
    state.searchMatches = [];
    renderDrawerPanelOnly();
    return;
  }
  state.searching = true;
  renderDrawerPanelOnly();
  try {
    const res = await callServer<{ matches: SearchMatch[] }>('app_search_document', {
      path: state.doc.path,
      query,
    });
    state.searchMatches = res.matches || [];
  } catch (err) {
    showToast(err instanceof Error ? err.message : String(err));
  } finally {
    state.searching = false;
    renderDrawerPanelOnly();
  }
}

function goToPage(page: number): void {
  if (!state.doc) return;
  const clamped = Math.max(1, Math.min(page, state.doc.pageCount));
  state.currentPage = clamped;

  if (state.viewMode === 'single') {
    renderToolbarOnly();
    updateViewportImageOnly();
    void ensureSinglePageLoaded(clamped);
    if (state.drawerOpen && state.drawerTab === 'thumbs') {
      renderDrawerPanelOnly();
    }
  } else {
    renderToolbarOnly();
    const slot = document.querySelector(`.page-slot[data-page="${clamped}"]`);
    if (slot) {
      slot.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }
  }
}

// ---------------------------------------------------------------------------
// Host context & rendering
// ---------------------------------------------------------------------------
function updateViewportImageOnly(): void {
  if (!state.doc || state.viewMode !== 'single') return;
  const stage = document.getElementById('single-stage');
  if (!stage) return;

  const cached = state.pageCache.get(
    pageKey(state.doc.path, state.currentPage, state.quality),
  );
  if (!cached) {
    stage.innerHTML =
      '<div class="center-state"><div class="spinner"></div><div>正在渲染第 ' +
      state.currentPage +
      ' 页…</div></div>';
    return;
  }

  const vp = document.getElementById('viewport');
  const vpW = (vp?.clientWidth || 720) - 36;
  const vpH = (vp?.clientHeight || 520) - 36;
  const imgW = cached.width || 960;
  const imgH = cached.height || 540;

  let displayW = imgW;
  let displayH = imgH;

  if (state.zoomMode === 'fit-page') {
    const scale = Math.min(vpW / imgW, vpH / imgH);
    displayW = Math.max(120, Math.round(imgW * scale));
    displayH = Math.max(90, Math.round(imgH * scale));
  } else if (state.zoomMode === 'fit-width') {
    const scale = vpW / imgW;
    displayW = Math.max(120, Math.round(imgW * scale));
    displayH = Math.max(90, Math.round(imgH * scale));
  } else {
    const baseScale = vpW / imgW;
    const scale = baseScale * state.customZoom;
    displayW = Math.max(120, Math.round(imgW * scale));
    displayH = Math.max(90, Math.round(imgH * scale));
  }

  stage.className =
    displayW > vpW + 4 || displayH > vpH + 4 ? 'single-stage zoomed' : 'single-stage';
  stage.innerHTML = '';
  const wrap = document.createElement('div');
  wrap.className = 'single-page-wrap';
  wrap.dataset.page = String(cached.page);
  const img = document.createElement('img');
  img.className = 'page-img';
  img.src = cached.dataUrl;
  img.alt = `Page ${cached.page}`;
  img.draggable = false;
  img.style.width = `${displayW}px`;
  img.style.height = `${displayH}px`;
  wrap.appendChild(img);
  stage.appendChild(wrap);
  renderSelectionOverlay();
}

function pumpSlotQueue(): void {
  if (!state.doc || state.viewMode !== 'scroll') return;
  const doc = state.doc;
  const quality = state.quality;

  while (inFlightSlotCount < 2 && pendingSlotQueue.length > 0) {
    const page = pendingSlotQueue.shift()!;
    const slot = document.querySelector<HTMLElement>(`.page-slot[data-page="${page}"]`);
    if (!slot || slot.dataset.loaded === '1') continue;

    inFlightSlotCount++;
    fetchPage(doc.path, page, quality)
      .then((rendered) => {
        if (state.doc?.path !== doc.path || state.viewMode !== 'scroll') return;
        const target = document.querySelector<HTMLElement>(
          `.page-slot[data-page="${page}"]`,
        );
        if (!target) return;
        target.dataset.loaded = '1';
        target.innerHTML = '';
        const img = document.createElement('img');
        img.src = rendered.dataUrl;
        img.alt = `Page ${page}`;
        img.draggable = false;
        target.appendChild(img);
        target.appendChild(makePageBadge(page, doc.pageCount));
        if (state.activeSelection?.page === page) {
          renderSelectionOverlay();
        }
      })
      .catch(() => {})
      .finally(() => {
        inFlightSlotCount = Math.max(0, inFlightSlotCount - 1);
        activeSlotFetches.delete(page);
        pumpSlotQueue();
      });
  }
}

function makePageBadge(page: number, total: number): HTMLElement {
  const badge = document.createElement('div');
  badge.className = 'page-badge';
  badge.textContent = `${page} / ${total}`;
  return badge;
}

function createScrollSlot(
  p: PageDim,
  targetW: number,
  docPath: string,
): HTMLElement {
  const ratio = p.height / Math.max(1, p.width);
  const slotW = targetW;
  const slotH = Math.max(100, Math.round(slotW * ratio));

  const slot = document.createElement('div');
  slot.className = 'page-slot';
  slot.dataset.page = String(p.index);
  slot.style.width = `${slotW}px`;
  slot.style.height = `${slotH}px`;

  const total = state.doc?.pageCount ?? p.index;
  const cached = state.pageCache.get(pageKey(docPath, p.index, state.quality));
  if (cached) {
    slot.dataset.loaded = '1';
    const img = document.createElement('img');
    img.src = cached.dataUrl;
    img.alt = `Page ${p.index}`;
    img.draggable = false;
    slot.appendChild(img);
    slot.appendChild(makePageBadge(p.index, total));
  } else {
    slot.innerHTML = `<span class="slot-loading">第 ${p.index} 页</span>`;
    slot.appendChild(makePageBadge(p.index, total));
  }
  return slot;
}

function getScrollTargetWidth(vp: HTMLElement): number {
  const vpW = Math.max(260, vp.clientWidth - 40);
  const scaleFactor = state.zoomMode === 'custom' ? state.customZoom : 1;
  return Math.round(
    Math.min(vpW * scaleFactor, state.zoomMode === 'custom' ? 2400 : 960),
  );
}

function appendScrollSlots(newPages: PageDim[]): void {
  if (!state.doc || state.viewMode !== 'scroll' || newPages.length === 0) return;
  const vp = document.getElementById('viewport');
  const stage = document.getElementById('scroll-stage');
  if (!vp || !stage) return;

  const total = state.doc.pageCount;
  stage.querySelectorAll<HTMLElement>('.page-slot').forEach((existing) => {
    const pNum = existing.dataset.page;
    const badge = existing.querySelector('.page-badge');
    if (pNum && badge) badge.textContent = `${pNum} / ${total}`;
  });

  const targetW = getScrollTargetWidth(vp);
  for (const p of newPages) {
    const slot = createScrollSlot(p, targetW, state.doc.path);
    stage.appendChild(slot);
    if (scrollObserver) scrollObserver.observe(slot);
  }
}

function setupScrollStage(): void {
  disconnectScrollObserver();
  if (!state.doc || state.viewMode !== 'scroll') return;

  const vp = document.getElementById('viewport');
  const stage = document.getElementById('scroll-stage');
  if (!vp || !stage) return;

  const targetW = getScrollTargetWidth(vp);
  stage.innerHTML = '';
  for (const p of state.doc.pages) {
    stage.appendChild(createScrollSlot(p, targetW, state.doc.path));
  }

  scrollObserver = new IntersectionObserver(
    (entries) => {
      for (const entry of entries) {
        if (!entry.isIntersecting) continue;
        const el = entry.target as HTMLElement;
        const page = Number(el.dataset.page);
        if (
          el.dataset.loaded !== '1' &&
          !activeSlotFetches.has(page)
        ) {
          activeSlotFetches.add(page);
          pendingSlotQueue.push(page);
          pumpSlotQueue();
        }
      }
    },
    { root: vp, rootMargin: '450px 0px' },
  );

  stage.querySelectorAll('.page-slot').forEach((el) => scrollObserver!.observe(el));

  // Track visible page on scroll
  vp.onscroll = () => {
    if (state.viewMode !== 'scroll' || !state.doc) return;
    const mid = vp.scrollTop + vp.clientHeight * 0.35;
    const slots = stage.querySelectorAll<HTMLElement>('.page-slot');
    for (const s of slots) {
      if (s.offsetTop + s.offsetHeight >= mid) {
        const p = Number(s.dataset.page);
        if (p && p !== state.currentPage) {
          state.currentPage = p;
          renderToolbarOnly();
        }
        break;
      }
    }
  };
}

function buildToolbarHTML(): string {
  const doc = state.doc;
  const zoomText =
    state.zoomMode === 'fit-page'
      ? '整页'
      : state.zoomMode === 'fit-width'
        ? '适宽'
        : `${Math.round(state.customZoom * 100)}%`;

  const caps = app.getHostCapabilities() as Record<string, unknown> | undefined;
  const canAttachContext = Boolean(caps?.updateModelContext);
  const canSendMessage = Boolean(caps?.message);
  const hasRegionFeature = canAttachContext || canSendMessage;

  const titleText = state.displayNameOverride || doc?.name || 'Office Preview';
  const titlePath = state.externalPathOverride || doc?.path || '';

  return `
    <div class="tb-group">
      <button class="btn btn-icon" id="btn-drawer" title="显示/隐藏侧栏">${state.drawerOpen ? '◧' : '☰'}</button>
    </div>
    <div class="tb-title">
      ${
        doc
          ? `<span class="badge badge-${doc.kind}">${doc.ext}</span>
             <span class="doc-name" title="${escapeAttr(titlePath)}">${escapeHtml(titleText)}</span>`
          : `<span class="doc-name">Office Preview</span>`
      }
    </div>
    ${
      doc
        ? `
      <div class="tb-group">
        <button class="btn ${state.viewMode === 'single' ? 'active' : ''}" id="btn-mode-single" title="单页幻灯片模式">单页</button>
        <button class="btn ${state.viewMode === 'scroll' ? 'active' : ''}" id="btn-mode-scroll" title="连续滚动阅读">连续</button>
      </div>
      <div class="tb-sep"></div>
      <div class="tb-group">
        <button class="btn btn-icon" id="btn-prev" ${state.currentPage <= 1 ? 'disabled' : ''} title="上一页">‹</button>
        <input class="page-input" id="input-page" type="number" min="1" max="${doc.pageCount}" value="${state.currentPage}" />
        <span class="page-total">/ ${state.docPartial && state.estimatedTotalPages ? `~${state.estimatedTotalPages}` : doc.pageCount}</span>
        <button class="btn btn-icon" id="btn-next" ${state.currentPage >= doc.pageCount ? 'disabled' : ''} title="下一页">›</button>
      </div>
      ${
        state.docPartial
          ? `<span class="status-pill" title="首页已就绪，正在后台渲染完整文档"><span class="mini-spin"></span>后台加载全文中</span>`
          : ''
      }
      <div class="tb-sep"></div>
      <div class="tb-group">
        <button class="btn btn-icon" id="btn-zoom-out" title="缩小">−</button>
        <button class="btn" id="btn-zoom-fit" title="切换适应方式">${zoomText}</button>
        <button class="btn btn-icon" id="btn-zoom-in" title="放大">+</button>
        <button class="btn ${state.quality === 'hd' ? 'active' : ''}" id="btn-hd" title="切换高清渲染">HD</button>
      </div>
      <div class="tb-sep"></div>
      <div class="tb-group">
        <button class="btn ${state.selectMode ? 'active' : ''}" id="btn-select-mode" title="框选 PPT/Word 局部区域并加指令发给 AI（快捷键 S，Esc 退出）">${state.selectMode ? '✂ 框选中' : '✂ 框选提问'}</button>
        ${
          state.pendingRegions.length > 0 && hasRegionFeature
            ? `<span class="region-chip" title="已附带到输入框的框选区域">已选 ${state.pendingRegions.length} 处<button class="region-chip-clear" id="btn-clear-regions" title="清空已附带选区">×</button></span>`
            : ''
        }
        <button class="btn btn-icon" id="btn-refresh" title="强制重新渲染（文件已更新时使用）">↻</button>
        <button class="btn" id="btn-external" title="用系统默认 Office 打开">系统打开</button>
        ${
          canAttachContext
            ? `<button class="btn" id="btn-attach" title="将整页文字附带到对话输入框">附带本页</button>`
            : ''
        }
      </div>
    `
        : ''
    }
  `;
}

function renderToolbarOnly(): void {
  const tb = document.getElementById('toolbar');
  if (!tb) return;
  tb.innerHTML = buildToolbarHTML();
  bindToolbarEvents();
}

function renderDrawerPanelOnly(): void {
  const panel = document.getElementById('drawer-panel');
  if (!panel) return;

  if (state.drawerTab === 'files') {
    panel.innerHTML = `
      <form class="path-bar" id="form-path">
        <input class="text-input" id="input-path" type="text" placeholder="粘贴文件或文件夹路径，回车打开" value="${escapeAttr(state.directory)}" />
        <button class="btn" type="submit">打开</button>
      </form>
      <div class="dir-header">
        <span class="dir-path" title="${escapeAttr(state.directory)}">${escapeHtml(state.directory || '未选择目录')}</span>
        ${state.parentDir ? `<button class="btn" id="btn-parent" type="button">上级</button>` : ''}
      </div>
      ${
        state.subdirs.length
          ? `<div class="section-label">子文件夹</div>` +
            state.subdirs
              .map(
                (d) =>
                  `<button class="list-item" data-dir="${escapeAttr(d.path)}">
                    <span>📁</span>
                    <span class="item-main"><span class="item-name">${escapeHtml(d.name)}</span></span>
                  </button>`,
              )
              .join('')
          : ''
      }
      <div class="section-label">文档 (${state.files.length})</div>
      ${
        state.files.length
          ? state.files
              .map((f) => {
                const active = state.doc?.path === f.path ? 'active' : '';
                return `<button class="list-item ${active}" data-file="${escapeAttr(f.path)}">
                  <span class="badge badge-${f.kind}">${escapeHtml(f.ext)}</span>
                  <span class="item-main">
                    <span class="item-name" title="${escapeAttr(f.name)}">${escapeHtml(f.name)}</span>
                    <span class="item-sub">${formatBytes(f.size)}</span>
                  </span>
                </button>`;
              })
              .join('')
          : `<div class="empty-hint">此文件夹下暂无 .pptx / .docx / .pdf 文件</div>`
      }
      ${
        state.recentFiles.length
          ? `<div class="section-label">最近打开</div>` +
            state.recentFiles
              .map((f) => {
                const active = state.doc?.path === f.path ? 'active' : '';
                return `<button class="list-item ${active}" data-file="${escapeAttr(f.path)}">
                  <span class="badge badge-${f.kind}">${escapeHtml(f.ext)}</span>
                  <span class="item-main">
                    <span class="item-name" title="${escapeAttr(f.path)}">${escapeHtml(f.name)}</span>
                  </span>
                </button>`;
              })
              .join('')
          : ''
      }
    `;

    panel.querySelector('#form-path')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const val = (document.getElementById('input-path') as HTMLInputElement).value.trim();
      if (!val) return;
      if (/\.(pptx|ppt|docx|doc|pdf)$/i.test(val.replace(/["']/g, ''))) {
        void openDocument(val.replace(/^["']|["']$/g, ''));
      } else {
        void browseDirectory(val.replace(/^["']|["']$/g, ''));
      }
    });

    panel.querySelector('#btn-parent')?.addEventListener('click', () => {
      if (state.parentDir) void browseDirectory(state.parentDir);
    });

    panel.querySelectorAll<HTMLElement>('[data-dir]').forEach((el) => {
      el.addEventListener('click', () => {
        const d = el.dataset.dir;
        if (d) void browseDirectory(d);
      });
    });

    panel.querySelectorAll<HTMLElement>('[data-file]').forEach((el) => {
      el.addEventListener('click', () => {
        const f = el.dataset.file;
        if (f) void openDocument(f);
      });
    });
  } else if (state.drawerTab === 'thumbs') {
    if (!state.doc) {
      panel.innerHTML = '<div class="empty-hint">请先在「文件」标签页选择一个文档</div>';
      return;
    }
    const cards: string[] = [];
    for (let i = 1; i <= state.doc.pageCount; i++) {
      const thumb = state.thumbCache.get(i);
      const active = i === state.currentPage ? 'active' : '';
      cards.push(`
        <div class="thumb-card ${active}" data-thumb-page="${i}">
          ${
            thumb
              ? `<img class="thumb-img" src="${thumb}" alt="第 ${i} 页" />`
              : `<div class="thumb-placeholder">第 ${i} 页</div>`
          }
          <div class="thumb-num">${i}</div>
        </div>
      `);
    }
    panel.innerHTML = `<div class="thumb-list">${cards.join('')}</div>`;

    panel.querySelectorAll<HTMLElement>('[data-thumb-page]').forEach((el) => {
      const page = Number(el.dataset.thumbPage);
      el.addEventListener('click', () => goToPage(page));
      if (!state.thumbCache.has(page)) {
        const thumbObs = new IntersectionObserver(
          (entries) => {
            if (entries.some((e) => e.isIntersecting)) {
              thumbObs.disconnect();
              void loadThumbnailBatch(page);
            }
          },
          { root: panel, rootMargin: '200px 0px' },
        );
        thumbObs.observe(el);
      }
    });
  } else {
    if (!state.doc) {
      panel.innerHTML = '<div class="empty-hint">请先打开一个文档</div>';
      return;
    }
    const outlineHtml = state.doc.outline.length
      ? `<div class="section-label">文档目录</div>` +
        state.doc.outline
          .map(
            (o) => `
          <button class="list-item" data-jump-page="${o.page}" style="padding-left:${8 + Math.min(4, Math.max(0, o.level - 1)) * 12}px">
            <span class="item-main"><span class="item-name">${escapeHtml(o.title)}</span></span>
            <span class="item-sub">P.${o.page}</span>
          </button>`,
          )
          .join('')
      : '';

    const searchHtml = state.searching
      ? '<div class="empty-hint">正在搜索…</div>'
      : state.searchMatches.length
        ? state.searchMatches
            .map(
              (m) => `
            <div class="search-hit" data-jump-page="${m.page}">
              <div class="search-hit-page">第 ${m.page} 页</div>
              <div class="search-hit-snippet">${escapeHtml(m.snippet)}</div>
            </div>`,
            )
            .join('')
        : state.searchQuery
          ? '<div class="empty-hint">未找到匹配内容</div>'
          : '<div class="empty-hint">输入关键词搜索文档全文</div>';

    panel.innerHTML = `
      <form class="search-row" id="form-search">
        <input class="text-input" id="input-search" type="text" placeholder="搜索文档内容…" value="${escapeAttr(state.searchQuery)}" />
        <button class="btn" type="submit">搜索</button>
      </form>
      ${searchHtml}
      ${outlineHtml}
    `;

    panel.querySelector('#form-search')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const q = (document.getElementById('input-search') as HTMLInputElement).value;
      void runSearch(q);
    });

    panel.querySelectorAll<HTMLElement>('[data-jump-page]').forEach((el) => {
      el.addEventListener('click', () => {
        const p = Number(el.dataset.jumpPage);
        if (p) goToPage(p);
      });
    });
  }
}

function bindToolbarEvents(): void {
  document.getElementById('btn-drawer')?.addEventListener('click', () => {
    state.drawerOpen = !state.drawerOpen;
    render();
    if (state.drawerOpen && state.drawerTab === 'thumbs') {
      void loadThumbnailBatch(state.currentPage);
    }
  });

  document.getElementById('btn-mode-single')?.addEventListener('click', () => {
    if (state.viewMode === 'single') return;
    state.viewMode = 'single';
    state.zoomMode = 'fit-page';
    render();
    void ensureSinglePageLoaded(state.currentPage);
  });

  document.getElementById('btn-mode-scroll')?.addEventListener('click', () => {
    if (state.viewMode === 'scroll') return;
    state.viewMode = 'scroll';
    state.zoomMode = 'fit-width';
    render();
    const target = state.currentPage;
    requestAnimationFrame(() => {
      const slot = document.querySelector(`.page-slot[data-page="${target}"]`);
      if (slot) slot.scrollIntoView({ block: 'start' });
    });
  });

  document.getElementById('btn-prev')?.addEventListener('click', () => {
    goToPage(state.currentPage - 1);
  });

  document.getElementById('btn-next')?.addEventListener('click', () => {
    goToPage(state.currentPage + 1);
  });

  const pageInput = document.getElementById('input-page') as HTMLInputElement | null;
  pageInput?.addEventListener('change', () => {
    const val = Number(pageInput.value);
    if (!Number.isNaN(val)) goToPage(val);
  });

  document.getElementById('btn-zoom-out')?.addEventListener('click', () => {
    const base = state.zoomMode === 'custom' ? state.customZoom : 1;
    state.zoomMode = 'custom';
    state.customZoom = Math.max(0.5, Math.round((base - 0.15) * 100) / 100);
    applyZoomChange();
  });

  document.getElementById('btn-zoom-in')?.addEventListener('click', () => {
    const base = state.zoomMode === 'custom' ? state.customZoom : 1;
    state.zoomMode = 'custom';
    state.customZoom = Math.min(2.5, Math.round((base + 0.15) * 100) / 100);
    applyZoomChange();
  });

  document.getElementById('btn-zoom-fit')?.addEventListener('click', () => {
    if (state.zoomMode === 'fit-page') {
      state.zoomMode = 'fit-width';
    } else if (state.zoomMode === 'fit-width') {
      state.zoomMode = 'fit-page';
    } else {
      state.zoomMode = state.viewMode === 'single' ? 'fit-page' : 'fit-width';
    }
    state.customZoom = 1;
    applyZoomChange();
  });

  document.getElementById('btn-hd')?.addEventListener('click', () => {
    state.quality = state.quality === 'hd' ? 'view' : 'hd';
    render();
    if (state.currentPage > 1) {
      const targetPage = state.currentPage;
      requestAnimationFrame(() => {
        const slot = document.querySelector(`.page-slot[data-page="${targetPage}"]`);
        if (slot) slot.scrollIntoView({ block: 'start' });
      });
    }
  });

  document.getElementById('btn-select-mode')?.addEventListener('click', () => {
    toggleSelectMode();
  });

  document.getElementById('btn-clear-regions')?.addEventListener('click', async () => {
    state.pendingRegions = [];
    renderToolbarOnly();
    try {
      await app.updateModelContext({ content: [] });
    } catch {
      // Ignore if host lacks capability
    }
    showToast('已清空已附带的框选区域');
  });

  document.getElementById('btn-refresh')?.addEventListener('click', () => {
    if (state.doc) {
      void openDocument(state.doc.path, {
        initialPage: state.currentPage,
        forceRefresh: true,
        displayName: state.displayNameOverride,
        externalPath: state.externalPathOverride,
      });
    }
  });

  document.getElementById('btn-external')?.addEventListener('click', async () => {
    if (!state.doc) return;
    try {
      await callServer('app_open_external', {
        path: state.externalPathOverride || state.doc.path,
      });
      showToast('已调用系统默认程序打开');
    } catch (err) {
      showToast(err instanceof Error ? err.message : String(err));
    }
  });

  document.getElementById('btn-attach')?.addEventListener('click', async () => {
    if (!state.doc) return;
    try {
      const pageData = await fetchPage(
        state.doc.path,
        state.currentPage,
        state.quality,
      );
      const docName = state.displayNameOverride || state.doc.name;
      const docPath = state.externalPathOverride || state.doc.path;
      const label = `${docName} (第 ${state.currentPage} 页)`;
      const textBody = [
        `文档路径: ${docPath}`,
        `页码: 第 ${state.currentPage} / ${state.doc.pageCount} 页`,
        pageData.text ? `本页提取文字:\n${pageData.text}` : '(本页未提取到可复制文本，可能为纯图片/图表)',
      ].join('\n');

      await app.updateModelContext({
        content: [
          {
            type: 'text',
            text: textBody,
            _meta: { 'com.google.antigravity/ui': { label } },
          } as unknown as { type: 'text'; text: string },
        ],
      });
      showToast(`已将第 ${state.currentPage} 页附带到对话上下文`);
    } catch (err) {
      showToast(err instanceof Error ? err.message : String(err));
    }
  });
}

function applyZoomChange(): void {
  renderToolbarOnly();
  if (state.viewMode === 'single') {
    updateViewportImageOnly();
  } else {
    setupScrollStage();
  }
}

function render(): void {
  const root = document.getElementById('app');
  if (!root) return;

  let viewportHtml = '';
  if (state.loadingDoc) {
    viewportHtml = `
      <div class="center-state">
        <div class="spinner"></div>
        <div>正在调用本地 Office 渲染文档…</div>
        <div style="font-size:11px;opacity:0.75">首次打开大型 PPT / Word 需要几秒，之后会命中本地缓存秒开</div>
      </div>`;
  } else if (state.docError) {
    viewportHtml = `
      <div class="center-state">
        <div class="error-box">
          <strong>预览失败</strong><br/>
          ${escapeHtml(state.docError)}
        </div>
        ${
          state.doc
            ? `<button class="btn" id="btn-retry-doc">重试渲染</button>`
            : ''
        }
      </div>`;
  } else if (state.fallbackCandidates.length > 0) {
    viewportHtml = `
      <div class="center-state">
        <div style="font-weight:600;color:var(--fg-1)">检测到多个同名本地文件，请选择要打开的文件</div>
        <div style="font-size:12px">${escapeHtml(state.fallbackReason || '')}</div>
        <div class="candidate-list">
          ${state.fallbackCandidates
            .map(
              (c) => `
            <button class="candidate-card" data-candidate-file="${escapeAttr(c.path)}">
              <span class="badge badge-${c.kind}">${escapeHtml(c.ext)}</span>
              <span class="item-main">
                <span class="item-name">${escapeHtml(c.name)}</span>
                <span class="item-sub">${escapeHtml(c.path)} · ${formatBytes(c.size)}</span>
              </span>
            </button>`,
            )
            .join('')}
        </div>
      </div>`;
  } else if (!state.doc) {
    viewportHtml = `
      <div class="center-state">
        <div style="font-size:28px">📄</div>
        <div style="font-weight:600;color:var(--fg-1)">请选择要预览的 PPT / Word / PDF 文档</div>
        <div style="font-size:12px">从左侧文件列表点击文档，或粘贴本地文件路径直接打开</div>
      </div>`;
  } else if (state.viewMode === 'single') {
    viewportHtml = `<div class="single-stage" id="single-stage"></div>`;
  } else {
    viewportHtml = `<div class="scroll-stage" id="scroll-stage"></div>`;
  }

  root.innerHTML = `
    <div class="shell">
      <div class="toolbar" id="toolbar">${buildToolbarHTML()}</div>
      <div class="workspace">
        <aside class="drawer ${state.drawerOpen ? '' : 'collapsed'}" id="drawer">
          <div class="drawer-tabs">
            <button class="drawer-tab ${state.drawerTab === 'files' ? 'active' : ''}" data-tab="files">文件</button>
            <button class="drawer-tab ${state.drawerTab === 'thumbs' ? 'active' : ''}" data-tab="thumbs">缩略图</button>
            <button class="drawer-tab ${state.drawerTab === 'search' ? 'active' : ''}" data-tab="search">目录/搜索</button>
          </div>
          <div class="drawer-panel" id="drawer-panel"></div>
        </aside>
        <main class="viewport ${state.selectMode ? 'select-mode' : ''}" id="viewport">${viewportHtml}</main>
      </div>
    </div>
  `;

  bindToolbarEvents();
  bindViewportSelection();

  root.querySelectorAll<HTMLElement>('.drawer-tab').forEach((tab) => {
    tab.addEventListener('click', () => {
      const next = tab.dataset.tab as DrawerTab;
      if (!next) return;
      state.drawerTab = next;
      render();
      if (next === 'thumbs' && state.doc) {
        void loadThumbnailBatch(state.currentPage);
      }
    });
  });

  document.getElementById('btn-retry-doc')?.addEventListener('click', () => {
    if (state.doc) {
      void openDocument(state.doc.path, {
        forceRefresh: true,
        displayName: state.displayNameOverride,
        externalPath: state.externalPathOverride,
      });
    }
  });

  root.querySelectorAll<HTMLElement>('[data-candidate-file]').forEach((el) => {
    el.addEventListener('click', () => {
      const p = el.dataset.candidateFile;
      if (p) void openDocument(p);
    });
  });

  if (state.drawerOpen) {
    renderDrawerPanelOnly();
  }

  if (state.doc && !state.loadingDoc && !state.docError) {
    if (state.viewMode === 'single') {
      updateViewportImageOnly();
    } else {
      setupScrollStage();
      renderSelectionOverlay();
    }
  }
}

// ---------------------------------------------------------------------------
// Interactive Box-Selection & AI Collaboration
// ---------------------------------------------------------------------------
function toggleSelectMode(force?: boolean): void {
  const next = force !== undefined ? force : !state.selectMode;
  state.selectMode = next;
  if (!next) {
    state.activeSelection = null;
    removePopoverAndBoxes();
  }
  const vp = document.getElementById('viewport');
  vp?.classList.toggle('select-mode', state.selectMode);
  renderToolbarOnly();
  if (state.selectMode) {
    showToast('已开启框选模式：在页面上拖拽框选区域（Esc 退出）');
  }
}

function removePopoverAndBoxes(): void {
  document.querySelectorAll('.selection-box').forEach((el) => el.remove());
  document.getElementById('crop-popover')?.remove();
}

function findPageContainer(page: number): HTMLElement | null {
  const sel =
    state.viewMode === 'single'
      ? `.single-page-wrap[data-page="${page}"]`
      : `.page-slot[data-page="${page}"]`;
  return document.querySelector<HTMLElement>(sel);
}

function renderSelectionOverlay(autoFocus = true): void {
  removePopoverAndBoxes();
  if (!state.doc || !state.activeSelection) return;
  const sel = state.activeSelection;
  const container = findPageContainer(sel.page);
  if (!container) return;

  const box = document.createElement('div');
  box.className = 'selection-box';
  box.style.left = `${(sel.x * 100).toFixed(2)}%`;
  box.style.top = `${(sel.y * 100).toFixed(2)}%`;
  box.style.width = `${(sel.w * 100).toFixed(2)}%`;
  box.style.height = `${(sel.h * 100).toFixed(2)}%`;
  container.appendChild(box);

  const boxRect = box.getBoundingClientRect();
  const pop = document.createElement('div');
  pop.id = 'crop-popover';
  pop.className = 'crop-popover';

  const caps = app.getHostCapabilities() as Record<string, unknown> | undefined;
  const canSend = Boolean(caps?.message);
  const canAttach = Boolean(caps?.updateModelContext);

  pop.innerHTML = `
    <div class="crop-popover-head">
      <span>第 ${sel.page} 页 · 框选区域</span>
      <button class="btn btn-icon" id="btn-crop-close" type="button" title="取消选区 (Esc)">✕</button>
    </div>
    <textarea class="crop-textarea" id="crop-instruction" placeholder="输入指令，例如：把这块精简成 3 条要点 / 核对这里的数据 / 重新排版…（Ctrl+Enter 发送）"></textarea>
    <div class="crop-actions">
      ${
        canAttach
          ? `<button class="btn" id="btn-crop-attach" type="button" ${state.submittingCrop ? 'disabled' : ''}>附带到输入框</button>`
          : ''
      }
      ${
        canSend
          ? `<button class="btn btn-accent" id="btn-crop-send" type="button" ${state.submittingCrop ? 'disabled' : ''}>发送给 AI</button>`
          : ''
      }
      ${
        !canSend && !canAttach
          ? `<button class="btn btn-accent" id="btn-crop-copy" type="button">复制选区文字</button>`
          : ''
      }
    </div>
  `;

  document.body.appendChild(pop);

  const popW = pop.offsetWidth || 320;
  const popH = pop.offsetHeight || 165;
  const tbBottom = (document.getElementById('toolbar')?.getBoundingClientRect().bottom ?? 42) + 6;
  let left = Math.max(10, Math.min(boxRect.left, window.innerWidth - popW - 10));
  let top = boxRect.bottom + 8;
  if (top + popH > window.innerHeight - 10) {
    top = Math.max(tbBottom, boxRect.top - popH - 8);
  }
  if (top + popH > window.innerHeight - 10) {
    top = Math.max(tbBottom, window.innerHeight - popH - 10);
  }
  pop.style.left = `${Math.round(left)}px`;
  pop.style.top = `${Math.round(top)}px`;

  const ta = document.getElementById('crop-instruction') as HTMLTextAreaElement | null;
  if (autoFocus && ta) {
    ta.focus();
  }

  document.getElementById('btn-crop-close')?.addEventListener('click', () => {
    state.activeSelection = null;
    removePopoverAndBoxes();
  });

  ta?.addEventListener('keydown', (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
      e.preventDefault();
      if (canSend) {
        void submitActiveCrop('send');
      } else if (canAttach) {
        void submitActiveCrop('attach');
      }
    } else if (e.key === 'Escape') {
      e.preventDefault();
      state.activeSelection = null;
      removePopoverAndBoxes();
    }
  });

  document.getElementById('btn-crop-attach')?.addEventListener('click', () => {
    void submitActiveCrop('attach');
  });
  document.getElementById('btn-crop-send')?.addEventListener('click', () => {
    void submitActiveCrop('send');
  });
  document.getElementById('btn-crop-copy')?.addEventListener('click', () => {
    void submitActiveCrop('copy');
  });
}

function buildContextBlocksForRegions(regions: PendingRegion[]): Array<Record<string, unknown>> {
  const blocks: Array<Record<string, unknown>> = [];
  for (const r of regions) {
    const label = `${r.docName} 第${r.page}页选区`;
    const lines = [
      `[Office Preview 框选区域]`,
      `文档: ${r.docName} (${r.docPath})`,
      `页码: 第 ${r.page} / ${r.pageCount} 页`,
      `选区坐标(归一化): x=${r.bbox.x}, y=${r.bbox.y}, w=${r.bbox.w}, h=${r.bbox.h}`,
      `局部高清截图路径: ${r.imagePath}`,
      `局部截图 MCP 资源 URI: ${r.resourceUri}`,
      `整页红框全景图路径: ${r.fullPageImagePath}`,
      `整页红框 MCP 资源 URI: ${r.fullPageResourceUri}`,
      r.croppedText ? `选区提取文字:\n${r.croppedText}` : `(选区未提取到文本，可能为纯图片/图表)`,
    ];
    if (r.note) {
      lines.push(`附加说明: ${r.note}`);
    }
    blocks.push({
      type: 'text',
      text: lines.join('\n'),
      _meta: { 'com.google.antigravity/ui': { label } },
    });
    blocks.push({
      type: 'resource_link',
      uri: r.resourceUri,
      name: `${r.docName}_p${r.page}_crop.png`,
      title: `${label}（局部高清）`,
      mimeType: 'image/png',
    });
    blocks.push({
      type: 'resource_link',
      uri: r.fullPageResourceUri,
      name: `${r.docName}_p${r.page}_overview.png`,
      title: `${r.docName} 第${r.page}页全景(含红框)`,
      mimeType: 'image/png',
    });
  }
  return blocks;
}

async function submitActiveCrop(mode: 'attach' | 'send' | 'copy'): Promise<void> {
  if (!state.doc || !state.activeSelection || state.submittingCrop) return;
  const sel = state.activeSelection;
  const ta = document.getElementById('crop-instruction') as HTMLTextAreaElement | null;
  const instruction = (ta?.value || '').trim();

  state.submittingCrop = true;
  const sendBtn = document.getElementById('btn-crop-send') as HTMLButtonElement | null;
  const attachBtn = document.getElementById('btn-crop-attach') as HTMLButtonElement | null;
  if (sendBtn) sendBtn.disabled = true;
  if (attachBtn) attachBtn.disabled = true;

  try {
    const crop = await callServer<CropRegionResult>('app_crop_region', {
      path: state.doc.path,
      page: sel.page,
      x: sel.x,
      y: sel.y,
      w: sel.w,
      h: sel.h,
    });

    const docName = state.displayNameOverride || state.doc.name;
    const docPath = state.externalPathOverride || state.doc.path;

    if (mode === 'copy') {
      const txt = crop.croppedText || `[图片选区] ${crop.imagePath}`;
      await navigator.clipboard.writeText(txt);
      state.activeSelection = null;
      removePopoverAndBoxes();
      showToast('已复制选区内容（如需直接发给 AI，请从对话侧边栏打开）');
      return;
    }

    const region: PendingRegion = {
      cropId: crop.cropId,
      resourceUri: crop.resourceUri,
      imagePath: crop.imagePath,
      fullPageCropId: crop.fullPageCropId,
      fullPageResourceUri: crop.fullPageResourceUri,
      fullPageImagePath: crop.fullPageImagePath,
      docName,
      docPath,
      page: crop.page,
      pageCount: crop.pageCount,
      bbox: crop.bbox,
      croppedText: crop.croppedText,
      note: instruction,
    };

    const caps = app.getHostCapabilities() as Record<string, unknown> | undefined;
    const canUpdateCtx = Boolean(caps?.updateModelContext);

    if (mode === 'attach') {
      state.pendingRegions.push(region);
      if (canUpdateCtx) {
        await app.updateModelContext({
          content: buildContextBlocksForRegions(state.pendingRegions) as unknown as Array<{
            type: 'text';
            text: string;
          }>,
        });
      }
      state.activeSelection = null;
      removePopoverAndBoxes();
      renderToolbarOnly();
      showToast(`已附带第 ${crop.page} 页选区到输入框（共 ${state.pendingRegions.length} 处）`);
      return;
    }

    // mode === 'send'
    const allRegions = [...state.pendingRegions, region];
    if (canUpdateCtx) {
      await app.updateModelContext({
        content: buildContextBlocksForRegions(allRegions) as unknown as Array<{
          type: 'text';
          text: string;
        }>,
      });
    }

    const regionSummary = allRegions
      .map(
        (r) =>
          `- ${r.docName} 第 ${r.page}/${r.pageCount} 页\n  局部高清图: ${r.imagePath} (${r.resourceUri})\n  整页红框全景图: ${r.fullPageImagePath} (${r.fullPageResourceUri})`,
      )
      .join('\n');

    const promptText = instruction
      ? `请先查看我在 Office Preview 中框选的局部高清截图与整页红框全景图：\n${regionSummary}\n\n指令：${instruction}`
      : `请先查看我在 Office Preview 中框选的局部高清截图与整页红框全景图：\n${regionSummary}\n\n请帮我分析这部分内容并给出优化或修改建议。`;

    const msgRes = await app.sendMessage({
      role: 'user',
      content: [{ type: 'text', text: promptText }],
    });
    if (msgRes.isError) {
      throw new Error('宿主拒绝了发送消息请求');
    }

    state.pendingRegions = [];
    state.activeSelection = null;
    removePopoverAndBoxes();
    renderToolbarOnly();
    showToast('已发送给 AI 处理（可继续框选，按 Esc 退出）');
  } catch (err) {
    showToast(err instanceof Error ? err.message : String(err));
  } finally {
    state.submittingCrop = false;
    if (sendBtn) sendBtn.disabled = false;
    if (attachBtn) attachBtn.disabled = false;
  }
}

function bindViewportSelection(): void {
  const vp = document.getElementById('viewport');
  if (!vp) return;

  let dragging = false;
  let dragContainer: HTMLElement | null = null;
  let dragPage = 0;
  let startX = 0;
  let startY = 0;
  let liveBox: HTMLElement | null = null;
  let curBBox: BBox | null = null;

  vp.addEventListener('pointerdown', (e) => {
    if (!state.selectMode || !state.doc || e.button !== 0) return;
    const target = e.target as HTMLElement | null;
    if (!target || target.closest('#crop-popover')) return;

    const container = target.closest<HTMLElement>('.page-slot[data-page], .single-page-wrap[data-page]');
    if (!container) return;

    const page = Number(container.dataset.page);
    if (!page) return;

    e.preventDefault();
    removePopoverAndBoxes();
    state.activeSelection = null;

    const rect = container.getBoundingClientRect();
    if (rect.width < 10 || rect.height < 10) return;

    dragging = true;
    dragContainer = container;
    dragPage = page;
    startX = Math.max(0, Math.min(1, (e.clientX - rect.left) / rect.width));
    startY = Math.max(0, Math.min(1, (e.clientY - rect.top) / rect.height));
    curBBox = { x: startX, y: startY, w: 0, h: 0 };

    liveBox = document.createElement('div');
    liveBox.className = 'selection-box';
    container.appendChild(liveBox);
    try {
      vp.setPointerCapture(e.pointerId);
    } catch {
      // Ignore if pointer capture is unavailable
    }
  });

  vp.addEventListener('pointermove', (e) => {
    if (!dragging || !dragContainer || !liveBox) return;
    const rect = dragContainer.getBoundingClientRect();
    const curX = Math.max(0, Math.min(1, (e.clientX - rect.left) / Math.max(1, rect.width)));
    const curY = Math.max(0, Math.min(1, (e.clientY - rect.top) / Math.max(1, rect.height)));

    const x = Math.min(startX, curX);
    const y = Math.min(startY, curY);
    const w = Math.abs(curX - startX);
    const h = Math.abs(curY - startY);
    curBBox = { x, y, w, h };

    liveBox.style.left = `${(x * 100).toFixed(2)}%`;
    liveBox.style.top = `${(y * 100).toFixed(2)}%`;
    liveBox.style.width = `${(w * 100).toFixed(2)}%`;
    liveBox.style.height = `${(h * 100).toFixed(2)}%`;
  });

  const finishDrag = (e: PointerEvent) => {
    if (!dragging || !dragContainer) return;
    dragging = false;
    try {
      if (vp.hasPointerCapture(e.pointerId)) vp.releasePointerCapture(e.pointerId);
    } catch {
      // Ignore
    }

    const rect = dragContainer.getBoundingClientRect();
    const box = curBBox;
    const page = dragPage;
    dragContainer = null;
    liveBox = null;
    curBBox = null;

    if (!box || box.w * rect.width < 12 || box.h * rect.height < 12) {
      removePopoverAndBoxes();
      return;
    }

    state.activeSelection = { page, ...box };
    renderSelectionOverlay(true);
  };

  vp.addEventListener('pointerup', finishDrag);
  vp.addEventListener('pointercancel', finishDrag);

  vp.addEventListener(
    'wheel',
    (e) => {
      if (!(e.ctrlKey || e.metaKey) || !state.doc) return;
      e.preventDefault();
      const base = state.zoomMode === 'custom' ? state.customZoom : 1;
      const delta = e.deltaY < 0 ? 0.1 : -0.1;
      const nextZoom = Math.max(0.5, Math.min(2.5, Math.round((base + delta) * 100) / 100));
      if (nextZoom === state.customZoom && state.zoomMode === 'custom') return;
      const ratio = vp.scrollHeight > 0 ? vp.scrollTop / vp.scrollHeight : 0;
      state.zoomMode = 'custom';
      state.customZoom = nextZoom;
      applyZoomChange();
      if (state.viewMode === 'scroll') {
        vp.scrollTop = Math.round(ratio * vp.scrollHeight);
      }
    },
    { passive: false },
  );
}

function escapeHtml(s: string): string {
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function escapeAttr(s: string): string {
  return escapeHtml(s);
}

// Keyboard shortcuts for selection & single-page navigation
window.addEventListener('keydown', (e) => {
  const tag = (e.target as HTMLElement | null)?.tagName;
  if (tag === 'INPUT' || tag === 'TEXTAREA') return;
  if (!state.doc) return;

  if (e.key === 'Escape') {
    if (state.activeSelection) {
      e.preventDefault();
      state.activeSelection = null;
      removePopoverAndBoxes();
      return;
    }
    if (state.selectMode) {
      e.preventDefault();
      toggleSelectMode(false);
      return;
    }
  }

  if ((e.key === 's' || e.key === 'S') && !e.ctrlKey && !e.metaKey && !e.altKey) {
    e.preventDefault();
    toggleSelectMode();
    return;
  }

  if (state.viewMode !== 'single') return;

  if (e.key === 'ArrowRight' || e.key === 'PageDown' || e.key === ' ') {
    e.preventDefault();
    goToPage(state.currentPage + 1);
  } else if (e.key === 'ArrowLeft' || e.key === 'PageUp') {
    e.preventDefault();
    goToPage(state.currentPage - 1);
  } else if (e.key === 'Home') {
    e.preventDefault();
    goToPage(1);
  } else if (e.key === 'End') {
    e.preventDefault();
    goToPage(state.doc.pageCount);
  }
});

window.addEventListener('resize', () => {
  if (state.doc && state.viewMode === 'single' && state.zoomMode !== 'custom') {
    updateViewportImageOnly();
  }
});

async function handleFileViewerOpen(
  file: { name?: string; resourceUri?: string },
  initialCandidates?: FileEntry[],
): Promise<void> {
  const resUri = file.resourceUri || '';
  if (resUri && state.handledResourceUri === resUri) return;
  if (resUri) state.handledResourceUri = resUri;

  state.drawerOpen = false;
  state.loadingDoc = true;
  state.docError = null;
  state.fallbackCandidates = [];
  state.fallbackReason = null;
  render();

  const fileName = file.name || 'document.docx';

  // Fast path: if local workspace/recent lookup resolved uniquely, open directly without 10 MiB resource transfer
  if (initialCandidates && initialCandidates.length === 1) {
    await openDocument(initialCandidates[0].path);
    return;
  }

  // Primary path: read exact bytes via opaque antigravity-file:// resource URI (<= 10 MiB)
  if (resUri) {
    try {
      const resource = await app.readServerResource({ uri: resUri });
      const content = resource.contents?.[0];
      if (content && 'blob' in content && typeof content.blob === 'string' && content.blob.length > 0) {
        const b64 = content.blob;
        const CHUNK_SIZE = 480_000;
        const totalChunks = Math.max(1, Math.ceil(b64.length / CHUNK_SIZE));
        const uploadId = `u_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`;

        let uploadedPath = '';
        for (let idx = 0; idx < totalChunks; idx++) {
          const chunk = b64.slice(idx * CHUNK_SIZE, (idx + 1) * CHUNK_SIZE);
          const chunkRes = await callServer<{ complete?: boolean; path?: string }>(
            'app_upload_file_chunk',
            {
              upload_id: uploadId,
              file_name: fileName,
              chunk_index: idx,
              total_chunks: totalChunks,
              data: chunk,
            },
          );
          if (chunkRes.complete && chunkRes.path) {
            uploadedPath = chunkRes.path;
          }
        }

        if (uploadedPath) {
          const exactLocal =
            initialCandidates && initialCandidates.length === 1
              ? initialCandidates[0].path
              : null;
          await openDocument(uploadedPath, {
            displayName: fileName,
            externalPath: exactLocal,
          });
          return;
        }
      }
    } catch {
      // File may exceed Antigravity's 10 MiB antigravity-file:// limit; fall through to local resolution.
    }
  }

  // Fallback path (> 10 MiB): match by filename in recent/workspace/desktop directories
  try {
    let candidates = initialCandidates;
    if (!candidates) {
      const resolved = await callServer<{ candidates: FileEntry[] }>(
        'app_resolve_file_by_name',
        { name: fileName },
      );
      candidates = resolved.candidates || [];
    }

    if (candidates.length === 1) {
      await openDocument(candidates[0].path);
      return;
    }

    state.loadingDoc = false;
    if (candidates.length > 1) {
      state.fallbackCandidates = candidates;
      state.fallbackReason = `文件 "${fileName}" 超过 10 MiB，无法通过内置资源直传，已为你找到以下同名本地文件：`;
      render();
      return;
    }

    state.drawerOpen = true;
    state.drawerTab = 'files';
    state.docError = `未能自动定位大于 10 MiB 的文件 "${fileName}"，请在左侧文件夹中选择或粘贴完整路径打开。`;
    await browseDirectory();
  } catch (err) {
    state.loadingDoc = false;
    state.docError = err instanceof Error ? err.message : String(err);
    render();
  }
}

// Register MCP App handlers BEFORE connect()
app.ontoolinput = ({ arguments: args }) => {
  const fileArg = args?.file as { name?: string; resourceUri?: string } | undefined;
  if (fileArg && typeof fileArg === 'object' && fileArg.resourceUri) {
    state.drawerOpen = false;
    state.loadingDoc = true;
    state.docError = null;
    render();
    if (fileFallbackTimer) window.clearTimeout(fileFallbackTimer);
    fileFallbackTimer = window.setTimeout(() => {
      void handleFileViewerOpen(fileArg);
    }, 500);
    return;
  }

  const rawPath = typeof args?.path === 'string' ? args.path : null;
  if (rawPath && !state.doc) {
    state.loadingDoc = true;
    render();
  }
};

app.ontoolresult = (result) => {
  const payload = result.structuredContent as
    | (Partial<ListingPayload> & {
        mode?: string;
        file?: { name?: string; resourceUri?: string };
        candidates?: FileEntry[];
      })
    | undefined;
  if (!payload) return;

  if (payload.mode === 'fileViewer' && payload.file) {
    if (fileFallbackTimer) {
      window.clearTimeout(fileFallbackTimer);
      fileFallbackTimer = undefined;
    }
    void handleFileViewerOpen(payload.file, payload.candidates);
    return;
  }

  if (payload.directory !== undefined) {
    state.directory = payload.directory;
    state.parentDir = payload.parentDir ?? null;
    state.subdirs = payload.subdirs ?? [];
    state.files = payload.files ?? [];
    state.recentFiles = payload.recentFiles ?? [];
  }

  if (payload.activePath) {
    state.drawerOpen = false;
    void openDocument(payload.activePath, {
      initialPage: payload.initialPage ?? 1,
    });
  } else {
    state.loadingDoc = false;
    state.drawerOpen = true;
    state.drawerTab = 'files';
    render();
  }
};

app.onhostcontextchanged = (ctx) => {
  if (ctx.theme) applyDocumentTheme(ctx.theme);
  if (ctx.styles?.variables) applyHostStyleVariables(ctx.styles.variables);
};

async function init(): Promise<void> {
  render();
  await app.connect();
  const ctx = app.getHostContext();
  if (ctx?.theme) applyDocumentTheme(ctx.theme);
  if (ctx?.styles?.variables) applyHostStyleVariables(ctx.styles.variables);
}

void init();
