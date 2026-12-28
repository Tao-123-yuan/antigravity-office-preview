import type {
  AppStateData,
  BoxComment,
  DirectoryListing,
  DocumentMeta,
  DraftCommentState,
  PageWordSpan,
  RenderedPage,
  SearchResultData,
  ThumbnailItem,
} from './types';
import {
  ICONS,
  engineDisplayName,
  esc,
  formatBytes,
  isSafeImageDataUri,
  typeBadgeHtml,
} from './utils';

export type ViewMode = 'single' | 'scroll';
export type ZoomMode = 'fit' | 'fit-width' | 'fit-height' | 'custom';
export type DrawerTab = 'thumbs' | 'outline' | 'search' | 'comments';
export type HomeTab = 'recent' | 'browse';
export type LoadingDocKind = 'ppt' | 'word' | 'generic';

export interface FitButtonState {
  title: string;
  icon: 'fitPage' | 'fitWidth' | 'fitHeight';
  active: boolean;
}

export function renderLoadingOverlayHtml(
  msg: string,
  kind: LoadingDocKind,
  overViewer: boolean,
): string {
  const skeletonInner =
    kind === 'word'
      ? `<div class="ls-doc-lines">
           <div class="ls-bar ls-title"></div>
           <div class="ls-bar ls-sub"></div>
           <div class="ls-gap"></div>
           <div class="ls-bar w100"></div>
           <div class="ls-bar w92"></div>
           <div class="ls-bar w96"></div>
           <div class="ls-bar w74"></div>
           <div class="ls-gap"></div>
           <div class="ls-bar w100"></div>
           <div class="ls-bar w86"></div>
           <div class="ls-bar w62"></div>
         </div>`
      : `<div class="ls-slide-layout">
           <div class="ls-slide-head">
             <div class="ls-accent-pill"></div>
             <div class="ls-bar ls-slide-title"></div>
           </div>
           <div class="ls-slide-cols">
             <div class="ls-slide-block"></div>
             <div class="ls-slide-lines">
               <div class="ls-bar w100"></div>
               <div class="ls-bar w86"></div>
               <div class="ls-bar w70"></div>
               <div class="ls-bar w92"></div>
             </div>
           </div>
         </div>`;

  return `
    <div class="loading-overlay${overViewer ? ' over-viewer' : ''}" data-kind="${kind}" role="status" aria-live="polite">
      <div class="loading-stage">
        <div class="ls-card ${kind}">
          ${skeletonInner}
          <div class="ls-sheen"></div>
        </div>
        <div class="ls-footer">
          <div class="ls-track"><div class="ls-runner ${kind}"></div></div>
          <div class="loading-msg">${esc(msg)}</div>
        </div>
      </div>
    </div>`;
}

export interface HomeTemplateProps {
  appState: AppStateData | null;
  homeTab: HomeTab;
  dirListing: DirectoryListing | null;
  errorMessage: string;
  oversizedFileName: string;
}

export function renderHomeHtml(props: HomeTemplateProps): string {
  const { appState, homeTab, dirListing, errorMessage, oversizedFileName } = props;
  const engines = appState?.engines;
  const pref = appState?.preferred_engine || 'auto';
  const recents = appState?.recent_files || [];
  const quickFolders = appState?.quick_folders || [];

  const officeOk = Boolean(engines?.office?.available);
  const officeLabel = engines?.office?.label?.includes('WPS') ? 'WPS Office' : 'MS Office';
  const loOk = Boolean(engines?.libreoffice?.available);

  const errorHtml = errorMessage
    ? `<div class="error-banner" role="alert">
        <span>${esc(errorMessage)}</span>
        <div style="display:flex;align-items:center;gap:6px;flex-shrink:0;">
          ${
            oversizedFileName
              ? `<button class="btn btn-primary btn-xs" id="btn-pick-oversized">从磁盘打开</button>`
              : ''
          }
          <button class="icon-btn" id="btn-dismiss-err" title="关闭" aria-label="关闭错误提示">${ICONS.close}</button>
        </div>
      </div>`
    : '';

  let tabBodyHtml = '';
  if (homeTab === 'recent') {
    if (recents.length === 0) {
      tabBodyHtml = `<div class="empty-box">暂无最近预览记录。<br/>点击上方「选择本地文件」、把 PPT / Word 拖进来，或直接点击对话与右侧文件栏中的文档。</div>`;
    } else {
      tabBodyHtml = `<div class="file-list">${recents
        .map(
          (r) => `
        <div class="file-row${r.exists === false ? ' missing' : ''}" role="button" tabindex="0" data-open-path="${esc(r.file_path)}" title="${esc(r.file_path)}">
          ${typeBadgeHtml(r.file_type)}
          <div class="file-info">
            <div class="file-name">${esc(r.file_name)}</div>
            <div class="file-meta">${r.page_count} 页 · ${esc(engineDisplayName(r.engine_used))} · ${formatBytes(r.file_size)}</div>
          </div>
          <button class="icon-btn btn-remove-recent" data-remove-path="${esc(r.file_path)}" title="移除记录" aria-label="移除最近记录">${ICONS.trash}</button>
        </div>`,
        )
        .join('')}</div>`;
    }
  } else {
    const entries = dirListing?.entries || [];
    tabBodyHtml = `
      <div class="folder-toolbar">
        <div class="quick-folder-row">
          ${quickFolders
            .map(
              (f) =>
                `<button class="btn btn-secondary btn-xs" data-dir-path="${esc(f.path)}">${ICONS.folder}<span>${esc(f.label)}</span></button>`,
            )
            .join('')}
          <button class="btn btn-secondary btn-xs" data-dir-path="">此电脑</button>
        </div>
        <div class="crumb-bar">
          ${
            dirListing?.current_path
              ? `<button class="btn btn-ghost btn-xs" data-dir-path="${esc(dirListing.parent_path)}" title="上一级">↑ 上级</button>`
              : ''
          }
          <span class="crumb-path">${esc(dirListing?.current_path || '选择磁盘或常用目录')}</span>
        </div>
      </div>
      <div class="file-list">
        ${
          entries.length === 0
            ? `<div class="empty-box">此目录下没有可预览的 PPT / Word 文档</div>`
            : entries
                .map((e) =>
                  e.is_dir
                    ? `<button class="file-row" data-dir-path="${esc(e.path)}">
                        ${ICONS.folder}
                        <div class="file-info"><div class="file-name">${esc(e.name)}</div></div>
                      </button>`
                    : `<button class="file-row" data-open-path="${esc(e.path)}">
                        ${typeBadgeHtml(e.file_type || 'word')}
                        <div class="file-info">
                          <div class="file-name">${esc(e.name)}</div>
                          <div class="file-meta">${formatBytes(e.file_size)} · ${esc((e.modified_at || '').replace('T', ' '))}</div>
                        </div>
                      </button>`,
                )
                .join('')
        }
      </div>`;
  }

  return `
    <div class="home-view">
      <div class="home-header">
        <div class="brand">
          <div class="brand-mark">WP</div>
          <div>
            <div class="brand-title">Office 高保真预览</div>
            <div class="brand-sub">PowerPoint · Word 原生级排版还原</div>
          </div>
        </div>
        <div class="engine-select-wrap">
          <select class="select-ctrl" id="home-engine-select" title="选择高保真渲染引擎" aria-label="选择高保真渲染引擎">
            <option value="auto"${pref === 'auto' ? ' selected' : ''}>自动 (优先本机 Office)</option>
            <option value="office"${pref === 'office' ? ' selected' : ''}${officeOk ? '' : ' disabled'}>${esc(officeLabel)}</option>
            <option value="libreoffice"${pref === 'libreoffice' ? ' selected' : ''}${loOk ? '' : ' disabled'}>LibreOffice</option>
          </select>
        </div>
      </div>

      ${errorHtml}

      <div class="dropzone" id="home-dropzone">
        <div class="dropzone-title">拖放 PPT / Word 文档到此处，或选择本地文件</div>
        <div class="dropzone-hint">支持 .pptx · .ppt · .pptm · .ppsx · .pps · .odp · .docx · .doc · .docm · .rtf · .odt</div>
        <div class="dropzone-actions">
          <button class="btn btn-primary" id="btn-pick-native">${ICONS.folder}<span>选择本地文件…</span></button>
          <button class="btn btn-secondary" id="btn-pick-upload">${ICONS.upload}<span>导入副本</span></button>
          <input type="file" id="hidden-file-input" accept=".pptx,.ppt,.pptm,.ppsx,.pps,.odp,.docx,.doc,.docm,.rtf,.odt" style="display:none" />
        </div>
        <div class="path-bar">
          <input class="text-input" id="path-input" type="text" placeholder="或直接粘贴完整路径，例如 D:\\docs\\方案.pptx 并按回车…" />
          <button class="btn btn-secondary" id="btn-open-path">打开</button>
        </div>
        <div class="engine-chips">
          <span class="pill"><span class="dot ${officeOk ? 'on' : 'off'}"></span>${esc(officeLabel)} ${officeOk ? '就绪' : '未检测到'}</span>
          <span class="pill"><span class="dot ${loOk ? 'on' : 'off'}"></span>LibreOffice ${loOk ? '就绪' : '未检测到'}</span>
        </div>
      </div>

      <div class="home-tabs">
        <button class="tab-btn${homeTab === 'recent' ? ' active' : ''}" data-home-tab="recent">最近打开 (${recents.length})</button>
        <button class="tab-btn${homeTab === 'browse' ? ' active' : ''}" data-home-tab="browse">浏览文件夹</button>
      </div>

      ${tabBodyHtml}
    </div>`;
}

export interface ViewerTemplateProps {
  doc: DocumentMeta;
  isHostFileMode: boolean;
  viewMode: ViewMode;
  fitBtn: FitButtonState;
  liveZoomPct: number;
  currentPage: number;
  drawerOpen: boolean;
  drawerTab: DrawerTab;
  searchOpen: boolean;
  searchQuery: string;
  searchResult: SearchResultData | null;
  activeSearchHitIdx: number;
  notesOpen: boolean;
  notesBodyText: string;
  boxSelectMode: boolean;
  comments: BoxComment[];
  draftPopover: DraftCommentState | null;
  syncStatusText: string;
  canSendMessage: boolean;
  canUpdateContext: boolean;
  stageTopPx: number;
  shouldMountPage: (pageNum: number) => boolean;
  getPageBox: (pageNum: number) => { width: number; height: number; dpi: number; pct: number };
  getBestCachedImage: (docKey: string, pageNum: number) => RenderedPage | null;
  getHighlightsForPage: (pageNum: number) => number[][];
  getThumb: (docKey: string, pageNum: number) => ThumbnailItem | undefined;
  getPageWords: (docKey: string, pageNum: number) => PageWordSpan[] | undefined;
}

export function renderTextLayerInnerHtml(
  spans: PageWordSpan[] | undefined,
  cardH: number,
): string {
  if (!spans || spans.length === 0) return '';
  return spans
    .map(([x0, y0, x1, y1, text]) => {
      const boxH = Math.max(8, (y1 - y0) * cardH);
      const fontSize = Math.max(7, Math.round(boxH * 0.82 * 10) / 10);
      return `<span class="text-span" style="left:${(x0 * 100).toFixed(3)}%;top:${(y0 * 100).toFixed(3)}%;width:${((x1 - x0) * 100).toFixed(3)}%;height:${((y1 - y0) * 100).toFixed(3)}%;font-size:${fontSize}px;">${esc(text)}</span>`;
    })
    .join('');
}

export function renderViewerHtml(p: ViewerTemplateProps): string {
  const { doc } = p;
  const isNarrow = window.innerWidth < 720;
  const pageMeta = doc.pages[p.currentPage - 1];
  const hasNotes = Boolean(pageMeta?.has_notes);
  const hasAnyNotes =
    doc.file_type === 'ppt' && doc.pages.some((pg) => pg.has_notes);
  const canAnnotate = p.canUpdateContext || p.canSendMessage;
  const commentCount = p.comments.length;

  const fitBtnIcon = ICONS[p.fitBtn.icon];

  const searchBarHtml = p.searchOpen
    ? `<div class="search-bar-wrap">
        <div class="search-bar" role="search">
          <input class="search-bar-input" id="search-input" type="text" value="${esc(p.searchQuery)}" placeholder="搜索文档内容（Enter 定位，Shift+Enter 上一处）" aria-label="搜索文档内容" />
          <span class="search-count">${
            p.searchResult
              ? p.searchResult.results.length > 0
                ? `${p.activeSearchHitIdx + 1}/${p.searchResult.results.length}`
                : '0'
              : ''
          }</span>
          <button class="pill-icon-btn" id="btn-search-prev" title="上一处" aria-label="上一处匹配"${!p.searchResult?.results.length ? ' disabled' : ''}>${ICONS.up}</button>
          <button class="pill-icon-btn" id="btn-search-next" title="下一处" aria-label="下一处匹配"${!p.searchResult?.results.length ? ' disabled' : ''}>${ICONS.down}</button>
          <button class="pill-icon-btn" id="btn-search-close" title="关闭搜索" aria-label="关闭搜索">${ICONS.close}</button>
        </div>
      </div>`
    : '';

  const drawerHtml = p.drawerOpen ? renderDrawerHtml(p, isNarrow) : '';

  const stageHtml =
    p.viewMode === 'single'
      ? `<div class="stage-single">${renderPageCardHtml(p, p.currentPage)}</div>`
      : `<div class="stage-scroll">${doc.pages.map((pg) => renderPageCardHtml(p, pg.page)).join('')}</div>`;

  const syncPillHtml = p.syncStatusText
    ? `<div class="sync-pill" role="status"><div class="spinner spinner-sm"></div><span>${esc(p.syncStatusText)}</span></div>`
    : '';

  const notesHtml = p.notesOpen && hasAnyNotes ? renderNotesSheetHtml(p) : '';

  return `
    <div class="viewer-shell">
      <div class="viewer-toolbar">
        <div class="vt-left">
          ${
            p.isHostFileMode
              ? ''
              : `<button class="vt-icon-btn" id="btn-go-home" title="返回文档列表" aria-label="返回文档列表">${ICONS.home}</button>`
          }
          <button class="vt-icon-btn${p.drawerOpen ? ' active' : ''}" id="btn-toggle-drawer" title="缩略图与目录大纲 (B)" aria-label="切换缩略图与大纲抽屉" aria-pressed="${p.drawerOpen}">${ICONS.sidebar}</button>
          <button class="vt-icon-btn${p.searchOpen ? ' active' : ''}" id="btn-toggle-search" title="全文搜索 (Ctrl+F)" aria-label="全文搜索" aria-pressed="${p.searchOpen}">${ICONS.search}</button>
          <button class="vt-icon-btn" id="btn-toggle-viewmode" title="${p.viewMode === 'single' ? '切换为连续滚动阅读' : '切换为单页模式'}" aria-label="${p.viewMode === 'single' ? '切换为连续滚动阅读' : '切换为单页模式'}">
            ${p.viewMode === 'single' ? ICONS.scrollMode : ICONS.singleMode}
          </button>
          ${
            p.isHostFileMode
              ? ''
              : `<span class="vt-doc-name" title="${esc(doc.file_path || doc.file_name)}">${esc(doc.file_name)}</span>`
          }
        </div>

        <div class="vt-center">
          <div class="pdf-pill">
            <button class="pill-icon-btn" id="btn-prev-page" title="上一页 (←)" aria-label="上一页"${p.currentPage <= 1 ? ' disabled' : ''}>${ICONS.prev}</button>
            <div class="pill-page-box">
              <input class="pill-num-input" id="page-num-input" type="text" inputmode="numeric" value="${p.currentPage}" title="输入页码回车跳转" aria-label="当前页码" />
              <span class="pill-total-label">/ ${doc.page_count}</span>
            </div>
            <button class="pill-icon-btn" id="btn-next-page" title="下一页 (→)" aria-label="下一页"${p.currentPage >= doc.page_count ? ' disabled' : ''}>${ICONS.next}</button>

            <span class="pill-sep"></span>

            <button class="pill-icon-btn" id="btn-zoom-out" title="缩小 (-)" aria-label="缩小">${ICONS.zoomOut}</button>
            <input class="pill-zoom-input" id="zoom-pct-input" type="text" inputmode="numeric" value="${p.liveZoomPct}%" title="缩放比例（可输入百分比如 120 回车）" aria-label="缩放百分比" />
            <button class="pill-icon-btn" id="btn-zoom-in" title="放大 (+)" aria-label="放大">${ICONS.zoomIn}</button>

            <button class="pill-icon-btn${p.fitBtn.active ? ' active' : ''}" id="btn-zoom-fit" title="${esc(p.fitBtn.title)}" aria-label="${esc(p.fitBtn.title)}">
              ${fitBtnIcon}
            </button>
          </div>
        </div>

        <div class="vt-right">
          ${
            hasAnyNotes
              ? `<button class="vt-icon-btn${p.notesOpen ? ' active' : ''}${hasNotes ? '' : ' muted'}" id="btn-toggle-notes" title="${hasNotes ? '查看本页演讲者备注' : '演讲者备注（本页暂无）'}" aria-label="演讲者备注" aria-pressed="${p.notesOpen}">
                  ${ICONS.notes}
                </button>`
              : ''
          }
          ${
            canAnnotate
              ? `<button class="vt-icon-btn${p.boxSelectMode ? ' pen-active' : ''}" id="btn-box-select" title="${p.boxSelectMode ? '正在框选批注（拖拽画框，按 Esc 退出）' : '框选批注 (P，或按住 Shift+拖拽)'}" aria-label="框选批注" aria-pressed="${p.boxSelectMode}">
                  ${ICONS.pen}
                </button>`
              : ''
          }
          ${
            commentCount > 0
              ? `<button class="comment-count-chip" id="btn-open-comments" title="查看全部 ${commentCount} 条框选批注" aria-label="查看 ${commentCount} 条框选批注">${commentCount}</button>`
              : ''
          }
          <button class="vt-icon-btn" id="btn-reconvert" title="重新渲染当前文档" aria-label="重新渲染当前文档">
            ${ICONS.refresh}
          </button>
        </div>
      </div>

      ${searchBarHtml}

      <div class="viewer-body">
        ${drawerHtml}
        <div class="stage-wrapper" id="stage-wrapper">
          <div class="stage-container${p.boxSelectMode ? ' box-select-active' : ''}" id="stage-container">
            ${stageHtml}
          </div>
          ${syncPillHtml}
          ${
            p.viewMode === 'single'
              ? `<button class="slide-nav-btn prev" id="btn-float-prev" title="上一页 (←)" aria-label="上一页"${p.currentPage <= 1 ? ' disabled' : ''}>${ICONS.prev}</button>
                 <button class="slide-nav-btn next" id="btn-float-next" title="下一页 (→)" aria-label="下一页"${p.currentPage >= doc.page_count ? ' disabled' : ''}>${ICONS.next}</button>`
              : ''
          }
        </div>
      </div>

      ${notesHtml}
      ${renderDraftPopoverHtml(p)}
    </div>`;
}

function renderDrawerHtml(p: ViewerTemplateProps, isOverlay: boolean): string {
  const { doc } = p;
  let bodyHtml = '';

  if (p.drawerTab === 'thumbs') {
    bodyHtml = doc.pages
      .map((pg) => {
        const thumb = p.getThumb(doc.doc_key, pg.page);
        const ratio = pg.aspect > 0 ? pg.aspect : 0.71;
        const active = pg.page === p.currentPage ? ' active' : '';
        return `
          <button class="thumb-card${active}" data-page="${pg.page}">
            <div class="thumb-frame" data-thumb-page="${pg.page}" style="aspect-ratio:${ratio};">
              ${
                thumb && isSafeImageDataUri(thumb.data_uri)
                  ? `<img src="${esc(thumb.data_uri)}" alt="第 ${pg.page} 页" draggable="false" />`
                  : `<div class="thumb-placeholder"></div>`
              }
            </div>
            <div class="thumb-footer">
              <span>P${pg.page}</span>
              <span class="thumb-tags">
                ${pg.is_hidden ? `<span class="mini-tag">隐藏</span>` : ''}
                ${pg.has_notes ? `<span class="mini-tag">备注</span>` : ''}
              </span>
            </div>
          </button>`;
      })
      .join('');
  } else if (p.drawerTab === 'outline') {
    if (doc.outline.length === 0) {
      bodyHtml = `<div class="empty-box">该文档未包含目录大纲</div>`;
    } else {
      bodyHtml = doc.outline
        .map((item) => {
          const pad = Math.max(0, Math.min(item.level - 1, 4)) * 12 + 8;
          const active = item.page === p.currentPage ? ' active' : '';
          return `
            <button class="outline-item${active}" data-page="${item.page}" style="padding-left:${pad}px;" title="${esc(item.title)}">
              <span class="outline-title">${esc(item.title)}</span>
              <span class="outline-page">P${item.page}</span>
            </button>`;
        })
        .join('');
    }
  } else if (p.drawerTab === 'comments') {
    if (p.comments.length === 0) {
      bodyHtml = `<div class="empty-box">暂无框选批注。<br/>点击顶部钢笔图标或按住 Shift 拖拽即可框选页面区域写评论。</div>`;
    } else {
      bodyHtml = `
        <div class="comment-drawer-bar">
          ${
            p.canSendMessage
              ? `<button class="cp-pill-primary" id="btn-send-all-comments" style="height:26px;padding:0 12px;font-size:11.5px;">全部提问</button>`
              : `<span style="font-size:11.5px;color:var(--text-tertiary);">共 ${p.comments.length} 条</span>`
          }
          <button class="cp-text-btn" id="btn-clear-all-comments" style="font-size:11.5px;">清空</button>
        </div>
        ${p.comments
          .map((c, idx) => {
            const num = idx + 1;
            const safePage = Math.max(1, Math.floor(Number(c.page) || 1));
            const safePreview = isSafeImageDataUri(c.preview_data_uri, 260_000)
              ? c.preview_data_uri
              : '';
            const safeText = typeof c.text === 'string' ? c.text : '';
            const active = p.draftPopover?.editId === c.id ? ' active' : '';
            return `
              <div class="comment-list-card${active}" role="button" tabindex="0" data-jump-comment="${esc(c.id)}" data-page="${safePage}">
                <div class="comment-list-head">
                  <span><span class="comment-num-dot">${num}</span>第 ${safePage} 页</span>
                  <button class="notes-close-btn btn-del-comment" data-del-comment="${esc(c.id)}" title="删除" aria-label="删除批注" style="width:22px;height:22px;">${ICONS.trash}</button>
                </div>
                ${
                  safePreview
                    ? `<img class="comment-list-thumb" src="${esc(safePreview)}" alt="框选缩略图" />`
                    : ''
                }
                <div class="comment-list-body">${esc(c.comment || '（仅框选区域）')}</div>
                ${
                  safeText
                    ? `<div class="comment-list-excerpt">${esc(safeText.replace(/\s+/g, ' '))}</div>`
                    : ''
                }
              </div>`;
          })
          .join('')}`;
    }
  } else {
    const results = p.searchResult?.results || [];
    if (!p.searchQuery) {
      bodyHtml = `<div class="empty-box">输入关键词搜索全文</div>`;
    } else if (results.length === 0) {
      bodyHtml = `<div class="empty-box">未找到「${esc(p.searchQuery)}」</div>`;
    } else {
      bodyHtml = results
        .map(
          (hit, hitIdx) => `
          <button class="search-hit-item${hitIdx === p.activeSearchHitIdx ? ' active' : ''}" data-page="${hit.page}" data-hit-idx="${hitIdx}">
            <div class="search-hit-head">
              <span>第 ${hit.page} 页${hit.in_notes ? ' (含备注)' : ''}</span>
              <span>${hit.count} 处</span>
            </div>
            <div class="search-hit-snippet">${esc(hit.snippet)}</div>
          </button>`,
        )
        .join('');
    }
  }

  return `
    <aside class="nav-drawer${isOverlay ? ' overlay-mode' : ''}" aria-label="文档导航">
      <div class="drawer-tabs" role="tablist">
        <button class="drawer-tab${p.drawerTab === 'thumbs' ? ' active' : ''}" data-drawer-tab="thumbs" role="tab">缩略图</button>
        <button class="drawer-tab${p.drawerTab === 'outline' ? ' active' : ''}" data-drawer-tab="outline" role="tab">大纲</button>
        ${
          p.comments.length > 0
            ? `<button class="drawer-tab${p.drawerTab === 'comments' ? ' active' : ''}" data-drawer-tab="comments" role="tab">批注(${p.comments.length})</button>`
            : ''
        }
        ${
          p.searchResult
            ? `<button class="drawer-tab${p.drawerTab === 'search' ? ' active' : ''}" data-drawer-tab="search" role="tab">搜索(${p.searchResult.results.length})</button>`
            : ''
        }
      </div>
      <div class="drawer-content" id="drawer-scroll-content">
        ${bodyHtml}
      </div>
    </aside>`;
}

function renderPageCardHtml(p: ViewerTemplateProps, pageNum: number): string {
  const { doc } = p;
  const box = p.getPageBox(pageNum);
  const mounted = p.shouldMountPage(pageNum);
  const cached = mounted ? p.getBestCachedImage(doc.doc_key, pageNum) : null;
  const highlights = p.getHighlightsForPage(pageNum);
  const words = mounted ? p.getPageWords(doc.doc_key, pageNum) : undefined;

  const hlHtml =
    highlights.length > 0
      ? `<div class="highlight-layer">${highlights
          .filter((b) => b.length >= 4)
          .map((b) => {
            const x0 = b[0] ?? 0;
            const y0 = b[1] ?? 0;
            const x1 = b[2] ?? 0;
            const y1 = b[3] ?? 0;
            return `<div class="highlight-box" style="left:${(x0 * 100).toFixed(3)}%;top:${(y0 * 100).toFixed(3)}%;width:${((x1 - x0) * 100).toFixed(3)}%;height:${((y1 - y0) * 100).toFixed(3)}%;"></div>`;
          })
          .join('')}</div>`
      : '';

  const pageCommentsHtml = p.comments
    .map((c, idx) => ({ c, num: idx + 1 }))
    .filter(({ c }) => c.page === pageNum && Array.isArray(c.box) && c.box.length === 4)
    .map(({ c, num }) => {
      const [x0, y0, x1, y1] = c.box;
      const selected = p.draftPopover?.editId === c.id ? ' selected' : '';
      return `<div class="comment-box${selected}" data-comment-id="${esc(c.id)}" title="${num}. ${esc(c.comment || '点击编辑评论')}" style="left:${(x0 * 100).toFixed(3)}%;top:${(y0 * 100).toFixed(3)}%;width:${((x1 - x0) * 100).toFixed(3)}%;height:${((y1 - y0) * 100).toFixed(3)}%;"><span class="comment-pin">${num}</span></div>`;
    })
    .join('');

  const draftBoxHtml =
    p.draftPopover &&
    p.draftPopover.mode === 'create' &&
    p.draftPopover.page === pageNum
      ? (() => {
          const [x0, y0, x1, y1] = p.draftPopover.box;
          return `<div class="comment-box draft-box" style="left:${(x0 * 100).toFixed(3)}%;top:${(y0 * 100).toFixed(3)}%;width:${((x1 - x0) * 100).toFixed(3)}%;height:${((y1 - y0) * 100).toFixed(3)}%;"></div>`;
        })()
      : '';

  const placeholderHtml = mounted
    ? `<div class="page-placeholder"><div class="page-placeholder-sheen"></div><span>第 ${pageNum} 页</span></div>`
    : `<div class="page-placeholder"><span>第 ${pageNum} 页</span></div>`;

  return `
    <div class="page-card" data-page="${pageNum}" style="width:${box.width}px;height:${box.height}px;">
      <div class="page-surface">
        ${
          cached && isSafeImageDataUri(cached.data_uri)
            ? `<img class="page-img" src="${esc(cached.data_uri)}" alt="第 ${pageNum} 页" draggable="false" />`
            : placeholderHtml
        }
        <div class="text-select-layer" data-text-page="${pageNum}">${renderTextLayerInnerHtml(words, box.height)}</div>
        ${hlHtml}
      </div>
      <div class="annotation-layer">${pageCommentsHtml}${draftBoxHtml}</div>
    </div>`;
}

export function computeDraftPopoverCoords(
  d: DraftCommentState,
  stageTopPx: number,
): { left: number; top: number } {
  const popW = Math.min(344, window.innerWidth - 24);
  const lineCount = Math.min(
    5,
    Math.max(
      1,
      d.comment.split('\n').length + Math.floor(d.comment.length / 26),
    ),
  );
  const estPopH = Math.min(200, 98 + (lineCount - 1) * 20);
  const minTop = Math.max(54, stageTopPx + 8);
  const left = Math.max(
    12,
    Math.min(d.anchorX - popW / 2, window.innerWidth - popW - 12),
  );
  const preferBelow = d.anchorY + 10 + estPopH <= window.innerHeight - 12;
  const top = preferBelow
    ? Math.max(minTop, d.anchorY + 10)
    : Math.max(
        minTop,
        Math.min(d.anchorY - estPopH - 12, window.innerHeight - estPopH - 12),
      );
  return { left: Math.round(left), top: Math.round(top) };
}

function renderDraftPopoverHtml(p: ViewerTemplateProps): string {
  const d = p.draftPopover;
  if (!d) return '';
  const { left, top } = computeDraftPopoverCoords(d, p.stageTopPx);

  const hasText = d.comment.trim().length > 0;
  const primaryLabel = d.mode === 'edit' ? '保存评论' : '添加评论';

  return `
    <div class="comment-popover" id="comment-popover" role="dialog" aria-label="框选批注" style="left:${left}px;top:${top}px;">
      <textarea class="cp-textarea" id="comment-draft-input" rows="1" placeholder="输入评论">${esc(d.comment)}</textarea>
      <div class="cp-actions">
        <div class="cp-actions-left">
          <button class="cp-text-btn" id="cp-btn-cancel">取消</button>
          ${
            d.mode === 'edit' && d.editId
              ? `<button class="cp-text-btn danger" id="cp-btn-delete">删除</button>`
              : ''
          }
        </div>
        <div class="cp-actions-right">
          ${
            p.canSendMessage && p.canUpdateContext
              ? `<button class="cp-pill-secondary" id="cp-btn-send" title="保存并立即发送到左侧对话 (Ctrl+Enter)">直接问</button>`
              : ''
          }
          ${
            p.canUpdateContext
              ? `<button class="cp-pill-primary${hasText ? '' : ' soft'}" id="cp-btn-save">${primaryLabel}</button>`
              : p.canSendMessage
                ? `<button class="cp-pill-primary${hasText ? '' : ' soft'}" id="cp-btn-send">${primaryLabel}</button>`
                : ''
          }
        </div>
      </div>
    </div>`;
}

function renderNotesSheetHtml(p: ViewerTemplateProps): string {
  return `
    <div class="notes-sheet-wrap">
      <div class="notes-drawer">
        <div class="notes-header">
          <div class="notes-title-row">
            ${ICONS.notes}
            <span>演讲者备注</span>
            <span class="notes-page-badge" id="notes-page-badge">P${p.currentPage}</span>
          </div>
          <div class="notes-actions">
            <button class="notes-copy-pill" id="btn-copy-drawer-text">${ICONS.copy}<span>复制</span></button>
            <button class="notes-close-btn" id="btn-close-notes" title="收起" aria-label="收起演讲者备注">${ICONS.close}</button>
          </div>
        </div>
        <div class="notes-body" id="notes-drawer-body">${esc(p.notesBodyText)}</div>
      </div>
    </div>`;
}
