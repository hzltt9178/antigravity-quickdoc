/* QuickDoc sidecar UI — offline only, no external resources. */
(function () {
  'use strict';

  // ------------------------------------------------------------------
  // basics
  // ------------------------------------------------------------------
  function getSidecarSearch() {
    if (typeof window.__ANTIGRAVITY_SIDECAR_SEARCH__ === 'string' && window.__ANTIGRAVITY_SIDECAR_SEARCH__) {
      var raw = window.__ANTIGRAVITY_SIDECAR_SEARCH__;
      return raw.charAt(0) === '?' ? raw : '?' + raw;
    }
    return location.search || '';
  }
  var SIDECAR_CFG = (function () {
    var injected = (typeof window.__ANTIGRAVITY_SIDECAR_CONFIG__ === 'object' && window.__ANTIGRAVITY_SIDECAR_CONFIG__)
      ? window.__ANTIGRAVITY_SIDECAR_CONFIG__ : null;
    var params = new URLSearchParams(getSidecarSearch());
    return {
      token: (injected && typeof injected.token === 'string' ? injected.token : '') || params.get('token') || '',
      conversationId: (injected && typeof injected.conversationId === 'string' ? injected.conversationId : '') || params.get('conversationId') || ''
    };
  })();
  var TOKEN = SIDECAR_CFG.token;
  var $ = function (s, r) { return (r || document).querySelector(s); };
  var $$ = function (s, r) { return Array.prototype.slice.call((r || document).querySelectorAll(s)); };
  var ESC_MAP = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' };
  var esc = function (v) { return String(v == null ? '' : v).replace(/[&<>"']/g, function (c) { return ESC_MAP[c]; }); };
  var norm = function (v) { return String(v == null ? '' : v).replace(/\s+/g, ''); };

  var state = {
    info: {}, recent: [], path: '', meta: null, parse: null, openSeq: 0,
    baseMtimeMs: 0, baseContent: '', content: '', lineEnding: '\n', baseSheetsJson: '',
    sheets: null, sheetLinks: [], sheetFormulas: [], sheetEdits: new Map(), sheetOps: [], currentSheet: 0, sheetRowLimit: 500, sheetColLimit: 80,
    sheetSel: null, sheetDragging: false, sheetFilters: new Map(), sheetHeaderRow: true, sheetFilterPopCol: -1,
    mode: 'preview', variant: 'fast', sourceMode: false,
    dirty: false, edits: new Map(), noteEdits: new Map(),
    pptOps: [], pptClientSeq: 0, pptActiveSlide: 0, pptOrderChanged: false,
    zoom: 1, appliedDocZoom: 1, rotate: 0, bgIndex: 0,
    htmlScrollTop: 0, pendingHtmlAnchor: '', pendingHtmlScrollTop: null, htmlFindTotal: 0, htmlFindIndex: 0,
    outline: [], pdfDoc: null, pdfPages: [], pdfContainer: null, pdfTask: null,
    pdfRenderSeq: 0, pdfJumpSeq: 0,
    pdfRefs: null, pdfRefsPromise: null, pdfTocOffsets: new Map(), docxRefs: new Map(),
    navBack: [], navForward: [], tipTarget: null,
    drawerOpen: false, watchTimer: 0, watchInFlight: false, watchSeq: 0,
    savedDiff: null, morphing: false, morphTimer: 0,
    toastTimer: 0, findTerm: '', findMatches: [], findIndex: 0,
    findReplaceOpen: false, findCaseSensitive: false,
    quoteText: '', quoteLockUntil: 0, quotes: [], quoteNextId: 1, quoteSending: false,
    switchItems: [], switchIndex: 0,
    mdPrefix: '', mdBlocks: null, theme: 'light', mediaQuery: null, zoomTimer: 0,
    updateStatus: null, updatePanelOpen: false, updatePollTimer: 0, updateCheckPollCount: 0, updatePollErrCount: 0,
    updateChecking: false, updateRestarting: false, updateRestartHint: '', lastUpdateFetchAt: 0
  };

  var EDITABLE_KINDS = { docx: 1, pptx: 1, sheet: 1, markdown: 1, html: 1, code: 1 };
  var MODE_KINDS = { docx: 1, pptx: 1, sheet: 1, markdown: 1, html: 1 };
  var VARIED_KINDS = { docx: 1, pptx: 1 };

  // ------------------------------------------------------------------
  // network / asset helpers
  // ------------------------------------------------------------------
  function withToken(url) {
    if (!TOKEN) return url;
    return url + (url.indexOf('?') >= 0 ? '&' : '?') + 'token=' + encodeURIComponent(TOKEN);
  }
  function headers(extra) {
    var h = Object.assign({}, extra || {});
    if (TOKEN) h['x-sidecar-token'] = TOKEN;
    return h;
  }
  async function apiGet(url, timeoutMs) {
    var ctrl = typeof AbortController === 'function' ? new AbortController() : null;
    var timer = ctrl ? setTimeout(function () { ctrl.abort(); }, timeoutMs || 20000) : 0;
    try {
      var r = await fetch(withToken(url), {
        headers: headers(),
        cache: 'no-store',
        signal: ctrl ? ctrl.signal : undefined
      });
      var body = {};
      try { body = await r.json(); } catch (e) { /* empty */ }
      if (!r.ok) {
        var e1 = new Error(body.error || ('HTTP ' + r.status));
        e1.status = r.status; e1.body = body; throw e1;
      }
      return body;
    } catch (err) {
      if (err && err.name === 'AbortError') throw new Error('加载超时，请重试或用系统默认应用打开');
      throw err;
    } finally {
      if (timer) clearTimeout(timer);
    }
  }
  async function apiPost(url, payload) {
    var r = await fetch(withToken(url), {
      method: 'POST',
      headers: headers({ 'Content-Type': 'application/json' }),
      body: JSON.stringify(payload)
    });
    var body = {};
    try { body = await r.json(); } catch (e) { /* empty */ }
    if (!r.ok) {
      var e2 = new Error(body.error || ('HTTP ' + r.status));
      e2.status = r.status; e2.body = body; throw e2;
    }
    return body;
  }
  function htmlPreviewUrl(anchor) {
    var u = withToken('/api/file/html-preview?path=' + encodeURIComponent(state.path));
    if (anchor) u += '#' + encodeURIComponent(String(anchor).replace(/^#/, ''));
    return u;
  }
  function isSvg() {
    return !!(state.meta && String(state.meta.ext || '').toLowerCase() === '.svg');
  }
  function isPdfViewActive() {
    var k = state.parse ? state.parse.kind : '';
    return k === 'pdf' || k === 'office-pdf' || (!!VARIED_KINDS[k] && state.variant === 'office-pdf');
  }
  function rawUrl() { return withToken('/api/file/raw?path=' + encodeURIComponent(state.path)); }

  var loadedScripts = new Map();
  function loadScript(src) {
    if (loadedScripts.has(src)) return loadedScripts.get(src);
    var p = new Promise(function (resolve, reject) {
      var s = document.createElement('script');
      s.src = src;
      s.onload = function () { resolve(); };
      s.onerror = function () { reject(new Error('无法加载 ' + src)); };
      document.head.appendChild(s);
    });
    loadedScripts.set(src, p);
    return p;
  }
  function loadStyle(href) {
    if ($('link[data-qd-css="' + href + '"]')) return Promise.resolve();
    return new Promise(function (resolve) {
      var l = document.createElement('link');
      l.rel = 'stylesheet'; l.href = href; l.setAttribute('data-qd-css', href);
      l.onload = resolve; l.onerror = resolve;
      document.head.appendChild(l);
    });
  }

  function toast(msg) {
    var t = $('#tbToast');
    if (!t) return;
    t.textContent = msg;
    t.classList.remove('hidden');
    clearTimeout(state.toastTimer);
    state.toastTimer = setTimeout(function () { t.classList.add('hidden'); }, 2800);
  }
  function resolveConversationId() {
    try {
      var s = window.sidecar;
      var id = (s && s.conversationId) ||
        (s && typeof s.getConversationId === 'function' && s.getConversationId()) ||
        SIDECAR_CFG.conversationId || '';
      return typeof id === 'string' ? id : '';
    } catch (e) {
      return SIDECAR_CFG.conversationId || '';
    }
  }

  // ------------------------------------------------------------------
  // theme
  // ------------------------------------------------------------------
  function syncHljsTheme() {
    var link = $('#hljsTheme');
    if (link) link.href = state.theme === 'dark' ? '/vendor/hljs-dark.css' : '/vendor/hljs-light.css';
  }
  function detectTheme() {
    var t = '';
    try {
      var s = window.sidecar || {};
      t = s.theme || (s.ui && s.ui.theme) || '';
      if (typeof t === 'function') t = t();
    } catch (e) { /* ignore */ }
    if (!t) t = document.documentElement.getAttribute('data-theme') || '';
    if (!t && window.matchMedia) t = window.matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light';
    state.theme = /dark/i.test(String(t)) ? 'dark' : 'light';
    document.documentElement.setAttribute('data-qd-theme', state.theme);
    syncHljsTheme();
  }
  function watchTheme() {
    if (window.matchMedia) {
      state.mediaQuery = window.matchMedia('(prefers-color-scheme: dark)');
      var onChange = function (e) {
        var s = window.sidecar || {};
        if (s.theme || (s.ui && s.ui.theme)) return;
        state.theme = e.matches ? 'dark' : 'light';
        document.documentElement.setAttribute('data-qd-theme', state.theme);
        syncHljsTheme();
      };
      if (state.mediaQuery.addEventListener) state.mediaQuery.addEventListener('change', onChange);
      else if (state.mediaQuery.addListener) state.mediaQuery.addListener(onChange);
    }
    try {
      new MutationObserver(function () {
        var a = document.documentElement.getAttribute('data-theme');
        if (a) {
          state.theme = /dark/i.test(a) ? 'dark' : 'light';
          document.documentElement.setAttribute('data-qd-theme', state.theme);
          syncHljsTheme();
        }
      }).observe(document.documentElement, { attributes: true, attributeFilter: ['data-theme'] });
    } catch (e) { /* ignore */ }
  }

  // ------------------------------------------------------------------
  // top bar
  // ------------------------------------------------------------------
  function kindIcon(kind) {
    return ({ docx: '📄', 'office-pdf': '📄', pptx: '📊', sheet: '📗', pdf: '📕',
      markdown: '📝', html: '🌐', code: '📃', image: '🖼️', video: '🎬', audio: '🎵' })[kind] || '▤';
  }
  function isEditable() {
    return !!(state.parse && state.meta && (EDITABLE_KINDS[state.parse.kind] || isSvg()) && state.meta.editable);
  }
  function modeSegHtml(kind) {
    if (kind === 'html' || isSvg()) {
      return '<div class="seg" id="modeSeg">' +
        '<button class="seg-btn' + (state.sourceMode ? '' : ' active') + '" id="btnPreview">预览</button>' +
        '<button class="seg-btn' + (state.sourceMode ? ' active' : '') + '" id="btnSource">源码</button></div>';
    }
    var varied = !!VARIED_KINDS[kind];
    var label = state.variant === 'office-pdf' ? 'Office 精确视图' : '预览';
    return '<div class="seg" id="modeSeg">' +
      '<button class="seg-btn' + (state.mode === 'preview' ? ' active' : '') + '" id="btnPreview">' +
      esc(label) + (varied ? '<span class="caret">▾</span>' : '') + '</button>' +
      '<button class="seg-btn' + (state.mode === 'edit' ? ' active' : '') + '" id="btnEdit">编辑</button></div>';
  }
  function toolsHtml(kind) {
    var h = '';
    if (kind === 'image' && !state.sourceMode) {
      h += '<button type="button" data-tool="rotate" title="旋转">↻</button>';
      h += '<button type="button" data-tool="bg" title="切换背景">◐</button>';
    }
    h += '<button type="button" data-tool="external" title="用系统默认应用打开">↗</button>';
    return h;
  }
  function getCurrentSlidePage() {
    var cards = $$('#slides .slide-card');
    if (!cards.length) return 1;
    var sc = $('#scroll');
    if (sc && sc.scrollHeight > sc.clientHeight && sc.scrollTop + sc.clientHeight >= sc.scrollHeight - 8) {
      return cards.length;
    }
    var scRect = sc ? sc.getBoundingClientRect() : { top: 0, height: 600 };
    var threshold = Math.max(110, (scRect.height || 600) * 0.45);
    var best = 1;
    cards.forEach(function (c, idx) {
      if (c.getBoundingClientRect().top - scRect.top <= threshold) best = idx + 1;
    });
    return best;
  }
  function renderTopBar() {
    var kind = state.parse ? state.parse.kind : null;
    var meta = state.meta || {};
    var pdfActive = isPdfViewActive();
    var left = [];
    if (state.navBack.length || state.navForward.length) {
      left.push('<span class="tb-nav" id="tbNav">' +
        '<button type="button" id="tbBack" title="返回上一位置 (Alt+←)"' + (state.navBack.length ? '' : ' disabled') + '>←</button>' +
        '<button type="button" id="tbFwd" title="前进 (Alt+→)"' + (state.navForward.length ? '' : ' disabled') + '>→</button>' +
        '</span>');
    }
    left.push('<button class="tb-file" id="tbFile" title="最近文件（Ctrl+P）">' +
      (kind ? kindIcon(kind) : '▤') + ' <span class="tb-name">' + esc(meta.name || '未打开文件') + '</span><span class="caret">▾</span></button>');
    var status = ['<span id="tbDirty" class="dirty-dot hidden">●</span>'];
    if (pdfActive) {
      var pageStr = state.pdfPages.length
        ? (getCurrentPdfPosition().pdfPage + '/' + state.pdfPages.length)
        : ('1/' + (state.pdfDoc ? state.pdfDoc.numPages : '—'));
      status.push('<span id="tbPage" class="tb-status">' + pageStr + '</span>');
    } else if (kind === 'pptx') {
      var slideTotal = (state.parse.slides || []).length;
      status.push('<span id="tbPage" class="tb-status">' + getCurrentSlidePage() + '/' + slideTotal + '</span>');
    }
    if (pdfActive || (kind === 'image' && !state.sourceMode) || Math.abs(state.zoom - 1) > 0.001) {
      status.push('<span id="tbZoom" class="tb-status">' + Math.round(state.zoom * 100) + '%</span>');
    }
    left.push('<span class="tb-status-slot">' + status.join('') + '</span>');

    var right = [];
    if (kind && (MODE_KINDS[kind] || isSvg()) && meta.editable !== false) right.push(modeSegHtml(kind));
    right.push('<button id="tbSave" class="tb-save hidden">保存</button>');
    if (kind) right.push('<span class="tb-tools">' + toolsHtml(kind) + '</span>');

    $('#tbLeft').innerHTML = left.join('');
    $('#tbRight').innerHTML = right.join('');
    syncTopBarFlags();
  }
  function syncTopBarFlags() {
    var dot = $('#tbDirty'), save = $('#tbSave');
    if (dot) dot.classList.toggle('hidden', !state.dirty);
    if (save && !state.morphing) {
      save.classList.toggle('hidden', !state.dirty);
      save.textContent = '保存';
    }
  }
  function syncModeButtons() {
    var p = $('#btnPreview'), e = $('#btnEdit'), s = $('#btnSource');
    if (p) p.classList.toggle('active', state.mode === 'preview' && !state.sourceMode);
    if (e) e.classList.toggle('active', state.mode === 'edit' && !state.sourceMode);
    if (s) s.classList.toggle('active', state.sourceMode);
    var varied = state.parse && VARIED_KINDS[state.parse.kind];
    if (p) p.innerHTML = (state.parse && (state.parse.kind === 'html' || isSvg()))
      ? '预览'
      : (esc(state.variant === 'office-pdf' ? 'Office 精确视图' : '预览') + (varied ? '<span class="caret">▾</span>' : ''));
  }
  function markDirty() {
    if (!state.dirty) { state.dirty = true; syncTopBarFlags(); }
  }

  function showNotice(text, opts) {
    opts = opts || {};
    var n = $('#notice');
    n.innerHTML = '<span>' + esc(text) + '</span>' +
      (opts.label ? '<button id="noticeAction">' + esc(opts.label) + '</button>' : '') +
      '<button id="noticeClose" title="关闭">×</button>';
    n.classList.remove('hidden');
    if (opts.label) $('#noticeAction').onclick = function () { if (opts.onAction) opts.onAction(); };
    $('#noticeClose').onclick = hideNotice;
  }
  function hideNotice() { $('#notice').classList.add('hidden'); }

  function positionMenu(menu, anchor) {
    var r = anchor.getBoundingClientRect();
    menu.style.left = Math.max(4, r.left) + 'px';
  }
  function closeMenus() {
    $('#tbVariantMenu').classList.add('hidden');
    $('#tbFileMenu').classList.add('hidden');
    closeUpdatePanel();
  }
  function toggleVariantMenu() {
    var m = $('#tbVariantMenu');
    if (!m.classList.contains('hidden')) { m.classList.add('hidden'); return; }
    var exact = !!(state.meta && state.meta.exactPdfAvailable);
    var html = '<button type="button" class="menu-item' + (state.variant === 'fast' ? ' active' : '') + '" data-variant="fast">快速预览</button>';
    if (exact) html += '<button type="button" class="menu-item' + (state.variant === 'office-pdf' ? ' active' : '') + '" data-variant="office-pdf">Office 精确视图</button>';
    m.innerHTML = html;
    positionMenu(m, $('#btnPreview') || $('#tbFile'));
    m.classList.remove('hidden');
  }
  function toggleFileMenu() {
    var m = $('#tbFileMenu');
    if (!m.classList.contains('hidden')) { m.classList.add('hidden'); return; }
    var items = state.recent.slice(0, 8);
    m.innerHTML = items.length
      ? items.map(function (f) {
        return '<button class="menu-item" data-open="' + esc(f.path) + '"><span class="mi-name">' + esc(f.name) +
          '</span><span class="mi-sub">' + esc(f.path) + '</span></button>';
      }).join('')
      : '<div class="menu-item" style="color:var(--muted)">暂无最近文件</div>' +
        '<button class="menu-item" id="fileMenuSwitch">打开最近文件（Ctrl+P）</button>';
    positionMenu(m, $('#tbFile'));
    m.classList.remove('hidden');
  }

  // ------------------------------------------------------------------
  // update notifier & one-click updater
  // ------------------------------------------------------------------
  function formatUpdateBytes(bytes) {
    var n = Number(bytes) || 0;
    if (n <= 0) return '';
    if (n >= 1024 * 1024) return (n / (1024 * 1024)).toFixed(1) + ' MB';
    if (n >= 1024) return Math.round(n / 1024) + ' KB';
    return n + ' B';
  }
  function formatUpdateDate(iso) {
    if (!iso || typeof iso !== 'string') return '';
    var d = new Date(iso);
    if (isNaN(d.getTime())) return '';
    var y = d.getFullYear();
    var m = String(d.getMonth() + 1).padStart(2, '0');
    var day = String(d.getDate()).padStart(2, '0');
    return y + '-' + m + '-' + day;
  }
  function formatReleaseNotesHtml(raw) {
    var text = typeof raw === 'string' ? raw.trim() : '';
    if (!text) return '<div class="upd-notes-empty">暂无更新日志摘要</div>';
    var lines = text.split(/\r?\n/);
    var out = [];
    var maxLines = 28;
    var truncated = false;
    for (var i = 0; i < lines.length; i++) {
      var line = lines[i].trim();
      if (!line || /^---+$/.test(line)) continue;
      if (out.length >= maxLines) { truncated = true; break; }
      // Strip simple inline markdown emphasis for clean plain-text summary
      var clean = line.replace(/\*\*([^*]+)\*\*/g, '$1').replace(/`([^`]+)`/g, '$1');
      if (/^#{1,4}\s+/.test(clean)) {
        out.push('<div class="upd-notes-h">' + esc(clean.replace(/^#{1,4}\s+/, '')) + '</div>');
      } else if (/^[-*•]\s+/.test(clean)) {
        out.push('<div class="upd-notes-li">' + esc(clean.replace(/^[-*•]\s+/, '')) + '</div>');
      } else {
        out.push('<div class="upd-notes-p">' + esc(clean) + '</div>');
      }
    }
    if (truncated) out.push('<div class="upd-notes-empty">… 更多内容请查看 GitHub Release</div>');
    return out.length ? out.join('') : '<div class="upd-notes-empty">暂无更新日志摘要</div>';
  }
  function isUpdateBusy(st) {
    var p = st && st.installState ? st.installState.phase : 'idle';
    return p === 'downloading' || p === 'verifying' || p === 'extracting' || p === 'installing';
  }
  function closeUpdatePanel() {
    state.updatePanelOpen = false;
    var p = $('#tbUpdatePanel');
    if (p) p.classList.add('hidden');
  }
  function renderEmptyFoot() {
    var foot = $('#emptyFoot');
    if (!foot) return;
    var ver = (state.updateStatus && state.updateStatus.currentVersion) || (state.info && state.info.version) || '';
    var parts = [];
    if (ver) parts.push('<span>QuickDoc v' + esc(ver) + '</span>');
    parts.push('<button type="button" id="emptyCheckUpdate"' + (state.updateChecking ? ' disabled' : '') + '>' +
      (state.updateChecking ? '正在检查更新…' : '检查更新') + '</button>');
    foot.innerHTML = parts.join('<span>·</span>');
  }
  function renderUpdateBadge() {
    var slot = $('#tbUpdateSlot');
    if (!slot) return;
    var st = state.updateStatus;
    if (!st) { slot.innerHTML = ''; return; }
    var inst = st.installState || {};
    var phase = inst.phase || 'idle';
    var busy = isUpdateBusy(st);
    var installed = phase === 'installed' || !!st.pendingRestart;
    var hasErr = phase === 'error' && !!st.hasUpdate;

    if (!busy && !installed && !hasErr && !st.shouldNotify) {
      slot.innerHTML = '';
      return;
    }

    var cls = 'tb-update-btn';
    var label = '';
    var title = '';
    if (busy) {
      cls += ' busy';
      label = phase === 'downloading' && inst.progress > 0 ? ('更新中 ' + inst.progress + '%') : '更新中…';
      title = inst.message || '正在安装更新';
    } else if (installed) {
      cls += ' ready';
      var iv = inst.installedVersion || st.installedVersion || st.latestVersion;
      label = iv ? ('重启生效 v' + iv) : '重启生效';
      title = '新版本已安装，点击重启 QuickDoc 生效';
    } else if (hasErr) {
      cls += ' err';
      label = '更新失败';
      title = inst.error || '更新安装失败，点击查看详情';
    } else {
      label = '新版本 v' + st.latestVersion;
      title = 'QuickDoc v' + st.latestVersion + ' 已发布，点击查看更新日志并安装';
    }

    slot.innerHTML = '<button type="button" id="tbUpdateBtn" class="' + cls + '" title="' + esc(title) + '">' +
      '<span class="tb-update-dot" aria-hidden="true"></span>' +
      '<span class="tb-update-label">' + esc(label) + '</span></button>';
  }
  function renderUpdatePanel() {
    var panel = $('#tbUpdatePanel');
    if (!panel) return;
    var st = state.updateStatus;
    if (!state.updatePanelOpen || !st) {
      panel.classList.add('hidden');
      return;
    }
    var inst = st.installState || {};
    var phase = inst.phase || 'idle';
    var busy = isUpdateBusy(st);
    var installed = phase === 'installed' || !!st.pendingRestart;
    var targetVer = inst.installedVersion || st.latestVersion || st.installedVersion || '';
    var titleText = installed ? '更新已安装' : '发现新版本';
    var metaParts = [];
    var pubDate = formatUpdateDate(st.publishedAt);
    if (pubDate) metaParts.push('发布于 ' + pubDate);
    var sizeStr = formatUpdateBytes(st.tarballSize);
    if (sizeStr) metaParts.push(sizeStr);

    var html = [];
    html.push('<div class="upd-head">' +
      '<span class="upd-title">' + esc(titleText) + '</span>' +
      (targetVer ? '<span class="upd-ver">v' + esc(st.currentVersion || '') + ' → v' + esc(targetVer) + '</span>' : '') +
      '<button type="button" id="updClose" class="upd-close" title="关闭">×</button>' +
      '</div>');

    if (metaParts.length) {
      html.push('<div class="upd-meta">' + metaParts.map(function (m) { return '<span>' + esc(m) + '</span>'; }).join('<span>·</span>') + '</div>');
    }

    html.push('<div class="upd-notes">' + formatReleaseNotesHtml(st.releaseNotes) + '</div>');

    if (busy) {
      var dlPct = Math.max(0, Math.min(100, Number(inst.progress) || 0));
      var pct = phase === 'downloading' ? (8 + Math.round(dlPct * 0.76))
        : (phase === 'verifying' ? 88 : (phase === 'extracting' ? 94 : 98));
      html.push('<div class="upd-progress-wrap">' +
        '<div class="upd-progress-bar"><div class="upd-progress-fill" style="width:' + pct + '%"></div></div>' +
        '<div class="upd-status-text">' + esc(inst.message || '正在更新…') + '</div></div>');
    } else if (state.updateRestarting) {
      html.push('<div class="upd-status-text ok">正在重启 QuickDoc 服务并重新加载…</div>');
    } else if (state.updateRestartHint) {
      html.push('<div class="upd-status-text ok">' + esc(state.updateRestartHint) + '</div>');
    } else if (installed) {
      html.push('<div class="upd-status-text ok">v' + esc(targetVer) + ' 已安装完成，重启 QuickDoc 即可生效（用户配置与历史记录已完整保留）。</div>');
    } else if (phase === 'error' && inst.error) {
      html.push('<div class="upd-status-text err">' + esc(inst.error) +
        (inst.rolledBack ? '（已自动回滚至 v' + esc(st.currentVersion || '') + '）' : '') + '</div>');
    }

    var actions = [];
    if (installed) {
      actions.push('<button type="button" id="updRestart" class="upd-btn-primary"' + (state.updateRestarting ? ' disabled' : '') + '>' +
        (state.updateRestarting ? '正在重启…' : '立即重启生效') + '</button>');
      actions.push('<button type="button" id="updCloseLater" class="upd-btn-ghost">稍后手动重启</button>');
    } else if (busy) {
      actions.push('<button type="button" class="upd-btn-primary" disabled>正在安装…</button>');
    } else {
      actions.push('<button type="button" id="updInstall" class="upd-btn-primary">' + (phase === 'error' ? '重试安装' : '立即安装') + '</button>');
      actions.push('<button type="button" id="updRemind" class="upd-btn-ghost">稍后提醒</button>');
      actions.push('<button type="button" id="updDismiss" class="upd-btn-ghost">忽略此版本</button>');
    }
    if (st.htmlUrl) {
      actions.push('<button type="button" id="updOpenRelease" class="upd-btn-link" data-release-url="' + esc(st.htmlUrl) + '" title="在浏览器查看完整 Release">Release ↗</button>');
    }
    html.push('<div class="upd-actions">' + actions.join('') + '</div>');

    var prevNotes = panel.querySelector('.upd-notes');
    var prevNotesScroll = prevNotes ? prevNotes.scrollTop : 0;
    panel.innerHTML = html.join('');
    panel.classList.remove('hidden');
    if (prevNotesScroll > 0) {
      var nextNotes = panel.querySelector('.upd-notes');
      if (nextNotes) nextNotes.scrollTop = prevNotesScroll;
    }
  }
  function stopUpdatePoll() {
    if (state.updatePollTimer) {
      clearTimeout(state.updatePollTimer);
      state.updatePollTimer = 0;
    }
  }
  function startUpdatePoll(delayMs) {
    stopUpdatePoll();
    state.updatePollTimer = setTimeout(async function () {
      state.updatePollTimer = 0;
      await fetchUpdateStatus();
    }, delayMs || 450);
  }
  function applyUpdateStatus(st) {
    if (!st || typeof st !== 'object') return;
    state.updateStatus = st;
    state.lastUpdateFetchAt = Date.now();
    renderUpdateBadge();
    renderEmptyFoot();
    if (state.updatePanelOpen) renderUpdatePanel();
    if (isUpdateBusy(st)) {
      state.updateCheckPollCount = 0;
      startUpdatePoll(450);
    } else if (st.checking && state.updateCheckPollCount < 8) {
      state.updateCheckPollCount += 1;
      startUpdatePoll(1500);
    } else {
      state.updateCheckPollCount = 0;
      stopUpdatePoll();
    }
  }
  async function fetchUpdateStatus() {
    try {
      var st = await apiGet('/api/update/status', 10000);
      state.updatePollErrCount = 0;
      applyUpdateStatus(st);
    } catch (e) {
      // Keep polling with backoff while an install is actively running so transient timeouts never strand the UI
      if (isUpdateBusy(state.updateStatus) && state.updatePollErrCount < 20) {
        state.updatePollErrCount += 1;
        startUpdatePoll(1000);
      }
    }
  }
  async function triggerCheckUpdate(manual) {
    if (state.updateChecking) return;
    state.updateChecking = true;
    renderEmptyFoot();
    try {
      var st = await apiPost('/api/update/check', {});
      applyUpdateStatus(st);
      if (manual) {
        if (st.pendingRestart || (st.installState && st.installState.phase === 'installed')) {
          state.updatePanelOpen = true;
          renderUpdatePanel();
        } else if (st.hasUpdate) {
          state.updatePanelOpen = true;
          renderUpdatePanel();
        } else if (st.checkOk === false) {
          toast('检查更新失败，请检查网络后重试');
        } else {
          toast('当前已是最新版本 v' + (st.currentVersion || ''));
        }
      }
    } catch (err) {
      if (manual) toast('检查更新失败：' + ((err && err.message) || '网络异常'));
    } finally {
      state.updateChecking = false;
      renderEmptyFoot();
    }
  }
  async function triggerInstallUpdate() {
    state.updateRestartHint = '';
    try {
      var res = await apiPost('/api/update/install', {});
      if (res && res.status) applyUpdateStatus(res.status);
      state.updatePanelOpen = true;
      renderUpdatePanel();
      startUpdatePoll();
    } catch (err) {
      toast('启动安装失败：' + ((err && err.message) || '未知错误'));
      await fetchUpdateStatus();
    }
  }
  async function triggerDismissUpdate() {
    var ver = state.updateStatus && state.updateStatus.latestVersion;
    if (!ver) return;
    try {
      var st = await apiPost('/api/update/dismiss', { version: ver });
      closeUpdatePanel();
      applyUpdateStatus(st);
      toast('已忽略 v' + ver + '（后续更新版本仍会提醒）');
    } catch (err) {
      toast('操作失败：' + ((err && err.message) || '未知错误'));
    }
  }
  async function triggerRemindLater() {
    var ver = state.updateStatus && state.updateStatus.latestVersion;
    try {
      var st = await apiPost('/api/update/remind-later', { version: ver || '', hours: 24 });
      closeUpdatePanel();
      applyUpdateStatus(st);
      toast('已设为 24 小时后再次提醒');
    } catch (err) {
      toast('操作失败：' + ((err && err.message) || '未知错误'));
    }
  }
  async function openReleasePage(targetUrl) {
    if (!targetUrl || !/^https?:\/\//i.test(String(targetUrl).trim())) return;
    try {
      var inIframe = false, sameOriginParent = false;
      try {
        inIframe = window.parent && window.parent !== window;
        if (inIframe) sameOriginParent = window.parent.location.origin === window.location.origin;
      } catch (e0) {
        inIframe = true; sameOriginParent = false;
      }
      var hasRealSidecarHost = inIframe && !sameOriginParent && !!(window.sidecar && window.sidecar.ui);
      if (hasRealSidecarHost && typeof window.sidecar.ui.toggleAuxPane === 'function') {
        window.sidecar.ui.toggleAuxPane({ tabType: 'browserView', uri: targetUrl });
        toast('已在内置浏览器打开 Release 页面');
        return;
      }
    } catch (e) { /* fall back to backend open-url */ }
    try {
      await apiPost('/api/open-url', { url: targetUrl });
      toast('已用浏览器打开 Release 页面');
    } catch (err) {
      toast('打开链接失败：' + ((err && err.message) || '未知错误'));
    }
  }
  async function triggerRestartAfterUpdate() {
    if (state.updateRestarting) return;
    if (state.dirty) {
      var okRestart = window.confirm('当前文档有未保存的修改，立即重启 QuickDoc 将丢失未保存内容。确认继续重启吗？');
      if (!okRestart) return;
    }
    var expectedVer = (state.updateStatus && (state.updateStatus.installedVersion || state.updateStatus.latestVersion)) || '';
    var oldVer = (state.updateStatus && state.updateStatus.currentVersion) || '';
    state.updateRestarting = true;
    state.updateRestartHint = '';
    renderUpdatePanel();
    try {
      await apiPost('/api/update/restart', {});
    } catch (err) {
      if (err && err.status >= 400) {
        state.updateRestarting = false;
        renderUpdatePanel();
        toast('无法重启：' + (err.message || ('HTTP ' + err.status)));
        return;
      }
      // Network close errors are expected when the server exits immediately
    }
    var deadline = Date.now() + 10000;
    async function waitForRestart() {
      if (Date.now() > deadline) {
        state.updateRestarting = false;
        state.updateRestartHint = '新版本' + (expectedVer ? ' v' + expectedVer : '') + ' 已安装完成，请重新打开 QuickDoc 面板或重启 Antigravity 生效。';
        renderUpdatePanel();
        return;
      }
      try {
        var info = await apiGet('/api/info', 2000);
        if (info && info.version && info.version !== oldVer) {
          location.reload();
          return;
        }
      } catch (e) { /* server still restarting */ }
      setTimeout(waitForRestart, 600);
    }
    setTimeout(waitForRestart, 700);
  }

  // ------------------------------------------------------------------
  // file lifecycle
  // ------------------------------------------------------------------
  function showEmpty() {
    stopFileWatch();
    $('#empty').classList.remove('hidden');
    $('#doc').innerHTML = '';
    $('#drawer').classList.add('hidden');
    $('#drawerHandle').classList.add('hidden');
    $('#stage').classList.remove('drawer-open');
    state.drawerOpen = false;
    $('#sheetbar').classList.add('hidden');
    $('#stage').classList.remove('with-sheet');
    renderTopBar();
    renderRecent();
    renderEmptyFoot();
  }
  function showLoading() {
    $('#empty').classList.add('hidden');
    $('#doc').innerHTML = '<div class="err">正在打开…</div>';
  }
  function showError(err) {
    var msg = (err && err.message) || '打开失败';
    var code = err && err.body && err.body.code;
    var blocked = code === 'BLOCKED_PATH' || code === 'BLOCKED_EXTENSION';
    var actions = state.path
      ? '<div style="margin-top:12px;display:flex;gap:8px;justify-content:center">' +
        '<button type="button" class="find-action" id="errRetry">重试</button>' +
        (blocked ? '' : '<button type="button" class="find-action" data-tool="external">用系统默认应用打开 ↗</button>') +
        '</div>'
      : '';
    $('#doc').innerHTML = '<div class="err">' + esc(msg) + actions + '</div>';
  }
  function clearPdfState() {
    if (pdfObserver) { try { pdfObserver.disconnect(); } catch (e) { /* ignore */ } pdfObserver = null; }
    state.pdfRenderSeq++; state.pdfJumpSeq++;
    state.pdfDoc = null; state.pdfPages = []; state.pdfContainer = null; state.pdfTask = null;
    state.pdfRefs = null; state.pdfRefsPromise = null; state.pdfTocOffsets = new Map();
  }
  function resetState(path) {
    stopFileWatch();
    hideLinkTip();
    clearTimeout(state.morphTimer); state.morphing = false; state.savedDiff = null;
    hideNotice(); closeFind(); closeSwitcher(); closeDrawer(); hideQuote();
    state.path = path; state.meta = null; state.parse = null;
    state.baseMtimeMs = 0; state.baseContent = ''; state.content = ''; state.lineEnding = '\n';
    state.baseSheetsJson = ''; state.sheets = null; state.sheetLinks = []; state.sheetFormulas = []; state.sheetEdits.clear(); state.sheetOps = []; state.currentSheet = 0; state.sheetRowLimit = 500; state.sheetColLimit = 80;
    state.sheetSel = null; state.sheetDragging = false; state.sheetFilters = new Map(); state.sheetHeaderRow = true; closeSheetFilterPop();
    state.mode = 'preview'; state.variant = 'fast'; state.sourceMode = false;
    state.dirty = false; state.edits.clear(); state.noteEdits.clear();
    state.pptOps = []; state.pptActiveSlide = 0; state.pptOrderChanged = false;
    state.zoom = 1; state.appliedDocZoom = 1; state.rotate = 0; state.bgIndex = 0;
    state.htmlScrollTop = 0; state.pendingHtmlAnchor = ''; state.pendingHtmlScrollTop = null; state.htmlFindTotal = 0; state.htmlFindIndex = 0;
    clearPdfState();
    state.outline = []; state.docxRefs = new Map();
    state.mdPrefix = ''; state.mdBlocks = null; state.findTerm = ''; state.findMatches = [];
    $('#doc').className = 'doc';
    $('#doc').style.zoom = '1';
    $('#doc').innerHTML = '';
    $('#scroll').classList.remove('html-scroll-lock');
    $('#scroll').scrollTop = 0;
    $('#scroll').scrollLeft = 0;
  }
  async function resolveMaybeRelativePath(p) {
    if (!p) return '';
    if (/^([A-Za-z]:[\\/]|\\\\|\/)/.test(p)) return p;
    try {
      var s = window.sidecar;
      if (s && typeof s.getWorkspaceUris === 'function') {
        var uris = await Promise.race([
          s.getWorkspaceUris(),
          new Promise(function (resolve) { setTimeout(function () { resolve([]); }, 1500); })
        ]);
        if (Array.isArray(uris) && uris.length) {
          var base = normalizeIncomingPath(String(uris[0] || '')).replace(/[\\/]+$/, '');
          if (base) return base + '\\' + p.replace(/^[\\/]+/, '').replace(/\//g, '\\');
        }
      }
    } catch (e) { /* ignore */ }
    return p;
  }
  async function openFile(rawPath, opts) {
    opts = opts || {};
    var seq = ++state.openSeq;
    var path = await resolveMaybeRelativePath(normalizeIncomingPath(rawPath));
    if (seq !== state.openSeq) return;
    if (!path) { showEmpty(); return; }
    resetState(path);
    showLoading();
    renderTopBar();
    try {
      // Single round-trip endpoint returns meta + parse + recentFiles in one HTTP request
      var opened = await apiGet('/api/file/open?path=' + encodeURIComponent(path), 25000);
      if (seq !== state.openSeq) return;
      var meta = opened.meta || {};
      var parse = opened.parse || {};
      state.meta = meta;
      state.path = meta.path || path;
      state.baseMtimeMs = meta.mtimeMs;
      state.parse = parse;
      if (Array.isArray(opened.recentFiles)) {
        state.recent = opened.recentFiles.slice(0, 8);
      }
      if (parse.editable === false) state.meta.editable = false;
      if (parse.kind === 'markdown' || parse.kind === 'html' || parse.kind === 'code' || (parse.kind === 'image' && parse.content != null)) {
        state.baseContent = parse.content || '';
        state.lineEnding = state.baseContent.indexOf('\r\n') >= 0 ? '\r\n' : '\n';
        state.content = state.baseContent;
        if (parse.kind === 'markdown') syncMdBlocksFromContent();
      }
      if (parse.kind === 'sheet') {
        state.sheets = (parse.sheets || []).map(function (s) {
          return { name: s.name, rows: s.rows.map(function (r) { return r.slice(); }) };
        });
        state.sheetLinks = (parse.sheets || []).map(function (s) { return s.links || {}; });
        state.sheetFormulas = (parse.sheets || []).map(function (s) { return Object.assign({}, s.formulas || {}); });
        state.sheetEdits.clear();
        state.baseSheetsJson = JSON.stringify(state.sheets);
        if (opts.sheetIndex != null && opts.sheetIndex >= 0 && opts.sheetIndex < state.sheets.length) {
          state.currentSheet = opts.sheetIndex;
        }
        if (opts.sheetRowLimit && opts.sheetRowLimit > state.sheetRowLimit) {
          state.sheetRowLimit = opts.sheetRowLimit;
        }
        if (opts.sheetColLimit && opts.sheetColLimit > state.sheetColLimit) {
          state.sheetColLimit = opts.sheetColLimit;
        }
      }
      if (opts.variant && VARIED_KINDS[parse.kind]) {
        state.variant = opts.variant;
      }
      if (opts.sourceMode && (parse.kind === 'markdown' || parse.kind === 'html' || isSvg())) {
        state.sourceMode = true;
        state.mode = 'edit';
      }
      if (typeof opts.zoom === 'number' && isFinite(opts.zoom) && opts.zoom >= 0.5 && opts.zoom <= 3) {
        state.zoom = opts.zoom;
      }
      if (parse.kind === 'html' && !state.sourceMode) {
        state.pendingHtmlAnchor = opts.anchor || '';
        state.pendingHtmlScrollTop = opts.htmlScrollTop != null ? opts.htmlScrollTop : null;
      }
      renderTopBar();
      await renderDoc();
      if (seq !== state.openSeq) return;
      if (Math.abs(state.zoom - 1) > 0.001 && !isPdfViewActive() && parse.kind !== 'docx' && parse.kind !== 'image' && !(parse.kind === 'html' && !state.sourceMode)) {
        $('#doc').style.zoom = String(state.zoom);
        state.appliedDocZoom = state.zoom;
      }
      renderTopBar();
      renderSheetBar();
      buildDrawer();
      startFileWatch();
      if (opts.temporary) {
        if (isEditable()) {
          showNotice('当前为拖入的临时副本（浏览器未提供原文件路径），如需回写原文件请粘贴完整路径打开');
        } else {
          toast('已打开 ' + (meta.name || ''));
        }
      }
      if (opts.anchor) {
        await applyAnchorForCurrentDoc(opts.anchor, false);
      } else if (opts.pdfPage && state.pdfDoc) {
        await jumpToPdfPage(opts.pdfPage, { offsetY: opts.pdfOffsetY || 0, instant: true, flash: false });
      } else if (opts.scrollTop != null) {
        requestAnimationFrame(function () { $('#scroll').scrollTop = opts.scrollTop; });
      }
    } catch (e) {
      if (seq !== state.openSeq) return;
      renderTopBar();
      showError(e);
    }
  }
  function reloadFile() {
    if (!state.path) return;
    var sc = $('#scroll').scrollTop;
    openFile(state.path, { scrollTop: sc });
  }
  function renderRecent() {
    var list = state.recent.slice(0, 5);
    var html = list.map(function (f) {
      return '<button class="recent-item" data-open="' + esc(f.path) + '">' +
        '<span>' + esc(kindIcon(f.kind)) + '</span><span class="rn">' + esc(f.name) + '</span>' +
        '<span class="rp">' + esc(f.path) + '</span></button>';
    }).join('');
    $('#recentList').innerHTML = list.length ? html : '';
  }

  // ------------------------------------------------------------------
  // rendering dispatch
  // ------------------------------------------------------------------
  async function renderDoc() {
    if (!state.parse) return;
    var doc = $('#doc');
    doc.className = 'doc';
    var sc = $('#scroll');
    if (sc) sc.classList.toggle('html-scroll-lock', state.parse.kind === 'html' && !state.sourceMode);
    switch (state.parse.kind) {
      case 'docx': return renderDocx();
      case 'pptx': return renderPptx();
      case 'office-pdf': return renderOfficePdf();
      case 'sheet': return renderSheet();
      case 'pdf': return renderPdfNative();
      case 'markdown': return renderMarkdown();
      case 'html': return renderHtml();
      case 'code': return renderCode();
      case 'image': return renderImage();
      case 'video': case 'audio': return renderMedia();
      default:
        doc.innerHTML = '<div class="err">暂不支持的格式</div>';
    }
  }

  // ---- docx ----
  async function renderDocx() {
    var doc = $('#doc');
    if (state.variant === 'office-pdf') return renderOfficePdf();
    doc.classList.add('paper-mode');
    doc.innerHTML = '<div class="docx-stage"><div class="docx-header"></div><div class="docx-body"></div></div>';
    try {
      await loadScript('/vendor/jszip.min.js');
      await loadScript('/vendor/docx-preview.min.js');
    } catch (e) {
      doc.innerHTML = '<div class="err">预览组件加载失败</div>';
      return;
    }
    try {
      var r = await fetch(rawUrl());
      if (!r.ok) throw new Error('无法读取文件');
      var buf = await r.arrayBuffer();
      await window.docx.renderAsync(buf, $('.docx-body', doc), $('.docx-header', doc), {
        className: 'docx-preview',
        inWrapper: true,
        ignoreWidth: false,
        ignoreHeight: false,
        breakPages: true
      });
      fitDocxPages($('.docx-body', doc));
      mapDocxBlocks($('.docx-body', doc));
      state.outline = (state.parse.outline || []).map(function (o) {
        return { id: o.id, level: o.level, text: o.text, kind: 'outline' };
      });
      enhanceDocxLinks($('.docx-body', doc));
    } catch (e) {
      doc.innerHTML = '<div class="err">' + esc(e.message || 'Word 预览失败') + '</div>';
    }
  }
  function fitDocxPages(root, preserveScroll) {
    var sc = $('#scroll');
    if (!sc || !root) return;
    var prevScrollH = sc.scrollHeight || 0;
    var prevTop = sc.scrollTop || 0;
    $('#doc').style.zoom = '1';
    state.appliedDocZoom = 1;
    var avail = Math.max(320, sc.clientWidth - 28);
    var userZoom = Math.max(0.5, Math.min(3, state.zoom || 1));
    $$('section.docx-preview', root).forEach(function (sec) {
      var natW = sec._qdNaturalW || 0;
      if (!natW) {
        sec.style.zoom = '';
        natW = sec.offsetWidth || 0;
        if (natW > 0) sec._qdNaturalW = natW;
      }
      var baseFit = (natW > avail && natW > 0) ? (avail / natW) : 1;
      var finalZoom = +(baseFit * userZoom).toFixed(4);
      sec.style.zoom = Math.abs(finalZoom - 1) < 0.002 ? '' : String(finalZoom);
    });
    if (preserveScroll && prevScrollH > 0) {
      var nextScrollH = sc.scrollHeight || 0;
      if (nextScrollH > 0 && Math.abs(nextScrollH - prevScrollH) > 2) {
        var anchorY = prevTop + sc.clientHeight * 0.25;
        sc.scrollTop = Math.max(0, Math.round(anchorY * (nextScrollH / prevScrollH) - sc.clientHeight * 0.25));
      }
    }
  }
  window.addEventListener('resize', function () {
    if (state.parse && state.parse.kind === 'docx' && state.variant !== 'office-pdf') {
      fitDocxPages($('.docx-body'), true);
    } else if (state.parse && state.parse.kind === 'image' && !state.sourceMode) {
      applyImageTransform();
    }
  });
  function mapDocxBlocks(root) {
    var blocks = (state.parse.blocks || []).filter(function (b) { return b.text && norm(b.text); });
    var byText = new Map();
    blocks.forEach(function (b) {
      var k = norm(b.text);
      if (!byText.has(k)) byText.set(k, []);
      byText.get(k).push(b.id);
    });
    var targets = $$('p,h1,h2,h3,h4,h5,h6,td,th', root).filter(function (el) {
      if (el.closest('header,footer')) return false;
      if (!norm(el.textContent)) return false;
      if ((el.tagName === 'TD' || el.tagName === 'TH') && $('p,h1,h2,h3,h4,h5,h6', el)) return false;
      return true;
    });
    var cursor = 0;
    targets.forEach(function (el) {
      var key = norm(el.textContent);
      var id = null;
      if (byText.has(key) && byText.get(key).length) {
        id = byText.get(key).shift();
        cursor = 0;
      } else {
        for (var j = cursor; j < Math.min(blocks.length, cursor + 30); j++) {
          var bk = norm(blocks[j].text);
          if (bk && (key.indexOf(bk) >= 0 || bk.indexOf(key) >= 0)) {
            id = blocks[j].id; cursor = j + 1; break;
          }
        }
      }
      if (id) el.setAttribute('data-block-id', id);
    });
  }

  // ---- pptx ----
  function renderPptx() {
    if (state.variant === 'office-pdf') return renderOfficePdf();
    var doc = $('#doc');
    doc.classList.add('paper-mode');
    var slides = (state.parse && state.parse.slides) || [];
    if (state.pptActiveSlide >= slides.length) state.pptActiveSlide = Math.max(0, slides.length - 1);
    doc.innerHTML =
      '<div class="ppt-toolbar" id="pptToolbar">' +
        '<button type="button" data-ppt-act="add-slide" title="在当前页后新建幻灯片">＋ 新建页</button>' +
        '<button type="button" data-ppt-act="dup-slide" title="复制当前幻灯片">⧉ 复制页</button>' +
        '<button type="button" data-ppt-act="move-up" title="上移当前页">↑ 上移</button>' +
        '<button type="button" data-ppt-act="move-down" title="下移当前页">↓ 下移</button>' +
        '<button type="button" data-ppt-act="add-text" title="在当前页添加文本框">＋ 文本框</button>' +
        '<button type="button" class="danger" data-ppt-act="del-slide" title="删除当前幻灯片">✕ 删除页</button>' +
        '<span class="ppt-tb-info" id="pptTbInfo">第 ' + (slides.length ? state.pptActiveSlide + 1 : 0) + '/' + slides.length + ' 页</span>' +
      '</div>' +
      '<div class="slides" id="slides"></div>';
    var root = $('#slides', doc);
    slides.forEach(function (s, si) {
      var items = (s.items || []).map(function (it, ii) {
        var extraAttr = '';
        if (it.id) extraAttr += ' data-item-id="' + esc(it.id) + '"';
        if (it._opIndex != null) extraAttr += ' data-ppt-op-idx="' + it._opIndex + '"' + (it._opField ? ' data-ppt-op-field="' + esc(it._opField) + '"' : '');
        var editableAttr = state.mode === 'edit' ? ' contenteditable="plaintext-only"' : '';
        return '<div class="slide-item-row">' +
          '<div class="slide-item' + (it.type === 'table-cell' ? ' cell' : '') + '"' + extraAttr + editableAttr + '>' + renderPptItemHtml(it) + '</div>' +
          (it.id ? '<button type="button" class="slide-item-del" data-ppt-del-item="' + esc(it.id) + '" data-slide-pos="' + si + '" data-item-pos="' + ii + '" title="删除此段">×</button>' : '') +
          '</div>';
      }).join('');
      var noteText = s.notes || '';
      var sec = document.createElement('section');
      sec.className = 'slide-card' + (si === state.pptActiveSlide ? ' slide-active' : '');
      sec.setAttribute('data-slide-index', si);
      var slideNum = s.index != null ? s.index : (si + 1);
      var editableNote = state.mode === 'edit' ? ' contenteditable="plaintext-only"' : '';
      sec.innerHTML =
        '<div class="slide-edit-bar">' +
          '<span class="se-num">第 ' + (si + 1) + ' 页</span>' +
          '<button type="button" data-ppt-card-act="add-slide" data-slide-pos="' + si + '">＋ 后插页</button>' +
          '<button type="button" data-ppt-card-act="dup-slide" data-slide-pos="' + si + '">复制</button>' +
          '<button type="button" data-ppt-card-act="move-up" data-slide-pos="' + si + '" title="上移">↑</button>' +
          '<button type="button" data-ppt-card-act="move-down" data-slide-pos="' + si + '" title="下移">↓</button>' +
          '<button type="button" data-ppt-card-act="add-text" data-slide-pos="' + si + '">＋ 文本框</button>' +
          '<button type="button" class="danger" data-ppt-card-act="del-slide" data-slide-pos="' + si + '" title="删除此页">删页</button>' +
        '</div>' +
        '<div class="slide-paper">' +
          '<div class="slide-title">' + esc(s.title || '') + '</div>' +
          '<div class="slide-items">' + items + '</div></div>' +
        '<div class="notes-bar" data-notes-toggle="' + si + '">' +
        (noteText ? '▾ 演讲者备注' : '＋ 演讲者备注') + '</div>' +
        '<div class="notes-body hidden" data-notes-body="' + si + '">' +
        '<div class="notes-text" data-notes-id="' + esc(s.notesId || '') + '" data-slide-index="' + slideNum + '"' + editableNote + '>' + esc(noteText) + '</div></div>';
      root.appendChild(sec);
    });
    state.outline = slides.map(function (s, i) {
      return { title: s.title || ('幻灯片 ' + (i + 1)), index: i, kind: 'ppt' };
    });
    var pg = $('#tbPage');
    if (pg) pg.textContent = (slides.length ? (state.pptActiveSlide + 1) : 0) + '/' + slides.length;
  }
  function setActivePptSlide(idx) {
    var slides = (state.parse && state.parse.slides) || [];
    if (!slides.length) return;
    state.pptActiveSlide = Math.max(0, Math.min(slides.length - 1, idx));
    $$('#slides .slide-card').forEach(function (c, i) {
      c.classList.toggle('slide-active', i === state.pptActiveSlide);
    });
    var info = $('#pptTbInfo');
    if (info) info.textContent = '第 ' + (state.pptActiveSlide + 1) + '/' + slides.length + ' 页';
  }
  function runPptAction(action, slidePos) {
    if (!state.parse || state.parse.kind !== 'pptx' || !isEditable()) return;
    var slides = state.parse.slides || [];
    var pos = typeof slidePos === 'number' && !isNaN(slidePos) ? slidePos : state.pptActiveSlide;
    if (pos < 0 || pos >= slides.length) pos = Math.max(0, slides.length - 1);
    var cur = slides[pos];

    if (action === 'add-slide') {
      var ref = 'new_' + (++state.pptClientSeq);
      var opIdx = state.pptOps.length;
      state.pptOps.push({
        type: 'add-slide',
        afterPos: pos,
        afterSlideNumber: cur && !cur._clientRef ? cur.index : undefined,
        title: '新建幻灯片',
        body: '点击此处编辑内容',
        clientRef: ref
      });
      var newSlide = {
        index: -state.pptClientSeq,
        _clientRef: ref,
        title: '新建幻灯片',
        items: [
          { id: '', type: 'text', text: '新建幻灯片', _opIndex: opIdx, _opField: 'title' },
          { id: '', type: 'text', text: '点击此处编辑内容', _opIndex: opIdx, _opField: 'body' }
        ],
        notes: '',
        notesId: null
      };
      slides.splice(pos + 1, 0, newSlide);
      state.pptActiveSlide = pos + 1;
      markDirty();
      renderPptx();
      buildDrawer();
      jumpToSlide(state.pptActiveSlide);
      toast('已新建第 ' + (state.pptActiveSlide + 1) + ' 页（按 Ctrl+S 保存生效）');
      return;
    }
    if (action === 'dup-slide' && cur) {
      var dRef = 'new_' + (++state.pptClientSeq);
      state.pptOps.push({
        type: 'duplicate-slide',
        slideNumber: cur._clientRef ? undefined : cur.index,
        clientRef: dRef,
        sourceClientRef: cur._clientRef || undefined
      });
      var cloned = {
        index: -state.pptClientSeq,
        _clientRef: dRef,
        title: cur.title || '',
        items: (cur.items || []).map(function (it) { return { id: '', type: it.type, text: it.text }; }),
        notes: '',
        notesId: null
      };
      slides.splice(pos + 1, 0, cloned);
      state.pptActiveSlide = pos + 1;
      markDirty();
      renderPptx();
      buildDrawer();
      jumpToSlide(state.pptActiveSlide);
      toast('已复制为第 ' + (state.pptActiveSlide + 1) + ' 页（按 Ctrl+S 保存生效）');
      return;
    }
    if (action === 'del-slide' && cur) {
      if (slides.length <= 1) { toast('至少保留 1 页幻灯片'); return; }
      state.pptOps.push({
        type: 'delete-slide',
        slideNumber: cur._clientRef ? undefined : cur.index,
        clientRef: cur._clientRef || undefined
      });
      slides.splice(pos, 1);
      state.pptActiveSlide = Math.min(pos, slides.length - 1);
      markDirty();
      renderPptx();
      buildDrawer();
      toast('已删除幻灯片（按 Ctrl+S 保存生效）');
      return;
    }
    if ((action === 'move-up' || action === 'move-down') && cur) {
      var target = action === 'move-up' ? pos - 1 : pos + 1;
      if (target < 0 || target >= slides.length) return;
      var tmp = slides[pos];
      slides[pos] = slides[target];
      slides[target] = tmp;
      state.pptActiveSlide = target;
      state.pptOrderChanged = true;
      markDirty();
      renderPptx();
      buildDrawer();
      jumpToSlide(target);
      return;
    }
    if (action === 'add-text' && cur) {
      var tOpIdx = state.pptOps.length;
      state.pptOps.push({
        type: 'add-text',
        slideNumber: cur._clientRef ? undefined : cur.index,
        clientRef: cur._clientRef || undefined,
        text: '新建文本框内容'
      });
      cur.items = cur.items || [];
      cur.items.push({ id: '', type: 'text', text: '新建文本框内容', _opIndex: tOpIdx, _opField: 'text' });
      state.pptActiveSlide = pos;
      markDirty();
      renderPptx();
      toast('已添加文本框');
    }
  }

  // ---- office exact view / native pdf ----
  function renderOfficePdf() {
    var doc = $('#doc');
    doc.classList.add('paper-mode');
    doc.innerHTML = '<div class="pdf-wrap" id="pdfWrap"><div class="pdf-loading">正在生成 Office 精确视图…</div></div>';
    var url = state.parse.pdfUrl || ('/api/office/pdf?path=' + encodeURIComponent(state.path));
    return loadPdfInto(withToken(url), $('#pdfWrap'));
  }
  function renderPdfNative() {
    var doc = $('#doc');
    doc.classList.add('paper-mode');
    doc.innerHTML = '<div class="pdf-wrap" id="pdfWrap"><div class="pdf-loading">正在加载 PDF…</div></div>';
    return loadPdfInto(rawUrl(), $('#pdfWrap'));
  }
  async function loadPdfInto(url, container, timeoutMs) {
    state.pdfContainer = container;
    try {
      await loadScript('/vendor/pdf.min.js');
    } catch (e) {
      container.innerHTML = '<div class="err">PDF 组件加载失败</div>';
      return;
    }
    var lib = window.pdfjsLib;
    lib.GlobalWorkerOptions.workerSrc = '/vendor/pdf.worker.min.js';
    var ctrl = typeof AbortController === 'function' ? new AbortController() : null;
    var timer = ctrl ? setTimeout(function () { ctrl.abort(); }, timeoutMs || 45000) : 0;
    try {
      var resp = await fetch(url, {
        headers: headers(),
        cache: 'no-store',
        signal: ctrl ? ctrl.signal : undefined
      });
      var ct = resp.headers.get('content-type') || '';
      if (!resp.ok || ct.indexOf('pdf') < 0) {
        var msg = '无法生成精确视图';
        try { var j = await resp.json(); msg = j.error || msg; } catch (e2) { /* ignore */ }
        container.innerHTML = '<div class="err">' + esc(msg) +
          '<div style="margin-top:12px"><button type="button" class="find-action" data-tool="external">用系统默认应用打开 ↗</button></div></div>';
        return;
      }
      var data = await resp.arrayBuffer();
      var pdf = null;
      try {
        var task = lib.getDocument({
          data: data.slice(0),
          isEvalSupported: false,
          cMapUrl: '/vendor/cmaps/',
          cMapPacked: true,
          standardFontDataUrl: '/vendor/standard_fonts/'
        });
        state.pdfTask = task;
        pdf = await task.promise;
      } catch (workerErr) {
        // Fallback when strict WebView blocks WebWorker loading
        var task2 = lib.getDocument({
          data: data,
          disableWorker: true,
          isEvalSupported: false,
          cMapUrl: '/vendor/cmaps/',
          cMapPacked: true,
          standardFontDataUrl: '/vendor/standard_fonts/'
        });
        state.pdfTask = task2;
        pdf = await task2.promise;
      }
      state.pdfDoc = pdf;
      await renderPdfPages(container, pdf);
    } catch (e) {
      var errMsg = (e && e.name === 'AbortError') ? 'PDF 加载或 Office 转换超时，请点击右上角 ↗ 用系统应用打开' : (e && e.message) || 'PDF 加载失败';
      container.innerHTML = '<div class="err">' + esc(errMsg) +
        '<div style="margin-top:12px"><button type="button" class="find-action" data-tool="external">用系统默认应用打开 ↗</button></div></div>';
    } finally {
      if (timer) clearTimeout(timer);
    }
  }
  function pdfScale() {
    return Math.max(0.5, Math.min(3, state.zoom)) * 1.25;
  }
  function flattenPdfOutline(items, level, out) {
    out = out || [];
    var lvl = Math.min(4, Math.max(1, level || 1));
    (items || []).forEach(function (o) {
      if (!o) return;
      out.push({ title: o.title || '未命名章节', dest: o.dest, level: lvl, kind: 'pdf' });
      if (Array.isArray(o.items) && o.items.length) {
        flattenPdfOutline(o.items, lvl + 1, out);
      }
    });
    return out;
  }
  function applyPdfHolderSize(entry, newW, newH) {
    var holder = entry && entry.el;
    if (!holder || !(newW > 0) || !(newH > 0)) return;
    var sc = $('#scroll');
    var scRect = sc ? sc.getBoundingClientRect() : null;
    var hRectBefore = sc ? holder.getBoundingClientRect() : null;
    var isStrictlyAbove = !!(scRect && hRectBefore && hRectBefore.bottom <= scRect.top + 2);
    var oldRectH = hRectBefore ? hRectBefore.height : 0;
    holder.style.width = newW + 'px';
    holder.style.height = newH + 'px';
    entry.width = newW;
    entry.height = newH;
    entry.sized = true;
    if (isStrictlyAbove && sc) {
      var newRectH = holder.getBoundingClientRect().height;
      var delta = newRectH - oldRectH;
      if (Math.abs(delta) > 0.5) {
        sc.scrollTop = Math.max(0, sc.scrollTop + delta);
      }
    }
  }
  function measureRemainingPdfPages(pdf, scale, renderSeq) {
    if (!pdf || pdf.numPages <= 1) return;
    var idx = 2;
    var total = pdf.numPages;
    function step() {
      if (renderSeq !== state.pdfRenderSeq || state.pdfDoc !== pdf) return;
      var batch = [];
      for (var n = 0; n < 10 && idx <= total; n++, idx++) {
        var entry = state.pdfPages[idx - 1];
        if (!entry || entry.sized || entry.rendered) continue;
        batch.push(entry);
      }
      if (!batch.length) {
        if (idx <= total) setTimeout(step, 0);
        return;
      }
      Promise.all(batch.map(function (entry) {
        return pdf.getPage(entry.pageNum).then(function (pg) {
          if (renderSeq !== state.pdfRenderSeq || entry.rendered) return;
          var vp = pg.getViewport({ scale: scale });
          entry.viewport = vp;
          if (Math.abs(vp.width - entry.width) > 0.5 || Math.abs(vp.height - entry.height) > 0.5) {
            applyPdfHolderSize(entry, vp.width, vp.height);
          } else {
            entry.sized = true;
          }
        }).catch(function () { /* ignore individual page metadata error */ });
      })).then(function () {
        if (idx <= total && renderSeq === state.pdfRenderSeq) setTimeout(step, 0);
      });
    }
    setTimeout(step, 0);
  }
  async function renderPdfPages(container, pdf) {
    var renderSeq = ++state.pdfRenderSeq;
    state.pdfPages = [];
    var scale = pdfScale();
    var defaultW = Math.round(595 * scale);
    var defaultH = Math.round(842 * scale);
    var firstVp = null;
    try {
      var firstPage = await pdf.getPage(1);
      if (renderSeq !== state.pdfRenderSeq) return;
      firstVp = firstPage.getViewport({ scale: scale });
      if (firstVp && firstVp.width > 0 && firstVp.height > 0) {
        defaultW = firstVp.width;
        defaultH = firstVp.height;
      }
    } catch (e) { /* fallback to A4 estimate */ }
    if (renderSeq !== state.pdfRenderSeq) return;

    container.innerHTML = '<div class="pdf-pages" id="pdfPages"></div>';
    var pages = $('#pdfPages', container);
    for (var i = 1; i <= pdf.numPages; i++) {
      var holder = document.createElement('div');
      holder.className = 'pdf-page';
      holder.setAttribute('data-page', i);
      holder.style.width = defaultW + 'px';
      holder.style.height = defaultH + 'px';
      holder.innerHTML = '<div class="pdf-page-placeholder">第 ' + i + ' 页</div>';
      pages.appendChild(holder);
      state.pdfPages.push({
        el: holder,
        pageNum: i,
        rendered: false,
        renderPromise: null,
        width: defaultW,
        height: defaultH,
        viewport: i === 1 ? firstVp : null,
        sized: i === 1
      });
    }
    var pg = $('#tbPage');
    if (pg) pg.textContent = '1/' + pdf.numPages;
    try {
      pdf.getOutline().then(function (outline) {
        if (renderSeq !== state.pdfRenderSeq) return;
        state.outline = flattenPdfOutline(outline || [], 1);
        buildDrawer();
      }).catch(function () { /* ignore */ });
    } catch (e) { /* ignore */ }
    setupPdfObserver();
    measureRemainingPdfPages(pdf, scale, renderSeq);
  }
  var pdfObserver = null;
  function setupPdfObserver() {
    if (pdfObserver) { try { pdfObserver.disconnect(); } catch (e) { /* ignore */ } }
    if (!window.IntersectionObserver) {
      state.pdfPages.forEach(renderPdfPage);
      return;
    }
    pdfObserver = new IntersectionObserver(function (entries) {
      entries.forEach(function (en) {
        if (!en.isIntersecting) return;
        var num = +en.target.getAttribute('data-page');
        var entry = state.pdfPages[num - 1];
        if (entry && entry.pageNum === num) { renderPdfPage(entry); pdfObserver.unobserve(en.target); }
      });
    }, { root: $('#scroll'), rootMargin: '400px 0px' });
    state.pdfPages.forEach(function (p) { pdfObserver.observe(p.el); });
  }
  async function renderPdfPage(entry) {
    if (!entry || !state.pdfDoc) return;
    if (entry.rendered && !entry.renderPromise) return;
    if (entry.renderPromise) return entry.renderPromise;
    var renderSeq = state.pdfRenderSeq;
    entry.renderPromise = (async function () {
      try {
        var page = await state.pdfDoc.getPage(entry.pageNum);
        if (renderSeq !== state.pdfRenderSeq || !state.pdfDoc) return;
        var scale = pdfScale();
        var viewport = page.getViewport({ scale: scale });
        entry.viewport = viewport;
        applyPdfHolderSize(entry, viewport.width, viewport.height);
        var holder = entry.el;
        holder.innerHTML = '';
        var canvas = document.createElement('canvas');
        canvas.className = 'pdf-canvas';
        canvas.width = Math.floor(viewport.width);
        canvas.height = Math.floor(viewport.height);
        canvas.style.width = viewport.width + 'px';
        canvas.style.height = viewport.height + 'px';
        var textDiv = document.createElement('div');
        textDiv.className = 'pdf-text-layer';
        textDiv.style.width = viewport.width + 'px';
        textDiv.style.height = viewport.height + 'px';
        var linkDiv = document.createElement('div');
        linkDiv.className = 'pdf-link-layer';
        linkDiv.style.width = viewport.width + 'px';
        linkDiv.style.height = viewport.height + 'px';
        holder.appendChild(canvas);
        holder.appendChild(textDiv);
        holder.appendChild(linkDiv);
        await page.render({ canvasContext: canvas.getContext('2d'), viewport: viewport }).promise;
        if (renderSeq !== state.pdfRenderSeq) return;
        var tc = await page.getTextContent();
        if (renderSeq !== state.pdfRenderSeq) return;
        renderTextLayer(textDiv, tc, viewport);
        await renderPdfLinks(linkDiv, page, tc, viewport, entry.pageNum);
        entry.rendered = true;
      } catch (e) {
        if (renderSeq === state.pdfRenderSeq) {
          entry.rendered = false;
          entry.el.innerHTML = '<div class="err">此页渲染失败</div>';
        }
      } finally {
        entry.renderPromise = null;
      }
    })();
    return entry.renderPromise;
  }
  function renderTextLayer(div, tc, viewport) {
    var util = window.pdfjsLib.Util;
    var frag = document.createDocumentFragment();
    (tc.items || []).forEach(function (it) {
      if (!it.str) return;
      var tx = util.transform(viewport.transform, it.transform);
      var h = Math.sqrt(tx[2] * tx[2] + tx[3] * tx[3]) || 12;
      var w = Math.sqrt(tx[0] * tx[0] + tx[1] * tx[1]);
      var span = document.createElement('span');
      span.textContent = it.str;
      span.style.left = tx[4] + 'px';
      span.style.top = (tx[5] - h) + 'px';
      span.style.fontSize = h + 'px';
      span.style.transform = 'scaleX(' + (h ? w / h : 1) + ')';
      frag.appendChild(span);
    });
    div.appendChild(frag);
  }

  // ---- markdown ----
  function applyTextEol(text) {
    var s = String(text == null ? '' : text);
    return state.lineEnding === '\r\n' ? s.replace(/\r?\n/g, '\r\n') : s.replace(/\r\n/g, '\n');
  }
  function splitMdBlocks(src) {
    var text = String(src || '');
    if (!text) return { prefix: '', blocks: [{ text: '', sep: '' }] };
    var lines = text.match(/[^\r\n]*(?:\r\n|\n|$)/g) || [];
    if (lines.length && lines[lines.length - 1] === '') lines.pop();

    var prefix = '';
    var i = 0;
    while (i < lines.length && lines[i].trim() === '') {
      prefix += lines[i];
      i++;
    }
    var blocks = [];
    var cur = '';
    var sep = '';
    var fence = false;
    var fc = '';
    var inSep = false;

    for (; i < lines.length; i++) {
      var line = lines[i];
      var isBlank = line.trim() === '';
      if (!inSep) {
        var m = line.match(/^\s*(```|~~~)/);
        if (m) {
          if (!fence) { fence = true; fc = m[1].charAt(0); }
          else if (m[1].charAt(0) === fc) { fence = false; }
        }
        if (!fence && isBlank) {
          var nlMatch = cur.match(/(\r\n|\n)$/);
          if (nlMatch) {
            cur = cur.slice(0, -nlMatch[1].length);
            sep = nlMatch[1] + line;
          } else {
            sep = line;
          }
          inSep = true;
        } else {
          cur += line;
        }
      } else {
        if (isBlank) {
          sep += line;
        } else {
          blocks.push({ text: cur, sep: sep });
          cur = line;
          sep = '';
          inSep = false;
          var m2 = line.match(/^\s*(```|~~~)/);
          if (m2) { fence = true; fc = m2[1].charAt(0); }
        }
      }
    }
    if (cur !== '' || sep !== '' || !blocks.length) {
      if (!inSep) {
        var endNl = cur.match(/(\r\n|\n)$/);
        if (endNl) {
          cur = cur.slice(0, -endNl[1].length);
          sep = endNl[1];
        }
      }
      blocks.push({ text: cur, sep: sep });
    }
    return { prefix: prefix, blocks: blocks };
  }
  function joinMdBlocks(prefix, blocks) {
    var out = String(prefix || '');
    for (var i = 0; i < (blocks || []).length; i++) {
      out += (blocks[i].text || '') + (blocks[i].sep || '');
    }
    return out;
  }
  function syncMdBlocksFromContent() {
    var sp = splitMdBlocks(state.content);
    state.mdPrefix = sp.prefix;
    state.mdBlocks = sp.blocks;
  }
  function parseMarkdownOutlineClient(src) {
    var outline = [];
    var lines = String(src || '').split(/\r?\n/);
    var fenceChar = '', fenceLen = 0;
    for (var i = 0; i < lines.length; i++) {
      var line = lines[i];
      var fm = line.match(/^\s*(`{3,}|~{3,})(.*)$/);
      if (fm) {
        var ch = fm[1].charAt(0), ln = fm[1].length;
        if (!fenceChar) { fenceChar = ch; fenceLen = ln; continue; }
        if (ch === fenceChar && ln >= fenceLen && fm[2].trim() === '') { fenceChar = ''; fenceLen = 0; continue; }
      }
      if (fenceChar) continue;
      var hm = line.match(/^(#{1,6})\s+(.*)$/);
      if (hm) {
        outline.push({
          id: 'm' + (i + 1),
          level: hm[1].length,
          text: hm[2].replace(/\s+#+\s*$/, '').trim(),
          line: i + 1,
          kind: 'md-heading'
        });
      }
    }
    return outline;
  }
  function assignMarkdownHeadingSlugsAndOutline(paper) {
    var rawHeadings = parseMarkdownOutlineClient(state.content);
    var usedSlugs = new Map();
    var domHeadings = $$('h1,h2,h3,h4,h5,h6', paper);
    state.outline = domHeadings.map(function (h, idx) {
      var plainText = (h.textContent || '').trim();
      var base = slugifyHeading(plainText);
      var count = usedSlugs.get(base) || 0;
      usedSlugs.set(base, count + 1);
      var slug = count === 0 ? base : (base + '-' + count);
      h.id = slug;
      var rawInfo = rawHeadings[idx];
      return {
        id: slug,
        level: Number(h.tagName.slice(1)) || 1,
        text: plainText || (rawInfo ? rawInfo.text : '章节'),
        line: rawInfo ? rawInfo.line : 1,
        el: h,
        kind: 'md-heading'
      };
    });
  }
  async function renderMarkdown() {
    var doc = $('#doc');
    if (state.sourceMode) {
      state.outline = parseMarkdownOutlineClient(state.content);
      buildDrawer();
      return renderSourceEditor('mdSource');
    }
    doc.classList.add('paper-mode');
    try {
      await loadScript('/vendor/marked.min.js');
      await loadScript('/vendor/katex.min.js');
      await loadScript('/vendor/auto-render.min.js');
      await loadStyle('/vendor/katex.min.css');
    } catch (e) { /* still render plain markdown */ }
    doc.innerHTML = '<div class="paper md-paper" id="mdPaper"></div>';
    var paper = $('#mdPaper', doc);
    (state.mdBlocks || []).forEach(function (b, i) {
      var wrap = document.createElement('div');
      wrap.className = 'md-block';
      wrap.setAttribute('data-md-block', i);
      wrap.innerHTML = markedBlock(b && typeof b === 'object' ? b.text : b);
      paper.appendChild(wrap);
    });
    assignMarkdownHeadingSlugsAndOutline(paper);
    renderMath(paper);
    enhanceMarkdownLinks(paper);
    buildDrawer();
  }
  function markedBlock(src) {
    try { return window.marked.parse(src); }
    catch (e) { return '<p>' + esc(src) + '</p>'; }
  }
  function renderMath(root) {
    try {
      window.renderMathInElement(root, {
        delimiters: [
          { left: '$$', right: '$$', display: true },
          { left: '$', right: '$', display: false },
          { left: '\\(', right: '\\)', display: false },
          { left: '\\[', right: '\\]', display: true }
        ],
        throwOnError: false
      });
    } catch (e) { /* ignore */ }
  }
  function inlineEditMd(el) {
    var idx = +el.getAttribute('data-md-block');
    var block = state.mdBlocks && state.mdBlocks[idx];
    var origRaw = block ? String(block.text || '') : '';
    var origVal = origRaw.replace(/\r\n/g, '\n');
    var ta = document.createElement('textarea');
    ta.className = 'inline-editor';
    ta.value = origVal;
    el.replaceWith(ta);
    ta.focus();
    var cancelled = false;
    var commit = function () {
      if (cancelled || ta.value === origVal) {
        ta.replaceWith(el);
        return;
      }
      var nextRaw = applyTextEol(ta.value);
      state.mdBlocks[idx].text = nextRaw;
      state.content = joinMdBlocks(state.mdPrefix, state.mdBlocks);
      markDirty();
      if (/\n\s*\n/.test(ta.value)) {
        syncMdBlocksFromContent();
        renderMarkdown();
        return;
      }
      var wrap = document.createElement('div');
      wrap.className = 'md-block';
      wrap.setAttribute('data-md-block', idx);
      wrap.innerHTML = markedBlock(nextRaw);
      ta.replaceWith(wrap);
      var mdPaper = $('#mdPaper');
      if (mdPaper) assignMarkdownHeadingSlugsAndOutline(mdPaper);
      renderMath(wrap);
      if (mdPaper) enhanceMarkdownLinks(mdPaper);
      buildDrawer();
    };
    ta.addEventListener('blur', commit, { once: true });
    ta.addEventListener('keydown', function (e) {
      if (e.key === 'Escape') { e.stopPropagation(); cancelled = true; ta.blur(); }
      else if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); ta.blur(); }
    });
  }

  // ---- html ----
  function renderHtml() {
    var doc = $('#doc');
    var sc = $('#scroll');
    if (state.sourceMode) {
      if (sc) sc.classList.remove('html-scroll-lock');
      return renderSourceEditor('htmlSource');
    }
    doc.classList.add('paper-mode', 'html-mode');
    if (sc) sc.classList.add('html-scroll-lock');
    $('#doc').style.zoom = '1';
    state.appliedDocZoom = 1;
    doc.innerHTML = '<div class="html-wrap"><iframe id="htmlFrame" sandbox="allow-scripts allow-forms allow-popups" referrerpolicy="no-referrer"></iframe></div>';
    var anc = state.pendingHtmlAnchor || '';
    state.pendingHtmlAnchor = '';
    $('#htmlFrame').src = htmlPreviewUrl(anc);
  }

  // ---- code / text ----
  function splitHighlightedLines(html) {
    var rawLines = String(html || '').split(/\r?\n/);
    var openTags = [];
    return rawLines.map(function (line) {
      var prefix = openTags.join('');
      var tagRe = /<\/?span\b[^>]*>/gi;
      var m;
      while ((m = tagRe.exec(line))) {
        if (/^<\//.test(m[0])) {
          if (openTags.length) openTags.pop();
        } else {
          openTags.push(m[0]);
        }
      }
      var suffix = '';
      for (var k = openTags.length - 1; k >= 0; k--) suffix += '</span>';
      return prefix + line + suffix;
    });
  }
  function renderCode() {
    var doc = $('#doc');
    if (state.mode === 'edit') return renderSourceEditor('codeSource');
    doc.classList.add('paper-mode');
    doc.innerHTML = '<div class="paper code-paper" id="codePaper"></div>';
    var paper = $('#codePaper', doc);
    var lines = String(state.content || '').split(/\r?\n/);
    var frags = [];
    if (state.parse.highlightedHtml) {
      var inner = state.parse.highlightedHtml;
      inner = inner.replace(/^\s*<pre[^>]*>/i, '').replace(/<\/pre>\s*$/i, '');
      inner = inner.replace(/^\s*<code[^>]*>/i, '').replace(/<\/code>\s*$/i, '');
      frags = splitHighlightedLines(inner);
    }
    lines.forEach(function (line, i) {
      var row = document.createElement('div');
      row.className = 'code-line';
      row.setAttribute('data-line', i);
      row.innerHTML = '<span class="ln">' + (i + 1) + '</span><span class="lc">' +
        (frags[i] != null ? frags[i] : esc(line)) + '</span>';
      paper.appendChild(row);
    });
    enhanceBareUrls(paper);
  }
  function inlineEditLine(el) {
    var i = +el.getAttribute('data-line');
    var ta = document.createElement('textarea');
    ta.className = 'inline-editor code-inline';
    var arr = String(state.content || '').split(/\r?\n/);
    var origVal = arr[i] != null ? arr[i] : '';
    ta.value = origVal;
    el.replaceWith(ta);
    ta.focus();
    var cancelled = false;
    var commit = function () {
      if (cancelled || ta.value === origVal) {
        ta.replaceWith(el);
        return;
      }
      var a = String(state.content || '').split(/\r?\n/);
      a[i] = ta.value;
      state.content = applyTextEol(a.join('\n'));
      markDirty();
      if (ta.value.indexOf('\n') >= 0) {
        state.parse.highlightedHtml = '';
        renderCode();
        return;
      }
      var row = document.createElement('div');
      row.className = 'code-line';
      row.setAttribute('data-line', i);
      row.innerHTML = '<span class="ln">' + (i + 1) + '</span><span class="lc">' + esc(ta.value) + '</span>';
      ta.replaceWith(row);
      enhanceBareUrls(row);
    };
    ta.addEventListener('blur', commit, { once: true });
    ta.addEventListener('keydown', function (e) {
      if (e.key === 'Escape') { e.stopPropagation(); cancelled = true; ta.blur(); }
      else if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); ta.blur(); }
    });
  }
  function syncTextareaBackdropScroll(ta) {
    if (!ta) return;
    var wrap = ta.parentElement;
    if (!wrap || !wrap.classList.contains('source-editor-wrap')) return;
    var inner = $('.source-backdrop-inner', wrap);
    if (!inner) return;
    inner.style.transform = 'translate(' + (-ta.scrollLeft) + 'px,' + (-ta.scrollTop) + 'px)';
  }
  function renderTextareaFindBackdrop(ta, matches, activeIdx) {
    if (!ta) return;
    var wrap = ta.parentElement;
    if (!wrap || !wrap.classList.contains('source-editor-wrap')) return;
    var inner = $('.source-backdrop-inner', wrap);
    if (!inner) return;
    if (!matches || !matches.length) {
      inner.innerHTML = '';
      return;
    }
    var val = ta.value || '';
    var parts = [];
    var cursor = 0;
    for (var i = 0; i < matches.length; i++) {
      var m = matches[i];
      if (m.start < cursor || m.end > val.length) continue;
      if (m.start > cursor) parts.push(esc(val.slice(cursor, m.start)));
      parts.push('<mark class="qd-ta-hl' + (i === activeIdx ? ' active' : '') + '">' + esc(val.slice(m.start, m.end)) + '</mark>');
      cursor = m.end;
    }
    if (cursor < val.length) parts.push(esc(val.slice(cursor)));
    if (val.endsWith('\n')) parts.push('\n');
    inner.innerHTML = parts.join('');
    syncTextareaBackdropScroll(ta);
  }
  function renderSourceEditor(id) {
    var doc = $('#doc');
    doc.innerHTML = '';
    var wrap = document.createElement('div');
    wrap.className = 'source-editor-wrap';
    var bd = document.createElement('div');
    bd.className = 'source-backdrop';
    bd.setAttribute('aria-hidden', 'true');
    var inner = document.createElement('div');
    inner.className = 'source-backdrop-inner';
    bd.appendChild(inner);
    var ta = document.createElement('textarea');
    ta.id = id; ta.className = 'source-editor'; ta.spellcheck = false;
    ta.setAttribute('wrap', 'off');
    ta.value = state.content || '';
    ta.addEventListener('scroll', function () { syncTextareaBackdropScroll(ta); });
    wrap.appendChild(bd);
    wrap.appendChild(ta);
    doc.appendChild(wrap);
    requestAnimationFrame(function () { ta.focus(); });
  }

  // ---- sheet ----
  function colName(n) {
    var s = '';
    n = n + 1;
    while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }
  function buildSheetCellHtml(r, c2, val, sheetLinks, sheetFormulas) {
    var key = r + '_' + c2;
    var link = sheetLinks && sheetLinks[key];
    var formula = sheetFormulas && sheetFormulas[key];
    var attrs = '';
    var cls = 'cell';
    if (formula) {
      cls += ' has-formula';
      attrs += ' title="' + esc('公式: ' + formula + '（双击编辑公式）') + '"';
    }
    if (link && link.target) {
      var lt = String(link.target).trim();
      var jKind = isExternalUrl(lt) ? 'url' : (isSheetRef(lt) ? 'sheet-cell' : 'local');
      var jLabel = link.tooltip || (jKind === 'sheet-cell' ? ('跳至单元格 ' + lt.replace(/^#/, '')) : (jKind === 'url' ? lt : ('打开 ' + lt)));
      cls += ' qd-jump qd-jump-native';
      attrs += ' data-qd-jump="' + jKind + '" data-qd-source="native" data-qd-target="' + esc(lt) + '" data-qd-label="' + esc(jLabel) + '"';
    } else {
      var um = String(val).match(/https?:\/\/[^\s<>'"()，。；！？、】）]+/i);
      if (um) {
        cls += ' qd-jump qd-jump-smart';
        attrs += ' data-qd-jump="url" data-qd-source="smart" data-qd-target="' + esc(um[0]) + '" data-qd-label="' + esc(um[0]) + '"';
      }
    }
    return '<div class="' + cls + '" data-r="' + r + '" data-c="' + c2 + '"' + attrs + '>' + esc(val) + '</div>';
  }
  function getSheetMaxCols(sheet) {
    var cols = 1;
    var rows = (sheet && sheet.rows) || [];
    for (var ri = 0; ri < rows.length; ri++) cols = Math.max(cols, (rows[ri] || []).length);
    return cols;
  }
  function getSheetFilterMap() {
    var k = String(state.currentSheet);
    if (!state.sheetFilters.has(k)) state.sheetFilters.set(k, new Map());
    return state.sheetFilters.get(k);
  }
  function getFilteredRowIndices(sheet) {
    var rows = (sheet && sheet.rows) || [];
    var fmap = state.sheetFilters.get(String(state.currentSheet));
    if (!fmap || !fmap.size) {
      var all = [];
      for (var i = 0; i < rows.length; i++) all.push(i);
      return all;
    }
    var out = [];
    var startData = state.sheetHeaderRow ? 1 : 0;
    for (var r = 0; r < rows.length; r++) {
      if (r < startData) { out.push(r); continue; }
      var row = rows[r] || [];
      var pass = true;
      fmap.forEach(function (allowedSet, colIdx) {
        if (!pass) return;
        var v = String(row[colIdx] == null ? '' : row[colIdx]);
        if (!allowedSet.has(v)) pass = false;
      });
      if (pass) out.push(r);
    }
    return out;
  }
  function closeSheetFilterPop() {
    var pop = $('#sheetFilterPop');
    if (pop) pop.remove();
    state.sheetFilterPopCol = -1;
  }
  function normalizeSheetSel(sheet) {
    if (!sheet) return null;
    var rows = sheet.rows || [];
    var maxR = Math.max(0, rows.length - 1);
    var maxC = Math.max(0, getSheetMaxCols(sheet) - 1);
    if (!state.sheetSel) {
      state.sheetSel = { type: 'cell', r1: 0, c1: 0, r2: 0, c2: 0, anchorR: 0, anchorC: 0 };
    }
    var s = state.sheetSel;
    var r1 = Math.max(0, Math.min(maxR, Math.min(s.r1, s.r2)));
    var r2 = Math.max(0, Math.min(maxR, Math.max(s.r1, s.r2)));
    var c1 = Math.max(0, Math.min(maxC, Math.min(s.c1, s.c2)));
    var c2 = Math.max(0, Math.min(maxC, Math.max(s.c1, s.c2)));
    return { type: s.type, r1: r1, c1: c1, r2: r2, c2: c2, anchorR: Math.max(0, Math.min(maxR, s.anchorR)), anchorC: Math.max(0, Math.min(maxC, s.anchorC)) };
  }
  function updateSheetSelectionUI() {
    var sheet = state.sheets && state.sheets[state.currentSheet];
    if (!sheet) return;
    var sel = normalizeSheetSel(sheet);
    if (!sel) return;
    $$('#sheetTable td.cell-sel, #sheetTable td.cell-active').forEach(function (el) { el.classList.remove('cell-sel', 'cell-active'); });
    $$('#sheetTable thead th.col-sel').forEach(function (el) { el.classList.remove('col-sel'); });
    $$('#sheetTable td.rownum.row-sel').forEach(function (el) { el.classList.remove('row-sel'); });

    $$('#sheetTable thead th[data-col]').forEach(function (th) {
      var c = +th.getAttribute('data-col');
      if (c >= sel.c1 && c <= sel.c2) th.classList.add('col-sel');
    });
    $$('#sheetTable tbody tr[data-row]').forEach(function (tr) {
      var r = +tr.getAttribute('data-row');
      if (r < sel.r1 || r > sel.r2) return;
      var rn = $('td.rownum', tr);
      if (rn) rn.classList.add('row-sel');
      $$('td > .cell[data-c]', tr).forEach(function (cellEl) {
        var c = +cellEl.getAttribute('data-c');
        if (c >= sel.c1 && c <= sel.c2) {
          var td = cellEl.parentElement;
          td.classList.add('cell-sel');
          if (r === sel.anchorR && c === sel.anchorC) td.classList.add('cell-active');
        }
      });
    });

    var addrEl = $('#sheetAddr');
    if (addrEl) {
      if (sel.type === 'all') addrEl.textContent = '全表';
      else if (sel.type === 'row') addrEl.textContent = sel.r1 === sel.r2 ? ('第 ' + (sel.r1 + 1) + ' 行') : ('第 ' + (sel.r1 + 1) + '-' + (sel.r2 + 1) + ' 行');
      else if (sel.type === 'col') addrEl.textContent = sel.c1 === sel.c2 ? (colName(sel.c1) + ' 列') : (colName(sel.c1) + ':' + colName(sel.c2) + ' 列');
      else if (sel.r1 === sel.r2 && sel.c1 === sel.c2) addrEl.textContent = colName(sel.c1) + (sel.r1 + 1);
      else addrEl.textContent = colName(sel.c1) + (sel.r1 + 1) + ':' + colName(sel.c2) + (sel.r2 + 1);
    }

    var fx = $('#sheetFormulaInput');
    if (fx) {
      var fMap = (state.sheetFormulas && state.sheetFormulas[state.currentSheet]) || {};
      var key = sel.anchorR + '_' + sel.anchorC;
      var raw = fMap[key] != null ? fMap[key] : ((sheet.rows[sel.anchorR] || [])[sel.anchorC] || '');
      if (document.activeElement !== fx) fx.value = raw;
    }

    var statsEl = $('#sheetStats');
    if (statsEl) {
      var cellCount = (sel.r2 - sel.r1 + 1) * (sel.c2 - sel.c1 + 1);
      if (cellCount > 1 && cellCount <= 50000) {
        var nonEmpty = 0, numCount = 0, sum = 0;
        for (var r = sel.r1; r <= sel.r2; r++) {
          var row = sheet.rows[r] || [];
          for (var c = sel.c1; c <= sel.c2; c++) {
            var v = String(row[c] == null ? '' : row[c]).trim();
            if (!v) continue;
            nonEmpty++;
            var n = Number(v.replace(/,/g, ''));
            if (isFinite(n)) { numCount++; sum += n; }
          }
        }
        var txt = '已选 ' + cellCount + ' 格 · 计数 ' + nonEmpty;
        if (numCount > 0) {
          txt += ' · 求和 ' + (+sum.toFixed(4)) + ' · 均值 ' + (+(sum / numCount).toFixed(4));
        }
        statsEl.textContent = txt;
      } else {
        statsEl.textContent = '';
      }
    }
  }
  function setSheetSelection(nextSel) {
    state.sheetSel = nextSel;
    updateSheetSelectionUI();
  }
  function shiftSheetEditsAfterOp(sheetName, op, sortPerm) {
    var next = new Map();
    state.sheetEdits.forEach(function (ed, k) {
      if (ed.sheet !== sheetName) { next.set(k, ed); return; }
      var r = ed.r, c = ed.c;
      if (op.type === 'insert-rows' && r >= op.index) r += op.count;
      else if (op.type === 'delete-rows') {
        if (r >= op.index && r < op.index + op.count) return;
        if (r >= op.index + op.count) r -= op.count;
      } else if (op.type === 'insert-cols' && c >= op.index) c += op.count;
      else if (op.type === 'delete-cols') {
        if (c >= op.index && c < op.index + op.count) return;
        if (c >= op.index + op.count) c -= op.count;
      } else if (op.type === 'sort-rows' && sortPerm) {
        if (sortPerm.has(r)) r = sortPerm.get(r);
      }
      var nk = sheetName + '\0' + r + '\0' + c;
      next.set(nk, { sheet: sheetName, r: r, c: c, value: ed.value });
    });
    state.sheetEdits = next;
  }
  function compareSheetVals(a, b) {
    var sa = String(a == null ? '' : a).trim();
    var sb = String(b == null ? '' : b).trim();
    if (!sa && !sb) return 0;
    if (!sa) return 1;
    if (!sb) return -1;
    var na = Number(sa.replace(/,/g, ''));
    var nb = Number(sb.replace(/,/g, ''));
    if (isFinite(na) && isFinite(nb)) return na - nb;
    return sa.localeCompare(sb, 'zh-CN', { numeric: true, sensitivity: 'base' });
  }
  function runSheetAction(action, opt) {
    var sheet = state.sheets && state.sheets[state.currentSheet];
    if (!sheet) return;
    var editable = isEditable();
    var sel = normalizeSheetSel(sheet);
    var rows = sheet.rows;
    var cols = getSheetMaxCols(sheet);

    if (action === 'copy') {
      var lines = [];
      for (var r = sel.r1; r <= sel.r2; r++) {
        var row = rows[r] || [];
        var vals = [];
        for (var c = sel.c1; c <= sel.c2; c++) vals.push(String(row[c] == null ? '' : row[c]));
        lines.push(vals.join('\t'));
      }
      var tsv = lines.join('\n');
      if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(tsv).then(function () { toast('已复制选区（可直接粘贴到 Excel）'); }).catch(function () { toast('复制失败'); });
      }
      return;
    }
    if (action === 'clear-filters') {
      state.sheetFilters.delete(String(state.currentSheet));
      closeSheetFilterPop();
      renderSheet();
      toast('已清除全部筛选');
      return;
    }
    if (action === 'sort-asc' || action === 'sort-desc') {
      var sortCol = (opt && typeof opt.col === 'number') ? opt.col : sel.anchorC;
      var dir = action === 'sort-desc' ? 'desc' : 'asc';
      var dirMul = dir === 'desc' ? -1 : 1;
      var startR = state.sheetHeaderRow ? 1 : 0;
      var idxs = [];
      for (var ri = startR; ri < rows.length; ri++) idxs.push(ri);
      idxs.sort(function (a, b) {
        var va = (rows[a] || [])[sortCol] || '';
        var vb = (rows[b] || [])[sortCol] || '';
        var cmp = compareSheetVals(va, vb);
        return cmp === 0 ? (a - b) : cmp * dirMul;
      });
      var perm = new Map();
      var nextRows = rows.slice(0, startR);
      idxs.forEach(function (origR, pos) {
        perm.set(origR, startR + pos);
        nextRows.push(rows[origR]);
      });
      sheet.rows = nextRows;
      if (editable) {
        var sOp = { type: 'sort-rows', sheet: sheet.name, col: sortCol, dir: dir, headerRow: !!state.sheetHeaderRow };
        state.sheetOps.push(sOp);
        shiftSheetEditsAfterOp(sheet.name, sOp, perm);
        markDirty();
      }
      closeSheetFilterPop();
      renderSheet();
      toast('已按 ' + colName(sortCol) + ' 列' + (dir === 'asc' ? '升序' : '降序') + '排列');
      return;
    }
    if (!editable) { toast('当前表格格式为只读，仅支持选择、复制、排序与筛选'); return; }

    if (action === 'insert-row-above' || action === 'insert-row-below') {
      var atR = action === 'insert-row-above' ? sel.r1 : sel.r2 + 1;
      var cntR = Math.max(1, sel.r2 - sel.r1 + 1);
      var blanks = [];
      for (var bi = 0; bi < cntR; bi++) blanks.push(new Array(cols).fill(''));
      Array.prototype.splice.apply(rows, [atR, 0].concat(blanks));
      var rOp = { type: 'insert-rows', sheet: sheet.name, index: atR, count: cntR };
      state.sheetOps.push(rOp);
      shiftSheetEditsAfterOp(sheet.name, rOp);
      markDirty();
      setSheetSelection({ type: 'row', r1: atR, r2: atR + cntR - 1, c1: 0, c2: Math.max(0, cols - 1), anchorR: atR, anchorC: 0 });
      renderSheet();
      toast('已插入 ' + cntR + ' 行');
      return;
    }
    if (action === 'delete-rows') {
      var delCntR = sel.r2 - sel.r1 + 1;
      if (rows.length <= delCntR) { toast('至少保留 1 行'); return; }
      rows.splice(sel.r1, delCntR);
      var drOp = { type: 'delete-rows', sheet: sheet.name, index: sel.r1, count: delCntR };
      state.sheetOps.push(drOp);
      shiftSheetEditsAfterOp(sheet.name, drOp);
      markDirty();
      var nr = Math.min(sel.r1, rows.length - 1);
      setSheetSelection({ type: 'cell', r1: nr, r2: nr, c1: sel.c1, c2: sel.c1, anchorR: nr, anchorC: sel.c1 });
      renderSheet();
      toast('已删除 ' + delCntR + ' 行');
      return;
    }
    if (action === 'insert-col-left' || action === 'insert-col-right') {
      var atC = action === 'insert-col-left' ? sel.c1 : sel.c2 + 1;
      var cntC = Math.max(1, sel.c2 - sel.c1 + 1);
      var blankCols = new Array(cntC).fill('');
      for (var ri2 = 0; ri2 < rows.length; ri2++) {
        while (rows[ri2].length < atC) rows[ri2].push('');
        Array.prototype.splice.apply(rows[ri2], [atC, 0].concat(blankCols));
      }
      var cOp = { type: 'insert-cols', sheet: sheet.name, index: atC, count: cntC };
      state.sheetOps.push(cOp);
      shiftSheetEditsAfterOp(sheet.name, cOp);
      markDirty();
      setSheetSelection({ type: 'col', r1: 0, r2: Math.max(0, rows.length - 1), c1: atC, c2: atC + cntC - 1, anchorR: 0, anchorC: atC });
      renderSheet();
      toast('已插入 ' + cntC + ' 列');
      return;
    }
    if (action === 'delete-cols') {
      var delCntC = sel.c2 - sel.c1 + 1;
      if (cols <= delCntC) { toast('至少保留 1 列'); return; }
      for (var ri3 = 0; ri3 < rows.length; ri3++) {
        if (rows[ri3].length > sel.c1) rows[ri3].splice(sel.c1, delCntC);
      }
      var dcOp = { type: 'delete-cols', sheet: sheet.name, index: sel.c1, count: delCntC };
      state.sheetOps.push(dcOp);
      shiftSheetEditsAfterOp(sheet.name, dcOp);
      markDirty();
      var nc = Math.max(0, Math.min(sel.c1, getSheetMaxCols(sheet) - 1));
      setSheetSelection({ type: 'cell', r1: sel.r1, r2: sel.r1, c1: nc, c2: nc, anchorR: sel.r1, anchorC: nc });
      renderSheet();
      toast('已删除 ' + delCntC + ' 列');
      return;
    }
    if (action === 'clear-cells') {
      for (var cr = sel.r1; cr <= sel.r2; cr++) {
        while (rows.length <= cr) rows.push([]);
        for (var cc = sel.c1; cc <= sel.c2; cc++) {
          if (String(rows[cr][cc] == null ? '' : rows[cr][cc]) !== '') {
            rows[cr][cc] = '';
            if (state.sheetFormulas && state.sheetFormulas[state.currentSheet]) {
              delete state.sheetFormulas[state.currentSheet][cr + '_' + cc];
            }
            state.sheetEdits.set(sheet.name + '\0' + cr + '\0' + cc, { sheet: sheet.name, r: cr, c: cc, value: '' });
          }
        }
      }
      markDirty();
      renderSheet();
      return;
    }
  }
  function openSheetFilterPopover(colIdx, anchorEl) {
    if (state.sheetFilterPopCol === colIdx && $('#sheetFilterPop')) {
      closeSheetFilterPop();
      return;
    }
    closeSheetFilterPop();
    var sheet = state.sheets && state.sheets[state.currentSheet];
    if (!sheet) return;
    state.sheetFilterPopCol = colIdx;
    var startData = state.sheetHeaderRow ? 1 : 0;
    var counts = new Map();
    for (var r = startData; r < sheet.rows.length; r++) {
      var v = String((sheet.rows[r] && sheet.rows[r][colIdx]) == null ? '' : sheet.rows[r][colIdx]);
      counts.set(v, (counts.get(v) || 0) + 1);
    }
    var vals = Array.from(counts.keys()).sort(compareSheetVals).slice(0, 300);
    var fmap = state.sheetFilters.get(String(state.currentSheet));
    var activeSet = fmap && fmap.get(colIdx);

    var pop = document.createElement('div');
    pop.id = 'sheetFilterPop';
    pop.className = 'sheet-filter-pop';
    var rect = anchorEl ? anchorEl.getBoundingClientRect() : { left: 80, bottom: 110 };
    pop.style.left = Math.max(8, Math.min(window.innerWidth - 246, rect.left)) + 'px';
    pop.style.top = Math.min(window.innerHeight - 350, rect.bottom + 4) + 'px';
    pop.innerHTML =
      '<div class="sfp-row">' +
        '<button type="button" class="sfp-btn" data-sfp="asc">↑ 升序</button>' +
        '<button type="button" class="sfp-btn" data-sfp="desc">↓ 降序</button>' +
      '</div>' +
      '<input type="text" class="sfp-search" id="sfpSearch" placeholder="搜索 ' + colName(colIdx) + ' 列值…" autocomplete="off">' +
      '<div class="sfp-row">' +
        '<button type="button" class="sfp-btn" data-sfp="all">全选</button>' +
        '<button type="button" class="sfp-btn" data-sfp="inv">反选</button>' +
      '</div>' +
      '<div class="sfp-list" id="sfpList">' +
        vals.map(function (v) {
          var checked = !activeSet || activeSet.has(v);
          return '<label class="sfp-item" data-val="' + esc(v) + '">' +
            '<input type="checkbox"' + (checked ? ' checked' : '') + ' value="' + esc(v) + '">' +
            '<span>' + (v ? esc(v) : '(空白)') + '</span><span class="sfp-cnt">' + counts.get(v) + '</span></label>';
        }).join('') +
      '</div>' +
      '<div class="sfp-row">' +
        '<button type="button" class="sfp-btn" data-sfp="clear">清除此列</button>' +
        '<button type="button" class="sfp-btn primary" data-sfp="apply">应用筛选</button>' +
      '</div>';
    document.body.appendChild(pop);
    var sInput = $('#sfpSearch', pop);
    if (sInput) {
      sInput.addEventListener('input', function () {
        var q = sInput.value.toLowerCase();
        $$('.sfp-item', pop).forEach(function (lbl) {
          var v = (lbl.getAttribute('data-val') || '').toLowerCase();
          lbl.style.display = (!q || v.indexOf(q) >= 0) ? '' : 'none';
        });
      });
      sInput.focus();
    }
    pop.addEventListener('click', function (e) {
      var btn = e.target.closest('[data-sfp]');
      if (!btn) return;
      var act = btn.getAttribute('data-sfp');
      if (act === 'asc') { runSheetAction('sort-asc', { col: colIdx }); return; }
      if (act === 'desc') { runSheetAction('sort-desc', { col: colIdx }); return; }
      if (act === 'all') {
        $$('.sfp-item input[type="checkbox"]', pop).forEach(function (cb) { if (cb.parentElement.style.display !== 'none') cb.checked = true; });
        return;
      }
      if (act === 'inv') {
        $$('.sfp-item input[type="checkbox"]', pop).forEach(function (cb) { if (cb.parentElement.style.display !== 'none') cb.checked = !cb.checked; });
        return;
      }
      if (act === 'clear') {
        var fm = state.sheetFilters.get(String(state.currentSheet));
        if (fm) { fm.delete(colIdx); if (!fm.size) state.sheetFilters.delete(String(state.currentSheet)); }
        closeSheetFilterPop();
        renderSheet();
        return;
      }
      if (act === 'apply') {
        var chosen = new Set();
        var totalCbs = 0;
        $$('.sfp-item input[type="checkbox"]', pop).forEach(function (cb) {
          totalCbs++;
          if (cb.checked) chosen.add(cb.value);
        });
        var fm2 = getSheetFilterMap();
        if (chosen.size >= totalCbs) {
          fm2.delete(colIdx);
          if (!fm2.size) state.sheetFilters.delete(String(state.currentSheet));
        } else {
          fm2.set(colIdx, chosen);
        }
        closeSheetFilterPop();
        renderSheet();
      }
    });
  }
  function renderSheet() {
    var doc = $('#doc');
    doc.classList.add('paper-mode');
    var sheet = state.sheets && state.sheets[state.currentSheet];
    if (!sheet) return;
    var editable = isEditable();
    var fmap = state.sheetFilters.get(String(state.currentSheet));
    var hasFilter = !!(fmap && fmap.size > 0);
    var filteredIndices = getFilteredRowIndices(sheet);
    var totalRows = sheet.rows.length;
    var matchedRows = filteredIndices.length;
    var shownCount = Math.min(matchedRows, state.sheetRowLimit || 500);
    var cols = getSheetMaxCols(sheet);
    var maxCols = Math.min(cols, state.sheetColLimit || 80);

    var tbHtml =
      '<div class="sheet-toolbar" id="sheetToolbar">' +
        '<div class="sheet-tb-row">' +
          '<span class="sheet-addr" id="sheetAddr">A1</span>' +
          '<span class="sheet-fx-label">fx</span>' +
          '<input type="text" class="sheet-fx-input" id="sheetFormulaInput"' + (editable ? '' : ' readonly') + ' placeholder="选中单元格内容 / 公式（Enter 确认）" autocomplete="off" spellcheck="false">' +
          '<span class="sheet-stats" id="sheetStats"></span>' +
        '</div>' +
        '<div class="sheet-tb-row">' +
          (editable ? (
            '<button type="button" class="sheet-tb-btn" data-sheet-act="insert-row-above">＋ 上插行</button>' +
            '<button type="button" class="sheet-tb-btn" data-sheet-act="insert-row-below">＋ 下插行</button>' +
            '<button type="button" class="sheet-tb-btn danger" data-sheet-act="delete-rows">删行</button>' +
            '<span class="sheet-tb-sep"></span>' +
            '<button type="button" class="sheet-tb-btn" data-sheet-act="insert-col-left">＋ 左插列</button>' +
            '<button type="button" class="sheet-tb-btn" data-sheet-act="insert-col-right">＋ 右插列</button>' +
            '<button type="button" class="sheet-tb-btn danger" data-sheet-act="delete-cols">删列</button>' +
            '<span class="sheet-tb-sep"></span>'
          ) : '') +
          '<button type="button" class="sheet-tb-btn" data-sheet-act="sort-asc">↑ 升序</button>' +
          '<button type="button" class="sheet-tb-btn" data-sheet-act="sort-desc">↓ 降序</button>' +
          '<button type="button" class="sheet-tb-btn' + (hasFilter ? ' active' : '') + '" data-sheet-act="open-filter">▾ 筛选列</button>' +
          (hasFilter ? '<button type="button" class="sheet-tb-btn danger" data-sheet-act="clear-filters">清除筛选 (' + matchedRows + '/' + totalRows + ')</button>' : '') +
          '<label class="sheet-tb-chk"><input type="checkbox" id="sheetHeaderChk"' + (state.sheetHeaderRow ? ' checked' : '') + '> 首行表头</label>' +
          '<span class="sheet-tb-sep"></span>' +
          '<button type="button" class="sheet-tb-btn" data-sheet-act="copy">复制选区</button>' +
        '</div>' +
      '</div>';

    doc.innerHTML = '<div class="paper sheet-wrap">' + tbHtml + '<table class="sheet-table" id="sheetTable"></table><div id="sheetMore"></div></div>';
    var html = '<thead><tr><th class="rownum sheet-all" title="点击全选">◢</th>';
    for (var c = 0; c < maxCols; c++) {
      var colFiltered = !!(fmap && fmap.has(c));
      html += '<th data-col="' + c + '"><div class="col-hdr"><span>' + colName(c) + '</span>' +
        '<button type="button" class="col-flt-btn' + (colFiltered ? ' filtered' : '') + '" data-col-filter="' + c + '" title="排序 / 筛选 ' + colName(c) + ' 列">▾</button></div></th>';
    }
    html += '</tr></thead><tbody>';
    var sheetLinks = (state.sheetLinks && state.sheetLinks[state.currentSheet]) || {};
    var sheetFormulas = (state.sheetFormulas && state.sheetFormulas[state.currentSheet]) || {};
    for (var vi = 0; vi < shownCount; vi++) {
      var r = filteredIndices[vi];
      var row = sheet.rows[r] || [];
      html += '<tr data-row="' + r + '"><td class="rownum" data-row="' + r + '">' + (r + 1) + '</td>';
      for (var c2 = 0; c2 < maxCols; c2++) {
        var val = row[c2] || '';
        html += '<td>' + buildSheetCellHtml(r, c2, val, sheetLinks, sheetFormulas) + '</td>';
      }
      html += '</tr>';
    }
    html += '</tbody>';
    $('#sheetTable', doc).innerHTML = html;
    var more = $('#sheetMore', doc);
    if ((matchedRows > shownCount || cols > maxCols) && more) {
      var btns = [];
      if (matchedRows > shownCount) {
        btns.push('<button type="button" class="find-action" id="sheetLoadMore">加载更多行（已显示 ' + shownCount + ' / ' + matchedRows + ' 行）</button>');
      }
      if (cols > maxCols) {
        btns.push('<button type="button" class="find-action" id="sheetLoadMoreCols">加载更多列（已显示 ' + maxCols + ' / ' + cols + ' 列）</button>');
      }
      more.innerHTML = '<div style="padding:12px;text-align:center;display:flex;gap:8px;justify-content:center">' + btns.join('') + '</div>';
    }

    var fxInput = $('#sheetFormulaInput', doc);
    if (fxInput && editable) {
      fxInput.addEventListener('keydown', function (e) {
        if (e.key === 'Enter') {
          e.preventDefault();
          var s = normalizeSheetSel(sheet);
          var nv = fxInput.value;
          while (sheet.rows.length <= s.anchorR) sheet.rows.push([]);
          sheet.rows[s.anchorR][s.anchorC] = nv;
          var key = s.anchorR + '_' + s.anchorC;
          if (nv.charAt(0) === '=' && nv.length > 1) sheetFormulas[key] = nv;
          else delete sheetFormulas[key];
          state.sheetEdits.set(sheet.name + '\0' + s.anchorR + '\0' + s.anchorC, {
            sheet: sheet.name, r: s.anchorR, c: s.anchorC, value: nv
          });
          markDirty();
          var cellEl = $('#sheetTable .cell[data-r="' + s.anchorR + '"][data-c="' + s.anchorC + '"]');
          if (cellEl) {
            var holder = document.createElement('div');
            holder.innerHTML = buildSheetCellHtml(s.anchorR, s.anchorC, nv, sheetLinks, sheetFormulas);
            cellEl.replaceWith(holder.firstChild);
          }
          fxInput.blur();
          updateSheetSelectionUI();
        } else if (e.key === 'Escape') {
          fxInput.blur();
          updateSheetSelectionUI();
        }
      });
    }
    var hdrChk = $('#sheetHeaderChk', doc);
    if (hdrChk) {
      hdrChk.addEventListener('change', function () {
        state.sheetHeaderRow = !!hdrChk.checked;
        renderSheet();
      });
    }
    var sheetTb = $('#sheetToolbar', doc);
    var sheetWrapEl = $('.sheet-wrap', doc);
    if (sheetTb && sheetWrapEl) {
      requestAnimationFrame(function () {
        sheetWrapEl.style.setProperty('--sheet-tb-h', sheetTb.offsetHeight + 'px');
      });
    }
    updateSheetSelectionUI();
  }
  function inlineEditCell(el) {
    var r = +el.getAttribute('data-r'), c = +el.getAttribute('data-c');
    var sheetIdx = state.currentSheet;
    var sheet = state.sheets[sheetIdx];
    if (!sheet) return;
    var sheetLinks = (state.sheetLinks && state.sheetLinks[sheetIdx]) || {};
    var sheetFormulas = (state.sheetFormulas && state.sheetFormulas[sheetIdx]) || {};
    var cellKey = r + '_' + c;
    var origDisplay = (sheet.rows[r] || [])[c] || '';
    var origFormula = sheetFormulas[cellKey] || '';
    var origEditable = origFormula || origDisplay;
    var ta = document.createElement('textarea');
    ta.className = 'inline-editor';
    ta.value = origEditable;
    el.replaceWith(ta);
    ta.focus(); ta.select();
    var cancelled = false;
    var commit = function () {
      if (cancelled || ta.value === origEditable) {
        ta.replaceWith(el);
        return;
      }
      var nextVal = ta.value;
      var rows = sheet.rows;
      while (rows.length <= r) rows.push([]);
      rows[r][c] = nextVal;
      if (nextVal.charAt(0) === '=' && nextVal.length > 1) {
        sheetFormulas[cellKey] = nextVal;
      } else {
        delete sheetFormulas[cellKey];
      }
      state.sheetEdits.set(sheet.name + '\0' + r + '\0' + c, {
        sheet: sheet.name, r: r, c: c, value: nextVal
      });
      markDirty();
      var holder = document.createElement('div');
      holder.innerHTML = buildSheetCellHtml(r, c, nextVal, sheetLinks, sheetFormulas);
      ta.replaceWith(holder.firstChild);
      updateSheetSelectionUI();
    };
    ta.addEventListener('blur', commit, { once: true });
    ta.addEventListener('keydown', function (e) {
      if (e.key === 'Escape') { e.stopPropagation(); cancelled = true; ta.blur(); }
      else if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); ta.blur(); }
    });
  }
  function renderSheetBar() {
    var bar = $('#sheetbar');
    var sheets = state.sheets || [];
    var isXlsxEditable = isEditable() && state.meta && /\.xlsx$/i.test(state.meta.name || '');
    if (sheets.length < 2 && !isXlsxEditable) {
      bar.classList.add('hidden'); $('#stage').classList.remove('with-sheet');
      return;
    }
    var html = sheets.map(function (s, i) {
      var active = i === state.currentSheet;
      return '<button type="button" class="sheet-tab' + (active ? ' active' : '') + '" data-sheet="' + i + '" title="' + (isXlsxEditable ? '双击重命名工作表' : esc(s.name)) + '">' + esc(s.name) + '</button>' +
        (isXlsxEditable && active && sheets.length > 1
          ? '<button type="button" class="sheet-tab-del" data-sheet-del="' + i + '" title="删除当前工作表">×</button>'
          : '');
    }).join('');
    if (isXlsxEditable) {
      html += '<button type="button" class="sheet-tab-add" id="sheetAddBtn" title="新建工作表">＋</button>';
    }
    bar.innerHTML = html;
    bar.classList.remove('hidden');
    $('#stage').classList.add('with-sheet');
  }

  // ---- image / media ----
  function renderImage() {
    var doc = $('#doc');
    if (isSvg() && state.sourceMode) return renderSourceEditor('htmlSource');
    doc.classList.add('paper-mode');
    $('#doc').style.zoom = '1';
    state.appliedDocZoom = 1;
    var src = (isSvg() && state.dirty && state.content)
      ? ('data:image/svg+xml;charset=utf-8,' + encodeURIComponent(state.content))
      : rawUrl();
    doc.innerHTML = '<div class="img-wrap bg-light"><div class="img-stage" id="imgStage"><img id="theImg" src="' + esc(src) + '" alt=""></div></div>';
    var img = $('#theImg');
    if (img) {
      img.addEventListener('load', function () { applyImageTransform(); });
    }
    applyImageTransform(); applyImageBg();
  }
  function applyImageTransform() {
    var img = $('#theImg');
    var stage = $('#imgStage');
    var sc = $('#scroll');
    if (!img || !stage) return;
    $('#doc').style.zoom = '1';
    state.appliedDocZoom = 1;
    var nw = img.naturalWidth || (isSvg() ? 800 : 0);
    var nh = img.naturalHeight || (isSvg() ? 600 : 0);
    if (!nw || !nh) {
      img.style.transform = 'translate(-50%, -50%) rotate(' + state.rotate + 'deg)';
      return;
    }
    var availW = Math.max(160, (sc ? sc.clientWidth : 800) - 48);
    var availH = Math.max(160, (sc ? sc.clientHeight : 600) - 48);
    var fitScale = (nw > availW || nh > availH) ? Math.min(availW / nw, availH / nh) : 1;
    var dispW = Math.max(16, Math.round(nw * fitScale * (state.zoom || 1)));
    var dispH = Math.max(16, Math.round(nh * fitScale * (state.zoom || 1)));
    var oddRot = (Math.abs(state.rotate) % 180) === 90;
    var boxW = oddRot ? dispH : dispW;
    var boxH = oddRot ? dispW : dispH;
    stage.style.width = boxW + 'px';
    stage.style.height = boxH + 'px';
    img.style.width = dispW + 'px';
    img.style.height = dispH + 'px';
    img.style.transform = 'translate(-50%, -50%) rotate(' + state.rotate + 'deg)';
  }
  function applyImageBg() {
    var w = $('.img-wrap');
    if (!w) return;
    w.classList.remove('bg-light', 'bg-dark', 'bg-checker');
    w.classList.add(['bg-light', 'bg-dark', 'bg-checker'][state.bgIndex % 3]);
  }
  function renderMedia() {
    var doc = $('#doc');
    doc.classList.add('paper-mode');
    var src = esc(rawUrl());
    if (state.parse.kind === 'video') {
      doc.innerHTML = '<div class="media-wrap"><video controls preload="metadata" src="' + src + '"></video></div>';
    } else {
      doc.innerHTML = '<div class="media-wrap"><audio controls preload="metadata" src="' + src + '"></audio></div>';
    }
  }

  // ------------------------------------------------------------------
  // editing mode
  // ------------------------------------------------------------------
  function enterEdit() {
    if (!isEditable()) return;
    if (state.parse.kind !== 'docx' && state.parse.kind !== 'pptx') return;
    state.mode = 'edit';
    $('#doc').classList.add('editing');
    $$('#doc [data-block-id],#doc [data-item-id],#doc [data-notes-id]').forEach(function (el) {
      el.setAttribute('contenteditable', 'plaintext-only');
    });
    syncModeButtons();
  }
  function exitEdit() {
    if (state.mode !== 'edit') return;
    state.mode = 'preview';
    $('#doc').classList.remove('editing');
    $$('#doc [contenteditable]').forEach(function (el) { el.removeAttribute('contenteditable'); });
    if (state.findReplaceOpen) {
      state.findReplaceOpen = false;
      var rr = $('#replaceRow');
      if (rr) rr.classList.add('hidden');
    }
    syncModeButtons();
  }
  function onDocDblClick(e) {
    if (!state.meta || !state.parse) return;
    var t = e.target, k = state.parse.kind;
    if (k === 'markdown' && !state.sourceMode) {
      var b = t.closest('[data-md-block]');
      if (b) { e.preventDefault(); inlineEditMd(b); return; }
    }
    if (k === 'code') {
      var l = t.closest('[data-line]');
      if (l) { e.preventDefault(); inlineEditLine(l); return; }
    }
    if (k === 'sheet') {
      var c = t.closest('[data-r]');
      if (c) { e.preventDefault(); inlineEditCell(c); return; }
    }
    var el = t.closest('[data-block-id],[data-item-id],[data-notes-id]');
    if (el && isEditable()) {
      e.preventDefault();
      if (state.mode !== 'edit') enterEdit();
      el.focus();
      var range = document.createRange();
      range.selectNodeContents(el);
      var sel = window.getSelection();
      sel.removeAllRanges(); sel.addRange(range);
    }
  }
  function onDocInput(e) {
    var el = e.target;
    if (el.hasAttribute && el.hasAttribute('data-block-id')) {
      state.edits.set(el.getAttribute('data-block-id'), el.textContent); markDirty();
    } else if (el.hasAttribute && el.hasAttribute('data-ppt-op-idx')) {
      var opI = +el.getAttribute('data-ppt-op-idx');
      var opF = el.getAttribute('data-ppt-op-field') || 'text';
      var opObj = state.pptOps[opI];
      if (opObj) {
        opObj[opF] = el.textContent;
        if (opF === 'title') {
          var card = el.closest('.slide-card');
          var tEl = card && $('.slide-title', card);
          if (tEl) tEl.textContent = el.textContent;
          var si = card ? +card.getAttribute('data-slide-index') : -1;
          if (si >= 0 && state.parse && state.parse.slides && state.parse.slides[si]) {
            state.parse.slides[si].title = el.textContent;
          }
        }
        markDirty();
      }
    } else if (el.hasAttribute && el.hasAttribute('data-item-id')) {
      var itemId = el.getAttribute('data-item-id');
      if (itemId) state.edits.set(itemId, el.textContent);
      markDirty();
    } else if (el.hasAttribute && el.hasAttribute('data-notes-id')) {
      state.noteEdits.set(+el.getAttribute('data-slide-index'), el.textContent); markDirty();
    } else if (el.id === 'mdSource' || el.id === 'htmlSource' || el.id === 'codeSource') {
      state.content = applyTextEol(el.value); markDirty();
      if (state.findTerm && $('#findbar') && !$('#findbar').classList.contains('hidden')) {
        var pos = el.selectionStart || 0;
        runFind(state.findTerm, pos);
      }
    }
  }

  // ------------------------------------------------------------------
  // save
  // ------------------------------------------------------------------
  function buildPayload() {
    var kind = state.parse.kind;
    if (kind === 'docx' || kind === 'pptx') {
      var payload = { edits: Array.from(state.edits, function (kv) { return { id: kv[0], text: kv[1] }; }) };
      if (kind === 'pptx') {
        payload.noteEdits = Array.from(state.noteEdits, function (kv) { return { slideIndex: kv[0], text: kv[1] }; });
        var ops = state.pptOps.slice();
        if (state.pptOrderChanged && state.parse && Array.isArray(state.parse.slides)) {
          ops.push({
            type: 'reorder-slides',
            order: state.parse.slides.map(function (s) { return s._clientRef || s.index; })
          });
        }
        if (ops.length) payload.ops = ops;
      }
      return payload;
    }
    if (kind === 'sheet') {
      var sp = { edits: Array.from(state.sheetEdits.values()) };
      if (state.sheetOps && state.sheetOps.length) sp.ops = state.sheetOps.slice();
      return sp;
    }
    return { content: state.content };
  }
  async function doSave(force) {
    if (!state.meta || !state.dirty) return;
    var kind = state.parse.kind;
    var hadPptOps = kind === 'pptx' && (state.pptOps.length > 0 || state.pptOrderChanged);
    try {
      var r = await apiPost('/api/file/save', {
        path: state.path, baseMtimeMs: state.baseMtimeMs, force: !!force,
        kind: kind, payload: buildPayload()
      });
      state.baseMtimeMs = r.mtimeMs;
      state.dirty = false;
      state.edits.clear(); state.noteEdits.clear(); state.sheetEdits.clear();
      state.sheetOps = [];
      state.pptOps = []; state.pptOrderChanged = false;
      state.baseContent = state.content;
      if (hadPptOps) {
        try {
          var freshPpt = await apiGet('/api/file/parse?path=' + encodeURIComponent(state.path), 10000);
          if (freshPpt && Array.isArray(freshPpt.slides)) {
            state.parse = freshPpt;
            renderPptx();
            if (state.mode === 'edit') enterEdit();
            buildDrawer();
          }
        } catch (e) { /* keep current view */ }
      }
      if (kind === 'sheet') {
        try {
          var fresh = await apiGet('/api/file/parse?path=' + encodeURIComponent(state.path), 10000);
          if (fresh && Array.isArray(fresh.sheets)) {
            state.parse = fresh;
            state.sheets = fresh.sheets.map(function (s) {
              return { name: s.name, rows: s.rows.map(function (row) { return row.slice(); }) };
            });
            state.sheetLinks = fresh.sheets.map(function (s) { return s.links || {}; });
            state.sheetFormulas = fresh.sheets.map(function (s) { return Object.assign({}, s.formulas || {}); });
            state.baseSheetsJson = JSON.stringify(state.sheets);
            renderSheet();
            renderSheetBar();
          }
        } catch (eRefresh) { /* keep local view if refresh fails */ }
      }
      if (state.sheets) state.baseSheetsJson = JSON.stringify(state.sheets);
      syncTopBarFlags();
      beginSaveMorph(r.diff || []);
    } catch (e) {
      if (e.status === 409) {
        showNotice('文件已被外部修改', {
          label: '强制保存',
          onAction: function () { hideNotice(); doSave(true); }
        });
      } else if (e.status === 423) {
        showNotice(e.body && e.body.error ? e.body.error : '文件正被占用，请关闭后重试', {});
      } else {
        showNotice(e.message || '保存失败', {});
      }
    }
  }
  function beginSaveMorph(diff) {
    state.morphing = true;
    state.savedDiff = diff;
    var save = $('#tbSave');
    if (save) {
      save.classList.remove('hidden');
      save.classList.add('saved-morph');
      save.textContent = '✓ 已保存 · 发给AI复核?';
    }
    clearTimeout(state.morphTimer);
    state.morphTimer = setTimeout(function () {
      state.morphing = false; state.savedDiff = null;
      var s = $('#tbSave');
      if (s) s.classList.remove('saved-morph');
      syncTopBarFlags();
    }, 3500);
  }
  function onSaveClick() {
    var ae = document.activeElement;
    if (ae && ae.classList && ae.classList.contains('inline-editor')) {
      ae.blur();
    }
    if (state.morphing) return sendDiffComment();
    doSave(false);
  }
  function formatDiff(diff) {
    if (!diff || !diff.length) return '本次手动修改已完成。';
    var lines = diff.map(function (d) {
      return '• ' + (d.label || '改动') + '：' + (d.before || '（空）') + ' → ' + (d.after || '（空）');
    });
    return '本次手动修改（请复核）：\n' + lines.join('\n');
  }
  function sendDiffComment() {
    if (!state.meta) return;
    var text = formatDiff(state.savedDiff);
    addQuoteItem({
      fileName: state.meta.name,
      filePath: state.path,
      text: text,
      label: '改动复核'
    });
    var inp = $('#quoteInput');
    if (inp && !inp.value.trim()) {
      inp.value = '请复核以上手动改动';
      resizeQuoteInput();
    }
    toast('已加入底部引用栏，按 Enter 直接发给 AI 复核');
    clearTimeout(state.morphTimer);
    state.morphing = false; state.savedDiff = null;
    var s = $('#tbSave');
    if (s) s.classList.remove('saved-morph');
    syncTopBarFlags();
  }

  // ------------------------------------------------------------------
  // quoting & bottom multi-quote dock
  // ------------------------------------------------------------------
  function hideQuote() { $('#quotePill').classList.add('hidden'); }
  function resizeQuoteInput() {
    var inp = $('#quoteInput');
    if (!inp) return;
    inp.style.height = 'auto';
    inp.style.height = Math.min(92, Math.max(26, inp.scrollHeight)) + 'px';
  }
  function renderQuoteDock() {
    var dock = $('#quoteDock');
    var chips = $('#quoteChips');
    var clearBtn = $('#quoteClear');
    var stage = $('#stage');
    if (!dock || !chips) return;
    if (!state.quotes.length) {
      dock.classList.add('hidden');
      if (stage) stage.classList.remove('with-quote-dock');
      return;
    }
    var fileSet = new Set(state.quotes.map(function (q) { return q.filePath || q.fileName; }));
    var multiFile = fileSet.size > 1;
    chips.innerHTML = state.quotes.map(function (q) {
      var singleLine = String(q.text || '').replace(/\s+/g, ' ').trim();
      var shortText = singleLine.length > 40 ? singleLine.slice(0, 40) + '…' : singleLine;
      var tip = (q.fileName ? q.fileName + '\n' : '') + q.text;
      return '<span class="qd-chip" title="' + esc(tip) + '">' +
        '<span class="qd-chip-mark">“</span>' +
        (multiFile && q.fileName ? '<span class="qd-chip-file">' + esc(q.fileName) + '</span>' : '') +
        '<span class="qd-chip-text">' + esc(shortText) + '</span>' +
        '<button type="button" class="qd-chip-del" data-quote-del="' + q.id + '" title="移除">×</button>' +
      '</span>';
    }).join('');
    if (clearBtn) clearBtn.classList.toggle('hidden', state.quotes.length < 2);
    dock.classList.remove('hidden');
    if (stage) stage.classList.add('with-quote-dock');
    var sendBtn = $('#quoteSend');
    if (sendBtn) {
      sendBtn.disabled = !!state.quoteSending;
      sendBtn.textContent = state.quoteSending ? '…' : '↑';
    }
  }
  function addQuoteItem(item) {
    var cleanText = String(item && item.text ? item.text : '').trim();
    if (!cleanText) return false;
    var dup = state.quotes.some(function (q) {
      return q.filePath === (item.filePath || '') && q.text === cleanText;
    });
    if (dup) {
      renderQuoteDock();
      toast('该段文字已在引用栏中');
      return false;
    }
    if (state.quotes.length >= 12) {
      toast('引用栏最多暂存 12 条，请先发送或清理');
      return false;
    }
    state.quotes.push({
      id: state.quoteNextId++,
      fileName: item.fileName || '',
      filePath: item.filePath || '',
      text: cleanText,
      label: item.label || ''
    });
    renderQuoteDock();
    requestAnimationFrame(function () {
      var inp = $('#quoteInput');
      if (inp) { resizeQuoteInput(); inp.focus(); }
    });
    return true;
  }
  function removeQuoteItem(id) {
    state.quotes = state.quotes.filter(function (q) { return q.id !== id; });
    renderQuoteDock();
  }
  function clearQuoteItems() {
    state.quotes = [];
    var inp = $('#quoteInput');
    if (inp) { inp.value = ''; resizeQuoteInput(); }
    renderQuoteDock();
  }
  function composeQuoteMessage(forSend) {
    var quotes = state.quotes || [];
    var inp = $('#quoteInput');
    var prompt = inp ? inp.value.trim() : '';
    var fileSet = new Set(quotes.map(function (q) { return q.filePath || q.fileName; }));
    var parts = [];
    if (quotes.length === 1) {
      var q0 = quotes[0];
      var header0 = q0.fileName
        ? '关于文档 `' + q0.fileName + '`' + (q0.filePath ? '（`' + q0.filePath + '`）' : '') + ' 中的以下引用：'
        : '引用以下文档内容：';
      parts.push(header0);
      parts.push('> ' + q0.text.replace(/\r?\n/g, '\n> '));
    } else if (quotes.length > 1 && fileSet.size === 1) {
      var first = quotes[0];
      parts.push('关于文档 `' + first.fileName + '`' + (first.filePath ? '（`' + first.filePath + '`）' : '') + ' 中的以下 ' + quotes.length + ' 处引用：');
      quotes.forEach(function (q, idx) {
        parts.push('**引用 ' + (idx + 1) + '：**\n> ' + q.text.replace(/\r?\n/g, '\n> '));
      });
    } else {
      parts.push('关于以下 ' + quotes.length + ' 处文档引用：');
      quotes.forEach(function (q, idx) {
        var meta = q.fileName ? '（`' + q.fileName + '`' + (q.filePath ? ' · `' + q.filePath + '`' : '') + '）' : '';
        parts.push('**引用 ' + (idx + 1) + '**' + meta + '：\n> ' + q.text.replace(/\r?\n/g, '\n> '));
      });
    }
    if (prompt) {
      parts.push(prompt);
    } else if (forSend) {
      parts.push('请结合以上引用内容进行说明或处理。');
    }
    return parts.join('\n\n');
  }
  async function sendQuotesToChat() {
    if (!state.quotes.length || state.quoteSending) return;
    var composed = composeQuoteMessage(true);
    var convId = resolveConversationId();
    state.quoteSending = true;
    renderQuoteDock();
    try {
      var s = window.sidecar;
      if (s && s.agent && typeof s.agent.sendMessage === 'function' && convId) {
        await s.agent.sendMessage(composed, convId);
      } else {
        await apiPost('/_sidecar/send-message', {
          conversationId: convId,
          message: composed
        });
      }
      state.quotes = [];
      var inp = $('#quoteInput');
      if (inp) { inp.value = ''; resizeQuoteInput(); }
      toast('✓ 已发送到当前对话');
    } catch (err) {
      var msg = (err && err.message) ? String(err.message) : '未知错误';
      if (msg.charAt(0) === '{') {
        try {
          var parsed = JSON.parse(msg);
          if (parsed && parsed.error) msg = String(parsed.error);
        } catch (e2) { /* ignore */ }
      }
      if (msg.length > 60) msg = msg.slice(0, 60) + '…';
      toast('发送失败：' + msg);
    } finally {
      state.quoteSending = false;
      renderQuoteDock();
    }
  }
  function onSelectionChange() {
    if (Date.now() < state.quoteLockUntil) return;
    if (!state.meta) { hideQuote(); return; }
    var ae = document.activeElement;
    if (ae && ae.id === 'quotePill') return;
    var sel = window.getSelection();
    if (!sel || sel.isCollapsed) { hideQuote(); return; }
    var text = (sel.toString() || '').trim();
    if (!text) { hideQuote(); return; }
    var range = sel.getRangeAt(0);
    var node = range.commonAncestorContainer;
    var el = node.nodeType === 1 ? node : node.parentElement;
    if (!el || !$('#doc').contains(el)) { hideQuote(); return; }
    if (ae && ae.id !== 'quoteInput' && (ae.tagName === 'TEXTAREA' || ae.tagName === 'INPUT' || ae.isContentEditable)) { hideQuote(); return; }
    if (text.length > 4000) { hideQuote(); return; }
    var rect = range.getBoundingClientRect();
    if (!rect || (!rect.width && !rect.height)) { hideQuote(); return; }
    var pill = $('#quotePill');
    var stageRect = $('#stage').getBoundingClientRect();
    var left = Math.max(36, Math.min(stageRect.width - 36, (rect.left - stageRect.left) + rect.width / 2));
    var top = Math.max(36, (rect.top - stageRect.top) - 6);
    pill.style.left = left + 'px';
    pill.style.top = top + 'px';
    pill.classList.remove('hidden');
    state.quoteText = text;
  }
  function quoteSelection() {
    var snippet = state.quoteText;
    if (!snippet) {
      try {
        var sel = window.getSelection();
        if (sel && !sel.isCollapsed) snippet = (sel.toString() || '').trim();
      } catch (e) { /* ignore */ }
    }
    if (!state.meta || !snippet) return;
    var added = addQuoteItem({
      fileName: state.meta.name,
      filePath: state.path,
      text: snippet
    });
    if (added) {
      toast('已加入底部引用栏（共 ' + state.quotes.length + ' 条）');
    }
    state.quoteText = '';
    hideQuote();
    try { window.getSelection().removeAllRanges(); } catch (e) { /* ignore */ }
  }
  function triggerQuote(e) {
    if (e && e.type === 'mousedown' && e.button !== 0) return;
    if (e) {
      e.preventDefault();
      e.stopPropagation();
    }
    var now = Date.now();
    if (now < state.quoteLockUntil) return;
    state.quoteLockUntil = now + 300;
    quoteSelection();
  }

  // ------------------------------------------------------------------
  // left edge drawer
  // ------------------------------------------------------------------
  function reflowForStageResize() {
    if (!state.parse) return;
    if (state.parse.kind === 'docx' && state.variant !== 'office-pdf') {
      fitDocxPages($('.docx-body'), true);
    } else if (state.parse.kind === 'image' && !state.sourceMode) {
      applyImageTransform();
    }
  }
  function scheduleDrawerReflow() {
    requestAnimationFrame(reflowForStageResize);
    clearTimeout(state._drawerReflowTimer);
    state._drawerReflowTimer = setTimeout(reflowForStageResize, 240);
  }
  function buildDrawer() {
    var d = $('#drawer'), h = $('#drawerHandle'), st = $('#stage');
    if (!state.outline.length) {
      d.classList.add('hidden'); d.classList.remove('open');
      h.classList.add('hidden'); h.classList.remove('show');
      if (st) st.classList.remove('drawer-open');
      state.drawerOpen = false;
      return;
    }
    var title = '大纲 / 缩略图';
    if (state.parse) {
      if (isPdfViewActive()) title = 'PDF 大纲';
      else if (state.parse.kind === 'pptx') title = '幻灯片缩略图';
      else title = '文档大纲';
    }
    var html = '<div class="drawer-head"><span>' + esc(title) + '</span>' +
      '<button type="button" class="drawer-close" id="drawerClose" title="收起大纲 (Ctrl+O)" aria-label="收起大纲">×</button></div>' +
      '<div class="drawer-list">';
    state.outline.forEach(function (it, i) {
      if (it.kind === 'ppt') {
        html += '<button class="drawer-item thumb" data-outline-i="' + i + '">' +
          '<span class="thumb-no">' + (it.index + 1) + '</span><span class="thumb-title">' + esc(it.title) + '</span></button>';
      } else if (it.kind === 'pdf') {
        html += '<button class="drawer-item lvl-' + (it.level || 1) + '" data-outline-i="' + i + '">' + esc(it.title) + '</button>';
      } else {
        html += '<button class="drawer-item lvl-' + (it.level || 1) + '" data-outline-i="' + i + '">' + esc(it.text || '') + '</button>';
      }
    });
    html += '</div>';
    d.innerHTML = html;
    d.classList.remove('hidden');
    h.classList.remove('hidden');
    d.classList.toggle('open', !!state.drawerOpen);
    h.classList.toggle('show', !!state.drawerOpen);
    if (st) st.classList.toggle('drawer-open', !!state.drawerOpen);
    if (state.drawerOpen) scheduleDrawerReflow();
  }
  function toggleDrawer() {
    var d = $('#drawer'), h = $('#drawerHandle'), st = $('#stage');
    if (!state.outline.length) return;
    state.drawerOpen = !state.drawerOpen;
    d.classList.toggle('open', state.drawerOpen);
    h.classList.toggle('show', state.drawerOpen);
    if (st) st.classList.toggle('drawer-open', state.drawerOpen);
    scheduleDrawerReflow();
  }
  function closeDrawer() {
    var wasOpen = state.drawerOpen;
    state.drawerOpen = false;
    $('#drawer').classList.remove('open');
    $('#drawerHandle').classList.remove('show');
    var st = $('#stage');
    if (st) st.classList.remove('drawer-open');
    if (wasOpen) scheduleDrawerReflow();
  }
  function drawerJump(i) {
    var it = state.outline[i];
    if (!it) return;
    $$('#drawer .drawer-item.active').forEach(function (el) { el.classList.remove('active'); });
    var activeBtn = $('#drawer [data-outline-i="' + i + '"]');
    if (activeBtn) activeBtn.classList.add('active');
    var st = $('#stage');
    if (st && st.clientWidth < 460) closeDrawer();
    pushNavHistory();
    if (it.kind === 'ppt') {
      jumpToSlide(it.index);
    } else if (it.kind === 'pdf') {
      resolvePdfDest(it.dest).then(function (info) {
        jumpToPdfPage(info.pageNum, { topPdfY: info.topPdfY });
      });
    } else if (state.parse && state.parse.kind === 'markdown') {
      if (state.sourceMode && $('#mdSource')) {
        var ta = $('#mdSource');
        var lines = ta.value.split('\n');
        var targetLine = Math.max(0, Math.min(lines.length - 1, (it.line || 1) - 1));
        var off = 0;
        for (var li = 0; li < targetLine; li++) off += lines[li].length + 1;
        ta.setSelectionRange(off, off + (lines[targetLine] ? lines[targetLine].length : 0));
        scrollTextareaToOffset(ta, off);
        ta.focus();
      } else if (it.el && $('#doc').contains(it.el)) {
        scrollAndFlash(it.el, 'center');
      } else if (it.id && document.getElementById(it.id)) {
        scrollAndFlash(document.getElementById(it.id), 'center');
      } else {
        var hs = $$('#mdPaper h1,#mdPaper h2,#mdPaper h3,#mdPaper h4,#mdPaper h5,#mdPaper h6');
        var hitH = hs.filter(function (h) { return norm(h.textContent) === norm(it.text); })[0];
        if (hitH) scrollAndFlash(hitH, 'center');
      }
    } else {
      var el = $('[data-block-id="' + (it.id + '') + '"]');
      if (el) scrollAndFlash(el);
    }
  }
  async function resolvePdfDest(dest) {
    try {
      if (!state.pdfDoc) return { pageNum: 1, topPdfY: null };
      var d = dest;
      if (typeof d === 'string') d = await state.pdfDoc.getDestination(d);
      if (Array.isArray(d) && d[0] != null) {
        var pageNum = 1;
        if (typeof d[0] === 'number') {
          pageNum = Math.max(1, d[0] + 1);
        } else {
          var idx = await state.pdfDoc.getPageIndex(d[0]);
          pageNum = Math.max(1, idx + 1);
        }
        var fitName = d[1] && typeof d[1] === 'object' ? d[1].name : (typeof d[1] === 'string' ? d[1] : '');
        var topPdfY = null;
        if (fitName === 'XYZ' && typeof d[3] === 'number' && isFinite(d[3])) {
          topPdfY = d[3];
        } else if ((fitName === 'FitH' || fitName === 'FitBH') && typeof d[2] === 'number' && isFinite(d[2])) {
          topPdfY = d[2];
        } else if (fitName === 'FitR' && typeof d[5] === 'number' && isFinite(d[5])) {
          topPdfY = d[5];
        }
        return { pageNum: pageNum, topPdfY: topPdfY };
      }
    } catch (e) { /* ignore */ }
    return { pageNum: 1, topPdfY: null };
  }
  async function resolvePdfPage(dest) {
    var info = await resolvePdfDest(dest);
    return info.pageNum;
  }

  // ------------------------------------------------------------------
  // unified jump, hover tooltip & navigation history (Ctrl/Cmd + Click)
  // ------------------------------------------------------------------
  var IS_MAC = /Mac|iPhone|iPad|iPod/i.test(navigator.platform || navigator.userAgent || '');
  var JUMP_KEY_LABEL = IS_MAC ? '⌘+点击' : 'Ctrl+点击';

  function isExternalUrl(s) {
    return /^(https?:|mailto:)/i.test(String(s || '').trim());
  }
  function isSheetRef(s) {
    var t = String(s || '').trim();
    if (!t) return false;
    if (t.charAt(0) === '#') {
      if (/^#(?:'[^']+'|[^!#]+)!?[A-Za-z]+\d+/.test(t) || /^#[A-Za-z]+\d+$/.test(t)) return true;
      var bare = t.slice(1).replace(/^'|'$/g, '').trim();
      if (bare && state.sheets && state.sheets.some(function (sh) { return sh.name.toLowerCase() === bare.toLowerCase(); })) {
        return true;
      }
      return false;
    }
    return /^(?:'[^']+'|[^!\\/:*?"<>|]+)![A-Za-z]+\d+/.test(t);
  }
  function slugifyHeading(text) {
    return String(text || '')
      .trim()
      .toLowerCase()
      .replace(/\s+/g, '-')
      .replace(/[^\w\u4e00-\u9fa5-]/g, '')
      .replace(/-+/g, '-')
      .replace(/^-|-$/g, '') || 'section';
  }
  function resolveNonEmptyBlock(el) {
    if (!el) return null;
    if ((el.textContent || '').trim()) return el;
    if (el.closest) {
      var blk = el.closest('h1,h2,h3,h4,h5,h6,p,li,td,th');
      if (blk && (blk.textContent || '').trim()) return blk;
    }
    var sib = el.nextElementSibling;
    while (sib && !(sib.textContent || '').trim()) sib = sib.nextElementSibling;
    return sib || el;
  }
  function flashTarget(el) {
    if (!el || !el.classList) return;
    el.classList.remove('qd-jump-flash');
    void el.offsetWidth;
    el.classList.add('qd-jump-flash');
    setTimeout(function () { try { el.classList.remove('qd-jump-flash'); } catch (e) { /* ignore */ } }, 1600);
  }
  function scrollAndFlash(el, block) {
    if (!el) return;
    var target = resolveNonEmptyBlock(el) || el;
    try { target.scrollIntoView({ behavior: 'smooth', block: block || 'center' }); } catch (e) { target.scrollIntoView(); }
    flashTarget(target);
  }

  function getCurrentPdfPosition() {
    var sc = $('#scroll');
    if (!sc || !state.pdfPages.length) return { pdfPage: 1, pdfOffsetY: 0 };
    var top = sc.getBoundingClientRect().top;
    var bestEntry = state.pdfPages[0];
    state.pdfPages.forEach(function (p) {
      if (p.el.getBoundingClientRect().top - top <= 80) bestEntry = p;
    });
    var offsetY = Math.max(0, Math.round(top - bestEntry.el.getBoundingClientRect().top));
    return { pdfPage: bestEntry.pageNum, pdfOffsetY: offsetY };
  }
  function updatePdfPageIndicator() {
    if (!state.pdfPages.length) return;
    var pos = getCurrentPdfPosition();
    var pg = $('#tbPage');
    if (pg) pg.textContent = pos.pdfPage + '/' + state.pdfPages.length;
  }
  function updateSlidePageIndicator() {
    if (!state.parse || state.parse.kind !== 'pptx' || isPdfViewActive()) return;
    var total = (state.parse.slides || []).length;
    if (!total) return;
    var pg = $('#tbPage');
    if (pg) pg.textContent = getCurrentSlidePage() + '/' + total;
  }
  function currentNavSnapshot() {
    if (!state.path) return null;
    var sc = $('#scroll');
    var isHtmlPrev = !!(state.parse && state.parse.kind === 'html' && !state.sourceMode);
    var snap = {
      path: state.path,
      scrollTop: sc ? sc.scrollTop : 0,
      htmlScrollTop: isHtmlPrev ? (state.htmlScrollTop || 0) : null,
      sheetIndex: state.currentSheet || 0,
      sheetRowLimit: state.sheetRowLimit || 500,
      sheetColLimit: state.sheetColLimit || 80,
      variant: state.variant || 'fast',
      sourceMode: !!state.sourceMode,
      zoom: state.zoom || 1,
      label: (state.meta && state.meta.name) || ''
    };
    if (state.pdfDoc && state.pdfPages.length) {
      var pos = getCurrentPdfPosition();
      snap.pdfPage = pos.pdfPage;
      snap.pdfOffsetY = pos.pdfOffsetY;
    }
    return snap;
  }
  function syncNavButtons() {
    var hasAny = state.navBack.length > 0 || state.navForward.length > 0;
    var nav = $('#tbNav');
    if (hasAny && !nav) {
      renderTopBar();
      return;
    }
    if (!hasAny && nav) {
      renderTopBar();
      return;
    }
    if (nav) {
      var b = $('#tbBack'), f = $('#tbFwd');
      if (b) b.disabled = !state.navBack.length;
      if (f) f.disabled = !state.navForward.length;
    }
  }
  function pushNavHistory() {
    var snap = currentNavSnapshot();
    if (!snap) return;
    var top = state.navBack[state.navBack.length - 1];
    if (top && top.path === snap.path && top.sheetIndex === snap.sheetIndex &&
        (snap.pdfPage != null
          ? (top.pdfPage === snap.pdfPage && Math.abs((top.pdfOffsetY || 0) - (snap.pdfOffsetY || 0)) < 12)
          : (snap.htmlScrollTop != null
            ? Math.abs((top.htmlScrollTop || 0) - snap.htmlScrollTop) < 12
            : Math.abs(top.scrollTop - snap.scrollTop) < 12))) {
      return;
    }
    state.navBack.push(snap);
    if (state.navBack.length > 40) state.navBack.shift();
    state.navForward = [];
    syncNavButtons();
  }
  function restoreNavSnapshot(snap) {
    if (!snap || !snap.path) return;
    if (snap.path === state.path && state.meta) {
      if (typeof snap.zoom === 'number' && Math.abs(snap.zoom - state.zoom) > 0.001) {
        state.zoom = snap.zoom;
        applyZoom();
      }
      if (state.pdfDoc && snap.pdfPage) {
        jumpToPdfPage(snap.pdfPage, { offsetY: snap.pdfOffsetY || 0, instant: true, flash: false });
        return;
      }
      if (state.parse && state.parse.kind === 'html' && !state.sourceMode && snap.htmlScrollTop != null) {
        postToHtmlFrame({ type: 'qd:restore-scroll', scrollTop: snap.htmlScrollTop });
        return;
      }
      if (state.parse && state.parse.kind === 'sheet') {
        var needSheetRender = false;
        if (snap.sheetRowLimit && snap.sheetRowLimit > state.sheetRowLimit) {
          state.sheetRowLimit = snap.sheetRowLimit;
          needSheetRender = true;
        }
        if (snap.sheetColLimit && snap.sheetColLimit > state.sheetColLimit) {
          state.sheetColLimit = snap.sheetColLimit;
          needSheetRender = true;
        }
        if (snap.sheetIndex !== state.currentSheet) {
          state.currentSheet = snap.sheetIndex;
          needSheetRender = true;
        }
        if (needSheetRender) {
          renderSheet(); renderSheetBar();
        }
      }
      var sc = $('#scroll');
      if (sc) sc.scrollTo({ top: snap.scrollTop, behavior: 'smooth' });
    } else {
      openFile(snap.path, {
        scrollTop: snap.scrollTop,
        htmlScrollTop: snap.htmlScrollTop,
        pdfPage: snap.pdfPage || null,
        pdfOffsetY: snap.pdfOffsetY || 0,
        sheetIndex: snap.sheetIndex,
        sheetRowLimit: snap.sheetRowLimit,
        sheetColLimit: snap.sheetColLimit,
        variant: snap.variant,
        sourceMode: snap.sourceMode,
        zoom: snap.zoom
      });
    }
  }
  function navGoBack() {
    if (!state.navBack.length) return;
    var cur = currentNavSnapshot();
    var target = state.navBack.pop();
    if (cur) {
      state.navForward.push(cur);
      if (state.navForward.length > 40) state.navForward.shift();
    }
    syncNavButtons();
    restoreNavSnapshot(target);
  }
  function navGoForward() {
    if (!state.navForward.length) return;
    var cur = currentNavSnapshot();
    var target = state.navForward.pop();
    if (cur) {
      state.navBack.push(cur);
      if (state.navBack.length > 40) state.navBack.shift();
    }
    syncNavButtons();
    restoreNavSnapshot(target);
  }

  function hideLinkTip() {
    state.tipTarget = null;
    var tip = $('#linkTip');
    if (tip) tip.classList.add('hidden');
  }
  function resolveJumpMeta(el) {
    if (!el) return null;
    var kind = el.getAttribute('data-qd-jump');
    var source = el.getAttribute('data-qd-source') || 'native';
    var target = el.getAttribute('data-qd-target') || '';
    var label = el.getAttribute('data-qd-label') || '';
    var preview = el.getAttribute('data-qd-preview') || '';
    if (!kind && el.tagName === 'A' && el.hasAttribute('href')) {
      var href = (el.getAttribute('href') || '').trim();
      if (!href) return null;
      source = 'native';
      if (href.charAt(0) === '#') {
        kind = 'anchor'; target = href.slice(1);
        label = '跳至文档内位置 #' + target;
      } else if (isExternalUrl(href)) {
        kind = 'url'; target = href; label = href;
      } else {
        kind = 'local'; target = href; label = '打开本地文件 ' + href;
      }
    }
    if (!kind) return null;
    if (!label) label = target || '跳转';
    return { kind: kind, source: source, target: target, label: label, preview: preview };
  }
  function showLinkTip(el, clientX, clientY) {
    var tip = $('#linkTip');
    if (!tip) return;
    var meta = resolveJumpMeta(el);
    if (!meta) { hideLinkTip(); return; }
    var badgeCls = meta.source === 'smart' ? 'smart' : 'native';
    var badgeText = meta.source === 'smart' ? '智能匹配' : '原链接';
    var html = '<div class="link-tip-head">' +
      '<span class="link-tip-key">' + esc(JUMP_KEY_LABEL) + '</span>' +
      '<span class="link-tip-badge ' + badgeCls + '">' + badgeText + '</span>' +
      '</div>' +
      '<div class="link-tip-target">' + esc(meta.label) + '</div>' +
      (meta.preview ? '<div class="link-tip-preview">' + esc(meta.preview) + '</div>' : '');
    tip.innerHTML = html;
    tip.classList.remove('hidden');
    positionLinkTip(clientX, clientY);
  }
  function positionLinkTip(clientX, clientY) {
    var tip = $('#linkTip');
    if (!tip || tip.classList.contains('hidden')) return;
    var w = tip.offsetWidth || 240;
    var h = tip.offsetHeight || 56;
    var vw = window.innerWidth || 800;
    var vh = window.innerHeight || 600;
    var x = clientX + 12;
    var y = clientY + 18;
    if (x + w > vw - 10) x = Math.max(10, vw - w - 10);
    if (y + h > vh - 10) y = Math.max(10, clientY - h - 12);
    tip.style.left = x + 'px';
    tip.style.top = y + 'px';
  }

  function jumpToSlide(idx) {
    var card = $('.slide-card[data-slide-index="' + idx + '"]');
    if (!card) { toast('未找到目标幻灯片'); return false; }
    scrollAndFlash(card, 'start');
    setTimeout(updateSlidePageIndicator, 120);
    return true;
  }
  function resolvePdfOffsetPx(entry, opts) {
    opts = opts || {};
    if (typeof opts.offsetY === 'number' && isFinite(opts.offsetY)) {
      return Math.max(0, opts.offsetY);
    }
    if (typeof opts.topPdfY === 'number' && isFinite(opts.topPdfY) && entry && entry.viewport && entry.el) {
      try {
        var pt = entry.viewport.convertToViewportPoint(0, opts.topPdfY);
        var rawY = Array.isArray(pt) ? pt[1] : 0;
        if (isFinite(rawY)) {
          var clamped = Math.max(0, Math.min(Math.max(0, entry.viewport.height - 20), rawY - 36));
          var rectH = entry.el.getBoundingClientRect().height || entry.viewport.height;
          var ratio = entry.viewport.height ? (rectH / entry.viewport.height) : 1;
          return clamped * ratio;
        }
      } catch (e) { /* fallback to page top */ }
    }
    return 0;
  }
  function computePdfTargetScrollTop(entry, offsetPx) {
    var sc = $('#scroll');
    if (!sc || !entry || !entry.el) return 0;
    var scRect = sc.getBoundingClientRect();
    var elRect = entry.el.getBoundingClientRect();
    var pad = offsetPx > 0 ? 0 : 12;
    var baseTop = sc.scrollTop + (elRect.top - scRect.top) - pad;
    var extra = (typeof offsetPx === 'number' && isFinite(offsetPx)) ? Math.max(0, offsetPx) : 0;
    var maxScroll = Math.max(0, sc.scrollHeight - sc.clientHeight);
    return Math.max(0, Math.min(maxScroll, baseTop + extra));
  }
  async function jumpToPdfPage(pageNum, opts) {
    opts = opts || {};
    if (!state.pdfDoc || !state.pdfPages.length) return;
    var seq = ++state.pdfJumpSeq;
    var num = Math.max(1, Math.min(state.pdfPages.length, Number(pageNum) || 1));
    var entry = state.pdfPages[num - 1];
    var sc = $('#scroll');
    if (!entry || !sc) return;

    // 1. Direct instant positioning avoids smooth-scroll sweeping through unrendered intermediate pages
    var curPos = getCurrentPdfPosition();
    var useSmooth = !opts.instant && opts.smooth !== false && Math.abs(num - curPos.pdfPage) <= 1 && entry.rendered;
    var initialOffset = resolvePdfOffsetPx(entry, opts);
    var initialTarget = computePdfTargetScrollTop(entry, initialOffset);
    if (useSmooth) {
      sc.scrollTo({ top: initialTarget, behavior: 'smooth' });
    } else {
      sc.scrollTop = initialTarget;
    }
    updatePdfPageIndicator();

    // 2. Ensure target page is fully rendered (and viewport exact) before final alignment
    await renderPdfPage(entry);
    if (seq !== state.pdfJumpSeq) return;

    // 3. Re-align scrollTop against post-render DOM coordinates (with exact XYZ/FitH Y offset)
    var finalOffset = resolvePdfOffsetPx(entry, opts);
    var finalTarget = computePdfTargetScrollTop(entry, finalOffset);
    if (!useSmooth || Math.abs(sc.scrollTop - finalTarget) > 4) {
      sc.scrollTop = finalTarget;
    }
    updatePdfPageIndicator();

    // 4. One-frame settle guard in case an adjacent page resized on the same paint tick
    await new Promise(function (resolve) { requestAnimationFrame(resolve); });
    if (seq !== state.pdfJumpSeq) return;
    var settledTarget = computePdfTargetScrollTop(entry, resolvePdfOffsetPx(entry, opts));
    if (Math.abs(sc.scrollTop - settledTarget) > 2) {
      sc.scrollTop = settledTarget;
    }
    updatePdfPageIndicator();
    if (opts.flash !== false) flashTarget(entry.el);
  }
  function normalizeHeadingKey(s) {
    return String(s || '').toLowerCase().replace(/[\s.,;:!?'"()\[\]【】（）《》「」『』\-–—_·…、。，；：！？]+/g, '');
  }
  function pdfTitleSimilarity(a, b) {
    var ka = normalizeHeadingKey(a);
    var kb = normalizeHeadingKey(b);
    if (!ka || !kb) return 0;
    if (ka === kb) return 1;
    if (ka.length >= 3 && kb.indexOf(ka) >= 0) {
      return 0.85 + 0.15 * (ka.length / kb.length);
    }
    if (kb.length >= 3 && ka.indexOf(kb) >= 0) {
      return 0.85 + 0.15 * (kb.length / ka.length);
    }
    var minLen = Math.min(ka.length, kb.length);
    var maxLen = Math.max(ka.length, kb.length);
    var prefix = 0;
    while (prefix < minLen && ka.charAt(prefix) === kb.charAt(prefix)) prefix++;
    var prefixScore = maxLen ? (prefix / maxLen) : 0;
    var dice = 0;
    if (minLen >= 2) {
      var bg = new Map();
      for (var i = 0; i < ka.length - 1; i++) {
        var g = ka.slice(i, i + 2);
        bg.set(g, (bg.get(g) || 0) + 1);
      }
      var overlap = 0;
      for (var j = 0; j < kb.length - 1; j++) {
        var g2 = kb.slice(j, j + 2);
        var c = bg.get(g2) || 0;
        if (c > 0) { overlap++; bg.set(g2, c - 1); }
      }
      dice = (2 * overlap) / ((ka.length - 1) + (kb.length - 1));
    }
    return Math.max(prefixScore, dice);
  }
  function extractPdfPrintedPageNum(tc) {
    if (!tc) return null;
    var lines = groupPdfTextLines(tc.items || []);
    if (!lines.length) return null;
    var candidates = [];
    // Prefer bottom footer lines, then top header line
    for (var i = lines.length - 1; i >= Math.max(0, lines.length - 2); i--) candidates.push(lines[i].text);
    if (lines.length > 2) candidates.push(lines[0].text);
    for (var k = 0; k < candidates.length; k++) {
      var t = String(candidates[k] || '').trim();
      if (!t || t.length > 24) continue;
      var m = t.match(/^(?:[-—–·]\s*)?(\d{1,4})(?:\s*[-—–·])?$/)
        || t.match(/^第\s*(\d{1,4})\s*页$/)
        || t.match(/^(?:Page|P\.?)\s*(\d{1,4})(?:\s*\/\s*\d+)?$/i);
      if (m) return Number(m[1]);
    }
    return null;
  }
  function pdfPageMatchesHeading(tc, probe) {
    if (!tc || !probe) return false;
    var lines = groupPdfTextLines(tc.items || []);
    var nonTocParts = [];
    for (var i = 0; i < lines.length; i++) {
      var t = (lines[i].text || '').trim();
      if (!t) continue;
      // Skip TOC dot-leader lines so multi-page TOCs never false-match themselves
      if (/(?:[\.·…\-_\u2026]{2,}|\s{3,})\s*\d{1,4}\s*$/.test(t)) continue;
      if (norm(t).indexOf(probe) >= 0) return true;
      nonTocParts.push(t);
    }
    return norm(nonTocParts.join('')).indexOf(probe) >= 0;
  }
  function scorePdfPageForToc(tc, titleText, printedPage, pageNum, inferredOffset) {
    if (!tc) return -999;
    var lines = groupPdfTextLines(tc.items || []);
    var nonToc = [];
    for (var i = 0; i < lines.length; i++) {
      var t = (lines[i].text || '').trim();
      if (!t) continue;
      if (/(?:[\.·…\-_\u2026]{2,}|\s{3,})\s*\d{1,4}\s*$/.test(t)) continue;
      nonToc.push(t);
    }
    var wantKey = normalizeHeadingKey(titleText);
    var wantProbe = wantKey.slice(0, Math.min(wantKey.length, 16));
    var headingScore = 0;
    if (wantKey.length >= 2) {
      for (var li = 0; li < nonToc.length; li++) {
        var lineKey = normalizeHeadingKey(nonToc[li]);
        if (!lineKey) continue;
        var isHeadingPos = li < 5 || (li / Math.max(1, nonToc.length) < 0.35);
        var isConcise = lineKey.length <= Math.max(wantKey.length * 1.8, 36);
        var isHeadingLine = isHeadingPos && isConcise;
        var exactHit = (lineKey === wantKey)
          || (wantProbe.length >= 3 && lineKey.indexOf(wantProbe) >= 0)
          || (lineKey.length >= 4 && wantKey.indexOf(lineKey) >= 0);
        if (exactHit) {
          headingScore = Math.max(headingScore, isHeadingLine ? 100 : 20);
          continue;
        }
        if (isHeadingLine) {
          var sim = pdfTitleSimilarity(wantKey, lineKey);
          if (sim >= 0.65) {
            headingScore = Math.max(headingScore, Math.round(75 * sim));
          } else if (sim >= 0.40) {
            headingScore = Math.max(headingScore, Math.round(35 * sim));
          }
        }
      }
      // Wrapped multi-line heading near top of page (join first 3 short lines)
      if (headingScore < 60 && nonToc.length >= 2) {
        var topJoined = normalizeHeadingKey(nonToc.slice(0, 3).join(''));
        if (wantProbe.length >= 3 && topJoined.indexOf(wantProbe) >= 0) {
          headingScore = Math.max(headingScore, 80);
        }
      }
    }

    var footerNum = extractPdfPrintedPageNum(tc);
    var footerScore = 0;
    if (footerNum != null && printedPage > 0) {
      footerScore = footerNum === printedPage ? 45 : -25;
    }

    var offsetScore = 0;
    if (inferredOffset != null && pageNum === printedPage + inferredOffset) {
      offsetScore = 35;
    }
    return headingScore + footerScore + offsetScore;
  }
  function computeModeOffset(offsets) {
    if (!offsets || !offsets.length) return null;
    var counts = new Map();
    var bestVal = null, bestCount = 0;
    offsets.forEach(function (v) {
      if (typeof v !== 'number' || !isFinite(v)) return;
      var c = (counts.get(v) || 0) + 1;
      counts.set(v, c);
      if (c > bestCount) { bestCount = c; bestVal = v; }
    });
    return bestVal;
  }
  async function jumpToSmartPdfToc(printedPage, titleText, sourcePageNum) {
    if (!state.pdfDoc) return;
    var cleanTitle = norm(titleText);
    var srcPage = Number(sourcePageNum) || 0;
    var totalPages = state.pdfDoc.numPages;
    var printed = Number(printedPage) || 1;
    var targetPage = Math.max(1, Math.min(totalPages, printed));

    // 1. Prefer PDF outline match if available (exact or high similarity, skip TOC page itself)
    if (cleanTitle && state.outline && state.outline.length) {
      var bestOl = null, bestOlSim = 0;
      for (var i = 0; i < state.outline.length; i++) {
        var sim = pdfTitleSimilarity(cleanTitle, state.outline[i].title || '');
        if (sim >= 0.72 && sim > bestOlSim) {
          bestOlSim = sim;
          bestOl = state.outline[i];
        }
      }
      if (bestOl) {
        var destInfo = await resolvePdfDest(bestOl.dest);
        if (!srcPage || destInfo.pageNum !== srcPage) {
          await jumpToPdfPage(destInfo.pageNum, { topPdfY: destInfo.topPdfY });
          return;
        }
      }
    }

    // 2. Score candidate pages combining: heading match (exact + fuzzy), footer printed page, & sibling TOC offset
    var inferredOffset = (srcPage && state.pdfTocOffsets && state.pdfTocOffsets.has(srcPage))
      ? state.pdfTocOffsets.get(srcPage) : null;
    var predictedPage = inferredOffset != null
      ? Math.max(1, Math.min(totalPages, printed + inferredOffset))
      : null;

    var candSet = new Set();
    var candidates = [];
    function addCand(pn) {
      if (pn < 1 || pn > totalPages || pn === srcPage || candSet.has(pn)) return;
      candSet.add(pn);
      candidates.push(pn);
    }
    if (predictedPage != null) {
      addCand(predictedPage);
      addCand(predictedPage + 1);
      addCand(predictedPage - 1);
    }
    var scanStart = (srcPage > 0 && targetPage <= srcPage) ? Math.min(totalPages, srcPage + 1) : targetPage;
    var maxScan = Math.min(totalPages, Math.max(targetPage, scanStart) + 15);
    for (var pn = scanStart; pn <= maxScan; pn++) addCand(pn);
    if (targetPage < scanStart) {
      for (var pn2 = targetPage; pn2 < scanStart; pn2++) addCand(pn2);
    }

    var bestPage = null;
    var bestScore = -Infinity;
    for (var ci = 0; ci < candidates.length; ci++) {
      var candPn = candidates[ci];
      try {
        var pg = await state.pdfDoc.getPage(candPn);
        var tc = await pg.getTextContent();
        var sc = scorePdfPageForToc(tc, titleText, printed, candPn, inferredOffset);
        if (sc > bestScore) {
          bestScore = sc;
          bestPage = candPn;
        }
        // Fast exit on unambiguous exact heading + footer match
        if (sc >= 140) break;
      } catch (e) { /* continue */ }
    }

    if (bestPage != null && bestScore > 0) {
      await jumpToPdfPage(bestPage);
      return;
    }
    await jumpToPdfPage(predictedPage != null ? predictedPage : targetPage);
  }
  function collectPdfRefsFromLines(lines, pn, map) {
    var added = 0;
    for (var li = 0; li < lines.length; li++) {
      var txt = (lines[li].text || '').trim();
      var m = txt.match(/^[\[\【](\d{1,3})[\]\】]\s*(.+)/);
      if (m && m[2].trim().length >= 6 && !map.has(m[1])) {
        var next = (lines[li + 1] && !/^[\[\【]\d+[\]\】]/.test((lines[li + 1].text || '').trim()))
          ? (' ' + (lines[li + 1].text || '').trim()) : '';
        map.set(m[1], { pageNum: pn, text: (txt + next).slice(0, 180) });
        added++;
      }
    }
    return added;
  }
  async function ensurePdfRefsIndex() {
    if (state.pdfRefs) return state.pdfRefs;
    if (state.pdfRefsPromise) return state.pdfRefsPromise;
    state.pdfRefsPromise = (async function () {
      var map = new Map();
      if (!state.pdfDoc) return map;
      var total = state.pdfDoc.numPages;
      // Fast path: scan last 12 pages first (most papers put References at the end)
      var tailStart = Math.max(1, total - Math.min(12, total) + 1);
      for (var pn = tailStart; pn <= total; pn++) {
        try {
          var pg = await state.pdfDoc.getPage(pn);
          var tc = await pg.getTextContent();
          collectPdfRefsFromLines(groupPdfTextLines(tc.items || []), pn, map);
        } catch (e) { /* ignore */ }
      }
      // Extended path: if references sit before long appendices (>12 pages from end), scan earlier pages
      if (map.size === 0 && tailStart > 1) {
        var minScan = Math.max(1, Math.floor(total * 0.2));
        var refHeaderPage = 0;
        for (var p2 = tailStart - 1; p2 >= minScan; p2--) {
          try {
            var pg2 = await state.pdfDoc.getPage(p2);
            var tc2 = await pg2.getTextContent();
            var lines2 = groupPdfTextLines(tc2.items || []);
            var hasRefHeading = lines2.some(function (ln) {
              return /^(参考文献|引用文献|References|Bibliography)\s*[:：]?\s*$/i.test((ln.text || '').trim());
            });
            var added = collectPdfRefsFromLines(lines2, p2, map);
            if (hasRefHeading) {
              refHeaderPage = p2;
              break;
            }
            if (added > 0 && p2 > minScan) {
              // Keep stepping back a couple pages in case the reference list spans multiple pages
              continue;
            }
          } catch (e) { /* ignore */ }
        }
        // If we found the References header page, also sweep forward 1-3 pages to capture continuation pages
        if (refHeaderPage > 0) {
          for (var pf = refHeaderPage + 1; pf < Math.min(tailStart, refHeaderPage + 5); pf++) {
            try {
              var pgf = await state.pdfDoc.getPage(pf);
              var tcf = await pgf.getTextContent();
              if (collectPdfRefsFromLines(groupPdfTextLines(tcf.items || []), pf, map) === 0) break;
            } catch (e) { /* ignore */ }
          }
        }
      }
      state.pdfRefs = map;
      return map;
    })();
    return state.pdfRefsPromise;
  }
  function findAnchorElement(anchor) {
    if (!anchor) return null;
    var clean = String(anchor).replace(/^#/, '');
    var decoded = clean;
    try { decoded = decodeURIComponent(clean); } catch (e) { /* keep */ }
    var doc = $('#doc');
    if (!doc) return null;
    var candidates = [clean, decoded];
    for (var i = 0; i < candidates.length; i++) {
      var id = candidates[i];
      if (!id) continue;
      var byId = document.getElementById(id);
      if (byId && doc.contains(byId)) return byId;
      var byAttr = $$('[id],[name],[data-anchor]', doc).filter(function (el) {
        return el.id === id || el.getAttribute('name') === id || el.getAttribute('data-anchor') === id;
      })[0];
      if (byAttr) return byAttr;
    }
    // Fallback: match heading text or slug
    var wantSlug = slugifyHeading(decoded);
    var wantNorm = norm(decoded).toLowerCase();
    var headings = $$('h1,h2,h3,h4,h5,h6,[data-block-id]', doc);
    for (var j = 0; j < headings.length; j++) {
      var h = headings[j];
      var ht = (h.textContent || '').trim();
      if (!ht) continue;
      if (slugifyHeading(ht) === wantSlug || norm(ht).toLowerCase() === wantNorm) return h;
    }
    return null;
  }
  function postToHtmlFrame(payload) {
    try {
      var f = $('#htmlFrame');
      if (f && f.contentWindow) {
        f.contentWindow.postMessage(payload, '*');
        return true;
      }
    } catch (e) { /* ignore */ }
    return false;
  }
  async function applyAnchorForCurrentDoc(anchor, recordHistory) {
    if (!anchor || !state.parse) return false;
    var raw = String(anchor).replace(/^#/, '').trim();
    if (!raw) return false;
    var dec = raw;
    try { dec = decodeURIComponent(raw); } catch (e) { /* keep */ }
    var kind = state.parse.kind;

    if (kind === 'sheet') {
      if (recordHistory) pushNavHistory();
      return jumpToSheetCell(dec);
    }
    if (kind === 'html' && !state.sourceMode) {
      if (recordHistory) pushNavHistory();
      postToHtmlFrame({ type: 'qd:jump-anchor', anchor: dec });
      return true;
    }
    if (isPdfViewActive() && state.pdfDoc) {
      var pm = dec.match(/^(?:page=|p|第)?(\d{1,5})(?:页)?$/i);
      if (pm) {
        if (recordHistory) pushNavHistory();
        await jumpToPdfPage(Number(pm[1]));
        return true;
      }
      if (state.outline && state.outline.length) {
        for (var oi = 0; oi < state.outline.length; oi++) {
          if (pdfTitleSimilarity(dec, state.outline[oi].title || '') >= 0.72) {
            if (recordHistory) pushNavHistory();
            var dInfo = await resolvePdfDest(state.outline[oi].dest);
            await jumpToPdfPage(dInfo.pageNum, { topPdfY: dInfo.topPdfY });
            return true;
          }
        }
      }
      return false;
    }
    if (kind === 'pptx') {
      var sm = dec.match(/^(?:slide=?|s|第)?(\d{1,4})(?:页)?$/i);
      if (sm) {
        if (recordHistory) pushNavHistory();
        return jumpToSlide(Math.max(0, Number(sm[1]) - 1));
      }
      var wantSlug = slugifyHeading(dec);
      var wantNorm = norm(dec).toLowerCase();
      var cards = $$('#slides .slide-card');
      for (var si = 0; si < cards.length; si++) {
        var stEl = $('.slide-title', cards[si]);
        var stTxt = stEl ? (stEl.textContent || '').trim() : '';
        if (!stTxt) continue;
        var stNorm = norm(stTxt).toLowerCase();
        if (slugifyHeading(stTxt) === wantSlug || stNorm === wantNorm || (wantNorm.length >= 2 && stNorm.indexOf(wantNorm) >= 0)) {
          if (recordHistory) pushNavHistory();
          return jumpToSlide(si);
        }
      }
      return false;
    }
    if (kind === 'code' && state.mode !== 'edit') {
      var lm = dec.match(/^L?(\d+)(?:-L?\d+)?$/i);
      if (lm) {
        var rowEl = $('#codePaper .code-line[data-line="' + Math.max(0, Number(lm[1]) - 1) + '"]');
        if (rowEl) {
          if (recordHistory) pushNavHistory();
          scrollAndFlash(rowEl, 'center');
          return true;
        }
      }
    }
    return jumpToAnchorInCurrentDoc(dec, recordHistory);
  }
  function jumpToAnchorInCurrentDoc(anchor, recordHistory) {
    if (!anchor) return false;
    var el = findAnchorElement(anchor);
    if (!el) return false;
    if (recordHistory) pushNavHistory();
    scrollAndFlash(el, 'center');
    return true;
  }
  function colIndexFromLetters(letters) {
    var s = String(letters || '').toUpperCase();
    var n = 0;
    for (var i = 0; i < s.length; i++) n = n * 26 + (s.charCodeAt(i) - 64);
    return Math.max(0, n - 1);
  }
  function jumpToSheetCell(target) {
    var raw = String(target || '').trim().replace(/^#/, '');
    var sheetName = '';
    var cellRef = raw;
    var bang = raw.indexOf('!');
    if (bang >= 0) {
      sheetName = raw.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'");
      cellRef = raw.slice(bang + 1);
    } else if (state.sheets) {
      var bareSheet = raw.replace(/^'|'$/g, '').replace(/''/g, "'");
      var matchedOnly = state.sheets.some(function (sh) { return sh.name.toLowerCase() === bareSheet.toLowerCase(); });
      if (matchedOnly) {
        sheetName = bareSheet;
        cellRef = 'A1';
      }
    }
    var m = cellRef.match(/^\$?([A-Za-z]+)\$?(\d+)/);
    if (!m) { toast('无法定位单元格：' + raw); return false; }
    var col = colIndexFromLetters(m[1]);
    var row = Math.max(0, Number(m[2]) - 1);
    var needRender = false;
    if (sheetName && state.sheets) {
      var idx = -1;
      for (var i = 0; i < state.sheets.length; i++) {
        if (state.sheets[i].name.toLowerCase() === sheetName.toLowerCase()) { idx = i; break; }
      }
      if (idx < 0) { toast('未找到工作表：' + sheetName); return false; }
      if (idx !== state.currentSheet) {
        state.currentSheet = idx;
        needRender = true;
      }
    }
    if (row >= (state.sheetRowLimit || 500)) {
      state.sheetRowLimit = row + 100;
      needRender = true;
    }
    if (col >= (state.sheetColLimit || 80)) {
      state.sheetColLimit = col + 20;
      needRender = true;
    }
    if (needRender) {
      renderSheet();
      renderSheetBar();
    }
    var cellEl = $('#sheetTable .cell[data-r="' + row + '"][data-c="' + col + '"]');
    if (cellEl) {
      setSheetSelection({ type: 'cell', r1: row, r2: row, c1: col, c2: col, anchorR: row, anchorC: col });
      scrollAndFlash(cellEl, 'center');
      return true;
    }
    toast('未找到单元格 ' + raw);
    return false;
  }

  async function executeJump(el) {
    var meta = resolveJumpMeta(el);
    if (!meta) return;
    hideLinkTip();

    if (meta.kind === 'url') {
      var targetUrl = String(meta.target || '').trim();
      if (/^https?:\/\//i.test(targetUrl)) {
        var inIframe = false;
        var sameOriginParent = false;
        try {
          inIframe = !!(window.parent && window.parent !== window);
          if (inIframe) sameOriginParent = window.parent.location.origin === window.location.origin;
        } catch (e0) {
          inIframe = true;
          sameOriginParent = false;
        }
        // Only use sidecar host bridge when actually hosted in Antigravity's cross-origin sidecar shell
        // (not when embedded in a same-origin local iframe like /verify, where preload.js still exists
        // but parent is just an ordinary web page that won't handle sidecar IPC).
        var hasRealSidecarHost = inIframe && !sameOriginParent && !!(window.sidecar && window.sidecar.ui);
        if (hasRealSidecarHost) {
          try {
            if (typeof window.sidecar.ui.toggleAuxPane === 'function') {
              window.sidecar.ui.toggleAuxPane({ tabType: 'browserView', uri: targetUrl });
              toast('已在内置浏览器打开链接');
              return;
            }
          } catch (e) { /* fall back below */ }
          try {
            if (typeof window.sidecar.ui.openExternal === 'function') {
              window.sidecar.ui.openExternal(targetUrl);
              toast('已打开链接');
              return;
            }
          } catch (e2) { /* fall back below */ }
        }
        if (!inIframe) {
          try {
            var opened = window.open(targetUrl, '_blank');
            if (opened) {
              try { opened.opener = null; } catch (e4) { /* ignore */ }
              toast('已打开链接');
              return;
            }
          } catch (e5) { /* fall back to backend open-url */ }
        }
      }
      toast('正在用系统浏览器打开链接…');
      try {
        await apiPost('/api/open-url', { url: targetUrl });
        toast('已用系统浏览器打开链接');
      } catch (err) {
        toast('打开链接失败：' + ((err && err.message) || '未知错误'));
      }
      return;
    }

    if (meta.kind === 'local') {
      try {
        var resolved = await apiPost('/api/file/resolve-link', { basePath: state.path, href: meta.target });
        if (!resolved.exists) {
          toast('目标文件不存在：' + (resolved.name || meta.target));
          return;
        }
        if (resolved.sameFile && resolved.anchor) {
          if (!(await applyAnchorForCurrentDoc(resolved.anchor, true))) toast('未找到锚点 #' + resolved.anchor);
          return;
        }
        if (resolved.inQuickDoc) {
          pushNavHistory();
          await openFile(resolved.resolvedPath, { anchor: resolved.anchor || '' });
        } else {
          toast('正在用系统默认应用打开…');
          await apiPost('/api/file/open-external', { path: resolved.resolvedPath });
          toast('已用系统默认应用打开');
        }
      } catch (err) {
        toast('跳转失败：' + ((err && err.message) || '路径不允许访问'));
      }
      return;
    }

    if (meta.kind === 'anchor') {
      if (!jumpToAnchorInCurrentDoc(meta.target, true)) {
        toast('未找到文档内目标：' + meta.target);
      }
      return;
    }

    if (meta.kind === 'block') {
      var blk = $('[data-block-id="' + meta.target + '"]');
      if (blk) {
        pushNavHistory();
        scrollAndFlash(blk, 'start');
      } else {
        toast('未找到目标章节');
      }
      return;
    }

    if (meta.kind === 'ref') {
      var refInfo = state.docxRefs && state.docxRefs.get(String(meta.target));
      if (refInfo && refInfo.el) {
        pushNavHistory();
        scrollAndFlash(refInfo.el, 'center');
      } else {
        toast('未在文末找到参考文献 [' + meta.target + ']');
      }
      return;
    }

    if (meta.kind === 'pdf-dest') {
      pushNavHistory();
      var destInfo = await resolvePdfDest(el._pdfDest != null ? el._pdfDest : meta.target);
      await jumpToPdfPage(destInfo.pageNum, { topPdfY: destInfo.topPdfY });
      return;
    }

    if (meta.kind === 'pdf-page') {
      pushNavHistory();
      await jumpToPdfPage(Number(meta.target));
      return;
    }

    if (meta.kind === 'pdf-smart-toc') {
      pushNavHistory();
      var srcPage = Number(el.getAttribute('data-qd-source-page') || 0);
      await jumpToSmartPdfToc(Number(meta.target), el.getAttribute('data-qd-title') || '', srcPage);
      return;
    }

    if (meta.kind === 'pdf-ref') {
      var refs = await ensurePdfRefsIndex();
      var hit = refs.get(String(meta.target));
      if (hit) {
        pushNavHistory();
        await jumpToPdfPage(hit.pageNum);
      } else {
        toast('未在文末定位到参考文献 [' + meta.target + ']');
      }
      return;
    }

    if (meta.kind === 'slide') {
      pushNavHistory();
      jumpToSlide(Number(meta.target));
      return;
    }

    if (meta.kind === 'sheet-cell') {
      pushNavHistory();
      jumpToSheetCell(meta.target);
    }
  }

  // ---- PDF link layer (native Link annotations + smart TOC & [1] fallback) ----
  function rectsOverlap(a, b) {
    var xOverlap = Math.max(0, Math.min(a.left + a.width, b.left + b.width) - Math.max(a.left, b.left));
    var yOverlap = Math.max(0, Math.min(a.top + a.height, b.top + b.height) - Math.max(a.top, b.top));
    var area = xOverlap * yOverlap;
    var minArea = Math.max(1, Math.min(a.width * a.height, b.width * b.height));
    return area / minArea > 0.25;
  }
  function groupPdfTextLines(items, viewport) {
    var util = window.pdfjsLib && window.pdfjsLib.Util;
    var boxes = [];
    (items || []).forEach(function (it) {
      if (!it || !it.str) return;
      if (viewport && util) {
        var tx = util.transform(viewport.transform, it.transform);
        var h = Math.sqrt(tx[2] * tx[2] + tx[3] * tx[3]) || 12;
        var w = Math.max(4, (it.width || 0) * viewport.scale || (it.str.length * h * 0.5));
        boxes.push({ str: it.str, left: tx[4], top: tx[5] - h, width: w, height: h });
      } else {
        var y = (it.transform && it.transform[5]) || 0;
        var x = (it.transform && it.transform[4]) || 0;
        boxes.push({ str: it.str, left: x, top: -y, width: it.width || 10, height: 12 });
      }
    });
    boxes.sort(function (a, b) {
      if (Math.abs(a.top - b.top) > Math.max(a.height, b.height) * 0.45) return a.top - b.top;
      return a.left - b.left;
    });
    var lines = [];
    boxes.forEach(function (b) {
      var last = lines[lines.length - 1];
      if (last && Math.abs(b.top - last.top) <= Math.max(b.height, last.height) * 0.45) {
        last.items.push(b);
        last.right = Math.max(last.right, b.left + b.width);
        last.bottom = Math.max(last.bottom, b.top + b.height);
        last.top = Math.min(last.top, b.top);
        last.left = Math.min(last.left, b.left);
      } else {
        lines.push({
          items: [b], left: b.left, top: b.top,
          right: b.left + b.width, bottom: b.top + b.height, height: b.height
        });
      }
    });
    lines.forEach(function (ln) {
      ln.items.sort(function (a, b) { return a.left - b.left; });
      ln.text = ln.items.map(function (it) { return it.str; }).join('');
      ln.width = Math.max(8, ln.right - ln.left);
      ln.height = Math.max(10, ln.bottom - ln.top);
    });
    return lines;
  }
  function strVisualWeight(s) {
    var w = 0;
    for (var i = 0; i < s.length; i++) w += s.charCodeAt(i) > 255 ? 2 : 1;
    return w;
  }
  async function renderPdfLinks(linkDiv, page, tc, viewport, pageNum) {
    if (!linkDiv || !page) return;
    var renderSeq = state.pdfRenderSeq;
    var nativeRects = [];
    // 1. Native PDF Link annotations
    try {
      var annots = await page.getAnnotations();
      (annots || []).forEach(function (a) {
        if (!a || a.subtype !== 'Link' || !a.rect) return;
        var rect = viewport.convertToViewportRectangle(a.rect);
        var left = Math.min(rect[0], rect[2]);
        var top = Math.min(rect[1], rect[3]);
        var width = Math.abs(rect[2] - rect[0]);
        var height = Math.abs(rect[3] - rect[1]);
        if (width < 4 || height < 4) return;
        var box = document.createElement('div');
        box.className = 'pdf-link-box qd-jump qd-jump-native';
        box.style.left = left + 'px';
        box.style.top = top + 'px';
        box.style.width = width + 'px';
        box.style.height = height + 'px';
        box.setAttribute('data-qd-source', 'native');
        var url = a.url || a.unsafeUrl || '';
        var destRef = null;
        if (url && isExternalUrl(url)) {
          box.setAttribute('data-qd-jump', 'url');
          box.setAttribute('data-qd-target', url);
          box.setAttribute('data-qd-label', url);
        } else if (a.dest) {
          destRef = a.dest;
          box.setAttribute('data-qd-jump', 'pdf-dest');
          box._pdfDest = a.dest;
          box.setAttribute('data-qd-target', typeof a.dest === 'string' ? a.dest : '');
          box.setAttribute('data-qd-label', '跳至文档内目标页');
          resolvePdfPage(a.dest).then(function (pn) {
            box.setAttribute('data-qd-label', '跳至第 ' + pn + ' 页');
          });
        } else {
          return;
        }
        nativeRects.push({ left: left, top: top, width: width, height: height, dest: destRef });
        linkDiv.appendChild(box);
      });
    } catch (e) { /* ignore annotation errors */ }

    // 2. Smart fallback for plain-text TOC lines & [1] citations (only when not covered by native links)
    try {
      var lines = groupPdfTextLines(tc && tc.items, viewport);
      var totalPages = state.pdfDoc ? state.pdfDoc.numPages : 1;
      var siblingTocProbes = [];
      var pendingCitations = [];
      lines.forEach(function (ln) {
        var text = ln.text.trim();
        if (!text) return;
        var lineRect = { left: ln.left, top: ln.top, width: ln.width, height: ln.height };
        var coveredBy = nativeRects.filter(function (nr) { return rectsOverlap(lineRect, nr); })[0] || null;
        var covered = !!coveredBy;

        // Smart TOC line: "管理学院本科生毕业论文工作管理规定........1"
        var tocMatch = text.match(/^(.{2,80}?)\s*(?:[\.·…\-_\u2026]{2,}|\s{3,})\s*(\d{1,4})\s*$/);
        if (tocMatch) {
          var title = tocMatch[1].replace(/[\.·…\-_\u2026\s]+$/, '').trim();
          var pno = Number(tocMatch[2]);
          if (title.length >= 2 && pno >= 1 && pno <= totalPages + 10) {
            if (covered && coveredBy.dest) {
              // Record sibling native TOC link so smart TOC lines on the same page inherit exact front-matter offset
              siblingTocProbes.push({ printed: pno, dest: coveredBy.dest });
              return;
            }
            if (!covered) {
              var box = document.createElement('div');
              box.className = 'pdf-link-box qd-jump qd-jump-smart';
              box.style.left = Math.max(0, ln.left - 2) + 'px';
              box.style.top = Math.max(0, ln.top - 1) + 'px';
              box.style.width = (ln.width + 4) + 'px';
              box.style.height = (ln.height + 3) + 'px';
              box.setAttribute('data-qd-jump', 'pdf-smart-toc');
              box.setAttribute('data-qd-source', 'smart');
              box.setAttribute('data-qd-target', String(pno));
              box.setAttribute('data-qd-title', title);
              box.setAttribute('data-qd-source-page', String(pageNum));
              box.setAttribute('data-qd-label', '跳至「' + title.slice(0, 36) + '」（目录页码 ' + pno + '）');
              linkDiv.appendChild(box);
              return;
            }
          }
        }

        // Smart [1] / [1][2] citation boxes on non-reference lines (exact per-citation slices)
        if (!covered && !/^[\[\【]\d{1,3}[\]\】]/.test(text)) {
          var citeRe = /[\[\【](\d{1,3})(?:\s*[,，\-–—]\s*\d{1,3})*[\]\】]/g;
          ln.items.forEach(function (it) {
            if (!it.str || !/[\[\【]\d/.test(it.str)) return;
            var totalWeight = Math.max(1, strVisualWeight(it.str));
            citeRe.lastIndex = 0;
            var cm;
            while ((cm = citeRe.exec(it.str))) {
              var beforeW = strVisualWeight(it.str.slice(0, cm.index));
              var matchW = strVisualWeight(cm[0]);
              var leftPx = it.left + (it.width * beforeW / totalWeight);
              var widthPx = Math.max(12, it.width * matchW / totalWeight);
              var itRect = { left: leftPx, top: it.top, width: widthPx, height: Math.max(10, it.height) };
              if (nativeRects.some(function (nr) { return rectsOverlap(itRect, nr); })) continue;
              pendingCitations.push({ rect: itRect, refNo: cm[1] });
            }
          });
        }
      });

      // Resolve sibling native TOC offsets for this page
      if (siblingTocProbes.length) {
        var resolvedOffsets = await Promise.all(siblingTocProbes.map(function (sp) {
          return resolvePdfPage(sp.dest).then(function (phys) { return phys - sp.printed; }).catch(function () { return null; });
        }));
        if (renderSeq === state.pdfRenderSeq) {
          var modeOff = computeModeOffset(resolvedOffsets);
          if (modeOff != null && state.pdfTocOffsets) {
            state.pdfTocOffsets.set(pageNum, modeOff);
          }
        }
      }

      // Only render smart citation boxes when the target reference actually exists in the document
      if (pendingCitations.length) {
        var refs = await ensurePdfRefsIndex();
        if (renderSeq === state.pdfRenderSeq && refs && refs.size) {
          pendingCitations.forEach(function (item) {
            var hit = refs.get(String(item.refNo));
            if (!hit || hit.pageNum === pageNum) return;
            var cbox = document.createElement('div');
            cbox.className = 'pdf-link-box qd-jump qd-jump-smart';
            cbox.style.left = item.rect.left + 'px';
            cbox.style.top = item.rect.top + 'px';
            cbox.style.width = item.rect.width + 'px';
            cbox.style.height = item.rect.height + 'px';
            cbox.setAttribute('data-qd-jump', 'pdf-ref');
            cbox.setAttribute('data-qd-source', 'smart');
            cbox.setAttribute('data-qd-target', item.refNo);
            cbox.setAttribute('data-qd-label', '跳至第 ' + hit.pageNum + ' 页 · 参考文献 [' + item.refNo + ']');
            cbox.setAttribute('data-qd-preview', hit.text);
            linkDiv.appendChild(cbox);
          });
        }
      }
    } catch (e) { /* ignore smart pdf fallback errors */ }
  }

  // ---- Shared DOM enhancers: bare URLs & academic [1] citations ----
  function enhanceBareUrls(root) {
    if (!root) return;
    var walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, null);
    var nodes = [];
    var n;
    while ((n = walker.nextNode())) {
      if (!n.nodeValue || n.nodeValue.indexOf('http') < 0) continue;
      var p = n.parentElement;
      if (!p || p.closest('a,[data-qd-jump],script,style,textarea,input')) continue;
      nodes.push(n);
    }
    var urlRe = /https?:\/\/[^\s<>'"()，。；！？、】）]+/g;
    nodes.forEach(function (textNode) {
      var val = textNode.nodeValue;
      urlRe.lastIndex = 0;
      if (!urlRe.test(val)) return;
      urlRe.lastIndex = 0;
      var frag = document.createDocumentFragment();
      var last = 0, m;
      while ((m = urlRe.exec(val))) {
        if (m.index > last) frag.appendChild(document.createTextNode(val.slice(last, m.index)));
        var url = m[0].replace(/[.,;:!?)]+$/, '');
        var trailing = m[0].slice(url.length);
        var sp = document.createElement('span');
        sp.className = 'qd-inline-url qd-jump qd-jump-smart';
        sp.setAttribute('data-qd-jump', 'url');
        sp.setAttribute('data-qd-source', 'smart');
        sp.setAttribute('data-qd-target', url);
        sp.setAttribute('data-qd-label', url);
        sp.textContent = url;
        frag.appendChild(sp);
        if (trailing) frag.appendChild(document.createTextNode(trailing));
        last = m.index + m[0].length;
      }
      if (last < val.length) frag.appendChild(document.createTextNode(val.slice(last)));
      if (textNode.parentNode) textNode.parentNode.replaceChild(frag, textNode);
    });
  }

  function indexReferences(root) {
    var refs = new Map();
    if (!root) return refs;
    var blocks = $$('p,li,h1,h2,h3,h4,h5,h6', root);
    var inRefSection = false;
    for (var i = 0; i < blocks.length; i++) {
      var el = blocks[i];
      var txt = (el.textContent || '').trim();
      if (!txt) continue;
      if (/^(?:(?:\d+(?:\.\d+)*[\.、\s]+|[一二三四五六七八九十]+[、\s]+))?(参考文献|引用文献|References|Bibliography)\s*[:：]?\s*$/i.test(txt)) {
        inRefSection = true;
        continue;
      }
      if (inRefSection && /^(?:(?:\d+[\.、\s]+|[一二三四五六七八九十]+[、\s]+))?(致谢|附录|Appendix|Acknowledgement)/i.test(txt) && txt.length < 28) {
        inRefSection = false;
        continue;
      }
      // Split multi-line [1]...\n[2]... inside a single <p> into addressable line spans
      if (el.tagName === 'P' && (inRefSection || i > blocks.length * 0.45) && txt.indexOf('\n') >= 0 && /^[\[\【]\d{1,3}[\]\】]/.test(txt)) {
        var rawLines = txt.split(/\r?\n/).map(function (s) { return s.trim(); }).filter(Boolean);
        var multiMatches = rawLines.filter(function (s) { return /^[\[\【]\d{1,3}[\]\】]\s*\S/.test(s); });
        if (multiMatches.length >= 2 && !el.querySelector('a,img,code,math,.katex')) {
          el.innerHTML = '';
          rawLines.forEach(function (lineStr) {
            var sp = document.createElement('span');
            sp.style.display = 'block';
            sp.textContent = lineStr;
            var lm = lineStr.match(/^[\[\【](\d{1,3})[\]\】]\s*(.+)/);
            if (lm && !refs.has(lm[1])) {
              sp.setAttribute('data-qd-ref-entry', lm[1]);
              refs.set(lm[1], { el: sp, text: lineStr.slice(0, 200) });
            }
            el.appendChild(sp);
          });
          continue;
        }
      }
      var m = txt.match(/^[\[\【](\d{1,3})[\]\】]\s*(.+)/);
      if (m && (inRefSection || i > blocks.length * 0.45)) {
        if (!refs.has(m[1])) {
          el.setAttribute('data-qd-ref-entry', m[1]);
          refs.set(m[1], { el: el, text: txt.slice(0, 200) });
        }
      } else if (inRefSection) {
        var m2 = txt.match(/^(\d{1,3})[\.、]\s+(.+)/);
        if (m2 && !refs.has(m2[1])) {
          el.setAttribute('data-qd-ref-entry', m2[1]);
          refs.set(m2[1], { el: el, text: txt.slice(0, 200) });
        } else if (el.tagName === 'LI' && el.parentElement && el.parentElement.tagName === 'OL') {
          var startNo = Number(el.parentElement.getAttribute('start')) || 1;
          var liIdx = Array.prototype.indexOf.call(el.parentElement.children, el);
          var ordNum = String(startNo + Math.max(0, liIdx));
          if (!refs.has(ordNum)) {
            el.setAttribute('data-qd-ref-entry', ordNum);
            refs.set(ordNum, { el: el, text: ('[' + ordNum + '] ' + txt).slice(0, 200) });
          }
        }
      }
    }
    return refs;
  }

  function enhanceSmartCitations(root, refs) {
    if (!root || !refs || !refs.size) return;
    var walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, null);
    var nodes = [];
    var n;
    while ((n = walker.nextNode())) {
      if (!n.nodeValue || !/[\[\【]\d/.test(n.nodeValue)) continue;
      var p = n.parentElement;
      if (!p || p.closest('a,[data-qd-jump],[data-qd-ref-entry],code,pre,script,style,textarea')) continue;
      nodes.push(n);
    }
    var citeRe = /[\[\【](\d{1,3}(?:\s*[,，\-–—]\s*\d{1,3})*)[\]\】]/g;
    nodes.forEach(function (textNode) {
      var val = textNode.nodeValue;
      citeRe.lastIndex = 0;
      var changed = false;
      var frag = document.createDocumentFragment();
      var last = 0, m;
      while ((m = citeRe.exec(val))) {
        var firstNum = (m[1].match(/\d+/) || [''])[0];
        var refInfo = firstNum ? refs.get(firstNum) : null;
        if (!refInfo) continue;
        changed = true;
        if (m.index > last) frag.appendChild(document.createTextNode(val.slice(last, m.index)));
        var sp = document.createElement('span');
        sp.className = 'qd-cite qd-jump qd-jump-smart';
        sp.setAttribute('data-qd-jump', 'ref');
        sp.setAttribute('data-qd-source', 'smart');
        sp.setAttribute('data-qd-target', firstNum);
        sp.setAttribute('data-qd-label', '跳至参考文献 [' + firstNum + ']');
        sp.setAttribute('data-qd-preview', refInfo.text);
        sp.textContent = m[0];
        frag.appendChild(sp);
        last = m.index + m[0].length;
      }
      if (!changed) return;
      if (last < val.length) frag.appendChild(document.createTextNode(val.slice(last)));
      if (textNode.parentNode) textNode.parentNode.replaceChild(frag, textNode);
    });
  }

  function isDocxTocLineText(raw) {
    var t = String(raw || '').trim();
    if (!t) return false;
    return /^(?:.{1,80}?)\s*(?:[\.·…\-_\u2026]{2,}|[\t\u2002\u2003]+|\s{3,})\s*(?:[IVXLCDMivxlcdm]+|\d{1,4})\s*$/.test(t);
  }
  function stripDocxTocTrailingPage(raw) {
    return String(raw || '')
      .replace(/\s*(?:[\.·…\-_\u2026]{2,}|[\t\u2002\u2003]+|\s{2,})\s*(?:[IVXLCDMivxlcdm]+|\d{1,4})\s*$/, '')
      .replace(/[\.·…\-_\u2026\t\u2002\u2003\s]+$/, '')
      .trim();
  }
  function matchDocxHeadingByTitle(candTitle, headings, excludeBlockId) {
    var candKey = norm(candTitle);
    if (candKey.length < 2 || !headings.length) return null;
    var exact = headings.filter(function (h) {
      return h.id !== excludeBlockId && h.key === candKey;
    })[0];
    if (exact) return exact;
    // Also check stripping parenthetical suffixes like "一、引言（...）" -> "一、引言"
    var stripped = norm(candTitle.replace(/[（(][^）)]*[）)]\s*$/, ''));
    if (stripped.length >= 2) {
      var exact2 = headings.filter(function (h) {
        return h.id !== excludeBlockId && h.key === stripped;
      })[0];
      if (exact2) return exact2;
    }
    return headings.filter(function (h) {
      if (h.id === excludeBlockId) return false;
      return (h.key.length >= 2 && candKey.indexOf(h.key) === 0) || (candKey.length >= 2 && h.key.indexOf(candKey) === 0);
    })[0] || null;
  }
  // ---- Word (.docx) links: native <a> + smart TOC + smart [1] + bare URLs ----
  function enhanceDocxLinks(root) {
    if (!root) return;
    var headings = (state.outline || []).filter(function (o) {
      return o && o.text && !isDocxTocLineText(o.text);
    }).map(function (o) {
      return { id: String(o.id), text: (o.text || '').trim(), key: norm(o.text || '') };
    }).filter(function (h) { return h.key.length >= 2; });
    var outlineIdSet = new Set(headings.map(function (h) { return h.id; }));

    // 1. Native <a href> rendered by docx-preview
    $$('a[href]', root).forEach(function (a) {
      var href = (a.getAttribute('href') || '').trim();
      if (!href) return;
      a.classList.add('qd-jump', 'qd-jump-native');
      a.setAttribute('data-qd-source', 'native');
      if (href.charAt(0) === '#') {
        var id = href.slice(1);
        var tgt = findAnchorElement(id);
        var parentP = a.closest('p');
        if (parentP && /^_Toc/i.test(id)) parentP.classList.add('qd-toc-line', 'qd-jump-native');
        if (tgt) {
          a.setAttribute('data-qd-jump', 'anchor');
          a.setAttribute('data-qd-target', id);
          var tgtBlock = resolveNonEmptyBlock(tgt) || tgt;
          var txt = tgtBlock ? (tgtBlock.textContent || '').trim().slice(0, 48) : '';
          a.setAttribute('data-qd-label', txt ? ('跳至「' + txt + '」') : ('跳至书签 #' + id));
        } else {
          // Fallback when docx-preview dropped <w:bookmarkStart> placed outside <w:p>
          var linkText = stripDocxTocTrailingPage(a.textContent || (parentP ? parentP.textContent : ''));
          var selfBlkId = parentP ? parentP.getAttribute('data-block-id') : '';
          var fallbackH = matchDocxHeadingByTitle(linkText, headings, selfBlkId);
          if (fallbackH) {
            a.setAttribute('data-qd-jump', 'block');
            a.setAttribute('data-qd-target', fallbackH.id);
            a.setAttribute('data-qd-label', '跳至「' + fallbackH.text.slice(0, 48) + '」');
          } else {
            a.setAttribute('data-qd-jump', 'anchor');
            a.setAttribute('data-qd-target', id);
            a.setAttribute('data-qd-label', '跳至书签 #' + id);
          }
        }
      } else if (isExternalUrl(href)) {
        a.setAttribute('data-qd-jump', 'url');
        a.setAttribute('data-qd-target', href);
        a.setAttribute('data-qd-label', href);
      } else {
        a.setAttribute('data-qd-jump', 'local');
        a.setAttribute('data-qd-target', href);
        a.setAttribute('data-qd-label', '打开本地文件 ' + href);
      }
    });

    // 2. Smart TOC lines (plain text TOC paragraphs without native <a>)
    if (headings.length) {
      var inToc = false;
      $$('p', root).forEach(function (p) {
        if (p.closest('header,footer')) return;
        var pBlockId = p.getAttribute('data-block-id') || '';
        if (inToc && pBlockId && outlineIdSet.has(pBlockId)) {
          inToc = false;
          return;
        }
        if ($('a[href]', p)) return;
        var raw = (p.textContent || '').trim();
        if (!raw) return;
        if (/^(目\s*录|contents|table of contents)$/i.test(raw)) { inToc = true; return; }
        var tocM = raw.match(/^(.{1,80}?)\s*(?:[\.·…\-_\u2026]{2,}|[\t\u2002\u2003]+|\s{3,})\s*([IVXLCDMivxlcdm]+|\d{1,4})\s*$/);
        if (!tocM) {
          if (!inToc) return;
          if (raw.length > 65 || /[。！？；.!?;]$/.test(raw)) { inToc = false; return; }
          if (!/\s+\d{1,4}\s*$/.test(raw)) return;
        }
        var candTitle = tocM ? stripDocxTocTrailingPage(tocM[1]) : raw.replace(/\s+\d{1,4}\s*$/, '').trim();
        var matched = matchDocxHeadingByTitle(candTitle, headings, pBlockId);
        if (matched && pBlockId !== matched.id) {
          p.classList.add('qd-jump', 'qd-jump-smart', 'qd-toc-line');
          p.setAttribute('data-qd-jump', 'block');
          p.setAttribute('data-qd-source', 'smart');
          p.setAttribute('data-qd-target', matched.id);
          p.setAttribute('data-qd-label', '跳至「' + matched.text.slice(0, 44) + '」');
        }
      });
    }

    // 3. Smart [1] references & bare URLs
    state.docxRefs = indexReferences(root);
    enhanceSmartCitations(root, state.docxRefs);
    enhanceBareUrls(root);
  }

  // ---- Markdown links: heading slugs + native <a> + smart [1] + bare URLs ----
  function enhanceMarkdownLinks(paper) {
    if (!paper) return;
    var usedSlugs = new Map();
    $$('h1,h2,h3,h4,h5,h6', paper).forEach(function (h) {
      if (h.id) {
        usedSlugs.set(h.id, (usedSlugs.get(h.id) || 0) + 1);
        return;
      }
      var base = slugifyHeading(h.textContent);
      var count = usedSlugs.get(base) || 0;
      usedSlugs.set(base, count + 1);
      var slug = count === 0 ? base : (base + '-' + count);
      h.id = slug;
    });
    $$('a[href]', paper).forEach(function (a) {
      var href = (a.getAttribute('href') || '').trim();
      if (!href) return;
      a.classList.add('qd-jump', 'qd-jump-native');
      a.setAttribute('data-qd-source', 'native');
      if (href.charAt(0) === '#') {
        var anchor = href.slice(1);
        var dec = anchor;
        try { dec = decodeURIComponent(anchor); } catch (e) { /* keep */ }
        a.setAttribute('data-qd-jump', 'anchor');
        a.setAttribute('data-qd-target', anchor);
        a.setAttribute('data-qd-label', '跳至 #' + dec);
      } else if (isExternalUrl(href)) {
        a.setAttribute('data-qd-jump', 'url');
        a.setAttribute('data-qd-target', href);
        a.setAttribute('data-qd-label', href);
      } else {
        a.setAttribute('data-qd-jump', 'local');
        a.setAttribute('data-qd-target', href);
        a.setAttribute('data-qd-label', '打开本地文件 ' + href);
      }
    });
    state.docxRefs = indexReferences(paper);
    enhanceSmartCitations(paper, state.docxRefs);
    enhanceBareUrls(paper);
  }

  // ---- PPTX item links: native <a:hlinkClick> + smart bare URLs ----
  function linkifyPptBareUrls(seg) {
    var text = String(seg || '');
    if (!text) return '';
    var urlRe = /https?:\/\/[^\s<>'"()，。；！？、】）]+/g;
    if (!urlRe.test(text)) return esc(text);
    urlRe.lastIndex = 0;
    var parts = [], last = 0, m;
    while ((m = urlRe.exec(text))) {
      if (m.index > last) parts.push(esc(text.slice(last, m.index)));
      var url = m[0].replace(/[.,;:!?)]+$/, '');
      var trail = m[0].slice(url.length);
      parts.push('<span class="qd-inline-url qd-jump qd-jump-smart" data-qd-jump="url" data-qd-source="smart" data-qd-target="' + esc(url) + '" data-qd-label="' + esc(url) + '">' + esc(url) + '</span>');
      if (trail) parts.push(esc(trail));
      last = m.index + m[0].length;
    }
    if (last < text.length) parts.push(esc(text.slice(last)));
    return parts.join('');
  }
  function renderPptItemHtml(it) {
    var text = String((it && it.text) || '');
    var rawLinks = (it && Array.isArray(it.links)) ? it.links : [];
    var links = rawLinks.filter(function (lk) { return lk && String(lk.text || '').trim().length > 0; });
    if (!links.length && rawLinks.length === 1 && text.trim().length > 0) {
      links = [{ text: text.trim(), href: rawLinks[0].href, slideIndex: rawLinks[0].slideIndex, tooltip: rawLinks[0].tooltip }];
    }
    if (links.length) {
      var out = text;
      var pieces = [];
      var cursor = 0;
      links.forEach(function (lk) {
        var needle = String(lk.text || '').trim();
        if (!needle) return;
        var idx = out.indexOf(needle, cursor);
        var isSlide = lk.slideIndex != null;
        var jKind = isSlide ? 'slide' : (isExternalUrl(lk.href) ? 'url' : 'local');
        var jTarget = isSlide ? String(lk.slideIndex) : String(lk.href || '');
        var jLabel = lk.tooltip || (isSlide ? ('跳至第 ' + (lk.slideIndex + 1) + ' 页幻灯片') : jTarget);
        var spanOpen = '<span class="qd-inline-url qd-jump qd-jump-native" data-qd-jump="' + jKind +
          '" data-qd-source="native" data-qd-target="' + esc(jTarget) + '" data-qd-label="' + esc(jLabel) + '">';
        if (idx >= 0) {
          if (idx > cursor) pieces.push(linkifyPptBareUrls(out.slice(cursor, idx)));
          pieces.push(spanOpen + esc(needle) + '</span>');
          cursor = idx + needle.length;
        }
      });
      if (pieces.length) {
        if (cursor < out.length) pieces.push(linkifyPptBareUrls(out.slice(cursor)));
        return pieces.join('');
      }
    }
    return linkifyPptBareUrls(text);
  }

  // ------------------------------------------------------------------
  // find & replace (Ctrl+F / Ctrl+H)
  // ------------------------------------------------------------------
  function getActiveTextarea() {
    return $('#mdSource') || $('#htmlSource') || $('#codeSource') || null;
  }
  function escapeRegExp(s) {
    return String(s).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  }
  function clearFindHighlights() {
    if (window.CSS && CSS.highlights) {
      try { CSS.highlights.delete('quickdoc-find'); } catch (e) { /* ignore */ }
      try { CSS.highlights.delete('quickdoc-find-active'); } catch (e) { /* ignore */ }
    }
    $$('.source-backdrop-inner').forEach(function (el) { el.innerHTML = ''; });
    $$('#sheetTable .cell.cell-find-hit, #sheetTable .cell.cell-find-active').forEach(function (el) {
      el.classList.remove('cell-find-hit', 'cell-find-active');
    });
  }
  function refreshActiveFind() {
    var fb = $('#findbar');
    if (!fb || fb.classList.contains('hidden')) return;
    var fi = $('#findInput');
    var v = fi ? fi.value : '';
    if (v) runFind(v);
    else {
      state.findMatches = [];
      state.findIndex = 0;
      state.htmlFindTotal = 0;
      state.htmlFindIndex = 0;
      clearFindHighlights();
      updateFindCount();
    }
  }
  async function ensureEditModeForReplace() {
    if (!state.parse || !isEditable()) return false;
    var k = state.parse.kind;
    if (k === 'docx' || k === 'pptx') {
      if (state.variant === 'office-pdf') {
        await switchVariant('fast');
      }
      if (state.mode !== 'edit') enterEdit();
      return true;
    }
    if (k === 'markdown' || k === 'html' || isSvg()) {
      if (!state.sourceMode) {
        state.sourceMode = true;
        state.mode = 'edit';
        renderTopBar();
        syncModeButtons();
        await renderDoc();
      }
      return true;
    }
    if (k === 'code') {
      if (state.mode !== 'edit') {
        state.mode = 'edit';
        syncModeButtons();
        renderCode();
      }
      return true;
    }
    if (k === 'sheet') {
      state.mode = 'edit';
      syncModeButtons();
      return true;
    }
    return false;
  }
  async function openFind(withReplace) {
    if (!state.meta) return;
    var wantReplace = !!withReplace && isEditable();
    if (withReplace && !wantReplace) {
      toast('当前格式为只读，仅支持查找');
    }
    // Capture current document selection before switching focus/mode
    var selected = '';
    try {
      var ta0 = getActiveTextarea();
      if (ta0 && document.activeElement === ta0 && ta0.selectionEnd > ta0.selectionStart) {
        selected = ta0.value.slice(ta0.selectionStart, ta0.selectionEnd);
      } else {
        selected = String((window.getSelection && window.getSelection().toString()) || '');
      }
    } catch (e) { /* ignore */ }
    if (selected.indexOf('\n') >= 0 || selected.length > 80) selected = '';

    if (wantReplace) {
      await ensureEditModeForReplace();
    }
    state.findReplaceOpen = wantReplace;
    $('#findbar').classList.remove('hidden');
    $('#replaceRow').classList.toggle('hidden', !wantReplace);
    $('#findCase').classList.toggle('active', !!state.findCaseSensitive);

    var fi = $('#findInput');
    if (selected) fi.value = selected;
    if (fi.value) runFind(fi.value);
    if (wantReplace && fi.value) {
      $('#replaceInput').focus();
      $('#replaceInput').select();
    } else {
      fi.focus();
      fi.select();
    }
  }
  function closeFind() {
    $('#findbar').classList.add('hidden');
    $('#replaceRow').classList.add('hidden');
    state.findReplaceOpen = false;
    state.findTerm = '';
    state.findMatches = [];
    state.findIndex = 0;
    state.htmlFindTotal = 0;
    state.htmlFindIndex = 0;
    document.body.classList.remove('qd-find');
    clearFindHighlights();
    if (state.parse && state.parse.kind === 'html' && !state.sourceMode) {
      postToHtmlFrame({ type: 'qd:find-clear' });
    }
  }
  function editableOwnerForNode(node) {
    var p = node && node.parentElement;
    if (!p || !state.parse) return null;
    var k = state.parse.kind;
    if (k === 'docx') return p.closest('[data-block-id]');
    if (k === 'pptx') return p.closest('[data-item-id],[data-notes-id]');
    if (k === 'sheet') return p.closest('.cell[data-r][data-c]');
    return null;
  }
  function syncEditedDomOwner(owner) {
    if (!owner || !state.parse) return;
    if (owner.hasAttribute('data-block-id')) {
      state.edits.set(owner.getAttribute('data-block-id'), owner.textContent);
    } else if (owner.hasAttribute('data-item-id')) {
      state.edits.set(owner.getAttribute('data-item-id'), owner.textContent);
    } else if (owner.hasAttribute('data-notes-id')) {
      state.noteEdits.set(+owner.getAttribute('data-slide-index'), owner.textContent);
    } else if (owner.classList.contains('cell') && owner.hasAttribute('data-r')) {
      var r = +owner.getAttribute('data-r'), c = +owner.getAttribute('data-c');
      var sheet = state.sheets && state.sheets[state.currentSheet];
      if (sheet) {
        while (sheet.rows.length <= r) sheet.rows.push([]);
        sheet.rows[r][c] = owner.textContent;
        state.sheetEdits.set(sheet.name + '\0' + r + '\0' + c, {
          sheet: sheet.name, r: r, c: c, value: owner.textContent
        });
      }
    }
  }
  function collectOwnerTextSegments(owner) {
    var segs = [];
    var full = '';
    var w = document.createTreeWalker(owner, NodeFilter.SHOW_TEXT, {
      acceptNode: function (n) {
        if (!n.nodeValue) return NodeFilter.FILTER_REJECT;
        var p = n.parentElement;
        if (!p || p.closest('script,style')) return NodeFilter.FILTER_REJECT;
        return NodeFilter.FILTER_ACCEPT;
      }
    });
    var n;
    while ((n = w.nextNode())) {
      segs.push({ node: n, start: full.length, end: full.length + n.nodeValue.length });
      full += n.nodeValue;
    }
    return { segs: segs, full: full };
  }
  function locateInSegments(segs, pos, isEnd) {
    for (var i = 0; i < segs.length; i++) {
      var s = segs[i];
      if (isEnd ? (pos >= s.start && pos <= s.end) : (pos >= s.start && pos < s.end)) {
        return { segIndex: i, node: s.node, offset: pos - s.start };
      }
    }
    if (segs.length) {
      var last = segs[segs.length - 1];
      return { segIndex: segs.length - 1, node: last.node, offset: last.node.nodeValue.length };
    }
    return null;
  }
  function replaceDomMatch(m, rep) {
    if (m.owner && m.segs) {
      var a = locateInSegments(m.segs, m.start, false);
      var b = locateInSegments(m.segs, m.end, true);
      if (!a || !b) return false;
      if (a.node === b.node) {
        var v = a.node.nodeValue || '';
        a.node.nodeValue = v.slice(0, a.offset) + rep + v.slice(b.offset);
      } else {
        a.node.nodeValue = (a.node.nodeValue || '').slice(0, a.offset) + rep;
        for (var k = a.segIndex + 1; k < b.segIndex; k++) m.segs[k].node.nodeValue = '';
        b.node.nodeValue = (b.node.nodeValue || '').slice(b.offset);
      }
      return true;
    }
    if (m.node) {
      var nv = m.node.nodeValue || '';
      m.node.nodeValue = nv.slice(0, m.start) + rep + nv.slice(m.end);
      return true;
    }
    return false;
  }
  function rebuildSheetVisibleHighlights() {
    $$('#sheetTable .cell.cell-find-hit, #sheetTable .cell.cell-find-active').forEach(function (el) {
      el.classList.remove('cell-find-hit', 'cell-find-active');
    });
    var useCssHl = !!(window.CSS && CSS.highlights && window.Highlight);
    var hl = useCssHl ? new Highlight() : null;
    state.findMatches.forEach(function (m) {
      if (m.kind !== 'sheet') return;
      m.range = null;
      var cellEl = $('#sheetTable .cell[data-r="' + m.r + '"][data-c="' + m.c + '"]');
      if (!cellEl) return;
      cellEl.classList.add('cell-find-hit');
      var tn = cellEl.firstChild;
      if (useCssHl && tn && tn.nodeType === 3 && m.end <= tn.nodeValue.length) {
        try {
          var rng = document.createRange();
          rng.setStart(tn, m.start);
          rng.setEnd(tn, m.end);
          m.range = rng;
          hl.add(rng);
        } catch (e) { /* ignore */ }
      }
    });
    if (useCssHl && hl) {
      try { CSS.highlights.set('quickdoc-find', hl); } catch (e) { /* ignore */ }
    }
  }
  function runFind(term, preferOffset) {
    state.findTerm = term;
    state.findMatches = [];
    state.findIndex = 0;
    state.htmlFindTotal = 0;
    state.htmlFindIndex = 0;
    document.body.classList.toggle('qd-find', !!term);
    clearFindHighlights();

    if (state.parse && state.parse.kind === 'html' && !state.sourceMode) {
      if (!term) {
        postToHtmlFrame({ type: 'qd:find-clear' });
        updateFindCount();
        return;
      }
      postToHtmlFrame({ type: 'qd:find', term: term, caseSensitive: !!state.findCaseSensitive, index: 0 });
      return;
    }

    if (!term) { updateFindCount(); return; }

    var needle = state.findCaseSensitive ? term : term.toLowerCase();
    var ta = getActiveTextarea();
    if (ta) {
      var hay = state.findCaseSensitive ? ta.value : ta.value.toLowerCase();
      var from = 0, at;
      while ((at = hay.indexOf(needle, from)) >= 0) {
        state.findMatches.push({ kind: 'textarea', ta: ta, start: at, end: at + term.length });
        from = at + Math.max(1, term.length);
      }
      updateFindCount();
      if (state.findMatches.length) {
        var idx = 0;
        if (typeof preferOffset === 'number') {
          var found = state.findMatches.findIndex(function (m) { return m.start >= preferOffset; });
          idx = found >= 0 ? found : 0;
        }
        gotoMatch(idx, true);
      }
      return;
    }

    // SVG preview mode: search SVG XML/text content directly so count shows matches immediately
    if (isSvg() && !state.sourceMode && state.content) {
      var svgHay = state.findCaseSensitive ? state.content : state.content.toLowerCase();
      var sf = 0, sat;
      while ((sat = svgHay.indexOf(needle, sf)) >= 0) {
        state.findMatches.push({ kind: 'svg-source', start: sat, end: sat + term.length });
        sf = sat + Math.max(1, term.length);
      }
      updateFindCount();
      return;
    }

    // Spreadsheet: search full in-memory sheet (across >500 rows and >80 columns)
    if (state.parse && state.parse.kind === 'sheet' && state.sheets && state.sheets[state.currentSheet]) {
      var sheet = state.sheets[state.currentSheet];
      var sRows = sheet.rows || [];
      for (var sr = 0; sr < sRows.length; sr++) {
        var sRow = sRows[sr] || [];
        for (var sc = 0; sc < sRow.length; sc++) {
          var cellVal = String(sRow[sc] == null ? '' : sRow[sc]);
          if (!cellVal) continue;
          var cellHay = state.findCaseSensitive ? cellVal : cellVal.toLowerCase();
          var spos = 0, shit;
          while ((shit = cellHay.indexOf(needle, spos)) >= 0) {
            state.findMatches.push({
              kind: 'sheet', r: sr, c: sc,
              start: shit, end: shit + term.length, range: null
            });
            spos = shit + Math.max(1, term.length);
          }
        }
      }
      rebuildSheetVisibleHighlights();
      updateFindCount();
      if (state.findMatches.length) {
        var sIdx = typeof preferOffset === 'number'
          ? Math.min(preferOffset, state.findMatches.length - 1)
          : 0;
        gotoMatch(sIdx, true);
      }
      return;
    }

    var root = $('#doc');
    var restrictEditable = state.findReplaceOpen && state.parse &&
      (state.parse.kind === 'docx' || state.parse.kind === 'pptx');
    if (restrictEditable) {
      var sel = state.parse.kind === 'docx' ? '[data-block-id]' : '[data-item-id],[data-notes-id]';
      $$(sel, root).forEach(function (owner) {
        var info = collectOwnerTextSegments(owner);
        if (!info.full) return;
        var text = state.findCaseSensitive ? info.full : info.full.toLowerCase();
        var pos = 0, hit;
        while ((hit = text.indexOf(needle, pos)) >= 0) {
          var a = locateInSegments(info.segs, hit, false);
          var b = locateInSegments(info.segs, hit + term.length, true);
          if (a && b) {
            var r = document.createRange();
            r.setStart(a.node, a.offset);
            r.setEnd(b.node, b.offset);
            state.findMatches.push({
              kind: 'dom', range: r, owner: owner, segs: info.segs,
              start: hit, end: hit + term.length
            });
          }
          pos = hit + Math.max(1, term.length);
        }
      });
    } else {
      var walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, {
        acceptNode: function (n) {
          if (!n.nodeValue) return NodeFilter.FILTER_REJECT;
          var p = n.parentElement;
          if (!p || p.closest('script,style')) return NodeFilter.FILTER_REJECT;
          return NodeFilter.FILTER_ACCEPT;
        }
      });
      var node;
      while ((node = walker.nextNode())) {
        var text = state.findCaseSensitive ? node.nodeValue : node.nodeValue.toLowerCase();
        var pos = 0, hit;
        while ((hit = text.indexOf(needle, pos)) >= 0) {
          var r = document.createRange();
          r.setStart(node, hit); r.setEnd(node, hit + term.length);
          state.findMatches.push({ kind: 'dom', range: r, node: node, start: hit, end: hit + term.length });
          pos = hit + Math.max(1, term.length);
        }
      }
    }
    if (window.CSS && CSS.highlights && window.Highlight) {
      try {
        var hl = new Highlight();
        state.findMatches.forEach(function (m) { hl.add(m.range); });
        CSS.highlights.set('quickdoc-find', hl);
      } catch (e) { /* ignore */ }
    }
    updateFindCount();
    if (state.findMatches.length) {
      var targetIdx = typeof preferOffset === 'number'
        ? Math.min(preferOffset, state.findMatches.length - 1)
        : 0;
      gotoMatch(targetIdx, true);
    }
  }
  function updateFindCount() {
    var c = $('#findCount');
    if (!c) return;
    if (state.parse && state.parse.kind === 'html' && !state.sourceMode) {
      c.textContent = state.htmlFindTotal ? (state.htmlFindIndex + 1) + '/' + state.htmlFindTotal : '0/0';
      return;
    }
    c.textContent = state.findMatches.length ? (state.findIndex + 1) + '/' + state.findMatches.length : '0/0';
  }
  var measureCanvasCtx = null;
  function measureTextPx(text, font) {
    try {
      if (!measureCanvasCtx) {
        var cv = document.createElement('canvas');
        measureCanvasCtx = cv.getContext('2d');
      }
      if (measureCanvasCtx) {
        measureCanvasCtx.font = font || '13px Consolas, monospace';
        return measureCanvasCtx.measureText(text).width;
      }
    } catch (e) { /* ignore */ }
    return text.length * 7.8;
  }
  function scrollTextareaToOffset(ta, offset) {
    try {
      var before = ta.value.slice(0, offset);
      var lines = before.split('\n');
      var line = lines.length - 1;
      var linePrefix = (lines[lines.length - 1] || '').replace(/\t/g, '  ');
      var cs = getComputedStyle(ta);
      var lh = parseFloat(cs.lineHeight) || 20;
      var targetTop = Math.max(0, line * lh - ta.clientHeight * 0.4);
      ta.scrollTop = targetTop;
      var font = (cs.font && cs.font.trim()) ? cs.font : ((cs.fontSize || '13px') + ' ' + (cs.fontFamily || 'monospace'));
      var colPx = measureTextPx(linePrefix, font);
      var padLeft = parseFloat(cs.paddingLeft) || 24;
      var absX = padLeft + colPx;
      if (absX > ta.clientWidth * 0.75 || absX < ta.scrollLeft + 24 || absX > ta.scrollLeft + ta.clientWidth - 48) {
        ta.scrollLeft = Math.max(0, Math.round(absX - ta.clientWidth * 0.35));
      }
    } catch (e) { /* ignore */ }
  }
  function scrollRangeIntoScrollView(range, fallbackEl) {
    var sc = $('#scroll');
    if (!sc) return;
    var rect = range ? range.getBoundingClientRect() : null;
    if ((!rect || (!rect.width && !rect.height)) && fallbackEl) {
      rect = fallbackEl.getBoundingClientRect();
    }
    if (!rect || (!rect.width && !rect.height)) return;
    var scRect = sc.getBoundingClientRect();
    var targetTop = Math.max(0, sc.scrollTop + (rect.top - scRect.top) - sc.clientHeight * 0.38);
    var targetLeft = sc.scrollLeft;
    if (rect.left < scRect.left + 44 || rect.right > scRect.right - 20) {
      targetLeft = Math.max(0, sc.scrollLeft + (rect.left - scRect.left) - sc.clientWidth * 0.35);
    }
    try {
      sc.scrollTo({ top: targetTop, left: targetLeft, behavior: 'auto' });
    } catch (e) {
      sc.scrollTop = targetTop;
      sc.scrollLeft = targetLeft;
    }
  }
  function gotoMatch(i, keepInputFocus, explicitStep) {
    if (state.parse && state.parse.kind === 'html' && !state.sourceMode) {
      var delta = (typeof i === 'number' && i < state.findIndex) ? -1 : 1;
      postToHtmlFrame({ type: 'qd:find-step', delta: delta });
      return;
    }
    if (!state.findMatches.length) return;
    state.findIndex = (i + state.findMatches.length) % state.findMatches.length;
    var m = state.findMatches[state.findIndex];
    if (m.kind === 'svg-source') {
      if (explicitStep) {
        var targetStart = m.start;
        state.sourceMode = true;
        state.mode = 'edit';
        renderTopBar();
        syncModeButtons();
        renderImage();
        runFind(state.findTerm, targetStart);
        if (keepInputFocus && $('#findInput')) $('#findInput').focus();
        return;
      }
      updateFindCount();
      return;
    }
    if (m.kind === 'sheet') {
      var expanded = false;
      if (m.r >= (state.sheetRowLimit || 500)) {
        state.sheetRowLimit = m.r + 100;
        expanded = true;
      }
      if (m.c >= (state.sheetColLimit || 80)) {
        state.sheetColLimit = m.c + 20;
        expanded = true;
      }
      if (expanded) {
        renderSheet();
        rebuildSheetVisibleHighlights();
      }
      var cellEl = $('#sheetTable .cell[data-r="' + m.r + '"][data-c="' + m.c + '"]');
      $$('#sheetTable .cell.cell-find-active').forEach(function (el) { el.classList.remove('cell-find-active'); });
      if (cellEl) {
        setSheetSelection({ type: 'cell', r1: m.r, r2: m.r, c1: m.c, c2: m.c, anchorR: m.r, anchorC: m.c });
        cellEl.classList.add('cell-find-active');
        scrollRangeIntoScrollView(m.range, cellEl);
        if (m.range && window.CSS && CSS.highlights && window.Highlight) {
          try {
            var shActive = new Highlight();
            shActive.add(m.range);
            CSS.highlights.set('quickdoc-find-active', shActive);
          } catch (e) { /* ignore */ }
        } else {
          flashTarget(cellEl);
        }
      }
      updateFindCount();
      return;
    }
    if (m.kind === 'textarea') {
      try {
        var prevFocus = document.activeElement;
        m.ta.setSelectionRange(m.start, m.end);
        scrollTextareaToOffset(m.ta, m.start);
        renderTextareaFindBackdrop(m.ta, state.findMatches, state.findIndex);
        if (!keepInputFocus) m.ta.focus();
        else if (prevFocus && prevFocus.focus) prevFocus.focus();
      } catch (e) { /* ignore */ }
    } else {
      try {
        var el = m.range.startContainer.parentElement;
        var notesBody = el && el.closest('.notes-body.hidden');
        if (notesBody) {
          notesBody.classList.remove('hidden');
          var si = notesBody.getAttribute('data-notes-body');
          var nt = $('[data-notes-toggle="' + si + '"]');
          if (nt) nt.textContent = '▾ 演讲者备注';
        }
        scrollRangeIntoScrollView(m.range, el);
        if (window.CSS && CSS.highlights && window.Highlight) {
          var activeHl = new Highlight();
          activeHl.add(m.range);
          CSS.highlights.set('quickdoc-find-active', activeHl);
        }
      } catch (e) { /* ignore */ }
    }
    updateFindCount();
  }
  function replaceCurrent() {
    if (!state.findReplaceOpen || !isEditable()) return;
    if (!state.findTerm || !state.findMatches.length) {
      toast('没有可替换的匹配项');
      return;
    }
    var rep = $('#replaceInput').value;
    var curIdx = state.findIndex;
    var m = state.findMatches[curIdx];
    if (!m) return;

    if (m.kind === 'textarea') {
      var ta = m.ta;
      var v = ta.value;
      ta.value = v.slice(0, m.start) + rep + v.slice(m.end);
      state.content = applyTextEol(ta.value);
      markDirty();
      runFind(state.findTerm, m.start + rep.length);
      return;
    }

    if (m.kind === 'sheet') {
      var sheet = state.sheets && state.sheets[state.currentSheet];
      if (!sheet) return;
      while (sheet.rows.length <= m.r) sheet.rows.push([]);
      var oldCell = String(sheet.rows[m.r][m.c] == null ? '' : sheet.rows[m.r][m.c]);
      var newCell = oldCell.slice(0, m.start) + rep + oldCell.slice(m.end);
      sheet.rows[m.r][m.c] = newCell;
      state.sheetEdits.set(sheet.name + '\0' + m.r + '\0' + m.c, {
        sheet: sheet.name, r: m.r, c: m.c, value: newCell
      });
      var domCell = $('#sheetTable .cell[data-r="' + m.r + '"][data-c="' + m.c + '"]');
      if (domCell) domCell.textContent = newCell;
      markDirty();
      runFind(state.findTerm, curIdx);
      return;
    }

    var owner = m.owner || editableOwnerForNode(m.node);
    if (!owner || !replaceDomMatch(m, rep)) {
      toast('该位置不支持替换');
      return;
    }
    syncEditedDomOwner(owner);
    markDirty();
    runFind(state.findTerm, curIdx);
  }
  function replaceAllMatches() {
    if (!state.findReplaceOpen || !isEditable()) return;
    if (!state.findTerm || !state.findMatches.length) {
      toast('没有可替换的匹配项');
      return;
    }
    var rep = $('#replaceInput').value;
    var count = state.findMatches.length;
    var first = state.findMatches[0];

    if (first.kind === 'textarea') {
      var ta = first.ta;
      var flags = state.findCaseSensitive ? 'g' : 'gi';
      var re = new RegExp(escapeRegExp(state.findTerm), flags);
      ta.value = ta.value.replace(re, function () { return rep; });
      state.content = applyTextEol(ta.value);
      markDirty();
      toast('已替换 ' + count + ' 处');
      runFind(state.findTerm);
      return;
    }

    if (first.kind === 'sheet') {
      var sheet2 = state.sheets && state.sheets[state.currentSheet];
      if (!sheet2) return;
      var sFlags = state.findCaseSensitive ? 'g' : 'gi';
      var sRe = new RegExp(escapeRegExp(state.findTerm), sFlags);
      var touchedCells = new Set();
      state.findMatches.forEach(function (m) { touchedCells.add(m.r + '_' + m.c); });
      touchedCells.forEach(function (rc) {
        var parts = rc.split('_');
        var r = +parts[0], c = +parts[1];
        var oldVal = String((sheet2.rows[r] && sheet2.rows[r][c]) || '');
        var nextVal = oldVal.replace(sRe, function () { return rep; });
        sheet2.rows[r][c] = nextVal;
        state.sheetEdits.set(sheet2.name + '\0' + r + '\0' + c, {
          sheet: sheet2.name, r: r, c: c, value: nextVal
        });
        var dc = $('#sheetTable .cell[data-r="' + r + '"][data-c="' + c + '"]');
        if (dc) dc.textContent = nextVal;
      });
      markDirty();
      toast('已替换 ' + count + ' 处');
      runFind(state.findTerm);
      return;
    }

    var touched = new Set();
    var replaced = 0;
    for (var i = state.findMatches.length - 1; i >= 0; i--) {
      var m = state.findMatches[i];
      var owner = m.owner || editableOwnerForNode(m.node);
      if (!owner) continue;
      if (!replaceDomMatch(m, rep)) continue;
      touched.add(owner);
      replaced += 1;
    }
    touched.forEach(syncEditedDomOwner);
    if (replaced > 0) {
      markDirty();
      toast('已替换 ' + replaced + ' 处');
    } else {
      toast('没有可替换的匹配项');
    }
    runFind(state.findTerm);
  }

  // ------------------------------------------------------------------
  // quick switcher
  // ------------------------------------------------------------------
  function openSwitcher() {
    var s = $('#switcher');
    s.classList.remove('hidden');
    state.switchItems = state.recent.slice(0, 8);
    state.switchIndex = 0;
    $('#switchInput').value = '';
    renderSwitchList('');
    $('#switchInput').focus();
  }
  function closeSwitcher() { $('#switcher').classList.add('hidden'); }
  function renderSwitchList(filter) {
    var f = (filter || '').toLowerCase();
    var items = state.switchItems.filter(function (x) {
      return !f || (x.name || '').toLowerCase().indexOf(f) >= 0 || (x.path || '').toLowerCase().indexOf(f) >= 0;
    });
    $('#switchList').innerHTML = items.length ? items.map(function (x, i) {
      return '<button class="switch-item' + (i === state.switchIndex ? ' sel' : '') + '" data-open="' + esc(x.path) + '">' +
        '<span class="sn">' + esc(kindIcon(x.kind)) + ' ' + esc(x.name) + '</span>' +
        '<span class="sp">' + esc(x.path) + '</span></button>';
    }).join('') : '<div class="menu-item" style="color:var(--muted)">没有匹配的文件</div>';
  }
  function switchMove(d) {
    var n = $$('#switchList .switch-item').length;
    if (!n) return;
    state.switchIndex = (state.switchIndex + d + n) % n;
    $$('#switchList .switch-item').forEach(function (b, i) { b.classList.toggle('sel', i === state.switchIndex); });
    var sel = $('#switchList .switch-item.sel');
    if (sel) sel.scrollIntoView({ block: 'nearest' });
  }
  function switchConfirm() {
    var b = $('#switchList .switch-item.sel') || $('#switchList .switch-item');
    if (b) { var p = b.getAttribute('data-open'); closeSwitcher(); openFile(p); }
  }

  // ------------------------------------------------------------------
  // hot reload (zero persistent HTTP/1.1 connections: visibility & layout-aware stat polling)
  // ------------------------------------------------------------------
  function isPaneVisible() {
    if (document.hidden) return false;
    var root = document.documentElement;
    if (!root) return false;
    return root.offsetWidth > 0 && root.offsetHeight > 0;
  }
  function stopFileWatch() {
    state.watchSeq++;
    clearTimeout(state.watchTimer);
    state.watchTimer = 0;
    state.watchInFlight = false;
  }
  function scheduleFileWatch(delayMs) {
    clearTimeout(state.watchTimer);
    if (!state.path) return;
    if (!isPaneVisible()) {
      state.watchTimer = 0;
      return;
    }
    var seq = state.watchSeq;
    state.watchTimer = setTimeout(function () {
      if (seq !== state.watchSeq) return;
      checkFileChanged(seq);
    }, delayMs == null ? 1800 : delayMs);
  }
  function checkFileChanged(seq) {
    if (seq !== state.watchSeq || !state.path || !isPaneVisible()) {
      state.watchTimer = 0;
      return;
    }
    if (state.watchInFlight) {
      scheduleFileWatch(1800);
      return;
    }
    var targetPath = state.path;
    state.watchInFlight = true;
    apiGet('/api/file/stat?path=' + encodeURIComponent(targetPath), 4000)
      .then(function (d) {
        if (seq !== state.watchSeq || state.path !== targetPath) return;
        if (d && !d.selfSaved && d.mtimeMs && state.baseMtimeMs && Math.abs(d.mtimeMs - state.baseMtimeMs) > 1) {
          if (state.dirty) {
            showNotice('文件已被外部修改，当前改动尚未保存', {
              label: '重新加载',
              onAction: function () { hideNotice(); state.dirty = false; reloadFile(); }
            });
          } else {
            hideNotice();
            reloadFile();
            return;
          }
        }
      })
      .catch(function () { /* transient network/stat failure; retry next tick */ })
      .finally(function () {
        if (seq !== state.watchSeq) return;
        state.watchInFlight = false;
        scheduleFileWatch(1800);
      });
  }
  function startFileWatch() {
    stopFileWatch();
    if (!state.path) return;
    scheduleFileWatch(1800);
  }
  function wakeFileWatch() {
    if (!state.path || !isPaneVisible()) return;
    if (!state.watchTimer && !state.watchInFlight) {
      checkFileChanged(state.watchSeq);
    }
  }

  // ------------------------------------------------------------------
  // zoom
  // ------------------------------------------------------------------
  function syncZoomBadge() {
    var z = $('#tbZoom');
    if (z) {
      z.textContent = Math.round(state.zoom * 100) + '%';
    } else if (Math.abs(state.zoom - 1) > 0.001) {
      renderTopBar();
    }
  }
  function applyZoom() {
    syncZoomBadge();
    var kind = state.parse ? state.parse.kind : '';
    if (isPdfViewActive() && state.pdfDoc && state.pdfContainer) {
      $('#doc').style.zoom = '1';
      state.appliedDocZoom = 1;
      var pos = getCurrentPdfPosition();
      renderPdfPages(state.pdfContainer, state.pdfDoc).then(function () {
        if (state.pdfDoc && state.pdfPages.length) {
          jumpToPdfPage(pos.pdfPage, { offsetY: pos.pdfOffsetY || 0, instant: true, flash: false });
        }
      });
      return;
    }
    if (kind === 'docx') {
      fitDocxPages($('.docx-body'), true);
      return;
    }
    if (kind === 'image' && !state.sourceMode) {
      applyImageTransform();
      return;
    }
    if (kind === 'html' && !state.sourceMode) {
      $('#doc').style.zoom = '1';
      state.appliedDocZoom = 1;
      postToHtmlFrame({ type: 'qd:set-zoom', zoom: state.zoom });
      return;
    }
    var sc = $('#scroll');
    var prevZoom = state.appliedDocZoom || 1;
    var anchorY = sc ? (sc.scrollTop + sc.clientHeight * 0.25) : 0;
    $('#doc').style.zoom = String(state.zoom);
    state.appliedDocZoom = state.zoom;
    if (sc && prevZoom > 0 && Math.abs(state.zoom - prevZoom) > 0.001) {
      sc.scrollTop = Math.max(0, Math.round(anchorY * (state.zoom / prevZoom) - sc.clientHeight * 0.25));
    }
  }
  async function switchVariant(nextVariant) {
    if (!state.parse || !VARIED_KINDS[state.parse.kind]) return;
    state.variant = nextVariant;
    state.mode = 'preview';
    state.sourceMode = false;
    if (nextVariant !== 'office-pdf') {
      clearPdfState();
    }
    $('#doc').style.zoom = '1';
    state.appliedDocZoom = 1;
    renderTopBar();
    syncModeButtons();
    await renderDoc();
    renderTopBar();
    buildDrawer();
    if (Math.abs(state.zoom - 1) > 0.001 && !isPdfViewActive() && state.parse.kind !== 'docx') {
      $('#doc').style.zoom = String(state.zoom);
      state.appliedDocZoom = state.zoom;
    }
    refreshActiveFind();
  }

  // ------------------------------------------------------------------
  // events
  // ------------------------------------------------------------------
  function initEvents() {
    document.addEventListener('click', function (e) {
      var t = e.target;
      // menus / outside
      var inVariant = t.closest('#tbVariantMenu'), inFile = t.closest('#tbFileMenu');
      var inUpdate = t.closest('#tbUpdatePanel'), onUpdateBtn = t.closest('#tbUpdateBtn');
      if (!inVariant) $('#tbVariantMenu').classList.add('hidden');
      if (!inFile) $('#tbFileMenu').classList.add('hidden');
      if (!inUpdate && !onUpdateBtn) closeUpdatePanel();
      if (inVariant) {
        var v = t.closest('[data-variant]');
        if (v) {
          closeMenus();
          switchVariant(v.getAttribute('data-variant'));
        }
        return;
      }
      if (inFile) {
        var o = t.closest('[data-open]');
        if (o) { closeMenus(); openFile(o.getAttribute('data-open')); return; }
        if (t.closest('#fileMenuSwitch')) { closeMenus(); openSwitcher(); }
        return;
      }
      if (onUpdateBtn) {
        e.stopPropagation();
        $('#tbVariantMenu').classList.add('hidden');
        $('#tbFileMenu').classList.add('hidden');
        state.updatePanelOpen = !state.updatePanelOpen;
        renderUpdatePanel();
        return;
      }
      if (inUpdate) {
        if (t.closest('#updClose') || t.closest('#updCloseLater')) { closeUpdatePanel(); return; }
        if (t.closest('#updInstall')) { triggerInstallUpdate(); return; }
        if (t.closest('#updRemind')) { triggerRemindLater(); return; }
        if (t.closest('#updDismiss')) { triggerDismissUpdate(); return; }
        if (t.closest('#updRestart')) { triggerRestartAfterUpdate(); return; }
        var relBtn = t.closest('#updOpenRelease');
        if (relBtn) { openReleasePage(relBtn.getAttribute('data-release-url')); return; }
        return;
      }
      if (t.closest('#emptyCheckUpdate')) { triggerCheckUpdate(true); return; }

      if (t.closest('#tbBack')) { navGoBack(); return; }
      if (t.closest('#tbFwd')) { navGoForward(); return; }
      if (t.closest('#tbFile')) { e.stopPropagation(); closeMenus(); toggleFileMenu(); return; }
      if (t.closest('#btnPreview')) {
        var canVary = !!(state.parse && VARIED_KINDS[state.parse.kind]);
        if (t.closest('.caret') || (canVary && state.mode === 'preview' && !state.sourceMode)) {
          e.stopPropagation();
          $('#tbFileMenu').classList.add('hidden');
          toggleVariantMenu();
        } else {
          state.sourceMode = false; state.mode = 'preview';
          renderTopBar();
          syncModeButtons();
          var afterPrev = function () { buildDrawer(); refreshActiveFind(); };
          if (state.parse && VARIED_KINDS[state.parse.kind]) Promise.resolve(renderDoc()).then(afterPrev);
          else if (state.parse && state.parse.kind === 'code') { renderCode(); refreshActiveFind(); }
          else if (state.parse && state.parse.kind === 'markdown') { syncMdBlocksFromContent(); Promise.resolve(renderMarkdown()).then(afterPrev); }
          else if (state.parse && (state.parse.kind === 'html' || isSvg())) { Promise.resolve(renderDoc()).then(refreshActiveFind); }
        }
        return;
      }
      if (t.closest('#btnEdit')) {
        if (state.parse && state.parse.kind === 'markdown') {
          state.sourceMode = true; state.mode = 'edit';
          syncModeButtons();
          Promise.resolve(renderMarkdown()).then(refreshActiveFind);
          return;
        }
        state.sourceMode = false;
        if (state.parse && state.parse.kind === 'sheet') { state.mode = 'edit'; syncModeButtons(); }
        else if (state.parse && VARIED_KINDS[state.parse.kind] && state.variant === 'office-pdf') {
          switchVariant('fast').then(function () { enterEdit(); refreshActiveFind(); });
        }
        else { enterEdit(); refreshActiveFind(); }
        return;
      }
      if (t.closest('#btnSource')) {
        state.sourceMode = true; state.mode = 'edit';
        renderTopBar();
        syncModeButtons();
        Promise.resolve(renderDoc()).then(refreshActiveFind);
        return;
      }
      if (t.closest('#tbSave')) { onSaveClick(); return; }

      var tool = t.closest('[data-tool]');
      if (tool) {
        var which = tool.getAttribute('data-tool');
        if (which === 'external' && state.path) {
          toast('正在用系统默认应用打开…');
          apiPost('/api/file/open-external', { path: state.path })
            .then(function () { toast('已用系统默认应用打开'); })
            .catch(function (err) { toast('打开失败：' + ((err && err.message) || '未知错误')); });
        } else if (which === 'rotate') {
          state.rotate = (state.rotate + 90) % 360; applyImageTransform();
        } else if (which === 'bg') {
          state.bgIndex = (state.bgIndex + 1) % 3; applyImageBg();
        }
        return;
      }

      if (t.closest('#errRetry') && state.path) { openFile(state.path); return; }
      if (t.closest('#sheetLoadMore')) { state.sheetRowLimit += 1000; renderSheet(); refreshActiveFind(); return; }
      if (t.closest('#sheetLoadMoreCols')) { state.sheetColLimit += 40; renderSheet(); refreshActiveFind(); return; }
      if (t.closest('#quotePill')) { triggerQuote(e); return; }
      var qDel = t.closest('[data-quote-del]');
      if (qDel) { removeQuoteItem(+qDel.getAttribute('data-quote-del')); return; }
      if (t.closest('#quoteClear')) { clearQuoteItems(); return; }
      if (t.closest('#quoteSend')) { sendQuotesToChat(); return; }
      if (t.closest('#drawerHandle')) { toggleDrawer(); return; }
      if (t.closest('#drawerClose')) { closeDrawer(); return; }
      var di = t.closest('[data-outline-i]');
      if (di) { drawerJump(+di.getAttribute('data-outline-i')); return; }

      var nt = t.closest('[data-notes-toggle]');
      if (nt) {
        var si = nt.getAttribute('data-notes-toggle');
        var body = $('[data-notes-body="' + si + '"]');
        if (body) {
          body.classList.toggle('hidden');
          nt.textContent = body.classList.contains('hidden') ? '＋ 演讲者备注' : '▾ 演讲者备注';
        }
        return;
      }
      var pptAct = t.closest('[data-ppt-act]');
      if (pptAct) { runPptAction(pptAct.getAttribute('data-ppt-act')); return; }
      var pptCardAct = t.closest('[data-ppt-card-act]');
      if (pptCardAct) { runPptAction(pptCardAct.getAttribute('data-ppt-card-act'), +pptCardAct.getAttribute('data-slide-pos')); return; }
      var pptDelItem = t.closest('[data-ppt-del-item]');
      if (pptDelItem) {
        var delId = pptDelItem.getAttribute('data-ppt-del-item');
        var sPos = +pptDelItem.getAttribute('data-slide-pos');
        var iPos = +pptDelItem.getAttribute('data-item-pos');
        if (delId && state.parse && state.parse.slides && state.parse.slides[sPos]) {
          state.pptOps.push({ type: 'delete-item', id: delId });
          state.parse.slides[sPos].items.splice(iPos, 1);
          markDirty();
          renderPptx();
        }
        return;
      }
      var slideCard = t.closest('.slide-card[data-slide-index]');
      if (slideCard && state.parse && state.parse.kind === 'pptx') {
        setActivePptSlide(+slideCard.getAttribute('data-slide-index'));
      }
      var st = t.closest('[data-sheet]');
      if (st) {
        state.currentSheet = +st.getAttribute('data-sheet');
        state.sheetSel = null;
        closeSheetFilterPop();
        renderSheet(); renderSheetBar(); return;
      }
      if (t.closest('#sheetAddBtn') && state.sheets) {
        var idxN = state.sheets.length + 1;
        var baseN = 'Sheet' + idxN;
        while (state.sheets.some(function (x) { return x.name === baseN; })) baseN = 'Sheet' + (++idxN);
        state.sheets.push({ name: baseN, rows: [['', '', ''], ['', '', '']] });
        state.sheetLinks.push({});
        state.sheetFormulas.push({});
        state.sheetOps.push({ type: 'add-sheet', name: baseN });
        state.currentSheet = state.sheets.length - 1;
        state.sheetSel = null;
        markDirty();
        renderSheet(); renderSheetBar();
        toast('已新建工作表 ' + baseN);
        return;
      }
      var stDel = t.closest('[data-sheet-del]');
      if (stDel && state.sheets && state.sheets.length > 1) {
        var delSi = +stDel.getAttribute('data-sheet-del');
        var delName = state.sheets[delSi] && state.sheets[delSi].name;
        if (delName) {
          state.sheetOps.push({ type: 'delete-sheet', name: delName });
          state.sheets.splice(delSi, 1);
          state.sheetLinks.splice(delSi, 1);
          state.sheetFormulas.splice(delSi, 1);
          state.currentSheet = Math.max(0, Math.min(state.currentSheet, state.sheets.length - 1));
          state.sheetSel = null;
          markDirty();
          renderSheet(); renderSheetBar();
          toast('已删除工作表 ' + delName);
        }
        return;
      }
      var sheetAct = t.closest('[data-sheet-act]');
      if (sheetAct) {
        var actName = sheetAct.getAttribute('data-sheet-act');
        if (actName === 'open-filter') {
          var s0 = state.sheets && state.sheets[state.currentSheet];
          var curS = s0 ? normalizeSheetSel(s0) : { anchorC: 0 };
          openSheetFilterPopover(curS.anchorC, sheetAct);
        } else {
          runSheetAction(actName);
        }
        return;
      }
      var colFlt = t.closest('[data-col-filter]');
      if (colFlt) {
        openSheetFilterPopover(+colFlt.getAttribute('data-col-filter'), colFlt);
        return;
      }
      if (!t.closest('#sheetFilterPop') && $('#sheetFilterPop')) closeSheetFilterPop();
      if (t.closest('[data-open]')) { openFile(t.closest('[data-open]').getAttribute('data-open')); return; }
      if (t.closest('#pathOpen')) { doPathOpen(); return; }
      if (t.closest('#findClose')) { closeFind(); return; }
      if (t.closest('#findNext')) { gotoMatch(state.findIndex + 1, true, true); return; }
      if (t.closest('#findPrev')) { gotoMatch(state.findIndex - 1, true, true); return; }
      if (t.closest('#findCase')) {
        state.findCaseSensitive = !state.findCaseSensitive;
        $('#findCase').classList.toggle('active', state.findCaseSensitive);
        runFind($('#findInput').value);
        return;
      }
      if (t.closest('#replaceOne')) { replaceCurrent(); return; }
      if (t.closest('#replaceAll')) { replaceAllMatches(); return; }
      if (t.closest('#switcher') && !t.closest('.switcher-box')) closeSwitcher();
      var sw = t.closest('.switch-item');
      if (sw) { var sp = sw.getAttribute('data-open'); closeSwitcher(); openFile(sp); }
    });

    $('#quotePill').addEventListener('mousedown', triggerQuote);
    var qInput = $('#quoteInput');
    if (qInput) {
      qInput.addEventListener('input', resizeQuoteInput);
      qInput.addEventListener('keydown', function (e) {
        if (e.isComposing || e.keyCode === 229) return;
        if (e.key === 'Enter' && !e.shiftKey) {
          e.preventDefault();
          sendQuotesToChat();
        } else if (e.key === 'Escape') {
          e.stopPropagation();
          qInput.blur();
        }
      });
    }
    $('#doc').addEventListener('click', function (e) {
      var jumpEl = e.target && e.target.closest ? e.target.closest('[data-qd-jump], a[href]') : null;
      if (!jumpEl || !$('#doc').contains(jumpEl)) return;
      // Always block raw <a> navigation inside sidecar iframe so plain clicks never hijack QuickDoc
      if (jumpEl.tagName === 'A' || jumpEl.closest('a[href]')) e.preventDefault();
      // Never jump while selecting text
      var sel = window.getSelection();
      if (sel && !sel.isCollapsed && (sel.toString() || '').trim()) return;
      // Strict Ctrl+Click (Cmd+Click on macOS) for ALL jumps to prevent accidental triggers & preserve editing
      if (!(e.ctrlKey || e.metaKey)) {
        if (state.mode !== 'edit') {
          var isMac = /mac/i.test(navigator.platform || '');
          toast('按住 ' + (isMac ? 'Cmd' : 'Ctrl') + ' + 点击可跳转链接');
        }
        return;
      }
      e.preventDefault();
      e.stopPropagation();
      executeJump(jumpEl);
    });
    $('#doc').addEventListener('mouseover', function (e) {
      if (state.mode === 'edit' && !(e.ctrlKey || e.metaKey)) { hideLinkTip(); return; }
      var jumpEl = e.target && e.target.closest ? e.target.closest('[data-qd-jump], a[href]') : null;
      if (!jumpEl || !$('#doc').contains(jumpEl)) {
        if (state.tipTarget) hideLinkTip();
        return;
      }
      if (state.tipTarget !== jumpEl) {
        state.tipTarget = jumpEl;
        showLinkTip(jumpEl, e.clientX, e.clientY);
        // Lazy-enrich PDF smart citation tooltip with reference text preview on hover
        if (jumpEl.getAttribute('data-qd-jump') === 'pdf-ref' && !jumpEl.getAttribute('data-qd-preview')) {
          var refNo = jumpEl.getAttribute('data-qd-target');
          ensurePdfRefsIndex().then(function (map) {
            var hit = map && map.get(String(refNo));
            if (hit) {
              jumpEl.setAttribute('data-qd-preview', hit.text);
              jumpEl.setAttribute('data-qd-label', '跳至第 ' + hit.pageNum + ' 页 · 参考文献 [' + refNo + ']');
              if (state.tipTarget === jumpEl) showLinkTip(jumpEl, e.clientX, e.clientY);
            }
          });
        }
      }
    });
    $('#doc').addEventListener('mousemove', function (e) {
      if (!state.tipTarget) return;
      var jumpEl = e.target && e.target.closest ? e.target.closest('[data-qd-jump], a[href]') : null;
      if (jumpEl !== state.tipTarget) {
        if (jumpEl && $('#doc').contains(jumpEl) && state.mode !== 'edit') {
          state.tipTarget = jumpEl;
          showLinkTip(jumpEl, e.clientX, e.clientY);
        } else {
          hideLinkTip();
        }
        return;
      }
      positionLinkTip(e.clientX, e.clientY);
    });
    $('#doc').addEventListener('mouseleave', hideLinkTip);
    $('#sheetbar').addEventListener('dblclick', function (e) {
      var tab = e.target.closest('.sheet-tab[data-sheet]');
      if (!tab || !isEditable() || !state.meta || !/\.xlsx$/i.test(state.meta.name || '')) return;
      var si = +tab.getAttribute('data-sheet');
      var cur = state.sheets && state.sheets[si];
      if (!cur) return;
      var nextName = window.prompt('重命名工作表：', cur.name);
      if (!nextName) return;
      nextName = nextName.trim().slice(0, 31).replace(/[\\/*?:[\]]/g, '_');
      if (!nextName || nextName === cur.name) return;
      if (state.sheets.some(function (x, i) { return i !== si && x.name === nextName; })) {
        toast('已存在同名工作表'); return;
      }
      state.sheetOps.push({ type: 'rename-sheet', from: cur.name, to: nextName });
      cur.name = nextName;
      markDirty();
      renderSheetBar();
      toast('已重命名为 ' + nextName);
    });
    $('#doc').addEventListener('mousedown', function (e) {
      if (e.button !== 0 || !state.parse || state.parse.kind !== 'sheet') return;
      var sheet = state.sheets && state.sheets[state.currentSheet];
      if (!sheet) return;
      if (e.target.closest('[data-col-filter]') || e.target.closest('.sheet-toolbar') || e.target.closest('textarea,input')) return;
      var rows = sheet.rows || [];
      var maxR = Math.max(0, rows.length - 1);
      var maxC = Math.max(0, getSheetMaxCols(sheet) - 1);
      var allTh = e.target.closest('#sheetTable th.sheet-all');
      if (allTh) {
        setSheetSelection({ type: 'all', r1: 0, r2: maxR, c1: 0, c2: maxC, anchorR: 0, anchorC: 0 });
        return;
      }
      var colTh = e.target.closest('#sheetTable thead th[data-col]');
      if (colTh) {
        var col = +colTh.getAttribute('data-col');
        if (e.shiftKey && state.sheetSel) {
          setSheetSelection({ type: 'col', r1: 0, r2: maxR, c1: state.sheetSel.anchorC, c2: col, anchorR: 0, anchorC: state.sheetSel.anchorC });
        } else {
          setSheetSelection({ type: 'col', r1: 0, r2: maxR, c1: col, c2: col, anchorR: 0, anchorC: col });
        }
        return;
      }
      var rowTd = e.target.closest('#sheetTable td.rownum[data-row]');
      if (rowTd) {
        var row = +rowTd.getAttribute('data-row');
        if (e.shiftKey && state.sheetSel) {
          setSheetSelection({ type: 'row', r1: state.sheetSel.anchorR, r2: row, c1: 0, c2: maxC, anchorR: state.sheetSel.anchorR, anchorC: 0 });
        } else {
          setSheetSelection({ type: 'row', r1: row, r2: row, c1: 0, c2: maxC, anchorR: row, anchorC: 0 });
        }
        return;
      }
      var cellEl = e.target.closest('#sheetTable .cell[data-r][data-c]');
      if (cellEl) {
        var r = +cellEl.getAttribute('data-r'), c = +cellEl.getAttribute('data-c');
        if (e.shiftKey && state.sheetSel) {
          setSheetSelection({ type: 'cell', r1: state.sheetSel.anchorR, r2: r, c1: state.sheetSel.anchorC, c2: c, anchorR: state.sheetSel.anchorR, anchorC: state.sheetSel.anchorC });
        } else {
          setSheetSelection({ type: 'cell', r1: r, r2: r, c1: c, c2: c, anchorR: r, anchorC: c });
          state.sheetDragging = true;
        }
      }
    });
    $('#doc').addEventListener('mouseover', function (e) {
      if (!state.sheetDragging || !state.sheetSel || !state.parse || state.parse.kind !== 'sheet') return;
      var cellEl = e.target.closest('#sheetTable .cell[data-r][data-c]');
      if (!cellEl) return;
      var r = +cellEl.getAttribute('data-r'), c = +cellEl.getAttribute('data-c');
      setSheetSelection({
        type: 'cell',
        r1: state.sheetSel.anchorR, r2: r,
        c1: state.sheetSel.anchorC, c2: c,
        anchorR: state.sheetSel.anchorR, anchorC: state.sheetSel.anchorC
      });
    });
    document.addEventListener('mouseup', function () { state.sheetDragging = false; });
    $('#doc').addEventListener('dblclick', onDocDblClick);
    $('#doc').addEventListener('input', onDocInput);
    $('#findInput').addEventListener('input', function () { runFind(this.value); });
    $('#findInput').addEventListener('keydown', function (e) {
      if (e.key === 'Enter') {
        e.preventDefault();
        gotoMatch(state.findIndex + (e.shiftKey ? -1 : 1), true, true);
      }
    });
    $('#replaceInput').addEventListener('keydown', function (e) {
      if (e.key === 'Enter' && (e.ctrlKey || e.metaKey) && e.altKey) {
        e.preventDefault();
        replaceAllMatches();
      } else if (e.key === 'Enter') {
        e.preventDefault();
        replaceCurrent();
      }
    });
    $('#switchInput').addEventListener('input', function () { state.switchIndex = 0; renderSwitchList(this.value); });
    $('#pathInput').addEventListener('keydown', function (e) { if (e.key === 'Enter') doPathOpen(); });
    $('#switchInput').addEventListener('keydown', function (e) {
      if (e.key === 'ArrowDown') { e.preventDefault(); switchMove(1); }
      else if (e.key === 'ArrowUp') { e.preventDefault(); switchMove(-1); }
      else if (e.key === 'Enter') { e.preventDefault(); switchConfirm(); }
      else if (e.key === 'Escape') { e.preventDefault(); closeSwitcher(); }
    });

    document.addEventListener('keydown', function (e) {
      var mod = e.ctrlKey || e.metaKey;
      if (e.altKey && !mod && !e.shiftKey) {
        if (e.key === 'ArrowLeft') { e.preventDefault(); navGoBack(); return; }
        if (e.key === 'ArrowRight') { e.preventDefault(); navGoForward(); return; }
      }
      if (!mod && e.key === 'Escape') {
        if (state.updatePanelOpen) { closeUpdatePanel(); return; }
        if ($('#sheetFilterPop')) { closeSheetFilterPop(); return; }
        if (!$('#switcher').classList.contains('hidden')) { closeSwitcher(); return; }
        if (!$('#findbar').classList.contains('hidden')) { closeFind(); return; }
        if (state.drawerOpen) { closeDrawer(); return; }
        if (state.mode === 'edit') { exitEdit(); return; }
        hideQuote(); closeMenus();
        return;
      }
      // Spreadsheet keyboard navigation, Enter edit, Delete clear, Ctrl+C copy
      if (state.parse && state.parse.kind === 'sheet' && state.sheets && state.sheets[state.currentSheet]) {
        var ae = document.activeElement;
        var inInput = ae && (ae.tagName === 'INPUT' || ae.tagName === 'TEXTAREA' || ae.isContentEditable);
        if (!inInput) {
          if (mod && e.key.toLowerCase() === 'c' && !(window.getSelection && window.getSelection().toString())) {
            e.preventDefault();
            runSheetAction('copy');
            return;
          }
          if (!mod && (e.key === 'ArrowUp' || e.key === 'ArrowDown' || e.key === 'ArrowLeft' || e.key === 'ArrowRight' || e.key === 'Tab')) {
            e.preventDefault();
            var curSheet = state.sheets[state.currentSheet];
            var curS = normalizeSheetSel(curSheet);
            var dr = e.key === 'ArrowUp' ? -1 : (e.key === 'ArrowDown' ? 1 : 0);
            var dc = (e.key === 'ArrowLeft' || (e.key === 'Tab' && e.shiftKey)) ? -1 : ((e.key === 'ArrowRight' || (e.key === 'Tab' && !e.shiftKey)) ? 1 : 0);
            var maxR = Math.max(0, curSheet.rows.length - 1);
            var maxC = Math.max(0, getSheetMaxCols(curSheet) - 1);
            var nr = Math.max(0, Math.min(maxR, (e.shiftKey ? curS.r2 : curS.anchorR) + dr));
            var nc = Math.max(0, Math.min(maxC, (e.shiftKey ? curS.c2 : curS.anchorC) + dc));
            if (e.shiftKey && e.key !== 'Tab') {
              setSheetSelection({ type: 'cell', r1: curS.anchorR, r2: nr, c1: curS.anchorC, c2: nc, anchorR: curS.anchorR, anchorC: curS.anchorC });
            } else {
              setSheetSelection({ type: 'cell', r1: nr, r2: nr, c1: nc, c2: nc, anchorR: nr, anchorC: nc });
            }
            var targetCell = $('#sheetTable .cell[data-r="' + nr + '"][data-c="' + nc + '"]');
            if (targetCell) targetCell.scrollIntoView({ block: 'nearest', inline: 'nearest' });
            return;
          }
          if (!mod && e.key === 'Enter' && isEditable()) {
            var sNow = normalizeSheetSel(state.sheets[state.currentSheet]);
            var activeCell = $('#sheetTable .cell[data-r="' + sNow.anchorR + '"][data-c="' + sNow.anchorC + '"]');
            if (activeCell) { e.preventDefault(); inlineEditCell(activeCell); return; }
          }
          if (!mod && (e.key === 'Delete' || e.key === 'Backspace') && isEditable()) {
            e.preventDefault();
            runSheetAction('clear-cells');
            return;
          }
        }
      }
      if (!mod) return;
      var k = e.key.toLowerCase();
      if (k === 's') { e.preventDefault(); onSaveClick(); }
      else if (k === 'f') {
        e.preventDefault();
        if (!$('#findbar').classList.contains('hidden') && !state.findReplaceOpen && document.activeElement === $('#findInput')) {
          closeFind();
        } else {
          openFind(false);
        }
      } else if (k === 'h') {
        e.preventDefault();
        if (!$('#findbar').classList.contains('hidden') && state.findReplaceOpen && document.activeElement === $('#replaceInput')) {
          closeFind();
        } else {
          openFind(true);
        }
      } else if (k === 'p') {
        e.preventDefault();
        if ($('#switcher').classList.contains('hidden')) openSwitcher(); else closeSwitcher();
      } else if (k === 'o') {
        e.preventDefault(); toggleDrawer();
      }
    });

    document.addEventListener('wheel', function (e) {
      if (!(e.ctrlKey || e.metaKey) || !state.meta) return;
      e.preventDefault();
      var d = e.deltaY > 0 ? -0.1 : 0.1;
      state.zoom = Math.max(0.5, Math.min(3, +(state.zoom + d).toFixed(2)));
      applyZoom();
    }, { passive: false });

    document.addEventListener('selectionchange', function () {
      clearTimeout(state.selectionTimer);
      state.selectionTimer = setTimeout(onSelectionChange, 30);
    });
    document.addEventListener('mouseup', function () { setTimeout(onSelectionChange, 0); });
    $('#scroll').addEventListener('scroll', function () {
      hideQuote();
      hideLinkTip();
      updatePdfPageIndicator();
      updateSlidePageIndicator();
    }, { passive: true });

    // drag & drop
    var dz = 0;
    function hasDragFiles(e) {
      var dt = e && e.dataTransfer;
      if (!dt) return false;
      if (dt.files && dt.files.length) return true;
      if (dt.types && Array.prototype.indexOf.call(dt.types, 'Files') >= 0) return true;
      return false;
    }
    function extractDroppedPath(e, file) {
      if (file && typeof file.path === 'string' && file.path.trim()) return file.path.trim();
      try {
        var s = window.sidecar;
        if (file && s && typeof s.getPathForFile === 'function') {
          var p = s.getPathForFile(file);
          if (typeof p === 'string' && p.trim()) return p.trim();
        }
      } catch (err) { /* ignore */ }
      var dt = e && e.dataTransfer;
      if (dt && typeof dt.getData === 'function') {
        var uriList = (dt.getData('text/uri-list') || '').split(/\r?\n/).filter(function (l) {
          return l && l.charAt(0) !== '#';
        })[0] || '';
        if (/^file:\/\//i.test(uriList.trim())) return uriList.trim();
        var plain = (dt.getData('text/plain') || '').trim().replace(/^"|"$/g, '');
        if (plain && plain.indexOf('\n') < 0 && /^([A-Za-z]:[\\/]|\\\\|\/|file:\/\/)/i.test(plain)) {
          return plain;
        }
      }
      return '';
    }
    async function openDroppedFile(file) {
      if (!file) return;
      var name = file.name || 'dropped-file';
      toast('正在打开 ' + name + '…');
      try {
        var r = await fetch(withToken('/api/file/open-drop?name=' + encodeURIComponent(name)), {
          method: 'POST',
          headers: headers({ 'Content-Type': 'application/octet-stream' }),
          body: file
        });
        var body = {};
        try { body = await r.json(); } catch (e2) { /* ignore */ }
        if (!r.ok || !body.path) {
          toast('打开失败：' + (body.error || ('HTTP ' + r.status)));
          return;
        }
        await openFile(body.path, { temporary: true });
      } catch (err) {
        toast('打开失败：' + ((err && err.message) || '未知错误'));
      }
    }
    window.addEventListener('dragenter', function (e) {
      if (!hasDragFiles(e)) return;
      e.preventDefault(); dz++;
      $('#dropOverlay').classList.remove('hidden');
    });
    window.addEventListener('dragover', function (e) {
      if (!hasDragFiles(e)) return;
      e.preventDefault();
      if (e.dataTransfer) e.dataTransfer.dropEffect = 'copy';
    });
    window.addEventListener('dragleave', function (e) {
      if (!dz) return;
      e.preventDefault(); dz = Math.max(0, dz - 1);
      if (!dz) $('#dropOverlay').classList.add('hidden');
    });
    window.addEventListener('drop', function (e) {
      var hasFiles = hasDragFiles(e);
      if (!hasFiles && !dz) return;
      e.preventDefault(); dz = 0;
      $('#dropOverlay').classList.add('hidden');
      var f = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
      var nativePath = extractDroppedPath(e, f);
      if (nativePath) {
        openFile(nativePath);
      } else if (f) {
        openDroppedFile(f);
      }
    });
  }
  function doPathOpen() {
    var p = $('#pathInput').value.trim().replace(/^"|"$/g, '');
    if (p) openFile(p);
  }

  function normalizeIncomingPath(raw) {
    if (!raw || typeof raw !== 'string') return '';
    var s = raw.trim().replace(/^"|"$/g, '');
    // Handle double-encoded percent sequences if host encoded an already-encoded path
    for (var i = 0; i < 2; i++) {
      if (/%[0-9A-Fa-f]{2}/.test(s) && (/^file%3A/i.test(s) || /%[0-9A-Fa-f]{2}/.test(s))) {
        try {
          var dec = decodeURIComponent(s);
          if (dec === s) break;
          s = dec;
        } catch (e) { break; }
      }
    }
    if (/^file:\/\//i.test(s)) {
      s = s.replace(/^file:\/\//i, '');
      if (/^\/[A-Za-z]:/.test(s)) s = s.slice(1);
    }
    if (/^\/[A-Za-z]:[\\/]/.test(s)) s = s.slice(1);
    return s;
  }
  function extractInitialPath() {
    var params = new URLSearchParams(getSidecarSearch());
    var p = params.get('file') || params.get('path') || params.get('uri') ||
      params.get('filePath') || params.get('fileUri') || params.get('target') || '';
    if (!p && location.hash) {
      var hp = new URLSearchParams(location.hash.replace(/^#/, ''));
      p = hp.get('file') || hp.get('path') || hp.get('uri') || '';
    }
    if (!p) {
      try {
        var s = window.sidecar || {};
        p = s.filePath || s.fileUri || s.file || s.initialFile ||
          (typeof s.getFilePath === 'function' ? s.getFilePath() : '') ||
          (typeof s.getFileUri === 'function' ? s.getFileUri() : '') || '';
      } catch (e) { /* ignore */ }
    }
    return normalizeIncomingPath(p);
  }

  // ------------------------------------------------------------------
  // boot
  // ------------------------------------------------------------------
  async function boot() {
    detectTheme();
    watchTheme();
    initEvents();

    var onIncoming = function (fp) {
      var np = normalizeIncomingPath(typeof fp === 'string' ? fp : (fp && (fp.path || fp.uri || fp.file || fp.filePath || fp.fileUri)));
      if (np) openFile(np);
    };
    try {
      var s = window.sidecar;
      if (s && typeof s.onFileOpen === 'function') s.onFileOpen(onIncoming);
      if (s && typeof s.onOpenFile === 'function') s.onOpenFile(onIncoming);
    } catch (e) { /* ignore */ }
    window.addEventListener('hashchange', function () {
      var hp = extractInitialPath();
      if (hp && hp !== state.path) openFile(hp);
    });
    window.addEventListener('pagehide', function () { stopFileWatch(); stopUpdatePoll(); });
    window.addEventListener('beforeunload', function () { stopFileWatch(); stopUpdatePoll(); });
    document.addEventListener('visibilitychange', function () {
      if (document.hidden) clearTimeout(state.watchTimer), state.watchTimer = 0;
      else {
        wakeFileWatch();
        if (Date.now() - state.lastUpdateFetchAt > 30 * 60 * 1000) fetchUpdateStatus();
      }
    });
    window.addEventListener('focus', wakeFileWatch);
    if (typeof ResizeObserver === 'function') {
      try {
        var ro = new ResizeObserver(function () {
          if (isPaneVisible()) wakeFileWatch();
          else { clearTimeout(state.watchTimer); state.watchTimer = 0; }
        });
        ro.observe(document.documentElement);
      } catch (e) { /* ignore */ }
    }
    window.addEventListener('message', function (ev) {
      var d = ev && ev.data;
      if (!d || typeof d !== 'object') return;
      var hf = $('#htmlFrame');
      if (hf && ev.source === hf.contentWindow) {
        if (d.type === 'qd:html-ready') {
          if (Math.abs(state.zoom - 1) > 0.001) {
            postToHtmlFrame({ type: 'qd:set-zoom', zoom: state.zoom });
          }
          if (state.pendingHtmlScrollTop != null) {
            var hst = state.pendingHtmlScrollTop;
            state.pendingHtmlScrollTop = null;
            postToHtmlFrame({ type: 'qd:restore-scroll', scrollTop: hst });
          }
          if (!$('#findbar').classList.contains('hidden') && $('#findInput').value) {
            postToHtmlFrame({ type: 'qd:find', term: $('#findInput').value, caseSensitive: !!state.findCaseSensitive, index: 0 });
          }
        } else if (d.type === 'qd:find-result') {
          state.htmlFindTotal = Number(d.total) || 0;
          state.htmlFindIndex = Number(d.index) || 0;
          updateFindCount();
        } else if (d.type === 'qd:html-scroll') {
          state.htmlScrollTop = Number(d.scrollTop) || 0;
        } else if (d.type === 'qd:html-wheel-zoom') {
          var dz = d.deltaY > 0 ? -0.1 : 0.1;
          state.zoom = Math.max(0.5, Math.min(3, +(state.zoom + dz).toFixed(2)));
          applyZoom();
        } else if (d.type === 'qd:shortcut') {
          if (d.key === 'f') openFind(false);
          else if (d.key === 'o') toggleDrawer();
          else if (d.key === 'p') openSwitcher();
          else if (d.key === 'ArrowLeft') navGoBack();
          else if (d.key === 'ArrowRight') navGoForward();
          else if (d.key === 'Escape' && !$('#findbar').classList.contains('hidden')) closeFind();
        }
        return;
      }
      if (d.type === 'openFile' || d.type === 'fileOpen' || d.type === 'sidecar:openFile') {
        onIncoming(d.path || d.file || d.uri || d.filePath || d.fileUri);
      }
    });

    var p = extractInitialPath();
    if (p) {
      await openFile(p);
    } else {
      showEmpty();
      apiGet('/api/info', 10000).then(function (info) {
        state.info = info || {};
        state.recent = (state.info.recentFiles || []).slice(0, 8);
        if (!state.path) { renderRecent(); renderEmptyFoot(); }
      }).catch(function () { state.info = {}; });
    }
    fetchUpdateStatus();
  }
  boot();
})();
