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
    baseMtimeMs: 0, baseContent: '', content: '', baseSheetsJson: '',
    sheets: null, currentSheet: 0, sheetRowLimit: 500,
    mode: 'preview', variant: 'fast', sourceMode: false,
    dirty: false, edits: new Map(), noteEdits: new Map(),
    zoom: 1, rotate: 0, bgIndex: 0,
    outline: [], pdfDoc: null, pdfPages: [], pdfContainer: null, pdfTask: null,
    drawerOpen: false, watchTimer: 0, watchInFlight: false, watchSeq: 0,
    savedDiff: null, morphing: false, morphTimer: 0,
    toastTimer: 0, findTerm: '', findMatches: [], findIndex: 0,
    findReplaceOpen: false, findCaseSensitive: false,
    quoteText: '', quoteLockUntil: 0, quotes: [], quoteNextId: 1, quoteSending: false,
    switchItems: [], switchIndex: 0,
    mdBlocks: null, theme: 'light', mediaQuery: null, zoomTimer: 0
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
    return !!(state.parse && state.meta && EDITABLE_KINDS[state.parse.kind] && state.meta.editable);
  }
  function modeSegHtml(kind) {
    if (kind === 'html') {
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
    if (kind === 'image') {
      h += '<button type="button" data-tool="rotate" title="旋转">↻</button>';
      h += '<button type="button" data-tool="bg" title="切换背景">◐</button>';
    }
    h += '<button type="button" data-tool="external" title="用系统默认应用打开">↗</button>';
    return h;
  }
  function renderTopBar() {
    var kind = state.parse ? state.parse.kind : null;
    var meta = state.meta || {};
    var left = [];
    left.push('<button class="tb-file" id="tbFile" title="最近文件（Ctrl+P）">' +
      (kind ? kindIcon(kind) : '▤') + ' <span class="tb-name">' + esc(meta.name || '未打开文件') + '</span><span class="caret">▾</span></button>');
    var status = ['<span id="tbDirty" class="dirty-dot hidden">●</span>'];
    if (kind === 'pdf' || kind === 'pptx' || kind === 'office-pdf') {
      status.push('<span id="tbPage" class="tb-status">1/' + (kind === 'pptx' ? (state.parse.slides || []).length : '—') + '</span>');
    }
    if (kind === 'pdf' || kind === 'image') {
      status.push('<span id="tbZoom" class="tb-status">' + Math.round(state.zoom * 100) + '%</span>');
    }
    left.push('<span class="tb-status-slot">' + status.join('') + '</span>');

    var right = [];
    if (kind && MODE_KINDS[kind] && meta.editable !== false) right.push(modeSegHtml(kind));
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
    if (p) p.innerHTML = esc(state.variant === 'office-pdf' ? 'Office 精确视图' : '预览') + (varied ? '<span class="caret">▾</span>' : '');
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
  }
  function toggleVariantMenu() {
    var m = $('#tbVariantMenu');
    if (!m.classList.contains('hidden')) { m.classList.add('hidden'); return; }
    var exact = !!(state.meta && state.meta.exactPdfAvailable);
    var html = '<div class="menu-item' + (state.variant === 'fast' ? ' active' : '') + '" data-variant="fast">快速预览</div>';
    if (exact) html += '<div class="menu-item' + (state.variant === 'office-pdf' ? ' active' : '') + '" data-variant="office-pdf">Office 精确视图</div>';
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
        return '<button class="menu-item" data-open="' + esc(f.path) + '">' + esc(f.name) +
          '<span class="mi-sub">' + esc(f.path) + '</span></button>';
      }).join('')
      : '<div class="menu-item" style="color:var(--muted)">暂无最近文件</div>' +
        '<button class="menu-item" id="fileMenuSwitch">打开最近文件（Ctrl+P）</button>';
    positionMenu(m, $('#tbFile'));
    m.classList.remove('hidden');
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
    $('#sheetbar').classList.add('hidden');
    $('#stage').classList.remove('with-sheet');
    renderTopBar();
    renderRecent();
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
  function resetState(path) {
    stopFileWatch();
    clearTimeout(state.morphTimer); state.morphing = false; state.savedDiff = null;
    hideNotice(); closeFind(); closeSwitcher(); closeDrawer(); hideQuote();
    state.path = path; state.meta = null; state.parse = null;
    state.baseMtimeMs = 0; state.baseContent = ''; state.content = '';
    state.baseSheetsJson = ''; state.sheets = null; state.currentSheet = 0; state.sheetRowLimit = 500;
    state.mode = 'preview'; state.variant = 'fast'; state.sourceMode = false;
    state.dirty = false; state.edits.clear(); state.noteEdits.clear();
    state.zoom = 1; state.rotate = 0; state.bgIndex = 0;
    state.outline = []; state.pdfDoc = null; state.pdfPages = []; state.pdfContainer = null; state.pdfTask = null;
    state.mdBlocks = null; state.findTerm = ''; state.findMatches = [];
    $('#doc').className = 'doc';
    $('#doc').style.zoom = '1';
    $('#doc').innerHTML = '';
    $('#scroll').scrollTop = 0;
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
      if (parse.kind === 'markdown' || parse.kind === 'html' || parse.kind === 'code') {
        state.baseContent = parse.content || '';
        state.content = state.baseContent;
        if (parse.kind === 'markdown') state.mdBlocks = splitBlocks(state.content);
      }
      if (parse.kind === 'sheet') {
        state.sheets = (parse.sheets || []).map(function (s) {
          return { name: s.name, rows: s.rows.map(function (r) { return r.slice(); }) };
        });
        state.baseSheetsJson = JSON.stringify(state.sheets);
      }
      renderTopBar();
      await renderDoc();
      if (seq !== state.openSeq) return;
      renderSheetBar();
      buildDrawer();
      startFileWatch();
      if (opts.scrollTop != null) {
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
    } catch (e) {
      doc.innerHTML = '<div class="err">' + esc(e.message || 'Word 预览失败') + '</div>';
    }
  }
  function fitDocxPages(root) {
    var sc = $('#scroll');
    if (!sc || !root) return;
    var avail = Math.max(320, sc.clientWidth - 28);
    $$('section.docx-preview', root).forEach(function (sec) {
      sec.style.zoom = '';
      var w = sec.offsetWidth;
      if (w > avail) {
        var ratio = +(avail / w).toFixed(4);
        sec.style.zoom = String(ratio);
      }
    });
  }
  window.addEventListener('resize', function () {
    if (state.parse && state.parse.kind === 'docx' && state.variant !== 'office-pdf') {
      fitDocxPages($('.docx-body'));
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
    var slides = state.parse.slides || [];
    doc.innerHTML = '<div class="slides" id="slides"></div>';
    var root = $('#slides', doc);
    slides.forEach(function (s, si) {
      var items = (s.items || []).map(function (it) {
        return '<div class="slide-item' + (it.type === 'table-cell' ? ' cell' : '') + '"' +
          (it.id ? ' data-item-id="' + esc(it.id) + '"' : '') + '>' + esc(it.text) + '</div>';
      }).join('');
      var noteText = s.notes || '';
      var sec = document.createElement('section');
      sec.className = 'slide-card';
      sec.setAttribute('data-slide-index', si);
      var slideNum = s.index != null ? s.index : (si + 1);
      sec.innerHTML = '<div class="slide-paper">' +
        '<div class="slide-title">' + esc(s.title || '') + '</div>' +
        '<div class="slide-items">' + items + '</div></div>' +
        '<div class="notes-bar" data-notes-toggle="' + si + '">' +
        (noteText ? '▾ 演讲者备注' : '＋ 演讲者备注') + '</div>' +
        '<div class="notes-body hidden" data-notes-body="' + si + '">' +
        '<div class="notes-text" data-notes-id="' + esc(s.notesId || '') + '" data-slide-index="' + slideNum + '">' + esc(noteText) + '</div></div>';
      root.appendChild(sec);
    });
    state.outline = slides.map(function (s, i) {
      return { title: s.title || ('幻灯片 ' + (i + 1)), index: i, kind: 'ppt' };
    });
    var pg = $('#tbPage');
    if (pg) pg.textContent = '1/' + slides.length;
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
      renderPdfPages(container, pdf);
    } catch (e) {
      var errMsg = (e && e.name === 'AbortError') ? 'PDF 加载或 Office 转换超时，请点击右上角 ↗ 用系统应用打开' : (e && e.message) || 'PDF 加载失败';
      container.innerHTML = '<div class="err">' + esc(errMsg) +
        '<div style="margin-top:12px"><button type="button" class="find-action" data-tool="external">用系统默认应用打开 ↗</button></div></div>';
    } finally {
      if (timer) clearTimeout(timer);
    }
  }
  function renderPdfPages(container, pdf) {
    state.pdfPages = [];
    container.innerHTML = '<div class="pdf-pages" id="pdfPages"></div>';
    var pages = $('#pdfPages', container);
    for (var i = 1; i <= pdf.numPages; i++) {
      var holder = document.createElement('div');
      holder.className = 'pdf-page';
      holder.setAttribute('data-page', i);
      holder.innerHTML = '<div class="pdf-page-placeholder">第 ' + i + ' 页</div>';
      pages.appendChild(holder);
      state.pdfPages.push({ el: holder, pageNum: i, rendered: false });
    }
    var pg = $('#tbPage');
    if (pg) pg.textContent = '1/' + pdf.numPages;
    try {
      pdf.getOutline().then(function (outline) {
        state.outline = (outline || []).map(function (o) { return { title: o.title, dest: o.dest, kind: 'pdf' }; });
        buildDrawer();
      }).catch(function () { /* ignore */ });
    } catch (e) { /* ignore */ }
    setupPdfObserver();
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
        var entry = state.pdfPages.filter(function (p) { return p.pageNum === num; })[0];
        if (entry) { renderPdfPage(entry); pdfObserver.unobserve(en.target); }
      });
    }, { root: $('#scroll'), rootMargin: '400px 0px' });
    state.pdfPages.forEach(function (p) { pdfObserver.observe(p.el); });
  }
  async function renderPdfPage(entry) {
    if (entry.rendered || !state.pdfDoc) return;
    entry.rendered = true;
    try {
      var page = await state.pdfDoc.getPage(entry.pageNum);
      var scale = Math.max(0.5, Math.min(3, state.zoom)) * 1.25;
      var viewport = page.getViewport({ scale: scale });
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
      holder.appendChild(canvas);
      holder.appendChild(textDiv);
      await page.render({ canvasContext: canvas.getContext('2d'), viewport: viewport }).promise;
      var tc = await page.getTextContent();
      renderTextLayer(textDiv, tc, viewport);
    } catch (e) {
      entry.rendered = false;
      entry.el.innerHTML = '<div class="err">此页渲染失败</div>';
    }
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
  function splitBlocks(src) {
    var lines = String(src || '').split('\n');
    var out = [], cur = [], fence = false, fc = '';
    for (var i = 0; i < lines.length; i++) {
      var line = lines[i];
      var m = line.match(/^\s*(```|~~~)/);
      if (m) {
        if (!fence) { fence = true; fc = m[1].charAt(0); }
        else if (m[1].charAt(0) === fc) { fence = false; }
      }
      cur.push(line);
      if (!fence && line.trim() === '' && cur.some(function (x) { return x.trim(); })) {
        out.push(cur.join('\n')); cur = [];
      }
    }
    if (cur.length) out.push(cur.join('\n'));
    return out.length ? out : [String(src || '')];
  }
  async function renderMarkdown() {
    var doc = $('#doc');
    if (state.sourceMode) return renderSourceEditor('mdSource');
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
      wrap.innerHTML = markedBlock(b);
      paper.appendChild(wrap);
    });
    renderMath(paper);
    state.outline = (state.parse.outline || []).map(function (o) {
      return { id: o.id, level: o.level, text: o.text, line: o.line, kind: 'outline' };
    });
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
    var ta = document.createElement('textarea');
    ta.className = 'inline-editor';
    ta.value = state.mdBlocks[idx] || '';
    el.replaceWith(ta);
    ta.focus();
    var commit = function () {
      state.mdBlocks[idx] = ta.value;
      state.content = state.mdBlocks.join('');
      markDirty();
      var wrap = document.createElement('div');
      wrap.className = 'md-block';
      wrap.setAttribute('data-md-block', idx);
      wrap.innerHTML = markedBlock(ta.value);
      ta.replaceWith(wrap);
      renderMath(wrap);
    };
    ta.addEventListener('blur', commit, { once: true });
    ta.addEventListener('keydown', function (e) {
      if (e.key === 'Escape') { e.stopPropagation(); ta.value = state.mdBlocks[idx] || ''; ta.blur(); }
      else if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); ta.blur(); }
    });
  }

  // ---- html ----
  function renderHtml() {
    var doc = $('#doc');
    if (state.sourceMode) return renderSourceEditor('htmlSource');
    doc.classList.add('paper-mode');
    doc.innerHTML = '<div class="html-wrap"><iframe id="htmlFrame" sandbox="allow-scripts allow-forms allow-popups" referrerpolicy="no-referrer"></iframe></div>';
    $('#htmlFrame').src = rawUrl();
  }

  // ---- code / text ----
  function renderCode() {
    var doc = $('#doc');
    if (state.mode === 'edit') return renderSourceEditor('codeSource');
    doc.classList.add('paper-mode');
    doc.innerHTML = '<div class="paper code-paper" id="codePaper"></div>';
    var paper = $('#codePaper', doc);
    var lines = String(state.content || '').split('\n');
    var frags = [];
    if (state.parse.highlightedHtml) {
      var inner = state.parse.highlightedHtml;
      inner = inner.replace(/^\s*<pre[^>]*>/i, '').replace(/<\/pre>\s*$/i, '');
      inner = inner.replace(/^\s*<code[^>]*>/i, '').replace(/<\/code>\s*$/i, '');
      frags = inner.split('\n');
    }
    lines.forEach(function (line, i) {
      var row = document.createElement('div');
      row.className = 'code-line';
      row.setAttribute('data-line', i);
      row.innerHTML = '<span class="ln">' + (i + 1) + '</span><span class="lc">' +
        (frags[i] != null ? frags[i] : esc(line)) + '</span>';
      paper.appendChild(row);
    });
  }
  function inlineEditLine(el) {
    var i = +el.getAttribute('data-line');
    var ta = document.createElement('textarea');
    ta.className = 'inline-editor code-inline';
    var arr = String(state.content || '').split('\n');
    ta.value = arr[i] || '';
    el.replaceWith(ta);
    ta.focus();
    var commit = function () {
      var a = String(state.content || '').split('\n');
      a[i] = ta.value; state.content = a.join('\n'); markDirty();
      var row = document.createElement('div');
      row.className = 'code-line';
      row.setAttribute('data-line', i);
      row.innerHTML = '<span class="ln">' + (i + 1) + '</span><span class="lc">' + esc(ta.value) + '</span>';
      ta.replaceWith(row);
    };
    ta.addEventListener('blur', commit, { once: true });
    ta.addEventListener('keydown', function (e) {
      if (e.key === 'Escape') { e.stopPropagation(); ta.blur(); }
      else if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); ta.blur(); }
    });
  }
  function renderSourceEditor(id) {
    var doc = $('#doc');
    doc.innerHTML = '';
    var ta = document.createElement('textarea');
    ta.id = id; ta.className = 'source-editor'; ta.spellcheck = false;
    ta.value = state.content || '';
    doc.appendChild(ta);
    requestAnimationFrame(function () { ta.focus(); });
  }

  // ---- sheet ----
  function colName(n) {
    var s = '';
    n = n + 1;
    while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }
  function renderSheet() {
    var doc = $('#doc');
    doc.classList.add('paper-mode');
    doc.innerHTML = '<div class="paper sheet-wrap"><table class="sheet-table" id="sheetTable"></table><div id="sheetMore"></div></div>';
    var sheet = state.sheets && state.sheets[state.currentSheet];
    if (!sheet) return;
    var totalRows = sheet.rows.length;
    var shownRows = Math.min(totalRows, state.sheetRowLimit || 500);
    var cols = 1;
    for (var ri = 0; ri < shownRows; ri++) cols = Math.max(cols, (sheet.rows[ri] || []).length);
    var maxCols = Math.min(cols, 80);
    var html = '<thead><tr><th class="rownum"></th>';
    for (var c = 0; c < maxCols; c++) html += '<th>' + colName(c) + '</th>';
    html += '</tr></thead><tbody>';
    for (var r = 0; r < shownRows; r++) {
      var row = sheet.rows[r] || [];
      html += '<tr><td class="rownum">' + (r + 1) + '</td>';
      for (var c2 = 0; c2 < maxCols; c2++) {
        html += '<td><div class="cell" data-r="' + r + '" data-c="' + c2 + '">' + esc(row[c2] || '') + '</div></td>';
      }
      html += '</tr>';
    }
    html += '</tbody>';
    $('#sheetTable', doc).innerHTML = html;
    var more = $('#sheetMore', doc);
    if (totalRows > shownRows && more) {
      more.innerHTML = '<div style="padding:12px;text-align:center"><button type="button" class="find-action" id="sheetLoadMore">加载更多行（已显示 ' + shownRows + ' / ' + totalRows + ' 行）</button></div>';
    }
  }
  function inlineEditCell(el) {
    var r = +el.getAttribute('data-r'), c = +el.getAttribute('data-c');
    var ta = document.createElement('textarea');
    ta.className = 'inline-editor';
    ta.value = (state.sheets[state.currentSheet].rows[r] || [])[c] || '';
    el.replaceWith(ta);
    ta.focus(); ta.select();
    var commit = function () {
      var rows = state.sheets[state.currentSheet].rows;
      while (rows.length <= r) rows.push([]);
      rows[r][c] = ta.value;
      markDirty();
      var d = document.createElement('div');
      d.className = 'cell'; d.setAttribute('data-r', r); d.setAttribute('data-c', c);
      d.textContent = ta.value;
      ta.replaceWith(d);
    };
    ta.addEventListener('input', function () {
      var rows = state.sheets[state.currentSheet].rows;
      while (rows.length <= r) rows.push([]);
      rows[r][c] = ta.value; markDirty();
    });
    ta.addEventListener('blur', commit, { once: true });
    ta.addEventListener('keydown', function (e) {
      if (e.key === 'Escape') { e.stopPropagation(); ta.blur(); }
      else if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); ta.blur(); }
    });
  }
  function renderSheetBar() {
    var bar = $('#sheetbar');
    var sheets = state.sheets || [];
    if (sheets.length < 2) {
      bar.classList.add('hidden'); $('#stage').classList.remove('with-sheet');
      return;
    }
    bar.innerHTML = sheets.map(function (s, i) {
      return '<button class="sheet-tab' + (i === state.currentSheet ? ' active' : '') + '" data-sheet="' + i + '">' + esc(s.name) + '</button>';
    }).join('');
    bar.classList.remove('hidden');
    $('#stage').classList.add('with-sheet');
  }

  // ---- image / media ----
  function renderImage() {
    var doc = $('#doc');
    doc.classList.add('paper-mode');
    doc.innerHTML = '<div class="img-wrap bg-light"><img id="theImg" src="' + esc(rawUrl()) + '" alt=""></div>';
    applyImageTransform(); applyImageBg();
  }
  function applyImageTransform() {
    var img = $('#theImg');
    if (img) img.style.transform = 'rotate(' + state.rotate + 'deg)';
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
    } else if (el.hasAttribute && el.hasAttribute('data-item-id')) {
      state.edits.set(el.getAttribute('data-item-id'), el.textContent); markDirty();
    } else if (el.hasAttribute && el.hasAttribute('data-notes-id')) {
      state.noteEdits.set(+el.getAttribute('data-slide-index'), el.textContent); markDirty();
    } else if (el.id === 'mdSource' || el.id === 'htmlSource' || el.id === 'codeSource') {
      state.content = el.value; markDirty();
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
      }
      return payload;
    }
    if (kind === 'sheet') return { sheets: state.sheets.map(function (s) { return { name: s.name, rows: s.rows }; }) };
    return { content: state.content };
  }
  async function doSave(force) {
    if (!state.meta || !state.dirty) return;
    var kind = state.parse.kind;
    try {
      var r = await apiPost('/api/file/save', {
        path: state.path, baseMtimeMs: state.baseMtimeMs, force: !!force,
        kind: kind, payload: buildPayload()
      });
      state.baseMtimeMs = r.mtimeMs;
      state.dirty = false;
      state.edits.clear(); state.noteEdits.clear();
      state.baseContent = state.content;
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
  function buildDrawer() {
    var d = $('#drawer'), h = $('#drawerHandle');
    if (!state.outline.length) {
      d.classList.add('hidden'); d.classList.remove('open');
      h.classList.add('hidden'); h.classList.remove('show');
      state.drawerOpen = false;
      return;
    }
    var title = '大纲 / 缩略图';
    if (state.parse) {
      if (state.parse.kind === 'pptx') title = '幻灯片缩略图';
      else if (state.parse.kind === 'pdf' || state.parse.kind === 'office-pdf') title = 'PDF 大纲';
      else title = '文档大纲';
    }
    var html = '<div class="drawer-head">' + esc(title) + '</div><div class="drawer-list">';
    state.outline.forEach(function (it, i) {
      if (it.kind === 'ppt') {
        html += '<button class="drawer-item thumb" data-outline-i="' + i + '">' +
          '<span class="thumb-no">' + (it.index + 1) + '</span><span class="thumb-title">' + esc(it.title) + '</span></button>';
      } else if (it.kind === 'pdf') {
        html += '<button class="drawer-item" data-outline-i="' + i + '">' + esc(it.title) + '</button>';
      } else {
        html += '<button class="drawer-item lvl-' + (it.level || 1) + '" data-outline-i="' + i + '">' + esc(it.text || '') + '</button>';
      }
    });
    html += '</div>';
    d.innerHTML = html;
    h.classList.remove('hidden');
  }
  function toggleDrawer() {
    var d = $('#drawer'), h = $('#drawerHandle');
    if (!state.outline.length) return;
    state.drawerOpen = !state.drawerOpen;
    d.classList.toggle('open', state.drawerOpen);
    h.classList.toggle('show', state.drawerOpen);
  }
  function closeDrawer() {
    state.drawerOpen = false;
    $('#drawer').classList.remove('open');
    $('#drawerHandle').classList.remove('show');
  }
  function drawerJump(i) {
    var it = state.outline[i];
    if (!it) return;
    closeDrawer();
    if (it.kind === 'ppt') {
      var card = $('.slide-card[data-slide-index="' + it.index + '"]');
      if (card) card.scrollIntoView({ behavior: 'smooth', block: 'start' });
    } else if (it.kind === 'pdf') {
      resolvePdfPage(it.dest).then(function (num) {
        var pg = $('.pdf-page[data-page="' + num + '"]');
        if (pg) pg.scrollIntoView({ behavior: 'smooth', block: 'start' });
      });
    } else if (state.parse && state.parse.kind === 'markdown') {
      var blocks = $$('#doc [data-md-block]');
      var target = blocks.filter(function (b) { return norm(b.textContent) === norm(it.text); })[0];
      if (target) target.scrollIntoView({ behavior: 'smooth', block: 'start' });
    } else {
      var el = $('[data-block-id="' + (it.id + '') + '"]');
      if (el) el.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }
  }
  async function resolvePdfPage(dest) {
    try {
      if (!state.pdfDoc) return 1;
      var d = dest;
      if (typeof d === 'string') d = await state.pdfDoc.getDestination(d);
      if (Array.isArray(d) && d[0]) return await state.pdfDoc.getPageIndex(d[0]);
    } catch (e) { /* ignore */ }
    return 1;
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
  }
  async function ensureEditModeForReplace() {
    if (!state.parse || !isEditable()) return false;
    var k = state.parse.kind;
    if (k === 'docx' || k === 'pptx') {
      if (state.variant === 'office-pdf') {
        state.variant = 'fast';
        syncModeButtons();
        await renderDoc();
      }
      if (state.mode !== 'edit') enterEdit();
      return true;
    }
    if (k === 'markdown' || k === 'html') {
      if (!state.sourceMode) {
        state.sourceMode = true;
        state.mode = 'edit';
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
    document.body.classList.remove('qd-find');
    clearFindHighlights();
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
  function runFind(term, preferOffset) {
    state.findTerm = term;
    state.findMatches = [];
    state.findIndex = 0;
    document.body.classList.toggle('qd-find', !!term);
    clearFindHighlights();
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

    var root = $('#doc');
    var restrictEditable = state.findReplaceOpen && state.parse &&
      (state.parse.kind === 'docx' || state.parse.kind === 'pptx' || state.parse.kind === 'sheet');
    if (restrictEditable) {
      var sel = state.parse.kind === 'docx' ? '[data-block-id]'
        : (state.parse.kind === 'pptx' ? '[data-item-id],[data-notes-id]' : '.cell[data-r][data-c]');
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
    if (c) c.textContent = state.findMatches.length ? (state.findIndex + 1) + '/' + state.findMatches.length : '0/0';
  }
  function scrollTextareaToOffset(ta, offset) {
    try {
      var before = ta.value.slice(0, offset);
      var line = before.split('\n').length - 1;
      var lh = parseFloat(getComputedStyle(ta).lineHeight) || 20;
      var target = Math.max(0, line * lh - ta.clientHeight * 0.4);
      ta.scrollTop = target;
    } catch (e) { /* ignore */ }
  }
  function gotoMatch(i, keepInputFocus) {
    if (!state.findMatches.length) return;
    state.findIndex = (i + state.findMatches.length) % state.findMatches.length;
    var m = state.findMatches[state.findIndex];
    if (m.kind === 'textarea') {
      try {
        var prevFocus = document.activeElement;
        m.ta.setSelectionRange(m.start, m.end);
        scrollTextareaToOffset(m.ta, m.start);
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
        if (el) el.scrollIntoView({ block: 'center', behavior: 'smooth' });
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
      state.content = ta.value;
      markDirty();
      runFind(state.findTerm, m.start + rep.length);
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
      state.content = ta.value;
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
  function applyZoom() {
    $('#doc').style.zoom = String(state.zoom);
    var z = $('#tbZoom');
    if (z) z.textContent = Math.round(state.zoom * 100) + '%';
    if (state.pdfDoc && state.pdfContainer) {
      var sc = $('#scroll').scrollTop;
      renderPdfPages(state.pdfContainer, state.pdfDoc);
      requestAnimationFrame(function () { $('#scroll').scrollTop = sc; });
    }
  }

  // ------------------------------------------------------------------
  // events
  // ------------------------------------------------------------------
  function initEvents() {
    document.addEventListener('click', function (e) {
      var t = e.target;
      // menus / outside
      var inVariant = t.closest('#tbVariantMenu'), inFile = t.closest('#tbFileMenu');
      if (!inVariant) $('#tbVariantMenu').classList.add('hidden');
      if (!inFile) $('#tbFileMenu').classList.add('hidden');
      if (inVariant) {
        var v = t.closest('[data-variant]');
        if (v) {
          state.variant = v.getAttribute('data-variant');
          state.mode = 'preview'; state.sourceMode = false;
          closeMenus(); syncModeButtons(); renderDoc();
        }
        return;
      }
      if (inFile) {
        var o = t.closest('[data-open]');
        if (o) { closeMenus(); openFile(o.getAttribute('data-open')); return; }
        if (t.closest('#fileMenuSwitch')) { closeMenus(); openSwitcher(); }
        return;
      }

      if (t.closest('#tbFile')) { e.stopPropagation(); closeMenus(); toggleFileMenu(); return; }
      if (t.closest('#btnPreview')) {
        if (t.closest('.caret')) {
          e.stopPropagation();
          $('#tbFileMenu').classList.add('hidden');
          toggleVariantMenu();
        } else {
          state.sourceMode = false; state.mode = 'preview';
          syncModeButtons();
          if (state.parse && VARIED_KINDS[state.parse.kind]) renderDoc();
          else if (state.parse && state.parse.kind === 'code') renderCode();
          else if (state.parse && state.parse.kind === 'markdown') renderMarkdown();
          else if (state.parse && state.parse.kind === 'html') renderHtml();
        }
        return;
      }
      if (t.closest('#btnEdit')) {
        if (state.parse && state.parse.kind === 'markdown') {
          state.sourceMode = true; state.mode = 'edit';
          syncModeButtons(); renderMarkdown(); return;
        }
        state.sourceMode = false;
        if (state.parse && state.parse.kind === 'sheet') { state.mode = 'edit'; syncModeButtons(); }
        else if (state.parse && VARIED_KINDS[state.parse.kind] && state.variant === 'office-pdf') {
          state.variant = 'fast';
          syncModeButtons();
          renderDoc().then(function () { enterEdit(); });
        }
        else enterEdit();
        return;
      }
      if (t.closest('#btnSource')) {
        state.sourceMode = true; state.mode = 'edit';
        syncModeButtons(); renderDoc(); return;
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
      if (t.closest('#sheetLoadMore')) { state.sheetRowLimit += 1000; renderSheet(); return; }
      if (t.closest('#quotePill')) { triggerQuote(e); return; }
      var qDel = t.closest('[data-quote-del]');
      if (qDel) { removeQuoteItem(+qDel.getAttribute('data-quote-del')); return; }
      if (t.closest('#quoteClear')) { clearQuoteItems(); return; }
      if (t.closest('#quoteSend')) { sendQuotesToChat(); return; }
      if (t.closest('#drawerHandle')) { toggleDrawer(); return; }
      var di = t.closest('[data-outline-i]');
      if (di) { drawerJump(+di.getAttribute('data-outline-i')); return; }
      if (state.drawerOpen && !t.closest('#drawer')) closeDrawer();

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
      var st = t.closest('[data-sheet]');
      if (st) {
        state.currentSheet = +st.getAttribute('data-sheet');
        renderSheet(); renderSheetBar(); return;
      }
      if (t.closest('[data-open]')) { openFile(t.closest('[data-open]').getAttribute('data-open')); return; }
      if (t.closest('#pathOpen')) { doPathOpen(); return; }
      if (t.closest('#findClose')) { closeFind(); return; }
      if (t.closest('#findNext')) { gotoMatch(state.findIndex + 1, true); return; }
      if (t.closest('#findPrev')) { gotoMatch(state.findIndex - 1, true); return; }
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
    $('#doc').addEventListener('dblclick', onDocDblClick);
    $('#doc').addEventListener('input', onDocInput);
    $('#findInput').addEventListener('input', function () { runFind(this.value); });
    $('#findInput').addEventListener('keydown', function (e) {
      if (e.key === 'Enter') {
        e.preventDefault();
        gotoMatch(state.findIndex + (e.shiftKey ? -1 : 1), true);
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
      if (!mod && e.key === 'Escape') {
        if (!$('#switcher').classList.contains('hidden')) { closeSwitcher(); return; }
        if (!$('#findbar').classList.contains('hidden')) { closeFind(); return; }
        if (state.drawerOpen) { closeDrawer(); return; }
        if (state.mode === 'edit') { exitEdit(); return; }
        hideQuote(); closeMenus();
        return;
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
      if (state.pdfPages.length) {
        var top = $('#scroll').getBoundingClientRect().top;
        var best = 1;
        state.pdfPages.forEach(function (p) {
          if (p.el.getBoundingClientRect().top - top <= 80) best = p.pageNum;
        });
        var pg = $('#tbPage');
        if (pg) pg.textContent = best + '/' + state.pdfPages.length;
      }
    }, { passive: true });

    // drag & drop
    var dz = 0;
    window.addEventListener('dragenter', function (e) {
      e.preventDefault(); dz++;
      $('#dropOverlay').classList.remove('hidden');
    });
    window.addEventListener('dragover', function (e) { e.preventDefault(); });
    window.addEventListener('dragleave', function (e) {
      e.preventDefault(); dz = Math.max(0, dz - 1);
      if (!dz) $('#dropOverlay').classList.add('hidden');
    });
    window.addEventListener('drop', function (e) {
      e.preventDefault(); dz = 0;
      $('#dropOverlay').classList.add('hidden');
      var f = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
      if (!f) return;
      if (f.path) openFile(f.path);
      else { $('#pathInput').value = f.name; $('#pathInput').focus(); toast('请补全完整路径后打开'); }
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
    window.addEventListener('pagehide', stopFileWatch);
    window.addEventListener('beforeunload', stopFileWatch);
    document.addEventListener('visibilitychange', function () {
      if (document.hidden) clearTimeout(state.watchTimer), state.watchTimer = 0;
      else wakeFileWatch();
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
      if (d && typeof d === 'object' && (d.type === 'openFile' || d.type === 'fileOpen' || d.type === 'sidecar:openFile')) {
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
        if (!state.path) renderRecent();
      }).catch(function () { state.info = {}; });
    }
  }
  boot();
})();
