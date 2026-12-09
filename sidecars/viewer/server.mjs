import http from 'node:http';
import fs from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import crypto from 'node:crypto';
import { spawn } from 'node:child_process';
import { fileURLToPath, pathToFileURL } from 'node:url';
import hljs from 'highlight.js';

import { validatePath } from './lib/path-guard.mjs';
import { backupFile } from './lib/backup-store.mjs';
import { detectCapabilities, convertToPdf } from './lib/office-com.mjs';
import { parseDocx, patchDocx } from './lib/docx-editor.mjs';
import { parsePptx, patchPptx } from './lib/pptx-editor.mjs';
import { parseSheet, patchSheet, isSheetEditable } from './lib/sheet-editor.mjs';

const ROOT = path.dirname(fileURLToPath(import.meta.url));
const PORT = Number(process.env.ANTIGRAVITY_SIDECAR_WEB_PORT || process.env.PORT || 0);
const TOKEN = process.env.ANTIGRAVITY_SIDECAR_UI_TOKEN || '';
const DATA_DIR = process.env.ANTIGRAVITY_EXECUTABLE_DATA_DIR
  || path.join(os.homedir(), '.gemini', 'antigravity', 'plugin_data', 'antigravity-quickdoc');
const RECENT_FILE = path.join(DATA_DIR, 'recent.json');

fs.mkdirSync(DATA_DIR, { recursive: true });

let recentFiles = [];
try {
  const parsed = JSON.parse(fs.readFileSync(RECENT_FILE, 'utf8'));
  if (Array.isArray(parsed)) recentFiles = parsed.slice(0, 8);
} catch {
  recentFiles = [];
}

/** Paths saved by this server; the SSE watcher ignores them for 1500 ms. */
const selfSaveTimes = new Map();

const MIME = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.mjs': 'application/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.xml': 'application/xml; charset=utf-8',
  '.svg': 'image/svg+xml',
  '.pdf': 'application/pdf',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.webp': 'image/webp',
  '.ico': 'image/x-icon',
  '.woff': 'font/woff',
  '.woff2': 'font/woff2',
  '.ttf': 'font/ttf',
  '.mp4': 'video/mp4',
  '.webm': 'video/webm',
  '.mp3': 'audio/mpeg',
  '.wav': 'audio/wav',
  '.ogg': 'audio/ogg',
  '.m4a': 'audio/mp4',
  '.txt': 'text/plain; charset=utf-8',
  '.csv': 'text/csv; charset=utf-8',
  '.tsv': 'text/tab-separated-values; charset=utf-8',
};

function contentTypeFor(filePath) {
  return MIME[path.extname(filePath).toLowerCase()] || 'application/octet-stream';
}

function json(res, status, payload) {
  const body = Buffer.from(JSON.stringify(payload), 'utf8');
  res.writeHead(status, {
    'Content-Type': 'application/json; charset=utf-8',
    'Content-Length': body.length,
    'Cache-Control': 'no-store',
    'X-Content-Type-Options': 'nosniff',
  });
  res.end(body);
}

function ok(res, extra = {}) {
  json(res, 200, { ok: true, ...extra });
}

function fail(res, status, code, error, extra = {}) {
  json(res, status, { ok: false, code, error, ...extra });
}

function safeEqual(a, b) {
  const left = crypto.createHash('sha256').update(String(a)).digest();
  const right = crypto.createHash('sha256').update(String(b)).digest();
  return crypto.timingSafeEqual(left, right);
}

function authorized(url, req) {
  if (!TOKEN) return true;
  const header = req.headers['x-sidecar-token'];
  const query = url.searchParams.get('token');
  if (typeof header === 'string' && safeEqual(header, TOKEN)) return true;
  if (query && safeEqual(query, TOKEN)) return true;
  return false;
}

function statSafe(filePath) {
  try {
    const stat = fs.statSync(filePath);
    return stat.isFile() ? stat : null;
  } catch {
    return null;
  }
}

function serveFile(res, filePath, contentType) {
  const stat = statSafe(filePath);
  if (!stat) {
    res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
    res.end('Not Found');
    return;
  }
  res.writeHead(200, {
    'Content-Type': contentType || contentTypeFor(filePath),
    'Content-Length': stat.size,
    'X-Content-Type-Options': 'nosniff',
    'Cache-Control': 'no-cache',
  });
  const stream = fs.createReadStream(filePath);
  stream.on('error', () => {
    try {
      res.destroy();
    } catch {
      /* already closed */
    }
  });
  stream.pipe(res);
}

function safeAssetName(raw) {
  let name;
  try {
    name = decodeURIComponent(raw);
  } catch {
    return null;
  }
  if (!name || name === '.' || name === '..') return null;
  if (name !== path.basename(name) || name.includes('\\')) return null;
  return name;
}

function readBody(req, limit = 200 * 1024 * 1024) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let size = 0;
    req.on('data', (chunk) => {
      size += chunk.length;
      if (size > limit) {
        reject(new Error('请求体过大'));
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on('end', () => resolve(Buffer.concat(chunks).toString('utf8')));
    req.on('error', reject);
  });
}

function editableFor(kind, ext) {
  if (kind === 'sheet') return isSheetEditable(ext);
  return ['docx', 'pptx', 'markdown', 'html', 'code'].includes(kind);
}

function exactPdfFor(kind, capabilities) {
  if (kind === 'office-pdf') return true;
  if (kind === 'docx') return capabilities.hasWordCom;
  if (kind === 'pptx') return capabilities.hasPptCom;
  return false;
}

function persistRecent() {
  try {
    fs.writeFileSync(RECENT_FILE, JSON.stringify(recentFiles, null, 2), 'utf8');
  } catch {
    /* best effort */
  }
}

function recordRecent(info) {
  recentFiles = recentFiles.filter((item) => item.path !== info.path);
  recentFiles.unshift({
    path: info.path,
    name: info.name,
    ext: info.ext,
    kind: info.kind,
    openedAt: Date.now(),
  });
  recentFiles = recentFiles.slice(0, 8);
  persistRecent();
}

function isLockError(error) {
  const code = error && error.code;
  if (['EBUSY', 'EPERM', 'EACCES'].includes(code)) return true;
  const message = String(error && error.message ? error.message : error);
  return /being used by another process|locked|拒绝访问|正在使用|另一个程序/i.test(message);
}

function markdownOutline(content) {
  const outline = [];
  let lineNumber = 0;
  for (const line of String(content).split(/\r?\n/)) {
    lineNumber += 1;
    const match = line.match(/^(#{1,6})\s+(.*)$/);
    if (match) {
      outline.push({
        id: `m${lineNumber}`,
        level: match[1].length,
        text: match[2].trim(),
        line: lineNumber,
      });
    }
  }
  return outline;
}

const HLJS_LANGUAGE = {
  '.js': 'javascript', '.mjs': 'javascript', '.cjs': 'javascript',
  '.jsx': 'javascript', '.ts': 'typescript', '.tsx': 'typescript',
  '.py': 'python', '.java': 'java', '.c': 'c', '.cpp': 'cpp', '.h': 'c',
  '.go': 'go', '.rs': 'rust', '.rb': 'ruby', '.php': 'php', '.sh': 'bash',
  '.sql': 'sql', '.css': 'css', '.scss': 'scss', '.json': 'json',
  '.xml': 'xml', '.yaml': 'yaml', '.yml': 'yaml', '.md': 'markdown',
  '.html': 'html', '.htm': 'html', '.tex': 'latex', '.bib': 'bibtex',
  '.ini': 'ini', '.toml': 'toml', '.log': 'plaintext', '.txt': 'plaintext',
  '.env': 'plaintext', '.gitignore': 'plaintext',
};

function highlightCode(content, ext) {
  const language = HLJS_LANGUAGE[ext] || null;
  try {
    const result = language && hljs.getLanguage(language)
      ? hljs.highlight(content, { language })
      : hljs.highlightAuto(content);
    return {
      language: language || result.language || 'plaintext',
      highlightedHtml: `<pre><code class="hljs">${result.value}</code></pre>`,
    };
  } catch {
    return {
      language: language || 'plaintext',
      highlightedHtml: `<pre><code class="hljs">${content
        .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')}</code></pre>`,
    };
  }
}

function requirePath(res, url) {
  const result = validatePath(url.searchParams.get('path'));
  if (!result.ok) {
    fail(res, 400, result.code, result.error);
    return null;
  }
  return result;
}

function serveSse(req, res, filePath) {
  res.writeHead(200, {
    'Content-Type': 'text/event-stream; charset=utf-8',
    'Cache-Control': 'no-cache, no-transform',
    Connection: 'keep-alive',
    'X-Accel-Buffering': 'no',
    'X-Content-Type-Options': 'nosniff',
  });
  res.write(': connected\n\n');

  let debounceTimer = null;
  let watcher = null;
  let closed = false;

  const notify = () => {
    if (closed) return;
    const lastSave = selfSaveTimes.get(filePath) || 0;
    if (Date.now() - lastSave < 1500) return;
    const stat = statSafe(filePath);
    if (!stat) return;
    res.write(`event: changed\ndata: ${JSON.stringify({ mtimeMs: stat.mtimeMs })}\n\n`);
  };

  const schedule = () => {
    if (closed) return;
    if (debounceTimer) clearTimeout(debounceTimer);
    debounceTimer = setTimeout(notify, 400);
  };

  try {
    watcher = fs.watch(filePath, { persistent: false }, schedule);
  } catch {
    res.write(': watch unavailable\n\n');
  }

  const ping = setInterval(() => {
    if (!closed) res.write(': ping\n\n');
  }, 25000);

  const cleanup = () => {
    if (closed) return;
    closed = true;
    if (debounceTimer) clearTimeout(debounceTimer);
    clearInterval(ping);
    if (watcher) {
      try {
        watcher.close();
      } catch {
        /* already closed */
      }
    }
  };
  req.on('close', cleanup);
  res.on('close', cleanup);
}

async function handleApi(req, res, url) {
  const route = url.pathname;

  // ---------- GET /api/info ----------
  if (route === '/api/info' && req.method === 'GET') {
    const capabilities = await detectCapabilities();
    ok(res, {
      hasWordCom: capabilities.hasWordCom,
      hasPptCom: capabilities.hasPptCom,
      recentFiles,
    });
    return;
  }

  // ---------- GET /api/file/meta ----------
  if (route === '/api/file/meta' && req.method === 'GET') {
    const info = requirePath(res, url);
    if (!info) return;
    const stat = statSafe(info.path);
    if (!stat) return fail(res, 404, 'NOT_FOUND', '文件不存在');
    const capabilities = await detectCapabilities();
    recordRecent(info);
    ok(res, {
      path: info.path,
      name: info.name,
      ext: info.ext,
      kind: info.kind,
      editable: editableFor(info.kind, info.ext),
      exactPdfAvailable: exactPdfFor(info.kind, capabilities),
      size: stat.size,
      mtimeMs: stat.mtimeMs,
      uri: pathToFileURL(info.path).href,
    });
    return;
  }

  // ---------- GET /api/file/raw ----------
  if (route === '/api/file/raw' && req.method === 'GET') {
    const info = requirePath(res, url);
    if (!info) return;
    const stat = statSafe(info.path);
    if (!stat) return fail(res, 404, 'NOT_FOUND', '文件不存在');

    let start = 0;
    let end = stat.size - 1;
    let status = 200;
    const rangeHeader = req.headers.range;
    if (rangeHeader) {
      const match = String(rangeHeader).trim().match(/^bytes=(\d*)-(\d*)$/i);
      let valid = Boolean(match);
      if (valid && !match[1] && !match[2]) valid = false;
      if (valid) {
        if (!match[1]) {
          const suffix = Number(match[2]);
          start = Math.max(0, stat.size - suffix);
          end = stat.size - 1;
        } else {
          start = Number(match[1]);
          end = match[2] ? Number(match[2]) : stat.size - 1;
          end = Math.min(end, stat.size - 1);
        }
        if (!Number.isFinite(start) || !Number.isFinite(end) || start > end || start >= stat.size) {
          valid = false;
        } else {
          status = 206;
        }
      }
      if (!valid) {
        res.writeHead(416, {
          'Content-Range': `bytes */${stat.size}`,
          'X-Content-Type-Options': 'nosniff',
        });
        res.end();
        return;
      }
    }

    const size = stat.size === 0 ? 0 : end - start + 1;
    const headers = {
      'Content-Type': contentTypeFor(info.path),
      'Content-Length': size,
      'Accept-Ranges': 'bytes',
      'X-Content-Type-Options': 'nosniff',
      'Cache-Control': 'no-cache',
    };
    if (status === 206) headers['Content-Range'] = `bytes ${start}-${end}/${stat.size}`;
    res.writeHead(status, headers);
    if (size === 0) {
      res.end();
      return;
    }
    const stream = fs.createReadStream(info.path, { start, end });
    stream.on('error', () => {
      try {
        res.destroy();
      } catch {
        /* already closed */
      }
    });
    stream.pipe(res);
    return;
  }

  // ---------- GET /api/file/parse ----------
  if (route === '/api/file/parse' && req.method === 'GET') {
    const info = requirePath(res, url);
    if (!info) return;
    const stat = statSafe(info.path);
    if (!stat) return fail(res, 404, 'NOT_FOUND', '文件不存在');

    const base = {
      kind: info.kind,
      mtimeMs: stat.mtimeMs,
      editable: editableFor(info.kind, info.ext),
    };
    const buffer = fs.readFileSync(info.path);

    if (info.kind === 'docx') {
      const parsed = await parseDocx(buffer);
      ok(res, { ...base, ...parsed });
      return;
    }
    if (info.kind === 'pptx') {
      const parsed = await parsePptx(buffer);
      ok(res, { ...base, ...parsed });
      return;
    }
    if (info.kind === 'sheet') {
      const parsed = await parseSheet(buffer, info.ext);
      ok(res, { ...base, ...parsed });
      return;
    }
    if (info.kind === 'markdown') {
      const content = buffer.toString('utf8');
      ok(res, { ...base, content, outline: markdownOutline(content) });
      return;
    }
    if (info.kind === 'html') {
      ok(res, { ...base, content: buffer.toString('utf8') });
      return;
    }
    if (info.kind === 'code') {
      const content = buffer.toString('utf8');
      ok(res, { ...base, content, ...highlightCode(content, info.ext) });
      return;
    }
    if (info.kind === 'office-pdf') {
      ok(res, {
        ...base,
        editable: false,
        pdfUrl: `/api/office/pdf?path=${encodeURIComponent(info.path)}`,
      });
      return;
    }
    ok(res, base);
    return;
  }

  // ---------- GET /api/office/pdf ----------
  if (route === '/api/office/pdf' && req.method === 'GET') {
    const info = requirePath(res, url);
    if (!info) return;
    const stat = statSafe(info.path);
    if (!stat) return fail(res, 404, 'NOT_FOUND', '文件不存在');
    const result = await convertToPdf(info.path, DATA_DIR, stat.mtimeMs);
    if (!result.ok) {
      fail(res, 503, result.code || 'CONVERT_FAILED', result.error || 'Office 转换失败');
      return;
    }
    serveFile(res, result.pdfPath, 'application/pdf');
    return;
  }

  // ---------- POST /api/file/save ----------
  if (route === '/api/file/save' && req.method === 'POST') {
    let body;
    try {
      body = JSON.parse(await readBody(req));
    } catch (error) {
      fail(res, 400, 'BAD_REQUEST', `请求体不是合法 JSON: ${String(error.message || error)}`);
      return;
    }

    const info = validatePath(body && body.path);
    if (!info.ok) {
      fail(res, 400, info.code, info.error);
      return;
    }
    const stat = statSafe(info.path);
    if (!stat) return fail(res, 404, 'NOT_FOUND', '文件不存在');

    const baseMtimeMs = Number(body.baseMtimeMs);
    if (Number.isFinite(baseMtimeMs)
      && Math.abs(stat.mtimeMs - baseMtimeMs) > 50
      && !body.force) {
      fail(res, 409, 'CONFLICT', '文件已被外部修改', { currentMtimeMs: stat.mtimeMs });
      return;
    }

    if (!editableFor(info.kind, info.ext)) {
      fail(res, 400, 'NOT_EDITABLE', '该文件类型不支持编辑保存');
      return;
    }

    const payload = body.payload || {};
    const originalBuffer = fs.readFileSync(info.path);
    let outputBuffer;
    let diff = [];

    try {
      if (info.kind === 'docx') {
        ({ buffer: outputBuffer, diff } = await patchDocx(originalBuffer, payload.edits || []));
      } else if (info.kind === 'pptx') {
        ({ buffer: outputBuffer, diff } = await patchPptx(
          originalBuffer,
          payload.edits || [],
          payload.noteEdits || [],
        ));
      } else if (info.kind === 'sheet') {
        ({ buffer: outputBuffer, diff } = await patchSheet(
          originalBuffer,
          info.ext,
          payload.sheets || [],
        ));
      } else {
        const content = String(payload.content ?? '');
        outputBuffer = Buffer.from(content, 'utf8');
        const before = originalBuffer.toString('utf8');
        if (before !== content) {
          const excerpt = (text) => (text.length > 800 ? `${text.slice(0, 800)}…` : text);
          diff = [{ label: info.name, before: excerpt(before), after: excerpt(content) }];
        }
      }
    } catch (error) {
      fail(res, 400, 'PATCH_FAILED', String(error && error.message ? error.message : error));
      return;
    }

    // Snapshot the pre-edit bytes for binary formats.
    if (['docx', 'pptx', 'sheet'].includes(info.kind)) {
      backupFile(info.path, DATA_DIR, originalBuffer);
    }

    const tempPath = path.join(
      path.dirname(info.path),
      `.${path.basename(info.path)}.${process.pid}.${crypto.randomBytes(6).toString('hex')}.tmp`,
    );
    try {
      fs.writeFileSync(tempPath, outputBuffer);
      fs.renameSync(tempPath, info.path);
    } catch (error) {
      try {
        fs.rmSync(tempPath, { force: true });
      } catch {
        /* best effort */
      }
      if (isLockError(error)) {
        fail(res, 423, 'LOCKED', '文件正被 Microsoft Office 占用，请先关闭后再按 Ctrl+S 保存');
      } else {
        fail(res, 500, 'WRITE_FAILED', String(error && error.message ? error.message : error));
      }
      return;
    }

    selfSaveTimes.set(info.path, Date.now());
    const after = statSafe(info.path);
    ok(res, { mtimeMs: after ? after.mtimeMs : stat.mtimeMs, diff });
    return;
  }

  // ---------- POST /api/file/open-external ----------
  if (route === '/api/file/open-external' && req.method === 'POST') {
    let body;
    try {
      body = JSON.parse(await readBody(req));
    } catch (error) {
      fail(res, 400, 'BAD_REQUEST', String(error && error.message ? error.message : error));
      return;
    }
    const info = validatePath(body && body.path);
    if (!info.ok) {
      fail(res, 400, info.code, info.error);
      return;
    }
    try {
      const child = spawn(
        'cmd.exe',
        ['/c', 'start', '""', `"${info.path}"`],
        { windowsHide: true, detached: true, stdio: 'ignore' },
      );
      child.on('error', () => {});
      child.unref();
    } catch (error) {
      fail(res, 500, 'OPEN_FAILED', String(error && error.message ? error.message : error));
      return;
    }
    ok(res);
    return;
  }

  // ---------- GET /api/file/watch (SSE) ----------
  if (route === '/api/file/watch' && req.method === 'GET') {
    const info = requirePath(res, url);
    if (!info) return;
    serveSse(req, res, info.path);
    return;
  }

  fail(res, 404, 'NOT_FOUND', '未知的 API 路由');
}

const VENDOR_FILES = {
  '/vendor/jszip.min.js': 'node_modules/jszip/dist/jszip.min.js',
  '/vendor/docx-preview.min.js': 'node_modules/docx-preview/dist/docx-preview.min.js',
  '/vendor/pdf.min.js': 'node_modules/pdfjs-dist/build/pdf.min.js',
  '/vendor/pdf.worker.min.js': 'node_modules/pdfjs-dist/build/pdf.worker.min.js',
  '/vendor/marked.min.js': 'node_modules/marked/marked.min.js',
  '/vendor/katex.min.js': 'node_modules/katex/dist/katex.min.js',
  '/vendor/katex.min.css': 'node_modules/katex/dist/katex.min.css',
  '/vendor/auto-render.min.js': 'node_modules/katex/dist/contrib/auto-render.min.js',
  '/vendor/hljs-light.css': 'node_modules/highlight.js/styles/github.min.css',
  '/vendor/hljs-dark.css': 'node_modules/highlight.js/styles/github-dark.min.css',
};

function preloadFile() {
  const candidates = [];
  if (process.env.ANTIGRAVITY_APP_DATA_DIR) {
    candidates.push(path.join(
      process.env.ANTIGRAVITY_APP_DATA_DIR,
      'lib', 'node_modules', 'sidecar_sdk', 'preload.js',
    ));
  }
  candidates.push(path.join(
    os.homedir(), '.gemini', 'antigravity',
    'lib', 'node_modules', 'sidecar_sdk', 'preload.js',
  ));
  for (const candidate of candidates) {
    if (statSafe(candidate)) return candidate;
  }
  return null;
}

const server = http.createServer(async (req, res) => {
  let url;
  try {
    url = new URL(req.url, 'http://127.0.0.1');
  } catch {
    fail(res, 400, 'BAD_REQUEST', '无效的 URL');
    return;
  }

  const route = url.pathname;

  if (route.startsWith('/api/')) {
    if (!authorized(url, req)) {
      fail(res, 401, 'UNAUTHORIZED', 'token 无效');
      return;
    }
    try {
      await handleApi(req, res, url);
    } catch (error) {
      if (!res.headersSent) {
        fail(res, 500, 'INTERNAL', String(error && error.message ? error.message : error));
      }
    }
    return;
  }

  if (req.method !== 'GET' && req.method !== 'HEAD') {
    res.writeHead(405, { 'Content-Type': 'text/plain; charset=utf-8' });
    res.end('Method Not Allowed');
    return;
  }

  if (route === '/' || route === '/index.html') {
    serveFile(res, path.join(ROOT, 'public', 'index.html'), 'text/html; charset=utf-8');
    return;
  }
  if (route === '/app.js') {
    serveFile(res, path.join(ROOT, 'public', 'app.js'), 'application/javascript; charset=utf-8');
    return;
  }
  if (route === '/style.css') {
    serveFile(res, path.join(ROOT, 'public', 'style.css'), 'text/css; charset=utf-8');
    return;
  }
  if (route === '/preload.js') {
    const file = preloadFile();
    if (!file) {
      const body = Buffer.from('/* standalone */', 'utf8');
      res.writeHead(200, {
        'Content-Type': 'application/javascript; charset=utf-8',
        'Content-Length': body.length,
        'X-Content-Type-Options': 'nosniff',
      });
      res.end(body);
      return;
    }
    serveFile(res, file, 'application/javascript; charset=utf-8');
    return;
  }

  if (Object.prototype.hasOwnProperty.call(VENDOR_FILES, route)) {
    serveFile(res, path.join(ROOT, VENDOR_FILES[route]), contentTypeFor(VENDOR_FILES[route]));
    return;
  }

  const vendorDirs = [
    ['/vendor/cmaps/', path.join(ROOT, 'node_modules', 'pdfjs-dist', 'cmaps')],
    ['/vendor/standard_fonts/', path.join(ROOT, 'node_modules', 'pdfjs-dist', 'standard_fonts')],
    ['/vendor/fonts/', path.join(ROOT, 'node_modules', 'katex', 'dist', 'fonts')],
  ];
  for (const [prefix, directory] of vendorDirs) {
    if (route.startsWith(prefix)) {
      const name = safeAssetName(route.slice(prefix.length));
      if (!name) {
        fail(res, 400, 'BAD_ASSET', '非法的资源名称');
        return;
      }
      serveFile(res, path.join(directory, name), contentTypeFor(name));
      return;
    }
  }

  res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
  res.end('Not Found');
});

server.listen(PORT, '127.0.0.1', () => {
  const address = server.address();
  const port = address && typeof address === 'object' ? address.port : PORT;
  process.stdout.write(`READY http://127.0.0.1:${port}\n`);
});
