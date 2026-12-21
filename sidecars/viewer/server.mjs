import http from 'node:http';
import fs from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import crypto from 'node:crypto';
import { spawn, execFile } from 'node:child_process';
import { fileURLToPath, pathToFileURL } from 'node:url';
import hljs from 'highlight.js';

import { validatePath, validateExternalOpenPath } from './lib/path-guard.mjs';
import { backupFile } from './lib/backup-store.mjs';
import { detectCapabilities, convertToPdf } from './lib/office-com.mjs';
import { parseDocx, patchDocx } from './lib/docx-editor.mjs';
import { parsePptx, patchPptx } from './lib/pptx-editor.mjs';
import { parseSheet, patchSheet, isSheetEditable } from './lib/sheet-editor.mjs';
import { createUpdateManager } from './lib/updater.mjs';

const ROOT = path.dirname(fileURLToPath(import.meta.url));
const PLUGIN_DIR = path.resolve(ROOT, '..', '..');
const PORT = Number(process.env.ANTIGRAVITY_SIDECAR_WEB_PORT || process.env.PORT || 0);
const TOKEN = process.env.ANTIGRAVITY_SIDECAR_UI_TOKEN || '';
const DATA_DIR = process.env.ANTIGRAVITY_EXECUTABLE_DATA_DIR
  || path.join(os.homedir(), '.gemini', 'antigravity', 'plugin_data', 'antigravity-quickdoc');
const RECENT_FILE = path.join(DATA_DIR, 'recent.json');
const DROP_DIR = path.join(os.tmpdir(), 'quickdoc-drops');

fs.mkdirSync(DATA_DIR, { recursive: true });

const updater = createUpdateManager({
  pluginDir: PLUGIN_DIR,
  dataDir: DATA_DIR,
});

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

function serveFile(req, res, filePath, contentType, isHead = false, cacheControl = 'no-cache') {
  const stat = statSafe(filePath);
  if (!stat) {
    res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
    res.end(isHead ? undefined : 'Not Found');
    return;
  }
  const etag = `W/"${stat.size.toString(16)}-${Math.trunc(stat.mtimeMs).toString(16)}"`;
  if (req && req.headers && req.headers['if-none-match'] === etag) {
    res.writeHead(304, {
      ETag: etag,
      'Cache-Control': cacheControl,
      'X-Content-Type-Options': 'nosniff',
    });
    res.end();
    return;
  }
  res.writeHead(200, {
    'Content-Type': contentType || contentTypeFor(filePath),
    'Content-Length': stat.size,
    ETag: etag,
    'X-Content-Type-Options': 'nosniff',
    'Cache-Control': cacheControl,
  });
  if (isHead) {
    res.end();
    return;
  }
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

function readBinaryBody(req, limit = 128 * 1024 * 1024) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let size = 0;
    let settled = false;
    req.on('data', (chunk) => {
      if (settled) return;
      size += chunk.length;
      if (size > limit) {
        settled = true;
        const err = new Error('拖入文件超过 128 MB 限制');
        err.code = 'PAYLOAD_TOO_LARGE';
        reject(err);
        req.resume();
        return;
      }
      chunks.push(chunk);
    });
    req.on('end', () => {
      if (settled) return;
      settled = true;
      resolve(Buffer.concat(chunks));
    });
    req.on('error', (err) => {
      if (settled) return;
      settled = true;
      reject(err);
    });
  });
}

function sanitizeDropFileName(raw) {
  const base = path.basename(String(raw || '').trim()).replace(/[\x00-\x1f<>:"/\\|?*]/g, '_').trim();
  if (!base || base === '.' || base === '..') return '';
  return base.slice(0, 180);
}

function pruneOldDrops(maxAgeMs = 24 * 60 * 60 * 1000) {
  try {
    if (!fs.existsSync(DROP_DIR)) return;
    const now = Date.now();
    for (const entry of fs.readdirSync(DROP_DIR)) {
      const full = path.join(DROP_DIR, entry);
      try {
        const st = fs.statSync(full);
        if (now - st.mtimeMs > maxAgeMs) {
          fs.rmSync(full, { recursive: true, force: true });
        }
      } catch { /* best effort */ }
    }
  } catch { /* best effort */ }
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
  if (String(ext || '').toLowerCase() === '.svg') return true;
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
  let fenceChar = '';
  let fenceLen = 0;
  for (const line of String(content).split(/\r?\n/)) {
    lineNumber += 1;
    const fenceMatch = line.match(/^\s*(`{3,}|~{3,})(.*)$/);
    if (fenceMatch) {
      const ch = fenceMatch[1][0];
      const len = fenceMatch[1].length;
      if (!fenceChar) {
        fenceChar = ch;
        fenceLen = len;
        continue;
      }
      if (ch === fenceChar && len >= fenceLen && fenceMatch[2].trim() === '') {
        fenceChar = '';
        fenceLen = 0;
        continue;
      }
    }
    if (fenceChar) continue;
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
  const escapeHtml = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  // Avoid blocking Node event loop on huge or minified files
  if (content.length > 150 * 1024 || (!language && content.length > 40 * 1024)) {
    return {
      language: language || 'plaintext',
      highlightedHtml: `<pre><code class="hljs">${escapeHtml(content)}</code></pre>`,
    };
  }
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
      highlightedHtml: `<pre><code class="hljs">${escapeHtml(content)}</code></pre>`,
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

// Hard cap on concurrent SSE streams so legacy/cached clients can NEVER
// saturate Chromium's 6-connection-per-origin HTTP/1.1 pool.
const MAX_SSE_CLIENTS = 2;
const activeSseClients = new Set();

function serveSse(req, res, filePath) {
  let debounceTimer = null;
  let watcher = null;
  let closed = false;
  let ping = null;

  const cleanup = (endResponse = false) => {
    if (closed) return;
    closed = true;
    activeSseClients.delete(client);
    if (debounceTimer) clearTimeout(debounceTimer);
    if (ping) clearInterval(ping);
    if (watcher) {
      try {
        watcher.close();
      } catch {
        /* already closed */
      }
    }
    if (endResponse && !res.writableEnded && !res.destroyed) {
      try {
        res.end();
      } catch {
        /* ignore */
      }
    }
  };

  const client = { close: () => cleanup(true) };
  while (activeSseClients.size >= MAX_SSE_CLIENTS) {
    const oldest = activeSseClients.values().next().value;
    if (!oldest) break;
    oldest.close();
  }
  activeSseClients.add(client);

  res.writeHead(200, {
    'Content-Type': 'text/event-stream; charset=utf-8',
    'Cache-Control': 'no-cache, no-transform',
    Connection: 'keep-alive',
    'X-Accel-Buffering': 'no',
    'X-Content-Type-Options': 'nosniff',
  });
  if (typeof res.flushHeaders === 'function') res.flushHeaders();
  const safeWrite = (chunk) => {
    if (closed || res.writableEnded || res.destroyed) return;
    try {
      res.write(chunk);
    } catch {
      cleanup(false);
    }
  };
  safeWrite(': connected\n\n');

  const notify = () => {
    if (closed) return;
    const lastSave = selfSaveTimes.get(filePath) || 0;
    if (Date.now() - lastSave < 1500) return;
    const stat = statSafe(filePath);
    if (!stat) return;
    safeWrite(`event: changed\ndata: ${JSON.stringify({ mtimeMs: stat.mtimeMs })}\n\n`);
  };

  const schedule = () => {
    if (closed) return;
    if (debounceTimer) clearTimeout(debounceTimer);
    debounceTimer = setTimeout(notify, 400);
  };

  try {
    watcher = fs.watch(filePath, { persistent: false }, schedule);
  } catch {
    safeWrite(': watch unavailable\n\n');
  }

  ping = setInterval(() => {
    safeWrite(': ping\n\n');
  }, 25000);

  req.on('close', () => cleanup(false));
  res.on('close', () => cleanup(false));
}

const STRIP_LAUNCH_ENV = new Set([
  'ELECTRON_RUN_AS_NODE',
  'ELECTRON_NO_ASAR',
  'ELECTRON_NO_ATTACH_CONSOLE',
  'NODE_OPTIONS',
  'NODE_CHANNEL_FD',
  'NODE_CHANNEL_SERIALIZATION_MODE',
  'ANTIGRAVITY_SIDECAR_UI_TOKEN',
  'ANTIGRAVITY_CSRF_TOKEN',
  'ANTIGRAVITY_LS_ADDRESS',
  'ANTIGRAVITY_AGENTAPI_EXE',
]);

/** Build a clean environment for launching desktop apps (strips ELECTRON_RUN_AS_NODE & host tokens). */
function cleanDesktopLaunchEnv(extra = {}) {
  const env = {};
  for (const [k, v] of Object.entries(process.env)) {
    if (STRIP_LAUNCH_ENV.has(k.toUpperCase())) continue;
    env[k] = v;
  }
  return Object.assign(env, extra);
}

function openWithDefaultApp(filePath) {
  return new Promise((resolve, reject) => {
    if (process.platform === 'win32') {
      const psScript = [
        '$ErrorActionPreference = "Stop"',
        '[Console]::OutputEncoding = [System.Text.Encoding]::UTF8',
        'Remove-Item Env:ELECTRON_RUN_AS_NODE -ErrorAction SilentlyContinue',
        '$p = $env:QD_OPEN_PATH',
        '$ext = [System.IO.Path]::GetExtension($p).ToLowerInvariant()',
        '$verb = ""',
        '$forceOpenWith = $false',
        '# Guard against script-host open verbs (e.g. .js -> WScript.exe, .py -> py.exe) that would execute code instead of opening an editor',
        '$scriptLikeExts = @(".js",".mjs",".cjs",".py",".sh",".rb",".php",".pl",".lua")',
        'if ($scriptLikeExts -contains $ext) {',
        '  try {',
        '    Add-Type -TypeDefinition @"',
        'using System;',
        'using System.Runtime.InteropServices;',
        'using System.Text;',
        'public static class QdAssoc {',
        '  [DllImport("Shlwapi.dll", CharSet = CharSet.Unicode)]',
        '  public static extern uint AssocQueryString(uint flags, uint str, string pszAssoc, string pszExtra, [Out] StringBuilder pszOut, [In, Out] ref uint pcchOut);',
        '  public static string Cmd(string ext, string verb) {',
        '    string v = string.IsNullOrEmpty(verb) ? null : verb;',
        '    uint len = 0;',
        '    AssocQueryString(0, 1, ext, v, null, ref len);',
        '    if (len == 0) return "";',
        '    var sb = new StringBuilder((int)len);',
        '    return AssocQueryString(0, 1, ext, v, sb, ref len) == 0 ? sb.ToString() : "";',
        '  }',
        '}',
        '"@ -ErrorAction SilentlyContinue',
        '    $openCmd = [QdAssoc]::Cmd($ext, "")',
        "    $interpRe = '(?i)(^|[\\\\/\"\\s])(wscript|cscript|mshta|cmd|powershell|pwsh|py|python|pythonw|node|sh|bash|ruby|php)(\\.exe)?([\"\\s]|$)'",
        '    if ($openCmd -and ($openCmd -match $interpRe)) {',
        '      $editCmd = [QdAssoc]::Cmd($ext, "edit")',
        '      if ($editCmd -and -not ($editCmd -match $interpRe)) {',
        '        $verb = "edit"',
        '      } else {',
        '        $forceOpenWith = $true',
        '      }',
        '    }',
        '  } catch {}',
        '}',
        'try {',
        '  if ($forceOpenWith) {',
        '    Start-Process -FilePath "rundll32.exe" -ArgumentList @("shell32.dll,OpenAs_RunDLL", $p)',
        '  } else {',
        '    $psi = New-Object System.Diagnostics.ProcessStartInfo',
        '    $psi.FileName = $p',
        '    $psi.WorkingDirectory = [System.IO.Path]::GetDirectoryName($p)',
        '    $psi.UseShellExecute = $true',
        '    $psi.WindowStyle = [System.Diagnostics.ProcessWindowStyle]::Normal',
        '    if ($verb) { $psi.Verb = $verb }',
        '    [System.Diagnostics.Process]::Start($psi) | Out-Null',
        '  }',
        '} catch {',
        '  $ex = $_.Exception',
        '  if ($ex -and $ex.InnerException) { $ex = $ex.InnerException }',
        '  if ($ex -is [System.ComponentModel.Win32Exception] -and $ex.NativeErrorCode -eq 1155) {',
        '    Start-Process -FilePath "rundll32.exe" -ArgumentList @("shell32.dll,OpenAs_RunDLL", $p)',
        '  } else { throw }',
        '}',
      ].join('\n');
      const encoded = Buffer.from(psScript, 'utf16le').toString('base64');
      let settled = false;
      let stderr = '';
      const finish = (err) => {
        if (settled) return;
        settled = true;
        clearTimeout(timer);
        if (err) reject(err);
        else resolve();
      };
      const childEnv = cleanDesktopLaunchEnv({ QD_OPEN_PATH: filePath });
      const child = spawn(
        'powershell.exe',
        ['-NoProfile', '-NonInteractive', '-WindowStyle', 'Hidden', '-EncodedCommand', encoded],
        {
          env: childEnv,
          windowsHide: true,
          stdio: ['ignore', 'ignore', 'pipe'],
        },
      );
      const timer = setTimeout(() => finish(null), 6000);
      child.stderr.on('data', (chunk) => { stderr += chunk.toString('utf8'); });
      child.on('error', (err) => {
        try {
          const fallback = spawn('explorer.exe', [filePath], {
            env: cleanDesktopLaunchEnv(),
            windowsHide: true,
            detached: true,
            stdio: 'ignore',
          });
          fallback.on('error', (e2) => finish(e2));
          fallback.unref();
          finish(null);
        } catch (e2) {
          finish(err || e2);
        }
      });
      child.on('close', (code) => {
        if (code === 0) finish(null);
        else finish(new Error((stderr || '').trim() || `系统打开失败 (exit ${code})`));
      });
      return;
    }

    const cmd = process.platform === 'darwin' ? 'open' : 'xdg-open';
    try {
      const child = spawn(cmd, [filePath], { env: cleanDesktopLaunchEnv(), detached: true, stdio: 'ignore' });
      child.on('error', (err) => reject(err));
      child.unref();
      resolve();
    } catch (err) {
      reject(err);
    }
  });
}

function validateExternalUrl(raw) {
  if (typeof raw !== 'string') return { ok: false, error: '链接不能为空' };
  const trimmed = raw.trim();
  if (!trimmed || trimmed.length > 4096 || /[\r\n\0]/.test(trimmed)) {
    return { ok: false, error: '无效的链接格式' };
  }
  let parsed;
  try {
    parsed = new URL(trimmed);
  } catch {
    return { ok: false, error: '无法解析链接地址' };
  }
  const proto = parsed.protocol.toLowerCase();
  if (proto !== 'http:' && proto !== 'https:' && proto !== 'mailto:') {
    return { ok: false, error: `出于安全原因，不支持打开 ${proto} 协议链接` };
  }
  return { ok: true, url: parsed.href };
}

function openExternalUrl(urlStr) {
  return new Promise((resolve, reject) => {
    if (process.platform === 'win32') {
      const psScript = [
        '$ErrorActionPreference = "Stop"',
        '[Console]::OutputEncoding = [System.Text.Encoding]::UTF8',
        'Remove-Item Env:ELECTRON_RUN_AS_NODE -ErrorAction SilentlyContinue',
        '$psi = New-Object System.Diagnostics.ProcessStartInfo',
        '$psi.FileName = $env:QD_OPEN_URL',
        '$psi.UseShellExecute = $true',
        '$psi.WindowStyle = [System.Diagnostics.ProcessWindowStyle]::Normal',
        '[System.Diagnostics.Process]::Start($psi) | Out-Null',
      ].join('\n');
      const encoded = Buffer.from(psScript, 'utf16le').toString('base64');
      let settled = false;
      let stderr = '';
      const finish = (err) => {
        if (settled) return;
        settled = true;
        clearTimeout(timer);
        if (err) reject(err);
        else resolve();
      };
      const child = spawn(
        'powershell.exe',
        ['-NoProfile', '-NonInteractive', '-WindowStyle', 'Hidden', '-EncodedCommand', encoded],
        {
          env: cleanDesktopLaunchEnv({ QD_OPEN_URL: urlStr }),
          windowsHide: true,
          stdio: ['ignore', 'ignore', 'pipe'],
        },
      );
      const timer = setTimeout(() => finish(null), 6000);
      child.stderr.on('data', (chunk) => { stderr += chunk.toString('utf8'); });
      child.on('error', (err) => finish(err));
      child.on('close', (code) => {
        if (code === 0) finish(null);
        else finish(new Error((stderr || '').trim() || `打开链接失败 (exit ${code})`));
      });
      return;
    }
    const cmd = process.platform === 'darwin' ? 'open' : 'xdg-open';
    try {
      const child = spawn(cmd, [urlStr], { env: cleanDesktopLaunchEnv(), detached: true, stdio: 'ignore' });
      child.on('error', (err) => reject(err));
      child.unref();
      resolve();
    } catch (err) {
      reject(err);
    }
  });
}

function isAgentApiAvailable() {
  return Boolean(process.env.ANTIGRAVITY_LS_ADDRESS && process.env.ANTIGRAVITY_CSRF_TOKEN);
}

function execAgentApi(args, { projectId } = {}) {
  return new Promise((resolve, reject) => {
    const env = { ...process.env };
    if (projectId) env.ANTIGRAVITY_PROJECT_ID = String(projectId);
    const exe = process.env.ANTIGRAVITY_AGENTAPI_EXE;
    const file = exe || 'agentapi';
    const execArgs = exe ? ['agentapi', ...args] : args;
    execFile(
      file,
      execArgs,
      {
        encoding: 'utf8',
        env,
        windowsHide: true,
        timeout: 15000,
        maxBuffer: 4 * 1024 * 1024,
      },
      (err, stdout, stderr) => {
        if (err) {
          const detail = String(stderr || err.message || err).trim();
          reject(new Error(detail || 'agentapi 调用失败'));
          return;
        }
        const trimmed = String(stdout || '').trim();
        if (!trimmed) {
          resolve({});
          return;
        }
        try {
          resolve(JSON.parse(trimmed));
        } catch {
          resolve({ raw: trimmed });
        }
      },
    );
  });
}

function isValidConvId(id) {
  return typeof id === 'string' && id.length > 0 && id.length <= 128 && !id.startsWith('-') && /^[A-Za-z0-9._:-]+$/.test(id);
}

async function handleSidecarRoute(req, res, route) {
  let body = {};
  try {
    const raw = await readBody(req, 2 * 1024 * 1024);
    body = raw ? JSON.parse(raw) : {};
  } catch (error) {
    fail(res, 400, 'BAD_REQUEST', `请求体不是合法 JSON: ${String(error && error.message ? error.message : error)}`);
    return;
  }

  if (route === '/_sidecar/get-conversation-metadata') {
    const convId = body && body.conversationId;
    if (!isAgentApiAvailable() || !isValidConvId(convId)) {
      json(res, 200, { response: {} });
      return;
    }
    try {
      const data = await execAgentApi(['get-conversation-metadata', convId]);
      json(res, 200, data);
    } catch (error) {
      fail(res, 502, 'AGENTAPI_FAILED', String(error && error.message ? error.message : error));
    }
    return;
  }

  if (route === '/_sidecar/send-message') {
    const convId = (body && body.conversationId) || process.env.ANTIGRAVITY_CONVERSATION_ID || '';
    const message = typeof (body && body.message) === 'string' ? body.message : '';
    const projectId = typeof (body && body.projectId) === 'string' ? body.projectId : '';
    const title = typeof (body && body.title) === 'string' ? body.title : '';
    if (!isAgentApiAvailable()) {
      fail(res, 503, 'AGENTAPI_UNAVAILABLE', '当前未连接到 Antigravity 对话服务');
      return;
    }
    if (!isValidConvId(convId)) {
      fail(res, 400, 'MISSING_CONVERSATION', '当前面板未绑定对话 ID');
      return;
    }
    if (!message.trim()) {
      fail(res, 400, 'EMPTY_MESSAGE', '消息内容不能为空');
      return;
    }
    try {
      const args = ['send-message', '--as-user'];
      if (title.trim()) args.push('--title', title.trim());
      args.push(convId, message);
      const data = await execAgentApi(args, { projectId });
      json(res, 200, { ok: true, ...data });
    } catch (error) {
      fail(res, 502, 'SEND_FAILED', String(error && error.message ? error.message : error));
    }
    return;
  }

  fail(res, 404, 'NOT_FOUND', '未知的 sidecar 路由');
}

async function buildFileMeta(info, stat) {
  const needsCom = info.kind === 'docx' || info.kind === 'pptx' || info.kind === 'office-pdf';
  const capabilities = needsCom
    ? await detectCapabilities()
    : { hasWordCom: false, hasPptCom: false, hasExcelCom: false };
  recordRecent(info);
  return {
    path: info.path,
    name: info.name,
    ext: info.ext,
    kind: info.kind,
    editable: editableFor(info.kind, info.ext),
    exactPdfAvailable: exactPdfFor(info.kind, capabilities),
    size: stat.size,
    mtimeMs: stat.mtimeMs,
    uri: pathToFileURL(info.path).href,
  };
}

async function buildFileParse(info, stat) {
  const base = {
    kind: info.kind,
    mtimeMs: stat.mtimeMs,
    editable: editableFor(info.kind, info.ext),
  };

  if (info.kind === 'office-pdf') {
    return {
      ...base,
      editable: false,
      pdfUrl: `/api/office/pdf?path=${encodeURIComponent(info.path)}`,
    };
  }
  const isSvgFile = info.kind === 'image' && info.ext === '.svg';
  if (info.kind === 'pdf' || (info.kind === 'image' && !isSvgFile) || info.kind === 'video' || info.kind === 'audio') {
    return base;
  }

  // Protect against huge text files (> 5 MB)
  const MAX_TEXT_BYTES = 5 * 1024 * 1024;
  if ((info.kind === 'markdown' || info.kind === 'html' || info.kind === 'code' || isSvgFile) && stat.size > MAX_TEXT_BYTES) {
    const fd = fs.openSync(info.path, 'r');
    try {
      const chunk = Buffer.alloc(512 * 1024);
      const bytesRead = fs.readSync(fd, chunk, 0, chunk.length, 0);
      const content = chunk.subarray(0, bytesRead).toString('utf8') + '\n\n...（文件超过 5MB，已截断为只读预览；请点击右上角 ↗ 用外部程序打开）';
      return { ...base, editable: false, truncated: true, content };
    } finally {
      fs.closeSync(fd);
    }
  }

  const buffer = fs.readFileSync(info.path);
  if (isSvgFile) {
    return { ...base, content: buffer.toString('utf8') };
  }

  if (info.kind === 'docx') {
    const parsed = await parseDocx(buffer);
    return { ...base, ...parsed };
  }
  if (info.kind === 'pptx') {
    const parsed = await parsePptx(buffer);
    return { ...base, ...parsed };
  }
  if (info.kind === 'sheet') {
    const parsed = await parseSheet(buffer, info.ext);
    return { ...base, ...parsed };
  }
  if (info.kind === 'markdown') {
    const content = buffer.toString('utf8');
    return { ...base, content, outline: markdownOutline(content) };
  }
  if (info.kind === 'html') {
    return { ...base, content: buffer.toString('utf8') };
  }
  if (info.kind === 'code') {
    const content = buffer.toString('utf8');
    return { ...base, content, ...highlightCode(content, info.ext) };
  }
  return base;
}

async function handleApi(req, res, url) {
  const route = url.pathname;

  // ---------- GET /api/info ----------
  if (route === '/api/info' && req.method === 'GET') {
    const capabilities = await detectCapabilities();
    ok(res, {
      version: updater.getCurrentVersion(),
      hasWordCom: capabilities.hasWordCom,
      hasPptCom: capabilities.hasPptCom,
      hasAgentApi: isAgentApiAvailable(),
      recentFiles,
    });
    return;
  }

  // ---------- Update notifier & one-click updater ----------
  if (route === '/api/update/status' && req.method === 'GET') {
    updater.maybeTriggerBackgroundCheck();
    ok(res, updater.getStatus());
    return;
  }

  if (route === '/api/update/check' && req.method === 'POST') {
    const result = await updater.checkForUpdates({ force: true });
    ok(res, { ...result.status, checkOk: result.ok, checkError: result.error || '' });
    return;
  }

  if (route === '/api/update/dismiss' && req.method === 'POST') {
    let body = {};
    try {
      const raw = await readBody(req, 16 * 1024);
      if (raw && raw.trim()) body = JSON.parse(raw);
    } catch (error) {
      fail(res, 400, 'BAD_REQUEST', String(error && error.message ? error.message : error));
      return;
    }
    const result = updater.dismissVersion(body && body.version);
    if (!result.ok) {
      fail(res, 400, 'INVALID_VERSION', result.error || '无效的版本号');
      return;
    }
    ok(res, result.status);
    return;
  }

  if (route === '/api/update/remind-later' && req.method === 'POST') {
    let body = {};
    try {
      const raw = await readBody(req, 16 * 1024);
      if (raw && raw.trim()) body = JSON.parse(raw);
    } catch (error) {
      fail(res, 400, 'BAD_REQUEST', String(error && error.message ? error.message : error));
      return;
    }
    const hours = Number(body && body.hours);
    const durationMs = Number.isFinite(hours) && hours > 0 ? hours * 60 * 60 * 1000 : undefined;
    const result = updater.remindLater(body && body.version, durationMs);
    if (!result.ok) {
      fail(res, 400, 'INVALID_VERSION', result.error || '无效的版本号');
      return;
    }
    ok(res, result.status);
    return;
  }

  if (route === '/api/update/install' && req.method === 'POST') {
    let body = {};
    try {
      const raw = await readBody(req, 16 * 1024);
      if (raw && raw.trim()) body = JSON.parse(raw);
    } catch (error) {
      fail(res, 400, 'BAD_REQUEST', String(error && error.message ? error.message : error));
      return;
    }
    const started = updater.startInstall();
    if (!started.ok && started.alreadyRunning) {
      fail(res, 409, 'ALREADY_INSTALLING', '正在安装更新，请稍候', { status: started.status });
      return;
    }
    if (body && body.sync === true) {
      const done = await started.promise;
      if (!done.ok) {
        fail(res, 500, done.code || 'INSTALL_FAILED', done.error || '更新安装失败', {
          rolledBack: Boolean(done.rolledBack),
          status: done.status,
        });
        return;
      }
      ok(res, done);
      return;
    }
    ok(res, { started: true, status: started.status });
    return;
  }

  if (route === '/api/update/restart' && req.method === 'POST') {
    if (updater.isInstalling()) {
      fail(res, 409, 'INSTALL_IN_PROGRESS', '正在安装更新，请待安装完成后再重启');
      return;
    }
    const st = updater.getStatus();
    if (!st.pendingRestart && st.installState.phase !== 'installed') {
      fail(res, 409, 'NO_PENDING_UPDATE', '当前没有待重启生效的新版本');
      return;
    }
    ok(res, { restarting: true, installedVersion: st.installedVersion });
    updater.stopScheduler();
    setTimeout(() => {
      try {
        server.close(() => process.exit(0));
        if (typeof server.closeAllConnections === 'function') server.closeAllConnections();
      } catch {
        process.exit(0);
      }
      setTimeout(() => process.exit(0), 600).unref();
    }, 200).unref();
    return;
  }

  // ---------- GET /api/file/open (single round-trip meta + parse + recent) ----------
  if (route === '/api/file/open' && req.method === 'GET') {
    const info = requirePath(res, url);
    if (!info) return;
    const stat = statSafe(info.path);
    if (!stat) return fail(res, 404, 'NOT_FOUND', '文件不存在');
    const [meta, parse] = await Promise.all([
      buildFileMeta(info, stat),
      buildFileParse(info, stat),
    ]);
    ok(res, { meta, parse, recentFiles });
    return;
  }

  // ---------- GET /api/file/stat (lightweight hot-reload check, zero held sockets) ----------
  if (route === '/api/file/stat' && req.method === 'GET') {
    const info = requirePath(res, url);
    if (!info) return;
    const stat = statSafe(info.path);
    if (!stat) return fail(res, 404, 'NOT_FOUND', '文件不存在');
    const lastSave = selfSaveTimes.get(info.path) || 0;
    ok(res, {
      mtimeMs: stat.mtimeMs,
      size: stat.size,
      selfSaved: Date.now() - lastSave < 1500,
    });
    return;
  }

  // ---------- GET /api/file/meta ----------
  if (route === '/api/file/meta' && req.method === 'GET') {
    const info = requirePath(res, url);
    if (!info) return;
    const stat = statSafe(info.path);
    if (!stat) return fail(res, 404, 'NOT_FOUND', '文件不存在');
    ok(res, await buildFileMeta(info, stat));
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

  // ---------- GET /api/file/html-preview (sandboxed read-only find/scroll/zoom bridge) ----------
  if (route === '/api/file/html-preview' && req.method === 'GET') {
    const info = requirePath(res, url);
    if (!info) return;
    if (info.kind !== 'html') {
      fail(res, 400, 'BAD_KIND', '仅支持 HTML 预览桥接');
      return;
    }
    const stat = statSafe(info.path);
    if (!stat) return fail(res, 404, 'NOT_FOUND', '文件不存在');
    const rawHtml = fs.readFileSync(info.path, 'utf8');
    const bridge = `<style data-qd-bridge="1">::highlight(quickdoc-find){background:rgba(255,214,10,.45);color:inherit}::highlight(quickdoc-find-active){background:rgba(255,149,0,.78);color:#111}@keyframes qdHtmlFlash{0%{background-color:rgba(47,111,235,.26)}100%{background-color:transparent}}.qd-html-flash{animation:qdHtmlFlash 1.5s ease-out}</style><script data-qd-bridge="1">(function(){
var matches=[],activeIdx=0,curZoom=1;
function clearHl(){if(window.CSS&&CSS.highlights){try{CSS.highlights.delete('quickdoc-find');CSS.highlights.delete('quickdoc-find-active');}catch(e){}}}
function scrollRange(r){if(!r)return;var rect=r.getBoundingClientRect();if(!rect||(!rect.width&&!rect.height)){var p=r.startContainer&&r.startContainer.parentElement;if(p)rect=p.getBoundingClientRect();}if(!rect)return;var curY=window.scrollY||document.documentElement.scrollTop||0;var curX=window.scrollX||document.documentElement.scrollLeft||0;var ty=Math.max(0,curY*curZoom+rect.top-window.innerHeight*0.38)/curZoom;var tx=rect.left<20||rect.right>window.innerWidth-20?Math.max(0,(curX*curZoom+rect.left-window.innerWidth*0.35)/curZoom):curX;window.scrollTo({top:ty,left:tx,behavior:'smooth'});}
function applyActive(){if(!matches.length)return;var r=matches[activeIdx];if(window.CSS&&CSS.highlights&&window.Highlight){try{var h=new Highlight();h.add(r);CSS.highlights.set('quickdoc-find-active',h);}catch(e){}}scrollRange(r);}
function runFind(term,cs,idx){clearHl();matches=[];activeIdx=0;if(!term||!document.body){parent.postMessage({type:'qd:find-result',total:0,index:0},'*');return;}var needle=cs?term:term.toLowerCase();var w=document.createTreeWalker(document.body,NodeFilter.SHOW_TEXT,{acceptNode:function(n){if(!n.nodeValue)return NodeFilter.FILTER_REJECT;var p=n.parentElement;if(!p||p.closest('script,style,[data-qd-bridge]'))return NodeFilter.FILTER_REJECT;return NodeFilter.FILTER_ACCEPT;}});var node;while((node=w.nextNode())){var t=cs?node.nodeValue:node.nodeValue.toLowerCase();var pos=0,hit;while((hit=t.indexOf(needle,pos))>=0){var r=document.createRange();r.setStart(node,hit);r.setEnd(node,hit+term.length);matches.push(r);pos=hit+Math.max(1,term.length);}}if(window.CSS&&CSS.highlights&&window.Highlight&&matches.length){try{var hl=new Highlight();for(var i=0;i<matches.length;i++)hl.add(matches[i]);CSS.highlights.set('quickdoc-find',hl);}catch(e){}}if(matches.length){activeIdx=typeof idx==='number'?((idx%matches.length)+matches.length)%matches.length:0;applyActive();}parent.postMessage({type:'qd:find-result',total:matches.length,index:activeIdx},'*');}
function jumpAnchor(anc){if(!anc)return;var id=String(anc).replace(/^#/,'');var dec=id;try{dec=decodeURIComponent(id);}catch(e){}var el=document.getElementById(id)||document.getElementById(dec)||document.querySelector('[name="'+CSS.escape(dec)+'"]');if(!el){var want=dec.trim().toLowerCase().replace(/\\s+/g,'-');var hs=document.querySelectorAll('h1,h2,h3,h4,h5,h6,[id]');for(var i=0;i<hs.length;i++){var ht=(hs[i].textContent||'').trim().toLowerCase().replace(/\\s+/g,'-');if(ht===want||ht.indexOf(want)>=0){el=hs[i];break;}}}if(el){el.scrollIntoView({behavior:'smooth',block:'center'});el.classList.remove('qd-html-flash');void el.offsetWidth;el.classList.add('qd-html-flash');}}
window.addEventListener('message',function(ev){var d=ev&&ev.data;if(!d||typeof d!=='object')return;if(d.type==='qd:find')runFind(d.term,!!d.caseSensitive,d.index);else if(d.type==='qd:find-step'){if(matches.length){activeIdx=((activeIdx+(d.delta||1))%matches.length+matches.length)%matches.length;applyActive();parent.postMessage({type:'qd:find-result',total:matches.length,index:activeIdx},'*');}}else if(d.type==='qd:find-clear'){clearHl();matches=[];activeIdx=0;}else if(d.type==='qd:set-zoom'){var nz=Math.max(0.5,Math.min(3,Number(d.zoom)||1));var prev=curZoom||1;var y=window.scrollY||document.documentElement.scrollTop||0;curZoom=nz;document.documentElement.style.zoom=String(nz);window.scrollTo(window.scrollX||0,Math.max(0,y*(nz/prev)));}else if(d.type==='qd:restore-scroll'){window.scrollTo(0,Math.max(0,Number(d.scrollTop)||0));}else if(d.type==='qd:jump-anchor'){jumpAnchor(d.anchor);}});
var stTimer=0;window.addEventListener('scroll',function(){clearTimeout(stTimer);stTimer=setTimeout(function(){parent.postMessage({type:'qd:html-scroll',scrollTop:Math.round(window.scrollY||document.documentElement.scrollTop||0)},'*');},60);},{passive:true});
window.addEventListener('wheel',function(e){if(e.ctrlKey||e.metaKey){e.preventDefault();parent.postMessage({type:'qd:html-wheel-zoom',deltaY:e.deltaY},'*');}},{passive:false});
window.addEventListener('keydown',function(e){var mod=e.ctrlKey||e.metaKey;if(mod&&(e.key==='f'||e.key==='F'||e.key==='o'||e.key==='O'||e.key==='p'||e.key==='P')){e.preventDefault();parent.postMessage({type:'qd:shortcut',key:e.key.toLowerCase()},'*');}else if(e.altKey&&!mod&&(e.key==='ArrowLeft'||e.key==='ArrowRight')){e.preventDefault();parent.postMessage({type:'qd:shortcut',key:e.key},'*');}else if(!mod&&e.key==='Escape'){parent.postMessage({type:'qd:shortcut',key:'Escape'},'*');}});
function notifyReady(){parent.postMessage({type:'qd:html-ready',scrollTop:Math.round(window.scrollY||document.documentElement.scrollTop||0)},'*');}
if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',notifyReady);else notifyReady();
})();<\/script>`;
    const injectAt = rawHtml.search(/<\/body\s*>/i);
    const outHtml = injectAt >= 0
      ? (rawHtml.slice(0, injectAt) + bridge + rawHtml.slice(injectAt))
      : (rawHtml + bridge);
    const bodyBuf = Buffer.from(outHtml, 'utf8');
    res.writeHead(200, {
      'Content-Type': 'text/html; charset=utf-8',
      'Content-Length': bodyBuf.length,
      'Cache-Control': 'no-store',
      'X-Content-Type-Options': 'nosniff',
    });
    res.end(bodyBuf);
    return;
  }

  // ---------- GET /api/file/parse ----------
  if (route === '/api/file/parse' && req.method === 'GET') {
    const info = requirePath(res, url);
    if (!info) return;
    const stat = statSafe(info.path);
    if (!stat) return fail(res, 404, 'NOT_FOUND', '文件不存在');
    ok(res, await buildFileParse(info, stat));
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
    serveFile(req, res, result.pdfPath, 'application/pdf');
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
          payload.ops || [],
        ));
      } else if (info.kind === 'sheet') {
        const sheetInput = (Array.isArray(payload.edits) || Array.isArray(payload.ops))
          ? { edits: payload.edits || [], ops: payload.ops || [], sheets: payload.sheets }
          : (payload.sheets || []);
        ({ buffer: outputBuffer, diff } = await patchSheet(
          originalBuffer,
          info.ext,
          sheetInput,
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
    const info = validateExternalOpenPath(body && body.path);
    if (!info.ok) {
      fail(res, 400, info.code, info.error);
      return;
    }
    const stat = statSafe(info.path);
    if (!stat) {
      fail(res, 404, 'NOT_FOUND', '文件不存在');
      return;
    }
    try {
      await openWithDefaultApp(info.path);
    } catch (error) {
      fail(res, 500, 'OPEN_FAILED', String(error && error.message ? error.message : error));
      return;
    }
    ok(res);
    return;
  }

  // ---------- POST /api/open-url ----------
  if (route === '/api/open-url' && req.method === 'POST') {
    let body;
    try {
      body = JSON.parse(await readBody(req, 64 * 1024));
    } catch (error) {
      fail(res, 400, 'BAD_REQUEST', String(error && error.message ? error.message : error));
      return;
    }
    const checked = validateExternalUrl(body && body.url);
    if (!checked.ok) {
      fail(res, 400, 'INVALID_URL', checked.error);
      return;
    }
    try {
      await openExternalUrl(checked.url);
    } catch (error) {
      fail(res, 500, 'OPEN_URL_FAILED', String(error && error.message ? error.message : error));
      return;
    }
    ok(res, { url: checked.url });
    return;
  }

  // ---------- POST /api/file/resolve-link ----------
  if (route === '/api/file/resolve-link' && req.method === 'POST') {
    let body;
    try {
      body = JSON.parse(await readBody(req, 64 * 1024));
    } catch (error) {
      fail(res, 400, 'BAD_REQUEST', String(error && error.message ? error.message : error));
      return;
    }
    const baseInfo = validatePath(body && body.basePath);
    if (!baseInfo.ok) {
      fail(res, 400, baseInfo.code, baseInfo.error);
      return;
    }
    const rawHref = typeof (body && body.href) === 'string' ? body.href.trim() : '';
    if (!rawHref) {
      fail(res, 400, 'INVALID_LINK', '链接路径不能为空');
      return;
    }
    const hashIdx = rawHref.indexOf('#');
    const rawPart = hashIdx >= 0 ? rawHref.slice(0, hashIdx) : rawHref;
    const rawAnchor = hashIdx >= 0 ? rawHref.slice(hashIdx + 1) : '';
    let anchor = rawAnchor;
    try {
      anchor = decodeURIComponent(rawAnchor);
    } catch { /* keep raw */ }

    const queryIdx = rawPart.indexOf('?');
    let filePart = queryIdx >= 0 ? rawPart.slice(0, queryIdx) : rawPart;
    try {
      filePart = decodeURIComponent(filePart);
    } catch { /* keep raw */ }

    if (!filePart) {
      ok(res, {
        resolvedPath: baseInfo.path,
        name: baseInfo.name,
        kind: baseInfo.kind,
        anchor,
        sameFile: true,
        inQuickDoc: true,
        exists: true,
      });
      return;
    }

    let candidate = filePart;
    if (/^file:\/\//i.test(candidate)) {
      try {
        candidate = fileURLToPath(candidate);
      } catch {
        candidate = candidate.replace(/^file:\/\//i, '');
        if (/^\/[A-Za-z]:/.test(candidate)) candidate = candidate.slice(1);
      }
    } else if (!path.isAbsolute(candidate) && !/^[A-Za-z]:[\\/]/.test(candidate)) {
      candidate = path.resolve(path.dirname(baseInfo.path), candidate);
    } else {
      candidate = path.resolve(candidate);
    }

    const targetInfo = validatePath(candidate);
    if (!targetInfo.ok) {
      if (targetInfo.code === 'BLOCKED_PATH' || targetInfo.code === 'BLOCKED_EXTENSION') {
        fail(res, 400, targetInfo.code, targetInfo.error);
        return;
      }
      const st = statSafe(candidate);
      ok(res, {
        resolvedPath: candidate,
        name: path.basename(candidate),
        kind: null,
        anchor,
        sameFile: false,
        inQuickDoc: false,
        exists: Boolean(st),
      });
      return;
    }
    const st = statSafe(targetInfo.path);
    ok(res, {
      resolvedPath: targetInfo.path,
      name: targetInfo.name,
      kind: targetInfo.kind,
      anchor,
      sameFile: targetInfo.path.toLowerCase() === baseInfo.path.toLowerCase(),
      inQuickDoc: true,
      exists: Boolean(st),
    });
    return;
  }

  // ---------- POST /api/file/open-drop ----------
  if (route === '/api/file/open-drop' && req.method === 'POST') {
    const safeName = sanitizeDropFileName(url.searchParams.get('name') || '');
    if (!safeName) {
      fail(res, 400, 'BAD_REQUEST', '文件名无效');
      return;
    }
    const probePath = path.join(DROP_DIR, safeName);
    const info = validatePath(probePath);
    if (!info.ok) {
      fail(res, 400, info.code, info.error);
      return;
    }
    let buf;
    try {
      buf = await readBinaryBody(req);
    } catch (error) {
      const status = error && error.code === 'PAYLOAD_TOO_LARGE' ? 413 : 400;
      fail(res, status, (error && error.code) || 'BAD_REQUEST', String(error && error.message ? error.message : error));
      return;
    }
    pruneOldDrops();
    const slotDir = path.join(DROP_DIR, crypto.randomBytes(6).toString('hex'));
    fs.mkdirSync(slotDir, { recursive: true });
    const savedPath = path.join(slotDir, safeName);
    fs.writeFileSync(savedPath, buf);
    const verified = validatePath(savedPath);
    if (!verified.ok) {
      try { fs.rmSync(slotDir, { recursive: true, force: true }); } catch { /* ignore */ }
      fail(res, 400, verified.code, verified.error);
      return;
    }
    ok(res, {
      path: verified.path,
      name: verified.name,
      kind: verified.kind,
      editable: editableFor(verified.kind, verified.ext),
      temporary: true,
    });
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

  if (route.startsWith('/_sidecar/') && req.method === 'POST') {
    if (!authorized(url, req)) {
      fail(res, 401, 'UNAUTHORIZED', 'token 无效');
      return;
    }
    try {
      await handleSidecarRoute(req, res, route);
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

  const isHead = req.method === 'HEAD';

  if (route === '/' || route === '/index.html' || route === '/viewer' || route === '/viewer/') {
    serveFile(req, res, path.join(ROOT, 'public', 'index.html'), 'text/html; charset=utf-8', isHead, 'no-cache');
    return;
  }
  if (route === '/app.js') {
    serveFile(req, res, path.join(ROOT, 'public', 'app.js'), 'application/javascript; charset=utf-8', isHead, 'no-cache');
    return;
  }
  if (route === '/style.css') {
    serveFile(req, res, path.join(ROOT, 'public', 'style.css'), 'text/css; charset=utf-8', isHead, 'no-cache');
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
      res.end(isHead ? undefined : body);
      return;
    }
    serveFile(req, res, file, 'application/javascript; charset=utf-8', isHead, 'no-cache');
    return;
  }

  if (Object.prototype.hasOwnProperty.call(VENDOR_FILES, route)) {
    serveFile(req, res, path.join(ROOT, VENDOR_FILES[route]), contentTypeFor(VENDOR_FILES[route]), isHead, 'public, max-age=86400');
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
      serveFile(req, res, path.join(directory, name), contentTypeFor(name), isHead, 'public, max-age=86400');
      return;
    }
  }

  res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
  res.end('Not Found');
});

server.keepAliveTimeout = 15000;
server.headersTimeout = 20000;

server.listen(PORT, '127.0.0.1', () => {
  const address = server.address();
  const port = address && typeof address === 'object' ? address.port : PORT;
  process.stdout.write(`READY http://127.0.0.1:${port}\n`);
  // Warm Office COM registry probe asynchronously in background
  detectCapabilities().catch(() => {});
  // Start non-blocking background update check (fails silently when offline)
  updater.startScheduler();
});
