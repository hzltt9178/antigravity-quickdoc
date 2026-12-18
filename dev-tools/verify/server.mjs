#!/usr/bin/env node
// QuickDoc 通用开发期修复查验台服务（仅开发测试使用，不随插件发布）
// 用法：node dev-tools/verify/server.mjs --cases <cases.json> [--fixtures <dir>] [--port 48735] [--viewer <sidecars/viewer>]
import http from 'node:http';
import fs from 'node:fs';
import path from 'node:path';
import { spawn } from 'node:child_process';

function parseArgs(argv) {
  const out = {};
  for (let i = 0; i < argv.length; i += 1) {
    const a = argv[i];
    if (!a.startsWith('--')) continue;
    const eq = a.indexOf('=');
    if (eq > 2) {
      out[a.slice(2, eq)] = a.slice(eq + 1);
    } else if (i + 1 < argv.length && !argv[i + 1].startsWith('--')) {
      out[a.slice(2)] = argv[++i];
    } else {
      out[a.slice(2)] = 'true';
    }
  }
  return out;
}

const args = parseArgs(process.argv.slice(2));
const SCRIPT_DIR = path.dirname(path.resolve(process.argv[1] || 'server.mjs'));
const REPO_ROOT = path.resolve(SCRIPT_DIR, '..', '..');
const VIEWER_ROOT = path.resolve(args.viewer || process.env.QD_VIEWER_ROOT || path.join(REPO_ROOT, 'sidecars', 'viewer'));
const SERVER_SCRIPT = path.join(VIEWER_ROOT, 'server.mjs');
const PUBLIC_PORT = Number(args.port || process.env.VERIFY_PORT || 48735);
const LISTEN_HOST = '127.0.0.1';
const HTML_PATH = path.join(SCRIPT_DIR, 'index.html');
const CASES_PATH = path.resolve(args.cases || process.env.QD_VERIFY_CASES || path.join(SCRIPT_DIR, 'cases.example.json'));
const DATA_DIR = path.resolve(args['data-dir'] || process.env.QD_VERIFY_DATA_DIR || path.join(SCRIPT_DIR, '.cache-data'));

fs.mkdirSync(DATA_DIR, { recursive: true });

function loadCasesConfig() {
  try {
    const raw = JSON.parse(fs.readFileSync(CASES_PATH, 'utf8'));
    const casesDir = path.dirname(CASES_PATH);
    const items = Array.isArray(raw) ? raw : (Array.isArray(raw.items) ? raw.items : []);
    const fixturesDir = path.resolve(
      args.fixtures
      || process.env.QD_FIXTURES_DIR
      || (raw && raw.fixturesDir ? path.resolve(casesDir, raw.fixturesDir) : casesDir),
    );
    const title = args.title || (raw && raw.title) || `QuickDoc 修复查验台（共 ${items.length} 项）`;
    const storageKey = (raw && raw.storageKey) || `qd_dev_verify_${path.basename(CASES_PATH, '.json')}`;
    return { ok: true, title, storageKey, fixturesDir, items };
  } catch (err) {
    return {
      ok: false,
      title: 'QuickDoc 修复查验台（加载用例失败）',
      storageKey: 'qd_dev_verify_error',
      fixturesDir: path.dirname(CASES_PATH),
      items: [],
      error: String((err && err.message) || err),
    };
  }
}

let child = null;
let childPort = 0;
let publicReady = false;
let announced = false;
let shuttingDown = false;
let scanBuffer = '';

function announceIfReady() {
  if (announced || !publicReady || !childPort) return;
  announced = true;
  process.stdout.write(`VERIFY_READY http://127.0.0.1:${PUBLIC_PORT}/verify\n`);
}

function setChildPort(port) {
  if (childPort || !(port > 0 && port < 65536)) return;
  childPort = port;
  console.log(`[dev-verify] QuickDoc backend ready at http://127.0.0.1:${childPort}`);
  announceIfReady();
}

function scanForPort(text) {
  if (childPort) return;
  scanBuffer = (scanBuffer + text).slice(-8192);
  const clean = scanBuffer.replace(/\x1b\[[0-9;]*m/g, '');
  const patterns = [
    /(?:127\.0\.0\.1|localhost|0\.0\.0\.0|\[::1\])(?::|%3A)(\d{2,5})\b/i,
    /["']?port["']?\s*[:=]\s*["']?(\d{2,5})\b/i,
    /\b(?:listening|running|started|ready)\b[^\d]{0,30}(\d{2,5})\b/i,
    /:(\d{4,5})\b/,
  ];
  for (const re of patterns) {
    const m = clean.match(re);
    if (m) {
      const p = Number(m[1]);
      if (p > 0 && p < 65536) {
        setChildPort(p);
        return;
      }
    }
  }
}

function startBackend() {
  if (!fs.existsSync(SERVER_SCRIPT)) {
    console.error(`[dev-verify] QuickDoc server.mjs not found: ${SERVER_SCRIPT}`);
    process.exit(1);
  }
  child = spawn(process.execPath, [SERVER_SCRIPT], {
    cwd: VIEWER_ROOT,
    env: {
      ...process.env,
      ANTIGRAVITY_SIDECAR_WEB_PORT: '0',
      ANTIGRAVITY_SIDECAR_UI_TOKEN: '',
      ANTIGRAVITY_EXECUTABLE_DATA_DIR: DATA_DIR,
    },
    stdio: ['ignore', 'pipe', 'pipe'],
    windowsHide: true,
  });
  child.stdout.on('data', (chunk) => scanForPort(chunk.toString('utf8')));
  child.stderr.on('data', (chunk) => scanForPort(chunk.toString('utf8')));
  child.on('error', (err) => {
    console.error('[dev-verify] failed to start QuickDoc:', err && err.message ? err.message : err);
    if (!shuttingDown) process.exit(1);
  });
  child.on('exit', (code, signal) => {
    if (shuttingDown) return;
    console.error(`[dev-verify] QuickDoc exited unexpectedly (code=${code}, signal=${signal})`);
    process.exit(1);
  });
}

function cleanup() {
  if (shuttingDown) return;
  shuttingDown = true;
  if (child) {
    try {
      if (child.exitCode === null && !child.killed) child.kill();
    } catch { /* ignore */ }
  }
}

process.on('SIGINT', () => { cleanup(); process.exit(0); });
process.on('SIGTERM', () => { cleanup(); process.exit(0); });
process.on('exit', cleanup);

function sendHtml(req, res) {
  fs.readFile(HTML_PATH, (err, buf) => {
    if (err) {
      res.writeHead(500, { 'Content-Type': 'text/plain; charset=utf-8', 'Cache-Control': 'no-store' });
      res.end('index.html not found');
      return;
    }
    res.writeHead(200, {
      'Content-Type': 'text/html; charset=utf-8',
      'Cache-Control': 'no-store',
      'Content-Length': buf.length,
    });
    res.end(req.method === 'HEAD' ? undefined : buf);
  });
}

function sendJson(res, status, obj, method) {
  const body = Buffer.from(JSON.stringify(obj), 'utf8');
  res.writeHead(status, {
    'Content-Type': 'application/json; charset=utf-8',
    'Cache-Control': 'no-store',
    'Content-Length': body.length,
  });
  res.end(method === 'HEAD' ? undefined : body);
}

function proxyRequest(req, res) {
  if (!childPort) {
    sendJson(res, 503, { ok: false, error: 'QuickDoc backend is still starting' }, req.method);
    return;
  }
  const headers = { ...req.headers, host: `127.0.0.1:${childPort}` };
  if (headers.origin) headers.origin = `http://127.0.0.1:${childPort}`;
  const proxyReq = http.request({
    hostname: '127.0.0.1',
    port: childPort,
    method: req.method,
    path: req.url || '/',
    headers,
  }, (proxyRes) => {
    try {
      res.writeHead(proxyRes.statusCode || 502, proxyRes.headers);
    } catch {
      res.writeHead(502, { 'Content-Type': 'text/plain; charset=utf-8' });
      res.end('Bad gateway header');
      proxyRes.resume();
      return;
    }
    if (typeof res.flushHeaders === 'function') res.flushHeaders();
    proxyRes.pipe(res);
    proxyRes.on('error', () => { try { res.destroy(); } catch { /* ignore */ } });
  });
  proxyReq.on('error', (err) => {
    if (res.headersSent) { try { res.destroy(); } catch { /* ignore */ } return; }
    sendJson(res, 502, { ok: false, error: 'QuickDoc backend request failed', detail: String((err && err.message) || err) }, req.method);
  });
  req.on('aborted', () => { try { proxyReq.destroy(); } catch { /* ignore */ } });
  req.pipe(proxyReq);
}

const server = http.createServer((req, res) => {
  const rawUrl = req.url || '/';
  const pathname = rawUrl.split('?')[0];
  const method = req.method || 'GET';

  if ((method === 'GET' || method === 'HEAD') && (pathname === '/verify' || pathname === '/verify.html' || pathname === '/verify/')) {
    sendHtml(req, res);
    return;
  }
  if ((method === 'GET' || method === 'HEAD') && pathname === '/_verify/manifest.json') {
    sendJson(res, 200, loadCasesConfig(), method);
    return;
  }
  proxyRequest(req, res);
});

server.on('error', (err) => {
  console.error('[dev-verify] server error:', err && err.message ? err.message : err);
  cleanup();
  process.exit(1);
});

server.requestTimeout = 0;
server.headersTimeout = 0;
server.keepAliveTimeout = 0;

startBackend();
server.listen(PUBLIC_PORT, LISTEN_HOST, () => {
  publicReady = true;
  announceIfReady();
});
