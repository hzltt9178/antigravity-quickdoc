import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import zlib from 'node:zlib';
import http from 'node:http';
import https from 'node:https';

const DEFAULT_REPO = 'hzltt9178/antigravity-quickdoc';
const DEFAULT_API_URL = `https://api.github.com/repos/${DEFAULT_REPO}/releases/latest`;
const TARBALL_ASSET_NAME = 'antigravity-quickdoc.tar.gz';
const CHECKSUM_ASSET_NAME = 'SHA256SUMS.txt';
const EXPECTED_PLUGIN_NAME = 'antigravity-quickdoc';

const CHECK_INTERVAL_MS = 6 * 60 * 60 * 1000; // 6 hours
const SNOOZE_DURATION_MS = 24 * 60 * 60 * 1000; // 24 hours
const INITIAL_CHECK_DELAY_MS = 3000;
const API_TIMEOUT_MS = 15000;
const DOWNLOAD_TIMEOUT_MS = 120000;
const MAX_JSON_BYTES = 2 * 1024 * 1024;
const MAX_CHECKSUM_BYTES = 256 * 1024;
const MAX_TARBALL_BYTES = 200 * 1024 * 1024;
const MAX_EXTRACTED_BYTES = 450 * 1024 * 1024;
const MAX_EXTRACTED_FILES = 30000;
const MAX_REDIRECTS = 5;
const MAX_RELEASE_NOTES_CHARS = 16000;
const MIN_NODE_MAJOR = 20;

const ALLOWED_GITHUB_HOSTS = new Set([
  'api.github.com',
  'github.com',
  'objects.githubusercontent.com',
  'release-assets.githubusercontent.com',
  'codeload.github.com',
]);

// ---------------------------------------------------------------------------
// SemVer 2.0.0 parsing & comparison
// ---------------------------------------------------------------------------

const SEMVER_RE = /^v?(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)(?:-([0-9A-Za-z-]+(?:\.[0-9A-Za-z-]+)*))?(?:\+([0-9A-Za-z-]+(?:\.[0-9A-Za-z-]+)*))?$/i;

function parseSemver(raw) {
  if (typeof raw !== 'string') return null;
  const trimmed = raw.trim();
  const match = trimmed.match(SEMVER_RE);
  if (!match) return null;
  const major = Number(match[1]);
  const minor = Number(match[2]);
  const patch = Number(match[3]);
  if (!Number.isSafeInteger(major) || !Number.isSafeInteger(minor) || !Number.isSafeInteger(patch)) {
    return null;
  }
  const prerelease = match[4] ? match[4].split('.') : [];
  for (const id of prerelease) {
    if (!id) return null;
    if (/^\d+$/.test(id) && id.length > 1 && id.startsWith('0')) return null;
  }
  const build = match[5] || '';
  const version = `${major}.${minor}.${patch}${prerelease.length ? `-${prerelease.join('.')}` : ''}`;
  return { raw: trimmed, version, major, minor, patch, prerelease, build };
}

function comparePrerelease(a, b) {
  if (a.length === 0 && b.length === 0) return 0;
  if (a.length === 0) return 1;
  if (b.length === 0) return -1;
  const len = Math.max(a.length, b.length);
  for (let i = 0; i < len; i++) {
    if (i >= a.length) return -1;
    if (i >= b.length) return 1;
    const left = a[i];
    const right = b[i];
    if (left === right) continue;
    const leftNum = /^\d+$/.test(left);
    const rightNum = /^\d+$/.test(right);
    if (leftNum && rightNum) {
      const lBig = BigInt(left);
      const rBig = BigInt(right);
      if (lBig !== rBig) return lBig > rBig ? 1 : -1;
    } else if (leftNum) {
      return -1;
    } else if (rightNum) {
      return 1;
    } else {
      return left < right ? -1 : 1;
    }
  }
  return 0;
}

function compareSemver(a, b) {
  const pa = typeof a === 'object' && a && 'major' in a ? a : parseSemver(a);
  const pb = typeof b === 'object' && b && 'major' in b ? b : parseSemver(b);
  if (!pa || !pb) return null;
  if (pa.major !== pb.major) return pa.major > pb.major ? 1 : -1;
  if (pa.minor !== pb.minor) return pa.minor > pb.minor ? 1 : -1;
  if (pa.patch !== pb.patch) return pa.patch > pb.patch ? 1 : -1;
  return comparePrerelease(pa.prerelease, pb.prerelease);
}

function isStableSemver(raw) {
  const parsed = parseSemver(raw);
  return Boolean(parsed && parsed.prerelease.length === 0);
}

// ---------------------------------------------------------------------------
// URL validation & release parsing
// ---------------------------------------------------------------------------

function isAllowedHost(hostname, allowLocalHttp) {
  const host = String(hostname || '').toLowerCase();
  if (allowLocalHttp && (host === '127.0.0.1' || host === 'localhost' || host === '::1' || host === '[::1]')) {
    return true;
  }
  if (ALLOWED_GITHUB_HOSTS.has(host)) return true;
  if (host.endsWith('.githubusercontent.com') && host.length > '.githubusercontent.com'.length) {
    return true;
  }
  return false;
}

function validateDownloadUrl(rawUrl, { allowLocalHttp = false } = {}) {
  if (typeof rawUrl !== 'string' || !rawUrl.trim()) {
    return { ok: false, error: '下载地址为空' };
  }
  let parsed;
  try {
    parsed = new URL(rawUrl.trim());
  } catch {
    return { ok: false, error: '下载地址格式无效' };
  }
  const protocol = parsed.protocol.toLowerCase();
  const hostLower = parsed.hostname.toLowerCase();
  const isLocal = hostLower === '127.0.0.1' || hostLower === 'localhost' || hostLower === '::1' || hostLower === '[::1]';
  if (protocol === 'https:') {
    if (!isAllowedHost(parsed.hostname, allowLocalHttp)) {
      return { ok: false, error: `拒绝从非受信任主机下载: ${parsed.hostname}` };
    }
    return { ok: true, url: parsed.href };
  }
  if (protocol === 'http:' && allowLocalHttp && isLocal) {
    return { ok: true, url: parsed.href };
  }
  return { ok: false, error: `仅允许 HTTPS 安全下载地址（收到 ${protocol}）` };
}

function parseGitHubRelease(payload, { allowLocalHttp = false } = {}) {
  if (!payload || typeof payload !== 'object') {
    return { ok: false, reason: 'INVALID_PAYLOAD', error: 'Release 响应格式无效' };
  }
  if (payload.draft === true) {
    return { ok: false, reason: 'DRAFT_RELEASE', error: '忽略草稿版本' };
  }
  if (payload.prerelease === true) {
    return { ok: false, reason: 'PRERELEASE', error: '忽略预发布版本' };
  }
  const rawTag = typeof payload.tag_name === 'string' && payload.tag_name.trim()
    ? payload.tag_name.trim()
    : (typeof payload.name === 'string' ? payload.name.trim() : '');
  const semver = parseSemver(rawTag);
  if (!semver) {
    return { ok: false, reason: 'INVALID_SEMVER', error: `无法解析版本号: ${rawTag}` };
  }
  if (semver.prerelease.length > 0) {
    return { ok: false, reason: 'PRERELEASE_SEMVER', error: `忽略预发布语义版本: ${rawTag}` };
  }

  const assets = Array.isArray(payload.assets) ? payload.assets : [];
  const tarballAsset = assets.find((a) => a && typeof a.name === 'string' && a.name === TARBALL_ASSET_NAME) || null;
  const checksumAsset = assets.find((a) => a && typeof a.name === 'string' && a.name === CHECKSUM_ASSET_NAME) || null;

  let tarballUrl = '';
  let tarballSize = 0;
  let tarballDigest = '';
  if (tarballAsset && typeof tarballAsset.browser_download_url === 'string') {
    const checked = validateDownloadUrl(tarballAsset.browser_download_url, { allowLocalHttp });
    if (checked.ok) {
      tarballUrl = checked.url;
      tarballSize = Number.isFinite(Number(tarballAsset.size)) ? Math.max(0, Number(tarballAsset.size)) : 0;
      if (typeof tarballAsset.digest === 'string' && /^sha256:[0-9a-f]{64}$/i.test(tarballAsset.digest.trim())) {
        tarballDigest = tarballAsset.digest.trim().slice('sha256:'.length).toLowerCase();
      }
    }
  }

  let checksumUrl = '';
  if (checksumAsset && typeof checksumAsset.browser_download_url === 'string') {
    const checked = validateDownloadUrl(checksumAsset.browser_download_url, { allowLocalHttp });
    if (checked.ok) checksumUrl = checked.url;
  }

  let htmlUrl = '';
  if (typeof payload.html_url === 'string' && payload.html_url.trim()) {
    const checked = validateDownloadUrl(payload.html_url, { allowLocalHttp });
    if (checked.ok) htmlUrl = checked.url;
  }

  const rawBody = typeof payload.body === 'string' ? payload.body.trim() : '';
  const body = rawBody.length > MAX_RELEASE_NOTES_CHARS
    ? `${rawBody.slice(0, MAX_RELEASE_NOTES_CHARS)}\n…`
    : rawBody;

  return {
    ok: true,
    release: {
      version: semver.version,
      tagName: rawTag.startsWith('v') || rawTag.startsWith('V') ? rawTag : `v${semver.version}`,
      name: typeof payload.name === 'string' && payload.name.trim() ? payload.name.trim() : `v${semver.version}`,
      body,
      htmlUrl: htmlUrl || `https://github.com/${DEFAULT_REPO}/releases/tag/v${semver.version}`,
      publishedAt: typeof payload.published_at === 'string' ? payload.published_at : '',
      tarballUrl,
      tarballSize,
      tarballDigest,
      checksumUrl,
    },
  };
}

function parseSha256Sums(text, assetName = TARBALL_ASSET_NAME) {
  if (typeof text !== 'string' || !text.trim()) return null;
  const targetLower = String(assetName).toLowerCase();
  const lines = text.split(/\r?\n/);
  for (const rawLine of lines) {
    const line = rawLine.trim();
    if (!line || line.startsWith('#')) continue;

    // Standard sha256sum format: "<64-hex>  filename" or "<64-hex> *filename"
    let match = line.match(/^([0-9a-fA-F]{64})\s+[*]?(.+)$/);
    if (match) {
      const hash = match[1].toLowerCase();
      const file = match[2].trim().replace(/^["']|["']$/g, '');
      const base = path.posix.basename(file.replace(/\\/g, '/')).toLowerCase();
      if (file.toLowerCase() === targetLower || base === targetLower) {
        return hash;
      }
      continue;
    }

    // PowerShell Get-FileHash / table style: "SHA256 <64-hex> <path>"
    match = line.match(/^SHA256\s+([0-9a-fA-F]{64})\s+(.+)$/i);
    if (match) {
      const hash = match[1].toLowerCase();
      const file = match[2].trim().replace(/^["']|["']$/g, '');
      const base = path.posix.basename(file.replace(/\\/g, '/')).toLowerCase();
      if (file.toLowerCase() === targetLower || base === targetLower) {
        return hash;
      }
    }
  }
  return null;
}

// ---------------------------------------------------------------------------
// Low-memory streaming HTTP client (Node built-ins only)
// ---------------------------------------------------------------------------

function requestStream(urlStr, {
  headers = {},
  timeoutMs = API_TIMEOUT_MS,
  allowLocalHttp = false,
  redirectsLeft = MAX_REDIRECTS,
} = {}) {
  return new Promise((resolve, reject) => {
    const checked = validateDownloadUrl(urlStr, { allowLocalHttp });
    if (!checked.ok) {
      reject(new Error(checked.error));
      return;
    }
    const parsed = new URL(checked.url);
    const mod = parsed.protocol === 'https:' ? https : http;
    const req = mod.request({
      protocol: parsed.protocol,
      hostname: parsed.hostname,
      port: parsed.port || undefined,
      path: `${parsed.pathname}${parsed.search}`,
      method: 'GET',
      headers,
    }, (res) => {
      const status = res.statusCode || 0;
      if ([301, 302, 303, 307, 308].includes(status) && res.headers.location) {
        res.resume();
        if (redirectsLeft <= 0) {
          reject(new Error('重定向次数过多'));
          return;
        }
        let nextUrl;
        try {
          nextUrl = new URL(res.headers.location, parsed).href;
        } catch {
          reject(new Error('无效的重定向地址'));
          return;
        }
        // Strip API-specific headers on cross-origin redirect
        const nextParsed = new URL(nextUrl);
        const nextHeaders = nextParsed.origin === parsed.origin
          ? headers
          : { 'User-Agent': headers['User-Agent'] || 'antigravity-quickdoc' };
        requestStream(nextUrl, {
          headers: nextHeaders,
          timeoutMs,
          allowLocalHttp,
          redirectsLeft: redirectsLeft - 1,
        }).then(resolve, reject);
        return;
      }
      resolve({ status, headers: res.headers, stream: res });
    });

    req.setTimeout(timeoutMs, () => {
      req.destroy(new Error('网络请求超时'));
    });
    req.on('error', (err) => reject(err));
    req.end();
  });
}

async function fetchText(urlStr, {
  userAgent = 'antigravity-quickdoc',
  accept = 'text/plain',
  timeoutMs = API_TIMEOUT_MS,
  maxBytes = MAX_JSON_BYTES,
  allowLocalHttp = false,
} = {}) {
  const { status, stream } = await requestStream(urlStr, {
    headers: {
      'User-Agent': userAgent,
      Accept: accept,
    },
    timeoutMs,
    allowLocalHttp,
  });

  const chunks = [];
  let total = 0;
  try {
    for await (const chunk of stream) {
      total += chunk.length;
      if (total > maxBytes) {
        stream.destroy();
        throw new Error(`响应体积超过限制 (${maxBytes} bytes)`);
      }
      chunks.push(chunk);
    }
  } catch (err) {
    stream.destroy();
    throw err;
  }

  const text = Buffer.concat(chunks).toString('utf8');
  if (status < 200 || status >= 300) {
    const err = new Error(`HTTP ${status}`);
    err.status = status;
    err.body = text.slice(0, 500);
    throw err;
  }
  return text;
}

async function downloadToFile(urlStr, destPath, {
  userAgent = 'antigravity-quickdoc',
  timeoutMs = DOWNLOAD_TIMEOUT_MS,
  maxBytes = MAX_TARBALL_BYTES,
  allowLocalHttp = false,
  onProgress = null,
} = {}) {
  const { status, headers, stream } = await requestStream(urlStr, {
    headers: {
      'User-Agent': userAgent,
      Accept: 'application/octet-stream',
    },
    timeoutMs,
    allowLocalHttp,
  });

  if (status < 200 || status >= 300) {
    stream.resume();
    const err = new Error(`下载失败 (HTTP ${status})`);
    err.status = status;
    throw err;
  }

  const expectedTotal = Number(headers['content-length']) || 0;
  if (expectedTotal > maxBytes) {
    stream.destroy();
    throw new Error('更新包体积超过安全限制');
  }

  fs.mkdirSync(path.dirname(destPath), { recursive: true });
  const hash = crypto.createHash('sha256');
  const fd = fs.openSync(destPath, 'w');
  let downloadedBytes = 0;

  try {
    for await (const chunk of stream) {
      downloadedBytes += chunk.length;
      if (downloadedBytes > maxBytes) {
        stream.destroy();
        throw new Error('更新包体积超过安全限制');
      }
      hash.update(chunk);
      fs.writeSync(fd, chunk, 0, chunk.length);
      if (typeof onProgress === 'function') {
        onProgress({ downloadedBytes, totalBytes: expectedTotal });
      }
    }
  } catch (err) {
    stream.destroy();
    try { fs.closeSync(fd); } catch { /* ignore */ }
    try { fs.rmSync(destPath, { force: true }); } catch { /* ignore */ }
    throw err;
  }

  fs.closeSync(fd);
  return {
    bytes: downloadedBytes,
    sha256: hash.digest('hex'),
  };
}

// ---------------------------------------------------------------------------
// Pure-Node streaming safe .tar.gz extractor (0 symlinks, anti-tar-slip)
// ---------------------------------------------------------------------------

function readTarString(buf, start, length) {
  let end = start;
  const max = start + length;
  while (end < max && buf[end] !== 0) end++;
  return buf.subarray(start, end).toString('utf8');
}

function readTarOctalOrBase256(buf, start, length) {
  if ((buf[start] & 0x80) !== 0) {
    // Reject negative base-256 numbers (bit 6 set in two's complement)
    if ((buf[start] & 0x40) !== 0) return -1;
    let val = BigInt(buf[start] & 0x3f);
    for (let i = 1; i < length; i++) {
      val = (val << 8n) + BigInt(buf[start + i]);
    }
    const num = Number(val);
    return Number.isSafeInteger(num) ? num : -1;
  }
  const str = readTarString(buf, start, length).trim();
  if (!str) return 0;
  if (!/^[0-7]+$/.test(str)) return -1;
  return parseInt(str, 8);
}

function verifyTarHeaderChecksum(block) {
  const stored = readTarOctalOrBase256(block, 148, 8);
  if (stored < 0) return false;
  let unsignedSum = 0;
  let signedSum = 0;
  for (let i = 0; i < 512; i++) {
    const b = (i >= 148 && i < 156) ? 0x20 : block[i];
    unsignedSum += b;
    signedSum += (b > 127 ? b - 256 : b);
  }
  return stored === unsignedSum || stored === signedSum;
}

function isZeroBlock(block) {
  for (let i = 0; i < 512; i++) {
    if (block[i] !== 0) return false;
  }
  return true;
}

function parsePaxRecords(buffer) {
  const records = {};
  let offset = 0;
  while (offset < buffer.length) {
    const spaceIdx = buffer.indexOf(0x20, offset);
    if (spaceIdx <= offset) break;
    const lenStr = buffer.subarray(offset, spaceIdx).toString('ascii');
    const recLen = Number(lenStr);
    if (!Number.isInteger(recLen) || recLen <= 0 || offset + recLen > buffer.length) break;
    const recordBuf = buffer.subarray(spaceIdx + 1, offset + recLen);
    // Strip trailing LF
    const trimmedBuf = recordBuf.length > 0 && recordBuf[recordBuf.length - 1] === 0x0a
      ? recordBuf.subarray(0, recordBuf.length - 1)
      : recordBuf;
    const eqIdx = trimmedBuf.indexOf(0x3d);
    if (eqIdx > 0) {
      const key = trimmedBuf.subarray(0, eqIdx).toString('utf8');
      const value = trimmedBuf.subarray(eqIdx + 1).toString('utf8');
      records[key] = value;
    }
    offset += recLen;
  }
  return records;
}

const WIN_RESERVED_NAME_RE = /^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(\.|$)/i;
const WIN_ILLEGAL_CHARS_RE = /[\x00-\x1f<>:"|?*]/;

function sanitizeTarEntryPath(rawPath, destDir) {
  if (typeof rawPath !== 'string' || !rawPath) return { skip: true };
  if (rawPath.includes('\0')) {
    const err = new Error(`压缩包路径含非法空字符: ${rawPath}`);
    err.code = 'UNSAFE_TAR_PATH';
    throw err;
  }
  let normalized = rawPath.replace(/\\/g, '/');
  // Check absolute / drive-letter paths both before and after stripping leading "./"
  if (normalized.startsWith('/') || /^[A-Za-z]:/.test(normalized)) {
    const err = new Error(`压缩包包含绝对路径: ${rawPath}`);
    err.code = 'UNSAFE_TAR_PATH';
    throw err;
  }
  while (normalized.startsWith('./')) normalized = normalized.slice(2);
  if (normalized.startsWith('/') || /^[A-Za-z]:/.test(normalized)) {
    const err = new Error(`压缩包包含绝对路径: ${rawPath}`);
    err.code = 'UNSAFE_TAR_PATH';
    throw err;
  }
  normalized = normalized.replace(/\/+$/, '');
  if (!normalized || normalized === '.') return { skip: true };

  const segments = normalized.split('/');
  for (const seg of segments) {
    if (!seg || seg === '.' || seg === '..') {
      const err = new Error(`压缩包包含路径穿越片段: ${rawPath}`);
      err.code = 'UNSAFE_TAR_PATH';
      throw err;
    }
    if (WIN_ILLEGAL_CHARS_RE.test(seg) || WIN_RESERVED_NAME_RE.test(seg) || /[. ]$/.test(seg)) {
      const err = new Error(`压缩包包含不安全的文件名片段: ${rawPath}`);
      err.code = 'UNSAFE_TAR_PATH';
      throw err;
    }
  }

  const destResolved = path.resolve(destDir);
  const fullPath = path.resolve(destResolved, ...segments);
  const rel = path.relative(destResolved, fullPath);
  if (!rel || rel.startsWith('..') || path.isAbsolute(rel)) {
    const err = new Error(`压缩包路径逃逸目标目录: ${rawPath}`);
    err.code = 'UNSAFE_TAR_PATH';
    throw err;
  }
  return { skip: false, relPath: segments.join('/'), fullPath };
}

async function extractTarGzSafe(tarGzPath, destDir, {
  maxFiles = MAX_EXTRACTED_FILES,
  maxBytes = MAX_EXTRACTED_BYTES,
} = {}) {
  fs.mkdirSync(destDir, { recursive: true });
  const gunzip = zlib.createGunzip();
  const input = fs.createReadStream(tarGzPath);
  input.on('error', (err) => gunzip.destroy(err));
  input.pipe(gunzip);

  let mode = 'HEADER'; // 'HEADER' | 'FILE' | 'META' | 'SKIP'
  let headerBuf = Buffer.alloc(512);
  let headerFilled = 0;

  let remainingData = 0;
  let remainingPad = 0;
  let currentFd = null;
  let currentFileMode = 0;
  let currentFilePath = '';
  let metaChunks = [];
  let metaKind = ''; // 'x' | 'g' | 'L'

  let globalPax = {};
  let nextPax = null;
  let nextGnuLongName = '';

  let fileCount = 0;
  let totalBytes = 0;
  let totalDecompressedBytes = 0;
  const maxDecompressedBytes = maxBytes + 64 * 1024 * 1024;
  let zeroBlockCount = 0;
  let eofReached = false;

  function closeCurrentFile() {
    if (currentFd !== null) {
      fs.closeSync(currentFd);
      currentFd = null;
      if (process.platform !== 'win32' && currentFileMode && currentFilePath) {
        try {
          fs.chmodSync(currentFilePath, currentFileMode & 0o777);
        } catch { /* ignore chmod errors */ }
      }
      currentFileMode = 0;
      currentFilePath = '';
    }
  }

  function finishMetaEntry() {
    const raw = Buffer.concat(metaChunks);
    metaChunks = [];
    if (metaKind === 'x') {
      nextPax = parsePaxRecords(raw);
    } else if (metaKind === 'g') {
      globalPax = { ...globalPax, ...parsePaxRecords(raw) };
    } else if (metaKind === 'L') {
      let end = raw.length;
      while (end > 0 && raw[end - 1] === 0) end--;
      nextGnuLongName = raw.subarray(0, end).toString('utf8');
    }
    metaKind = '';
  }

  function processHeader(block) {
    if (isZeroBlock(block)) {
      zeroBlockCount++;
      if (zeroBlockCount >= 2) eofReached = true;
      return;
    }
    zeroBlockCount = 0;

    if (!verifyTarHeaderChecksum(block)) {
      const err = new Error('压缩包头部校验和无效');
      err.code = 'INVALID_TAR_HEADER';
      throw err;
    }

    const rawName = readTarString(block, 0, 100);
    const fileMode = readTarOctalOrBase256(block, 100, 8);
    let size = readTarOctalOrBase256(block, 124, 12);
    const typeByte = block[156];
    const typeflag = typeByte === 0 ? '0' : String.fromCharCode(typeByte);
    const magic = readTarString(block, 257, 6);
    const prefix = magic.startsWith('ustar') ? readTarString(block, 345, 155) : '';

    if (size < 0) {
      const err = new Error('压缩包条目大小无效');
      err.code = 'INVALID_TAR_HEADER';
      throw err;
    }

    const pad = (512 - (size % 512)) % 512;

    if (typeflag === 'x' || typeflag === 'g' || typeflag === 'L') {
      if (size > 1024 * 1024) {
        const err = new Error('压缩包扩展头体积异常');
        err.code = 'INVALID_TAR_HEADER';
        throw err;
      }
      metaKind = typeflag;
      metaChunks = [];
      remainingData = size;
      remainingPad = pad;
      if (remainingData === 0) {
        finishMetaEntry();
        mode = remainingPad > 0 ? 'SKIP' : 'HEADER';
      } else {
        mode = 'META';
      }
      return;
    }

    // Harmless vendor/GNU metadata headers: skip WITHOUT clobbering pending PAX/GNU long-name state
    if (typeflag === 'K' || typeflag === 'V' || typeflag === 'D' || typeflag === 'M' || typeflag === 'N') {
      remainingData = 0;
      remainingPad = size + pad;
      mode = remainingPad > 0 ? 'SKIP' : 'HEADER';
      return;
    }

    const pax = nextPax ? { ...globalPax, ...nextPax } : globalPax;
    nextPax = null;

    const cleanPrefix = prefix.replace(/\/+$/, '');
    let entryName = cleanPrefix ? `${cleanPrefix}/${rawName}` : rawName;
    if (nextGnuLongName) {
      entryName = nextGnuLongName;
      nextGnuLongName = '';
    }
    if (pax.path) entryName = pax.path;
    if (pax.size !== undefined) {
      const paxSize = Number(pax.size);
      if (!Number.isSafeInteger(paxSize) || paxSize < 0) {
        const err = new Error('压缩包 PAX 大小字段无效');
        err.code = 'INVALID_TAR_HEADER';
        throw err;
      }
      size = paxSize;
    }

    const effectivePad = (512 - (size % 512)) % 512;

    // Strictly reject symlinks & hardlinks
    if (typeflag === '2') {
      const err = new Error(`压缩包包含被禁止的符号链接: ${entryName}`);
      err.code = 'SYMLINK_FORBIDDEN';
      throw err;
    }
    if (typeflag === '1') {
      const err = new Error(`压缩包包含被禁止的硬链接: ${entryName}`);
      err.code = 'HARDLINK_FORBIDDEN';
      throw err;
    }
    if (typeflag !== '0' && typeflag !== '5') {
      const err = new Error(`压缩包包含不支持的条目类型 (${typeflag}): ${entryName}`);
      err.code = 'UNSUPPORTED_ENTRY';
      throw err;
    }

    const safe = sanitizeTarEntryPath(entryName, destDir);
    if (safe.skip) {
      remainingData = 0;
      remainingPad = size + effectivePad;
      mode = remainingPad > 0 ? 'SKIP' : 'HEADER';
      return;
    }

    if (typeflag === '5') {
      fs.mkdirSync(safe.fullPath, { recursive: true });
      remainingData = 0;
      remainingPad = size + effectivePad;
      mode = remainingPad > 0 ? 'SKIP' : 'HEADER';
      return;
    }

    // Regular file
    fileCount++;
    if (fileCount > maxFiles) {
      const err = new Error(`压缩包文件数量超过安全上限 (${maxFiles})`);
      err.code = 'ARCHIVE_LIMIT_EXCEEDED';
      throw err;
    }
    totalBytes += size;
    if (totalBytes > maxBytes) {
      const err = new Error('压缩包解压体积超过安全上限');
      err.code = 'ARCHIVE_LIMIT_EXCEEDED';
      throw err;
    }

    fs.mkdirSync(path.dirname(safe.fullPath), { recursive: true });
    currentFd = fs.openSync(safe.fullPath, 'w');
    currentFilePath = safe.fullPath;
    currentFileMode = fileMode > 0 ? fileMode : 0o644;
    remainingData = size;
    remainingPad = effectivePad;

    if (remainingData === 0) {
      closeCurrentFile();
      mode = remainingPad > 0 ? 'SKIP' : 'HEADER';
    } else {
      mode = 'FILE';
    }
  }

  try {
    for await (const chunk of gunzip) {
      totalDecompressedBytes += chunk.length;
      if (totalDecompressedBytes > maxDecompressedBytes) {
        const err = new Error('压缩包解压数据流超过安全上限');
        err.code = 'ARCHIVE_LIMIT_EXCEEDED';
        throw err;
      }
      if (eofReached) continue;
      let offset = 0;
      while (offset < chunk.length && !eofReached) {
        if (mode === 'HEADER') {
          const need = 512 - headerFilled;
          const take = Math.min(need, chunk.length - offset);
          chunk.copy(headerBuf, headerFilled, offset, offset + take);
          headerFilled += take;
          offset += take;
          if (headerFilled === 512) {
            headerFilled = 0;
            processHeader(headerBuf);
          }
        } else if (mode === 'FILE') {
          const take = Math.min(remainingData, chunk.length - offset);
          fs.writeSync(currentFd, chunk, offset, take);
          offset += take;
          remainingData -= take;
          if (remainingData === 0) {
            closeCurrentFile();
            mode = remainingPad > 0 ? 'SKIP' : 'HEADER';
          }
        } else if (mode === 'META') {
          const take = Math.min(remainingData, chunk.length - offset);
          metaChunks.push(Buffer.from(chunk.subarray(offset, offset + take)));
          offset += take;
          remainingData -= take;
          if (remainingData === 0) {
            finishMetaEntry();
            mode = remainingPad > 0 ? 'SKIP' : 'HEADER';
          }
        } else if (mode === 'SKIP') {
          const take = Math.min(remainingPad, chunk.length - offset);
          offset += take;
          remainingPad -= take;
          if (remainingPad === 0) {
            mode = 'HEADER';
          }
        }
      }
    }
  } catch (err) {
    try { closeCurrentFile(); } catch { /* do not mask original error */ }
    input.destroy();
    gunzip.destroy();
    throw err;
  }

  closeCurrentFile();
  if (mode !== 'HEADER' || (headerFilled > 0 && zeroBlockCount === 0) || (totalDecompressedBytes > 0 && zeroBlockCount === 0)) {
    const err = new Error('压缩包数据不完整或已截断');
    err.code = 'TRUNCATED_ARCHIVE';
    throw err;
  }
  return { fileCount, totalBytes };
}

// ---------------------------------------------------------------------------
// Package validation, directory replacement & rollback
// ---------------------------------------------------------------------------

function resolveExtractedPackageRoot(extractDir) {
  if (fs.existsSync(path.join(extractDir, 'plugin.json'))) {
    return extractDir;
  }
  const entries = fs.readdirSync(extractDir, { withFileTypes: true })
    .filter((e) => !e.name.startsWith('.'));
  if (entries.length === 1 && entries[0].isDirectory()) {
    const nested = path.join(extractDir, entries[0].name);
    if (fs.existsSync(path.join(nested, 'plugin.json'))) {
      return nested;
    }
  }
  return null;
}

function walkTreeFiles(rootDir, { rejectSymlinks = false, ignoreTopLevel = null } = {}) {
  const files = [];
  const dirs = [];

  function walk(absDir, relPrefix) {
    let entries;
    try {
      entries = fs.readdirSync(absDir, { withFileTypes: true });
    } catch {
      return;
    }
    for (const entry of entries) {
      if (!relPrefix && ignoreTopLevel && ignoreTopLevel.has(entry.name)) continue;
      const rel = relPrefix ? `${relPrefix}/${entry.name}` : entry.name;
      const full = path.join(absDir, entry.name);
      const lst = fs.lstatSync(full);
      if (lst.isSymbolicLink()) {
        if (rejectSymlinks) {
          const err = new Error(`安装包包含符号链接: ${rel}`);
          err.code = 'SYMLINK_FORBIDDEN';
          throw err;
        }
        continue;
      }
      if (lst.isDirectory()) {
        dirs.push(rel);
        walk(full, rel);
      } else if (lst.isFile()) {
        files.push(rel);
      }
    }
  }

  walk(rootDir, '');
  return { files, dirs };
}

function validateExtractedPlugin(extractDir, { expectedVersion = '', requireNodeModules = true } = {}) {
  const packageRoot = resolveExtractedPackageRoot(extractDir);
  if (!packageRoot) {
    throw Object.assign(new Error('更新包缺少 plugin.json'), { code: 'INVALID_PACKAGE' });
  }

  let manifest;
  try {
    manifest = JSON.parse(fs.readFileSync(path.join(packageRoot, 'plugin.json'), 'utf8'));
  } catch {
    throw Object.assign(new Error('更新包 plugin.json 无法解析'), { code: 'INVALID_PACKAGE' });
  }

  if (!manifest || manifest.name !== EXPECTED_PLUGIN_NAME) {
    throw Object.assign(new Error(`更新包插件名不匹配: ${manifest && manifest.name}`), { code: 'INVALID_PACKAGE' });
  }

  const parsedVer = parseSemver(manifest.version);
  if (!parsedVer || parsedVer.prerelease.length > 0) {
    throw Object.assign(new Error(`更新包版本号无效: ${manifest.version}`), { code: 'INVALID_PACKAGE' });
  }

  if (expectedVersion && compareSemver(parsedVer.version, expectedVersion) !== 0) {
    throw Object.assign(
      new Error(`更新包版本 (${parsedVer.version}) 与 Release 版本 (${expectedVersion}) 不一致`),
      { code: 'VERSION_MISMATCH' },
    );
  }

  const serverFile = path.join(packageRoot, 'sidecars', 'viewer', 'server.mjs');
  const sidecarJson = path.join(packageRoot, 'sidecars', 'viewer', 'sidecar.json');
  if (!fs.existsSync(serverFile) || !fs.statSync(serverFile).isFile()) {
    throw Object.assign(new Error('更新包缺少 sidecars/viewer/server.mjs'), { code: 'INVALID_PACKAGE' });
  }
  if (!fs.existsSync(sidecarJson) || !fs.statSync(sidecarJson).isFile()) {
    throw Object.assign(new Error('更新包缺少 sidecars/viewer/sidecar.json'), { code: 'INVALID_PACKAGE' });
  }
  try {
    JSON.parse(fs.readFileSync(sidecarJson, 'utf8'));
  } catch {
    throw Object.assign(new Error('更新包 sidecar.json 格式无效'), { code: 'INVALID_PACKAGE' });
  }

  if (requireNodeModules) {
    const nmDir = path.join(packageRoot, 'sidecars', 'viewer', 'node_modules');
    if (!fs.existsSync(nmDir) || !fs.statSync(nmDir).isDirectory()) {
      throw Object.assign(new Error('更新包缺少自包含依赖目录 sidecars/viewer/node_modules'), { code: 'MISSING_NODE_MODULES' });
    }
  }

  const tree = walkTreeFiles(packageRoot, { rejectSymlinks: true });
  return {
    packageRoot,
    version: parsedVer.version,
    manifest,
    files: tree.files,
  };
}

function isPreservedLocalPath(relPath) {
  const norm = String(relPath || '').replace(/\\/g, '/');
  if (!norm) return false;
  if (norm === '.git' || norm.startsWith('.git/')) return true;
  if (norm === 'AGENTS.md') return true; // Workspace-only dev rules, never shipped in release
  const base = path.posix.basename(norm);
  if (base === '.env' || (base.startsWith('.env.') && base !== '.env.example')) return true;
  if (/\.local\.[^/]+$/i.test(base)) return true;
  return false;
}

function isTransientLockError(err) {
  const code = err && err.code;
  return code === 'EBUSY' || code === 'EPERM' || code === 'EACCES';
}

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function yieldEventLoop() {
  return new Promise((resolve) => setImmediate(resolve));
}

async function copyFileWithRetry(src, dest, maxAttempts = 5) {
  fs.mkdirSync(path.dirname(dest), { recursive: true });
  let lastErr;
  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    try {
      fs.copyFileSync(src, dest);
      return;
    } catch (err) {
      lastErr = err;
      if (!isTransientLockError(err) || attempt === maxAttempts) break;
      await sleep(attempt * 80);
    }
  }
  throw lastErr;
}

async function atomicCopyFileWithRetry(src, dest, maxAttempts = 5) {
  fs.mkdirSync(path.dirname(dest), { recursive: true });

  let lastErr;
  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    const tmp = path.join(path.dirname(dest), `.qd-${crypto.randomBytes(4).toString('hex')}.tmp`);
    try {
      fs.copyFileSync(src, tmp);
      try {
        const srcStat = fs.statSync(src);
        if (process.platform !== 'win32') {
          fs.chmodSync(tmp, srcStat.mode & 0o777);
        }
      } catch { /* best effort */ }
      try {
        fs.renameSync(tmp, dest);
      } catch (renameErr) {
        // Clear read-only attribute on Windows if dest is read-only, then retry rename
        if (process.platform === 'win32' && isTransientLockError(renameErr)) {
          try { fs.chmodSync(dest, 0o666); } catch { /* ignore */ }
          fs.renameSync(tmp, dest);
        } else {
          throw renameErr;
        }
      }
      return;
    } catch (err) {
      lastErr = err;
      try { fs.rmSync(tmp, { force: true }); } catch { /* ignore */ }
      if (!isTransientLockError(err) || attempt === maxAttempts) break;
      await sleep(attempt * 80);
    }
  }
  throw lastErr;
}

async function removeFileWithRetry(filePath, maxAttempts = 5) {
  let lastErr;
  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    try {
      fs.rmSync(filePath, { force: true });
      return;
    } catch (err) {
      if (process.platform === 'win32' && isTransientLockError(err)) {
        try { fs.chmodSync(filePath, 0o666); } catch { /* ignore */ }
      }
      lastErr = err;
      if (!isTransientLockError(err) || attempt === maxAttempts) break;
      await sleep(attempt * 80);
    }
  }
  throw lastErr;
}

function pruneEmptyDirs(rootDir, relDirs) {
  // Deepest first
  const sorted = [...relDirs].sort((a, b) => b.split('/').length - a.split('/').length);
  for (const rel of sorted) {
    if (isPreservedLocalPath(rel)) continue;
    const full = path.join(rootDir, ...rel.split('/'));
    try {
      const entries = fs.readdirSync(full);
      if (entries.length === 0) fs.rmdirSync(full);
    } catch { /* ignore non-empty or vanished */ }
  }
}

function collectParentDirs(relFiles) {
  const dirs = new Set();
  for (const rel of relFiles) {
    const parts = rel.split('/');
    for (let i = 1; i < parts.length; i++) {
      dirs.add(parts.slice(0, i).join('/'));
    }
  }
  return dirs;
}

async function replacePluginDirectory(packageRoot, pluginDir, backupDir, {
  onBeforeWriteFile = null,
} = {}) {
  // Safety check: target pluginDir must already be a valid antigravity-quickdoc directory
  const targetManifestPath = path.join(pluginDir, 'plugin.json');
  let currentManifest;
  try {
    currentManifest = JSON.parse(fs.readFileSync(targetManifestPath, 'utf8'));
  } catch {
    throw Object.assign(new Error('目标安装目录缺少有效的 plugin.json，已取消替换'), { code: 'INVALID_TARGET_DIR' });
  }
  if (!currentManifest || currentManifest.name !== EXPECTED_PLUGIN_NAME) {
    throw Object.assign(new Error('目标安装目录不是 QuickDoc 插件目录，已拒绝替换'), { code: 'INVALID_TARGET_DIR' });
  }

  const ignoreTopLevel = new Set(['.git']);
  const oldTree = walkTreeFiles(pluginDir, { rejectSymlinks: false, ignoreTopLevel });
  const newTree = walkTreeFiles(packageRoot, { rejectSymlinks: true, ignoreTopLevel });

  const oldPreservedFiles = oldTree.files.filter((rel) => isPreservedLocalPath(rel));
  const oldManagedFiles = oldTree.files.filter((rel) => !isPreservedLocalPath(rel));
  const newManagedFiles = newTree.files.filter((rel) => !isPreservedLocalPath(rel));
  const oldSet = new Set(oldManagedFiles);
  const newSet = new Set(newManagedFiles);
  const oldDirSet = new Set(oldTree.dirs);
  const newParentDirs = collectParentDirs(newManagedFiles);

  // Pre-validate type collisions (Directory -> File & File -> Directory) before mutating anything
  const dirToFileConflicts = [];
  for (const rel of newManagedFiles) {
    if (oldDirSet.has(rel)) {
      const prefix = `${rel}/`;
      const blockedPreserved = oldPreservedFiles.find((p) => p.startsWith(prefix));
      if (blockedPreserved) {
        throw Object.assign(
          new Error(`更新路径与本地保留文件冲突，已取消替换: ${blockedPreserved}`),
          { code: 'LOCAL_FILE_CONFLICT' },
        );
      }
      dirToFileConflicts.push(rel);
    }
  }
  const fileToDirConflicts = [];
  for (const dirRel of newParentDirs) {
    if (oldSet.has(dirRel)) {
      fileToDirConflicts.push(dirRel);
    } else if (oldPreservedFiles.includes(dirRel)) {
      throw Object.assign(
        new Error(`更新目录与本地保留文件冲突，已取消替换: ${dirRel}`),
        { code: 'LOCAL_FILE_CONFLICT' },
      );
    }
  }

  // Step 1: Backup all existing managed files before mutating pluginDir (yielding periodically)
  fs.mkdirSync(backupDir, { recursive: true });
  for (let i = 0; i < oldManagedFiles.length; i++) {
    const rel = oldManagedFiles[i];
    const src = path.join(pluginDir, ...rel.split('/'));
    const dst = path.join(backupDir, ...rel.split('/'));
    await copyFileWithRetry(src, dst);
    if ((i + 1) % 32 === 0) await yieldEventLoop();
  }
  if (!fs.existsSync(path.join(backupDir, 'plugin.json'))) {
    throw Object.assign(new Error('升级前备份校验失败，已中止更新'), { code: 'BACKUP_FAILED' });
  }

  // Step 2: Resolve type collisions, apply new files, remove obsolete files; rollback completely on ANY error
  const writtenFiles = [];
  const removedFiles = [];
  const removedSet = new Set();

  try {
    // 2a. File -> Directory transitions: remove obsolete files blocking new directories first
    for (const rel of fileToDirConflicts) {
      const dst = path.join(pluginDir, ...rel.split('/'));
      await removeFileWithRetry(dst);
      removedFiles.push(rel);
      removedSet.add(rel);
    }

    // 2b. Directory -> File transitions: remove obsolete managed files inside conflicting dirs, then remove empty dirs
    for (const dirRel of dirToFileConflicts) {
      const prefix = `${dirRel}/`;
      for (const oldRel of oldManagedFiles) {
        if (oldRel.startsWith(prefix) && !removedSet.has(oldRel)) {
          await removeFileWithRetry(path.join(pluginDir, ...oldRel.split('/')));
          removedFiles.push(oldRel);
          removedSet.add(oldRel);
        }
      }
      const subDirs = oldTree.dirs.filter((d) => d === dirRel || d.startsWith(prefix));
      pruneEmptyDirs(pluginDir, subDirs);
    }

    // 2c. Write new/updated managed files (yielding periodically to keep HTTP server responsive)
    for (let i = 0; i < newManagedFiles.length; i++) {
      const rel = newManagedFiles[i];
      const src = path.join(packageRoot, ...rel.split('/'));
      const dst = path.join(pluginDir, ...rel.split('/'));
      if (typeof onBeforeWriteFile === 'function') {
        await onBeforeWriteFile(rel, dst);
      }
      await atomicCopyFileWithRetry(src, dst);
      writtenFiles.push(rel);
      if ((i + 1) % 32 === 0) await yieldEventLoop();
    }

    // 2d. Remove remaining obsolete managed files
    let rmTick = 0;
    for (const rel of oldManagedFiles) {
      if (!newSet.has(rel) && !removedSet.has(rel)) {
        const dst = path.join(pluginDir, ...rel.split('/'));
        await removeFileWithRetry(dst);
        removedFiles.push(rel);
        removedSet.add(rel);
        rmTick++;
        if (rmTick % 32 === 0) await yieldEventLoop();
      }
    }

    pruneEmptyDirs(pluginDir, oldTree.dirs);
    return {
      ok: true,
      writtenCount: writtenFiles.length,
      removedCount: removedFiles.length,
    };
  } catch (installErr) {
    const rollbackErrors = [];
    // Remove brand-new files that did not exist before update (must run before restoring File->Dir/Dir->File entries)
    for (let i = 0; i < writtenFiles.length; i++) {
      const rel = writtenFiles[i];
      if (!oldSet.has(rel)) {
        const dst = path.join(pluginDir, ...rel.split('/'));
        try {
          await removeFileWithRetry(dst);
        } catch (e) {
          rollbackErrors.push(`remove ${rel}: ${e && e.message ? e.message : e}`);
        }
      }
      if ((i + 1) % 32 === 0) await yieldEventLoop();
    }
    try { pruneEmptyDirs(pluginDir, [...newParentDirs, ...newTree.dirs]); } catch { /* best effort */ }

    // Restore all backed-up files (plugin.json first, then overwritten & removed files)
    const toRestore = ['plugin.json', ...new Set([...writtenFiles.filter((r) => oldSet.has(r)), ...removedFiles])];
    const restoredSeen = new Set();
    for (let i = 0; i < toRestore.length; i++) {
      const rel = toRestore[i];
      if (restoredSeen.has(rel)) continue;
      restoredSeen.add(rel);
      const bak = path.join(backupDir, ...rel.split('/'));
      const dst = path.join(pluginDir, ...rel.split('/'));
      if (fs.existsSync(bak)) {
        try {
          await atomicCopyFileWithRetry(bak, dst);
        } catch (e) {
          rollbackErrors.push(`restore ${rel}: ${e && e.message ? e.message : e}`);
        }
      }
      if ((i + 1) % 32 === 0) await yieldEventLoop();
    }

    const wrapped = new Error(String(installErr && installErr.message ? installErr.message : installErr));
    wrapped.code = (installErr && installErr.code) || 'INSTALL_FAILED';
    wrapped.rolledBack = rollbackErrors.length === 0;
    if (rollbackErrors.length > 0) wrapped.rollbackError = rollbackErrors.slice(0, 5).join('; ');
    throw wrapped;
  }
}

// ---------------------------------------------------------------------------
// State persistence & UpdateManager
// ---------------------------------------------------------------------------

function readPluginVersionFromDisk(pluginDir) {
  try {
    const manifest = JSON.parse(fs.readFileSync(path.join(pluginDir, 'plugin.json'), 'utf8'));
    const parsed = parseSemver(manifest && manifest.version);
    if (parsed) return parsed.version;
  } catch { /* fallback below */ }
  try {
    const pkg = JSON.parse(fs.readFileSync(path.join(pluginDir, 'sidecars', 'viewer', 'package.json'), 'utf8'));
    const parsed = parseSemver(pkg && pkg.version);
    if (parsed) return parsed.version;
  } catch { /* ignore */ }
  return '0.0.0';
}

function checkNodeRequirement(versionStr = process.versions.node) {
  const major = Number(String(versionStr || '').replace(/^v/i, '').split('.')[0]);
  if (!Number.isFinite(major) || major < MIN_NODE_MAJOR) {
    return { ok: false, error: `需要 Node.js >= ${MIN_NODE_MAJOR}.0.0（当前为 ${versionStr}）` };
  }
  return { ok: true };
}

function createUpdateManager({
  pluginDir,
  dataDir,
  apiUrl = process.env.QUICKDOC_UPDATE_API_URL || DEFAULT_API_URL,
  allowLocalHttp = process.env.QUICKDOC_UPDATE_ALLOW_LOCAL_HTTP === '1',
  checkIntervalMs = CHECK_INTERVAL_MS,
  snoozeDurationMs = SNOOZE_DURATION_MS,
  initialCheckDelayMs = INITIAL_CHECK_DELAY_MS,
  autoCheck = process.env.QUICKDOC_UPDATE_CHECK !== '0',
  requireNodeModules = true,
  nodeVersion = process.versions.node,
  onBeforeWriteFile = null,
} = {}) {
  const resolvedPluginDir = path.resolve(pluginDir);
  const resolvedDataDir = path.resolve(dataDir);
  const statePath = path.join(resolvedDataDir, 'update-state.json');
  const stagingRoot = path.join(resolvedDataDir, 'update-staging');
  const runningVersion = readPluginVersionFromDisk(resolvedPluginDir);

  let persisted = {
    lastCheckedAt: 0,
    latestRelease: null,
    dismissedVersion: '',
    remindAfter: 0,
    snoozedVersion: '',
  };

  function sanitizePersistedRelease(raw) {
    if (!raw || typeof raw !== 'object') return null;
    const parsedVer = parseSemver(raw.version);
    if (!parsedVer || parsedVer.prerelease.length > 0) return null;
    const tb = raw.tarballUrl ? validateDownloadUrl(raw.tarballUrl, { allowLocalHttp }) : { ok: false };
    const cs = raw.checksumUrl ? validateDownloadUrl(raw.checksumUrl, { allowLocalHttp }) : { ok: false };
    const html = raw.htmlUrl ? validateDownloadUrl(raw.htmlUrl, { allowLocalHttp }) : { ok: false };
    const digest = typeof raw.tarballDigest === 'string' && /^[0-9a-f]{64}$/i.test(raw.tarballDigest.trim())
      ? raw.tarballDigest.trim().toLowerCase()
      : '';
    return {
      version: parsedVer.version,
      tagName: typeof raw.tagName === 'string' ? raw.tagName : `v${parsedVer.version}`,
      name: typeof raw.name === 'string' ? raw.name : `v${parsedVer.version}`,
      body: typeof raw.body === 'string' ? raw.body.slice(0, MAX_RELEASE_NOTES_CHARS) : '',
      htmlUrl: html.ok ? html.url : `https://github.com/${DEFAULT_REPO}/releases/tag/v${parsedVer.version}`,
      publishedAt: typeof raw.publishedAt === 'string' ? raw.publishedAt : '',
      tarballUrl: tb.ok ? tb.url : '',
      tarballSize: Number.isFinite(Number(raw.tarballSize)) ? Math.max(0, Number(raw.tarballSize)) : 0,
      tarballDigest: digest,
      checksumUrl: cs.ok ? cs.url : '',
    };
  }

  function loadPersisted() {
    try {
      const raw = JSON.parse(fs.readFileSync(statePath, 'utf8'));
      if (raw && typeof raw === 'object') {
        persisted = {
          lastCheckedAt: Number(raw.lastCheckedAt) || 0,
          latestRelease: sanitizePersistedRelease(raw.latestRelease),
          dismissedVersion: typeof raw.dismissedVersion === 'string' ? raw.dismissedVersion : '',
          remindAfter: Number(raw.remindAfter) || 0,
          snoozedVersion: typeof raw.snoozedVersion === 'string' ? raw.snoozedVersion : '',
        };
      }
    } catch { /* start clean */ }
  }

  function savePersisted() {
    const tmp = `${statePath}.${process.pid}.${crypto.randomBytes(4).toString('hex')}.tmp`;
    try {
      fs.mkdirSync(resolvedDataDir, { recursive: true });
      fs.writeFileSync(tmp, JSON.stringify(persisted, null, 2), 'utf8');
      fs.renameSync(tmp, statePath);
    } catch {
      try { fs.rmSync(tmp, { force: true }); } catch { /* ignore */ }
    }
  }

  loadPersisted();

  let installState = {
    phase: 'idle', // 'idle' | 'downloading' | 'verifying' | 'extracting' | 'installing' | 'installed' | 'error'
    progress: 0,
    message: '',
    error: '',
    rolledBack: false,
    targetVersion: '',
    installedVersion: '',
    requiresRestart: false,
    updatedAt: 0,
  };

  let checkInFlight = null;
  let installInFlight = null;
  let initialTimer = null;
  let periodicTimer = null;
  let lastCheckError = '';

  function setInstallState(patch) {
    installState = { ...installState, ...patch, updatedAt: Date.now() };
  }

  function getStatus(now = Date.now()) {
    const diskVersion = readPluginVersionFromDisk(resolvedPluginDir);
    const rel = persisted.latestRelease;
    const latestVersion = rel && rel.version ? rel.version : '';
    const cmp = latestVersion ? compareSemver(latestVersion, runningVersion) : null;
    const hasUpdate = Boolean(cmp !== null && cmp > 0 && rel && rel.tarballUrl);
    const diskCmp = compareSemver(diskVersion, runningVersion);
    const pendingRestart = Boolean(diskCmp !== null && diskCmp > 0);

    const dismissCmp = persisted.dismissedVersion ? compareSemver(persisted.dismissedVersion, latestVersion) : null;
    const isDismissed = Boolean(hasUpdate && dismissCmp !== null && dismissCmp === 0);
    const snoozeCmp = persisted.snoozedVersion ? compareSemver(persisted.snoozedVersion, latestVersion) : null;
    const isSnoozed = Boolean(
      hasUpdate
      && persisted.remindAfter > now
      && (!persisted.snoozedVersion || (snoozeCmp !== null && snoozeCmp >= 0)),
    );
    const shouldNotify = Boolean(hasUpdate && !isDismissed && !isSnoozed && !pendingRestart);

    return {
      currentVersion: runningVersion,
      installedVersion: diskVersion,
      latestVersion,
      tagName: rel ? (rel.tagName || '') : '',
      releaseName: rel ? (rel.name || '') : '',
      releaseNotes: rel ? (rel.body || '') : '',
      htmlUrl: rel ? (rel.htmlUrl || '') : '',
      publishedAt: rel ? (rel.publishedAt || '') : '',
      tarballSize: rel ? (Number(rel.tarballSize) || 0) : 0,
      hasUpdate,
      shouldNotify,
      pendingRestart,
      dismissedVersion: persisted.dismissedVersion,
      remindAfter: persisted.remindAfter,
      lastCheckedAt: persisted.lastCheckedAt,
      lastCheckError,
      checking: Boolean(checkInFlight),
      installState: { ...installState },
    };
  }

  function maybeTriggerBackgroundCheck() {
    if (!autoCheck || checkInFlight) return false;
    const now = Date.now();
    if (persisted.lastCheckedAt > 0 && (now - persisted.lastCheckedAt) < checkIntervalMs) {
      return false;
    }
    checkForUpdates({ force: false }).catch(() => {});
    return true;
  }

  async function checkForUpdates({ force = false } = {}) {
    if (checkInFlight) return checkInFlight;
    const now = Date.now();
    if (!force && persisted.lastCheckedAt > 0 && (now - persisted.lastCheckedAt) < checkIntervalMs) {
      return { ok: true, cached: true, status: getStatus(now) };
    }

    checkInFlight = (async () => {
      try {
        const rawText = await fetchText(apiUrl, {
          userAgent: `antigravity-quickdoc/${runningVersion}`,
          accept: 'application/vnd.github+json',
          timeoutMs: API_TIMEOUT_MS,
          maxBytes: MAX_JSON_BYTES,
          allowLocalHttp,
        });
        const payload = JSON.parse(rawText);
        const parsed = parseGitHubRelease(payload, { allowLocalHttp });
        persisted.lastCheckedAt = Date.now();
        if (parsed.ok) {
          persisted.latestRelease = parsed.release;
          lastCheckError = '';
        } else {
          // Draft / prerelease / non-semver: keep silent and do not treat as installable
          lastCheckError = '';
        }
        savePersisted();
        return { ok: true, cached: false, status: getStatus() };
      } catch (err) {
        lastCheckError = String(err && err.message ? err.message : err);
        return { ok: false, error: lastCheckError, status: getStatus() };
      } finally {
        checkInFlight = null;
      }
    })();

    return checkInFlight;
  }

  function dismissVersion(version) {
    const target = typeof version === 'string' && version.trim()
      ? (parseSemver(version) ? parseSemver(version).version : '')
      : (persisted.latestRelease && persisted.latestRelease.version ? persisted.latestRelease.version : '');
    if (!target) {
      return { ok: false, error: '无效的版本号' };
    }
    persisted.dismissedVersion = target;
    persisted.remindAfter = 0;
    persisted.snoozedVersion = '';
    savePersisted();
    return { ok: true, status: getStatus() };
  }

  function remindLater(version, durationMs = snoozeDurationMs) {
    let target = '';
    if (typeof version === 'string' && version.trim()) {
      const parsed = parseSemver(version);
      if (!parsed) return { ok: false, error: '无效的版本号' };
      target = parsed.version;
    } else if (persisted.latestRelease && persisted.latestRelease.version) {
      target = persisted.latestRelease.version;
    }
    const dur = Number.isFinite(Number(durationMs)) && Number(durationMs) > 0
      ? Math.min(Number(durationMs), 30 * 24 * 60 * 60 * 1000)
      : snoozeDurationMs;
    persisted.snoozedVersion = target;
    persisted.remindAfter = Date.now() + dur;
    savePersisted();
    return { ok: true, status: getStatus() };
  }

  async function runInstallPipeline() {
    const nodeCheck = checkNodeRequirement(nodeVersion);
    if (!nodeCheck.ok) {
      setInstallState({ phase: 'error', error: nodeCheck.error, message: nodeCheck.error, rolledBack: false });
      return { ok: false, code: 'NODE_VERSION', error: nodeCheck.error, status: getStatus() };
    }

    if (!persisted.latestRelease || !persisted.latestRelease.tarballUrl) {
      await checkForUpdates({ force: true });
    }
    const rel = persisted.latestRelease;
    if (!rel || !rel.version || !rel.tarballUrl) {
      const msg = '未找到可安装的正式版本更新包（antigravity-quickdoc.tar.gz）';
      setInstallState({ phase: 'error', error: msg, message: msg, rolledBack: false });
      return { ok: false, code: 'NO_UPDATE_ASSET', error: msg, status: getStatus() };
    }

    const cmp = compareSemver(rel.version, runningVersion);
    if (cmp === null || cmp <= 0) {
      const msg = `当前已是最新版本 (v${runningVersion})`;
      setInstallState({ phase: 'idle', error: '', message: msg, rolledBack: false });
      return { ok: false, code: 'UP_TO_DATE', error: msg, status: getStatus() };
    }

    const diskVersion = readPluginVersionFromDisk(resolvedPluginDir);
    const diskCmp = compareSemver(rel.version, diskVersion);
    if (diskCmp !== null && diskCmp <= 0 && compareSemver(diskVersion, runningVersion) > 0) {
      setInstallState({
        phase: 'installed',
        progress: 100,
        message: `v${diskVersion} 已安装完成，请重启 QuickDoc 生效`,
        error: '',
        rolledBack: false,
        targetVersion: diskVersion,
        installedVersion: diskVersion,
        requiresRestart: true,
      });
      return {
        ok: true,
        installedVersion: diskVersion,
        releaseNotes: rel.body || '',
        requiresRestart: true,
        status: getStatus(),
      };
    }

    const attemptId = `${Date.now()}-${crypto.randomBytes(4).toString('hex')}`;
    const attemptDir = path.join(stagingRoot, attemptId);
    const tarballPath = path.join(attemptDir, TARBALL_ASSET_NAME);
    const extractDir = path.join(attemptDir, 'extract');
    const backupDir = path.join(attemptDir, 'backup');

    setInstallState({
      phase: 'downloading',
      progress: 0,
      message: `正在下载 v${rel.version}…`,
      error: '',
      rolledBack: false,
      targetVersion: rel.version,
      installedVersion: '',
      requiresRestart: false,
    });

    try {
      fs.mkdirSync(attemptDir, { recursive: true });

      // 1. Download tarball with streaming SHA-256
      const dl = await downloadToFile(rel.tarballUrl, tarballPath, {
        userAgent: `antigravity-quickdoc/${runningVersion}`,
        timeoutMs: DOWNLOAD_TIMEOUT_MS,
        maxBytes: MAX_TARBALL_BYTES,
        allowLocalHttp,
        onProgress: ({ downloadedBytes, totalBytes }) => {
          const denom = totalBytes || rel.tarballSize || 0;
          const pct = denom > 0 ? Math.min(99, Math.round((downloadedBytes / denom) * 100)) : 0;
          setInstallState({
            phase: 'downloading',
            progress: pct,
            message: denom > 0 ? `正在下载 v${rel.version} (${pct}%)…` : `正在下载 v${rel.version}…`,
          });
        },
      });

      // 2. Verify SHA-256 (fail closed: require SHA256SUMS.txt or GitHub asset digest; cross-check if both exist)
      setInstallState({ phase: 'verifying', progress: 100, message: '正在校验 SHA-256 完整性…' });
      let sumHash = '';
      if (rel.checksumUrl) {
        let sumText;
        try {
          sumText = await fetchText(rel.checksumUrl, {
            userAgent: `antigravity-quickdoc/${runningVersion}`,
            accept: 'text/plain',
            timeoutMs: API_TIMEOUT_MS,
            maxBytes: MAX_CHECKSUM_BYTES,
            allowLocalHttp,
          });
        } catch (err) {
          throw Object.assign(
            new Error(`下载 SHA256SUMS.txt 失败，已中止安装: ${err && err.message ? err.message : err}`),
            { code: 'CHECKSUM_FETCH_FAILED' },
          );
        }
        sumHash = parseSha256Sums(sumText, TARBALL_ASSET_NAME) || '';
        if (!sumHash) {
          throw Object.assign(
            new Error(`SHA256SUMS.txt 中未找到 ${TARBALL_ASSET_NAME} 的校验值，已中止安装`),
            { code: 'CHECKSUM_MISSING_ENTRY' },
          );
        }
      }
      const digestHash = rel.tarballDigest || '';
      if (!sumHash && !digestHash) {
        throw Object.assign(
          new Error('Release 缺少 SHA-256 校验信息（SHA256SUMS.txt 或资产摘要），出于安全原因已中止安装'),
          { code: 'CHECKSUM_MISSING' },
        );
      }
      if ((sumHash && sumHash !== dl.sha256) || (digestHash && digestHash !== dl.sha256)) {
        throw Object.assign(
          new Error('更新包 SHA-256 校验不匹配，文件可能损坏或被篡改，已中止安装'),
          { code: 'CHECKSUM_MISMATCH' },
        );
      }

      // 3. Safe streaming extraction (0 symlinks, anti-tar-slip)
      setInstallState({ phase: 'extracting', message: '正在解压更新包…' });
      await yieldEventLoop();
      await extractTarGzSafe(tarballPath, extractDir);

      // 4. Validate extracted plugin bundle
      const validated = validateExtractedPlugin(extractDir, {
        expectedVersion: rel.version,
        requireNodeModules,
      });

      // 5. Replace installed plugin files with backup & automatic rollback
      setInstallState({ phase: 'installing', message: `正在安装 v${validated.version}…` });
      await yieldEventLoop();
      await replacePluginDirectory(validated.packageRoot, resolvedPluginDir, backupDir, {
        onBeforeWriteFile,
      });

      // Clear snooze/dismiss for this version once installed
      persisted.dismissedVersion = '';
      persisted.remindAfter = 0;
      persisted.snoozedVersion = '';
      savePersisted();

      setInstallState({
        phase: 'installed',
        progress: 100,
        message: `v${validated.version} 已安装完成，请重启 QuickDoc 生效`,
        error: '',
        rolledBack: false,
        targetVersion: validated.version,
        installedVersion: validated.version,
        requiresRestart: true,
      });
      return {
        ok: true,
        installedVersion: validated.version,
        releaseNotes: rel.body || '',
        requiresRestart: true,
        status: getStatus(),
      };
    } catch (err) {
      const msg = String(err && err.message ? err.message : err);
      const rolledBack = Boolean(err && err.rolledBack);
      setInstallState({
        phase: 'error',
        message: rolledBack ? `安装失败并已自动回滚至 v${runningVersion}` : '安装失败',
        error: msg,
        rolledBack,
        requiresRestart: false,
      });
      return {
        ok: false,
        code: (err && err.code) || 'INSTALL_FAILED',
        error: msg,
        rolledBack,
        status: getStatus(),
      };
    } finally {
      try { fs.rmSync(attemptDir, { recursive: true, force: true }); } catch { /* best effort */ }
    }
  }

  function startInstall() {
    if (installInFlight) {
      return { ok: false, alreadyRunning: true, promise: installInFlight, status: getStatus() };
    }
    const targetVer = (persisted.latestRelease && persisted.latestRelease.version) || '';
    setInstallState({
      phase: 'downloading',
      progress: 0,
      message: targetVer ? `准备下载 v${targetVer}…` : '正在准备更新…',
      error: '',
      rolledBack: false,
      targetVersion: targetVer,
      installedVersion: '',
      requiresRestart: false,
    });
    const p = runInstallPipeline().finally(() => {
      installInFlight = null;
    });
    installInFlight = p;
    return { ok: true, alreadyRunning: false, promise: p, status: getStatus() };
  }

  function pruneStaleStaging(maxAgeMs = 60 * 60 * 1000) {
    let entries;
    try {
      entries = fs.readdirSync(stagingRoot, { withFileTypes: true });
    } catch {
      return;
    }
    const cutoff = Date.now() - maxAgeMs;
    for (const entry of entries) {
      const full = path.join(stagingRoot, entry.name);
      try {
        const st = fs.statSync(full);
        if (st.mtimeMs < cutoff) {
          fs.rmSync(full, { recursive: true, force: true });
        }
      } catch { /* best effort */ }
    }
  }

  function startScheduler() {
    pruneStaleStaging();
    if (!autoCheck) return;
    stopScheduler();
    initialTimer = setTimeout(() => {
      checkForUpdates({ force: false }).catch(() => {});
    }, initialCheckDelayMs);
    if (typeof initialTimer.unref === 'function') initialTimer.unref();

    periodicTimer = setInterval(() => {
      checkForUpdates({ force: false }).catch(() => {});
    }, checkIntervalMs);
    if (typeof periodicTimer.unref === 'function') periodicTimer.unref();
  }

  function stopScheduler() {
    if (initialTimer) { clearTimeout(initialTimer); initialTimer = null; }
    if (periodicTimer) { clearInterval(periodicTimer); periodicTimer = null; }
  }

  return {
    getCurrentVersion: () => runningVersion,
    isInstalling: () => Boolean(installInFlight),
    getStatus,
    maybeTriggerBackgroundCheck,
    checkForUpdates,
    dismissVersion,
    remindLater,
    startInstall,
    startScheduler,
    stopScheduler,
  };
}

export {
  DEFAULT_REPO,
  DEFAULT_API_URL,
  TARBALL_ASSET_NAME,
  CHECKSUM_ASSET_NAME,
  CHECK_INTERVAL_MS,
  SNOOZE_DURATION_MS,
  parseSemver,
  compareSemver,
  isStableSemver,
  validateDownloadUrl,
  parseGitHubRelease,
  parseSha256Sums,
  extractTarGzSafe,
  validateExtractedPlugin,
  replacePluginDirectory,
  readPluginVersionFromDisk,
  createUpdateManager,
};
