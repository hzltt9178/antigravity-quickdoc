import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import http from 'node:http';
import crypto from 'node:crypto';
import zlib from 'node:zlib';
import { spawn, spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

import {
  parseSemver,
  compareSemver,
  isStableSemver,
  validateDownloadUrl,
  parseGitHubRelease,
  parseSha256Sums,
  extractTarGzSafe,
  replacePluginDirectory,
  createUpdateManager,
} from '../lib/updater.mjs';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const VIEWER_ROOT = path.resolve(__dirname, '..');
const TEST_ROOT = path.join(os.tmpdir(), `quickdoc-updater-test-${process.pid}-${Date.now()}`);

// ---------------------------------------------------------------------------
// Minimal USTAR/PAX tar.gz builder for deterministic offline tests
// ---------------------------------------------------------------------------

function makeTarHeader(name, size, typeflag = '0', mode = 0o644) {
  const header = Buffer.alloc(512, 0);
  const nameBuf = Buffer.from(name, 'utf8');
  nameBuf.copy(header, 0, 0, Math.min(100, nameBuf.length));
  Buffer.from(mode.toString(8).padStart(7, '0') + '\0', 'ascii').copy(header, 100);
  Buffer.from('0000000\0', 'ascii').copy(header, 108);
  Buffer.from('0000000\0', 'ascii').copy(header, 116);
  Buffer.from(size.toString(8).padStart(11, '0') + '\0', 'ascii').copy(header, 124);
  Buffer.from(Math.floor(Date.now() / 1000).toString(8).padStart(11, '0') + '\0', 'ascii').copy(header, 136);
  header.fill(0x20, 148, 156);
  header[156] = typeflag.charCodeAt(0);
  Buffer.from('ustar\0', 'ascii').copy(header, 257);
  Buffer.from('00', 'ascii').copy(header, 263);
  let sum = 0;
  for (let i = 0; i < 512; i++) sum += header[i];
  Buffer.from(sum.toString(8).padStart(6, '0') + '\0 ', 'ascii').copy(header, 148);
  return header;
}

function makePaxEntry(records) {
  const parts = [];
  for (const [key, val] of Object.entries(records)) {
    const body = ` ${key}=${val}\n`;
    let len = Buffer.byteLength(body, 'utf8') + 1;
    while (String(len).length + Buffer.byteLength(body, 'utf8') !== len) {
      len = String(len).length + Buffer.byteLength(body, 'utf8');
    }
    parts.push(Buffer.from(`${len}${body}`, 'utf8'));
  }
  const data = Buffer.concat(parts);
  const header = makeTarHeader('PaxHeader/entry', data.length, 'x', 0o644);
  const pad = (512 - (data.length % 512)) % 512;
  return Buffer.concat([header, data, Buffer.alloc(pad, 0)]);
}

function buildTarGz(entries) {
  const chunks = [];
  for (const entry of entries) {
    const typeflag = entry.typeflag || '0';
    const data = entry.content !== undefined
      ? (Buffer.isBuffer(entry.content) ? entry.content : Buffer.from(String(entry.content), 'utf8'))
      : Buffer.alloc(0);
    const nameBytes = Buffer.byteLength(entry.name, 'utf8');
    if (nameBytes > 95) {
      chunks.push(makePaxEntry({ path: entry.name }));
      chunks.push(makeTarHeader('pax-long-entry', data.length, typeflag, entry.mode || 0o644));
    } else {
      chunks.push(makeTarHeader(entry.name, data.length, typeflag, entry.mode || 0o644));
    }
    if (data.length > 0) {
      chunks.push(data);
      const pad = (512 - (data.length % 512)) % 512;
      if (pad > 0) chunks.push(Buffer.alloc(pad, 0));
    }
  }
  chunks.push(Buffer.alloc(1024, 0));
  return zlib.gzipSync(Buffer.concat(chunks));
}

function sha256Hex(buf) {
  return crypto.createHash('sha256').update(buf).digest('hex');
}

function createFakePluginDir(dir, version = '1.3.0') {
  fs.mkdirSync(path.join(dir, 'sidecars', 'viewer', 'node_modules', 'demo-pkg'), { recursive: true });
  fs.mkdirSync(path.join(dir, 'rules'), { recursive: true });
  fs.writeFileSync(path.join(dir, 'plugin.json'), JSON.stringify({
    name: 'antigravity-quickdoc',
    displayName: 'QuickDoc',
    version,
  }, null, 2));
  fs.writeFileSync(path.join(dir, 'sidecars', 'viewer', 'server.mjs'), `// server ${version}\n`);
  fs.writeFileSync(path.join(dir, 'sidecars', 'viewer', 'sidecar.json'), JSON.stringify({
    command: 'node',
    args: ['server.mjs'],
    restart_policy: 'always',
  }, null, 2));
  fs.writeFileSync(path.join(dir, 'sidecars', 'viewer', 'node_modules', 'demo-pkg', 'index.js'), `export const v = '${version}';\n`);
  fs.writeFileSync(path.join(dir, 'rules', 'AGENTS.md'), `rules ${version}\n`);
  fs.writeFileSync(path.join(dir, 'old-obsolete.txt'), 'remove me on upgrade\n');
  // Local files that must be preserved across upgrades
  fs.writeFileSync(path.join(dir, 'AGENTS.md'), 'workspace dev rules must stay\n');
  fs.writeFileSync(path.join(dir, 'rules', 'AGENTS.local.md'), 'user local rule must stay\n');
}

function buildValidReleaseTarball(version = '1.4.0') {
  const longNmPath = `sidecars/viewer/node_modules/${'nested-package-segment/'.repeat(5)}deep-file-name-exceeding-ustar-100-bytes.js`;
  return buildTarGz([
    {
      name: 'plugin.json',
      content: JSON.stringify({ name: 'antigravity-quickdoc', displayName: 'QuickDoc', version }, null, 2),
    },
    { name: 'sidecars/viewer/server.mjs', content: `// server ${version}\n` },
    {
      name: 'sidecars/viewer/sidecar.json',
      content: JSON.stringify({ command: 'node', args: ['server.mjs'], restart_policy: 'always' }, null, 2),
    },
    { name: 'sidecars/viewer/node_modules/demo-pkg/index.js', content: `export const v = '${version}';\n` },
    { name: longNmPath, content: '// pax long path ok\n' },
    { name: 'rules/AGENTS.md', content: `rules ${version}\n` },
    { name: 'new-feature.txt', content: `hello ${version}\n` },
  ]);
}

async function startMockReleaseServer(handler) {
  const server = http.createServer(handler);
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
  const { port } = server.address();
  return {
    server,
    baseUrl: `http://127.0.0.1:${port}`,
    close: () => new Promise((resolve) => server.close(resolve)),
  };
}

async function startQuickDocServer(envExtra = {}) {
  const token = 'upd-test-token-98765';
  return new Promise((resolve, reject) => {
    const child = spawn(process.execPath, ['server.mjs'], {
      cwd: VIEWER_ROOT,
      env: {
        ...process.env,
        ANTIGRAVITY_SIDECAR_WEB_PORT: '0',
        ANTIGRAVITY_SIDECAR_UI_TOKEN: token,
        ANTIGRAVITY_LS_ADDRESS: '',
        ANTIGRAVITY_CSRF_TOKEN: '',
        ANTIGRAVITY_AGENTAPI_EXE: '',
        ...envExtra,
      },
      stdio: ['ignore', 'pipe', 'pipe'],
    });
    let stderr = '';
    const timer = setTimeout(() => {
      child.kill();
      reject(new Error(`Server startup timeout. stderr: ${stderr}`));
    }, 15000);
    child.stdout.on('data', (chunk) => {
      const m = chunk.toString('utf8').match(/READY\s+(http:\/\/127\.0\.0\.1:\d+)/);
      if (m) {
        clearTimeout(timer);
        resolve({ child, baseUrl: m[1], token });
      }
    });
    child.stderr.on('data', (chunk) => { stderr += chunk.toString('utf8'); });
    child.on('exit', (code) => {
      clearTimeout(timer);
      reject(new Error(`Server exited early (${code}). stderr: ${stderr}`));
    });
  });
}

async function run() {
  fs.rmSync(TEST_ROOT, { recursive: true, force: true });
  fs.mkdirSync(TEST_ROOT, { recursive: true });

  try {
    // -----------------------------------------------------------------------
    // 1. SemVer parsing & comparison
    // -----------------------------------------------------------------------
    console.log('1. Testing SemVer parsing & comparison...');
    assert.equal(compareSemver('1.3.0', 'v1.3.0'), 0);
    assert.equal(compareSemver('v1.3.1', '1.3.0'), 1);
    assert.equal(compareSemver('1.10.0', '1.9.9'), 1);
    assert.equal(compareSemver('2.0.0', '1.99.99'), 1);
    assert.equal(compareSemver('1.3.0', '1.4.0'), -1);
    assert.equal(compareSemver('1.4.0-alpha.1', '1.4.0-beta.1'), -1);
    assert.equal(compareSemver('1.4.0-rc.1', '1.4.0'), -1);
    assert.equal(compareSemver('1.4.0', '1.4.0-rc.1'), 1);
    assert.equal(compareSemver('1.3.0+build.1', '1.3.0+build.2'), 0);
    assert.equal(compareSemver('not-a-ver', '1.3.0'), null);
    assert.equal(parseSemver('1.03.0'), null, 'Leading zeros in numeric identifiers must be rejected');
    assert.equal(isStableSemver('v1.4.0'), true);
    assert.equal(isStableSemver('1.4.0-beta.1'), false);
    assert.equal(isStableSemver('latest'), false);

    // -----------------------------------------------------------------------
    // 2. GitHub Release parsing, URL validation & SHA256SUMS parsing
    // -----------------------------------------------------------------------
    console.log('2. Testing GitHub Release & SHA256SUMS parsing...');
    assert.equal(parseGitHubRelease({ draft: true, tag_name: 'v1.4.0' }).ok, false);
    assert.equal(parseGitHubRelease({ prerelease: true, tag_name: 'v1.4.0' }).ok, false);
    assert.equal(parseGitHubRelease({ draft: false, prerelease: false, tag_name: 'v1.4.0-rc.1' }).ok, false);
    assert.equal(parseGitHubRelease({ draft: false, prerelease: false, tag_name: 'nightly' }).ok, false);

    const parsedRel = parseGitHubRelease({
      tag_name: 'v1.4.0',
      name: 'QuickDoc v1.4.0',
      draft: false,
      prerelease: false,
      published_at: '2026-12-21T10:00:00Z',
      html_url: 'https://github.com/hzltt9178/antigravity-quickdoc/releases/tag/v1.4.0',
      body: '## Highlights\n- One-click update',
      assets: [
        {
          name: 'antigravity-quickdoc.tar.gz',
          size: 123456,
          digest: `sha256:${'a'.repeat(64)}`,
          browser_download_url: 'https://github.com/hzltt9178/antigravity-quickdoc/releases/download/v1.4.0/antigravity-quickdoc.tar.gz',
        },
        {
          name: 'SHA256SUMS.txt',
          size: 256,
          browser_download_url: 'https://github.com/hzltt9178/antigravity-quickdoc/releases/download/v1.4.0/SHA256SUMS.txt',
        },
      ],
    });
    assert.equal(parsedRel.ok, true);
    assert.equal(parsedRel.release.version, '1.4.0');
    assert.equal(parsedRel.release.tarballDigest, 'a'.repeat(64));
    assert.ok(parsedRel.release.tarballUrl.endsWith('/antigravity-quickdoc.tar.gz'));
    assert.ok(parsedRel.release.checksumUrl.endsWith('/SHA256SUMS.txt'));

    // Untrusted download hosts must be rejected
    assert.equal(validateDownloadUrl('https://evil.example.com/antigravity-quickdoc.tar.gz').ok, false);
    assert.equal(validateDownloadUrl('http://github.com/foo/bar.tar.gz').ok, false);
    assert.equal(validateDownloadUrl('https://objects.githubusercontent.com/abc/pkg.tar.gz').ok, true);

    // SHA256SUMS.txt formats
    const h1 = '0123456789abcdef'.repeat(4);
    const h2 = 'fedcba9876543210'.repeat(4);
    assert.equal(parseSha256Sums(`${h1}  other.zip\n${h2}  antigravity-quickdoc.tar.gz\n`), h2);
    assert.equal(parseSha256Sums(`${h1.toUpperCase()} *./antigravity-quickdoc.tar.gz`), h1);
    assert.equal(parseSha256Sums(`SHA256  ${h2}  C:\\dist\\antigravity-quickdoc.tar.gz`), h2);
    assert.equal(parseSha256Sums(`${h1}  other.zip`), null);

    // -----------------------------------------------------------------------
    // 3. Safe streaming tar.gz extraction (PAX long path, 0 symlinks, anti-traversal)
    // -----------------------------------------------------------------------
    console.log('3. Testing safe tar.gz extractor (PAX, symlinks, path traversal)...');
    const tarTestDir = path.join(TEST_ROOT, 'tar-tests');
    fs.mkdirSync(tarTestDir, { recursive: true });

    const symlinkTar = path.join(tarTestDir, 'symlink.tar.gz');
    fs.writeFileSync(symlinkTar, buildTarGz([{ name: 'evil-link', typeflag: '2' }]));
    await assert.rejects(
      extractTarGzSafe(symlinkTar, path.join(tarTestDir, 'out-sym')),
      (err) => err && err.code === 'SYMLINK_FORBIDDEN',
    );

    const hardlinkTar = path.join(tarTestDir, 'hardlink.tar.gz');
    fs.writeFileSync(hardlinkTar, buildTarGz([{ name: 'evil-hard', typeflag: '1' }]));
    await assert.rejects(
      extractTarGzSafe(hardlinkTar, path.join(tarTestDir, 'out-hard')),
      (err) => err && err.code === 'HARDLINK_FORBIDDEN',
    );

    const slipTar = path.join(tarTestDir, 'slip.tar.gz');
    fs.writeFileSync(slipTar, buildTarGz([{ name: '../outside.txt', content: 'pwn' }]));
    await assert.rejects(
      extractTarGzSafe(slipTar, path.join(tarTestDir, 'out-slip')),
      (err) => err && err.code === 'UNSAFE_TAR_PATH',
    );

    const absTar = path.join(tarTestDir, 'abs.tar.gz');
    fs.writeFileSync(absTar, buildTarGz([{ name: '/etc/evil', content: 'pwn' }]));
    await assert.rejects(
      extractTarGzSafe(absTar, path.join(tarTestDir, 'out-abs')),
      (err) => err && err.code === 'UNSAFE_TAR_PATH',
    );

    // Windows-unsafe paths: ./C:/..., NTFS ADS, reserved device name, trailing dot
    for (const [label, badName] of [
      ['rel-drive', './C:/evil.txt'],
      ['ads', 'plugin.json:hidden'],
      ['win-device', 'dir/CON.txt'],
      ['trailing-dot', 'dir/file.'],
    ]) {
      const p = path.join(tarTestDir, `${label}.tar.gz`);
      fs.writeFileSync(p, buildTarGz([{ name: badName, content: 'x' }]));
      await assert.rejects(
        extractTarGzSafe(p, path.join(tarTestDir, `out-${label}`)),
        (err) => err && err.code === 'UNSAFE_TAR_PATH',
        `Expected UNSAFE_TAR_PATH for ${badName}`,
      );
    }

    // Corrupted tar header checksum must be rejected
    const badCksumHeader = makeTarHeader('ok.txt', 0, '0', 0o644);
    badCksumHeader[0] = 0x58; // mutate name without recalculating checksum
    const badCksumTar = path.join(tarTestDir, 'bad-cksum.tar.gz');
    fs.writeFileSync(badCksumTar, zlib.gzipSync(Buffer.concat([badCksumHeader, Buffer.alloc(1024, 0)])));
    await assert.rejects(
      extractTarGzSafe(badCksumTar, path.join(tarTestDir, 'out-bad-cksum')),
      (err) => err && err.code === 'INVALID_TAR_HEADER',
    );

    // Truncated tar without EOF zero blocks must be rejected
    const truncTar = path.join(tarTestDir, 'trunc.tar.gz');
    fs.writeFileSync(truncTar, zlib.gzipSync(makeTarHeader('empty.txt', 0, '0', 0o644)));
    await assert.rejects(
      extractTarGzSafe(truncTar, path.join(tarTestDir, 'out-trunc')),
      (err) => err && err.code === 'TRUNCATED_ARCHIVE',
    );

    // Verify compatibility with real OS tar (bsdtar on Windows/macOS, GNU tar on Linux)
    const osTarSrc = path.join(tarTestDir, 'os-tar-src');
    createFakePluginDir(osTarSrc, '1.4.1');
    const osTarArchive = path.join(tarTestDir, 'os-real.tar.gz');
    const tarRun = spawnSync('tar', ['-czf', osTarArchive, '-C', osTarSrc, 'plugin.json', 'rules', 'sidecars'], {
      encoding: 'utf8',
    });
    if (!tarRun.error && tarRun.status === 0) {
      const osOutDir = path.join(tarTestDir, 'os-tar-out');
      const extracted = await extractTarGzSafe(osTarArchive, osOutDir);
      assert.ok(extracted.fileCount >= 4, 'Real OS tar archive must extract all files');
      assert.equal(JSON.parse(fs.readFileSync(path.join(osOutDir, 'plugin.json'), 'utf8')).version, '1.4.1');
      assert.equal(fs.readFileSync(path.join(osOutDir, 'sidecars', 'viewer', 'server.mjs'), 'utf8'), '// server 1.4.1\n');
    }

    // -----------------------------------------------------------------------
    // 4. UpdateManager: cache, dismiss, remind-later, silent failure
    // -----------------------------------------------------------------------
    console.log('4. Testing UpdateManager cache, ignore version, snooze & silent failure...');
    let releaseVersion = '1.4.0';
    let apiHits = 0;
    let failApi = false;
    let tarballBytes = buildValidReleaseTarball('1.4.0');
    let checksumBody = `${sha256Hex(tarballBytes)}  antigravity-quickdoc.tar.gz\n`;
    let includeChecksumAsset = true;
    let assetDigest = '';

    const mock = await startMockReleaseServer((req, res) => {
      if (req.url === '/releases/latest') {
        apiHits++;
        if (failApi) {
          res.writeHead(503, { 'Content-Type': 'text/plain' });
          res.end('GitHub unavailable');
          return;
        }
        const assets = [{
          name: 'antigravity-quickdoc.tar.gz',
          size: tarballBytes.length,
          ...(assetDigest ? { digest: assetDigest } : {}),
          browser_download_url: `${mock.baseUrl}/download/antigravity-quickdoc.tar.gz`,
        }];
        if (includeChecksumAsset) {
          assets.push({
            name: 'SHA256SUMS.txt',
            size: Buffer.byteLength(checksumBody),
            browser_download_url: `${mock.baseUrl}/download/SHA256SUMS.txt`,
          });
        }
        res.writeHead(200, { 'Content-Type': 'application/json' });
        res.end(JSON.stringify({
          tag_name: `v${releaseVersion}`,
          name: `QuickDoc v${releaseVersion}`,
          draft: false,
          prerelease: false,
          published_at: '2026-12-21T12:00:00Z',
          html_url: 'https://github.com/hzltt9178/antigravity-quickdoc/releases/tag/v1.4.0',
          body: `### v${releaseVersion}\n- Added auto-updater\n- Improved stability`,
          assets,
        }));
        return;
      }
      if (req.url === '/download/antigravity-quickdoc.tar.gz') {
        // Test redirect hop too!
        res.writeHead(302, { Location: `${mock.baseUrl}/cdn/antigravity-quickdoc.tar.gz` });
        res.end();
        return;
      }
      if (req.url === '/cdn/antigravity-quickdoc.tar.gz') {
        res.writeHead(200, {
          'Content-Type': 'application/gzip',
          'Content-Length': tarballBytes.length,
        });
        res.end(tarballBytes);
        return;
      }
      if (req.url === '/download/SHA256SUMS.txt') {
        res.writeHead(200, { 'Content-Type': 'text/plain' });
        res.end(checksumBody);
        return;
      }
      res.writeHead(404);
      res.end('Not Found');
    });

    try {
      const pluginDir = path.join(TEST_ROOT, 'plugin-happy');
      const dataDir = path.join(TEST_ROOT, 'data-happy');
      createFakePluginDir(pluginDir, '1.3.0');
      fs.mkdirSync(path.join(dataDir, 'backups'), { recursive: true });
      fs.writeFileSync(path.join(dataDir, 'recent.json'), JSON.stringify([{ path: '/demo.md', name: 'demo.md' }]));
      fs.writeFileSync(path.join(dataDir, 'backups', 'snap.docx'), 'backup-bytes');

      const mgr = createUpdateManager({
        pluginDir,
        dataDir,
        apiUrl: `${mock.baseUrl}/releases/latest`,
        allowLocalHttp: true,
        autoCheck: false,
      });

      // Check hits mock once, second non-forced check uses cache
      const r1 = await mgr.checkForUpdates();
      assert.equal(r1.ok, true);
      assert.equal(r1.cached, false);
      assert.equal(r1.status.hasUpdate, true);
      assert.equal(r1.status.shouldNotify, true);
      assert.equal(r1.status.latestVersion, '1.4.0');
      assert.equal(apiHits, 1);

      const r2 = await mgr.checkForUpdates();
      assert.equal(r2.ok, true);
      assert.equal(r2.cached, true);
      assert.equal(apiHits, 1, 'Second check within TTL must use cache');

      // Dismiss version 1.4.0 persists across restarts
      mgr.dismissVersion('1.4.0');
      assert.equal(mgr.getStatus().shouldNotify, false);
      const mgrReloaded = createUpdateManager({
        pluginDir,
        dataDir,
        apiUrl: `${mock.baseUrl}/releases/latest`,
        allowLocalHttp: true,
        autoCheck: false,
      });
      assert.equal(mgrReloaded.getStatus().dismissedVersion, '1.4.0');
      assert.equal(mgrReloaded.getStatus().shouldNotify, false);

      // Newer version 1.5.0 must notify again even though 1.4.0 was dismissed!
      releaseVersion = '1.5.0';
      await mgrReloaded.checkForUpdates({ force: true });
      assert.equal(mgrReloaded.getStatus().latestVersion, '1.5.0');
      assert.equal(mgrReloaded.getStatus().shouldNotify, true);

      // Remind later snoozes 1.5.0 until after duration
      const baseNow = Date.now();
      mgrReloaded.remindLater('1.5.0', 60 * 60 * 1000);
      assert.equal(mgrReloaded.getStatus(baseNow + 1000).shouldNotify, false);
      assert.equal(mgrReloaded.getStatus(baseNow + 2 * 60 * 60 * 1000).shouldNotify, true);

      // Silent network failure preserves previous cached release without throwing
      failApi = true;
      const failRes = await mgrReloaded.checkForUpdates({ force: true });
      assert.equal(failRes.ok, false);
      assert.equal(failRes.status.latestVersion, '1.5.0', 'Failed refresh must preserve previous cached release');
      failApi = false;

      // Reset back to 1.4.0 for install tests
      releaseVersion = '1.4.0';

      // ---------------------------------------------------------------------
      // 5. Download checksum mismatch aborts without modifying pluginDir
      // ---------------------------------------------------------------------
      console.log('5. Testing checksum mismatch & missing entry guards...');
      const badPluginDir = path.join(TEST_ROOT, 'plugin-bad-hash');
      const badDataDir = path.join(TEST_ROOT, 'data-bad-hash');
      createFakePluginDir(badPluginDir, '1.3.0');
      checksumBody = `${'0'.repeat(64)}  antigravity-quickdoc.tar.gz\n`;

      const badMgr = createUpdateManager({
        pluginDir: badPluginDir,
        dataDir: badDataDir,
        apiUrl: `${mock.baseUrl}/releases/latest`,
        allowLocalHttp: true,
        autoCheck: false,
      });
      await badMgr.checkForUpdates({ force: true });
      const mismatchRes = await badMgr.startInstall().promise;
      assert.equal(mismatchRes.ok, false);
      assert.equal(mismatchRes.code, 'CHECKSUM_MISMATCH');
      assert.equal(JSON.parse(fs.readFileSync(path.join(badPluginDir, 'plugin.json'), 'utf8')).version, '1.3.0');

      // Missing entry in SHA256SUMS.txt
      checksumBody = `${'f'.repeat(64)}  some-other-file.zip\n`;
      const missingRes = await badMgr.startInstall().promise;
      assert.equal(missingRes.ok, false);
      assert.equal(missingRes.code, 'CHECKSUM_MISSING_ENTRY');
      assert.equal(JSON.parse(fs.readFileSync(path.join(badPluginDir, 'plugin.json'), 'utf8')).version, '1.3.0');

      // GitHub asset digest fallback verification when SHA256SUMS.txt is absent
      includeChecksumAsset = false;
      assetDigest = `sha256:${'b'.repeat(64)}`;
      await badMgr.checkForUpdates({ force: true });
      const digestMismatch = await badMgr.startInstall().promise;
      assert.equal(digestMismatch.ok, false);
      assert.equal(digestMismatch.code, 'CHECKSUM_MISMATCH');

      // Fail closed when BOTH SHA256SUMS.txt and asset digest are absent
      includeChecksumAsset = false;
      assetDigest = '';
      await badMgr.checkForUpdates({ force: true });
      const noChecksumRes = await badMgr.startInstall().promise;
      assert.equal(noChecksumRes.ok, false);
      assert.equal(noChecksumRes.code, 'CHECKSUM_MISSING');

      // Cross-check: SHA256SUMS.txt matches, but asset.digest disagrees -> must fail!
      includeChecksumAsset = true;
      checksumBody = `${sha256Hex(tarballBytes)}  antigravity-quickdoc.tar.gz\n`;
      assetDigest = `sha256:${'c'.repeat(64)}`;
      await badMgr.checkForUpdates({ force: true });
      const crossMismatch = await badMgr.startInstall().promise;
      assert.equal(crossMismatch.ok, false);
      assert.equal(crossMismatch.code, 'CHECKSUM_MISMATCH');
      assetDigest = '';

      // ---------------------------------------------------------------------
      // 6. Mid-install write failure triggers automatic rollback
      // ---------------------------------------------------------------------
      console.log('6. Testing mid-install failure & full automatic rollback...');
      const rbPluginDir = path.join(TEST_ROOT, 'plugin-rollback');
      const rbDataDir = path.join(TEST_ROOT, 'data-rollback');
      createFakePluginDir(rbPluginDir, '1.3.0');
      let writeCount = 0;

      const rbMgr = createUpdateManager({
        pluginDir: rbPluginDir,
        dataDir: rbDataDir,
        apiUrl: `${mock.baseUrl}/releases/latest`,
        allowLocalHttp: true,
        autoCheck: false,
        onBeforeWriteFile: async (rel) => {
          writeCount++;
          // Let first 3 files overwrite (including plugin.json & new-feature.txt), then crash!
          if (writeCount === 4) {
            const err = new Error(`Simulated disk failure on ${rel}`);
            err.code = 'ENOSPC';
            throw err;
          }
        },
      });
      await rbMgr.checkForUpdates({ force: true });
      const rbRes = await rbMgr.startInstall().promise;
      assert.equal(rbRes.ok, false);
      assert.equal(rbRes.rolledBack, true, 'Mid-install failure must trigger rollback');
      assert.equal(rbRes.status.installState.phase, 'error');
      assert.equal(rbRes.status.installState.rolledBack, true);

      // Verify full restoration of pluginDir to v1.3.0
      assert.equal(JSON.parse(fs.readFileSync(path.join(rbPluginDir, 'plugin.json'), 'utf8')).version, '1.3.0');
      assert.equal(fs.readFileSync(path.join(rbPluginDir, 'sidecars', 'viewer', 'server.mjs'), 'utf8'), '// server 1.3.0\n');
      assert.equal(fs.readFileSync(path.join(rbPluginDir, 'rules', 'AGENTS.md'), 'utf8'), 'rules 1.3.0\n');
      assert.equal(fs.existsSync(path.join(rbPluginDir, 'old-obsolete.txt')), true, 'Old files must remain after rollback');
      assert.equal(fs.existsSync(path.join(rbPluginDir, 'new-feature.txt')), false, 'Newly added files must be removed on rollback');
      assert.equal(fs.readFileSync(path.join(rbPluginDir, 'AGENTS.md'), 'utf8'), 'workspace dev rules must stay\n');
      assert.equal(fs.readFileSync(path.join(rbPluginDir, 'rules', 'AGENTS.local.md'), 'utf8'), 'user local rule must stay\n');

      // 6b. Structural transitions (File->Dir & Dir->File) + rollback + local file protection
      console.log('6b. Testing File->Dir / Dir->File structural transitions & rollback...');
      const structOld = path.join(TEST_ROOT, 'struct-old');
      const structNew = path.join(TEST_ROOT, 'struct-new');
      const structBak = path.join(TEST_ROOT, 'struct-bak');
      createFakePluginDir(structOld, '1.3.0');
      fs.writeFileSync(path.join(structOld, 'morph-a'), 'was-a-file');
      fs.mkdirSync(path.join(structOld, 'morph-b'), { recursive: true });
      fs.writeFileSync(path.join(structOld, 'morph-b', 'inner.txt'), 'was-inside-dir');

      createFakePluginDir(structNew, '1.4.0');
      fs.rmSync(path.join(structNew, 'AGENTS.md'), { force: true });
      fs.rmSync(path.join(structNew, 'rules', 'AGENTS.local.md'), { force: true });
      fs.mkdirSync(path.join(structNew, 'morph-a'), { recursive: true });
      fs.writeFileSync(path.join(structNew, 'morph-a', 'child.txt'), 'now-a-dir');
      fs.writeFileSync(path.join(structNew, 'morph-b'), 'now-a-file');

      // First fail mid-write to verify full rollback of both transitions
      await assert.rejects(
        replacePluginDirectory(structNew, structOld, structBak, {
          onBeforeWriteFile: async (rel) => {
            if (rel === 'morph-b') throw Object.assign(new Error('boom'), { code: 'ENOSPC' });
          },
        }),
        (err) => err && err.rolledBack === true,
      );
      assert.equal(fs.readFileSync(path.join(structOld, 'morph-a'), 'utf8'), 'was-a-file');
      assert.equal(fs.readFileSync(path.join(structOld, 'morph-b', 'inner.txt'), 'utf8'), 'was-inside-dir');

      // Now verify happy-path transition succeeds
      fs.rmSync(structBak, { recursive: true, force: true });
      const structOk = await replacePluginDirectory(structNew, structOld, structBak);
      assert.equal(structOk.ok, true);
      assert.equal(fs.readFileSync(path.join(structOld, 'morph-a', 'child.txt'), 'utf8'), 'now-a-dir');
      assert.equal(fs.readFileSync(path.join(structOld, 'morph-b'), 'utf8'), 'now-a-file');

      // Protect preserved *.local.* file inside a directory when update tries Dir->File
      const conflictOld = path.join(TEST_ROOT, 'conflict-old');
      createFakePluginDir(conflictOld, '1.3.0');
      fs.mkdirSync(path.join(conflictOld, 'morph-b'), { recursive: true });
      fs.writeFileSync(path.join(conflictOld, 'morph-b', 'user.local.json'), '{}');
      await assert.rejects(
        replacePluginDirectory(structNew, conflictOld, path.join(TEST_ROOT, 'conflict-bak')),
        (err) => err && err.code === 'LOCAL_FILE_CONFLICT',
      );
      assert.equal(fs.existsSync(path.join(conflictOld, 'morph-b', 'user.local.json')), true);

      // ---------------------------------------------------------------------
      // 7. Full one-click install happy path + user data & local file preservation
      // ---------------------------------------------------------------------
      console.log('7. Testing one-click install happy path & user data preservation...');
      await mgr.checkForUpdates({ force: true });
      const installRes = await mgr.startInstall().promise;
      assert.equal(installRes.ok, true, `Expected install success, got: ${installRes.error}`);
      assert.equal(installRes.installedVersion, '1.4.0');
      assert.equal(installRes.requiresRestart, true);
      assert.ok(installRes.releaseNotes.includes('Added auto-updater'));
      assert.equal(installRes.status.pendingRestart, true);
      assert.equal(installRes.status.installState.phase, 'installed');

      // Verify new files, PAX long path, removed obsolete file, preserved local files & dataDir
      assert.equal(JSON.parse(fs.readFileSync(path.join(pluginDir, 'plugin.json'), 'utf8')).version, '1.4.0');
      assert.equal(fs.readFileSync(path.join(pluginDir, 'sidecars', 'viewer', 'server.mjs'), 'utf8'), '// server 1.4.0\n');
      assert.equal(fs.readFileSync(path.join(pluginDir, 'new-feature.txt'), 'utf8'), 'hello 1.4.0\n');
      assert.equal(fs.existsSync(path.join(pluginDir, 'old-obsolete.txt')), false, 'Obsolete file must be cleaned up');
      assert.equal(fs.readFileSync(path.join(pluginDir, 'AGENTS.md'), 'utf8'), 'workspace dev rules must stay\n');
      assert.equal(fs.readFileSync(path.join(pluginDir, 'rules', 'AGENTS.local.md'), 'utf8'), 'user local rule must stay\n');
      assert.equal(fs.readFileSync(path.join(dataDir, 'backups', 'snap.docx'), 'utf8'), 'backup-bytes');
      assert.ok(JSON.parse(fs.readFileSync(path.join(dataDir, 'recent.json'), 'utf8')).length === 1);
      const longExtracted = path.join(
        pluginDir, 'sidecars', 'viewer', 'node_modules',
        'nested-package-segment', 'nested-package-segment', 'nested-package-segment',
        'nested-package-segment', 'nested-package-segment',
        'deep-file-name-exceeding-ustar-100-bytes.js',
      );
      assert.equal(fs.existsSync(longExtracted), true, 'PAX long path inside node_modules must extract cleanly');
      // Staging directory should be empty after cleanup
      const remainingStaging = fs.existsSync(path.join(dataDir, 'update-staging'))
        ? fs.readdirSync(path.join(dataDir, 'update-staging'))
        : [];
      assert.equal(remainingStaging.length, 0, 'Staging attempt dir must be cleaned up');

      // ---------------------------------------------------------------------
      // 8. Live server.mjs HTTP API integration test (auth + update routes)
      // ---------------------------------------------------------------------
      console.log('8. Testing live server.mjs /api/update/* HTTP routes...');
      const srvDataDir = path.join(TEST_ROOT, 'server-api-data');
      const { child, baseUrl, token } = await startQuickDocServer({
        ANTIGRAVITY_EXECUTABLE_DATA_DIR: srvDataDir,
        QUICKDOC_UPDATE_API_URL: `${mock.baseUrl}/releases/latest`,
        QUICKDOC_UPDATE_ALLOW_LOCAL_HTTP: '1',
        QUICKDOC_UPDATE_CHECK: '0',
      });
      const auth = { 'x-sidecar-token': token };
      try {
        // Unauthenticated update status must be rejected
        const unauth = await fetch(`${baseUrl}/api/update/status`);
        assert.equal(unauth.status, 401);

        // /api/info includes version
        const info = await (await fetch(`${baseUrl}/api/info`, { headers: auth })).json();
        assert.equal(info.ok, true);
        assert.ok(isStableSemver(info.version), `Expected stable version from /api/info, got ${info.version}`);

        // Trigger manual check via POST /api/update/check
        const checked = await (await fetch(`${baseUrl}/api/update/check`, {
          method: 'POST',
          headers: { ...auth, 'Content-Type': 'application/json' },
          body: '{}',
        })).json();
        assert.equal(checked.ok, true);
        assert.equal(checked.latestVersion, '1.4.0');
        assert.equal(checked.hasUpdate, true);
        assert.equal(checked.shouldNotify, true);

        // Remind later (invalid version must return 400)
        const badRemind = await fetch(`${baseUrl}/api/update/remind-later`, {
          method: 'POST',
          headers: { ...auth, 'Content-Type': 'application/json' },
          body: JSON.stringify({ version: 'not-semver', hours: 12 }),
        });
        assert.equal(badRemind.status, 400);

        const reminded = await (await fetch(`${baseUrl}/api/update/remind-later`, {
          method: 'POST',
          headers: { ...auth, 'Content-Type': 'application/json' },
          body: JSON.stringify({ version: '1.4.0', hours: 12 }),
        })).json();
        assert.equal(reminded.ok, true);
        assert.equal(reminded.shouldNotify, false);

        // Dismiss
        const dismissed = await (await fetch(`${baseUrl}/api/update/dismiss`, {
          method: 'POST',
          headers: { ...auth, 'Content-Type': 'application/json' },
          body: JSON.stringify({ version: '1.4.0' }),
        })).json();
        assert.equal(dismissed.ok, true);
        assert.equal(dismissed.dismissedVersion, '1.4.0');
        assert.equal(dismissed.shouldNotify, false);

        // Restart without pending update must return 409
        const restartEarly = await fetch(`${baseUrl}/api/update/restart`, {
          method: 'POST',
          headers: { ...auth, 'Content-Type': 'application/json' },
          body: '{}',
        });
        assert.equal(restartEarly.status, 409);
      } finally {
        child.kill();
        await new Promise((r) => setTimeout(r, 250));
      }
    } finally {
      await mock.close();
    }

    console.log('\nALL UPDATER TESTS PASSED!');
  } finally {
    fs.rmSync(TEST_ROOT, { recursive: true, force: true });
  }
}

run().catch((err) => {
  console.error('UPDATER TEST FAILED:', err);
  process.exit(1);
});
