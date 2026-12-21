import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import vm from 'node:vm';
import { spawn } from 'node:child_process';
import { fileURLToPath, pathToFileURL } from 'node:url';
import JSZip from 'jszip';
import * as XLSX from 'xlsx';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const VIEWER_ROOT = path.resolve(__dirname, '..');
const TEST_DIR = path.join(os.homedir(), '.gemini', 'antigravity', 'scratch', '_quickdoc_smoke_test');
const TEST_DATA_DIR = path.join(TEST_DIR, '_data');
const TOKEN = 'quickdoc-test-token-12345';

async function startServer() {
  return new Promise((resolve, reject) => {
    const child = spawn(process.execPath, ['server.mjs'], {
      cwd: VIEWER_ROOT,
      env: {
        ...process.env,
        ANTIGRAVITY_SIDECAR_WEB_PORT: '0',
        ANTIGRAVITY_SIDECAR_UI_TOKEN: TOKEN,
        ANTIGRAVITY_EXECUTABLE_DATA_DIR: TEST_DATA_DIR,
        ANTIGRAVITY_LS_ADDRESS: '',
        ANTIGRAVITY_CSRF_TOKEN: '',
        ANTIGRAVITY_AGENTAPI_EXE: '',
        QUICKDOC_UPDATE_CHECK: '0',
      },
      stdio: ['ignore', 'pipe', 'pipe'],
    });
    let stderr = '';
    const timer = setTimeout(() => {
      child.kill();
      reject(new Error('Server startup timeout. stderr: ' + stderr));
    }, 15000);
    child.stdout.on('data', (chunk) => {
      const s = chunk.toString('utf8');
      const m = s.match(/READY\s+(http:\/\/127\.0\.0\.1:\d+)/);
      if (m) {
        clearTimeout(timer);
        resolve({ child, baseUrl: m[1] });
      }
    });
    child.stderr.on('data', (chunk) => { stderr += chunk.toString('utf8'); });
    child.on('exit', (code) => {
      clearTimeout(timer);
      reject(new Error(`Server exited early (${code}). stderr: ${stderr}`));
    });
  });
}

async function createMinimalDocx(dest) {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`);
  zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`);
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>一、引言</w:t></w:r></w:p>
    <w:p><w:r><w:t>这是一段用于自动化测试的正文段落内容。</w:t></w:r></w:p>
    <w:p><w:r><w:t>二、方法说明</w:t></w:r></w:p>
    <w:tbl><w:tr><w:tc><w:p><w:r><w:t>单元格A1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>单元格B1</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
    <w:p><w:r><w:t>参考文献</w:t></w:r></w:p>
  </w:body>
</w:document>`);
  const buf = await zip.generateAsync({ type: 'nodebuffer' });
  fs.writeFileSync(dest, buf);
}

async function createMinimalPptx(dest) {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/notesSlides/notesSlide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>
</Types>`);
  zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`);
  zip.file('ppt/presentation.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>
</p:presentation>`);
  zip.file('ppt/_rels/presentation.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
</Relationships>`);
  zip.file('ppt/slides/slide1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree>
    <p:sp><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>QuickDoc 演示标题</a:t></a:r></a:p><a:p><a:r><a:rPr><a:hlinkClick r:id="rId2" tooltip="查看官网"/></a:rPr><a:t>访问示例文档</a:t></a:r></a:p></p:txBody></p:sp>
  </p:spTree></p:cSld>
</p:sld>`);
  zip.file('ppt/slides/_rels/slide1.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/docs" TargetMode="External"/>
</Relationships>`);
  zip.file('ppt/notesSlides/notesSlide1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree>
    <p:sp><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>初始演讲备注</a:t></a:r></a:p></p:txBody></p:sp>
  </p:spTree></p:cSld>
</p:notes>`);
  const buf = await zip.generateAsync({ type: 'nodebuffer' });
  fs.writeFileSync(dest, buf);
}

async function run() {
  fs.rmSync(TEST_DIR, { recursive: true, force: true });
  fs.mkdirSync(TEST_DIR, { recursive: true });
  const { child, baseUrl } = await startServer();
  const authHeaders = { 'x-sidecar-token': TOKEN };

  try {
    console.log('1. Checking static & vendor routes...');
    for (const r of [
      '/', '/app.js', '/style.css', '/preload.js',
      '/vendor/jszip.min.js', '/vendor/docx-preview.min.js',
      '/vendor/pdf.min.js', '/vendor/pdf.worker.min.js',
      '/vendor/marked.min.js', '/vendor/katex.min.js', '/vendor/katex.min.css',
      '/vendor/auto-render.min.js', '/vendor/hljs-light.css', '/vendor/hljs-dark.css',
    ]) {
      const res = await fetch(baseUrl + r);
      assert.equal(res.status, 200, `Expected 200 for ${r}, got ${res.status}`);
    }

    console.log('2. Checking token auth & /api/info...');
    const unauth = await fetch(baseUrl + '/api/info');
    assert.equal(unauth.status, 401, 'Unauthorized request should return 401');
    const infoRes = await fetch(baseUrl + '/api/info', { headers: authHeaders });
    assert.equal(infoRes.status, 200);
    const info = await infoRes.json();
    assert.equal(info.ok, true);
    console.log('   COM capabilities:', { hasWordCom: info.hasWordCom, hasPptCom: info.hasPptCom });

    console.log('3. Checking path security (system path, config secrets & exe blocked; plugins allowed)...');
    const sysRes = await fetch(baseUrl + '/api/file/meta?path=' + encodeURIComponent('C:\\Windows\\win.ini'), { headers: authHeaders });
    assert.ok(sysRes.status >= 400, 'System path must be rejected');
    const cfgSecretRes = await fetch(
      baseUrl + '/api/file/meta?path=' + encodeURIComponent(path.join(os.homedir(), '.gemini', 'config', 'mcp_config.json')),
      { headers: authHeaders },
    );
    assert.ok(cfgSecretRes.status >= 400, '~/.gemini/config/mcp_config.json must be rejected');
    const cfgSecretBody = await cfgSecretRes.json();
    assert.equal(cfgSecretBody.code, 'BLOCKED_PATH', '~/.gemini/config/mcp_config.json must return BLOCKED_PATH');
    const pluginDocPath = path.resolve(VIEWER_ROOT, '..', '..', 'README.md');
    const pluginDocRes = await fetch(baseUrl + '/api/file/meta?path=' + encodeURIComponent(pluginDocPath), { headers: authHeaders });
    assert.equal(pluginDocRes.status, 200, 'Plugin README.md under ~/.gemini/config/plugins must be allowed');
    const exeRes = await fetch(baseUrl + '/api/file/meta?path=' + encodeURIComponent(path.join(TEST_DIR, 'bad.exe')), { headers: authHeaders });
    assert.ok(exeRes.status >= 400, '.exe must be rejected');

    console.log('3b. Checking /api/file/open-external validation & HEAD/SSE...');
    const headRes = await fetch(baseUrl + '/', { method: 'HEAD' });
    assert.equal(headRes.status, 200, 'HEAD / should return 200');
    const metaStubRes = await fetch(baseUrl + '/_sidecar/get-conversation-metadata', {
      method: 'POST',
      headers: { ...authHeaders, 'Content-Type': 'application/json' },
      body: JSON.stringify({ conversationId: 'test' }),
    });
    assert.equal(metaStubRes.status, 200, '/_sidecar/get-conversation-metadata should return 200');
    const sendUnauth = await fetch(baseUrl + '/_sidecar/send-message', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ conversationId: 'test', message: 'hi' }),
    });
    assert.equal(sendUnauth.status, 401, '/_sidecar/send-message without token must return 401');
    const sendBadConv = await fetch(baseUrl + '/_sidecar/send-message', {
      method: 'POST',
      headers: { ...authHeaders, 'Content-Type': 'application/json' },
      body: JSON.stringify({ conversationId: '--flag', message: 'hi' }),
    });
    assert.ok(sendBadConv.status === 400 || sendBadConv.status === 503, 'Invalid convId or unavailable agentapi should reject');
    const openMissing = await fetch(baseUrl + '/api/file/open-external', {
      method: 'POST',
      headers: { ...authHeaders, 'Content-Type': 'application/json' },
      body: JSON.stringify({ path: path.join(TEST_DIR, 'missing.md') }),
    });
    assert.equal(openMissing.status, 404, 'Missing file should return 404');
    const openBlocked = await fetch(baseUrl + '/api/file/open-external', {
      method: 'POST',
      headers: { ...authHeaders, 'Content-Type': 'application/json' },
      body: JSON.stringify({ path: path.join(TEST_DIR, 'bad.exe') }),
    });
    assert.equal(openBlocked.status, 400, 'Blocked exe should return 400');
    const openBlockedHta = await fetch(baseUrl + '/api/file/open-external', {
      method: 'POST',
      headers: { ...authHeaders, 'Content-Type': 'application/json' },
      body: JSON.stringify({ path: path.join(TEST_DIR, 'bad.hta') }),
    });
    assert.equal(openBlockedHta.status, 400, 'Blocked hta should return 400');
    const openMissingZip = await fetch(baseUrl + '/api/file/open-external', {
      method: 'POST',
      headers: { ...authHeaders, 'Content-Type': 'application/json' },
      body: JSON.stringify({ path: path.join(TEST_DIR, 'missing.zip') }),
    });
    assert.equal(openMissingZip.status, 404, 'Non-blocked non-QuickDoc extension (.zip) must pass path policy and return 404 when missing');

    console.log('4. Testing Markdown open/stat/parse/save, ETag, SSE cap & concurrency...');
    const mdPath = path.join(TEST_DIR, 'sample.md');
    fs.writeFileSync(mdPath, '# 标题一\n\n第一段内容。\n', 'utf8');
    // Test combined single round-trip /api/file/open
    const mdOpen = await (await fetch(baseUrl + '/api/file/open?path=' + encodeURIComponent(pathToFileURL(mdPath).href), { headers: authHeaders })).json();
    assert.equal(mdOpen.ok, true, '/api/file/open with file:// URI should succeed');
    assert.equal(mdOpen.meta.kind, 'markdown');
    assert.equal(mdOpen.parse.outline.length, 1);
    assert.ok(Array.isArray(mdOpen.recentFiles), '/api/file/open should return recentFiles');
    // Test lightweight /api/file/stat
    const mdStat = await (await fetch(baseUrl + '/api/file/stat?path=' + encodeURIComponent(mdPath), { headers: authHeaders })).json();
    assert.equal(mdStat.ok, true);
    assert.equal(mdStat.mtimeMs, mdOpen.meta.mtimeMs);
    assert.equal(mdStat.selfSaved, false);
    // Test ETag 304 caching on vendor asset
    const vendor1 = await fetch(baseUrl + '/vendor/marked.min.js');
    assert.equal(vendor1.status, 200);
    const etag = vendor1.headers.get('etag');
    assert.ok(etag, 'Vendor asset should include ETag');
    const vendor304 = await fetch(baseUrl + '/vendor/marked.min.js', { headers: { 'If-None-Match': etag } });
    assert.equal(vendor304.status, 304, 'Matching ETag should return 304');
    // Test legacy routes still work
    const mdMeta = await (await fetch(baseUrl + '/api/file/meta?path=' + encodeURIComponent(pathToFileURL(mdPath).href), { headers: authHeaders })).json();
    assert.equal(mdMeta.ok, true, 'file:// URI should be accepted');
    assert.equal(mdMeta.kind, 'markdown');
    const mdParse = await (await fetch(baseUrl + '/api/file/parse?path=' + encodeURIComponent(mdPath), { headers: authHeaders })).json();
    assert.equal(mdParse.ok, true);
    assert.equal(mdParse.outline.length, 1);
    // Test SSE cap eviction + concurrent open stress (must never stall)
    const sseCtrls = [new AbortController(), new AbortController(), new AbortController()];
    const sse1 = await fetch(baseUrl + '/api/file/watch?path=' + encodeURIComponent(mdPath), { headers: authHeaders, signal: sseCtrls[0].signal });
    const sse2 = await fetch(baseUrl + '/api/file/watch?path=' + encodeURIComponent(mdPath), { headers: authHeaders, signal: sseCtrls[1].signal });
    const sse3 = await fetch(baseUrl + '/api/file/watch?path=' + encodeURIComponent(mdPath), { headers: authHeaders, signal: sseCtrls[2].signal });
    assert.equal(sse1.status, 200);
    assert.equal(sse2.status, 200);
    assert.equal(sse3.status, 200);
    // sse1 should be cleanly evicted by server (MAX_SSE_CLIENTS = 2) so reading to EOF resolves promptly
    const sse1Text = await sse1.text();
    assert.ok(sse1Text.includes(': connected'), 'Oldest SSE stream should flush connected and close on eviction');
    // 12 concurrent file opens while SSE active must all finish promptly
    const burst = await Promise.all(Array.from({ length: 12 }, (_, i) =>
      fetch(baseUrl + (i % 2 === 0 ? '/' : '/api/file/open?path=' + encodeURIComponent(mdPath)), { headers: authHeaders })
    ));
    for (const r of burst) assert.equal(r.status, 200, 'Concurrent open request must return 200');
    sseCtrls.forEach((c) => c.abort());
    const mdSave = await (await fetch(baseUrl + '/api/file/save', {
      method: 'POST',
      headers: { ...authHeaders, 'Content-Type': 'application/json' },
      body: JSON.stringify({ path: mdPath, baseMtimeMs: mdParse.mtimeMs, kind: 'markdown', payload: { content: '# 标题一\n\n已修改内容。\n' } }),
    })).json();
    assert.equal(mdSave.ok, true);
    assert.ok(fs.readFileSync(mdPath, 'utf8').includes('已修改内容'));

    // Conflict check
    const conflictRes = await fetch(baseUrl + '/api/file/save', {
      method: 'POST',
      headers: { ...authHeaders, 'Content-Type': 'application/json' },
      body: JSON.stringify({ path: mdPath, baseMtimeMs: mdParse.mtimeMs - 5000, kind: 'markdown', payload: { content: 'stale' } }),
    });
    assert.equal(conflictRes.status, 409, 'Stale mtime should return 409');

    console.log('4b. Testing /api/open-url & /api/file/resolve-link security...');
    const urlUnauth = await fetch(baseUrl + '/api/open-url', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ url: 'https://example.com' }),
    });
    assert.equal(urlUnauth.status, 401, '/api/open-url without token must return 401');
    for (const badUrl of ['', 'javascript:alert(1)', 'file:///C:/Windows/win.ini', 'ftp://example.com/a']) {
      const rBad = await fetch(baseUrl + '/api/open-url', {
        method: 'POST',
        headers: { ...authHeaders, 'Content-Type': 'application/json' },
        body: JSON.stringify({ url: badUrl }),
      });
      assert.equal(rBad.status, 400, `Unsafe URL "${badUrl}" must return 400`);
    }
    const mdTarget = path.join(TEST_DIR, 'target.md');
    fs.writeFileSync(mdTarget, '# 章节一\n', 'utf8');
    const resolvedOk = await (await fetch(baseUrl + '/api/file/resolve-link', {
      method: 'POST',
      headers: { ...authHeaders, 'Content-Type': 'application/json' },
      body: JSON.stringify({ basePath: mdPath, href: './target.md#%E7%AB%A0%E8%8A%82%E4%B8%80' }),
    })).json();
    assert.equal(resolvedOk.ok, true);
    assert.equal(resolvedOk.exists, true);
    assert.equal(resolvedOk.inQuickDoc, true);
    assert.equal(resolvedOk.anchor, '章节一');
    const resolvedBlocked = await fetch(baseUrl + '/api/file/resolve-link', {
      method: 'POST',
      headers: { ...authHeaders, 'Content-Type': 'application/json' },
      body: JSON.stringify({ basePath: mdPath, href: 'C:\\Windows\\win.ini' }),
    });
    assert.equal(resolvedBlocked.status, 400, 'Blocked path via resolve-link must return 400');

    console.log('5. Testing XLSX lossless edit (Issue #1: formulas, types, styles, calcPr, non-A1 origin, hyperlinks)...');
    const xlsxPath = path.join(TEST_DIR, 'data.xlsx');
    const wb = XLSX.utils.book_new();
    const ws1 = {
      A1: { t: 'n', v: 10 },
      A2: { t: 'n', v: 20 },
      A3: { t: 'n', v: 30, f: 'A1+A2' },
      B1: { t: 'n', v: 0.25, z: '0.0%' },
      B2: { t: 'b', v: true },
      C2: { t: 's', v: '查看明细', l: { Target: '#明细!A1', Tooltip: '跳至明细表' } },
      '!ref': 'A1:C3',
    };
    const ws2 = {
      B2: { t: 'n', v: 100 },
      C3: { t: 'n', v: 200, f: 'B2*2' },
      '!ref': 'B2:C3',
    };
    XLSX.utils.book_append_sheet(wb, ws1, '概览');
    XLSX.utils.book_append_sheet(wb, ws2, '明细');
    // Inject custom cell style s="1", a self-closing empty styled cell C1 right before string-formula D1,
    // custom styles.xml fill, and calcChain.xml to verify lossless preservation & F1/F2 edge cases
    const rawXlsxZip = await JSZip.loadAsync(XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }));
    let s1Xml = await rawXlsxZip.file('xl/worksheets/sheet1.xml').async('string');
    s1Xml = s1Xml
      .replace('<c r="B1"', '<c r="B1" s="1"')
      .replace('</row><row r="2">', '<c r="C1" s="1"/><c r="D1" t="str"><f>IF(A1&gt;15,"高","低")</f><v>低</v></c></row><row r="2">')
      .replace('ref="A1:C3"', 'ref="A1:D3"');
    rawXlsxZip.file('xl/worksheets/sheet1.xml', s1Xml);
    rawXlsxZip.file('xl/styles.xml', '<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill></fills></styleSheet>');
    rawXlsxZip.file('xl/calcChain.xml', '<?xml version="1.0" encoding="UTF-8"?><calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="A3" i="1"/></calcChain>');
    fs.writeFileSync(xlsxPath, await rawXlsxZip.generateAsync({ type: 'nodebuffer' }));

    const shParse = await (await fetch(baseUrl + '/api/file/parse?path=' + encodeURIComponent(xlsxPath), { headers: authHeaders })).json();
    assert.equal(shParse.ok, true);
    assert.equal(shParse.sheets.length, 2);
    assert.equal(shParse.sheets[0].rows[0][0], '10');
    assert.equal(shParse.sheets[0].rows[2][0], '30');
    assert.equal(shParse.sheets[0].formulas['2_0'], '=A1+A2', 'XLSX formula must be extracted');
    assert.equal(shParse.sheets[0].links['1_2'].target, '#明细!A1', 'XLSX cell hyperlink must be extracted');
    assert.equal(shParse.sheets[0].links['1_2'].source, 'native');
    // Non-A1 origin sheet (B2:C3) must keep exact 0-based coordinates (B2 = [1][1], C3 = [2][2])
    assert.equal(shParse.sheets[1].rows[1][1], '100', 'Non-A1 sheet B2 must stay at rows[1][1]');
    assert.equal(shParse.sheets[1].rows[2][2], '200', 'Non-A1 sheet C3 must stay at rows[2][2]');
    assert.equal(shParse.sheets[1].formulas['2_2'], '=B2*2', 'Non-A1 sheet formula must stay at 2_2');

    // Incremental save: edit A1 -> 11, add new formula A4 -> =A1*2, add 18-digit ID A5, edit 明细!B2 -> 150
    const shSave = await (await fetch(baseUrl + '/api/file/save', {
      method: 'POST',
      headers: { ...authHeaders, 'Content-Type': 'application/json' },
      body: JSON.stringify({
        path: xlsxPath,
        baseMtimeMs: shParse.mtimeMs,
        kind: 'sheet',
        payload: {
          edits: [
            { sheet: '概览', r: 0, c: 0, value: '11' },
            { sheet: '概览', r: 3, c: 0, value: '=A1*2' },
            { sheet: '概览', r: 4, c: 0, value: '110101199001011234' },
            { sheet: '概览', r: 5, c: 0, value: '=IFS(A1>10,"高",TRUE,"低")' },
            { sheet: '明细', r: 1, c: 1, value: '150' },
          ],
        },
      }),
    })).json();
    assert.equal(shSave.ok, true, 'XLSX incremental save failed: ' + JSON.stringify(shSave));
    assert.equal(shSave.diff.length, 5);

    // Inspect saved XLSX binary directly with SheetJS + JSZip
    const savedXlsxBuf = fs.readFileSync(xlsxPath);
    const savedWb = XLSX.read(savedXlsxBuf, { type: 'buffer', cellFormula: true, cellNF: true, sheetStubs: true });
    const savedWs1 = savedWb.Sheets['概览'];
    const savedWs2 = savedWb.Sheets['明细'];
    assert.equal(savedWs1.A1.t, 'n', 'Edited numeric A1 must stay numeric');
    assert.equal(savedWs1.A1.v, 11);
    assert.equal(savedWs1.A2.t, 'n', 'Untouched numeric A2 must stay numeric');
    assert.equal(savedWs1.A2.v, 20);
    assert.equal(savedWs1.A3.f, 'A1+A2', 'Untouched formula A3 must survive save');
    assert.equal(savedWs1.A3.t, 'z', 'Stale cached formula value must be cleared (Option A)');
    assert.equal(savedWs1.A4.f, 'A1*2', 'Newly entered formula A4 must be saved as formula');
    assert.equal(savedWs1.A5.t, 's', '18-digit ID must stay string without precision loss');
    assert.equal(savedWs1.A5.v, '110101199001011234');
    assert.equal(savedWs1.B1.t, 'n', 'Untouched percentage B1 must stay numeric');
    assert.equal(savedWs1.B1.v, 0.25);
    assert.equal(savedWs1.B2.t, 'b', 'Untouched boolean B2 must stay boolean');
    assert.equal(savedWs1.B2.v, true);
    assert.equal(savedWs2.B2.v, 150, 'Non-A1 sheet edit must stay at B2');
    assert.equal(savedWs2.C3.f, 'B2*2', 'Non-A1 sheet formula C3 must survive');

    const savedZip = await JSZip.loadAsync(savedXlsxBuf);
    const savedS1Xml = await savedZip.file('xl/worksheets/sheet1.xml').async('string');
    const savedStylesXml = await savedZip.file('xl/styles.xml').async('string');
    const savedWbXml = await savedZip.file('xl/workbook.xml').async('string');
    assert.ok(savedS1Xml.includes('<c r="A3"><f>A1+A2</f></c>'), 'A3 XML must keep <f>A1+A2</f> with stale <v> stripped');
    assert.ok(savedS1Xml.includes('<c r="A4"><f>A1*2</f></c>'), 'A4 XML must store new formula');
    assert.ok(savedS1Xml.includes('<c r="A6"><f>_xlfn.IFS(A1&gt;10,"高",TRUE,"低")</f></c>'), 'Modern Excel IFS formula must auto-prefix _xlfn.');
    assert.ok(savedS1Xml.includes('<c r="C1" s="1"/><c r="D1"><f>IF(A1&gt;15,"高","低")</f></c>'), 'Self-closing C1 must not prevent stripping t="str" on D1');
    assert.ok(savedS1Xml.includes('s="1"'), 'Cell style index s="1" must survive lossless patch');
    assert.ok(savedStylesXml.includes('FFFFFF00'), 'xl/styles.xml custom fill must survive byte-identically');
    assert.ok(/fullCalcOnLoad="1"/.test(savedWbXml), 'xl/workbook.xml must set fullCalcOnLoad="1"');
    assert.equal(savedZip.file('xl/calcChain.xml'), null, 'Stale xl/calcChain.xml must be removed');

    const shRe = await (await fetch(baseUrl + '/api/file/parse?path=' + encodeURIComponent(xlsxPath), { headers: authHeaders })).json();
    assert.equal(shRe.sheets[0].rows[0][0], '11');
    assert.equal(shRe.sheets[0].rows[2][0], '=A1+A2', 'Uncached formula cell must display =A1+A2 in QuickDoc');
    assert.equal(shRe.sheets[0].formulas['2_0'], '=A1+A2');
    assert.equal(shRe.sheets[0].links['1_2'].target, '#明细!A1', 'XLSX cell hyperlink must survive save');

    console.log('5b. Testing Markdown lossless block splitting (Issue #2) & CRLF preservation...');
    const appJsSource = fs.readFileSync(path.join(VIEWER_ROOT, 'public', 'app.js'), 'utf8');
    const fnStart = appJsSource.indexOf('function splitMdBlocks(src)');
    const fnEnd = appJsSource.indexOf('function syncMdBlocksFromContent()');
    assert.ok(fnStart > 0 && fnEnd > fnStart, 'splitMdBlocks/joinMdBlocks must exist in app.js');
    const mdSandbox = {};
    vm.runInNewContext(appJsSource.slice(fnStart, fnEnd), mdSandbox);
    const mdSamples = [
      '# 标题\n\n第一段。\n\n第二段。\n\n',
      '\n\n# 前导空行\n\n\n第一段。\n\n\n\n第二段。',
      '# 代码块\n\n```js\nconst a = 1;\n\nconst b = 2;\n```\n\n结尾。\n',
      '# Windows CRLF\r\n\r\n第一段。\r\n\r\n第二段。\r\n\r\n',
      '# 无结尾换行\n\n正文',
    ];
    for (const sample of mdSamples) {
      const sp = mdSandbox.splitMdBlocks(sample);
      const rebuilt = mdSandbox.joinMdBlocks(sp.prefix, sp.blocks);
      assert.equal(rebuilt, sample, `Markdown round-trip mismatch for: ${JSON.stringify(sample)}`);
    }
    // Editing a middle block's text without trailing newline must keep blank lines intact
    const issue2Sample = '# 标题\n\n第一段。\n\n第二段。\n\n';
    const sp2 = mdSandbox.splitMdBlocks(issue2Sample);
    assert.equal(sp2.blocks[1].text, '第一段。');
    sp2.blocks[1].text = '第一段（已修改）。';
    assert.equal(
      mdSandbox.joinMdBlocks(sp2.prefix, sp2.blocks),
      '# 标题\n\n第一段（已修改）。\n\n第二段。\n\n',
      'Editing a Markdown block must preserve paragraph blank lines',
    );

    console.log('6. Testing PPTX parse, hyperlinks & lossless XML edit...');
    const pptxPath = path.join(TEST_DIR, 'deck.pptx');
    await createMinimalPptx(pptxPath);
    const pptParse = await (await fetch(baseUrl + '/api/file/parse?path=' + encodeURIComponent(pptxPath), { headers: authHeaders })).json();
    assert.equal(pptParse.ok, true);
    assert.equal(pptParse.slides.length, 1);
    const firstItem = pptParse.slides[0].items[0];
    assert.ok(firstItem && firstItem.text.includes('QuickDoc'));
    const linkItem = pptParse.slides[0].items[1];
    assert.ok(linkItem && Array.isArray(linkItem.links) && linkItem.links[0].href === 'https://example.com/docs', 'PPTX native hyperlink must be extracted');
    assert.equal(linkItem.links[0].source, 'native');
    const pptSave = await (await fetch(baseUrl + '/api/file/save', {
      method: 'POST',
      headers: { ...authHeaders, 'Content-Type': 'application/json' },
      body: JSON.stringify({
        path: pptxPath,
        baseMtimeMs: pptParse.mtimeMs,
        kind: 'pptx',
        payload: {
          edits: [{ id: firstItem.id, text: 'QuickDoc 已更新标题' }],
          noteEdits: [{ slideIndex: pptParse.slides[0].index, text: '更新后的备注' }],
        },
      }),
    })).json();
    assert.equal(pptSave.ok, true);
    const pptRe = await (await fetch(baseUrl + '/api/file/parse?path=' + encodeURIComponent(pptxPath), { headers: authHeaders })).json();
    assert.equal(pptRe.slides[0].items[0].text, 'QuickDoc 已更新标题');
    assert.equal(pptRe.slides[0].items[1].links[0].href, 'https://example.com/docs', 'PPTX hyperlink must survive lossless edit');
    assert.ok(pptRe.slides[0].notes.includes('更新后的备注'));
    // A3: PPTX multiline edit must emit sibling <a:br/> outside <a:r> (valid DrawingML)
    const pptMultiSave = await (await fetch(baseUrl + '/api/file/save', {
      method: 'POST',
      headers: { ...authHeaders, 'Content-Type': 'application/json' },
      body: JSON.stringify({
        path: pptxPath,
        baseMtimeMs: pptRe.mtimeMs,
        kind: 'pptx',
        payload: { edits: [{ id: firstItem.id, text: '第一行\n第二行' }] },
      }),
    })).json();
    assert.equal(pptMultiSave.ok, true);
    const pptMultiZip = await JSZip.loadAsync(fs.readFileSync(pptxPath));
    const pptSlide1Xml = await pptMultiZip.file('ppt/slides/slide1.xml').async('string');
    const pptRuns = pptSlide1Xml.match(/<a:r\b[^>]*>[\s\S]*?<\/a:r>/g) || [];
    assert.ok(pptRuns.length >= 2 && pptRuns.every((r) => !/<a:br\b/.test(r)), 'PPTX <a:br/> must NEVER be nested inside <a:r>');
    assert.ok(pptSlide1Xml.includes('</a:r><a:br/><a:r>'), 'PPTX multiline must emit sibling <a:br/> between <a:r> runs');
    const pptMultiRe = await (await fetch(baseUrl + '/api/file/parse?path=' + encodeURIComponent(pptxPath), { headers: authHeaders })).json();
    assert.equal(pptMultiRe.slides[0].items[0].text, '第一行\n第二行', 'PPTX multiline text must round-trip cleanly');

    console.log('7. Testing .docx (parse + Chinese outline + lossless edit + backup + Word COM PDF)...');
    const docxPath = path.join(TEST_DIR, 'sample.docx');
    await createMinimalDocx(docxPath);
    const docxParse = await (await fetch(baseUrl + '/api/file/parse?path=' + encodeURIComponent(docxPath), { headers: authHeaders })).json();
    assert.equal(docxParse.ok, true);
    assert.ok(docxParse.blocks.length >= 5, `Expected >=5 blocks, got ${docxParse.blocks.length}`);
    assert.ok(docxParse.outline.length >= 3, `Expected >=3 outline items, got ${docxParse.outline.length}`);
    console.log(`   Sample docx blocks=${docxParse.blocks.length}, outline=${docxParse.outline.length}`);
    const targetBlock = docxParse.blocks.find((b) => b.text && b.text.includes('自动化测试'));
    assert.ok(targetBlock, 'Should find sample body paragraph');
    const newText = targetBlock.text + '（已更新）';
    const docxSave = await (await fetch(baseUrl + '/api/file/save', {
      method: 'POST',
      headers: { ...authHeaders, 'Content-Type': 'application/json' },
      body: JSON.stringify({
        path: docxPath,
        baseMtimeMs: docxParse.mtimeMs,
        kind: 'docx',
        payload: { edits: [{ id: targetBlock.id, text: newText }] },
      }),
    })).json();
    assert.equal(docxSave.ok, true, 'docx save failed: ' + JSON.stringify(docxSave));
    assert.ok(Array.isArray(docxSave.diff) && docxSave.diff.length === 1, 'Expected 1 diff entry');
    const docxRe = await (await fetch(baseUrl + '/api/file/parse?path=' + encodeURIComponent(docxPath), { headers: authHeaders })).json();
    assert.equal(docxRe.blocks.length, docxParse.blocks.length, 'Block count must stay identical');
    const updatedBlock = docxRe.blocks.find((b) => b.id === targetBlock.id);
    assert.equal(updatedBlock.text, newText, 'Updated paragraph text mismatch');
    assert.ok(fs.existsSync(path.join(TEST_DATA_DIR, 'backups')), 'Backup directory must exist');

    // A2: DOCX multiline edit must not duplicate <w:br/>, and no-op edit must preserve multi-run formatting
    const docxA2Path = path.join(TEST_DIR, 'a2.docx');
    const a2Zip = new JSZip();
    a2Zip.file('word/document.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Line1</w:t><w:br/><w:t>Line2</w:t></w:r></w:p><w:p><w:r><w:t>Hello </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>World</w:t></w:r></w:p></w:body></w:document>');
    fs.writeFileSync(docxA2Path, await a2Zip.generateAsync({ type: 'nodebuffer' }));
    const a2Parse = await (await fetch(baseUrl + '/api/file/parse?path=' + encodeURIComponent(docxA2Path), { headers: authHeaders })).json();
    assert.equal(a2Parse.blocks[0].text, 'Line1\nLine2');
    const a2Save = await (await fetch(baseUrl + '/api/file/save', {
      method: 'POST',
      headers: { ...authHeaders, 'Content-Type': 'application/json' },
      body: JSON.stringify({
        path: docxA2Path,
        baseMtimeMs: a2Parse.mtimeMs,
        kind: 'docx',
        payload: {
          edits: [
            { id: 'p0', text: 'Line1-edit\nLine2-edit' },
            { id: 'p1', text: 'Hello World' }, // no-op edit on bold multi-run paragraph
          ],
        },
      }),
    })).json();
    assert.equal(a2Save.ok, true);
    assert.equal(a2Save.diff.length, 1, 'No-op DOCX edit must not appear in diff');
    const a2Re = await (await fetch(baseUrl + '/api/file/parse?path=' + encodeURIComponent(docxA2Path), { headers: authHeaders })).json();
    assert.equal(a2Re.blocks[0].text, 'Line1-edit\nLine2-edit', 'DOCX multiline edit must not duplicate trailing newline');
    const a2AfterXml = await (await JSZip.loadAsync(fs.readFileSync(docxA2Path))).file('word/document.xml').async('string');
    assert.ok(a2AfterXml.includes('<w:rPr><w:b/></w:rPr><w:t>World</w:t>'), 'No-op DOCX edit must keep multi-run bold formatting untouched');

    if (info.hasWordCom) {
      console.log('   Testing Microsoft Word COM exact PDF export...');
      const pdfRes = await fetch(baseUrl + '/api/office/pdf?path=' + encodeURIComponent(docxPath), { headers: authHeaders });
      assert.equal(pdfRes.status, 200, 'Word COM PDF export returned ' + pdfRes.status);
      const pdfBuf = Buffer.from(await pdfRes.arrayBuffer());
      assert.equal(pdfBuf.subarray(0, 5).toString('ascii'), '%PDF-', 'Response must be a valid PDF');
      console.log(`   Word COM PDF generated cleanly (${pdfBuf.length} bytes)`);
    }

    console.log('8. Testing PDF TOC jump drift prevention, outline drawer & smart TOC guards...');
    const appJsPath = path.join(VIEWER_ROOT, 'public', 'app.js');
    const appSrc = fs.readFileSync(appJsPath, 'utf8');
    // Structural invariants for P0 + P1/P2 fixes
    assert.ok(appSrc.includes("d.classList.remove('hidden')"), 'buildDrawer must remove hidden from #drawer when outline arrives asynchronously');
    assert.ok(appSrc.includes('function flattenPdfOutline('), 'PDF outline must flatten nested items');
    assert.ok(appSrc.includes('function applyPdfHolderSize('), 'PDF placeholders must anchor scrollTop when above-viewport pages resize');
    assert.ok(appSrc.includes('function resolvePdfDest('), 'PDF destination resolver must preserve XYZ/FitH/FitR Y offset');
    assert.ok(appSrc.includes("data-qd-source-page"), 'Smart PDF TOC boxes must record sourcePageNum');
    assert.ok(appSrc.includes('state.pdfJumpSeq'), 'jumpToPdfPage must guard against concurrent jump races');
    // Functional VM check for flattenPdfOutline & pdfPageMatchesHeading
    const fnFlatten = appSrc.match(/function flattenPdfOutline\([\s\S]*?\n  \}/);
    const fnGroup = appSrc.match(/function groupPdfTextLines\([\s\S]*?\n  \}/);
    const fnMatches = appSrc.match(/function pdfPageMatchesHeading\([\s\S]*?\n  \}/);
    assert.ok(fnFlatten && fnGroup && fnMatches, 'PDF helper functions must exist in app.js');
    const pdfVm = vm.createContext({
      window: {},
      norm: (v) => String(v == null ? '' : v).replace(/\s+/g, ''),
    });
    vm.runInContext(`${fnFlatten[0]}\n${fnGroup[0]}\n${fnMatches[0]}`, pdfVm);
    const flatOl = pdfVm.flattenPdfOutline([
      { title: 'Ch1', dest: 'd1', items: [{ title: '1.1 Sub', dest: 'd11', items: [{ title: '1.1.1 Deep', dest: 'd111' }] }] },
      { title: 'Ch2', dest: 'd2' },
    ], 1);
    assert.equal(flatOl.length, 4, 'flattenPdfOutline must include nested child bookmarks');
    assert.deepEqual(Array.from(flatOl, (x) => x.level), [1, 2, 3, 1], 'flattenPdfOutline must assign hierarchical levels');
    // Smart TOC page self-match filter: TOC dot-leader line must NOT match; body heading MUST match
    const tocPageTc = {
      items: [
        { str: 'Section Alpha Introduction ...................... 1', transform: [1, 0, 0, 1, 60, 510], width: 400 },
      ],
    };
    const bodyPageTc = {
      items: [
        { str: 'PAGE 3 OF 35', transform: [1, 0, 0, 1, 60, 750], width: 140 },
        { str: 'Section Alpha Introduction', transform: [1, 0, 0, 1, 60, 700], width: 240 },
      ],
    };
    assert.equal(pdfVm.pdfPageMatchesHeading(tocPageTc, 'SectionAlphaIntr'), false, 'Smart TOC matcher must ignore dot-leader TOC lines');
    assert.equal(pdfVm.pdfPageMatchesHeading(bodyPageTc, 'SectionAlphaIntr'), true, 'Smart TOC matcher must match body heading lines');
    // Smart TOC scoring: fuzzy title + printed footer + sibling offset must beat wrong page & body mention
    const fnNormKey = appSrc.match(/function normalizeHeadingKey\([\s\S]*?\n  \}/);
    const fnSim = appSrc.match(/function pdfTitleSimilarity\([\s\S]*?\n  \}/);
    const fnFooter = appSrc.match(/function extractPdfPrintedPageNum\([\s\S]*?\n  \}/);
    const fnScore = appSrc.match(/function scorePdfPageForToc\([\s\S]*?\n  \}/);
    const fnWeight = appSrc.match(/function strVisualWeight\([\s\S]*?\n  \}/);
    assert.ok(fnNormKey && fnSim && fnFooter && fnScore && fnWeight, 'Smart TOC scoring helpers must exist in app.js');
    vm.runInContext(`${fnNormKey[0]}\n${fnSim[0]}\n${fnFooter[0]}\n${fnScore[0]}\n${fnWeight[0]}`, pdfVm);
    assert.ok(pdfVm.pdfTitleSimilarity('质量检测标准汇报', '质量检测标准汇总') > 0.7, '1-word fuzzy heading similarity must be high');
    const wrongPageTc = {
      items: [
        { str: '进度安排', transform: [1, 0, 0, 1, 60, 720], width: 120 },
        { str: '4', transform: [1, 0, 0, 1, 290, 48], width: 10 },
      ],
    };
    const rightFuzzyTc = {
      items: [
        { str: '质量检测标准汇总', transform: [1, 0, 0, 1, 60, 720], width: 180 },
        { str: '6', transform: [1, 0, 0, 1, 290, 48], width: 10 },
      ],
    };
    const scoreWrong = pdfVm.scorePdfPageForToc(wrongPageTc, '质量检测标准汇报', 6, 6, 2);
    const scoreRight = pdfVm.scorePdfPageForToc(rightFuzzyTc, '质量检测标准汇报', 6, 8, 2);
    assert.ok(scoreRight > scoreWrong && scoreRight > 80, `Fuzzy heading + footer + offset page (${scoreRight}) must beat wrong page (${scoreWrong})`);
    // Body mention page vs true heading page
    const bodyMentionTc = {
      items: [
        { str: '附录说明', transform: [1, 0, 0, 1, 60, 720], width: 120 },
        { str: '提交前请务必仔细核对最终检查清单相关条目，并按时提交给指导教师审核。', transform: [1, 0, 0, 1, 60, 620], width: 420 },
        { str: '9', transform: [1, 0, 0, 1, 290, 48], width: 10 },
      ],
    };
    const realHeadingTc = {
      items: [
        { str: '最终检查清单', transform: [1, 0, 0, 1, 60, 720], width: 140 },
        { str: '11', transform: [1, 0, 0, 1, 290, 48], width: 14 },
      ],
    };
    assert.ok(
      pdfVm.scorePdfPageForToc(realHeadingTc, '最终检查清单', 11, 13, 2) > pdfVm.scorePdfPageForToc(bodyMentionTc, '最终检查清单', 11, 11, 2),
      'True heading page must outscore body-mention page',
    );
    assert.equal(pdfVm.strVisualWeight('ab中文'), 6, 'Visual weight must count CJK chars as 2 and ASCII as 1');

    console.log('9. Testing /api/file/open-drop (browser drag-and-drop without File.path)...');
    const dropOk = await fetch(baseUrl + '/api/file/open-drop?name=' + encodeURIComponent('拖入测试文档.md'), {
      method: 'POST',
      headers: { ...authHeaders, 'Content-Type': 'application/octet-stream' },
      body: Buffer.from('# 拖入测试\n\n内容正常打开。\n', 'utf8'),
    });
    assert.equal(dropOk.status, 200, 'Valid dropped .md must succeed');
    const dropBody = await dropOk.json();
    assert.equal(dropBody.ok, true);
    assert.equal(dropBody.temporary, true);
    assert.ok(dropBody.path && fs.existsSync(dropBody.path), 'Dropped file must be saved to temp path');
    const dropOpen = await (await fetch(baseUrl + '/api/file/open?path=' + encodeURIComponent(dropBody.path), { headers: authHeaders })).json();
    assert.equal(dropOpen.ok, true);
    assert.equal(dropOpen.parse.kind, 'markdown');
    assert.ok(dropOpen.parse.content.includes('内容正常打开'));
    fs.rmSync(path.dirname(dropBody.path), { recursive: true, force: true });
    // Security: blocked executable extension must be rejected on open-drop
    const dropExe = await fetch(baseUrl + '/api/file/open-drop?name=evil.exe', {
      method: 'POST',
      headers: { ...authHeaders, 'Content-Type': 'application/octet-stream' },
      body: Buffer.from('MZ', 'ascii'),
    });
    assert.equal(dropExe.status, 400, 'Dropped .exe must be blocked');
    const dropExeBody = await dropExe.json();
    assert.equal(dropExeBody.code, 'BLOCKED_EXTENSION');

    console.log('10. Testing cross-format jump/outline/SVG/HTML-preview/PPTX-order regressions...');
    // 10a. Markdown fenced code block comments must NOT appear in outline
    const mdFencePath = path.join(TEST_DIR, 'fence_outline.md');
    fs.writeFileSync(mdFencePath, '# Real Heading\n\n```bash\n# Fake Comment Heading\n## Also Fake\n```\n\n## Second Real\n', 'utf8');
    const mdFenceOpen = await (await fetch(baseUrl + '/api/file/open?path=' + encodeURIComponent(mdFencePath), { headers: authHeaders })).json();
    assert.equal(mdFenceOpen.ok, true);
    const mdTitles = (mdFenceOpen.parse.outline || []).map((o) => o.text);
    assert.deepEqual(mdTitles, ['Real Heading', 'Second Real'], 'Markdown outline must skip fenced code comments');

    // 10b. .svg must open as editable image with source content
    const svgPath = path.join(TEST_DIR, 'icon.svg');
    fs.writeFileSync(svgPath, '<svg xmlns="http://www.w3.org/2000/svg" width="80" height="40"><rect width="80" height="40" fill="#09f"/></svg>', 'utf8');
    const svgOpen = await (await fetch(baseUrl + '/api/file/open?path=' + encodeURIComponent(svgPath), { headers: authHeaders })).json();
    assert.equal(svgOpen.ok, true);
    assert.equal(svgOpen.parse.kind, 'image', '.svg must use image kind for rotate/bg/zoom canvas');
    assert.equal(svgOpen.parse.editable, true, '.svg must remain editable');
    assert.ok(svgOpen.parse.content && svgOpen.parse.content.includes('<svg'), '.svg parse must include editable source');

    // 10c. /api/file/html-preview injects read-only postMessage bridge without modifying disk file
    const htmlPath = path.join(TEST_DIR, 'preview_bridge.html');
    const htmlRaw = '<!doctype html><html><body><h2 id="sec2">Bridge Target</h2></body></html>';
    fs.writeFileSync(htmlPath, htmlRaw, 'utf8');
    const htmlRes = await fetch(baseUrl + '/api/file/html-preview?path=' + encodeURIComponent(htmlPath), { headers: authHeaders });
    assert.equal(htmlRes.status, 200);
    const htmlPreview = await htmlRes.text();
    assert.ok(htmlPreview.includes('qd:find') && htmlPreview.includes('qd:jump-anchor'), 'HTML preview must inject postMessage bridge');
    assert.equal(fs.readFileSync(htmlPath, 'utf8'), htmlRaw, 'Disk HTML file must remain untouched');

    // 10d. DOCX TOC dot-leader / tab-page lines must NOT pollute inferred outline
    const tocDocxZip = new JSZip();
    tocDocxZip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`);
    tocDocxZip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`);
    tocDocxZip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
  <w:p><w:r><w:rPr><w:b/><w:sz w:val="32"/></w:rPr><w:t>目录</w:t></w:r></w:p>
  <w:p><w:r><w:rPr><w:b/></w:rPr><w:t>第一章 引言........1</w:t></w:r></w:p>
  <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>第一章 引言</w:t></w:r></w:p>
</w:body></w:document>`);
    const tocDocxPath = path.join(TEST_DIR, 'toc_outline.docx');
    fs.writeFileSync(tocDocxPath, await tocDocxZip.generateAsync({ type: 'nodebuffer' }));
    const tocDocxOpen = await (await fetch(baseUrl + '/api/file/open?path=' + encodeURIComponent(tocDocxPath), { headers: authHeaders })).json();
    assert.equal(tocDocxOpen.ok, true);
    const docxTitles = (tocDocxOpen.parse.outline || []).map((o) => o.text);
    assert.deepEqual(docxTitles, ['第一章 引言'], 'DOCX outline must exclude 目录 and TOC dot-leader lines');

    // 10e. PPTX must follow presentation.xml sldIdLst order (slide2 before slide1) and map internal link target
    const orderPptxZip = new JSZip();
    orderPptxZip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
</Types>`);
    orderPptxZip.file('ppt/presentation.xml', `<?xml version="1.0" encoding="UTF-8"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:sldIdLst>
    <p:sldId id="256" r:id="rId2"/>
    <p:sldId id="257" r:id="rId1"/>
  </p:sldIdLst>
</p:presentation>`);
    orderPptxZip.file('ppt/_rels/presentation.xml.rels', `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>
</Relationships>`);
    orderPptxZip.file('ppt/slides/slide1.xml', `<?xml version="1.0" encoding="UTF-8"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree>
  <p:sp><p:txBody><a:p><a:r><a:t>Second In Deck</a:t></a:r></a:p></p:txBody></p:sp>
</p:spTree></p:cSld></p:sld>`);
    orderPptxZip.file('ppt/slides/slide2.xml', `<?xml version="1.0" encoding="UTF-8"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:cSld><p:spTree>
  <p:sp><p:txBody><a:p><a:r><a:rPr><a:hlinkClick r:id="rIdLink"/></a:rPr><a:t>First In Deck</a:t></a:r></a:p></p:txBody></p:sp>
</p:spTree></p:cSld></p:sld>`);
    orderPptxZip.file('ppt/slides/_rels/slide2.xml.rels', `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slide1.xml"/>
</Relationships>`);
    const orderPptxPath = path.join(TEST_DIR, 'ordered_deck.pptx');
    fs.writeFileSync(orderPptxPath, await orderPptxZip.generateAsync({ type: 'nodebuffer' }));
    const orderPptxOpen = await (await fetch(baseUrl + '/api/file/open?path=' + encodeURIComponent(orderPptxPath), { headers: authHeaders })).json();
    assert.equal(orderPptxOpen.ok, true);
    const slides = orderPptxOpen.parse.slides || [];
    assert.equal(slides.length, 2);
    assert.equal(slides[0].items[0].text, 'First In Deck', 'Slide order must follow presentation.xml sldIdLst');
    assert.equal(slides[1].items[0].text, 'Second In Deck');
    assert.equal(slides[0].items[0].links[0].slideIndex, 1, 'Internal link to slide1.xml must map to 0-based presentation index 1');

    console.log('11. Testing PPTX structural editing (add/duplicate/reorder/delete slide + add textbox)...');
    const pptSaveRes = await fetch(baseUrl + '/api/file/save', {
      method: 'POST',
      headers: { ...authHeaders, 'Content-Type': 'application/json' },
      body: JSON.stringify({
        path: orderPptxPath,
        force: true,
        kind: 'pptx',
        payload: {
          edits: [],
          noteEdits: [],
          ops: [
            { type: 'add-slide', afterPos: 0, title: 'Inserted Slide', body: 'New Body', clientRef: 'new_1' },
            { type: 'add-text', clientRef: 'new_1', text: 'Extra Box' },
            { type: 'duplicate-slide', slideNumber: 2, clientRef: 'new_2' },
            { type: 'delete-slide', slideNumber: 1 },
            { type: 'reorder-slides', order: ['new_1', 2, 'new_2'] },
          ],
        },
      }),
    });
    assert.equal(pptSaveRes.status, 200, 'PPTX structural save must succeed');
    const pptAfter = await (await fetch(baseUrl + '/api/file/open?path=' + encodeURIComponent(orderPptxPath), { headers: authHeaders })).json();
    assert.equal(pptAfter.parse.slides.length, 3, 'PPTX must have 3 slides after add + dup - delete');
    assert.equal(pptAfter.parse.slides[0].title, 'Inserted Slide', 'Reordered new slide must be first');
    assert.ok(pptAfter.parse.slides[0].items.some((it) => it.text === 'Extra Box'), 'Added textbox must persist');

    console.log('12. Testing XLSX & CSV structural ops (insert/delete row & col, sort, add/rename/delete sheet)...');
    const structWb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(structWb, XLSX.utils.aoa_to_sheet([
      ['Name', 'Score'],
      ['Charlie', '30'],
      ['Alice', '90'],
      ['Bob', '60'],
    ]), 'Data');
    const structXlsxPath = path.join(TEST_DIR, 'struct_ops.xlsx');
    fs.writeFileSync(structXlsxPath, XLSX.write(structWb, { type: 'buffer', bookType: 'xlsx' }));
    const xlsxOpRes = await fetch(baseUrl + '/api/file/save', {
      method: 'POST',
      headers: { ...authHeaders, 'Content-Type': 'application/json' },
      body: JSON.stringify({
        path: structXlsxPath,
        force: true,
        kind: 'sheet',
        payload: {
          ops: [
            { type: 'sort-rows', sheet: 'Data', col: 1, dir: 'desc', headerRow: true },
            { type: 'insert-rows', sheet: 'Data', index: 1, count: 1 },
            { type: 'insert-cols', sheet: 'Data', index: 1, count: 1 },
            { type: 'add-sheet', name: 'Summary' },
            { type: 'rename-sheet', from: 'Summary', to: 'Report' },
          ],
          edits: [
            { sheet: 'Data', r: 1, c: 0, value: 'TopRow' },
            { sheet: 'Data', r: 1, c: 1, value: 'Tag' },
          ],
        },
      }),
    });
    assert.equal(xlsxOpRes.status, 200, 'XLSX structural save must succeed');
    const xlsxAfter = await (await fetch(baseUrl + '/api/file/open?path=' + encodeURIComponent(structXlsxPath), { headers: authHeaders })).json();
    assert.deepEqual(xlsxAfter.parse.sheets.map((s) => s.name), ['Data', 'Report'], 'Sheet add & rename must persist');
    const dRows = xlsxAfter.parse.sheets[0].rows;
    assert.equal(dRows[1][0], 'TopRow');
    assert.equal(dRows[1][1], 'Tag');
    assert.equal(dRows[2][0], 'Alice', 'Descending numeric sort must place Alice (90) first');
    assert.equal(dRows[2][2], '90', 'Inserted column must shift Score to column C');

    console.log('\nALL SMOKE TESTS PASSED!');
  } finally {
    child.kill();
    await new Promise((r) => setTimeout(r, 300));
    fs.rmSync(TEST_DIR, { recursive: true, force: true });
  }
}

run().catch((err) => {
  console.error('SMOKE TEST FAILED:', err);
  process.exit(1);
});
