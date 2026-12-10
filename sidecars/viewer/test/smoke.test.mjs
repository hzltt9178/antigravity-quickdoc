import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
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
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree>
    <p:sp><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>QuickDoc 演示标题</a:t></a:r></a:p></p:txBody></p:sp>
  </p:spTree></p:cSld>
</p:sld>`);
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

    console.log('5. Testing XLSX multi-sheet parse & save...');
    const xlsxPath = path.join(TEST_DIR, 'data.xlsx');
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['项目', '数量'], ['示例A', '100']]), '概览');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['指标', '数值'], ['完成率', '95%']]), '明细');
    fs.writeFileSync(xlsxPath, XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }));
    const shParse = await (await fetch(baseUrl + '/api/file/parse?path=' + encodeURIComponent(xlsxPath), { headers: authHeaders })).json();
    assert.equal(shParse.ok, true);
    assert.equal(shParse.sheets.length, 2);
    shParse.sheets[0].rows[1][1] = '128';
    const shSave = await (await fetch(baseUrl + '/api/file/save', {
      method: 'POST',
      headers: { ...authHeaders, 'Content-Type': 'application/json' },
      body: JSON.stringify({ path: xlsxPath, baseMtimeMs: shParse.mtimeMs, kind: 'sheet', payload: { sheets: shParse.sheets } }),
    })).json();
    assert.equal(shSave.ok, true);
    const shRe = await (await fetch(baseUrl + '/api/file/parse?path=' + encodeURIComponent(xlsxPath), { headers: authHeaders })).json();
    assert.equal(shRe.sheets[0].rows[1][1], '128');

    console.log('6. Testing PPTX parse & lossless XML edit...');
    const pptxPath = path.join(TEST_DIR, 'deck.pptx');
    await createMinimalPptx(pptxPath);
    const pptParse = await (await fetch(baseUrl + '/api/file/parse?path=' + encodeURIComponent(pptxPath), { headers: authHeaders })).json();
    assert.equal(pptParse.ok, true);
    assert.equal(pptParse.slides.length, 1);
    const firstItem = pptParse.slides[0].items[0];
    assert.ok(firstItem && firstItem.text.includes('QuickDoc'));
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
    assert.ok(pptRe.slides[0].notes.includes('更新后的备注'));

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

    if (info.hasWordCom) {
      console.log('   Testing Microsoft Word COM exact PDF export...');
      const pdfRes = await fetch(baseUrl + '/api/office/pdf?path=' + encodeURIComponent(docxPath), { headers: authHeaders });
      assert.equal(pdfRes.status, 200, 'Word COM PDF export returned ' + pdfRes.status);
      const pdfBuf = Buffer.from(await pdfRes.arrayBuffer());
      assert.equal(pdfBuf.subarray(0, 5).toString('ascii'), '%PDF-', 'Response must be a valid PDF');
      console.log(`   Word COM PDF generated cleanly (${pdfBuf.length} bytes)`);
    }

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
