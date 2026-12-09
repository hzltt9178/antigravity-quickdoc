import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import crypto from 'node:crypto';
import { spawn, spawnSync } from 'node:child_process';

/**
 * Microsoft Office COM -> PDF conversion.
 *
 * Safety notes:
 *  - scripts are static strings checked into this module; user-controlled file
 *    paths are passed as argv parameters, never interpolated into PowerShell.
 *  - every PowerShell run has a hard timeout; on timeout we kill the whole
 *    process tree (including orphaned WINWORD/POWERPNT/EXCEL servers).
 *  - temporary .ps1 files are always removed in a finally block.
 *
 * Only Microsoft Office COM objects are used. Nothing else is referenced.
 */

const PS_EXE = 'powershell.exe';
const PROBE_TIMEOUT_MS = 15000;
const CONVERT_TIMEOUT_MS = 90000;

const PROBE_SCRIPT = String.raw`$ErrorActionPreference = 'SilentlyContinue'
$result = @{ word = 0; ppt = 0; excel = 0 }
try {
  $w = New-Object -ComObject Word.Application
  $result.word = 1
  $w.Quit()
  [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($w)
} catch { }
try {
  $p = New-Object -ComObject PowerPoint.Application
  $result.ppt = 1
  $p.Quit()
  [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($p)
} catch { }
try {
  $e = New-Object -ComObject Excel.Application
  $result.excel = 1
  $e.Quit()
  [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($e)
} catch { }
[GC]::Collect()
[GC]::WaitForPendingFinalizers()
$result | ConvertTo-Json -Compress
`;

const WORD_SCRIPT = String.raw`param(
  [Parameter(Mandatory=$true)][string]$SourcePath,
  [Parameter(Mandatory=$true)][string]$OutputPath
)
$ErrorActionPreference = 'Stop'
$app = $null
$doc = $null
try {
  $app = New-Object -ComObject Word.Application
  $app.Visible = $false
  $app.DisplayAlerts = 0
  $doc = $app.Documents.Open($SourcePath, $false, $true, $false)
  $doc.ExportAsFixedFormat($OutputPath, 17)
  Write-Output 'OK'
} finally {
  if ($doc -ne $null) { try { $doc.Close(0) } catch { } }
  if ($app -ne $null) { try { $app.Quit(0) } catch { } }
  if ($doc -ne $null) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) } catch { } }
  if ($app -ne $null) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch { } }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}
`;

const PPT_SCRIPT = String.raw`param(
  [Parameter(Mandatory=$true)][string]$SourcePath,
  [Parameter(Mandatory=$true)][string]$OutputPath
)
$ErrorActionPreference = 'Stop'
$app = $null
$pres = $null
try {
  $app = New-Object -ComObject PowerPoint.Application
  $app.Visible = 0
  $pres = $app.Presentations.Open($SourcePath, $true, $false, $false)
  $pres.SaveAs($OutputPath, 32)
  Write-Output 'OK'
} finally {
  if ($pres -ne $null) { try { $pres.Close() } catch { } }
  if ($app -ne $null) { try { $app.Quit() } catch { } }
  if ($pres -ne $null) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) } catch { } }
  if ($app -ne $null) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch { } }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}
`;

const EXCEL_SCRIPT = String.raw`param(
  [Parameter(Mandatory=$true)][string]$SourcePath,
  [Parameter(Mandatory=$true)][string]$OutputPath
)
$ErrorActionPreference = 'Stop'
$app = $null
$wb = $null
try {
  $app = New-Object -ComObject Excel.Application
  $app.Visible = $false
  $app.DisplayAlerts = $false
  $wb = $app.Workbooks.Open($SourcePath, 0, $true)
  $wb.ExportAsFixedFormat(0, $OutputPath)
  Write-Output 'OK'
} finally {
  if ($wb -ne $null) { try { $wb.Close($false) } catch { } }
  if ($app -ne $null) { try { $app.Quit() } catch { } }
  if ($wb -ne $null) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) } catch { } }
  if ($app -ne $null) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch { } }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}
`;

const SCRIPTS = { word: WORD_SCRIPT, ppt: PPT_SCRIPT, excel: EXCEL_SCRIPT };

function writeTempScript(content) {
  const file = path.join(
    os.tmpdir(),
    `quickdoc-com-${process.pid}-${crypto.randomBytes(6).toString('hex')}.ps1`,
  );
  // BOM keeps PowerShell 5.1 happy if any non-ASCII ever sneaks in.
  fs.writeFileSync(file, '\uFEFF' + content, 'utf8');
  return file;
}

function killTree(pid) {
  if (!pid) return;
  try {
    spawnSync('taskkill', ['/PID', String(pid), '/T', '/F'], {
      windowsHide: true,
      stdio: 'ignore',
    });
  } catch {
    /* best effort */
  }
}

function runPowerShell(scriptPath, args, timeoutMs) {
  return new Promise((resolve) => {
    let child;
    try {
      child = spawn(
        PS_EXE,
        [
          '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass',
          '-STA', '-File', scriptPath, ...args,
        ],
        { windowsHide: true, stdio: ['ignore', 'pipe', 'pipe'] },
      );
    } catch (error) {
      resolve({ ok: false, error: String(error && error.message ? error.message : error) });
      return;
    }

    let stdout = '';
    let stderr = '';
    let settled = false;
    let timer = null;

    const finish = (result) => {
      if (settled) return;
      settled = true;
      if (timer) clearTimeout(timer);
      resolve(result);
    };

    timer = setTimeout(() => {
      killTree(child.pid);
      try {
        child.kill('SIGKILL');
      } catch {
        /* already gone */
      }
      finish({ ok: false, code: 'TIMEOUT', stdout, stderr, error: 'Office 转换超时，已终止进程' });
    }, timeoutMs);

    child.stdout.on('data', (chunk) => {
      stdout += chunk.toString();
    });
    child.stderr.on('data', (chunk) => {
      stderr += chunk.toString();
    });
    child.on('error', (error) => {
      finish({
        ok: false,
        error: String(error && error.message ? error.message : error),
        stdout,
        stderr,
      });
    });
    child.on('close', (code) => {
      finish({ ok: code === 0, exitCode: code, stdout, stderr });
    });
  });
}

let capabilities = null;
let detectionPromise = null;

/** Detect available Office COM servers once and cache the result. */
async function detectCapabilities(force = false) {
  if (capabilities && !force) return capabilities;
  if (detectionPromise) return detectionPromise;

  detectionPromise = (async () => {
    const script = writeTempScript(PROBE_SCRIPT);
    try {
      const result = await runPowerShell(script, [], PROBE_TIMEOUT_MS);
      let parsed = {};
      if (result.ok) {
        const match = String(result.stdout || '').match(/\{[\s\S]*\}/);
        if (match) {
          try {
            parsed = JSON.parse(match[0]);
          } catch {
            parsed = {};
          }
        }
      }
      capabilities = {
        hasWordCom: Number(parsed.word) === 1,
        hasPptCom: Number(parsed.ppt) === 1,
        hasExcelCom: Number(parsed.excel) === 1,
      };
    } finally {
      try {
        fs.rmSync(script, { force: true });
      } catch {
        /* best effort */
      }
      detectionPromise = null;
    }
    return capabilities;
  })();

  return detectionPromise;
}

function appKindFor(filePath) {
  const ext = path.extname(String(filePath)).toLowerCase();
  if (['.doc', '.docx', '.docm', '.dotx', '.rtf', '.odt'].includes(ext)) return 'word';
  if (['.ppt', '.pptx', '.pps', '.ppsx', '.pot', '.potx', '.odp'].includes(ext)) return 'ppt';
  if (['.xls', '.xlsx', '.ods', '.csv', '.tsv'].includes(ext)) return 'excel';
  return null;
}

function cacheKey(filePath, mtimeMs) {
  const canonical = path.resolve(String(filePath)).toLowerCase().replace(/\\/g, '/');
  return crypto.createHash('sha256')
    .update(`${canonical}|${Math.trunc(Number(mtimeMs) || 0)}`)
    .digest('hex');
}

/**
 * Convert a document to PDF, using a cache keyed by path + mtimeMs.
 * @returns {Promise<{ok:true, pdfPath:string, cached?:boolean}|{ok:false, code:string, error:string}>}
 */
async function convertToPdf(filePath, dataDir, mtimeMs = 0) {
  const kind = appKindFor(filePath);
  if (!kind) {
    return { ok: false, code: 'UNSUPPORTED', error: '该文件类型不支持 Office 精确视图' };
  }

  const caps = await detectCapabilities();
  if (kind === 'word' && !caps.hasWordCom) {
    return { ok: false, code: 'NO_COM', error: '未检测到可用的 Microsoft Word' };
  }
  if (kind === 'ppt' && !caps.hasPptCom) {
    return { ok: false, code: 'NO_COM', error: '未检测到可用的 Microsoft PowerPoint' };
  }
  if (kind === 'excel' && !caps.hasExcelCom) {
    return { ok: false, code: 'NO_COM', error: '未检测到可用的 Microsoft Excel' };
  }

  const cacheDir = path.join(dataDir, 'cache', 'office-pdf');
  const pdfPath = path.join(cacheDir, `${cacheKey(filePath, mtimeMs)}.pdf`);
  try {
    fs.mkdirSync(cacheDir, { recursive: true });
    if (fs.existsSync(pdfPath) && fs.statSync(pdfPath).size > 0) {
      return { ok: true, pdfPath, cached: true };
    }
  } catch {
    /* fall through to fresh conversion */
  }

  const script = writeTempScript(SCRIPTS[kind]);
  try {
    const result = await runPowerShell(script, [filePath, pdfPath], CONVERT_TIMEOUT_MS);
    let ok = result.ok;
    try {
      ok = ok && fs.existsSync(pdfPath) && fs.statSync(pdfPath).size > 0;
    } catch {
      ok = false;
    }
    if (!ok) {
      try {
        fs.rmSync(pdfPath, { force: true });
      } catch {
        /* best effort */
      }
      const detail = result.error || String(result.stderr || '').trim() || 'Office 转换失败';
      return { ok: false, code: 'CONVERT_FAILED', error: String(detail).slice(0, 500) };
    }
    return { ok: true, pdfPath };
  } finally {
    try {
      fs.rmSync(script, { force: true });
    } catch {
      /* best effort */
    }
  }
}

export { detectCapabilities, convertToPdf, appKindFor, cacheKey };
