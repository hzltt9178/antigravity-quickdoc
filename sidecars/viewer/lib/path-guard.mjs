import fs from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import { fileURLToPath } from 'node:url';

/**
 * Cross-project path policy for the QuickDoc sidecar.
 *
 * Design goals:
 *  - allow ordinary user / project directories on any drive
 *  - block OS / Gemini internal directories (never user scratch)
 *  - allow only a whitelist of document / code / media extensions
 *  - block executables explicitly
 *  - resolve symlinks before applying the blacklist
 */

const HOME = os.homedir();
const KIND_BY_EXT = new Map();
const BLOCKED_EXTS = new Set([
  '.exe', '.dll', '.bat', '.cmd', '.ps1', '.msi',
  '.vbs', '.vbe', '.jse', '.wsf', '.wsh', '.hta',
  '.com', '.scr', '.pif', '.cpl', '.msc', '.reg', '.lnk',
]);

function register(kind, exts) {
  for (const ext of exts) KIND_BY_EXT.set(ext, kind);
}

register('docx', ['.docx']);
register('office-pdf', [
  '.doc', '.rtf', '.odt', '.ppt', '.pps', '.pot', '.odp', '.ods',
]);
register('pptx', ['.pptx', '.ppsx', '.potx']);
register('sheet', ['.xlsx', '.csv', '.tsv', '.xls']);
register('pdf', ['.pdf']);
register('markdown', ['.md', '.markdown']);
register('html', ['.html', '.htm']);
register('code', [
  '.txt', '.json', '.yaml', '.yml', '.xml', '.toml', '.ini', '.log',
  '.py', '.js', '.mjs', '.cjs', '.ts', '.tsx', '.jsx', '.css', '.scss',
  '.sql', '.sh', '.java', '.c', '.cpp', '.h', '.go', '.rs', '.rb', '.php',
  '.tex', '.bib', '.env', '.gitignore',
]);
register('image', ['.png', '.jpg', '.jpeg', '.webp', '.gif', '.bmp', '.ico', '.svg']);
register('video', ['.mp4', '.webm']);
register('audio', ['.mp3', '.wav', '.ogg', '.m4a']);

/** Extensions that are editable by the viewer (also used by /api/info heuristics). */
const EDITABLE_BY_KIND = new Set(['docx', 'pptx', 'sheet', 'markdown', 'html', 'code']);

function lower(value) {
  return String(value).toLowerCase();
}

/** Comparable form: lowercase, forward slashes, no trailing separator. */
function comparable(value) {
  return lower(path.normalize(value)).replace(/\\/g, '/').replace(/\/+$/, '');
}

function systemRoot() {
  const drive = process.env.SystemDrive;
  if (drive && /^[A-Za-z]:$/.test(drive)) return drive + path.sep;
  return path.parse(HOME).root || 'C:\\';
}

/** All directories that must never be exposed through the API. */
function getBlockedDirs() {
  const ag = path.join(HOME, '.gemini', 'antigravity');
  const roots = new Set([systemRoot(), path.parse(HOME).root]);
  const dirs = [];
  for (const root of roots) {
    if (!root) continue;
    dirs.push(
      path.join(root, 'Windows'),
      path.join(root, 'Program Files'),
      path.join(root, 'Program Files (x86)'),
      path.join(root, 'ProgramData'),
    );
  }
  dirs.push(
    path.join(ag, 'lib'),
    path.join(ag, 'plugin_bin'),
    path.join(ag, 'plugin_data'),
    path.join(ag, 'sidecar_data'),
  );

  // Dedupe after normalization. Note: <home>/.gemini/antigravity/scratch is
  // deliberately NOT listed and therefore stays allowed.
  const seen = new Set();
  const out = [];
  for (const dir of dirs) {
    const key = comparable(dir);
    if (!key || seen.has(key)) continue;
    seen.add(key);
    out.push(key);
  }
  return out;
}

const BLOCKED_DIRS = getBlockedDirs();

function realpathOrOriginal(target) {
  try {
    return fs.realpathSync.native ? fs.realpathSync.native(target) : fs.realpathSync(target);
  } catch {
    // File may not exist yet (atomic save of a new document) — resolve parent.
    try {
      const dir = path.dirname(target);
      const realDir = fs.realpathSync.native ? fs.realpathSync.native(dir) : fs.realpathSync(dir);
      return path.join(realDir, path.basename(target));
    } catch {
      return target;
    }
  }
}

/** Extract extension, including dotfiles such as .env / .gitignore. */
function getExtension(filePath) {
  const base = path.basename(String(filePath));
  const lowerBase = lower(base);
  if (lowerBase === '.env' || lowerBase === '.gitignore') return lowerBase;
  return lower(path.extname(base));
}

function kindOf(ext) {
  return KIND_BY_EXT.get(lower(ext)) || null;
}

const BRAIN_DIR = comparable(path.join(HOME, '.gemini', 'antigravity', 'brain'));
const CONFIG_DIR = comparable(path.join(HOME, '.gemini', 'config'));
const CONFIG_ALLOWED_SUBDIRS = ['plugins', 'skills', 'rules', 'workflows'].map(
  (sub) => `${CONFIG_DIR}/${sub}`,
);

function isBlockedPath(candidate) {
  const value = comparable(candidate);
  if (!value) return true;
  for (const blocked of BLOCKED_DIRS) {
    if (value === blocked || value.startsWith(blocked + '/')) return true;
  }
  // Inside ~/.gemini/config/, block sensitive config files (config.json, mcp_config.json, etc.)
  // and internal runtime dirs, while allowing user plugins/skills/rules/workflows workspaces.
  if (CONFIG_DIR && (value === CONFIG_DIR || value.startsWith(CONFIG_DIR + '/'))) {
    const allowed = CONFIG_ALLOWED_SUBDIRS.some(
      (dir) => value === dir || value.startsWith(dir + '/'),
    );
    if (!allowed) return true;
  }
  // Inside brain/, allow user-facing artifacts (e.g. .md/.docx/.png) but block internal .system_generated logs
  if (BRAIN_DIR && value.startsWith(BRAIN_DIR + '/') && value.includes('/.system_generated')) {
    return true;
  }
  return false;
}

function fail(code, error) {
  return { ok: false, code, error };
}

/**
 * Validate an absolute path and return a canonical path plus kind metadata.
 * @returns {{ok:true, path:string, realPath:string, inputPath:string, name:string, ext:string, kind:string}|{ok:false, code:string, error:string}}
 */
function validatePath(input) {
  if (typeof input !== 'string' || !input.trim()) {
    return fail('INVALID_PATH', '路径不能为空');
  }
  let rawInput = input.trim();
  if (/^file:\/\//i.test(rawInput)) {
    try {
      rawInput = fileURLToPath(rawInput);
    } catch {
      rawInput = rawInput.replace(/^file:\/\//i, '');
      if (/^\/[A-Za-z]:/.test(rawInput)) rawInput = rawInput.slice(1);
    }
  }
  const inputPath = path.resolve(path.normalize(rawInput));
  const realPath = path.resolve(realpathOrOriginal(inputPath));
  const ext = getExtension(inputPath);

  // Resolve symlinks first, then apply the blacklist to both forms.
  if (isBlockedPath(realPath) || isBlockedPath(inputPath)) {
    return fail('BLOCKED_PATH', '出于安全原因，不允许访问该系统路径');
  }

  if (BLOCKED_EXTS.has(ext)) {
    return fail('BLOCKED_EXTENSION', '不允许访问可执行文件或脚本');
  }

  const kind = kindOf(ext);
  if (!kind) {
    return fail('UNSUPPORTED_EXTENSION', `不支持的文件类型: ${ext || '(无扩展名)'}`);
  }

  return {
    ok: true,
    path: realPath,
    realPath,
    inputPath,
    name: path.basename(realPath),
    ext,
    kind,
    editable: EDITABLE_BY_KIND.has(kind) || ext === '.svg',
  };
}

/**
 * Validate a path for opening with the OS default application.
 * Still enforces the exact same system/secret directory blacklist and executable
 * extension blacklist, while allowing safe non-QuickDoc document/archive formats
 * (e.g. .zip, .xmind, .drawio, .epub) surfaced on the error page or local links.
 */
function validateExternalOpenPath(input) {
  if (typeof input !== 'string' || !input.trim()) {
    return fail('INVALID_PATH', '路径不能为空');
  }
  let rawInput = input.trim();
  if (/^file:\/\//i.test(rawInput)) {
    try {
      rawInput = fileURLToPath(rawInput);
    } catch {
      rawInput = rawInput.replace(/^file:\/\//i, '');
      if (/^\/[A-Za-z]:/.test(rawInput)) rawInput = rawInput.slice(1);
    }
  }
  const inputPath = path.resolve(path.normalize(rawInput));
  const realPath = path.resolve(realpathOrOriginal(inputPath));
  const ext = getExtension(inputPath);

  if (isBlockedPath(realPath) || isBlockedPath(inputPath)) {
    return fail('BLOCKED_PATH', '出于安全原因，不允许访问该系统路径');
  }
  if (BLOCKED_EXTS.has(ext)) {
    return fail('BLOCKED_EXTENSION', '不允许打开可执行文件或系统脚本');
  }
  return {
    ok: true,
    path: realPath,
    realPath,
    inputPath,
    name: path.basename(realPath),
    ext,
    kind: kindOf(ext),
  };
}

export {
  KIND_BY_EXT,
  BLOCKED_EXTS,
  EDITABLE_BY_KIND,
  kindOf,
  getExtension,
  getBlockedDirs,
  validatePath,
  validateExternalOpenPath,
  isBlockedPath,
};
