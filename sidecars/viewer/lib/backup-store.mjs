import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';

/**
 * Pre-edit backup store.
 *
 * Layout: <dataDir>/backups/<sha256(path)>/<timestamp>-<pid>-<nonce>-<basename>
 * Only the newest 10 snapshots per source file are kept.
 */

const KEEP_LATEST = 10;

function hashFilePath(filePath) {
  return crypto.createHash('sha256')
    .update(String(filePath).toLowerCase().replace(/\\/g, '/'))
    .digest('hex');
}

function backupDirFor(filePath, dataDir) {
  return path.join(dataDir, 'backups', hashFilePath(filePath));
}

function pruneBackups(dir, keep = KEEP_LATEST) {
  let entries;
  try {
    entries = fs.readdirSync(dir, { withFileTypes: true });
  } catch {
    return;
  }
  const files = entries
    .filter((entry) => entry.isFile())
    .map((entry) => {
      const full = path.join(dir, entry.name);
      let mtimeMs = 0;
      try {
        mtimeMs = fs.statSync(full).mtimeMs;
      } catch {
        /* ignore vanished files */
      }
      return { full, mtimeMs };
    })
    .sort((a, b) => b.mtimeMs - a.mtimeMs);

  for (const old of files.slice(keep)) {
    try {
      fs.rmSync(old.full, { force: true });
    } catch {
      /* best-effort cleanup */
    }
  }
}

/**
 * Save a snapshot of a file before editing it.
 * @param {string} filePath absolute source path
 * @param {string} dataDir sidecar data directory
 * @param {Buffer|undefined} originalBuffer optional pre-read bytes (preferred:
 *        snapshot exactly what the editor saw, and work even if the file locks)
 * @returns {{ok:true, backupPath:string, hash:string}|{ok:false, error:string}}
 */
function backupFile(filePath, dataDir, originalBuffer) {
  try {
    const dir = backupDirFor(filePath, dataDir);
    fs.mkdirSync(dir, { recursive: true });

    const stamp = `${Date.now()}-${process.pid}-${crypto.randomBytes(4).toString('hex')}`;
    const safeName = path.basename(filePath).replace(/[<>:"|?*]/g, '_');
    const backupPath = path.join(dir, `${stamp}-${safeName}`);

    if (Buffer.isBuffer(originalBuffer)) {
      fs.writeFileSync(backupPath, originalBuffer);
    } else {
      fs.copyFileSync(filePath, backupPath);
    }

    pruneBackups(dir);
    return { ok: true, backupPath, hash: hashFilePath(filePath) };
  } catch (error) {
    return { ok: false, error: String(error && error.message ? error.message : error) };
  }
}

function listBackups(filePath, dataDir) {
  const dir = backupDirFor(filePath, dataDir);
  try {
    return fs.readdirSync(dir, { withFileTypes: true })
      .filter((entry) => entry.isFile())
      .map((entry) => path.join(dir, entry.name))
      .sort()
      .slice(-KEEP_LATEST);
  } catch {
    return [];
  }
}

export { KEEP_LATEST, hashFilePath, backupFile, listBackups, pruneBackups };
