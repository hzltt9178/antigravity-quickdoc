import XLSX from 'xlsx';
import JSZip from 'jszip';
import path from 'node:path';

/**
 * Spreadsheet parsing / lossless editing for .xlsx, .csv, .tsv and .xls.
 *
 * - Parsing uses SheetJS for binary formats (with exact 0-based Excel coordinates,
 *   formula extraction and hyperlink extraction) and an RFC 4180 parser for CSV/TSV.
 * - Saving .xlsx uses lossless OOXML ZIP patching via JSZip: only edited <c> nodes
 *   are updated, leaving untouched cells, formulas, styles, charts, drawings,
 *   comments and formatting byte-identical, while forcing formula recalculation on load.
 */

function normalizeExt(ext) {
  return String(ext || '').toLowerCase();
}

function isSheetEditable(ext) {
  return ['.xlsx', '.csv', '.tsv'].includes(normalizeExt(ext));
}

function escapeXml(value) {
  return String(value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function decodeXml(value) {
  return String(value)
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, hex) => {
      try {
        return String.fromCodePoint(parseInt(hex, 16));
      } catch {
        return _m;
      }
    })
    .replace(/&#(\d+);/g, (_m, dec) => {
      try {
        return String.fromCodePoint(parseInt(dec, 10));
      } catch {
        return _m;
      }
    })
    .replace(/&amp;/g, '&');
}

function attribute(tag, name) {
  const match = tag.match(new RegExp(`(?:^|[\\s<])${name}\\s*=\\s*(["'])([^"']*)\\1`, 'i'));
  return match ? match[2] : '';
}

function columnName(index) {
  let n = index + 1;
  let name = '';
  while (n > 0) {
    const remainder = (n - 1) % 26;
    name = String.fromCharCode(65 + remainder) + name;
    n = Math.floor((n - 1) / 26);
  }
  return name;
}

function colIndexFromAddr(addr) {
  const m = String(addr || '').match(/^([A-Za-z]+)/);
  if (!m) return 0;
  const s = m[1].toUpperCase();
  let n = 0;
  for (let i = 0; i < s.length; i += 1) {
    n = n * 26 + (s.charCodeAt(i) - 64);
  }
  return Math.max(0, n - 1);
}

function parseDelimited(text, delimiter) {
  const rows = [];
  let row = [];
  let field = '';
  let quoted = false;

  for (let i = 0; i < text.length; i += 1) {
    const char = text[i];
    if (quoted) {
      if (char === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i += 1;
        } else {
          quoted = false;
        }
      } else {
        field += char;
      }
      continue;
    }
    if (char === '"' && field === '') {
      quoted = true;
    } else if (char === delimiter) {
      row.push(field);
      field = '';
    } else if (char === '\n') {
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else if (char === '\r') {
      // handled by the following \n
    } else {
      field += char;
    }
  }
  if (field !== '' || row.length) {
    row.push(field);
    rows.push(row);
  }
  return rows;
}

function normalizeRows(rows) {
  const matrix = (rows || []).map((row) => (row || []).map((cell) => String(cell ?? '')));
  // Trim trailing all-empty rows (common in Excel files with formatted blank areas)
  let lastRow = matrix.length - 1;
  while (lastRow >= 0 && matrix[lastRow].every((c) => c === '')) lastRow -= 1;
  const trimmedRows = lastRow >= 0 ? matrix.slice(0, lastRow + 1) : [['']];
  // Find rightmost non-empty column
  let width = 1;
  for (const row of trimmedRows) {
    for (let c = row.length - 1; c >= 0; c -= 1) {
      if (row[c] !== '') {
        if (c + 1 > width) width = c + 1;
        break;
      }
    }
  }
  return trimmedRows.map((row) => {
    const out = row.slice(0, width);
    while (out.length < width) out.push('');
    return out;
  });
}

// Excel 2010–365 future functions that require _xlfn. (or _xlfn._xlws.) in OOXML <f> XML
// so Excel does not evaluate them as #NAME? when newly created or edited.
const XLWS_FUNCTIONS = new Set(['FILTER', 'SORT', 'PY']);
const XLFN_FUNCTIONS = new Set([
  'IFS', 'SWITCH', 'CONCAT', 'TEXTJOIN', 'IFNA', 'MAXIFS', 'MINIFS',
  'XLOOKUP', 'XMATCH', 'UNIQUE', 'SORTBY', 'SEQUENCE', 'RANDARRAY',
  'LET', 'LAMBDA', 'MAKEARRAY', 'MAP', 'REDUCE', 'SCAN', 'BYROW', 'BYCOL', 'ISOMITTED',
  'TEXTSPLIT', 'TEXTBEFORE', 'TEXTAFTER', 'VSTACK', 'HSTACK', 'TOCOL', 'TOROW',
  'WRAPCOLS', 'WRAPROWS', 'TAKE', 'DROP', 'CHOOSECOLS', 'CHOOSEROWS', 'EXPAND',
  'ARRAYTOTEXT', 'VALUETOTEXT', 'SINGLE', 'XOR', 'DAYS', 'ISOWEEKNUM',
  'NUMBERVALUE', 'PDURATION', 'RRI', 'UNICHAR', 'UNICODE', 'FORMULATEXT', 'ISFORMULA',
  'SHEET', 'SHEETS', 'ARABIC', 'BASE', 'DECIMAL', 'BITAND', 'BITOR', 'BITXOR',
  'BITLSHIFT', 'BITRSHIFT', 'COMBINA', 'PERMUTATIONA', 'MUNIT', 'AGGREGATE',
  'CEILING.MATH', 'CEILING.PRECISE', 'FLOOR.MATH', 'FLOOR.PRECISE', 'ISO.CEILING',
  'RANK.AVG', 'RANK.EQ', 'STDEV.P', 'STDEV.S', 'VAR.P', 'VAR.S',
  'PERCENTILE.EXC', 'PERCENTILE.INC', 'PERCENTRANK.EXC', 'PERCENTRANK.INC',
  'QUARTILE.EXC', 'QUARTILE.INC', 'MODE.MULT', 'MODE.SNGL', 'COVARIANCE.P', 'COVARIANCE.S',
  'NORM.DIST', 'NORM.INV', 'NORM.S.DIST', 'NORM.S.INV', 'T.DIST', 'T.INV', 'T.TEST',
  'F.DIST', 'F.INV', 'F.TEST', 'CHISQ.DIST', 'CHISQ.INV', 'CHISQ.TEST',
  'CONFIDENCE.NORM', 'CONFIDENCE.T', 'EXPON.DIST', 'GAMMA.DIST', 'GAMMA.INV',
  'GAMMA', 'GAUSS', 'PHI', 'BINOM.DIST', 'BINOM.INV', 'POISSON.DIST', 'WEIBULL.DIST',
  'WORKDAY.INTL', 'NETWORKDAYS.INTL', 'FORECAST.LINEAR', 'FORECAST.ETS',
  'IMAGE', 'GROUPBY', 'PIVOTBY', 'PERCENTOF', 'REGEXTEST', 'REGEXEXTRACT', 'REGEXREPLACE',
]);

/** Strip internal _xlfn. / _xlfn._xlws. prefixes outside string literals for clean display/editing. */
function stripXlfnPrefixes(formula) {
  return String(formula || '').replace(/"(?:""|[^"])*"|\b_xlfn\.(?:_xlws\.)?/gi, (m) => (
    m.startsWith('"') ? m : ''
  ));
}

/** Add required OOXML _xlfn. / _xlfn._xlws. prefixes outside string literals when writing <f>. */
function encodeFormulaForOoxml(formula) {
  return String(formula || '').replace(
    /"(?:""|[^"])*"|(?<![A-Za-z0-9_.])([A-Za-z][A-Za-z0-9.]*)(\s*\()/g,
    (match, fnName, paren) => {
      if (match.startsWith('"') || !fnName) return match;
      const upper = fnName.toUpperCase();
      if (XLWS_FUNCTIONS.has(upper)) return `_xlfn._xlws.${upper}${paren}`;
      if (XLFN_FUNCTIONS.has(upper)) return `_xlfn.${upper}${paren}`;
      return match;
    },
  );
}

function displayValueForCell(cell) {
  if (!cell) return '';
  if (cell.f != null && String(cell.f).trim() !== '') {
    // SheetJS sets t="z" (and dummy v=0) for formula cells without a cached <v> value.
    if (cell.t === 'z') return `=${stripXlfnPrefixes(cell.f)}`;
    if (cell.w !== undefined && cell.w !== '') return String(cell.w);
    if (cell.v !== undefined && cell.v !== null && cell.v !== '') {
      const formatted = XLSX.utils.format_cell(cell);
      if (formatted !== '') return formatted;
      return String(cell.v);
    }
    return `=${stripXlfnPrefixes(cell.f)}`;
  }
  if (cell.t === 'z') return '';
  const formatted = XLSX.utils.format_cell(cell);
  return formatted != null ? String(formatted) : '';
}

function parseWorksheet(ws) {
  const links = {};
  const formulas = {};
  if (!ws) return { rows: [['']], links, formulas };

  const entries = [];
  let maxR = -1;
  let maxC = -1;

  for (const key of Object.keys(ws)) {
    if (key.startsWith('!')) continue;
    const cell = ws[key];
    if (!cell || typeof cell !== 'object') continue;
    let pos;
    try {
      pos = XLSX.utils.decode_cell(key);
    } catch {
      continue;
    }
    const { r, c } = pos;
    if (r < 0 || c < 0) continue;

    const display = displayValueForCell(cell);
    const hasFormula = cell.f != null && String(cell.f).trim() !== '';
    if (hasFormula) {
      formulas[`${r}_${c}`] = `=${stripXlfnPrefixes(cell.f)}`;
    }

    let hasLink = false;
    if (cell.l) {
      const target = String(cell.l.Target || cell.l.location || '').trim();
      if (target) {
        links[`${r}_${c}`] = {
          target,
          tooltip: cell.l.Tooltip ? String(cell.l.Tooltip) : '',
          source: 'native',
        };
        hasLink = true;
      }
    }

    if (display !== '' || hasFormula || hasLink) {
      entries.push({ r, c, display });
      if (r > maxR) maxR = r;
      if (c > maxC) maxC = c;
    }
  }

  if (maxR < 0 || maxC < 0) {
    return { rows: [['']], links, formulas };
  }

  // Build exact 0-based Excel coordinate grid (A1 = rows[0][0]) so non-A1 origin
  // sheets (e.g. B2:C3) never shift coordinates.
  const rows = Array.from({ length: maxR + 1 }, () => Array(maxC + 1).fill(''));
  for (const { r, c, display } of entries) {
    rows[r][c] = display;
  }

  return { rows, links, formulas };
}

function sheetsFromWorkbook(buffer) {
  const workbook = XLSX.read(buffer, {
    type: 'buffer',
    cellDates: false,
    cellNF: true,
    cellStyles: true,
    cellFormula: true,
    sheetStubs: true,
  });
  return workbook.SheetNames.map((name) => {
    const ws = workbook.Sheets[name];
    const { rows, links, formulas } = parseWorksheet(ws);
    return { name, rows, links, formulas };
  });
}

/** Return { sheets: [{ name, rows, links, formulas }] } for any supported spreadsheet. */
export async function parseSheet(buffer, ext) {
  const extension = normalizeExt(ext);
  if (['.xlsx', '.xls'].includes(extension)) {
    return { sheets: sheetsFromWorkbook(buffer) };
  }
  if (['.csv', '.tsv'].includes(extension)) {
    const raw = Buffer.isBuffer(buffer) ? buffer.toString('utf8') : String(buffer);
    const text = raw.replace(/^\uFEFF/, '');
    const delimiter = extension === '.tsv' ? '\t' : ',';
    return {
      sheets: [{
        name: 'Sheet1',
        rows: normalizeRows(parseDelimited(text, delimiter)),
        links: {},
        formulas: {},
      }],
    };
  }
  throw new Error(`不支持的表格格式: ${extension || '(无扩展名)'}`);
}

function serializeDelimited(rows, delimiter, eol = '\r\n') {
  return rows.map((row) => row.map((value) => {
    const text = String(value ?? '');
    const needsQuote = /["\r\n]/.test(text) || text.includes(delimiter);
    return needsQuote ? `"${text.replace(/"/g, '""')}"` : text;
  }).join(delimiter)).join(eol);
}

function isSafeExcelNumber(value) {
  if (typeof value !== 'string' || value === '' || value !== value.trim()) return false;
  if (!/^-?(?:0|[1-9]\d*)(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(value)) return false;
  const num = Number(value);
  if (!Number.isFinite(num)) return false;
  // Preserve long IDs / card numbers (>15 significant digits) as text so Excel
  // does not silently truncate precision into scientific notation.
  const digits = value.replace(/[^0-9]/g, '');
  if (digits.length > 15) return false;
  return true;
}

function buildCellXml(addr, rawValue, styleAttr, wasBoolean) {
  const value = String(rawValue ?? '');
  const sPart = styleAttr ? ` s="${styleAttr}"` : '';

  if (value === '') {
    return styleAttr ? `<c r="${addr}"${sPart}/>` : '';
  }
  if (value.startsWith('=') && value.length > 1) {
    const encoded = encodeFormulaForOoxml(value.slice(1));
    return `<c r="${addr}"${sPart}><f>${escapeXml(encoded)}</f></c>`;
  }
  if (isSafeExcelNumber(value)) {
    return `<c r="${addr}"${sPart}><v>${value}</v></c>`;
  }
  if (value === 'TRUE' || value === 'FALSE' || (wasBoolean && /^(true|false)$/i.test(value))) {
    const bit = /^true$/i.test(value) ? '1' : '0';
    return `<c r="${addr}"${sPart} t="b"><v>${bit}</v></c>`;
  }
  return `<c r="${addr}"${sPart} t="inlineStr"><is><t xml:space="preserve">${escapeXml(value)}</t></is></c>`;
}

/**
 * Resolve each sheet name in xl/workbook.xml to its zip path (e.g. xl/worksheets/sheet1.xml).
 */
async function resolveSheetPaths(zip) {
  const map = new Map();
  const wbFile = zip.file('xl/workbook.xml');
  if (!wbFile) return map;
  const wbXml = await wbFile.async('string');

  const rels = new Map();
  const relsFile = zip.file('xl/_rels/workbook.xml.rels');
  if (relsFile) {
    const relsXml = await relsFile.async('string');
    const relRe = /<Relationship\b[^>]*\/?>/gi;
    let rm;
    while ((rm = relRe.exec(relsXml))) {
      const id = attribute(rm[0], 'Id');
      const target = decodeXml(attribute(rm[0], 'Target'));
      if (id && target) rels.set(id, target);
    }
  }

  const sheetRe = /<sheet\b[^>]*\/?>/gi;
  let sm;
  let fallbackIndex = 0;
  while ((sm = sheetRe.exec(wbXml))) {
    fallbackIndex += 1;
    const name = decodeXml(attribute(sm[0], 'name'));
    const rid = attribute(sm[0], 'r:id') || attribute(sm[0], 'id');
    const target = rid ? rels.get(rid) : '';
    let resolved = '';
    if (target) {
      resolved = target.startsWith('/')
        ? target.replace(/^\/+/, '')
        : path.posix.normalize(path.posix.join('xl', target));
    } else {
      resolved = `xl/worksheets/sheet${fallbackIndex}.xml`;
    }
    if (name && zip.file(resolved)) {
      map.set(name, resolved);
    }
  }
  return map;
}

/**
 * If an edited cell is the master of a shared formula (<f t="shared" ref="..." si="k">),
 * materialize all slave cells with that si using SheetJS's already-decoded formulas
 * so slave cells are never orphaned.
 */
function materializeSharedSlaves(sheetXml, sharedIndex, skipAddr, decodedFormulas) {
  const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
  return sheetXml.replace(cellRe, (full, attrs, inner) => {
    if (inner == null) return full;
    const addr = attribute(`<c${attrs}>`, 'r');
    if (!addr || addr.toUpperCase() === skipAddr.toUpperCase()) return full;
    const fMatch = inner.match(/<f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/);
    if (!fMatch) return full;
    const fAttrs = fMatch[1] || '';
    const fType = attribute(`<f${fAttrs}>`, 't');
    const fSi = attribute(`<f${fAttrs}>`, 'si');
    if (fType.toLowerCase() !== 'shared' || fSi !== String(sharedIndex)) return full;
    let pos;
    try {
      pos = XLSX.utils.decode_cell(addr);
    } catch {
      return full;
    }
    const formulaWithEq = decodedFormulas && decodedFormulas[`${pos.r}_${pos.c}`];
    if (!formulaWithEq) return full;
    const styleAttr = attribute(`<c${attrs}>`, 's');
    const sPart = styleAttr ? ` s="${styleAttr}"` : '';
    const encoded = encodeFormulaForOoxml(formulaWithEq.replace(/^=/, ''));
    return `<c r="${addr}"${sPart}><f>${escapeXml(encoded)}</f></c>`;
  });
}

function patchRowXml(rowXml, editsForRow) {
  const rowOpenMatch = rowXml.match(/^<row\b([^>]*?)(?:\/>|>)/);
  if (!rowOpenMatch) return rowXml;
  const rowAttrs = rowOpenMatch[1] || '';
  const isSelfClosing = rowOpenMatch[0].endsWith('/>');
  const rowInner = isSelfClosing
    ? ''
    : rowXml.slice(rowOpenMatch[0].length, rowXml.lastIndexOf('</row>'));

  const editByAddr = new Map();
  for (const ed of editsForRow) {
    editByAddr.set(`${columnName(ed.c)}${ed.r + 1}`.toUpperCase(), ed);
  }

  const cells = [];
  const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
  let cm;
  while ((cm = cellRe.exec(rowInner))) {
    const full = cm[0];
    const attrs = cm[1] || '';
    const inner = cm[2] || '';
    const addr = attribute(`<c${attrs}>`, 'r');
    const key = addr.toUpperCase();
    const col = colIndexFromAddr(addr);

    if (editByAddr.has(key)) {
      const ed = editByAddr.get(key);
      editByAddr.delete(key);
      const styleAttr = attribute(`<c${attrs}>`, 's');
      const wasBoolean = attribute(`<c${attrs}>`, 't').toLowerCase() === 'b';
      const replacement = buildCellXml(addr, ed.value, styleAttr, wasBoolean);
      if (replacement) cells.push({ col, xml: replacement });
      void inner;
    } else {
      cells.push({ col, xml: full });
    }
  }

  // Insert brand-new edited cells in ascending column order
  for (const ed of editByAddr.values()) {
    const addr = `${columnName(ed.c)}${ed.r + 1}`;
    const created = buildCellXml(addr, ed.value, '', false);
    if (created) cells.push({ col: ed.c, xml: created });
  }

  cells.sort((a, b) => a.col - b.col);
  if (cells.length === 0) {
    return `<row${rowAttrs}/>`;
  }
  return `<row${rowAttrs}>${cells.map((item) => item.xml).join('')}</row>`;
}

function updateDimension(sheetXml, editedPositions) {
  if (!editedPositions.length) return sheetXml;
  const dimRe = /<dimension\b[^>]*\bref=(["'])([^"']*)\1[^>]*\/?>/;
  const match = sheetXml.match(dimRe);
  if (!match) return sheetXml;
  let range;
  try {
    range = XLSX.utils.decode_range(match[2]);
  } catch {
    return sheetXml;
  }
  let changed = false;
  for (const { r, c } of editedPositions) {
    if (r < range.s.r) { range.s.r = r; changed = true; }
    if (c < range.s.c) { range.s.c = c; changed = true; }
    if (r > range.e.r) { range.e.r = r; changed = true; }
    if (c > range.e.c) { range.e.c = c; changed = true; }
  }
  if (!changed) return sheetXml;
  const newRef = XLSX.utils.encode_range(range);
  return sheetXml.replace(dimRe, (full) => full.replace(/\bref=(["'])[^"']*\1/, `ref="${newRef}"`));
}

function patchWorksheetXml(sheetXml, editsForSheet, decodedFormulas) {
  // 1. Protect shared-formula groups whenever EITHER a master or a slave cell is edited,
  //    so remaining cells in the shared group are materialized as valid standalone formulas.
  let xml = sheetXml;
  const editedAddrs = new Set(editsForSheet.map((ed) => `${columnName(ed.c)}${ed.r + 1}`.toUpperCase()));
  const sharedToMaterialize = [];
  const scanCellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
  let scm;
  while ((scm = scanCellRe.exec(xml))) {
    if (scm[2] == null) continue;
    const addr = attribute(`<c${scm[1] || ''}>`, 'r').toUpperCase();
    if (!addr || !editedAddrs.has(addr)) continue;
    const fMatch = scm[2].match(/<f\b([^>]*?)(?:\/>|>[\s\S]*?<\/f>)/);
    if (!fMatch) continue;
    const fAttrs = fMatch[1] || '';
    if (attribute(`<f${fAttrs}>`, 't').toLowerCase() === 'shared') {
      const si = attribute(`<f${fAttrs}>`, 'si');
      if (si !== '') sharedToMaterialize.push({ si, addr });
    }
  }
  const seenSi = new Set();
  for (const item of sharedToMaterialize) {
    if (seenSi.has(item.si)) continue;
    seenSi.add(item.si);
    xml = materializeSharedSlaves(xml, item.si, item.addr, decodedFormulas);
  }

  // 2. Group edits by 1-based Excel row number
  const byRow = new Map();
  for (const ed of editsForSheet) {
    const rowNum = ed.r + 1;
    if (!byRow.has(rowNum)) byRow.set(rowNum, []);
    byRow.get(rowNum).push(ed);
  }

  // 3. Locate <sheetData>...</sheetData> or <sheetData/>
  const sdMatch = xml.match(/<sheetData\b([^>]*?)(?:\/>|>([\s\S]*?)<\/sheetData>)/);
  if (!sdMatch) {
    throw new Error('工作表 XML 缺少 <sheetData> 节点');
  }
  const sdAttrs = sdMatch[1] || '';
  const sdInner = sdMatch[2] || '';

  const rows = [];
  const rowRe = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g;
  let rm;
  let seqRow = 0;
  while ((rm = rowRe.exec(sdInner))) {
    const full = rm[0];
    const rAttr = attribute(`<row${rm[1] || ''}>`, 'r');
    const rowNum = rAttr ? Number(rAttr) : (seqRow + 1);
    seqRow = rowNum;
    if (byRow.has(rowNum)) {
      const patched = patchRowXml(full, byRow.get(rowNum));
      byRow.delete(rowNum);
      rows.push({ rowNum, xml: patched });
    } else {
      rows.push({ rowNum, xml: full });
    }
  }

  // Insert brand-new rows for edits beyond existing rows
  for (const [rowNum, rowEdits] of byRow.entries()) {
    const built = patchRowXml(`<row r="${rowNum}"/>`, rowEdits);
    if (built !== `<row r="${rowNum}"/>`) {
      rows.push({ rowNum, xml: built });
    }
  }

  rows.sort((a, b) => a.rowNum - b.rowNum);
  const newSheetData = rows.length
    ? `<sheetData${sdAttrs}>${rows.map((item) => item.xml).join('')}</sheetData>`
    : `<sheetData${sdAttrs}/>`;

  const sdStart = sdMatch.index;
  const sdEnd = sdStart + sdMatch[0].length;
  xml = xml.slice(0, sdStart) + newSheetData + xml.slice(sdEnd);
  xml = updateDimension(xml, editsForSheet);
  return xml;
}

/**
 * Strip stale cached <v> (and cached result type t="...") from formula cells
 * so Excel, WPS, LibreOffice and Apple Numbers all recalculate fresh values on open.
 */
function clearFormulaCachedValues(sheetXml) {
  let hasFormula = false;
  let modified = false;
  // Match self-closing <c .../> separately so an empty styled cell can never swallow the following formula cell.
  const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
  const out = sheetXml.replace(cellRe, (full, attrs, inner) => {
    if (inner == null) return full;
    if (!/<f[\s>/]/.test(inner)) return full;
    hasFormula = true;
    const strippedInner = inner.replace(/<v\b[^>]*>[\s\S]*?<\/v>|<v\b[^>]*\/>/g, '');
    const strippedAttrs = attrs.replace(/\s+\bt\s*=\s*(["'])[^"']*\1/gi, '');
    if (strippedInner !== inner || strippedAttrs !== attrs) {
      modified = true;
      return `<c${strippedAttrs}>${strippedInner}</c>`;
    }
    return full;
  });
  return { xml: out, hasFormula, modified };
}

async function ensureFullCalcOnLoad(zip) {
  const wbFile = zip.file('xl/workbook.xml');
  if (wbFile) {
    let wbXml = await wbFile.async('string');
    if (/<calcPr\b/i.test(wbXml)) {
      wbXml = wbXml.replace(/<calcPr\b([^>]*?)(\/?)>/i, (_full, attrs, slash) => {
        const cleaned = attrs.replace(/\s+\bfullCalcOnLoad\s*=\s*(["'])[^"']*\1/gi, '');
        return `<calcPr${cleaned} fullCalcOnLoad="1"${slash}>`;
      });
    } else if (/<\/workbook>/i.test(wbXml)) {
      wbXml = wbXml.replace(/<\/workbook>/i, '<calcPr fullCalcOnLoad="1"/></workbook>');
    }
    zip.file('xl/workbook.xml', wbXml);
  }

  // Remove stale xl/calcChain.xml and its references so Excel never shows a repair warning
  if (zip.file('xl/calcChain.xml')) {
    zip.remove('xl/calcChain.xml');
  }
  const ctFile = zip.file('[Content_Types].xml');
  if (ctFile) {
    const ctXml = await ctFile.async('string');
    const updatedCt = ctXml.replace(/<Override\b[^>]*PartName=(["'])\/xl\/calcChain\.xml\1[^>]*\/?>/gi, '');
    if (updatedCt !== ctXml) zip.file('[Content_Types].xml', updatedCt);
  }
  const relsFile = zip.file('xl/_rels/workbook.xml.rels');
  if (relsFile) {
    const relsXml = await relsFile.async('string');
    const updatedRels = relsXml.replace(/<Relationship\b[^>]*Target=(["'])[^"']*calcChain\.xml\1[^>]*\/?>/gi, '');
    if (updatedRels !== relsXml) zip.file('xl/_rels/workbook.xml.rels', updatedRels);
  }
}

function collectEffectiveEdits(beforeSheets, input) {
  const beforeByName = new Map((beforeSheets || []).map((s) => [s.name, s]));
  const rawEdits = [];

  if (input && !Array.isArray(input) && Array.isArray(input.edits)) {
    for (const item of input.edits) {
      if (!item) continue;
      const sheetName = String(item.sheet || (beforeSheets[0] && beforeSheets[0].name) || 'Sheet1');
      const r = Number(item.r);
      const c = Number(item.c);
      if (!Number.isInteger(r) || !Number.isInteger(c) || r < 0 || c < 0) continue;
      rawEdits.push({ sheet: sheetName, r, c, value: String(item.value ?? '') });
    }
  } else {
    const nextSheets = Array.isArray(input) ? input : (input && Array.isArray(input.sheets) ? input.sheets : []);
    for (const nextSheet of nextSheets) {
      if (!nextSheet) continue;
      const sheetName = String(nextSheet.name || 'Sheet1');
      const beforeSheet = beforeByName.get(sheetName);
      const beforeRows = (beforeSheet && beforeSheet.rows) || [];
      const afterRows = Array.isArray(nextSheet.rows) ? nextSheet.rows : [];
      const rowCount = Math.max(beforeRows.length, afterRows.length);
      for (let r = 0; r < rowCount; r += 1) {
        const bRow = beforeRows[r] || [];
        const aRow = afterRows[r] || [];
        const colCount = Math.max(bRow.length, aRow.length);
        for (let c = 0; c < colCount; c += 1) {
          const oldVal = String(bRow[c] ?? '');
          const newVal = String(aRow[c] ?? '');
          if (oldVal !== newVal) {
            rawEdits.push({ sheet: sheetName, r, c, value: newVal });
          }
        }
      }
    }
  }

  // Deduplicate by (sheet, r, c) keeping the latest value, and filter out no-op edits
  const dedup = new Map();
  for (const ed of rawEdits) {
    dedup.set(`${ed.sheet}\0${ed.r}\0${ed.c}`, ed);
  }

  const effective = [];
  const diff = [];
  for (const ed of dedup.values()) {
    const beforeSheet = beforeByName.get(ed.sheet);
    const oldFormula = beforeSheet && beforeSheet.formulas && beforeSheet.formulas[`${ed.r}_${ed.c}`];
    const oldDisplay = String((beforeSheet && beforeSheet.rows && beforeSheet.rows[ed.r] && beforeSheet.rows[ed.r][ed.c]) ?? '');
    const oldComparable = oldFormula != null ? oldFormula : oldDisplay;
    if (ed.value === oldComparable) continue;
    // Also skip when a legacy sheets payload echoes back the cached display value of an untouched formula
    if (oldFormula != null && ed.value === oldDisplay && !(input && !Array.isArray(input) && Array.isArray(input.edits))) {
      continue;
    }
    effective.push(ed);
    if (diff.length < 100) {
      diff.push({
        label: `${ed.sheet}!${columnName(ed.c)}${ed.r + 1}`,
        before: oldComparable,
        after: ed.value,
      });
    }
  }
  return { effective, diff };
}

async function patchXlsxLossless(buffer, effectiveEdits, beforeSheets) {
  if (!effectiveEdits.length) return buffer;

  const zip = await JSZip.loadAsync(buffer);
  const sheetPaths = await resolveSheetPaths(zip);
  const beforeByName = new Map((beforeSheets || []).map((s) => [s.name, s]));

  const editsBySheet = new Map();
  for (const ed of effectiveEdits) {
    if (!editsBySheet.has(ed.sheet)) editsBySheet.set(ed.sheet, []);
    editsBySheet.get(ed.sheet).push(ed);
  }

  for (const [sheetName, cellEdits] of editsBySheet.entries()) {
    const sheetPath = sheetPaths.get(sheetName);
    if (!sheetPath || !zip.file(sheetPath)) {
      throw new Error(`找不到工作表「${sheetName}」对应的 XML 文件`);
    }
    const xml = await zip.file(sheetPath).async('string');
    const beforeSheet = beforeByName.get(sheetName);
    const patched = patchWorksheetXml(xml, cellEdits, beforeSheet ? beforeSheet.formulas : null);
    zip.file(sheetPath, patched);
  }

  // Option A: clear stale cached <v> on formula cells across the workbook and set fullCalcOnLoad="1"
  let workbookHasFormula = false;
  for (const sheetPath of new Set(sheetPaths.values())) {
    const file = zip.file(sheetPath);
    if (!file) continue;
    const xml = await file.async('string');
    const res = clearFormulaCachedValues(xml);
    if (res.hasFormula) workbookHasFormula = true;
    if (res.modified) zip.file(sheetPath, res.xml);
  }
  if (workbookHasFormula || effectiveEdits.some((e) => e.value.startsWith('='))) {
    await ensureFullCalcOnLoad(zip);
  }

  return zip.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
}

function parseCellRef(addr) {
  const m = String(addr || '').match(/^([A-Z]+)(\d+)$/i);
  if (!m) return null;
  let col = 0;
  const letters = m[1].toUpperCase();
  for (let i = 0; i < letters.length; i += 1) {
    col = col * 26 + (letters.charCodeAt(i) - 64);
  }
  return { r: Number(m[2]) - 1, c: col - 1 };
}

function compareSortValues(a, b) {
  const sa = String(a ?? '').trim();
  const sb = String(b ?? '').trim();
  if (!sa && !sb) return 0;
  if (!sa) return 1;
  if (!sb) return -1;
  const na = Number(sa.replace(/,/g, ''));
  const nb = Number(sb.replace(/,/g, ''));
  if (Number.isFinite(na) && Number.isFinite(nb) && sa !== '' && sb !== '') {
    return na - nb;
  }
  return sa.localeCompare(sb, 'zh-CN', { numeric: true, sensitivity: 'base' });
}

function rewriteRowCells(rowXml, newRowIdx, colTransform) {
  const newRowNum = newRowIdx + 1;
  const openEnd = rowXml.indexOf('>');
  if (openEnd < 0) return rowXml;
  let openTag = rowXml.slice(0, openEnd + 1);
  if (/\br="[^"]*"/.test(openTag)) {
    openTag = openTag.replace(/\br="[^"]*"/, `r="${newRowNum}"`);
  } else {
    openTag = openTag.replace(/^<row\b/, `<row r="${newRowNum}"`);
  }
  if (openTag.endsWith('/>')) return openTag;
  const closeIdx = rowXml.lastIndexOf('</row>');
  const inner = closeIdx > openEnd ? rowXml.slice(openEnd + 1, closeIdx) : '';
  const cellRe = /<c\b[^>]*\/>|<c\b[^>]*>[\s\S]*?<\/c>/g;
  const cells = [];
  let cm;
  while ((cm = cellRe.exec(inner))) {
    const cellXml = cm[0];
    const refMatch = cellXml.match(/\br="([A-Z]+)(\d+)"/i);
    if (!refMatch) continue;
    const parsed = parseCellRef(refMatch[1] + refMatch[2]);
    if (!parsed) continue;
    const nextCol = colTransform ? colTransform(parsed.c) : parsed.c;
    if (nextCol < 0) continue; // deleted column
    const newAddr = `${columnName(nextCol)}${newRowNum}`;
    const updatedCell = cellXml.replace(/\br="[A-Z]+\d+"/i, `r="${newAddr}"`);
    cells.push({ col: nextCol, xml: updatedCell });
  }
  cells.sort((a, b) => a.col - b.col);
  return `${openTag}${cells.map((c) => c.xml).join('')}</row>`;
}

function applyStructuralOpToSheetXml(sheetXml, op, currentRowsForSort) {
  const sdMatch = sheetXml.match(/<sheetData\b[^>]*>([\s\S]*?)<\/sheetData>|<sheetData\s*\/>/);
  if (!sdMatch) return sheetXml;
  const sdInner = sdMatch[1] || '';
  const rowRe = /<row\b[^>]*\/>|<row\b[^>]*>[\s\S]*?<\/row>/g;
  const rowMap = new Map();
  let maxRow = -1;
  let maxCol = 0;
  let rm;
  while ((rm = rowRe.exec(sdInner))) {
    const rXml = rm[0];
    const rMatch = rXml.match(/\br="(\d+)"/);
    const rIdx = rMatch ? Number(rMatch[1]) - 1 : maxRow + 1;
    rowMap.set(rIdx, rXml);
    if (rIdx > maxRow) maxRow = rIdx;
    const cRe = /\br="([A-Z]+)\d+"/gi;
    let cmm;
    while ((cmm = cRe.exec(rXml))) {
      const p = parseCellRef(`${cmm[1]}1`);
      if (p && p.c > maxCol) maxCol = p.c;
    }
  }

  const nextRowMap = new Map();
  if (op.type === 'insert-rows') {
    const at = Math.max(0, Number(op.index) || 0);
    const count = Math.max(1, Number(op.count) || 1);
    for (const [rIdx, rXml] of rowMap.entries()) {
      const nextR = rIdx >= at ? rIdx + count : rIdx;
      nextRowMap.set(nextR, rewriteRowCells(rXml, nextR, null));
    }
    maxRow = Math.max(maxRow + count, at + count - 1);
  } else if (op.type === 'delete-rows') {
    const at = Math.max(0, Number(op.index) || 0);
    const count = Math.max(1, Number(op.count) || 1);
    for (const [rIdx, rXml] of rowMap.entries()) {
      if (rIdx >= at && rIdx < at + count) continue;
      const nextR = rIdx >= at + count ? rIdx - count : rIdx;
      nextRowMap.set(nextR, rewriteRowCells(rXml, nextR, null));
    }
    maxRow = Math.max(0, maxRow - count);
  } else if (op.type === 'insert-cols') {
    const at = Math.max(0, Number(op.index) || 0);
    const count = Math.max(1, Number(op.count) || 1);
    for (const [rIdx, rXml] of rowMap.entries()) {
      nextRowMap.set(rIdx, rewriteRowCells(rXml, rIdx, (c) => (c >= at ? c + count : c)));
    }
    maxCol = Math.max(maxCol + count, at + count - 1);
  } else if (op.type === 'delete-cols') {
    const at = Math.max(0, Number(op.index) || 0);
    const count = Math.max(1, Number(op.count) || 1);
    for (const [rIdx, rXml] of rowMap.entries()) {
      nextRowMap.set(rIdx, rewriteRowCells(rXml, rIdx, (c) => {
        if (c >= at && c < at + count) return -1;
        return c >= at + count ? c - count : c;
      }));
    }
    maxCol = Math.max(0, maxCol - count);
  } else if (op.type === 'sort-rows') {
    const col = Math.max(0, Number(op.col) || 0);
    const dir = op.dir === 'desc' ? -1 : 1;
    const startRow = op.headerRow === false ? 0 : 1;
    const total = Math.max(maxRow + 1, (currentRowsForSort && currentRowsForSort.length) || 0);
    for (let r = 0; r < startRow; r += 1) {
      if (rowMap.has(r)) nextRowMap.set(r, rowMap.get(r));
    }
    const indices = [];
    for (let r = startRow; r < total; r += 1) indices.push(r);
    indices.sort((ra, rb) => {
      const va = (currentRowsForSort && currentRowsForSort[ra] && currentRowsForSort[ra][col]) ?? '';
      const vb = (currentRowsForSort && currentRowsForSort[rb] && currentRowsForSort[rb][col]) ?? '';
      const cmp = compareSortValues(va, vb);
      return cmp === 0 ? (ra - rb) : cmp * dir;
    });
    indices.forEach((origR, pos) => {
      const nextR = startRow + pos;
      if (rowMap.has(origR)) {
        nextRowMap.set(nextR, rewriteRowCells(rowMap.get(origR), nextR, null));
      }
    });
  } else {
    return sheetXml;
  }

  const orderedRows = [...nextRowMap.entries()]
    .sort((a, b) => a[0] - b[0])
    .map(([, xml]) => xml)
    .join('');

  let updated = sheetXml.replace(sdMatch[0], `<sheetData>${orderedRows}</sheetData>`);
  const dimEnd = `${columnName(Math.max(0, maxCol))}${Math.max(1, maxRow + 1)}`;
  if (/<dimension\b[^>]*\/?>/.test(updated)) {
    updated = updated.replace(/<dimension\b[^>]*\/?>/, `<dimension ref="A1:${dimEnd}"/>`);
  }
  return updated;
}

async function applyWorkbookSheetOp(zip, op) {
  const wbFile = zip.file('xl/workbook.xml');
  const relsFile = zip.file('xl/_rels/workbook.xml.rels');
  const ctFile = zip.file('[Content_Types].xml');
  if (!wbFile || !relsFile || !ctFile) return false;

  let wbXml = await wbFile.async('string');
  let relsXml = await relsFile.async('string');
  let ctXml = await ctFile.async('string');

  if (op.type === 'rename-sheet' && op.from && op.to) {
    const nextName = String(op.to).trim().slice(0, 31).replace(/[\\/*?:[\]]/g, '_');
    if (!nextName) return false;
    const sheetRe = /<sheet\b[^>]*\/?>/gi;
    let changed = false;
    wbXml = wbXml.replace(sheetRe, (tag) => {
      if (decodeXml(attribute(tag, 'name')) === op.from) {
        changed = true;
        return tag.replace(/\bname=(["'])[^"']*\1/, `name="${escapeXml(nextName)}"`);
      }
      return tag;
    });
    if (changed) zip.file('xl/workbook.xml', wbXml);
    return changed;
  }

  if (op.type === 'add-sheet') {
    const sheetName = String(op.name || 'Sheet').trim().slice(0, 31).replace(/[\\/*?:[\]]/g, '_') || 'Sheet';
    let maxSheetNum = 0;
    for (const f of Object.keys(zip.files)) {
      const m = f.match(/^xl\/worksheets\/sheet(\d+)\.xml$/i);
      if (m) maxSheetNum = Math.max(maxSheetNum, Number(m[1]));
    }
    const nextNum = maxSheetNum + 1;
    let maxSheetId = 0;
    let sm;
    const sidRe = /\bsheetId=["'](\d+)["']/gi;
    while ((sm = sidRe.exec(wbXml))) maxSheetId = Math.max(maxSheetId, Number(sm[1]));
    let maxRid = 0;
    const ridRe = /\bId=["']rId(\d+)["']/gi;
    while ((sm = ridRe.exec(relsXml))) maxRid = Math.max(maxRid, Number(sm[1]));

    const newRid = `rId${maxRid + 1}`;
    const newSheetId = maxSheetId + 1;
    const newPath = `xl/worksheets/sheet${nextNum}.xml`;
    zip.file(newPath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1"/><sheetData/></worksheet>`);
    wbXml = wbXml.replace(
      /<\/sheets>/i,
      `<sheet name="${escapeXml(sheetName)}" sheetId="${newSheetId}" r:id="${newRid}"/></sheets>`,
    );
    relsXml = relsXml.replace(
      /<\/Relationships>/i,
      `<Relationship Id="${newRid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${nextNum}.xml"/></Relationships>`,
    );
    const partName = `/${newPath}`;
    if (!ctXml.includes(`PartName="${partName}"`)) {
      ctXml = ctXml.replace(
        /<\/Types>/i,
        `<Override PartName="${partName}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
      );
    }
    zip.file('xl/workbook.xml', wbXml);
    zip.file('xl/_rels/workbook.xml.rels', relsXml);
    zip.file('[Content_Types].xml', ctXml);
    return true;
  }

  if (op.type === 'delete-sheet' && op.name) {
    const tags = wbXml.match(/<sheet\b[^>]*\/?>/gi) || [];
    if (tags.length <= 1) return false;
    const targetTag = tags.find((tag) => decodeXml(attribute(tag, 'name')) === op.name);
    if (!targetTag) return false;
    const rid = attribute(targetTag, 'r:id') || attribute(targetTag, 'id');
    const paths = await resolveSheetPaths(zip);
    const targetPath = paths.get(op.name);
    wbXml = wbXml.replace(targetTag, '');
    if (rid) {
      relsXml = relsXml.replace(new RegExp(`<Relationship\\b[^>]*Id=["']${rid}["'][^>]*\\/>`, 'gi'), '');
    }
    if (targetPath) {
      const partName = `/${targetPath}`.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      ctXml = ctXml.replace(new RegExp(`<Override\\b[^>]*PartName=["']${partName}["'][^>]*\\/>`, 'gi'), '');
      zip.remove(targetPath);
    }
    zip.file('xl/workbook.xml', wbXml);
    zip.file('xl/_rels/workbook.xml.rels', relsXml);
    zip.file('[Content_Types].xml', ctXml);
    return true;
  }

  return false;
}

function applyOpToRowsArray(rows, op) {
  if (op.type === 'insert-rows') {
    const at = Math.max(0, Math.min(rows.length, Number(op.index) || 0));
    const count = Math.max(1, Number(op.count) || 1);
    const cols = rows.reduce((m, r) => Math.max(m, (r || []).length), 1);
    const blanks = Array.from({ length: count }, () => Array(cols).fill(''));
    rows.splice(at, 0, ...blanks);
  } else if (op.type === 'delete-rows') {
    const at = Math.max(0, Number(op.index) || 0);
    const count = Math.max(1, Number(op.count) || 1);
    if (rows.length > 1) rows.splice(at, Math.min(count, rows.length - 1));
  } else if (op.type === 'insert-cols') {
    const at = Math.max(0, Number(op.index) || 0);
    const count = Math.max(1, Number(op.count) || 1);
    const blanks = Array(count).fill('');
    for (const row of rows) {
      while (row.length < at) row.push('');
      row.splice(at, 0, ...blanks);
    }
  } else if (op.type === 'delete-cols') {
    const at = Math.max(0, Number(op.index) || 0);
    const count = Math.max(1, Number(op.count) || 1);
    for (const row of rows) {
      if (row.length > at) row.splice(at, count);
    }
  } else if (op.type === 'sort-rows') {
    const col = Math.max(0, Number(op.col) || 0);
    const dir = op.dir === 'desc' ? -1 : 1;
    const startRow = op.headerRow === false ? 0 : 1;
    const head = rows.slice(0, startRow);
    const body = rows.slice(startRow);
    body.sort((a, b) => compareSortValues(a[col], b[col]) * dir);
    rows.length = 0;
    rows.push(...head, ...body);
  }
}

async function patchXlsxWithOps(buffer, ops, postEdits, beforeSheets) {
  const zip = await JSZip.loadAsync(buffer);
  const diff = [];
  // Keep lightweight in-memory mirror of rows for sort comparisons
  const rowsByName = new Map(
    (beforeSheets || []).map((s) => [s.name, (s.rows || []).map((r) => r.slice())]),
  );

  for (const op of ops || []) {
    if (!op || !op.type) continue;
    if (op.type === 'add-sheet' || op.type === 'rename-sheet' || op.type === 'delete-sheet') {
      const ok = await applyWorkbookSheetOp(zip, op);
      if (ok) {
        if (op.type === 'add-sheet') rowsByName.set(op.name, [['']]);
        if (op.type === 'rename-sheet' && rowsByName.has(op.from)) {
          rowsByName.set(op.to, rowsByName.get(op.from));
          rowsByName.delete(op.from);
        }
        if (op.type === 'delete-sheet') rowsByName.delete(op.name);
        diff.push({ label: `工作表操作: ${op.type}`, before: op.from || op.name || '', after: op.to || op.name || '' });
      }
      continue;
    }
    const sheetPaths = await resolveSheetPaths(zip);
    const sheetName = op.sheet || [...sheetPaths.keys()][0];
    const sheetPath = sheetPaths.get(sheetName);
    if (!sheetPath || !zip.file(sheetPath)) continue;
    const xml = await zip.file(sheetPath).async('string');
    const curRows = rowsByName.get(sheetName) || [];
    const updated = applyStructuralOpToSheetXml(xml, op, curRows);
    zip.file(sheetPath, updated);
    applyOpToRowsArray(curRows, op);
    diff.push({ label: `${sheetName} · ${op.type}`, before: '', after: JSON.stringify(op) });
  }

  // Apply post-op cell edits (in post-op coordinates!)
  if (postEdits && postEdits.length) {
    const sheetPaths = await resolveSheetPaths(zip);
    const editsBySheet = new Map();
    for (const ed of postEdits) {
      if (!ed || !Number.isInteger(Number(ed.r)) || !Number.isInteger(Number(ed.c))) continue;
      const sn = String(ed.sheet || [...sheetPaths.keys()][0] || 'Sheet1');
      if (!editsBySheet.has(sn)) editsBySheet.set(sn, []);
      editsBySheet.get(sn).push({ sheet: sn, r: Number(ed.r), c: Number(ed.c), value: String(ed.value ?? '') });
    }
    for (const [sn, list] of editsBySheet.entries()) {
      const sp = sheetPaths.get(sn);
      if (!sp || !zip.file(sp)) continue;
      const xml = await zip.file(sp).async('string');
      zip.file(sp, patchWorksheetXml(xml, list, null));
      list.slice(0, 50).forEach((ed) => {
        diff.push({ label: `${sn}!${columnName(ed.c)}${ed.r + 1}`, before: '', after: ed.value });
      });
    }
  }

  const finalPaths = await resolveSheetPaths(zip);
  let hasFormula = false;
  for (const sp of new Set(finalPaths.values())) {
    const f = zip.file(sp);
    if (!f) continue;
    const res = clearFormulaCachedValues(await f.async('string'));
    if (res.hasFormula) hasFormula = true;
    if (res.modified) zip.file(sp, res.xml);
  }
  if (hasFormula || (postEdits || []).some((e) => String(e.value || '').startsWith('='))) {
    await ensureFullCalcOnLoad(zip);
  }

  const out = await zip.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
  return { buffer: out, diff };
}

/**
 * Patch a spreadsheet (.xlsx, .csv, .tsv).
 * Accepts `{ edits?: [{ sheet, r, c, value }], ops?: [...], sheets? }` or legacy `sheets` array.
 *
 * @returns {Promise<{buffer:Buffer, diff:Array<{label:string,before:string,after:string}>}>}
 */
export async function patchSheet(buffer, ext, sheetsOrPayload) {
  const extension = normalizeExt(ext);
  if (!isSheetEditable(extension)) {
    throw new Error('该表格格式为只读，无法保存');
  }

  const ops = (!Array.isArray(sheetsOrPayload) && sheetsOrPayload && Array.isArray(sheetsOrPayload.ops))
    ? sheetsOrPayload.ops
    : [];
  const before = await parseSheet(buffer, extension);

  if (ops.length > 0) {
    const rawEdits = (!Array.isArray(sheetsOrPayload) && Array.isArray(sheetsOrPayload.edits))
      ? sheetsOrPayload.edits
      : [];
    if (extension === '.xlsx') {
      return patchXlsxWithOps(buffer, ops, rawEdits, before.sheets);
    }
    // CSV / TSV with structural ops
    const raw = Buffer.isBuffer(buffer) ? buffer.toString('utf8') : String(buffer);
    const hasBom = raw.startsWith('\uFEFF');
    const eol = raw.includes('\r\n') ? '\r\n' : (raw.includes('\n') ? '\n' : '\r\n');
    const delimiter = extension === '.tsv' ? '\t' : ',';
    const rows = (before.sheets[0] ? before.sheets[0].rows : [['']]).map((row) => row.slice());
    for (const op of ops) applyOpToRowsArray(rows, op);
    for (const ed of rawEdits) {
      const r = Number(ed.r), c = Number(ed.c);
      if (!Number.isInteger(r) || !Number.isInteger(c) || r < 0 || c < 0) continue;
      while (rows.length <= r) rows.push([]);
      while (rows[r].length <= c) rows[r].push('');
      rows[r][c] = String(ed.value ?? '');
    }
    const normalized = normalizeRows(rows);
    const text = (hasBom ? '\uFEFF' : '') + serializeDelimited(normalized, delimiter, eol) + eol;
    return { buffer: Buffer.from(text, 'utf8'), diff: ops.map((o) => ({ label: `表格操作: ${o.type}`, before: '', after: '' })) };
  }

  const { effective, diff } = collectEffectiveEdits(before.sheets, sheetsOrPayload);

  if (effective.length === 0) {
    return { buffer: Buffer.isBuffer(buffer) ? buffer : Buffer.from(buffer), diff: [] };
  }

  if (extension === '.xlsx') {
    const patched = await patchXlsxLossless(buffer, effective, before.sheets);
    return { buffer: patched, diff };
  }

  // CSV / TSV: apply incremental edits while preserving original BOM and EOL style
  const raw = Buffer.isBuffer(buffer) ? buffer.toString('utf8') : String(buffer);
  const hasBom = raw.startsWith('\uFEFF');
  const eol = raw.includes('\r\n') ? '\r\n' : (raw.includes('\n') ? '\n' : '\r\n');
  const delimiter = extension === '.tsv' ? '\t' : ',';
  const rows = (before.sheets[0] ? before.sheets[0].rows : [['']]).map((row) => row.slice());
  for (const ed of effective) {
    while (rows.length <= ed.r) rows.push([]);
    while (rows[ed.r].length <= ed.c) rows[ed.r].push('');
    rows[ed.r][ed.c] = ed.value;
  }
  const normalized = normalizeRows(rows);
  const text = (hasBom ? '\uFEFF' : '') + serializeDelimited(normalized, delimiter, eol) + eol;
  return { buffer: Buffer.from(text, 'utf8'), diff };
}

export { normalizeExt, isSheetEditable, parseDelimited, serializeDelimited };
export default { parseSheet, patchSheet, isSheetEditable };
