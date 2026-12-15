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

/**
 * Patch a spreadsheet (.xlsx, .csv, .tsv).
 * Accepts either `{ edits: [{ sheet, r, c, value }], sheets? }` (preferred incremental mode)
 * or a legacy `sheets` array `[{ name, rows }]`.
 *
 * @returns {Promise<{buffer:Buffer, diff:Array<{label:string,before:string,after:string}>}>}
 */
export async function patchSheet(buffer, ext, sheetsOrPayload) {
  const extension = normalizeExt(ext);
  if (!isSheetEditable(extension)) {
    throw new Error('该表格格式为只读，无法保存');
  }

  const before = await parseSheet(buffer, extension);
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
