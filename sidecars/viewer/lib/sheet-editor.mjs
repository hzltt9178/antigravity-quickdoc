import XLSX from 'xlsx';

/**
 * Spreadsheet parsing / editing for .xlsx, .csv, .tsv and .xls.
 * SheetJS handles the binary formats; delimited text uses an RFC 4180 parser.
 */

function normalizeExt(ext) {
  return String(ext || '').toLowerCase();
}

function isSheetEditable(ext) {
  return ['.xlsx', '.csv', '.tsv'].includes(normalizeExt(ext));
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
  let width = 0;
  for (const row of matrix) width = Math.max(width, row.length);
  return matrix.map((row) => {
    const padded = row.slice();
    while (padded.length < width) padded.push('');
    return padded;
  });
}

function sheetsFromWorkbook(buffer) {
  const workbook = XLSX.read(buffer, {
    type: 'buffer',
    cellDates: false,
    cellNF: true,
    cellStyles: true,
  });
  return workbook.SheetNames.map((name) => {
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets[name], {
      header: 1,
      defval: '',
      raw: false,
      blankrows: true,
    });
    return { name, rows: normalizeRows(rows) };
  });
}

/** Return [{ name, rows: string[][] }] for any supported spreadsheet. */
export async function parseSheet(buffer, ext) {
  const extension = normalizeExt(ext);
  if (['.xlsx', '.xls'].includes(extension)) {
    return { sheets: sheetsFromWorkbook(buffer) };
  }
  if (['.csv', '.tsv'].includes(extension)) {
    const raw = Buffer.isBuffer(buffer) ? buffer.toString('utf8') : String(buffer);
    const text = raw.replace(/^\uFEFF/, '');
    const delimiter = extension === '.tsv' ? '\t' : ',';
    return { sheets: [{ name: 'Sheet1', rows: normalizeRows(parseDelimited(text, delimiter)) }] };
  }
  throw new Error(`不支持的表格格式: ${extension || '(无扩展名)'}`);
}

function serializeDelimited(rows, delimiter) {
  return rows.map((row) => row.map((value) => {
    const text = String(value ?? '');
    const needsQuote = /["\r\n]/.test(text) || text.includes(delimiter);
    return needsQuote ? `"${text.replace(/"/g, '""')}"` : text;
  }).join(delimiter)).join('\r\n');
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

function diffSheets(oldSheets, newSheets, limit = 100) {
  const diff = [];
  const oldByName = new Map((oldSheets || []).map((sheet) => [sheet.name, sheet.rows || []]));

  for (const sheet of newSheets || []) {
    const before = oldByName.get(sheet.name) || [];
    const after = sheet.rows || [];
    const rowCount = Math.max(before.length, after.length);
    for (let r = 0; r < rowCount; r += 1) {
      const beforeRow = before[r] || [];
      const afterRow = after[r] || [];
      const colCount = Math.max(beforeRow.length, afterRow.length);
      for (let c = 0; c < colCount; c += 1) {
        const oldValue = String(beforeRow[c] ?? '');
        const newValue = String(afterRow[c] ?? '');
        if (oldValue !== newValue) {
          diff.push({
            label: `${sheet.name}!${columnName(c)}${r + 1}`,
            before: oldValue,
            after: newValue,
          });
        }
        if (diff.length >= limit) return diff;
      }
    }
  }
  return diff;
}

function patchXlsx(buffer, sheets) {
  const workbook = XLSX.read(buffer, {
    type: 'buffer',
    cellDates: false,
    cellNF: true,
    cellStyles: true,
  });

  for (const sheet of sheets || []) {
    const name = String(sheet.name || 'Sheet1');
    let worksheet = workbook.Sheets[name];
    if (!worksheet) {
      worksheet = XLSX.utils.aoa_to_sheet([]);
      XLSX.utils.book_append_sheet(workbook, worksheet, name);
    }

    const rows = normalizeRows(sheet.rows);
    let maxCols = 0;
    rows.forEach((row, rowIndex) => {
      maxCols = Math.max(maxCols, row.length);
      row.forEach((value, col) => {
        const address = XLSX.utils.encode_cell({ r: rowIndex, c: col });
        const existing = worksheet[address];
        if (existing) {
          existing.t = 's';
          existing.v = value;
          delete existing.f;
        } else {
          worksheet[address] = { t: 's', v: value };
        }
      });
    });

    // Drop cells outside the new rectangle.
    const oldRange = XLSX.utils.decode_range(worksheet['!ref'] || 'A1');
    for (let r = 0; r <= oldRange.e.r; r += 1) {
      for (let c = 0; c <= oldRange.e.c; c += 1) {
        if (r < rows.length && c < (rows[r] || []).length) continue;
        delete worksheet[XLSX.utils.encode_cell({ r, c })];
      }
    }
    worksheet['!ref'] = XLSX.utils.encode_range({
      s: { r: 0, c: 0 },
      e: { r: Math.max(0, rows.length - 1), c: Math.max(0, maxCols - 1) },
    });
  }

  return XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx', compression: true });
}

/**
 * @returns {Promise<{buffer:Buffer, diff:Array<{label:string,before:string,after:string}>}>}
 */
export async function patchSheet(buffer, ext, sheets) {
  const extension = normalizeExt(ext);
  if (!isSheetEditable(extension)) {
    throw new Error('该表格格式为只读，无法保存');
  }

  const before = await parseSheet(buffer, extension);
  const diff = diffSheets(before.sheets, sheets);

  if (extension === '.xlsx') {
    return { buffer: patchXlsx(buffer, sheets), diff };
  }

  const rows = normalizeRows((sheets && sheets[0] && sheets[0].rows) || []);
  const delimiter = extension === '.tsv' ? '\t' : ',';
  const text = serializeDelimited(rows, delimiter) + '\r\n';
  return { buffer: Buffer.from(text, 'utf8'), diff };
}

export { normalizeExt, isSheetEditable, parseDelimited, serializeDelimited };
export default { parseSheet, patchSheet, isSheetEditable };
