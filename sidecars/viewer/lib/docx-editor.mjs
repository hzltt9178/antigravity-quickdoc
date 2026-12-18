import JSZip from 'jszip';
import crypto from 'node:crypto';

/**
 * Lossless .docx editing.
 *
 * Strategy: only the text inside <w:t> nodes of an exact <w:p> is replaced.
 * The <w:p> opening tag, <w:pPr>, every <w:rPr>, runs, <w:drawing>, tables,
 * bookmarks, headers/footers and every other zip part are left byte-identical.
 * All other zip entries are copied through JSZip untouched.
 */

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

/** Single-pass, nesting-aware element range finder. */
function findElementRanges(xml, tag) {
  const opener = `<${tag}`;
  const close = `</${tag}>`;
  const tokenRe = new RegExp(`<${tag}(?=[\\s/>])|</${tag}>`, 'g');
  const ranges = [];
  let depth = 0;
  let start = -1;
  let match;

  while ((match = tokenRe.exec(xml))) {
    if (match[0] === close) {
      if (depth > 0) {
        depth -= 1;
        if (depth === 0) {
          ranges.push({ start, end: match.index + close.length });
          start = -1;
        }
      }
      continue;
    }

    if (depth === 0) start = match.index;
    const gt = xml.indexOf('>', match.index);
    if (gt === -1) break;
    const selfClosing = /\/\s*$/.test(xml.slice(match.index, gt + 1));
    if (!selfClosing) depth += 1;
    if (gt + 1 > tokenRe.lastIndex) tokenRe.lastIndex = gt + 1;
    void opener;
  }

  return ranges;
}

function paragraphText(paragraphXml) {
  const parts = [];
  const re = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>|<w:tab\s*\/>|<w:br\s*\/>|<w:cr\s*\/>/g;
  let match;
  while ((match = re.exec(paragraphXml))) {
    if (match[1] !== undefined) {
      parts.push(decodeXml(match[1]));
    } else if (/^<w:tab/.test(match[0])) {
      parts.push('\t');
    } else {
      parts.push('\n');
    }
  }
  return parts.join('');
}

function headingLevel(paragraphXml) {
  const styleMatch = paragraphXml.match(/<w:pStyle\b[^>]*\bw:val\s*=\s*(["'])([^"']*)\1/);
  const outlineMatch = paragraphXml.match(/<w:outlineLvl\b[^>]*\bw:val\s*=\s*(["'])([^"']*)\1/);
  const style = styleMatch ? styleMatch[2].trim() : '';
  const lower = style.toLowerCase();

  let match = lower.match(/^heading\s*([1-9])$/);
  if (!match) match = lower.match(/^h([1-9])$/);
  if (!match) match = lower.match(/^([1-9])$/);
  if (match) return Number(match[1]);
  if (/^(title|subtitle)$/.test(lower)) return 1;

  if (outlineMatch) {
    const level = Number(outlineMatch[2]);
    if (Number.isFinite(level) && level >= 0 && level <= 8) return level + 1;
  }
  return 0;
}

function inspectDocument(xml) {
  const paragraphs = findElementRanges(xml, 'w:p');
  const cells = findElementRanges(xml, 'w:tc');
  let cellCursor = 0;

  return paragraphs.map((range, index) => {
    const fragment = xml.slice(range.start, range.end);
    while (cellCursor < cells.length && cells[cellCursor].end <= range.start) cellCursor += 1;
    const inCell = cells.some(
      (cell, i) => i >= cellCursor && cell.start <= range.start && range.end <= cell.end,
    );
    const level = headingLevel(fragment);
    const text = paragraphText(fragment);
    return {
      id: `p${index}`,
      index,
      start: range.start,
      end: range.end,
      type: level > 0 ? 'heading' : inCell ? 'table-cell' : 'paragraph',
      level,
      text,
      fingerprint: crypto.createHash('sha256').update(text).digest('hex').slice(0, 16),
    };
  });
}

function blockLabel(block) {
  if (block.type === 'heading') return `标题「${block.text.trim().slice(0, 30)}」`;
  if (block.type === 'table-cell') return `表格单元格 #${block.index + 1}`;
  return `段落 #${block.index + 1}`;
}

/** Ensure a <w:t ...> opening tag keeps leading/trailing whitespace. */
function ensurePreserve(openTag) {
  if (/xml:space\s*=/i.test(openTag)) {
    return openTag.replace(/xml:space\s*=\s*(["'])[^"']*\1/i, 'xml:space="preserve"');
  }
  return openTag.replace(/\s*\/?>$/, (suffix) => ` xml:space="preserve"${suffix}`);
}

function buildDocxTextBody(openTag, rawText) {
  const lines = String(rawText).replace(/\r\n?/g, '\n').split('\n');
  return lines
    .map((line) => line
      .split('\t')
      .map((seg) => `${openTag}${escapeXml(seg)}</w:t>`)
      .join('<w:tab/>'))
    .join('<w:br/>');
}

function patchParagraph(paragraphXml, rawText) {
  const tokenRe = /(<w:t(?:\s[^>]*)?>)([\s\S]*?)(<\/w:t>)|<w:br(?:\s[^>]*)?\/>|<w:cr\s*\/>|<w:tab\s*\/>/g;
  let output = '';
  let cursor = 0;
  let match;
  let first = true;

  while ((match = tokenRe.exec(paragraphXml))) {
    output += paragraphXml.slice(cursor, match.index);
    if (match[1] !== undefined) {
      if (first) {
        const openTag = ensurePreserve(match[1]);
        output += buildDocxTextBody(openTag, rawText);
        first = false;
      } else {
        // Keep the run and its rPr, just empty its text.
        output += `${match[1]}${match[3]}`;
      }
    } else if (/\bw:type\s*=\s*(["'])(?:page|column)\1/i.test(match[0])) {
      // Preserve explicit page/column breaks untouched.
      output += match[0];
    }
    // Otherwise drop old inline <w:br/>, <w:cr/>, <w:tab/> so they do not duplicate
    // after rawText's newlines/tabs have been emitted into the first run.
    cursor = match.index + match[0].length;
  }
  output += paragraphXml.slice(cursor);

  if (first) {
    // Paragraph had no text node (e.g. image-only). Insert a run while keeping
    // the first available rPr so formatting stays consistent.
    const rPrMatch = paragraphXml.match(/<w:rPr>[\s\S]*?<\/w:rPr>/);
    const rPr = rPrMatch ? rPrMatch[0] : '';
    const body = buildDocxTextBody('<w:t xml:space="preserve">', rawText);
    const run = `<w:r>${rPr}${body}</w:r>`;
    if (/\/>$/.test(output.trimEnd())) {
      output = output.replace(/\/>$/, `>${run}</w:p>`);
    } else {
      output = /<\/w:p>\s*$/.test(output)
        ? output.replace(/<\/w:p>\s*$/, `${run}</w:p>`)
        : output + run;
    }
  }

  return output;
}

function isTocLikeParagraph(text) {
  const t = String(text || '').trim();
  if (!t) return false;
  if (/^(目\s*录|contents|table of contents)$/i.test(t)) return true;
  // Exclude plain-text TOC entries ending with dot leaders, tabs, or 3+ spaces plus a page number
  if (/(?:[\.·…\-_\u2026]{2,}|[\t\u2002\u2003]+|\s{3,})\s*(?:[IVXLCDMivxlcdm]+|\d{1,4})\s*$/.test(t)) return true;
  return false;
}

function inferHeadingLevel(text) {
  const t = String(text || '').trim();
  if (!t || t.length > 55 || /[。；;]$/.test(t) || isTocLikeParagraph(t)) return 0;
  if (/^(摘要|摘\s*要|Abstract|引言|结语|结论|参考文献|致谢|附录)$/i.test(t)) return 1;
  if (/^第[一二三四五六七八九十百\d]+[章节部分]\s*\S*/.test(t)) return 1;
  if (/^[一二三四五六七八九十]+、\s*\S/.test(t)) return 1;
  if (/^\d+\.\d+\.\d+\s+\S/.test(t)) return 3;
  if (/^\d+\.\d+\s+\S/.test(t)) return 2;
  if (/^\d+[\.、]\s+\S/.test(t) || /^\d+\s+[\u4e00-\u9fa5A-Za-z]/.test(t)) return 1;
  if (/^[（(][一二三四五六七八九十]+[)）]\s*\S/.test(t)) return 2;
  return 0;
}

/** Parse block list and outline from a .docx buffer. */
export async function parseDocx(buffer) {
  const zip = await JSZip.loadAsync(buffer);
  const file = zip.file('word/document.xml');
  if (!file) throw new Error('docx 缺少 word/document.xml');

  const xml = await file.async('string');
  const paragraphs = inspectDocument(xml);
  const blocks = paragraphs.map(({ id, type, level, text, fingerprint }) => ({
    id, type, level, text, fingerprint,
  }));
  let outline = paragraphs
    .filter((block) => block.type === 'heading' && block.text.trim())
    .map(({ id, level, text }) => ({ id, level, text }));

  // Fallback for Chinese / academic .docx files styled without built-in Heading styles
  if (outline.length === 0) {
    outline = paragraphs
      .filter((block) => block.type === 'paragraph')
      .map((block) => ({ id: block.id, level: inferHeadingLevel(block.text), text: block.text.trim() }))
      .filter((item) => item.level > 0);
  }

  return { blocks, outline };
}

/**
 * Patch exact <w:p> nodes.
 * @param {Buffer} buffer original docx bytes
 * @param {Array<{id:string, text:string}>} edits
 * @returns {Promise<{buffer:Buffer, diff:Array<{label:string,before:string,after:string}>}>}
 */
export async function patchDocx(buffer, edits = []) {
  const zip = await JSZip.loadAsync(buffer);
  const file = zip.file('word/document.xml');
  if (!file) throw new Error('docx 缺少 word/document.xml');

  const xml = await file.async('string');
  const paragraphs = inspectDocument(xml);
  const editMap = new Map();
  for (const edit of edits || []) {
    if (edit && edit.id != null) editMap.set(String(edit.id), String(edit.text ?? ''));
  }

  // Skip no-op edits so untouched / unchanged multi-run formatting stays byte-identical.
  const changed = paragraphs.filter(
    (block) => editMap.has(block.id) && block.text !== editMap.get(block.id),
  );
  if (changed.length === 0) {
    return { buffer: Buffer.isBuffer(buffer) ? buffer : Buffer.from(buffer), diff: [] };
  }

  // Apply from the end so all recorded offsets stay valid.
  const targets = [...changed].sort((a, b) => b.start - a.start);
  let patched = xml;
  for (const block of targets) {
    const replacement = patchParagraph(xml.slice(block.start, block.end), editMap.get(block.id));
    patched = patched.slice(0, block.start) + replacement + patched.slice(block.end);
  }

  const diff = changed.map((block) => ({
    label: blockLabel(block),
    before: block.text,
    after: editMap.get(block.id),
  }));

  zip.file('word/document.xml', patched);
  const output = await zip.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
  return { buffer: output, diff };
}

export default { parseDocx, patchDocx };
