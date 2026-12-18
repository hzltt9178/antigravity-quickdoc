import JSZip from 'jszip';
import path from 'node:path';

/**
 * Lossless .pptx editing.
 *
 * Slides and notes are patched by replacing only the contents of <a:t> nodes
 * inside an exact <a:p>. Shapes, tables, layouts, media, relationships and all
 * untouched zip entries are preserved byte-for-byte by JSZip.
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

function findElementRanges(xml, tag) {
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
  }
  return ranges;
}

function textOf(fragment) {
  const parts = [];
  const re = /<a:t(?:\s[^>]*)?>([\s\S]*?)<\/a:t>|<a:br\b[^>]*>[\s\S]*?<\/a:br>|<a:br\b[^>]*\/>|<a:tab\s*\/>/g;
  let match;
  while ((match = re.exec(fragment))) {
    if (match[1] !== undefined) parts.push(decodeXml(match[1]));
    else if (/^<a:tab/i.test(match[0])) parts.push('\t');
    else parts.push('\n');
  }
  return parts.join('');
}

function attribute(tag, name) {
  const match = tag.match(new RegExp(`\\b${name}\\s*=\\s*(["'])([^"']*)\\1`, 'i'));
  return match ? match[2] : '';
}

function slideNumber(name) {
  const match = String(name).match(/slide(\d+)\.xml$/i);
  return match ? Number(match[1]) : 0;
}

function notesInfo(notesXml) {
  const shapes = findElementRanges(notesXml, 'p:sp');
  for (const shape of shapes) {
    const fragment = notesXml.slice(shape.start, shape.end);
    const phMatch = fragment.match(/<p:ph\b[^>]*>/i);
    if (!phMatch) continue;
    const type = attribute(phMatch[0], 'type').toLowerCase();
    if (type !== 'body' && type !== 'notes') continue;

    const paragraphs = findElementRanges(fragment, 'a:p');
    if (!paragraphs.length) continue;
    return {
      text: paragraphs.map((p) => textOf(fragment.slice(p.start, p.end))).join('\n'),
      ranges: paragraphs.map((p) => ({
        start: shape.start + p.start,
        end: shape.start + p.end,
      })),
    };
  }

  // Fallback: use every paragraph in the notes slide.
  const paragraphs = findElementRanges(notesXml, 'a:p');
  return {
    text: paragraphs.map((p) => textOf(notesXml.slice(p.start, p.end))).join('\n'),
    ranges: paragraphs,
  };
}

async function resolveNotesFile(zip, slideNumberValue) {
  const relName = `ppt/slides/_rels/slide${slideNumberValue}.xml.rels`;
  const relFile = zip.file(relName);
  if (relFile) {
    try {
      const relXml = await relFile.async('string');
      const relRe = /<Relationship\b[^>]*\/?>/gi;
      let match;
      while ((match = relRe.exec(relXml))) {
        const type = attribute(match[0], 'Type');
        if (!/\/notesSlide$/i.test(type)) continue;
        const target = attribute(match[0], 'Target');
        if (!target) continue;
        const resolved = path.posix.normalize(path.posix.join('ppt/slides', target));
        if (zip.file(resolved)) return resolved;
      }
    } catch {
      /* fall through to conventional name */
    }
  }
  const conventional = `ppt/notesSlides/notesSlide${slideNumberValue}.xml`;
  return zip.file(conventional) ? conventional : null;
}

function ensurePreserve(openTag) {
  if (/xml:space\s*=/i.test(openTag)) {
    return openTag.replace(/xml:space\s*=\s*(["'])[^"']*\1/i, 'xml:space="preserve"');
  }
  return openTag.replace(/\s*\/?>$/, (suffix) => ` xml:space="preserve"${suffix}`);
}

function buildPptRuns(rPr, openTag, rawText) {
  const lines = String(rawText).replace(/\r\n?/g, '\n').split('\n');
  // In DrawingML (CT_TextParagraph), <a:br/> must be a sibling of <a:r> inside <a:p>, never inside <a:r>.
  return lines
    .map((line) => `<a:r>${rPr}${openTag}${escapeXml(line)}</a:t></a:r>`)
    .join('<a:br/>');
}

function patchParagraph(fragment, rawText) {
  const tokenRe = /<a:r\b[^>]*>[\s\S]*?<\/a:r>|<a:br\b[^>]*>[\s\S]*?<\/a:br>|<a:br\b[^>]*\/>|<a:tab\s*\/>/g;
  let output = '';
  let cursor = 0;
  let match;
  let first = true;

  while ((match = tokenRe.exec(fragment))) {
    output += fragment.slice(cursor, match.index);
    const tok = match[0];
    if (/^<a:r\b/.test(tok)) {
      const tMatch = tok.match(/(<a:t(?:\s[^>]*)?>)([\s\S]*?)(<\/a:t>)/);
      if (tMatch) {
        if (first) {
          const rPrMatch = tok.match(/<a:rPr\b[^>]*>[\s\S]*?<\/a:rPr>|<a:rPr\b[^>]*\/>/);
          const rPr = rPrMatch ? rPrMatch[0] : '';
          const openTag = ensurePreserve(tMatch[1]);
          output += buildPptRuns(rPr, openTag, rawText);
          first = false;
        } else {
          // Keep subsequent runs' structure/rPr, empty their text node.
          output += tok.replace(/(<a:t(?:\s[^>]*)?>)[\s\S]*?(<\/a:t>)/, '$1$2');
        }
      } else {
        output += tok;
      }
    }
    // Old <a:br/> elements are dropped because new lines are emitted as valid sibling <a:br/> elements.
    cursor = match.index + tok.length;
  }
  output += fragment.slice(cursor);

  if (first) {
    const rPrMatch = fragment.match(/<a:rPr\b[^>]*>[\s\S]*?<\/a:rPr>|<a:rPr\b[^>]*\/>/);
    const rPr = rPrMatch ? rPrMatch[0] : '<a:rPr lang="en-US" dirty="0"/>';
    const runs = buildPptRuns(rPr, '<a:t xml:space="preserve">', rawText);
    if (/<a:endParaRPr\b/.test(output)) {
      output = output.replace(/<a:endParaRPr\b/, `${runs}<a:endParaRPr`);
    } else if (/<\/a:p>\s*$/.test(output)) {
      output = output.replace(/<\/a:p>\s*$/, `${runs}</a:p>`);
    } else {
      output += runs;
    }
  }
  return output;
}

async function readSlideRels(zip, slideNumberValue) {
  const map = new Map();
  const relName = `ppt/slides/_rels/slide${slideNumberValue}.xml.rels`;
  const relFile = zip.file(relName);
  if (!relFile) return map;
  try {
    const relXml = await relFile.async('string');
    const relRe = /<Relationship\b[^>]*\/?>/gi;
    let match;
    while ((match = relRe.exec(relXml))) {
      const id = attribute(match[0], 'Id');
      const target = decodeXml(attribute(match[0], 'Target'));
      const type = attribute(match[0], 'Type');
      const targetMode = attribute(match[0], 'TargetMode');
      if (id && target) map.set(id, { target, type, targetMode });
    }
  } catch { /* ignore malformed rels */ }
  return map;
}

function extractParagraphLinks(fragment, relMap, currentSlideIdx, totalSlides, slideOrderMap, currentSlideDir) {
  const links = [];
  const seen = new Set();
  const runs = findElementRanges(fragment, 'a:r');
  const resolveTargetSlideIndex = (targetStr) => {
    const clean = String(targetStr || '').split('#')[0].trim();
    if (!clean) return null;
    if (slideOrderMap) {
      const normPath = path.posix.normalize(path.posix.join(currentSlideDir || 'ppt/slides', clean));
      if (slideOrderMap.has(normPath)) return slideOrderMap.get(normPath);
      const base = path.posix.basename(clean).toLowerCase();
      if (slideOrderMap.has(base)) return slideOrderMap.get(base);
    }
    const sm = clean.match(/slide(\d+)\.xml/i);
    if (sm) return Math.max(0, Number(sm[1]) - 1);
    return null;
  };
  const inspectChunk = (chunk, label) => {
    const hlRe = /<a:hlinkClick\b[^>]*\/?>/gi;
    let m;
    while ((m = hlRe.exec(chunk))) {
      const tag = m[0];
      const rid = attribute(tag, 'r:id') || attribute(tag, 'id');
      const action = decodeXml(attribute(tag, 'action'));
      const tooltip = decodeXml(attribute(tag, 'tooltip'));
      const rel = rid ? relMap.get(rid) : null;
      let link = null;
      if (action && /^ppaction:\/\/hlinkshowjump/i.test(action)) {
        const jm = action.match(/jump=([a-z]+)/i);
        const kind = jm ? jm[1].toLowerCase() : '';
        let slideIndex = null;
        if (kind === 'firstslide') slideIndex = 0;
        else if (kind === 'lastslide') slideIndex = Math.max(0, totalSlides - 1);
        else if (kind === 'nextslide') slideIndex = Math.min(Math.max(0, totalSlides - 1), currentSlideIdx + 1);
        else if (kind === 'previousslide') slideIndex = Math.max(0, currentSlideIdx - 1);
        if (slideIndex !== null) {
          link = { text: label, slideIndex, tooltip, source: 'native' };
        }
      }
      if (!link && rel && rel.target) {
        if (/^External$/i.test(rel.targetMode) || /^(https?|mailto):/i.test(rel.target)) {
          link = { text: label, href: rel.target, tooltip, source: 'native' };
        } else if (/slide\d+\.xml/i.test(rel.target)) {
          const mappedIdx = resolveTargetSlideIndex(rel.target);
          if (mappedIdx !== null && mappedIdx >= 0 && mappedIdx < totalSlides) {
            link = { text: label, slideIndex: mappedIdx, tooltip, source: 'native' };
          } else {
            link = { text: label, slideIndex: mappedIdx ?? 0, tooltip, source: 'native' };
          }
        } else {
          link = { text: label, href: rel.target, tooltip, source: 'native' };
        }
      }
      if (link) {
        const key = `${link.text}|${link.href || ''}|${link.slideIndex ?? ''}`;
        if (!seen.has(key)) {
          seen.add(key);
          links.push(link);
        }
      }
    }
  };
  for (const r of runs) {
    const chunk = fragment.slice(r.start, r.end);
    const lbl = textOf(chunk).trim();
    if (!lbl) continue;
    inspectChunk(chunk, lbl);
  }
  if (!links.length) {
    inspectChunk(fragment, textOf(fragment).trim());
  }
  return links;
}

async function resolveOrderedSlideNames(zip) {
  const allSlideSet = new Set(
    Object.keys(zip.files).filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name)),
  );
  const ordered = [];
  const presFile = zip.file('ppt/presentation.xml');
  const presRelsFile = zip.file('ppt/_rels/presentation.xml.rels');
  if (presFile && presRelsFile) {
    try {
      const [presXml, relsXml] = await Promise.all([
        presFile.async('string'),
        presRelsFile.async('string'),
      ]);
      const relTargetById = new Map();
      const relRe = /<Relationship\b[^>]*\/?>/gi;
      let rm;
      while ((rm = relRe.exec(relsXml))) {
        const id = attribute(rm[0], 'Id');
        const target = decodeXml(attribute(rm[0], 'Target'));
        if (id && target) {
          const resolved = path.posix.normalize(path.posix.join('ppt', target.replace(/^\/+/, '')));
          relTargetById.set(id, resolved);
        }
      }
      const sldLstMatch = presXml.match(/<p:sldIdLst\b[^>]*>([\s\S]*?)<\/p:sldIdLst>/i);
      const sldScope = sldLstMatch ? sldLstMatch[1] : presXml;
      const sldRe = /<p:sldId\b[^>]*\/?>/gi;
      let sm;
      while ((sm = sldRe.exec(sldScope))) {
        const rid = attribute(sm[0], 'r:id') || attribute(sm[0], 'id');
        const targetPath = rid ? relTargetById.get(rid) : null;
        if (targetPath && allSlideSet.has(targetPath) && !ordered.includes(targetPath)) {
          ordered.push(targetPath);
        }
      }
    } catch {
      /* fall back to numeric order */
    }
  }
  const remaining = [...allSlideSet]
    .filter((name) => !ordered.includes(name))
    .sort((a, b) => slideNumber(a) - slideNumber(b));
  return [...ordered, ...remaining];
}

/** Parse slide shapes, tables and speaker notes. */
export async function parsePptx(buffer) {
  const zip = await JSZip.loadAsync(buffer);
  const slideNames = await resolveOrderedSlideNames(zip);
  const slideOrderMap = new Map();
  slideNames.forEach((name, idx) => {
    slideOrderMap.set(name, idx);
    slideOrderMap.set(path.posix.basename(name).toLowerCase(), idx);
  });

  const slides = [];
  const totalSlides = slideNames.length;
  for (let si = 0; si < slideNames.length; si += 1) {
    const name = slideNames[si];
    const number = slideNumber(name);
    const file = zip.file(name);
    if (!file) continue;
    const xml = await file.async('string');
    const relMap = await readSlideRels(zip, number);
    const paragraphs = findElementRanges(xml, 'a:p');
    const cells = findElementRanges(xml, 'a:tc');
    const slideDir = path.posix.dirname(name);

    const items = paragraphs.map((range, index) => {
      const fragment = xml.slice(range.start, range.end);
      const inCell = cells.some((cell) => cell.start <= range.start && range.end <= cell.end);
      const links = extractParagraphLinks(fragment, relMap, si, totalSlides, slideOrderMap, slideDir);
      const item = {
        id: `s${number}_p${index}`,
        type: inCell ? 'table-cell' : 'text',
        text: textOf(fragment),
      };
      if (links.length) item.links = links;
      return item;
    });

    const notesFile = await resolveNotesFile(zip, number);
    let notes = '';
    let notesId = null;
    if (notesFile) {
      const notesXml = await zip.file(notesFile).async('string');
      const info = notesInfo(notesXml);
      notes = info.text;
      notesId = `n${number}_p0`;
    }

    const firstText = items.find((item) => item.text.trim());
    slides.push({
      index: number,
      title: firstText ? firstText.text.trim().slice(0, 120) : '',
      items,
      notes,
      notesId,
    });
  }

  return { slides };
}

/**
 * Patch exact <a:p> nodes in slides and notes.
 * @param {Array<{id:string, text:string}>} edits slide text edits
 * @param {Array<{slideIndex:number, text:string}>} noteEdits speaker-note edits
 */
export async function patchPptx(buffer, edits = [], noteEdits = []) {
  const zip = await JSZip.loadAsync(buffer);
  const slideNames = Object.keys(zip.files)
    .filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name));
  const slideByNumber = new Map(slideNames.map((name) => [slideNumber(name), name]));

  const diff = [];
  const changedFiles = new Map();

  // ---- slide text ----
  const bySlide = new Map();
  for (const edit of edits || []) {
    if (!edit || edit.id == null) continue;
    const match = String(edit.id).match(/^s(\d+)_p(\d+)$/);
    if (!match) continue;
    const number = Number(match[1]);
    const pIndex = Number(match[2]);
    if (!bySlide.has(number)) bySlide.set(number, new Map());
    bySlide.get(number).set(pIndex, String(edit.text ?? ''));
  }

  for (const [number, editMap] of bySlide) {
    const name = slideByNumber.get(number);
    if (!name) continue;
    const xml = changedFiles.get(name) || await zip.file(name).async('string');
    const paragraphs = findElementRanges(xml, 'a:p');
    let patched = xml;

    const targets = paragraphs
      .map((range, index) => ({ range, index }))
      .filter(({ index }) => editMap.has(index))
      .sort((a, b) => b.range.start - a.range.start);

    let slideChanged = false;
    for (const { range, index } of targets) {
      const before = textOf(xml.slice(range.start, range.end));
      const after = editMap.get(index);
      if (before === after) continue;
      const replacement = patchParagraph(xml.slice(range.start, range.end), after);
      patched = patched.slice(0, range.start) + replacement + patched.slice(range.end);
      slideChanged = true;
      diff.push({
        label: `幻灯片 ${number} · 文本 #${index + 1}`,
        before,
        after,
      });
    }
    if (slideChanged) changedFiles.set(name, patched);
  }

  // ---- speaker notes ----
  for (const noteEdit of noteEdits || []) {
    if (!noteEdit || noteEdit.slideIndex == null) continue;
    const number = Number(noteEdit.slideIndex);
    const notesFile = await resolveNotesFile(zip, number);
    if (!notesFile) continue;
    const xml = changedFiles.get(notesFile) || await zip.file(notesFile).async('string');
    const info = notesInfo(xml);
    if (!info.ranges.length) continue;

    const after = String(noteEdit.text ?? '');
    if (info.text === after) continue;
    let patched = xml;
    const ordered = [...info.ranges].sort((a, b) => b.start - a.start);
    ordered.forEach((range, reverseIndex) => {
      const originalIndex = info.ranges.length - 1 - reverseIndex;
      const replacement = originalIndex === 0
        ? patchParagraph(xml.slice(range.start, range.end), after)
        : patchParagraph(xml.slice(range.start, range.end), '');
      patched = patched.slice(0, range.start) + replacement + patched.slice(range.end);
    });
    changedFiles.set(notesFile, patched);
    diff.push({ label: `幻灯片 ${number} · 备注`, before: info.text, after });
  }

  if (changedFiles.size === 0) {
    return { buffer: Buffer.isBuffer(buffer) ? buffer : Buffer.from(buffer), diff: [] };
  }

  for (const [name, xml] of changedFiles) {
    zip.file(name, xml);
  }

  const output = await zip.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
  return { buffer: output, diff };
}

export default { parsePptx, patchPptx };
