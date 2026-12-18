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

function nextMaxId(xml, attrRe, floor = 255) {
  let max = floor;
  let m;
  while ((m = attrRe.exec(xml))) {
    const n = Number(m[1]);
    if (Number.isFinite(n) && n > max) max = n;
  }
  return max + 1;
}

function buildBlankSlideXml(titleText, bodyText) {
  const titleLines = String(titleText ?? '新建幻灯片').replace(/\r\n?/g, '\n').split('\n');
  const bodyLines = String(bodyText ?? '点击此处编辑内容').replace(/\r\n?/g, '\n').split('\n');
  const titleParas = titleLines.map((ln) => `<a:p><a:r><a:rPr lang="zh-CN" sz="2800" b="1"/><a:t>${escapeXml(ln)}</a:t></a:r></a:p>`).join('');
  const bodyParas = bodyLines.map((ln) => `<a:p><a:r><a:rPr lang="zh-CN" sz="1800"/><a:t>${escapeXml(ln)}</a:t></a:r></a:p>`).join('');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="457200" y="274638"/><a:ext cx="8229600" cy="1143000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/>${titleParas}</p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Content Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="457200" y="1600200"/><a:ext cx="8229600" cy="4525963"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/>${bodyParas}</p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>`;
}

function buildTextBoxXml(shapeId, text, offsetIndex = 0) {
  const lines = String(text ?? '新建文本框').replace(/\r\n?/g, '\n').split('\n');
  const paras = lines.map((ln) => `<a:p><a:r><a:rPr lang="zh-CN" sz="1800"/><a:t>${escapeXml(ln)}</a:t></a:r></a:p>`).join('');
  const y = 1800000 + (offsetIndex % 6) * 650000;
  return `<p:sp>
  <p:nvSpPr><p:cNvPr id="${shapeId}" name="TextBox ${shapeId}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
  <p:spPr><a:xfrm><a:off x="685800" y="${y}"/><a:ext cx="7620000" cy="685800"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
  <p:txBody><a:bodyPr wrap="square" rtlCol="0"/><a:lstStyle/>${paras}</p:txBody>
</p:sp>`;
}

async function ensurePresentationXml(zip) {
  const presFile = zip.file('ppt/presentation.xml');
  const presRelsFile = zip.file('ppt/_rels/presentation.xml.rels');
  const ctFile = zip.file('[Content_Types].xml');
  const presXml = presFile ? await presFile.async('string') : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:sldIdLst/></p:presentation>`;
  const relsXml = presRelsFile ? await presRelsFile.async('string') : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;
  const ctXml = ctFile ? await ctFile.async('string') : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`;
  return { presXml, relsXml, ctXml };
}

function addContentTypeOverride(ctXml, partName, contentType) {
  if (new RegExp(`PartName="${partName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"`, 'i').test(ctXml)) {
    return ctXml;
  }
  const tag = `<Override PartName="${partName}" ContentType="${contentType}"/>`;
  return ctXml.replace(/<\/Types>/i, `${tag}</Types>`);
}

function removeContentTypeOverride(ctXml, partName) {
  const escaped = partName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  return ctXml.replace(new RegExp(`<Override\\b[^>]*PartName=["']${escaped}["'][^>]*\\/>`, 'gi'), '');
}

async function copyLayoutRelXml(zip, sourceSlideNum) {
  const candidates = [];
  if (sourceSlideNum != null) candidates.push(`ppt/slides/_rels/slide${sourceSlideNum}.xml.rels`);
  for (const name of Object.keys(zip.files)) {
    if (/^ppt\/slides\/_rels\/slide\d+\.xml\.rels$/.test(name) && !candidates.includes(name)) {
      candidates.push(name);
    }
  }
  for (const relPath of candidates) {
    const f = zip.file(relPath);
    if (!f) continue;
    const xml = await f.async('string');
    const m = xml.match(/<Relationship\b[^>]*Type=["'][^"']*\/slideLayout["'][^>]*\/?>/i);
    if (m) {
      return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${m[0]}</Relationships>`;
    }
  }
  return null;
}

/**
 * Patch exact <a:p> nodes in slides and notes, plus optional lossless structural ops.
 * @param {Array<{id:string, text:string}>} edits slide text edits
 * @param {Array<{slideIndex:number, text:string}>} noteEdits speaker-note edits
 * @param {Array<object>} ops structural operations (add-slide, duplicate-slide, delete-slide, reorder-slides, add-text, delete-item)
 */
export async function patchPptx(buffer, edits = [], noteEdits = [], ops = []) {
  const zip = await JSZip.loadAsync(buffer);
  const slideNames = Object.keys(zip.files)
    .filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name));
  const slideByNumber = new Map(slideNames.map((name) => [slideNumber(name), name]));

  const diff = [];
  const changedFiles = new Map();
  let structuralChanged = false;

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

  // Commit text/notes edits into zip before running structural ops so duplicates inherit latest text
  for (const [name, xml] of changedFiles) {
    zip.file(name, xml);
  }

  // ---- structural ops ----
  if (Array.isArray(ops) && ops.length) {
    let { presXml, relsXml, ctXml } = await ensurePresentationXml(zip);
    const getMaxSlideNum = () => {
      let max = 0;
      for (const n of Object.keys(zip.files)) {
        const m = n.match(/^ppt\/slides\/slide(\d+)\.xml$/);
        if (m) max = Math.max(max, Number(m[1]));
      }
      return max;
    };
    const nextPresRid = () => `rId${nextMaxId(relsXml, /\bId=["']rId(\d+)["']/gi, 0)}`;
    const nextSlideId = () => nextMaxId(presXml, /<p:sldId\b[^>]*\bid=["'](\d+)["']/gi, 255);

    const parseSldEntries = () => {
      const relMap = new Map();
      const relRe = /<Relationship\b[^>]*\/?>/gi;
      let rm;
      while ((rm = relRe.exec(relsXml))) {
        const id = attribute(rm[0], 'Id');
        const target = decodeXml(attribute(rm[0], 'Target'));
        if (id && target) {
          const resolved = path.posix.normalize(path.posix.join('ppt', target.replace(/^\/+/, '')));
          relMap.set(id, resolved);
        }
      }
      const listMatch = presXml.match(/<p:sldIdLst\b[^>]*>([\s\S]*?)<\/p:sldIdLst>/i);
      const entries = [];
      if (listMatch) {
        const sldRe = /<p:sldId\b[^>]*\/?>/gi;
        let sm;
        while ((sm = sldRe.exec(listMatch[1]))) {
          const rid = attribute(sm[0], 'r:id') || attribute(sm[0], 'id');
          const targetPath = rid ? relMap.get(rid) : null;
          entries.push({ tag: sm[0], rid, targetPath, slideNum: targetPath ? slideNumber(targetPath) : 0 });
        }
      }
      return entries;
    };

    const writeSldEntries = (entries) => {
      const inner = entries.map((e) => e.tag).join('');
      if (/<p:sldIdLst\b[^>]*>[\s\S]*?<\/p:sldIdLst>/i.test(presXml)) {
        presXml = presXml.replace(/<p:sldIdLst\b[^>]*>[\s\S]*?<\/p:sldIdLst>/i, `<p:sldIdLst>${inner}</p:sldIdLst>`);
      } else if (/<p:sldIdLst\s*\/>/i.test(presXml)) {
        presXml = presXml.replace(/<p:sldIdLst\s*\/>/i, `<p:sldIdLst>${inner}</p:sldIdLst>`);
      } else {
        presXml = presXml.replace(/<\/p:presentation>/i, `<p:sldIdLst>${inner}</p:sldIdLst></p:presentation>`);
      }
    };

    // Map optional clientRef (like "new_1") -> actual assigned slideNumber
    const clientRefMap = new Map();
    const resolveOpSlideNum = (op) => {
      if (op.clientRef && clientRefMap.has(op.clientRef)) return clientRefMap.get(op.clientRef);
      if (op.slideNumber != null) return Number(op.slideNumber);
      return null;
    };

    let addedBoxCount = 0;
    for (const op of ops) {
      if (!op || !op.type) continue;

      if (op.type === 'add-slide') {
        const newNum = getMaxSlideNum() + 1;
        const newPath = `ppt/slides/slide${newNum}.xml`;
        const xml = buildBlankSlideXml(op.title, op.body);
        zip.file(newPath, xml);
        const layoutRel = await copyLayoutRelXml(zip, op.afterSlideNumber);
        if (layoutRel) zip.file(`ppt/slides/_rels/slide${newNum}.xml.rels`, layoutRel);
        const rid = nextPresRid();
        const sid = nextSlideId();
        relsXml = relsXml.replace(
          /<\/Relationships>/i,
          `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${newNum}.xml"/></Relationships>`,
        );
        ctXml = addContentTypeOverride(
          ctXml,
          `/ppt/slides/slide${newNum}.xml`,
          'application/vnd.openxmlformats-officedocument.presentationml.slide+xml',
        );
        const entries = parseSldEntries();
        const newEntry = { tag: `<p:sldId id="${sid}" r:id="${rid}"/>`, rid, targetPath: newPath, slideNum: newNum };
        let insertAt = entries.length;
        if (typeof op.afterPos === 'number' && op.afterPos >= -1) {
          insertAt = Math.min(entries.length, op.afterPos + 1);
        } else if (op.afterSlideNumber != null) {
          const foundIdx = entries.findIndex((e) => e.slideNum === Number(op.afterSlideNumber));
          if (foundIdx >= 0) insertAt = foundIdx + 1;
        }
        entries.splice(insertAt, 0, newEntry);
        writeSldEntries(entries);
        if (op.clientRef) clientRefMap.set(op.clientRef, newNum);
        structuralChanged = true;
        diff.push({ label: `新建幻灯片 #${insertAt + 1}`, before: '', after: String(op.title || '新建幻灯片') });
      } else if (op.type === 'duplicate-slide') {
        const srcNum = (op.sourceClientRef && clientRefMap.has(op.sourceClientRef))
          ? clientRefMap.get(op.sourceClientRef)
          : resolveOpSlideNum(op);
        const srcFile = srcNum != null ? zip.file(`ppt/slides/slide${srcNum}.xml`) : null;
        if (!srcFile) continue;
        const newNum = getMaxSlideNum() + 1;
        const newPath = `ppt/slides/slide${newNum}.xml`;
        zip.file(newPath, await srcFile.async('string'));
        const srcRelFile = zip.file(`ppt/slides/_rels/slide${srcNum}.xml.rels`);
        if (srcRelFile) {
          const rawRel = await srcRelFile.async('string');
          // Do not share notesSlide across two slides (causes PowerPoint repair warning)
          const cleanRel = rawRel.replace(/<Relationship\b[^>]*Type=["'][^"']*\/notesSlide["'][^>]*\/?>/gi, '');
          zip.file(`ppt/slides/_rels/slide${newNum}.xml.rels`, cleanRel);
        }
        const rid = nextPresRid();
        const sid = nextSlideId();
        relsXml = relsXml.replace(
          /<\/Relationships>/i,
          `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${newNum}.xml"/></Relationships>`,
        );
        ctXml = addContentTypeOverride(
          ctXml,
          `/ppt/slides/slide${newNum}.xml`,
          'application/vnd.openxmlformats-officedocument.presentationml.slide+xml',
        );
        const entries = parseSldEntries();
        const newEntry = { tag: `<p:sldId id="${sid}" r:id="${rid}"/>`, rid, targetPath: newPath, slideNum: newNum };
        let insertAt = entries.findIndex((e) => e.slideNum === srcNum);
        insertAt = insertAt >= 0 ? insertAt + 1 : entries.length;
        entries.splice(insertAt, 0, newEntry);
        writeSldEntries(entries);
        if (op.clientRef) clientRefMap.set(op.clientRef, newNum);
        structuralChanged = true;
        diff.push({ label: `复制幻灯片`, before: `slide${srcNum}`, after: `slide${newNum}` });
      } else if (op.type === 'delete-slide') {
        const targetNum = resolveOpSlideNum(op);
        const entries = parseSldEntries();
        if (targetNum == null || entries.length <= 1) continue;
        const idx = entries.findIndex((e) => e.slideNum === targetNum);
        if (idx < 0) continue;
        const removed = entries.splice(idx, 1)[0];
        writeSldEntries(entries);
        if (removed.rid) {
          relsXml = relsXml.replace(new RegExp(`<Relationship\\b[^>]*Id=["']${removed.rid}["'][^>]*\\/>`, 'gi'), '');
        }
        ctXml = removeContentTypeOverride(ctXml, `/ppt/slides/slide${targetNum}.xml`);
        zip.remove(`ppt/slides/slide${targetNum}.xml`);
        zip.remove(`ppt/slides/_rels/slide${targetNum}.xml.rels`);
        structuralChanged = true;
        diff.push({ label: `删除幻灯片 #${idx + 1}`, before: `slide${targetNum}`, after: '(已删除)' });
      } else if (op.type === 'reorder-slides' && Array.isArray(op.order)) {
        const entries = parseSldEntries();
        const byNum = new Map(entries.map((e) => [e.slideNum, e]));
        const nextEntries = [];
        for (const item of op.order) {
          const num = (typeof item === 'string' && clientRefMap.has(item)) ? clientRefMap.get(item) : Number(item);
          const hit = byNum.get(num);
          if (hit) {
            nextEntries.push(hit);
            byNum.delete(num);
          }
        }
        for (const rest of byNum.values()) nextEntries.push(rest);
        if (nextEntries.length === entries.length) {
          writeSldEntries(nextEntries);
          structuralChanged = true;
          diff.push({ label: '调整幻灯片顺序', before: '', after: nextEntries.map((e) => e.slideNum).join(',') });
        }
      } else if (op.type === 'add-text') {
        const targetNum = resolveOpSlideNum(op);
        const sPath = targetNum != null ? `ppt/slides/slide${targetNum}.xml` : null;
        const sFile = sPath ? zip.file(sPath) : null;
        if (!sFile) continue;
        const sXml = await sFile.async('string');
        const nextSpId = nextMaxId(sXml, /<p:cNvPr\b[^>]*\bid=["'](\d+)["']/gi, 10);
        const boxXml = buildTextBoxXml(nextSpId, op.text, addedBoxCount++);
        if (/<\/p:spTree>/i.test(sXml)) {
          zip.file(sPath, sXml.replace(/<\/p:spTree>/i, `${boxXml}</p:spTree>`));
          structuralChanged = true;
          diff.push({ label: `幻灯片 ${targetNum} · 添加文本框`, before: '', after: String(op.text || '') });
        }
      } else if (op.type === 'delete-item' && op.id) {
        const m = String(op.id).match(/^s(\d+)_p(\d+)$/);
        if (!m) continue;
        const targetNum = Number(m[1]);
        const pIndex = Number(m[2]);
        const sPath = `ppt/slides/slide${targetNum}.xml`;
        const sFile = zip.file(sPath);
        if (!sFile) continue;
        const sXml = await sFile.async('string');
        const paragraphs = findElementRanges(sXml, 'a:p');
        const targetRange = paragraphs[pIndex];
        if (!targetRange) continue;
        const beforeText = textOf(sXml.slice(targetRange.start, targetRange.end));
        // Find enclosing <p:txBody> or <a:txBody> to ensure at least 1 <a:p> remains
        const bodies = [...findElementRanges(sXml, 'p:txBody'), ...findElementRanges(sXml, 'a:txBody')];
        const ownerBody = bodies.find((b) => b.start <= targetRange.start && targetRange.end <= b.end);
        const siblings = ownerBody
          ? paragraphs.filter((p) => p.start >= ownerBody.start && p.end <= ownerBody.end)
          : [];
        let patched;
        if (siblings.length > 1) {
          patched = sXml.slice(0, targetRange.start) + sXml.slice(targetRange.end);
        } else {
          patched = sXml.slice(0, targetRange.start) + patchParagraph(sXml.slice(targetRange.start, targetRange.end), '') + sXml.slice(targetRange.end);
        }
        zip.file(sPath, patched);
        structuralChanged = true;
        diff.push({ label: `幻灯片 ${targetNum} · 删除段落`, before: beforeText, after: '' });
      }
    }

    if (structuralChanged) {
      zip.file('ppt/presentation.xml', presXml);
      zip.file('ppt/_rels/presentation.xml.rels', relsXml);
      zip.file('[Content_Types].xml', ctXml);
    }
  }

  if (changedFiles.size === 0 && !structuralChanged) {
    return { buffer: Buffer.isBuffer(buffer) ? buffer : Buffer.from(buffer), diff: [] };
  }

  const output = await zip.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
  return { buffer: output, diff };
}

export default { parsePptx, patchPptx };
