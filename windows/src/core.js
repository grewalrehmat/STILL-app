(function (root, factory) {
  const api = factory();
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  if (root) root.STILLCore = api;
})(typeof window !== 'undefined' ? window : globalThis, function () {
  'use strict';

  function decodeXML(value = '') {
    return value.replace(/&(#x[\da-f]+|#\d+|amp|lt|gt|quot|apos);/gi, (match, entity) => {
      const key = entity.toLowerCase();
      if (key === 'amp') return '&'; if (key === 'lt') return '<'; if (key === 'gt') return '>';
      if (key === 'quot') return '"'; if (key === 'apos') return "'";
      const code = key.startsWith('#x') ? parseInt(key.slice(2), 16) : parseInt(key.slice(1), 10);
      return Number.isFinite(code) ? String.fromCodePoint(code) : match;
    });
  }

  function attrs(tag = '') {
    const result = {};
    for (const match of tag.matchAll(/([\w:.-]+)\s*=\s*(["'])(.*?)\2/g)) result[match[1]] = decodeXML(match[3]);
    return result;
  }

  function blocks(xml = '', tag) {
    const escaped = tag.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const regex = new RegExp(`<${escaped}(?:\\s[^>]*)?>([\\s\\S]*?)<\\/${escaped}\\s*>`, 'gi');
    return [...xml.matchAll(regex)].map((match) => match[1]);
  }

  function tagTexts(xml = '', tagName) {
    const escaped = tagName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const regex = new RegExp(`<${escaped}(?:\\s[^>]*)?>([\\s\\S]*?)<\\/${escaped}\\s*>`, 'gi');
    return [...xml.matchAll(regex)].map((match) => decodeXML(match[1].replace(/<[^>]*>/g, '')));
  }

  function extractWord(xml) {
    return blocks(xml, 'w:p').map((paragraph) => tagTexts(paragraph, 'w:t').join('')).filter((line) => line.trim()).join('\n\n');
  }

  function parseCSV(text, delimiter) {
    const sample = text.slice(0, 4096);
    if (!delimiter) {
      let commas = 0; let tabs = 0; let quoted = false;
      for (const char of sample) {
        if (char === '"') quoted = !quoted;
        else if (!quoted && char === ',') commas++;
        else if (!quoted && char === '\t') tabs++;
        else if (!quoted && (char === '\n' || char === '\r')) break;
      }
      delimiter = tabs > commas ? '\t' : ',';
    }
    const rows = [[]]; let cell = ''; let quoted = false;
    for (let i = 0; i < text.length; i++) {
      const char = text[i];
      if (char === '"') {
        if (quoted && text[i + 1] === '"') { cell += '"'; i++; }
        else quoted = !quoted;
      } else if (!quoted && char === delimiter) { rows.at(-1).push(cell); cell = ''; }
      else if (!quoted && (char === '\n' || char === '\r')) {
        rows.at(-1).push(cell); cell = '';
        if (char === '\r' && text[i + 1] === '\n') i++;
        rows.push([]);
      } else cell += char;
    }
    if (cell || rows.at(-1).length) rows.at(-1).push(cell);
    while (rows.length && rows.at(-1).length === 1 && rows.at(-1)[0] === '') rows.pop();
    return rows;
  }

  function columnIndex(reference = '') {
    let result = 0;
    for (const char of (reference.match(/^[A-Z]+/i)?.[0] ?? '').toUpperCase()) result = result * 26 + char.charCodeAt(0) - 64;
    return Math.max(0, result - 1);
  }

  function parseSpreadsheet(xml, sharedStrings = []) {
    return blocks(xml, 'row').map((row) => {
      const values = [];
      for (const cell of row.matchAll(/<c\b([^>]*?)(?:\/\s*>|>([\s\S]*?)<\/c\s*>)/gi)) {
        const cellAttrs = attrs(cell[1]); const column = columnIndex(cellAttrs.r || 'A');
        while (values.length <= column) values.push('');
        const value = tagTexts(cell[2] || '', 'v')[0] ?? '';
        values[column] = cellAttrs.t === 's' ? (sharedStrings[Number(value)] ?? '') : cellAttrs.t === 'inlineStr' ? tagTexts(cell[2] || '', 't').join('') : value;
      }
      return values;
    });
  }

  function parseRelationships(xml = '') {
    const relationships = {};
    for (const match of xml.matchAll(/<Relationship\b([^>]*?)\/?\s*>/gi)) {
      const a = attrs(match[1]);
      if (a.Id && a.Target) relationships[a.Id] = a.Target;
    }
    return relationships;
  }

  function relationshipPath(target = '') {
    const path = target.replace(/^\//, '').replace(/^\.\.\//, '');
    return path.startsWith('ppt/') ? path : `ppt/${path}`;
  }

  function parseSlide(xml, relationships, slideWidth, slideHeight, images = {}) {
    const output = [];
    const dimensions = (shape) => {
      const offset = shape.match(/<a:off\b([^>]*?)\/?\s*>/i);
      const extent = shape.match(/<a:ext\b([^>]*?)\/?\s*>/i);
      if (!offset || !extent) return { x: 0, y: 0, width: 1, height: 1 };
      const o = attrs(offset[1]); const e = attrs(extent[1]);
      return { x: Number(o.x || 0) / slideWidth, y: Number(o.y || 0) / slideHeight, width: Number(e.cx || 0) / slideWidth, height: Number(e.cy || 0) / slideHeight };
    };
    for (const picture of blocks(xml, 'p:pic')) {
      const rid = picture.match(/<a:blip\b[^>]*?r:embed\s*=\s*["']([^"']+)["']/i)?.[1];
      const target = relationships[rid];
      const sourceRect = picture.match(/<a:srcRect\b([^>]*?)\/?\s*>/i);
      const cropAttrs = sourceRect ? attrs(sourceRect[1]) : {};
      output.push({
        type: 'image', ...dimensions(picture),
        src: images[relationshipPath(target || '')] || null,
        crop: { left: Number(cropAttrs.l || 0) / 100000, top: Number(cropAttrs.t || 0) / 100000, right: Number(cropAttrs.r || 0) / 100000, bottom: Number(cropAttrs.b || 0) / 100000 }
      });
    }
    for (const shape of blocks(xml, 'p:sp')) {
      const body = shape.match(/<p:txBody\b[^>]*>([\s\S]*?)<\/p:txBody\s*>/i)?.[1];
      if (!body) continue;
      const runs = [];
      for (const paragraph of blocks(body, 'a:p')) {
        for (const run of blocks(paragraph, 'a:r')) {
          const text = tagTexts(run, 'a:t').join('');
          if (!text) continue;
          const rPr = run.match(/<a:rPr\b([^>]*?)\/?\s*>/i);
          const style = rPr ? attrs(rPr[1]) : {};
          const color = run.match(/<a:srgbClr\b[^>]*?val\s*=\s*["']([0-9a-f]{6})["']/i)?.[1];
          runs.push({ text, fontSize: Number(style.sz || 1800) / 100, bold: style.b === '1', italic: style.i === '1', color: color ? `#${color}` : null });
        }
        const plain = tagTexts(paragraph, 'a:t').join('');
        if (plain && !runs.some((run) => run.text === plain)) runs.push({ text: plain, fontSize: 18, bold: false, italic: false, color: null });
        runs.push({ text: '\n', fontSize: 18, bold: false, italic: false, color: null });
      }
      const text = runs.map((run) => run.text).join('').trim();
      if (text) output.push({ type: 'text', ...dimensions(shape), runs: runs.filter((run) => run.text !== '\n'), text });
    }
    return output.sort((a, b) => a.y - b.y || a.x - b.x);
  }

  return { attrs, blocks, columnIndex, decodeXML, extractWord, parseCSV, parseRelationships, parseSlide, parseSpreadsheet, relationshipPath, tagTexts };
});
