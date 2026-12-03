import * as pdfjsLib from '../node_modules/pdfjs-dist/build/pdf.mjs';

pdfjsLib.GlobalWorkerOptions.workerSrc = new URL('../node_modules/pdfjs-dist/build/pdf.worker.mjs', import.meta.url).href;
const Core = window.STILLCore;
const supported = new Set(['pdf', 'docx', 'pptx', 'xlsx', 'csv', 'txt', 'md', 'markdown']);
const byId = (id) => document.getElementById(id);
const el = (tag, className, text) => { const node = document.createElement(tag); if (className) node.className = className; if (text !== undefined) node.textContent = text; return node; };
const state = { blocks: [], currentBlockId: '', tabs: [], activePath: '', recent: [], positions: {}, cache: new Map(), searchMatches: [], searchIndex: 0, currentPage: 0, pageCount: 0, loading: false };
let saveTimer; let toastTimer; let pageObserver; let currentPdfRender;
let stateReady = false; let incomingFiles = []; let searchRequest = 0;

function extension(file) { return file.split(/[\\/]/).pop().split('.').pop().toLowerCase(); }
function basename(file) { return file.split(/[\\/]/).pop().replace(/\.[^.]+$/, ''); }
function pathName(file) { return file.split(/[\\/]/).pop(); }
function documentKind(file) {
  const ext = extension(file);
  return ({ pdf: 'PDF', docx: 'Word', pptx: 'PowerPoint', xlsx: 'Excel', csv: 'CSV', txt: 'Text', md: 'Markdown', markdown: 'Markdown' })[ext] || 'Document';
}
function showToast(message, duration = 2800) {
  const toast = byId('toast'); toast.textContent = message; toast.classList.remove('hidden');
  clearTimeout(toastTimer); toastTimer = setTimeout(() => toast.classList.add('hidden'), duration);
}
function activeBlock() { return state.blocks.find((block) => block.id === state.currentBlockId) || state.blocks[0]; }
function scheduleSave() {
  clearTimeout(saveTimer);
  saveTimer = setTimeout(() => window.still.saveState({
    blocks: state.blocks, currentBlockId: state.currentBlockId, activePath: state.activePath,
    recent: state.recent.slice(0, 12), positions: state.positions
  }).catch(() => {}), 180);
}
function ensureBlock() {
  if (!state.blocks.length) state.blocks = [{ id: crypto.randomUUID(), name: 'My reading', files: [], openPaths: [] }];
  if (!state.blocks.some((block) => block.id === state.currentBlockId)) state.currentBlockId = state.blocks[0].id;
  state.blocks.forEach((block) => { block.files ||= []; block.openPaths ||= []; });
}
function renderSidebar() {
  ensureBlock();
  const blockList = byId('blockList'); blockList.replaceChildren();
  for (const block of state.blocks) {
    const row = el('button', `side-row${block.id === state.currentBlockId ? ' selected' : ''}`);
    row.append(el('span', '', '▤'), el('span', 'row-label', block.name), el('span', 'row-count', String(block.files.length)));
    row.addEventListener('click', () => switchBlock(block.id));
    row.addEventListener('contextmenu', (event) => { event.preventDefault(); blockContext(block); });
    blockList.append(row);
  }
  const current = activeBlock(); byId('filesHeading').textContent = `${current.name.toUpperCase()} FILES`;
  const fileList = byId('fileList'); fileList.replaceChildren();
  if (!current.files.length) fileList.append(el('div', 'side-empty', 'Open a document to add it here.'));
  for (const file of current.files) {
    const row = el('button', 'side-row'); row.append(el('span', '', fileIcon(file)), el('span', 'row-label', basename(file)));
    row.title = pathName(file); row.addEventListener('click', () => openDocuments([file]));
    row.addEventListener('contextmenu', (event) => { event.preventDefault(); fileContext(file); }); fileList.append(row);
  }
  const recent = byId('recentList'); recent.replaceChildren();
  if (!state.recent.length) recent.append(el('div', 'side-empty', 'Recently opened files appear here.'));
  for (const file of state.recent.slice(0, 8)) {
    const row = el('button', 'side-row'); row.append(el('span', '', fileIcon(file)), el('span', 'row-label', pathName(file)));
    row.title = file; row.addEventListener('click', () => openDocuments([file])); recent.append(row);
  }
}
function fileIcon(file) { return ({ pdf: '▧', pptx: '▣', xlsx: '▦', csv: '▦', docx: '▤' })[extension(file)] || '▱'; }
function simpleContextMenu(event, items) {
  document.querySelector('.context-menu')?.remove();
  const menu = el('div', 'context-menu'); Object.assign(menu.style, { left: `${Math.min(event.clientX, window.innerWidth - 190)}px`, top: `${Math.min(event.clientY, window.innerHeight - 120)}px` });
  for (const [label, callback, danger] of items) { const button = el('button', danger ? 'danger' : '', label); button.addEventListener('click', () => { menu.remove(); callback(); }); menu.append(button); }
  document.body.append(menu);
  setTimeout(() => document.addEventListener('click', () => menu.remove(), { once: true }), 0);
}
function blockContext(block) {
  const items = [["Rename block…", () => promptBlock('Rename block', block.name, (name) => { if (name) { block.name = name; scheduleSave(); renderSidebar(); } })]];
  if (state.blocks.length > 1) items.push(['Delete block', () => {
    if (!confirm(`Delete “${block.name}”? Its files will be moved into another block; the originals will not be deleted.`)) return;
    const destination = state.blocks.find((item) => item.id !== block.id);
    destination.files = [...new Set([...destination.files, ...block.files])];
    destination.openPaths = [...new Set([...destination.openPaths, ...block.openPaths])];
    const wasCurrent = state.currentBlockId === block.id;
    state.blocks = state.blocks.filter((item) => item.id !== block.id);
    if (wasCurrent) { state.currentBlockId = destination.id; state.tabs = []; state.activePath = ''; }
    scheduleSave(); renderSidebar(); drawTabs();
    if (wasCurrent) openDocuments(destination.openPaths, false);
  }, true]);
  simpleContextMenu(event, items);
}
function fileContext(file) {
  const items = [];
  if (state.blocks.length > 1) {
    for (const destination of state.blocks.filter((block) => block.id !== state.currentBlockId)) items.push([`Move to ${destination.name}`, () => {
      const current = activeBlock(); current.files = current.files.filter((item) => item !== file); current.openPaths = current.openPaths.filter((item) => item !== file);
      closeTab(file);
      if (!destination.files.includes(file)) destination.files.push(file); scheduleSave(); renderSidebar();
    }]);
  }
  items.push(['Remove from block', () => { const block = activeBlock(); block.files = block.files.filter((item) => item !== file); block.openPaths = block.openPaths.filter((item) => item !== file); closeTab(file); scheduleSave(); renderSidebar(); }, true]);
  simpleContextMenu(event, items);
}
function promptBlock(title, initial, callback) {
  const dialog = byId('blockDialog'); byId('blockDialogTitle').textContent = title;
  const input = byId('blockName'); input.value = initial; dialog.returnValue = '';
  const onClose = () => { if (dialog.returnValue === 'save') callback(input.value.trim()); dialog.removeEventListener('close', onClose); };
  dialog.addEventListener('close', onClose); dialog.showModal(); input.focus(); input.select();
}
function switchBlock(id) {
  if (id === state.currentBlockId) return;
  const previous = activeBlock(); previous.openPaths = state.tabs.map((tab) => tab.path);
  state.currentBlockId = id; const next = activeBlock(); state.tabs = []; state.activePath = '';
  renderSidebar(); drawTabs(); scheduleSave();
  if (next.openPaths?.length) openDocuments(next.openPaths, false);
}
function renderReaderVisibility() {
  const hasDocument = Boolean(state.tabs.find((tab) => tab.path === state.activePath));
  byId('welcome').classList.toggle('hidden', hasDocument);
  byId('reader').classList.toggle('hidden', !hasDocument);
}
function drawTabs() {
  const tabs = byId('tabs'); tabs.replaceChildren();
  for (const tab of state.tabs) {
    const button = el('button', `tab${tab.path === state.activePath ? ' active' : ''}`);
    button.append(el('span', 'tab-title', basename(tab.path)));
    const close = el('span', 'tab-close', '×'); close.title = 'Close tab'; close.addEventListener('click', (event) => { event.stopPropagation(); closeTab(tab.path); }); button.append(close);
    button.addEventListener('click', () => selectTab(tab.path)); tabs.append(button);
  }
  renderReaderVisibility();
}
function selectTab(file) {
  if (!state.tabs.some((tab) => tab.path === file)) return;
  state.activePath = file; state.searchMatches = []; state.searchIndex = 0; byId('searchInput').value = '';
  drawTabs(); renderSidebar(); scheduleSave(); renderActiveDocument();
}
function closeTab(file) {
  state.tabs = state.tabs.filter((tab) => tab.path !== file);
  const block = activeBlock(); block.openPaths = block.openPaths.filter((item) => item !== file);
  if (state.activePath === file) state.activePath = state.tabs.at(-1)?.path || '';
  drawTabs(); scheduleSave(); renderSidebar(); renderActiveDocument();
}
async function openDocuments(paths, record = true) {
  const files = [...new Set(paths)].filter((file) => supported.has(extension(file)));
  if (!files.length) return;
  const block = activeBlock();
  for (const file of files) {
    if (!block.files.includes(file)) block.files.push(file);
    if (!state.tabs.some((tab) => tab.path === file)) state.tabs.push({ path: file, title: basename(file) });
    if (!block.openPaths.includes(file)) block.openPaths.push(file);
    if (record) { state.recent = [file, ...state.recent.filter((item) => item !== file)].slice(0, 12); }
  }
  selectTab(files.at(-1)); scheduleSave(); renderSidebar();
}
async function loadFile(path) {
  if (state.cache.has(path)) { const cached = state.cache.get(path); cached.lastUsed = Date.now(); return cached.promise; }
  const entry = { lastUsed: Date.now(), promise: null };
  entry.promise = parseFile(path).catch((error) => { state.cache.delete(path); throw error; });
  state.cache.set(path, entry);
  while (state.cache.size > 6) {
    const oldest = [...state.cache.entries()].filter(([key]) => key !== path).sort((a, b) => a[1].lastUsed - b[1].lastUsed)[0];
    if (!oldest) break; state.cache.delete(oldest[0]);
  }
  return entry.promise;
}
async function parseFile(file) {
  const bytes = new Uint8Array(await window.still.readFile(file)); const ext = extension(file);
  if (ext === 'pdf' || new TextDecoder().decode(bytes.slice(0, 5)) === '%PDF-') {
    const pdf = await pdfjsLib.getDocument({ data: bytes, standardFontDataUrl: new URL('../node_modules/pdfjs-dist/standard_fonts/', import.meta.url).href }).promise;
    return { path: file, kind: 'pdf', pdf, pageCount: pdf.numPages, textCache: new Map() };
  }
  if (['docx', 'pptx', 'xlsx'].includes(ext)) {
    const zip = await window.JSZip.loadAsync(bytes);
    if (ext === 'docx') {
      const xml = await zip.file('word/document.xml')?.async('string'); if (!xml) throw new Error('This Word file has no readable document body.');
      return { path: file, kind: 'docx', text: Core.extractWord(xml) || 'No readable paragraphs were found.' };
    }
    if (ext === 'pptx') return parsePresentation(file, zip);
    return parseWorkbook(file, zip);
  }
  const text = new TextDecoder('utf-8').decode(bytes);
  if (ext === 'csv') return { path: file, kind: 'csv', rows: Core.parseCSV(text), text };
  if (ext === 'md' || ext === 'markdown') return { path: file, kind: 'markdown', text };
  return { path: file, kind: 'text', text };
}
async function parsePresentation(file, zip) {
  const presentation = await zip.file('ppt/presentation.xml')?.async('string');
  if (!presentation) throw new Error('This PowerPoint file has no readable presentation.xml.');
  const sizes = presentation.match(/<p:sldSz\b([^>]*?)\/?\s*>/i); const sizeAttrs = Core.attrs(sizes?.[1] || '');
  const slideWidth = Number(sizeAttrs.cx || 9144000); const slideHeight = Number(sizeAttrs.cy || 5143500);
  const names = Object.keys(zip.files).filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name)).sort((a, b) => Number(a.match(/slide(\d+)/)[1]) - Number(b.match(/slide(\d+)/)[1]));
  const slides = [];
  for (let index = 0; index < names.length; index++) {
    const name = names[index]; const xml = await zip.file(name).async('string');
    const relPath = name.replace('slides/slide', 'slides/_rels/slide').replace('.xml', '.xml.rels');
    const relXML = await zip.file(relPath)?.async('string') || ''; const rels = Core.parseRelationships(relXML); const images = {};
    for (const target of Object.values(rels)) {
      const imagePath = Core.relationshipPath(target); const imageFile = zip.file(imagePath);
      if (imageFile && /\.(png|jpe?g|gif|webp|bmp)$/i.test(imagePath)) {
        const base64 = await imageFile.async('base64'); const mime = imagePath.toLowerCase().endsWith('.png') ? 'image/png' : imagePath.toLowerCase().endsWith('.gif') ? 'image/gif' : imagePath.toLowerCase().endsWith('.webp') ? 'image/webp' : 'image/jpeg';
        images[imagePath] = `data:${mime};base64,${base64}`;
      }
    }
    slides.push({ id: index + 1, elements: Core.parseSlide(xml, rels, slideWidth, slideHeight, images), width: slideWidth, height: slideHeight });
  }
  return { path: file, kind: 'pptx', slides, text: slides.flatMap((slide) => slide.elements.filter((item) => item.type === 'text').map((item) => item.text)).join('\n') };
}
async function parseWorkbook(file, zip) {
  const sharedXML = await zip.file('xl/sharedStrings.xml')?.async('string') || '';
  const shared = Core.blocks(sharedXML, 'si').map((item) => Core.tagTexts(item, 't').join(''));
  const names = Object.keys(zip.files).filter((name) => /^xl\/worksheets\/sheet\d+\.xml$/.test(name)).sort((a, b) => Number(a.match(/sheet(\d+)/)[1]) - Number(b.match(/sheet(\d+)/)[1]));
  const sheets = [];
  for (const name of names) sheets.push({ name: `Sheet ${sheets.length + 1}`, rows: Core.parseSpreadsheet(await zip.file(name).async('string'), shared) });
  if (!sheets.length) throw new Error('No readable worksheets were found.');
  return { path: file, kind: 'xlsx', sheets, text: sheets.flatMap((sheet) => sheet.rows.flat().join(' ')).join('\n') };
}

async function renderActiveDocument() {
  pageObserver?.disconnect(); pageObserver = null;
  currentPdfRender?.disconnect(); currentPdfRender = null;
  const document = state.tabs.find((tab) => tab.path === state.activePath);
  if (!document) { byId('readerContent').replaceChildren(); hideReaderControls(); renderReaderVisibility(); return; }
  byId('readerContent').replaceChildren(); byId('docTitle').textContent = document.title;
  byId('docSubtitle').textContent = `${documentKind(document.path).toUpperCase()} · ${pathName(document.path)}`;
  byId('searchCount').textContent = ''; state.searchMatches = []; state.searchIndex = 0;
  const ppt = extension(document.path) === 'pptx'; byId('powerPointButton').classList.toggle('hidden', !ppt);
  byId('externalButton').classList.toggle('hidden', ppt); byId('searchInput').value = '';
  byId('welcome').classList.add('hidden'); byId('reader').classList.remove('hidden');
  byId('readerContent').append(el('div', 'loading-message', `Opening ${document.title}…`));
  try {
    const model = await loadFile(document.path); if (state.activePath !== document.path) return;
    state.currentPage = Math.max(0, Math.min(state.positions[document.path] || 0, Math.max(model.pageCount || model.slides?.length || 1, 1) - 1));
    const content = byId('readerContent'); content.replaceChildren();
    if (model.kind === 'pdf') await renderPDF(model, content);
    else if (model.kind === 'pptx') renderSlides(model, content);
    else if (model.kind === 'xlsx') renderWorkbook(model, content);
    else if (model.kind === 'csv') renderCSV(model, content);
    else if (model.kind === 'markdown') renderMarkdown(model.text, content);
    else renderText(model.text, content);
    const pageable = model.kind === 'pdf' || model.kind === 'pptx';
    byId('pageBar').classList.toggle('hidden', !pageable);
    if (pageable) setPage(state.currentPage, model.kind === 'pdf' ? model.pageCount : model.slides.length, model.kind === 'pdf' ? 'Page' : 'Slide');
    byId('externalButton').classList.toggle('hidden', model.kind === 'pptx');
    runSearch(byId('searchInput').value);
  } catch (error) {
    byId('readerContent').replaceChildren(el('div', 'error-card', `Could not open this file.\n\n${error.message || error}`));
    byId('pageBar').classList.add('hidden');
  }
}
function hideReaderControls() { byId('pageBar').classList.add('hidden'); byId('powerPointButton').classList.add('hidden'); byId('externalButton').classList.add('hidden'); }
function renderText(text, host) { const page = el('article', 'text-sheet raw'); page.textContent = text; host.append(page); }
function renderMarkdown(text, host) {
  const page = el('article', 'text-sheet prose');
  const html = window.marked.parse(text, { gfm: true }); page.innerHTML = sanitizeMarkdown(html);
  page.addEventListener('click', (event) => {
    const link = event.target instanceof Element ? event.target.closest('a') : null; if (!link) return;
    event.preventDefault(); const href = link.getAttribute('href') || '';
    if (/^https?:\/\//i.test(href)) window.still.openUrl(href);
  });
  host.append(page);
}
function sanitizeMarkdown(html) {
  const parsed = new DOMParser().parseFromString(html, 'text/html');
  const allowed = new Set(['P', 'H1', 'H2', 'H3', 'H4', 'UL', 'OL', 'LI', 'BLOCKQUOTE', 'PRE', 'CODE', 'EM', 'STRONG', 'A', 'HR', 'TABLE', 'THEAD', 'TBODY', 'TR', 'TH', 'TD', 'BR', 'DEL', 'IMG']);
  const safeNode = (node) => {
    if (node.nodeType === Node.TEXT_NODE) return node.textContent.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');
    if (node.nodeType !== Node.ELEMENT_NODE) return '';
    const tag = node.tagName;
    const children = [...node.childNodes].map(safeNode).join('');
    if (!allowed.has(tag)) return children;
    if (tag === 'A') { const href = node.getAttribute('href') || ''; if (/^https?:\/\//i.test(href)) return `<a href="${href.replaceAll('"', '&quot;')}" target="_blank" rel="noreferrer">${children}</a>`; }
    if (tag === 'IMG') return '';
    return `<${tag.toLowerCase()}>${children}</${tag.toLowerCase()}>`;
  };
  return [...parsed.body.childNodes].map(safeNode).join('');
}
function renderCSV(model, host) {
  const page = el('div', 'text-sheet csv'); const table = el('table', 'csv-table'); const rows = model.rows;
  rows.forEach((row, index) => {
    const tr = el('tr');
    row.forEach((value) => { const cell = el(index === 0 ? 'th' : 'td'); cell.textContent = value; tr.append(cell); });
    table.append(tr);
  }); page.append(table); host.append(page);
}
function renderWorkbook(model, host) {
  const controls = el('div', 'sheet-tabs'); const sheetHost = el('div', 'text-sheet csv');
  const select = (index) => {
    controls.querySelectorAll('.sheet-tab').forEach((button, i) => button.classList.toggle('active', i === index));
    const sheet = model.sheets[index]; const table = el('table', 'sheet-table');
    sheet.rows.forEach((row) => { const tr = el('tr'); row.forEach((value) => { const cell = el('td'); cell.textContent = value; tr.append(cell); }); table.append(tr); });
    sheetHost.replaceChildren(table);
  };
  model.sheets.forEach((sheet, index) => { const button = el('button', 'sheet-tab', sheet.name); button.addEventListener('click', () => select(index)); controls.append(button); });
  select(0); host.append(controls, sheetHost);
}
function renderSlides(model, host) {
  const list = el('div', 'slide-list');
  model.slides.forEach((slide) => {
    const wrap = el('section', 'slide-wrap'); wrap.id = `slide-${slide.id}`;
    wrap.append(el('div', 'slide-caption', `SLIDE ${slide.id}`));
    const canvas = el('div', 'slide-canvas'); canvas.style.aspectRatio = `${slide.width} / ${slide.height}`;
    for (const item of slide.elements) {
      if (item.type === 'image' && item.src) {
        const image = el('img', 'slide-image'); image.src = item.src; image.alt = 'Presentation image';
        Object.assign(image.style, { left: `${item.x * 100}%`, top: `${item.y * 100}%`, width: `${item.width * 100}%`, height: `${item.height * 100}%` });
        const crop = item.crop || {}; image.style.objectPosition = `${(crop.left || 0) * 100}% ${(crop.top || 0) * 100}%`;
        canvas.append(image);
      } else if (item.type === 'text') {
        const text = el('div', 'slide-text');
        Object.assign(text.style, { left: `${item.x * 100}%`, top: `${item.y * 100}%`, width: `${item.width * 100}%`, height: `${item.height * 100}%` });
        text.innerHTML = item.runs.map((run) => `<span style="font-size:${Math.max(8, run.fontSize / 9.6)}cqw;font-weight:${run.bold ? 700 : 400};font-style:${run.italic ? 'italic' : 'normal'};color:${run.color || '#222'}">${escapeHTML(run.text)}</span>`).join('');
        canvas.append(text);
      }
    }
    wrap.append(canvas); list.append(wrap);
  });
  host.append(list);
  pageObserver?.disconnect();
  pageObserver = new IntersectionObserver((entries) => {
    const visible = entries.filter((entry) => entry.isIntersecting).sort((a, b) => b.intersectionRatio - a.intersectionRatio)[0];
    if (visible) setCurrentPage(Number(visible.target.id.slice(6)) - 1, model.slides.length, 'Slide', false);
  }, { root: host, threshold: [0.25, 0.5, 0.75] });
  list.querySelectorAll('.slide-wrap').forEach((slide) => pageObserver.observe(slide));
  scrollToCurrentPage();
}
function escapeHTML(text) { return String(text).replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;').replaceAll("'", '&#39;'); }
function setPage(index, count, label, scroll = true) {
  state.pageCount = count; state.pageLabel = label; state.currentPage = Math.max(0, Math.min(index, Math.max(count - 1, 0)));
  byId('pageLabel').textContent = `${label} ${count ? state.currentPage + 1 : 0} of ${count}`;
  byId('previousPage').disabled = state.currentPage <= 0;
  byId('nextPage').disabled = state.currentPage >= count - 1;
  if (state.activePath) { state.positions[state.activePath] = state.currentPage; scheduleSave(); }
  if (scroll) scrollToCurrentPage();
}
function scrollToCurrentPage() {
  const model = state.cache.get(state.activePath);
  if (!model) return;
  const kindPromise = model.promise;
  kindPromise.then((document) => {
    if (state.activePath !== document.path) return;
    const target = document.kind === 'pdf' ? byId(`pdf-page-${state.currentPage + 1}`) : byId(`slide-${state.currentPage + 1}`);
    target?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }).catch(() => {});
}
function movePage(delta) { setPage(state.currentPage + delta, state.pageCount, state.pageLabel || 'Page'); }

async function renderPDF(model, host) {
  currentPdfRender?.disconnect();
  const stage = el('div', 'pdf-stage');
  for (let pageNo = 1; pageNo <= model.pageCount; pageNo++) {
    const wrapper = el('section', 'pdf-page'); wrapper.id = `pdf-page-${pageNo}`; wrapper.dataset.page = String(pageNo);
    wrapper.append(el('div', 'pdf-placeholder', ' ')); stage.append(wrapper);
  }
  host.append(stage);
  const cache = new Map(); const lastUsed = new Map();
  const renderPage = async (wrapper) => {
    const pageNo = Number(wrapper.dataset.page); lastUsed.set(pageNo, Date.now());
    if (cache.has(pageNo)) return;
    const page = await model.pdf.getPage(pageNo); const base = page.getViewport({ scale: 1 });
    const scale = Math.min((host.clientWidth - 100) / base.width, 1.65); const viewport = page.getViewport({ scale });
    const canvas = el('canvas'); const ratio = Math.min(window.devicePixelRatio || 1, 1.5);
    canvas.width = Math.floor(viewport.width * ratio); canvas.height = Math.floor(viewport.height * ratio);
    canvas.style.width = `${viewport.width}px`; canvas.style.height = `${viewport.height}px`;
    const context = canvas.getContext('2d'); context.setTransform(ratio, 0, 0, ratio, 0, 0);
    await page.render({ canvasContext: context, viewport }).promise;
    wrapper.replaceChildren(canvas);
    cache.set(pageNo, canvas);
    while (cache.size > 6) {
      const oldest = [...cache.keys()].filter((number) => number !== pageNo).sort((a, b) => (lastUsed.get(a) || 0) - (lastUsed.get(b) || 0))[0];
      if (!oldest) break; cache.delete(oldest); byId(`pdf-page-${oldest}`)?.replaceChildren(el('div', 'pdf-placeholder', ' '));
    }
  };
  currentPdfRender = new IntersectionObserver((entries) => {
    entries.forEach((entry) => {
      if (entry.isIntersecting) {
        renderPage(entry.target).catch((error) => showToast(`Could not render PDF page: ${error.message}`));
        const pageNo = Number(entry.target.dataset.page); setPage(pageNo - 1, model.pageCount, 'Page', false);
      }
    });
  }, { root: host, threshold: 0.35 });
  stage.querySelectorAll('.pdf-page').forEach((page) => currentPdfRender.observe(page));
  const saved = state.currentPage;
  if (saved > 0) setTimeout(() => byId(`pdf-page-${saved + 1}`)?.scrollIntoView({ block: 'start' }), 0);
}

async function searchableText(model) {
  if (model.kind !== 'pdf') return model.text || '';
  const parts = [];
  for (let page = 1; page <= model.pageCount; page++) {
    let text = model.textCache.get(page);
    if (text === undefined) {
      const content = await (await model.pdf.getPage(page)).getTextContent();
      text = content.items.map((item) => item.str || '').join(' '); model.textCache.set(page, text);
    }
    parts.push({ page: page - 1, text });
  }
  return parts;
}
async function runSearch(query) {
  const request = ++searchRequest;
  const modelEntry = state.cache.get(state.activePath);
  if (!modelEntry || !query.trim()) { state.searchMatches = []; byId('searchCount').textContent = ''; clearHighlights(); return; }
  const model = await modelEntry.promise; if (state.activePath !== model.path) return;
  const needle = query.toLocaleLowerCase(); const results = [];
  if (model.kind === 'pdf') {
    const pages = await searchableText(model);
    pages.forEach(({ page, text }) => { let from = 0; const lower = text.toLocaleLowerCase(); while ((from = lower.indexOf(needle, from)) !== -1) { results.push({ page }); from += needle.length; } });
  } else {
    const text = (model.text || '').toLocaleLowerCase(); let from = 0;
    while ((from = text.indexOf(needle, from)) !== -1) { results.push({ page: 0 }); from += needle.length; }
  }
  if (request !== searchRequest) return;
  state.searchMatches = results; state.searchIndex = 0; updateSearchLabel();
  if (results.length) setPage(results[0].page, model.kind === 'pdf' ? model.pageCount : model.kind === 'pptx' ? model.slides.length : 1, model.kind === 'pdf' ? 'Page' : 'Slide');
  highlightActiveSearch();
}
function updateSearchLabel() {
  const count = state.searchMatches.length;
  byId('searchCount').textContent = byId('searchInput').value ? (count ? `${state.searchIndex + 1} of ${count}` : 'No matches') : '';
  byId('prevMatch').classList.toggle('hidden', !byId('searchInput').value);
  byId('nextMatch').classList.toggle('hidden', !byId('searchInput').value);
  byId('prevMatch').disabled = count === 0; byId('nextMatch').disabled = count === 0;
}
function moveMatch(step) {
  const count = state.searchMatches.length; if (!count) return;
  state.searchIndex = (state.searchIndex + step + count) % count; updateSearchLabel();
  const match = state.searchMatches[state.searchIndex]; const model = state.cache.get(state.activePath);
  model?.promise.then((document) => setPage(match.page, document.kind === 'pdf' ? document.pageCount : document.kind === 'pptx' ? document.slides.length : 1, document.kind === 'pdf' ? 'Page' : 'Slide'));
}
function highlightActiveSearch() {
  const query = byId('searchInput').value.trim(); if (!query) return;
  if (extension(state.activePath) === 'pdf') return;
  const node = byId(`slide-${state.currentPage + 1}`) || byId('readerContent');
  const textEls = node.querySelectorAll('.slide-text, .text-sheet.raw, .text-sheet.prose, td, th');
  for (const item of textEls) {
    if (!item.dataset.originalHTML) item.dataset.originalHTML = item.innerHTML;
    item.innerHTML = item.dataset.originalHTML;
    const walker = document.createTreeWalker(item, NodeFilter.SHOW_TEXT);
    const nodes = []; while (walker.nextNode()) nodes.push(walker.currentNode);
    for (const textNode of nodes) {
      const text = textNode.nodeValue || ''; const lower = text.toLocaleLowerCase(); const needle = query.toLocaleLowerCase();
      if (!lower.includes(needle)) continue;
      const fragment = document.createDocumentFragment(); let start = 0; let found;
      while ((found = lower.indexOf(needle, start)) !== -1) {
        fragment.append(document.createTextNode(text.slice(start, found)));
        const mark = el('mark', '', text.slice(found, found + query.length)); fragment.append(mark); start = found + query.length;
      }
      fragment.append(document.createTextNode(text.slice(start))); textNode.replaceWith(fragment);
    }
  }
}
function clearHighlights() {
  for (const item of byId('readerContent').querySelectorAll('[data-original-html]')) {
    item.innerHTML = item.dataset.originalHtml; delete item.dataset.originalHtml;
  }
}

function wireEvents() {
  byId('openButton').addEventListener('click', openDialog); byId('welcomeOpen').addEventListener('click', openDialog);
  byId('addBlock').addEventListener('click', () => promptBlock('Create a block', '', (name) => {
    if (!name) return; const block = { id: crypto.randomUUID(), name, files: [], openPaths: [] }; state.blocks.push(block); state.currentBlockId = block.id; state.tabs = []; state.activePath = ''; scheduleSave(); renderSidebar(); drawTabs(); renderActiveDocument();
  }));
  byId('previousPage').addEventListener('click', () => movePage(-1)); byId('nextPage').addEventListener('click', () => movePage(1));
  byId('prevMatch').addEventListener('click', () => moveMatch(-1)); byId('nextMatch').addEventListener('click', () => moveMatch(1));
  byId('powerPointButton').addEventListener('click', async () => {
    const message = await window.still.openPowerPoint(state.activePath); if (message) showToast(message, 5000);
  });
  byId('externalButton').addEventListener('click', async () => {
    const message = await window.still.openExternal(state.activePath); if (message) showToast(message, 5000);
  });
  let queryTimer;
  byId('searchInput').addEventListener('input', () => { clearTimeout(queryTimer); queryTimer = setTimeout(() => runSearch(byId('searchInput').value), 250); });
  byId('searchInput').addEventListener('keydown', (event) => { if (event.key === 'Enter') moveMatch(event.shiftKey ? -1 : 1); });
  window.addEventListener('keydown', (event) => {
    if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'o') { event.preventDefault(); openDialog(); return; }
    if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'f') { event.preventDefault(); byId('searchInput').focus(); return; }
    if (event.altKey || event.ctrlKey || event.metaKey) return;
    if (document.activeElement === byId('searchInput')) return;
    if (event.key === 'ArrowLeft') { event.preventDefault(); movePage(-1); }
    if (event.key === 'ArrowRight') { event.preventDefault(); movePage(1); }
  });
  window.still.onFiles((files) => { if (stateReady) openDocuments(files); else incomingFiles.push(...files); });
  window.addEventListener('dragover', (event) => { event.preventDefault(); });
  window.addEventListener('drop', (event) => {
    event.preventDefault(); const files = [...event.dataTransfer.files].map((file) => window.still.pathForFile(file)).filter(Boolean); openDocuments(files);
  });
}
async function openDialog() { const files = await window.still.openFiles(); if (files.length) openDocuments(files); }

async function start() {
  wireEvents();
  const saved = await window.still.loadState();
  state.blocks = saved?.blocks || []; state.currentBlockId = saved?.currentBlockId || ''; state.activePath = saved?.activePath || '';
  state.recent = saved?.recent || []; state.positions = saved?.positions || {};
  ensureBlock(); renderSidebar();
  const block = activeBlock(); state.tabs = (block.openPaths || []).map((file) => ({ path: file, title: basename(file) })).filter((tab) => supported.has(extension(tab.path)));
  if (!state.tabs.some((tab) => tab.path === state.activePath)) state.activePath = state.tabs[0]?.path || '';
  stateReady = true; drawTabs(); renderActiveDocument();
  if (incomingFiles.length) { const queued = [...new Set(incomingFiles)]; incomingFiles = []; await openDocuments(queued); }
  scheduleSave();
}

start().catch((error) => showToast(`STILL could not start: ${error.message}`, 8000));
