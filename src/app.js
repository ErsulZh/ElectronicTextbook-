import { PageFlip } from '/node_modules/page-flip/dist/js/page-flip.module.js';

// Keep PDF.js compatible with browsers that do not yet expose this Map helper.
if (!Map.prototype.getOrInsertComputed) {
  Object.defineProperty(Map.prototype, 'getOrInsertComputed', {
    value(key, createValue) {
      if (!this.has(key)) this.set(key, createValue(key));
      return this.get(key);
    },
    configurable: true
  });
}

// Keep the file picker and text reader usable even if PDF.js cannot start.
let pdfLibrary;
async function loadPdfLibrary() {
  if (pdfLibrary) return pdfLibrary;
  const modern = typeof Iterator !== 'undefined' && Promise.withResolvers && Uint8Array.fromBase64;
  const paths = modern ? ['/node_modules/pdfjs-dist/build/', '/reader-compat/'] : ['/reader-compat/'];
  for (const base of paths) {
    try {
      const lib = await import(base + 'pdf.mjs');
      lib.GlobalWorkerOptions.workerSrc = base + 'pdf.worker.mjs';
      pdfLibrary = lib;
      return lib;
    } catch (error) { console.warn('Модуль PDF недоступен', error); }
  }
  throw new Error('Не удалось загрузить модуль чтения PDF. Обновите страницу и проверьте соединение.');
}
const $ = selector => document.querySelector(selector);
const cleanText = value => value.replace(/\s+/g, ' ').trim();
let supportedExtensions = new Set(['.pdf', '.docx', '.docm', '.dotx', '.dotm', '.doc', '.dot', '.docb', '.odt', '.rtf', '.txt', '.md', '.html', '.htm', '.epub']);
let formatByExtension = new Map(), serverCapabilities = null;
let pages = [], toc = [], pageFlip = null, importing = false, sourceBlocks = [], documentLayout = null, documentTocHints = [];
let importNotices = [], resizeTimer = null, importNoticeTimer = null, importNoticeHideTimer = null;
const renderedPdfPages = new Set();
let sessionToken = null, currentImportId = null;
let activePdf = null;
const maxCacheBytes = 24 * 1024 * 1024;
const recentPdfs = new Map();
const cacheLifetime = 10 * 60 * 1000;

void loadFormatSupport();

async function loadFormatSupport() {
  try {
    const response = await fetch('/src/format-support.json', { cache: 'no-store' });
    const data = await response.json();
    if (!response.ok || !Array.isArray(data.formats)) throw new Error('Файл поддержки форматов недоступен.');
    formatByExtension = new Map(data.formats.flatMap(format => format.extensions.map(extension => [extension, format])));
    supportedExtensions = new Set(formatByExtension.keys());
    $('#fileInput').accept = [...supportedExtensions].join(',');
    renderFormatSupport(data.formats);
  } catch (error) {
    console.warn('Не удалось загрузить информацию о форматах:', error);
  }
}

async function getServerCapabilities() {
  if (serverCapabilities) return serverCapabilities;
  const response = await fetch('/api/capabilities', { cache: 'no-store' });
  const data = await response.json();
  if (!response.ok) throw new Error('Не удалось проверить поддержку Microsoft Word.');
  serverCapabilities = data;
  return data;
}

function renderFormatSupport(formats) {
  const list = $('#supportedFormats');
  if (list) list.textContent = formats.flatMap(format => format.extensions).map(extension => extension.slice(1).toUpperCase()).join(' · ');
  const table = $('#formatSupportTable');
  if (!table) return;
  table.innerHTML = formats.map(format => `<tr><td>${format.label}</td><td>${formatStatusLabel(format.status)}</td><td>${format.preserves}</td><td>${format.limitation}</td></tr>`).join('');
}

function formatStatusLabel(status) {
  return ({ supported: 'Поддерживается', limited: 'Ограниченно', 'requires-word': 'Нужен Word' })[status] || 'Неизвестно';
}

$('#tocToggle').onclick = () => setTocPanelVisibility($('#tocPanel').hidden, { moveFocus: true });
$('#closeToc').onclick = () => setTocPanelVisibility(false, { moveFocus: true });
$('#tocSearch').oninput = filterToc;
const narrowViewport = window.matchMedia('(max-width: 799px)');
narrowViewport.addEventListener('change', event => { setTocPanelVisibility(!event.matches); });

const uploadCard = document.querySelector('.upload-card');
if (uploadCard) {
  ['dragenter', 'dragover'].forEach(type => uploadCard.addEventListener(type, event => {
    event.preventDefault();
    if (!importing) uploadCard.classList.add('is-drop-target');
  }));
  ['dragleave', 'drop'].forEach(type => uploadCard.addEventListener(type, event => {
    event.preventDefault();
    uploadCard.classList.remove('is-drop-target');
  }));
  uploadCard.addEventListener('drop', event => {
    const [file] = event.dataTransfer?.files || [];
    if (file) importFile(file);
  });
}

async function getSessionToken() {
  if (sessionToken) return sessionToken;
  const response = await fetch('/api/session', { cache: 'no-store' });
  const data = await response.json();
  if (!response.ok || !data.token) throw new Error('Не удалось установить защищённое соединение с локальным сервером. Перезапустите сайт.');
  sessionToken = data.token;
  return sessionToken;
}

async function releaseImport(id) {
  if (!id || !sessionToken) return;
  try {
    await fetch(`/api/import/${encodeURIComponent(id)}`, {
      method: 'DELETE',
      headers: { 'X-Textbook-Token': sessionToken },
      keepalive: true
    });
  } catch (_) {
    // The server removes stale imports automatically; a failed cleanup request must not interrupt reading.
  }
}

async function disposePdf(pdf) {
  try { await pdf?.destroy?.(); } catch (_) { /* A closed PDF worker needs no further action. */ }
}

// Only reuse a conversion for identical bytes and the same import format.
async function conversionKey(file, extension) {
  if (!/^\.(docx?|doc[mb]|dot[mx]?|rtf|odt)$/.test(extension) ||
      !window.crypto?.subtle || file.size > 25 * 1024 * 1024) return null;
  try {
    const digest = await crypto.subtle.digest('SHA-256', await file.arrayBuffer());
    return extension + ':' + Array.from(new Uint8Array(digest)).join('-');
  } catch (_) { return null; }
}

async function rememberPdf(key, pdf) {
  try {
    // Let PDF.js finish its own range requests. Never download the PDF twice.
    const { length } = await pdf.getDownloadInfo();
    if (!length || length > maxCacheBytes || pdf !== activePdf) return;
    const data = await pdf.getData();
    if (data.length !== length || pdf !== activePdf) return;
    const blob = new Blob([data], { type: 'application/pdf' });
    let size = blob.size;
    for (const entry of recentPdfs.values()) size += entry.blob.size;
    for (const [oldKey, entry] of recentPdfs) {
      if (size <= maxCacheBytes) break;
      size -= entry.blob.size;
      recentPdfs.delete(oldKey);
    }
    const entry = { blob, expires: Date.now() + cacheLifetime };
    recentPdfs.set(key, entry);
    setTimeout(() => {
      if (recentPdfs.get(key) === entry) recentPdfs.delete(key);
    }, cacheLifetime);
  } catch (_) { /* Closing a book during download cancels caching. */ }
}

async function openSource(file, extension, key) {
  if (extension === '.pdf' && file.size <= 25 * 1024 * 1024) {
    const signature = new Uint8Array(await file.slice(0, 5).arrayBuffer());
    if (String.fromCharCode(...signature) !== '%PDF-') throw new Error('Расширение PDF не соответствует содержимому файла.');
    return { name: file.name, pdfBlob: file };
  }
  const cached = recentPdfs.get(key);
  if (cached && cached.expires > Date.now()) {
    return { name: file.name, pdfBlob: cached.blob, renderMode: 'original-layout' };
  }
  const format = formatByExtension.get(extension);
  if (format?.status === 'requires-word') {
    const capabilities = await getServerCapabilities();
    if (!capabilities.wordConversionAvailable) throw new Error(`Для ${format.label} нужен установленный Microsoft Word. Сохраните файл как DOCX или PDF либо установите Word.`);
  }
  const token = await getSessionToken();
  const response = await fetch(`/api/import?name=${encodeURIComponent(file.name)}`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/octet-stream', 'X-Textbook-Token': token },
    body: file
  });
  let imported;
  try { imported = await response.json(); } catch (_) {
    throw new Error('Сервер не смог завершить обработку. Возможно, книге не хватило памяти сервера. Попробуйте PDF или файл меньшего размера.');
  }
  if (!response.ok) throw new Error(imported.error || 'Сервер не смог прочитать файл.');
  return imported;
}

function setTocPanelVisibility(open, { moveFocus = false } = {}) {
  const panel = $('#tocPanel');
  const toggle = $('#tocToggle');
  panel.hidden = !open;
  toggle.setAttribute('aria-expanded', String(open));
  if (!moveFocus) return;
  if (open) requestAnimationFrame(() => $('#tocSearch').focus());
  else toggle.focus();
}

function applyPreparedBook(prepared) {
  pages = prepared.pages;
  toc = prepared.toc;
  sourceBlocks = prepared.sourceBlocks;
  documentLayout = prepared.documentLayout;
  documentTocHints = prepared.documentTocHints;
  importNotices = prepared.importNotices;
  activePdf = prepared.pdf;
}

function captureBookState() {
  return { pages, toc, sourceBlocks, documentLayout, documentTocHints, importNotices, pdf: activePdf };
}

async function importFile(selectedFile) {
  if (importing) return;
  const extension = `.${selectedFile.name.split('.').pop()?.toLowerCase() || ''}`;
  if (!supportedExtensions.has(extension)) {
    alert('Этот формат пока не поддерживается. Откройте таблицу «Поддержка форматов» на стартовой странице.');
    return;
  }
  importing = true;
  $('#loading p').textContent = /^\.docx?$/.test(extension)
    ? 'Первое открытие большой книги с формулами может занять несколько минут.'
    : 'Анализируем документ и создаём удобные страницы.';
  $('#loading').hidden = false;
  $('#fileInput').disabled = true;
  const previousState = captureBookState();
  let importedId = null;
  let prepared = null;
  try {
    const key = await conversionKey(selectedFile, extension);
    const imported = await openSource(selectedFile, extension, key);
    importedId = imported.id;
    const loading = imported.pdfUrl || imported.pdfBlob ? loadPdf(imported) : loadDocument(imported);
    const timeoutMs = imported.renderMode === 'original-layout' ? 180000 : 90000;
    const timeoutError = new Error('Превышено время ожидания. Попробуйте открыть другой файл.');
    let timeoutId;
    const timeout = new Promise((_, reject) => { timeoutId = setTimeout(() => reject(timeoutError), timeoutMs); });
    try {
      prepared = await Promise.race([loading, timeout]);
    } catch (error) {
      if (error === timeoutError) void loading.then(lateBook => disposePdf(lateBook.pdf)).catch(() => {});
      throw error;
    } finally {
      clearTimeout(timeoutId);
    }
    const previousPdf = previousState.pdf;
    applyPreparedBook(prepared);
    document.title = `${imported.name} — Электронный учебник`;
    $('#welcome').hidden = true;
    $('#reader').hidden = false;
    setTocPanelVisibility(!narrowViewport.matches);
    renderToc();
    renderImportNotice();
    createBook();
    if (activePdf) void populatePdfToc(activePdf, imported.renderMode === 'original-layout');
    if (key && imported.pdfUrl && imported.renderMode === 'original-layout') void rememberPdf(key, activePdf);
    const previousImportId = currentImportId;
    currentImportId = imported.id;
    if (previousImportId && previousImportId !== currentImportId) void releaseImport(previousImportId);
    if (previousPdf && previousPdf !== activePdf) void disposePdf(previousPdf);
  } catch (error) {
    if (prepared?.pdf && prepared.pdf !== previousState.pdf) void disposePdf(prepared.pdf);
    applyPreparedBook(previousState);
    if (importedId) void releaseImport(importedId);
    alert(`Не удалось открыть файл. Проверьте формат документа.\n\n${error.message}`);
  } finally {
    importing = false;
    $('#loading').hidden = true;
    $('#fileInput').disabled = false;
  }
}

async function loadDocument(file) {
  const model = file.document;
  if (!model?.blocks?.length) throw new Error('Сервер не вернул модель документа. Попробуйте открыть файл ещё раз.');
  const nextImportNotices = [...(file.notices || []), ...(model.notices || [])];
  const nextTocHints = model.tocHints || [];
  const holder = document.createElement('div');
  model.blocks.forEach(block => {
    const template = document.createElement('template');
    template.innerHTML = sanitizeImportedHtml(block.html || '');
    holder.append(template.content);
  });
  const nextBlocks = collectSourceBlocks(holder);
  const nextLayout = getPageLayout();
  let { pages: nextPages, toc: nextToc } = paginateDocument(nextBlocks, nextLayout, nextTocHints);
  if (nextPages.length > 1200) throw new Error('После разбиения получилось больше 1200 страниц. Разделите материал на части.');
  if (!nextPages.length) nextPages = [{ type: 'html', html: '<h1>Документ</h1><p>В файле нет отображаемого текста.</p>' }];
  nextToc = nextToc.filter(item => item.page < nextPages.length);
  if (!nextToc.length) nextToc = [{ title: 'Начало документа', level: 1, page: 0 }];
  return { pages: nextPages, toc: nextToc, sourceBlocks: nextBlocks, documentLayout: nextLayout, documentTocHints: nextTocHints, importNotices: nextImportNotices, pdf: null };
}

function sanitizeImportedHtml(html) {
  const holder = document.createElement('div');
  holder.innerHTML = html;
  holder.querySelectorAll('script,style,iframe,object,embed,form,link,meta,xml').forEach(node => node.remove());
  holder.querySelectorAll('*').forEach(node => [...node.attributes].forEach(attribute => {
    if (attribute.name === 'style' || attribute.name.startsWith('on') || /^javascript:/i.test(attribute.value)) node.removeAttribute(attribute.name);
  }));
  holder.querySelectorAll('[src], [srcset], [href]').forEach(node => {
    for (const name of ['src', 'srcset', 'href']) {
      const value = node.getAttribute(name);
      if (!value) continue;
      if (!value.startsWith('/api/asset/') && !value.startsWith('#')) node.removeAttribute(name);
    }
  });
  return holder.innerHTML;
}

function collectSourceBlocks(holder) {
  return [...holder.childNodes].flatMap(normalizeSourceNode)
    .filter(node => cleanText(node.textContent) || node.querySelector?.('img,table'));
}

function normalizeSourceNode(node) {
  if (node.nodeType === Node.TEXT_NODE) {
    const text = cleanText(node.textContent || '');
    if (!text) return [];
    const paragraph = document.createElement('p');
    paragraph.textContent = text;
    return expandBlock(paragraph);
  }
  if (node.nodeType !== Node.ELEMENT_NODE) return [];
  const tag = node.tagName.toUpperCase();
  if (['DIV', 'SECTION', 'ARTICLE', 'MAIN', 'BODY', 'CENTER', 'FONT'].includes(tag) && node.children.length) {
    return [...node.childNodes].flatMap(normalizeSourceNode);
  }
  if (tag === 'UL' || tag === 'OL') return splitList(node);
  return expandBlock(node);
}

function expandBlock(block) {
  block.querySelectorAll('img').forEach(image => image.removeAttribute('style'));
  if (block.tagName === 'TABLE' || block.tagName === 'UL' || block.tagName === 'OL') return [block];
  const text = cleanText(block.textContent || '');
  if (!['P', 'LI'].includes(block.tagName) || block.querySelector('img,table') || text.length < 720) return [block];
  return splitTextBlock(block, 420);
}

function splitTextBlock(block, limit = 420) {
  const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
  const textNodes = [];
  while (walker.nextNode()) if (walker.currentNode.nodeValue.trim()) textNodes.push(walker.currentNode);
  if (!textNodes.length) return [block];
  const parts = [];
  let part, length;
  const startPart = () => {
    part = block.cloneNode(false);
    if (parts.length) part.classList.add('continued-paragraph');
    length = 0;
    parts.push(part);
  };
  const appendToken = (textNode, token) => {
    const ancestors = [];
    for (let parent = textNode.parentElement; parent && parent !== block; parent = parent.parentElement) ancestors.unshift(parent);
    let target = part;
    ancestors.forEach(original => {
      const copy = original.cloneNode(false);
      target.append(copy);
      target = copy;
    });
    target.append(document.createTextNode(token));
  };
  startPart();
  textNodes.forEach(textNode => {
    textNode.nodeValue.split(/(\s+)/).filter(Boolean).forEach(token => {
      const maxTokenPart = Math.max(24, Math.floor(limit * 0.75));
      const tokenParts = /\S/.test(token) && token.length > maxTokenPart
        ? token.match(new RegExp(`.{1,${maxTokenPart}}`, 'g')) || [token]
        : [token];
      tokenParts.forEach(partText => {
        const isWord = /\S/.test(partText);
        if (isWord && length + partText.length > limit && length > limit * 0.45) startPart();
        appendToken(textNode, partText);
        length += partText.length;
      });
    });
  });
  if (parts.length > 1 && cleanText(parts.at(-1).textContent).length < 48) {
    const last = parts.pop();
    parts.at(-1).append(...last.childNodes);
  }
  return parts;
}

function splitTable(table, rowsPerPart = 6) {
  const rows = [...table.rows];
  const headerRows = table.tHead ? [...table.tHead.rows] : (rows[0]?.cells.length && [...rows[0].cells].every(cell => cell.tagName === 'TH') ? [rows[0]] : []);
  const bodyRows = rows.filter(row => !headerRows.includes(row));
  if (bodyRows.length <= rowsPerPart) return [table];
  const tables = [];
  for (let start = 0; start < bodyRows.length; start += rowsPerPart) {
    const copy = table.cloneNode(false);
    if (headerRows.length) {
      const head = document.createElement('thead');
      headerRows.forEach(row => head.append(row.cloneNode(true)));
      copy.append(head);
    }
    const body = document.createElement('tbody');
    bodyRows.slice(start, start + rowsPerPart).forEach(row => body.append(row.cloneNode(true)));
    copy.append(body);
    tables.push(copy);
  }
  return tables;
}

function splitList(list, itemsPerPart = 6, itemTextLimit = 420) {
  const items = [...list.children].filter(item => item.tagName === 'LI');
  const itemParts = items.flatMap((item, itemIndex) => {
    const fragments = cleanText(item.textContent).length > itemTextLimit
      ? splitTextBlock(item, itemTextLimit)
      : [item.cloneNode(true)];
    return fragments.map((fragment, fragmentIndex) => ({ fragment, itemIndex, continuation: fragmentIndex > 0 }));
  });
  if (itemParts.length <= itemsPerPart && itemParts.length === items.length) return [list];
  const chunks = [];
  const initialStart = Number(list.getAttribute('start')) || 1;
  for (let start = 0; start < itemParts.length; start += itemsPerPart) {
    const copy = list.cloneNode(false);
    const chunk = itemParts.slice(start, start + itemsPerPart);
    if (copy.tagName === 'OL') copy.setAttribute('start', String(initialStart + chunk[0].itemIndex));
    chunk.forEach(({ fragment, itemIndex, continuation }) => {
      if (copy.tagName === 'OL' && continuation) fragment.setAttribute('value', String(initialStart + itemIndex));
      copy.append(fragment);
    });
    chunks.push(copy);
  }
  return chunks;
}

function getPageLayout() {
  const readingArea = document.querySelector('.reading-area');
  const readerWidth = readingArea?.clientWidth || 0;
  const availableWidth = readerWidth > 320
    ? readerWidth
    : Math.max(360, window.innerWidth - (window.innerWidth > 760 ? 300 : 0));
  const narrow = availableWidth <= 760;
  const availableHeight = Math.max(500, (readingArea?.clientHeight || window.innerHeight) - (narrow ? 40 : 34));
  // The reader has no header or footer controls: reserve only a narrow frame around the book.
  const maxPageHeight = Math.min(960, Math.floor(availableHeight * (narrow ? 0.90 : 0.97)));
  const totalWidth = Math.min(availableWidth * (narrow ? 0.92 : 0.95), narrow ? 660 : 1450);
  const idealWidth = Math.floor(maxPageHeight / Math.SQRT2);
  const maxPageWidth = Math.floor(totalWidth / (narrow ? 1 : 2));
  const width = Math.max(280, Math.min(720, idealWidth, maxPageWidth));
  return {
    width,
    height: Math.max(410, Math.min(960, maxPageHeight, Math.floor(width * Math.SQRT2))),
    portrait: narrow
  };
}

function isHeadingNode(node) {
  return /^H[1-6]$/.test(node?.tagName || '');
}

function hasBodyContent(nodes) {
  return nodes.some(node => !isHeadingNode(node) && (cleanText(node.textContent || '') || node.querySelector?.('img,table')));
}

function paginateDocument(blocks, layout, tocHints = []) {
  const probe = document.createElement('article');
  probe.className = 'book-page pagination-probe';
  probe.style.width = `${layout.width}px`;
  probe.style.height = `${layout.height}px`;
  const content = document.createElement('div');
  content.className = 'book-content';
  probe.append(content);
  document.body.append(probe);

  const result = [];
  const topics = [];
  const contentsIndex = blocks.findIndex(block => isContentsHeading(cleanText(block.textContent)));
  const bodyStartIndex = contentsIndex < 0 ? 0 : findBodyStartIndex(blocks, contentsIndex);
  const hintsByTitle = new Map(tocHints.map(hint => [cleanText(hint.title), hint]));
  let current = [];
  const flush = () => {
    if (!current.length) return;
    result.push({ type: 'html', html: current.map(node => node.outerHTML).join('') });
    current = [];
    content.replaceChildren();
  };
  const fits = () => content.scrollHeight <= content.clientHeight + 1;

  const queue = [];
  blocks.forEach((source, index) => {
    const candidate = index >= bodyStartIndex ? getTopic(source, hintsByTitle, contentsIndex < 0 || index >= bodyStartIndex) : null;
    queue.push({ node: source, topic: candidate });
  });

  while (queue.length) {
    const entry = queue.shift();
    // A chapter heading must stay with the following subheading or text. Without this
    // guard a new topic after a chapter may leave a nearly empty page containing only
    // "4-ТАРАУ" or another heading.
    if (entry.topic && current.length && hasBodyContent(current) && content.scrollHeight > content.clientHeight * 0.62) flush();
    let node = entry.node.cloneNode(true);
    if (entry.topic && !isHeadingNode(node)) {
      const heading = document.createElement(`h${Math.min(Math.max(entry.topic.level || 1, 1), 6)}`);
      heading.className = 'inferred-heading';
      heading.innerHTML = node.innerHTML;
      node = heading;
    }
    content.append(node);
    if (!fits() && current.length) {
      content.removeChild(node);
      flush();
      queue.unshift(entry);
      continue;
    }
    if (!fits()) {
      content.removeChild(node);
      const fragments = splitOversizedBlock(entry.node);
      if (fragments.length > 1) {
        queue.unshift(...fragments.map((fragment, index) => ({ node: fragment, topic: index === 0 ? entry.topic : null })));
        continue;
      }
      node.classList.add('fit-reduction');
      content.append(node);
      if (!fits()) {
        content.removeChild(node);
        const emergencyFragments = splitOversizedBlock(entry.node, true);
        if (emergencyFragments.length > 1) {
          queue.unshift(...emergencyFragments.map((fragment, index) => ({ node: fragment, topic: index === 0 ? entry.topic : null })));
          continue;
        }
        node.classList.add('force-fit');
        content.append(node);
        if (!fits()) {
          content.removeChild(node);
          const plainText = cleanText(entry.node.textContent || '');
          if (plainText) {
            const fallback = document.createElement('p');
            fallback.textContent = plainText;
            const textFragments = splitTextBlock(fallback, 120);
            if (textFragments.length > 1) {
              queue.unshift(...textFragments.map((fragment, index) => ({ node: fragment, topic: index === 0 ? entry.topic : null })));
              continue;
            }
          }
          const notice = document.createElement('p');
          notice.className = 'unrenderable-block';
          notice.textContent = 'Этот фрагмент слишком велик для страницы и не может быть показан без обрезания. Разделите исходный документ на части.';
          content.append(notice);
        }
      }
    }
    if (entry.topic) topics.push({ ...entry.topic, page: result.length });
    current.push(node);
  }
  flush();
  probe.remove();
  return { pages: result, toc: topics };
}

function splitOversizedBlock(block, emergency = false) {
  const tag = block.tagName?.toUpperCase();
  if (['P', 'LI', 'H1', 'H2', 'H3', 'H4'].includes(tag)) return splitTextBlock(block, 220);
  if (tag === 'UL' || tag === 'OL') return splitList(block, 1, emergency ? 120 : 220);
  if (tag === 'TABLE') {
    if (block.rows.length > 2) return splitTable(block, 1);
    return tableRowAsParagraphs(block);
  }
  const text = cleanText(block.textContent || '');
  if (text) {
    const paragraph = document.createElement('p');
    paragraph.textContent = text;
    return splitTextBlock(paragraph, 220);
  }
  return [block];
}

function tableRowAsParagraphs(table) {
  const headerRow = table.tHead?.rows[0] || ([...(table.rows[0]?.cells || [])].every(cell => cell.tagName === 'TH') ? table.rows[0] : null);
  const headers = [...(headerRow?.cells || [])].map(cell => cleanText(cell.textContent));
  const output = [];
  [...table.rows].filter(row => row !== headerRow).forEach(row => [...row.cells].forEach((cell, index) => {
    const paragraph = document.createElement('p');
    const label = headers[index] ? `${headers[index]}: ` : '';
    paragraph.textContent = `${label}${cleanText(cell.textContent)}`;
    output.push(...splitTextBlock(paragraph, 220));
  }));
  return output.length ? output : [table];
}

function isContentsHeading(text) {
  const normalized = cleanText(text).replace(/[.:—–-]+$/g, '').trim();
  return /^(мазмұны|мазмуны|содержание|оглавление|contents?|table\s+of\s+contents)$/i.test(normalized);
}

function findBodyStartIndex(blocks, contentsIndex) {
  for (let index = contentsIndex + 1; index < blocks.length; index++) {
    const node = blocks[index];
    const text = cleanText(node.textContent);
    const tag = node.tagName?.toLowerCase();
    // Word contents are often styled as H2/H3. After a contents page, only a true document
    // start (introduction, chapter, or the next H1) may establish the start of navigation.
    if (tag === 'h1' || /^(кіріспе|введение|introduction)$/i.test(text) || /^\d+\s*[-–]?\s*(тарау|глава|бөлім|chapter)(?:\s|$)/i.test(text)) return index;
  }
  return Number.POSITIVE_INFINITY;
}

function isBibliographicCitation(text) {
  // Do not use \b around Cyrillic words: JavaScript defines it only for ASCII \w.
  const hasSourceMarker = /(?:конспект(?:\s+лекций)?|университет(?:і)?|издательств\w*|isbn|reference\s+book)/i.test(text);
  const hasPublicationDetail = /(?:19|20)\d{2}\s*(?:г\.?|год(?:а)?)?/i.test(text) || /(?:тула|алматы|москва|астана)/i.test(text);
  return hasSourceMarker && hasPublicationDetail;
}

function getTopic(node, hintsByTitle = new Map(), allowInferred = true) {
  const text = cleanText(node.textContent);
  if (!text || isContentsHeading(text)) return null;
  if (isBibliographicCitation(text)) return null;
  const tag = node.tagName.toLowerCase();
  if (/^h[1-4]$/.test(tag)) return { title: text, level: Number(tag[1]) };
  if (/^h[5-6]$/.test(tag)) return { title: text, level: Number(tag[1]) };
  const hinted = hintsByTitle.get(text);
  if (hinted) return { title: text, level: hinted.level || 1 };
  if (!allowInferred) return null;
  const boldText = [...node.querySelectorAll('strong,b')].map(item => cleanText(item.textContent)).join('');
  const mostlyBold = node.tagName === 'P' && boldText.length >= text.replace(/\s/g, '').length * 0.88;
  const numbered = /^(\d+)\s*\.\s*(\d+)(?:\s*\.\s*(\d+))?\.?\s+/.exec(text);
  const chapter = /^\d+\s*[-–]?\s*(тарау|глава|бөлім|chapter)(?:\s|$)/i.test(text);
  const lesson = /^(?:лекция|дәріс|lesson|тема|тақырып|модуль|module|раздел|бөлім)\s*(?:№|n[oº.]?\s*)?\d+(?:\s|$)/i.test(text);
  const letters = (text.match(/[A-Za-zА-ЯӘІҢҒҮҰҚӨҺа-яәіңғүұқөһ]/g) || []).length;
  const capitals = (text.match(/[A-ZА-ЯӘІҢҒҮҰҚӨҺ]/g) || []).length;
  const upperCaseTitle = letters > 4 && capitals / letters > 0.62;
  if (text.length <= 230 && ((mostlyBold && (numbered || chapter || upperCaseTitle || lesson)) || lesson)) {
    const level = chapter || upperCaseTitle || lesson ? 1 : (numbered[3] ? 3 : 2);
    return { title: text, level };
  }
  return null;
}

async function loadPdf(file) {
  const pdfjsLib = await loadPdfLibrary();
  const source = file.pdfBlob ? { data: new Uint8Array(await file.pdfBlob.arrayBuffer()) } : { url: file.pdfUrl };
  const pdf = await pdfjsLib.getDocument({ ...source, isEvalSupported: false, enableXfa: false }).promise;
  try {
    if (pdf.numPages > 1200) throw new Error('PDF содержит больше 1200 страниц. Разделите материал на части.');
    const nextPages = Array.from({ length: pdf.numPages }, (_, index) => ({ type: 'pdf', pdf, pageNumber: index + 1 }));
    return { pages: nextPages, toc: [], sourceBlocks: [], documentLayout: getPageLayout(), documentTocHints: [], importNotices: [], pdf };
  } catch (error) {
    await disposePdf(pdf);
    throw error;
  }
}

// The first spread can be read while PDF.js matches printed headings to pages.
// A slow or malformed outline must not block or replace a newer book.
async function populatePdfToc(pdf, originalWordLayout) {
  const nextToc = [];
  let message = '';
  try {
    if (originalWordLayout) {
      // Word exports every paragraph marked as a heading into the PDF outline. Title pages,
      // UDC numbers and ISBNs therefore become false "chapters". A printed contents page is
      // a stronger source and is required before we create navigation for Word-layout books.
      nextToc.push(...await detectPrintedContents(pdf));
    } else {
      const outline = await pdf.getOutline();
      if (outline?.length) {
        const flatten = async (items, level = 1) => {
          for (const item of items) {
            let page = null;
            try { const destination = typeof item.dest === 'string' ? await pdf.getDestination(item.dest) : item.dest; page = destination?.[0] ? await pdf.getPageIndex(destination[0]) : null; } catch (_) { /* Skip a broken bookmark instead of linking it to page one. */ }
            if (Number.isInteger(page) && page >= 0 && page < pdf.numPages) nextToc.push({ title: item.title || 'Раздел', level, page });
            if (item.items?.length) await flatten(item.items, level + 1);
          }
        };
        await flatten(outline);
      }
      if (!nextToc.length) nextToc.push(...await detectPrintedContents(pdf));
    }
    if (!nextToc.length) message = originalWordLayout ?
      'Не найдено напечатанное содержание: автоматические темы не добавлены, чтобы не показывать случайный текст.' :
      'В PDF нет встроенного оглавления.';
  } catch (error) {
    if (pdf !== activePdf) return;
    console.warn('Не удалось прочитать содержание:', error);
    message = 'Не удалось полностью прочитать содержание. Книгу можно листать.';
  }
  if (pdf !== activePdf) return;
  if (!nextToc.length) nextToc.push({ title: 'Начало документа', level: 1, page: 0 });
  toc.push(...nextToc);
  if (message) importNotices.push(message);
  renderToc();
  updateReaderState(pageFlip?.getCurrentPageIndex?.() || 0);
  renderImportNotice();
}

function pdfTextLineDetails(items) {
  const grouped = new Map();
  const measure = document.createElement('canvas').getContext('2d');
  items.filter(item => item.str?.trim()).forEach(item => {
    const y = Math.round((item.transform?.[5] || 0) * 2) / 2;
    const row = grouped.get(y) || [];
    row.push({ x: item.transform?.[4] || 0, width: item.width || 0, fontSize: Math.abs(item.transform?.[0] || 0), text: item.str });
    grouped.set(y, row);
  });
  return [...grouped.entries()]
    .sort((a, b) => b[0] - a[0])
    .map(([y, row]) => {
      // Some PDF exporters draw fallback-font letters on top of spaces inside
      // another text run. Restore those letters at the overlapping position.
      for (const child of row) {
        if (!/^\S{1,3}$/.test(child.text)) continue;
        const parent = row.find(part => part !== child && /\s/.test(part.text)
          && child.x >= part.x && child.x + child.width <= part.x + part.width + 1);
        if (!parent) continue;
        measure.font = `${parent.fontSize || 12}px serif`;
        const fullWidth = measure.measureText(parent.text).width || 1;
        const spaces = [...parent.text].map((char, index) => char === ' ' ? index : -1).filter(index => index >= 0);
        if (!spaces.length) continue;
        const at = spaces.reduce((best, index) => {
          const position = parent.x + parent.width * measure.measureText(parent.text.slice(0, index)).width / fullWidth;
          const bestPosition = parent.x + parent.width * measure.measureText(parent.text.slice(0, best)).width / fullWidth;
          return Math.abs(position - child.x) < Math.abs(bestPosition - child.x) ? index : best;
        });
        parent.text = parent.text.slice(0, at) + child.text + parent.text.slice(at + 1);
        child.consumed = true;
      }
      let text = '';
      let previous = null;
      for (const part of row.filter(part => !part.consumed).sort((a, b) => a.x - b.x)) {
        // LibreOffice frequently emits one Kazakh glyph as a separate PDF text item.
        // Its bounding box touches its neighbours, unlike a real inter-word gap.
        const gap = previous ? part.x - (previous.x + previous.width) : 0;
        if (previous && gap > Math.max(1, Math.min(previous.fontSize, part.fontSize) * 0.18)
          && !/\s$/.test(text) && !/^\s/.test(part.text)) text += ' ';
        text += part.text;
        previous = part;
      }
      return { y, text: cleanText(text) };
    })
    .filter(line => line.text);
}

function parsePrintedPageNumber(value) {
  const compact = value.replace(/\s/g, '');
  return /^\d{1,4}$/.test(compact) ? Number(compact) : null;
}

function parsePrintedContentsEntry(line) {
  const match = /^(.*?\S)\s+(\d(?:\s*\d){0,3})\s*$/.exec(line);
  if (!match) return null;
  const title = cleanText(match[1].replace(/[.·•…\s]+$/g, ''));
  const printedPage = parsePrintedPageNumber(match[2]);
  const letters = (title.match(/[A-Za-zА-ЯӘІҢҒҮҰҚӨҺа-яәіңғүұқөһ]/g) || []).length;
  // Tables may vertically centre the title while its section and page numbers
  // are on the line above. The following lines complete this numbered entry.
  const numberedOnly = /^\d+(?:\s*\.\s*\d+)+\.?$/.test(title);
  if (!printedPage || (!numberedOnly && (title.length < 4 || letters < 3))) return null;
  return { title, printedPage };
}

function isStandalonePrintedNumber(text) {
  return parsePrintedPageNumber(text) !== null;
}

function isDocumentBodyStart(text) {
  const normalized = cleanText(text).replace(/^\d+\s+/, '');
  return /^(кіріспе|введение|introduction)(?:\s|$)/i.test(normalized)
    || /^\d+\s*[-–.]?\s*(тарау|глава|бөлім|chapter)(?:\s|$)/i.test(normalized);
}

function isContentsContinuation(text) {
  const letters = (text.match(/[A-Za-zА-ЯӘІҢҒҮҰҚӨҺа-яәіңғүұқөһ]/g) || []).length;
  return text.length >= 3 && text.length <= 240 && letters >= 3 && !isContentsHeading(text);
}

function appendTocText(left, right) {
  const joined = cleanText(`${left} ${right}`)
    .replace(/\s+([,.;:])/g, '$1')
    .replace(/-\s+(?=[A-Za-zА-ЯӘІҢҒҮҰҚӨҺа-яәіңғүұқөһ])/g, '-');
  return joined.slice(0, 260);
}

async function detectPrintedContents(pdf) {
  const entries = [];
  let contentsStarted = false;
  let contentsStartPage = 0;
  let contentsEndPage = 0;
  let activeEntry = null;
  let pendingTitle = '';
  let consecutiveNonEntries = 0;
  const commitActive = () => {
    if (!activeEntry) return;
    const title = cleanText(activeEntry.title);
    if (title.length >= 4 && !isContentsHeading(title)) entries.push({ title, printedPage: activeEntry.printedPage });
    activeEntry = null;
  };
  const finish = () => {
    commitActive();
    const unique = new Map();
    entries.forEach(entry => unique.set(`${entry.title.toLocaleLowerCase()}|${entry.printedPage}`, entry));
    return [...unique.values()];
  };
  const resolve = async () => {
    const rawEntries = finish();
    if (rawEntries.length < 2) return [];
    return mapPrintedContentsToPages(pdf, rawEntries, contentsEndPage);
  };

  // A contents block may occupy several consecutive leaves. We do not treat each page
  // break as a topic: it ends only at a real body heading or after unrelated body text.
  for (let pageNumber = 1; pageNumber <= Math.min(pdf.numPages, 32); pageNumber++) {
    const pdfPage = await pdf.getPage(pageNumber);
    const details = pdfTextLineDetails((await pdfPage.getTextContent()).items);
    let firstLineIndex = 0;
    if (!contentsStarted) {
      const headingIndex = details.findIndex(line => isContentsHeading(line.text));
      if (headingIndex < 0) continue;
      contentsStarted = true;
      contentsStartPage = pageNumber;
      firstLineIndex = headingIndex + 1;
    }

    const entriesBeforePage = entries.length;
    let previousLine = null;
    for (let index = firstLineIndex; index < details.length; index++) {
      const line = details[index];
      const text = line.text;
      const verticalGap = previousLine ? previousLine.y - line.y : 0;
      previousLine = line;
      if (isContentsHeading(text) || isStandalonePrintedNumber(text)) continue;

      const parsed = parsePrintedContentsEntry(text);
      if (parsed) {
        contentsEndPage = pageNumber;
        commitActive();
        activeEntry = { title: pendingTitle ? appendTocText(pendingTitle, parsed.title) : parsed.title, printedPage: parsed.printedPage };
        pendingTitle = '';
        consecutiveNonEntries = 0;
        continue;
      }
      if ((entries.length || activeEntry) && isDocumentBodyStart(text)) return resolve();

      // A very large blank interval followed by normal prose marks the end of a contents
      // block even when the document does not have an explicit “Introduction” heading.
      if (verticalGap > 60 && entries.length >= 2 && activeEntry && isContentsContinuation(text)) {
        return resolve();
      }
      if (activeEntry && isContentsContinuation(text)) {
        activeEntry.title = appendTocText(activeEntry.title, text);
        consecutiveNonEntries = 0;
        continue;
      }
      if (!activeEntry && isContentsContinuation(text)) {
        pendingTitle = appendTocText(pendingTitle, text);
        consecutiveNonEntries = 0;
        continue;
      }
      consecutiveNonEntries++;
      if (entries.length >= 2 && consecutiveNonEntries >= 2) return resolve();
    }

    // The following physical page may continue a long contents list. Only end the block
    // when that entire page contains no numbered entry; a page break itself is not a topic.
    if (pageNumber > contentsStartPage && entries.length === entriesBeforePage && !activeEntry) return resolve();
  }
  return contentsStarted ? resolve() : [];
}

function topicLevelFromTitle(title) {
  if (/^(кіріспе|введение|introduction)(?:\s|$)/i.test(title) || /^\d+\s*[-–.]?\s*(тарау|глава|бөлім|chapter)(?:\s|$)/i.test(title)) return 1;
  const numbering = /^(\d+)(?:\s*\.\s*(\d+))?(?:\s*\.\s*(\d+))?/.exec(title);
  if (!numbering) return 1;
  return numbering[3] ? 3 : numbering[2] ? 2 : 1;
}

async function mapPrintedContentsToPages(pdf, entries, contentsEndPage = 0) {
  const wanted = new Set(entries.map(entry => entry.printedPage));
  const pageByPrintedNumber = new Map();
  const normalized = value => cleanText(value).toLocaleLowerCase().replace(/[^a-zа-яәіңғүұқөһ0-9]+/g, ' ').trim();
  const candidates = entries.map(entry => {
    const number = /^(\d+)\s*\.\s*(\d+)(?:\s*\.\s*(\d+))?/.exec(entry.title);
    const words = [...new Set(normalized(entry.title.replace(/^\d+(?:\s*\.\s*\d+)*\.?/, '')).split(' ').filter(word => word.length >= 4))];
    const chapter = /^(\d+)\s*[-–.]?\s*(тарау|глава|бөлім|chapter)(?:\s|$)/i.exec(entry.title);
    return { number: number?.slice(1).join('.'), words, chapter, title: normalized(entry.title), best: null };
  });
  for (let pageNumber = 1; pageNumber <= Math.min(pdf.numPages, 600); pageNumber++) {
    const details = pdfTextLineDetails((await (await pdf.getPage(pageNumber)).getTextContent()).items);
    const edgeLines = [...details.slice(0, 3), ...details.slice(-3)].map(line => parsePrintedPageNumber(line.text)).filter(Number.isInteger);
    edgeLines.forEach(number => { if (wanted.has(number) && !pageByPrintedNumber.has(number)) pageByPrintedNumber.set(number, pageNumber - 1); });
    if (pageNumber <= contentsEndPage) continue;
    details.forEach((line, index) => {
      const lineNumber = /^(\d+)\s*\.\s*(\d+)(?:\s*\.\s*(\d+))?(?:\s|\.|$)/.exec(line.text);
      const lineText = normalized(line.text);
      const numberKey = lineNumber?.slice(1).join('.');
      let lineWords;
      candidates.forEach((candidate, entryIndex) => {
        if (candidate.number) {
          if (candidate.number !== numberKey) return;
        } else if (candidate.chapter) {
          if (!lineText.startsWith(`${candidate.chapter[1]} ${candidate.chapter[2].toLocaleLowerCase()}`)) return;
        } else if (lineText !== candidate.title) return;
        if (!lineWords) lineWords = new Set(normalized(details.slice(index, index + 3).map(item => item.text).join(' ')).split(' '));
        const matched = candidate.words.filter(word => lineWords.has(word)).length;
        const score = candidate.words.length ? matched / candidate.words.length : 0;
        if (candidate.number && (matched < 2 || score < 0.55)) return;
        if (!candidate.number && candidate.chapter && (matched < 2 || score < 0.7)) return;
        const distance = Math.abs(pageNumber - entries[entryIndex].printedPage);
        if (!candidate.best || score > candidate.best.score || (score === candidate.best.score && distance < candidate.best.distance)) {
          candidate.best = { page: pageNumber - 1, score, distance };
        }
      });
    });
  }
  return entries
    .map((entry, index) => {
      const page = candidates[index].best?.page ?? pageByPrintedNumber.get(entry.printedPage) ?? (entry.printedPage >= 1 && entry.printedPage <= pdf.numPages ? entry.printedPage - 1 : null);
      return page === null ? null : { title: entry.title, level: topicLevelFromTitle(entry.title), page };
    })
    .filter(Boolean)
    .filter((topic, index, array) => index === 0 || topic.title !== array[index - 1].title || topic.page !== array[index - 1].page);
}

async function detectPdfToc(pdf) {
  const topics = [];
  let pageLabels = null;
  try { pageLabels = await pdf.getPageLabels?.(); } catch (_) { /* PDF may not define labels */ }
  if (!pageLabels?.length) return topics;
  for (let pageNumber = 1; pageNumber <= Math.min(pdf.numPages, 40); pageNumber++) {
    const pdfPage = await pdf.getPage(pageNumber);
    const textContent = await pdfPage.getTextContent();
    const lines = pdfTextLines(textContent.items);
    const isContentsPage = lines.some(line => isContentsHeading(line));
    if (!isContentsPage) continue;
    for (const line of lines) {
      const match = /^(.*?)\s*(?:[.·•…\s]{3,})\s*(\d{1,4})\s*$/.exec(cleanText(line));
      if (!match) continue;
      const title = cleanText(match[1].replace(/[.·•…\s]+$/g, ''));
      const printedNumber = Number(match[2]);
      const target = pageLabels.findIndex(label => cleanText(label) === String(printedNumber));
      if (title.length < 4 || target < 0 || target >= pdf.numPages) continue;
      topics.push({ title, level: 1, page: target });
    }
  }
  return topics.filter((topic, index, array) => index === 0 || topic.title !== array[index - 1].title);
}

function pdfTextLines(items) {
  return pdfTextLineDetails(items).map(line => line.text);
}

function renderToc() {
  const nav = $('#toc'); nav.innerHTML = '';
  const busy = Boolean(activePdf && !toc.length);
  nav.setAttribute('aria-busy', String(busy));
  if (busy) {
    nav.textContent = 'Ищем содержание…';
    return;
  }
  toc.forEach((item, index) => {
    const button = document.createElement('button');
    button.className = `toc-item l${Math.min(item.level, 6)}`; button.textContent = item.title; button.dataset.page = String(item.page + 1);
    button.onclick = () => { pageFlip?.flip(item.page, 'top'); setActiveTopic(index); if (innerWidth < 800) setTocPanelVisibility(false, { moveFocus: true }); };
    nav.append(button);
  });
  setActiveTopic(-1);
  filterToc();
}

function renderImportNotice() {
  const notice = $('#importNotice');
  const messages = [...new Set(importNotices)].slice(0, 2);
  clearTimeout(importNoticeTimer);
  clearTimeout(importNoticeHideTimer);
  notice.classList.remove('is-dismissing');
  if (!messages.length) {
    notice.hidden = true;
    notice.textContent = '';
    return;
  }

  notice.hidden = false;
  notice.textContent = messages.join(' ');
  // Import notices are useful confirmation, but must not cover the book while reading.
  importNoticeTimer = window.setTimeout(() => {
    notice.classList.add('is-dismissing');
    importNoticeHideTimer = window.setTimeout(() => {
      notice.hidden = true;
      notice.classList.remove('is-dismissing');
    }, 220);
  }, 5_000);
}

function filterToc() {
  const query = $('#tocSearch').value.trim().toLocaleLowerCase();
  document.querySelectorAll('.toc-item').forEach(button => {
    button.hidden = Boolean(query) && !button.textContent.toLocaleLowerCase().includes(query);
  });
}

function createBook({ preservePage = false } = {}) {
  const currentPage = preservePage ? pageFlip?.getCurrentPageIndex?.() || 0 : 0;
  const oldBook = $('#book'); const bookStage = oldBook.parentElement; const book = document.createElement('div'); book.id = 'book';
  if (pageFlip) {
    try { pageFlip.destroy(); } catch (error) { console.warn('Не удалось корректно закрыть предыдущую книгу:', error); }
  }
  if (oldBook.isConnected) oldBook.replaceWith(book);
  else bookStage.append(book);
  pageFlip = null;
  const leaves = pages.map((data, index) => {
    const leaf = document.createElement('article'); leaf.className = `book-page${data.type === 'pdf' ? ' pdf-page' : ''}`; leaf.dataset.num = index + 1;
    leaf.innerHTML = data.type === 'html' ? `<div class="book-content">${data.html}</div><span class="page-number" aria-hidden="true">${index + 1}</span>` : `<div class="book-content"><div class="pdf-wait">Подготавливаем страницу…</div></div><span class="page-number" aria-hidden="true">${index + 1}</span>`;
    return leaf;
  });
  leaves.forEach(leaf => book.append(leaf));
  const layout = documentLayout || getPageLayout();
  pageFlip = new PageFlip(book, {
    width: layout.width, height: layout.height, size: 'fixed', minWidth: 280, maxWidth: 720, minHeight: 410, maxHeight: 960,
    drawShadow: true, maxShadowOpacity: 0.55, flippingTime: 780, usePortrait: layout.portrait, showCover: false,
    mobileScrollSupport: true, swipeDistance: 25, startZIndex: 5, disableFlipByClick: false
  });
  pageFlip.loadFromHTML(leaves);
  // Keep the visual crease in PageFlip's own stacking context: static pages are
  // below it, while the moving leaf and its dynamic shadow are above it.
  const spine = document.createElement('div');
  spine.className = 'book-spine';
  spine.setAttribute('aria-hidden', 'true');
  book.querySelector('.stf__block')?.append(spine);
  renderedPdfPages.clear();
  pageFlip.on('flip', event => { updateReaderState(event.data); ensurePdfPagesAround(event.data, leaves); });
  const target = Math.min(currentPage, Math.max(0, pages.length - 1));
  if (target) pageFlip.turnToPage(target);
  updateReaderState(target);
  ensurePdfPagesAround(target, leaves);
}

function ensurePdfPagesAround(pageIndex, leaves) {
  for (let index = Math.max(0, pageIndex - 2); index <= Math.min(pages.length - 1, pageIndex + 3); index++) {
    if (pages[index].type === 'pdf' && !renderedPdfPages.has(index)) {
      renderedPdfPages.add(index);
      renderPdfPage(pages[index], leaves[index]);
    }
  }
}

async function renderPdfPage(data, leaf) {
  try {
    const pdfPage = await data.pdf.getPage(data.pageNumber); const viewport = pdfPage.getViewport({ scale: Math.min(2.25, Math.max(1.75, window.devicePixelRatio * 1.25)) });
    const canvas = document.createElement('canvas'); canvas.width = viewport.width; canvas.height = viewport.height;
    const content = leaf.querySelector('.book-content');
    content.replaceChildren(canvas);
    await pdfPage.render({ canvasContext: canvas.getContext('2d'), viewport }).promise;
  } catch (error) {
    console.error('PDF page rendering error:', error);
    const content = leaf.querySelector('.book-content');
    content.replaceChildren();
    const message = document.createElement('div');
    message.className = 'pdf-wait';
    message.textContent = `Не удалось отрисовать страницу: ${error.message || 'неизвестная ошибка'}`;
    content.append(message);
  }
}

function updateReaderState(page) {
  const current = Number(page) || 0, count = pages.length;
  const portrait = documentLayout?.portrait ?? getPageLayout().portrait;
  const firstVisible = Math.min(current + 1, count);
  const lastVisible = portrait ? firstVisible : Math.min(current + 2, count);
  const book = $('#book');
  if (book) {
    book.dataset.currentPage = String(firstVisible);
    book.dataset.lastVisible = String(lastVisible);
    book.setAttribute('aria-label', portrait || firstVisible === lastVisible ? `Страница ${firstVisible} из ${count}` : `Разворот: страницы ${firstVisible}–${lastVisible} из ${count}`);
  }
  let topicIndex = -1; toc.forEach((topic, index) => { if (topic.page <= lastVisible - 1) topicIndex = index; }); setActiveTopic(topicIndex);
}
function setActiveTopic(index) { document.querySelectorAll('.toc-item').forEach((button, i) => button.classList.toggle('active', i === index)); }
document.addEventListener('keydown', event => {
  if (event.key === 'Escape' && !$('#tocPanel').hidden && innerWidth < 800) {
    setTocPanelVisibility(false, { moveFocus: true });
    return;
  }
  if ($('#reader').hidden || !pageFlip || /^(INPUT|TEXTAREA|SELECT)$/.test(document.activeElement?.tagName || '')) return;
  if (event.key === 'ArrowRight') { event.preventDefault(); pageFlip.flipNext('bottom'); }
  if (event.key === 'ArrowLeft') { event.preventDefault(); pageFlip.flipPrev('bottom'); }
});
window.addEventListener('resize', () => {
  clearTimeout(resizeTimer);
  resizeTimer = setTimeout(() => {
    if (importing || (!sourceBlocks.length && !activePdf) || $('#reader').hidden) return;
    const nextLayout = getPageLayout();
    if (Math.abs(nextLayout.width - documentLayout.width) < 12 && Math.abs(nextLayout.height - documentLayout.height) < 12) return;
    documentLayout = nextLayout;
    if (sourceBlocks.length) {
      ({ pages, toc } = paginateDocument(sourceBlocks, documentLayout, documentTocHints));
      toc = toc.filter(item => item.page < pages.length);
      if (!toc.length) toc = [{ title: 'Начало документа', level: 1, page: 0 }];
    }
    renderToc();
    createBook({ preservePage: true });
  }, 220);
});

window.addEventListener('pagehide', event => {
  if (event.persisted) return;
  void releaseImport(currentImportId);
  void disposePdf(activePdf);
});

window.textbookPickerReady(importFile);
