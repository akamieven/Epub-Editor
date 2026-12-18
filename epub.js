'use strict';

const NS = {
  dc: 'http://purl.org/dc/elements/1.1/',
  opf: 'http://www.idpf.org/2007/opf',
  xhtml: 'http://www.w3.org/1999/xhtml',
  xlink: 'http://www.w3.org/1999/xlink',
  xml: 'http://www.w3.org/XML/1998/namespace',
};

const XML_DECLARATION = '<?xml version="1.0" encoding="utf-8"?>\n';

const FONT_MIME = { ttf: 'font/ttf', otf: 'font/otf', woff: 'font/woff', woff2: 'font/woff2' };
const FONT_FORMAT = { ttf: 'truetype', otf: 'opentype', woff: 'woff', woff2: 'woff2' };

const FONTS = [
  { id: 'AmjadFont', type: 'local', file: 'booksfont.ttf' },
  { id: 'ScheherazadeNew-Bold', type: 'local', file: 'ScheherazadeNew-Bold.ttf' },
  { id: 'ScheherazadeNew-Medium', type: 'local', file: 'ScheherazadeNew-Medium.ttf' },
  { id: 'ScheherazadeNew-SemiBold', type: 'local', file: 'ScheherazadeNew-SemiBold.ttf' },
  { id: 'Sakkal_majalla', type: 'local', file: 'Sakkal_majalla.ttf' },
  { id: 'IBMPlexSansArabic-Regular', type: 'local', file: 'IBMPlexSansArabic-Regular.ttf' },
  { id: 'Almarai-Light', type: 'local', file: 'Almarai-Light.ttf' },
  { id: 'Almarai-Bold', type: 'local', file: 'Almarai-Bold.ttf' },
  { id: 'Amiri-Regular', type: 'local', file: 'Amiri-Regular.ttf' },
  { id: 'Amiri-Bold', type: 'local', file: 'Amiri-Bold.ttf' },
  { id: 'Sakkal-Kitab-Regular', type: 'local', file: 'Sakkal-Kitab-Regular.ttf' },
  { id: 'Sakkal-Kitab-Bold', type: 'local', file: 'Sakkal-Kitab-Bold.ttf' },
  { id: 'Cairo', type: 'google' },
  { id: 'Tajawal', type: 'google' },
  { id: 'Noto Naskh Arabic', type: 'google' },
  { id: 'Aref Ruqaa', type: 'google' },
];

const $ = (id) => document.getElementById(id);

const els = {
  epubFile: $('epubFile'),
  epubDrop: $('epubDrop'),
  epubName: $('epubName'),
  title: $('bookTitle'),
  author: $('bookAuthor'),
  language: $('bookLanguage'),
  fileName: $('bookFileName'),
  coverFile: $('coverFile'),
  coverDrop: $('coverDrop'),
  coverName: $('coverName'),
  coverClear: $('coverClear'),
  coverPreview: $('coverPreview'),
  coverImg: $('coverImg'),
  coverCaption: $('coverCaption'),
  fontSelect: $('fontSelect'),
  fontFile: $('fontFile'),
  fontDrop: $('fontDrop'),
  fontName: $('fontName'),
  fontPreview: $('fontPreview'),
  sampleAr: $('sampleAr'),
  sampleEn: $('sampleEn'),
  outputNote: $('outputNote'),
  processBtn: $('processBtn'),
  processLabel: $('processLabel'),
  progress: $('progress'),
  progressBar: $('progressBar'),
  status: $('status'),
};

const state = {
  font: { type: 'none', name: null, file: null, loading: null },
  currentCoverUrl: null,
  newCoverUrl: null,
  fontUrl: null,
  metaToken: 0,
  sourceEpub: null,
  sourceName: '',
  sourceToken: 0,
};

/* ---------- Generic helpers ---------- */

function setStatus(message, type) {
  els.status.className = 'status is-visible ' + type;
  els.status.textContent = message;
}

function clearStatus() {
  els.status.className = 'status';
  els.status.textContent = '';
}

function setProgress(percent) {
  els.progress.classList.add('is-visible');
  els.progress.setAttribute('aria-valuenow', String(Math.round(percent)));
  els.progressBar.style.width = `${percent}%`;
}

function hideProgress() {
  els.progress.classList.remove('is-visible');
  els.progressBar.style.width = '0';
}

function parseXml(text, mime) {
  const doc = new DOMParser().parseFromString(text, mime);
  if (doc.getElementsByTagName('parsererror').length) {
    throw new Error('XML parse error');
  }
  return doc;
}

function serialize(doc) {
  const xml = new XMLSerializer().serializeToString(doc).replace(/^\s*<\?xml[^>]*\?>\s*/, '');
  return XML_DECLARATION + xml;
}

function byTag(root, name) {
  return Array.from(root.getElementsByTagNameNS('*', name));
}

function extOf(name) {
  const match = /\.([a-z0-9]+)$/i.exec(name);
  return match ? match[1].toLowerCase() : '';
}

function stripEpubExt(name) {
  return name.replace(/\.(epub|zip|docx)$/i, '');
}

// Turns the typed file name into a safe download name (no illegal characters, no extension, no trailing dots).
function cleanFileName(value) {
  return value
    .replace(/[\\/:*?"<>|\u0000-\u001f]/g, ' ')
    .replace(/\s+/g, ' ')
    .replace(/\.(epub|zip|docx)$/i, '')
    .trim()
    .replace(/^\.+|\.+$/g, '')
    .trim();
}

function sanitizeId(value) {
  return value.replace(/[^a-zA-Z0-9]/g, '');
}

function safeDecode(value) {
  try {
    return decodeURIComponent(value);
  } catch {
    return value;
  }
}

function joinPath(dir, href) {
  const clean = safeDecode(href.split('#')[0]);
  const parts = (dir ? dir.split('/') : []).concat(clean.split('/'));
  const out = [];
  for (const part of parts) {
    if (part === '..') out.pop();
    else if (part && part !== '.') out.push(part);
  }
  return out.join('/');
}

function relativePath(fromFile, toFile) {
  const from = fromFile.split('/').slice(0, -1);
  const to = toFile.split('/');
  let i = 0;
  while (i < from.length && i < to.length - 1 && from[i] === to[i]) i += 1;
  return '../'.repeat(from.length - i) + to.slice(i).join('/');
}

/* ---------- EPUB package access ---------- */

async function openPackage(file) {
  const zip = await JSZip.loadAsync(file);

  const containerEntry = zip.file('META-INF/container.xml');
  if (!containerEntry) throw new Error(STR.epub.errNoContainer);

  const containerDoc = parseXml(await containerEntry.async('text'), 'application/xml');
  const rootfile = byTag(containerDoc, 'rootfile')[0];
  if (!rootfile) throw new Error(STR.epub.errNoRootfile);

  const opfPath = rootfile.getAttribute('full-path');
  const opfEntry = zip.file(opfPath);
  if (!opfEntry) throw new Error(STR.epub.errNoOpf);

  const opfDoc = parseXml(await opfEntry.async('text'), 'application/xml');
  const metadata = byTag(opfDoc, 'metadata')[0];
  const manifest = byTag(opfDoc, 'manifest')[0];
  const spine = byTag(opfDoc, 'spine')[0];
  if (!metadata || !manifest || !spine) throw new Error(STR.epub.errBadOpf);

  return {
    zip,
    opfPath,
    opfDir: opfPath.includes('/') ? opfPath.slice(0, opfPath.lastIndexOf('/')) : '',
    opfDoc,
    opfNs: opfDoc.documentElement.namespaceURI || NS.opf,
    metadata,
    manifest,
    spine,
  };
}

function manifestItems(pkg) {
  return byTag(pkg.manifest, 'item');
}

function readMetadata(pkg) {
  const read = (tag) => {
    const el = pkg.metadata.getElementsByTagNameNS(NS.dc, tag)[0];
    return el ? el.textContent.trim() : '';
  };
  return { title: read('title'), creator: read('creator'), language: read('language') };
}

function findOldCover(pkg) {
  const items = manifestItems(pkg);
  const byProperty = items.find((item) => /(^|\s)cover-image(\s|$)/.test(item.getAttribute('properties') || ''));
  if (byProperty) return byProperty;

  const meta = byTag(pkg.metadata, 'meta').find((m) => m.getAttribute('name') === 'cover');
  if (meta) {
    const id = meta.getAttribute('content');
    return items.find((item) => item.getAttribute('id') === id) || null;
  }
  return null;
}

async function findCoverPage(pkg) {
  const items = manifestItems(pkg);
  const isXhtml = (item) => /x?html/i.test(item.getAttribute('media-type') || '');

  const guideRef = byTag(pkg.opfDoc, 'reference').find((r) => r.getAttribute('type') === 'cover');
  if (guideRef) {
    const href = (guideRef.getAttribute('href') || '').split('#')[0];
    const match = items.find((item) => item.getAttribute('href') === href && isXhtml(item));
    if (match) return match.getAttribute('href');
  }

  const known = items.find(
    (item) => isXhtml(item) && /^(cover|cover-page|coverpage|html-cover)$/i.test(item.getAttribute('id') || '')
  );
  if (known) return known.getAttribute('href');

  const firstRef = byTag(pkg.spine, 'itemref')[0];
  if (firstRef) {
    const item = items.find((it) => it.getAttribute('id') === firstRef.getAttribute('idref'));
    if (item && isXhtml(item)) {
      const entry = pkg.zip.file(joinPath(pkg.opfDir, item.getAttribute('href')));
      const text = entry ? await entry.async('text') : '';
      if (/<(img|image)\b/i.test(text)) return item.getAttribute('href');
    }
  }
  return null;
}

/* ---------- Cover replacement ---------- */

function createOpfElement(pkg, name, attributes) {
  const el = pkg.opfDoc.createElementNS(pkg.opfNs, name);
  Object.entries(attributes).forEach(([key, value]) => el.setAttribute(key, value));
  return el;
}

async function patchCoverPage(pkg, coverPageHref, coverPath) {
  const pagePath = joinPath(pkg.opfDir, coverPageHref);
  const entry = pkg.zip.file(pagePath);
  if (!entry) return;

  try {
    const doc = parseXml(await entry.async('text'), 'application/xhtml+xml');
    const target = relativePath(pagePath, coverPath);

    const img = byTag(doc, 'img')[0];
    if (img) {
      img.setAttribute('src', target);
      img.setAttribute('style', 'max-width: 100%; height: auto; display: block; margin: 0 auto;');
    }

    byTag(doc, 'image').forEach((image) => {
      if (image.hasAttributeNS(NS.xlink, 'href')) image.setAttributeNS(NS.xlink, 'xlink:href', target);
      else if (image.hasAttribute('href')) image.setAttribute('href', target);
    });

    byTag(doc, 'style').forEach((style) => {
      if (!/background-image/i.test(style.textContent)) return;
      style.textContent = style.textContent.replace(/url\((['"]?)(.+?)\1\)/gi, (match, quote, url) =>
        /\.(jpe?g|png|gif)/i.test(url) ? `url('${target}')` : match
      );
    });

    pkg.zip.file(pagePath, serialize(doc));
  } catch (error) {
    console.warn('Could not update the cover page:', error);
  }
}

async function applyCover(pkg, coverFile) {
  const mime = coverFile.type === 'image/png' ? 'image/png' : 'image/jpeg';
  const ext = mime === 'image/png' ? 'png' : 'jpg';
  const coverPath = joinPath(pkg.opfDir, `images/new_cover.${ext}`);

  const oldItem = findOldCover(pkg);
  const coverPageHref = await findCoverPage(pkg);

  if (oldItem) {
    const oldPath = joinPath(pkg.opfDir, oldItem.getAttribute('href'));
    oldItem.remove();
    if (oldPath !== coverPath && pkg.zip.file(oldPath)) pkg.zip.remove(oldPath);
  }

  byTag(pkg.metadata, 'meta')
    .filter((m) => m.getAttribute('name') === 'cover')
    .forEach((m) => m.remove());
  manifestItems(pkg)
    .filter((item) => item.getAttribute('id') === 'new-cover-image')
    .forEach((item) => item.remove());

  pkg.zip.file(coverPath, coverFile);

  pkg.manifest.appendChild(
    createOpfElement(pkg, 'item', {
      id: 'new-cover-image',
      href: relativePath(pkg.opfPath, coverPath),
      'media-type': mime,
      properties: 'cover-image',
    })
  );
  pkg.metadata.appendChild(createOpfElement(pkg, 'meta', { name: 'cover', content: 'new-cover-image' }));

  if (coverPageHref) await patchCoverPage(pkg, coverPageHref, coverPath);
}

/* ---------- Metadata ---------- */

function setDcValue(pkg, tag, value, attributes = {}) {
  if (!value) return;
  let el = pkg.metadata.getElementsByTagNameNS(NS.dc, tag)[0];
  if (!el) {
    el = pkg.opfDoc.createElementNS(NS.dc, `dc:${tag}`);
    pkg.metadata.appendChild(el);
  }
  el.textContent = value;
  Object.entries(attributes).forEach(([key, val]) => el.setAttributeNS(NS.opf, `opf:${key}`, val));
}

/* ---------- Fonts ---------- */

function embedFont(pkg, font) {
  const file = font.file;
  const ext = extOf(file.name) || 'ttf';
  const family = font.name;
  const path = joinPath(pkg.opfDir, `fonts/custom-font-${sanitizeId(family)}.${ext}`);
  const id = `new-custom-font-${sanitizeId(family)}`;

  manifestItems(pkg)
    .filter((item) => item.getAttribute('id') === id)
    .forEach((item) => item.remove());

  pkg.zip.file(path, file);
  pkg.manifest.appendChild(
    createOpfElement(pkg, 'item', {
      id,
      href: relativePath(pkg.opfPath, path),
      'media-type': FONT_MIME[ext] || 'font/ttf',
    })
  );
  return { path, format: FONT_FORMAT[ext] || 'truetype' };
}

function fontFamilyRule(family) {
  return (
    '*, body, p, div, span, h1, h2, h3, h4, h5, h6, a, li, blockquote, dd, dt { ' +
    `font-family: '${family}', sans-serif !important; line-height: 1.7 !important; }`
  );
}

function replaceStyle(doc, head, id, css) {
  head.querySelectorAll(`[id="${id}"]`).forEach((node) => node.remove());
  const style = doc.createElementNS(NS.xhtml, 'style');
  style.setAttribute('type', 'text/css');
  style.setAttribute('id', id);
  style.textContent = css;
  head.appendChild(style);
}

function patchXhtml(doc, options) {
  const html = doc.documentElement;
  const head = byTag(doc, 'head')[0];
  const body = byTag(doc, 'body')[0];
  if (!head || !body) return false;

  if (options.language) {
    html.setAttribute('lang', options.language);
    html.setAttributeNS(NS.xml, 'xml:lang', options.language);
  }

  if (options.direction !== 'none') {
    const align = options.direction === 'rtl' ? 'justify' : 'left';
    body.setAttribute('dir', options.direction);
    replaceStyle(doc, head, 'dir_style', `body { direction: ${options.direction} !important; text-align: ${align} !important; }`);
  }

  const font = options.font;
  if (font.type !== 'none') {
    head.querySelectorAll('[id="custom_font_link"]').forEach((node) => node.remove());
    let css = fontFamilyRule(font.name);

    if (font.embedded) {
      const url = relativePath(options.pagePath, font.embedded.path);
      css =
        `@font-face { font-family: '${font.name}'; src: url('${url}') format('${font.embedded.format}'); ` +
        `font-weight: normal; font-style: normal; }\n${css}`;
    } else if (font.type === 'google') {
      const link = doc.createElementNS(NS.xhtml, 'link');
      link.setAttribute('rel', 'stylesheet');
      link.setAttribute('id', 'custom_font_link');
      link.setAttribute('href', googleFontUrl(font.name));
      head.appendChild(link);
    }

    replaceStyle(doc, head, 'custom_font_style', css);
    const existing = body.getAttribute('style');
    body.setAttribute('style', `font-family: '${font.name}', sans-serif !important;${existing ? ' ' + existing : ''}`);
  }
  return true;
}

function googleFontUrl(name) {
  return `https://fonts.googleapis.com/css2?family=${name.replace(/ /g, '+')}:wght@400;700&display=swap`;
}

/* ---------- Font selection and preview ---------- */

function populateFontSelect() {
  const groups = [
    ['local', FONTS.filter((f) => f.type === 'local')],
    ['google', FONTS.filter((f) => f.type === 'google')],
  ];
  groups.forEach(([, fonts]) => {
    fonts.forEach((font) => {
      const option = document.createElement('option');
      option.value = font.id;
      option.textContent = STR.epub.fontLabels[font.id];
      els.fontSelect.appendChild(option);
    });
  });
}

function setPreviewFamily(family) {
  const stack = `'${family}', sans-serif`;
  els.sampleAr.style.fontFamily = stack;
  els.sampleEn.style.fontFamily = stack;
  els.fontPreview.classList.add('is-visible');
}

function injectPreviewStyle(css) {
  let style = document.getElementById('preview-font-style');
  if (!style) {
    style = document.createElement('style');
    style.id = 'preview-font-style';
    document.head.appendChild(style);
  }
  style.textContent = css;
}

function ensureGoogleFont(name) {
  const id = `gf-${sanitizeId(name)}`;
  if (document.getElementById(id)) return;
  const link = document.createElement('link');
  link.id = id;
  link.rel = 'stylesheet';
  link.href = googleFontUrl(name);
  document.head.appendChild(link);
}

function resetFontState() {
  state.font = { type: 'none', name: null, file: null, loading: null };
  els.fontPreview.classList.remove('is-visible');
  injectPreviewStyle('');
  if (state.fontUrl) {
    URL.revokeObjectURL(state.fontUrl);
    state.fontUrl = null;
  }
}

function selectExternalFont(file) {
  resetFontState();
  els.fontSelect.value = 'none';
  els.fontName.textContent = file.name;
  els.fontDrop.classList.add('has-file');

  state.font = { type: 'external', name: 'ExternalCustomFont', file, loading: null };
  state.fontUrl = URL.createObjectURL(file);
  injectPreviewStyle(`@font-face { font-family: 'ExternalCustomFont'; src: url('${state.fontUrl}'); }`);
  setPreviewFamily('ExternalCustomFont');
}

function selectListFont(id) {
  const font = FONTS.find((f) => f.id === id);
  resetFontState();
  els.fontFile.value = '';
  els.fontName.textContent = '';
  els.fontDrop.classList.remove('has-file');
  if (!font) return;

  state.font = { type: font.type, name: font.id, file: null, loading: null };

  if (font.type === 'google') {
    ensureGoogleFont(font.id);
    setPreviewFamily(font.id);
    return;
  }

  injectPreviewStyle(`@font-face { font-family: '${font.id}'; src: url('${font.file}'); }`);
  setPreviewFamily(font.id);

  const current = state.font;
  current.loading = fetch(font.file)
    .then((response) => {
      if (!response.ok) throw new Error(font.file);
      return response.blob();
    })
    .then((blob) => {
      current.file = new File([blob], font.file, { type: FONT_MIME[extOf(font.file)] || 'font/ttf' });
    })
    .catch(() => {
      if (state.font === current) {
        setStatus(STR.epub.errFontLoad(font.file), 'error');
        resetFontState();
        els.fontSelect.value = 'none';
      }
    });
}

/* ---------- Cover preview ---------- */

function showCoverPreview(url, caption) {
  els.coverImg.src = url || '';
  els.coverPreview.classList.toggle('has-image', Boolean(url));
  els.coverCaption.textContent = caption || '';
}

function revokeUrl(key) {
  if (state[key]) {
    URL.revokeObjectURL(state[key]);
    state[key] = null;
  }
}

function clearNewCover() {
  els.coverFile.value = '';
  els.coverName.textContent = '';
  els.coverDrop.classList.remove('has-file');
  els.coverClear.hidden = true;
  revokeUrl('newCoverUrl');
  showCoverPreview(state.currentCoverUrl, state.currentCoverUrl ? STR.epub.currentCover : '');
}

function handleCoverFiles(files) {
  const file = files[0];
  if (!file) return;
  if (!/^image\/(jpeg|png)$/.test(file.type)) {
    els.coverFile.value = '';
    UI.toast(STR.epub.notImage, 'error');
    return;
  }
  revokeUrl('newCoverUrl');
  state.newCoverUrl = URL.createObjectURL(file);
  els.coverName.textContent = file.name;
  els.coverDrop.classList.add('has-file');
  els.coverClear.hidden = false;
  showCoverPreview(state.newCoverUrl, STR.epub.newCover);
}

/* ---------- Book selection ---------- */

function resetBookInfo() {
  state.metaToken += 1;
  revokeUrl('currentCoverUrl');
  [els.title, els.author, els.language, els.fileName].forEach((input) => {
    input.placeholder = input.dataset.placeholder;
  });
  if (!state.newCoverUrl) showCoverPreview('', '');
}

async function loadBookInfo(file) {
  const token = ++state.metaToken;
  try {
    const pkg = await openPackage(file);
    if (token !== state.metaToken) return;

    const meta = readMetadata(pkg);
    if (meta.title) els.title.placeholder = meta.title;
    if (meta.creator) els.author.placeholder = meta.creator;
    if (meta.language) els.language.placeholder = meta.language;

    const coverItem = findOldCover(pkg);
    if (coverItem) {
      const entry = pkg.zip.file(joinPath(pkg.opfDir, coverItem.getAttribute('href')));
      if (entry) {
        const blob = await entry.async('blob');
        if (token !== state.metaToken) return;
        revokeUrl('currentCoverUrl');
        state.currentCoverUrl = URL.createObjectURL(new Blob([blob], { type: coverItem.getAttribute('media-type') || 'image/jpeg' }));
        if (!state.newCoverUrl) showCoverPreview(state.currentCoverUrl, STR.epub.currentCover);
      }
    }
  } catch (error) {
    if (token === state.metaToken) setStatus(STR.epub.readFailure(error.message), 'error');
  }
}

function bookKind(file) {
  if (/\.epub$/i.test(file.name)) return 'epub';
  if (/\.docx$/i.test(file.name)) return 'docx';
  return null;
}

function rejectBook() {
  state.sourceToken += 1;
  state.sourceEpub = null;
  state.sourceName = '';
  els.epubFile.value = '';
  els.epubName.textContent = '';
  els.epubDrop.classList.remove('has-file');
  els.processBtn.disabled = true;
  hideProgress();
  resetBookInfo();
  UI.toast(STR.epub.notSupported, 'error');
}

// A DOCX is converted to an EPUB right away; from then on it is handled exactly like an uploaded EPUB.
function convertDocx(file, token) {
  setStatus(STR.docx.converting, 'info');
  setProgress(3);

  DocxToEpub.convert(file, (percent) => {
    if (token === state.sourceToken) setProgress(percent);
  })
    .then(({ blob, info }) => {
      if (token !== state.sourceToken) return;
      state.sourceEpub = blob;
      els.processBtn.disabled = false;
      hideProgress();
      setStatus(STR.docx.converted(info.chapters, info.images), 'success');
      loadBookInfo(blob);
    })
    .catch((error) => {
      if (token !== state.sourceToken) return;
      console.error(error);
      hideProgress();
      setStatus(STR.docx.failure(error.message), 'error');
    });
}

function handleEpubFiles(files) {
  const file = files[0];
  clearStatus();
  if (!file) return;

  const kind = bookKind(file);
  if (!kind) {
    rejectBook();
    return;
  }

  const token = ++state.sourceToken;
  state.sourceEpub = null;
  state.sourceName = file.name;

  els.epubName.textContent = `${file.name} · ${UI.formatBytes(file.size)}`;
  els.epubDrop.classList.add('has-file');
  resetBookInfo();
  els.fileName.placeholder = stripEpubExt(file.name);

  if (kind === 'epub') {
    state.sourceEpub = file;
    els.processBtn.disabled = false;
    loadBookInfo(file);
    return;
  }

  els.processBtn.disabled = true;
  convertDocx(file, token);
}

/* ---------- Output format ---------- */

function outputFormat() {
  const checked = document.querySelector('input[name="outputFormat"]:checked');
  return checked ? checked.value : 'epub';
}

function idleLabel() {
  return outputFormat() === 'docx' ? STR.docxOut.btnIdle : STR.epub.btnIdle;
}

function refreshOutputFormat() {
  els.outputNote.textContent = outputFormat() === 'docx' ? STR.docxOut.noteDocx : STR.docxOut.noteEpub;
  if (!els.processBtn.disabled || els.processLabel.textContent !== STR.epub.btnBusy) {
    els.processLabel.textContent = idleLabel();
  }
}

/* ---------- Main processing ---------- */

async function processEpub() {
  const source = state.sourceEpub;
  if (!source) {
    setStatus(STR.epub.selectFirst, 'error');
    return;
  }

  const options = {
    title: els.title.value.trim(),
    author: els.author.value.trim(),
    language: els.language.value.trim().toLowerCase(),
    direction: document.querySelector('input[name="textDirection"]:checked').value,
    coverFile: els.coverFile.files[0] || null,
  };

  els.processBtn.disabled = true;
  els.processLabel.textContent = STR.epub.btnBusy;
  setStatus(STR.epub.analyzing, 'info');
  setProgress(2);

  try {
    if (state.font.loading) await state.font.loading;

    const pkg = await openPackage(source);

    if (outputFormat() === 'docx') {
      setStatus(STR.docxOut.converting, 'info');
      const { blob, info } = await EpubToDocx.convert(
        pkg,
        { ...options, font: state.font },
        (percent) => setProgress(Math.max(3, percent))
      );
      const docxName = cleanFileName(els.fileName.value) || stripEpubExt(state.sourceName);
      UI.downloadBlob(blob, `${docxName}.docx`);
      setProgress(100);
      setStatus(info.warnings.length ? STR.docxOut.successWarn(info.warnings) : STR.docxOut.success, 'success');
      return;
    }

    setDcValue(pkg, 'title', options.title);
    setDcValue(pkg, 'creator', options.author, { role: 'aut' });
    setDcValue(pkg, 'language', options.language);

    if (options.coverFile) await applyCover(pkg, options.coverFile);

    const font = { ...state.font, embedded: null };
    if (font.type === 'local' || font.type === 'external') {
      if (!font.file) throw new Error(STR.epub.errFontMissing);
      font.embedded = embedFont(pkg, font);
    }

    const pages = manifestItems(pkg)
      .filter((item) => /^(application\/xhtml\+xml|text\/html)$/.test(item.getAttribute('media-type') || ''))
      .map((item) => item.getAttribute('href'));

    for (let i = 0; i < pages.length; i += 1) {
      const pagePath = joinPath(pkg.opfDir, pages[i]);
      const entry = pkg.zip.file(pagePath);
      if (entry) {
        try {
          const doc = parseXml(await entry.async('text'), 'application/xhtml+xml');
          const changed = patchXhtml(doc, { language: options.language, direction: options.direction, font, pagePath });
          if (changed) pkg.zip.file(pagePath, serialize(doc));
        } catch (error) {
          console.warn(`Skipped malformed content file: ${pagePath}`, error);
        }
      }
      setProgress(5 + ((i + 1) / pages.length) * 55);
    }

    pkg.zip.file(pkg.opfPath, serialize(pkg.opfDoc));
    pkg.zip.file('mimetype', 'application/epub+zip', { compression: 'STORE' });

    setStatus(STR.epub.packing, 'info');
    const blob = await pkg.zip.generateAsync(
      { type: 'blob', mimeType: 'application/epub+zip', compression: 'DEFLATE' },
      (meta) => setProgress(60 + meta.percent * 0.4)
    );

    const outName = cleanFileName(els.fileName.value) || stripEpubExt(state.sourceName);
    UI.downloadBlob(blob, `${outName}.epub`);
    setProgress(100);
    setStatus(STR.epub.success, 'success');
  } catch (error) {
    console.error(error);
    setStatus(STR.epub.failure(error.message), 'error');
    hideProgress();
  } finally {
    els.processLabel.textContent = idleLabel();
    els.processBtn.disabled = false;
    setTimeout(hideProgress, 1800);
  }
}

/* ---------- Wiring ---------- */

populateFontSelect();

UI.setupDropzone(els.epubDrop, els.epubFile, handleEpubFiles);
UI.setupDropzone(els.coverDrop, els.coverFile, handleCoverFiles);
UI.setupDropzone(els.fontDrop, els.fontFile, (files) => {
  if (files[0]) selectExternalFont(files[0]);
});

els.fontSelect.addEventListener('change', () => selectListFont(els.fontSelect.value));
els.coverClear.addEventListener('click', clearNewCover);
els.processBtn.addEventListener('click', processEpub);
document.querySelectorAll('input[name="outputFormat"]').forEach((radio) => radio.addEventListener('change', refreshOutputFormat));
refreshOutputFormat();
