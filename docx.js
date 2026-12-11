'use strict';

/*
 * DocxToEpub: converts a Word (.docx) file into an EPUB 3 package inside the browser.
 * It relies on mammoth.js (DOCX -> HTML) and JSZip (packaging). Nothing is uploaded.
 *
 * The result is a normal EPUB file, so the rest of the editor (title, author, language,
 * cover, text direction, fonts) works on it exactly as it does on any uploaded EPUB.
 */
const DocxToEpub = (() => {
  const XML_DECLARATION = '<?xml version="1.0" encoding="utf-8"?>\n';
  const XHTML_NS = 'http://www.w3.org/1999/xhtml';
  const OPS_NS = 'http://www.idpf.org/2007/ops';
  const OPF_NS = 'http://www.idpf.org/2007/opf';
  const DC_NS = 'http://purl.org/dc/elements/1.1/';
  const NCX_NS = 'http://www.daisy.org/z3986/2005/ncx/';

  const IMAGE_EXT = {
    'image/jpeg': 'jpg',
    'image/png': 'png',
    'image/gif': 'gif',
    'image/svg+xml': 'svg',
    'image/webp': 'webp',
  };
  const UNSUPPORTED_SRC = 'unsupported-image';

  const CHUNK_SIZE = 90000; // characters per file when the document has no headings
  const MAX_TOC_LEVEL = 4;
  const RTL_LANGUAGES = ['ar', 'fa', 'ur', 'he', 'ps', 'ku', 'sd', 'ug', 'yi', 'dv'];
  const GENERIC_AUTHOR = /^(user|admin|administrator|owner|author|unknown|un-?named|windows user|microsoft account|مستخدم|المستخدم|مجهول)$/i;
  const INVALID_XML = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g;

  const BASE_CSS = `body { line-height: 1.7; margin: 0; padding: 0; }
h1, h2, h3, h4, h5, h6 { text-align: center; line-height: 1.4; margin: 1.2em 0 0.6em; page-break-after: avoid; }
p { margin: 0 0 0.8em; }
img { max-width: 100%; height: auto; }
table { border-collapse: collapse; margin: 1em auto; max-width: 100%; }
td, th { border: 1px solid #999; padding: 0.3em 0.5em; }
blockquote { margin: 1em 1.5em; }
`;

  /* ---------- Small helpers ---------- */

  const escapeXml = (value) =>
    String(value)
      .replace(INVALID_XML, '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');

  const cleanText = (value) => String(value || '').replace(INVALID_XML, '').replace(/\s+/g, ' ').trim();
  const pad = (n) => String(n).padStart(4, '0');
  const baseLanguage = (lang) => String(lang).split('-')[0].toLowerCase();
  const isRtlLanguage = (lang) => RTL_LANGUAGES.includes(baseLanguage(lang));

  function safeDecode(value) {
    try {
      return decodeURIComponent(value);
    } catch {
      return value;
    }
  }

  function uuid() {
    const bytes = new Uint8Array(16);
    crypto.getRandomValues(bytes);
    bytes[6] = (bytes[6] & 0x0f) | 0x40;
    bytes[8] = (bytes[8] & 0x3f) | 0x80;
    const hex = Array.from(bytes, (b) => b.toString(16).padStart(2, '0')).join('');
    return `${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20)}`;
  }

  function stripDocxExt(name) {
    return name.replace(/\.docx$/i, '');
  }

  /* ---------- Reading the Word file ---------- */

  async function readCoreProperties(buffer) {
    try {
      const zip = await JSZip.loadAsync(buffer);
      const entry = zip.file('docProps/core.xml');
      if (!entry) return {};
      const doc = new DOMParser().parseFromString(await entry.async('text'), 'application/xml');
      const read = (tag) => {
        const el = doc.getElementsByTagNameNS(DC_NS, tag)[0];
        return el ? cleanText(el.textContent) : '';
      };
      return { title: read('title'), creator: read('creator'), language: read('language') };
    } catch {
      return {};
    }
  }

  function detectLanguage(text, declared) {
    const sample = text.slice(0, 200000);
    const arabic = (sample.match(/[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]/g) || []).length;
    const latin = (sample.match(/[A-Za-z]/g) || []).length;
    const detected = latin > arabic ? 'en' : 'ar';

    const valid = /^[a-z]{2,3}(-[a-z0-9]+)*$/i.test(declared || '');
    if (valid && isRtlLanguage(declared) === (detected === 'ar')) return declared.toLowerCase();
    return detected;
  }

  // Formats that EPUB readers cannot show (EMF, WMF, BMP, TIFF...) are redrawn as PNG when the
  // browser can decode them; otherwise the image is dropped.
  async function rasterize(buffer, type) {
    try {
      const bitmap = await createImageBitmap(new Blob([buffer], { type }));
      const canvas = document.createElement('canvas');
      canvas.width = bitmap.width;
      canvas.height = bitmap.height;
      canvas.getContext('2d').drawImage(bitmap, 0, 0);
      const blob = await new Promise((resolve) => canvas.toBlob(resolve, 'image/png'));
      if (!blob) return null;
      return { data: await blob.arrayBuffer(), mime: 'image/png' };
    } catch {
      return null;
    }
  }

  /* ---------- Splitting the HTML into chapters ---------- */

  function headingOf(el) {
    const match = /^H([1-6])$/.exec(el.tagName);
    if (!match) return null;
    const title = cleanText(el.textContent);
    return title ? { level: Number(match[1]), title } : null;
  }

  function pickSplitLevel(blocks) {
    const counts = [0, 0, 0, 0];
    blocks.forEach((block) => {
      const heading = headingOf(block);
      if (heading && heading.level <= 3) counts[heading.level] += 1;
    });
    for (let level = 1; level <= 3; level += 1) {
      if (counts[level] >= 2) return level;
    }
    return 0;
  }

  function buildSections(blocks, splitLevel) {
    let current = { blocks: [], size: 0 };
    const sections = [current];

    blocks.forEach((block) => {
      const heading = headingOf(block);
      const startsChapter = splitLevel && heading && heading.level === splitLevel;
      const tooLarge = !splitLevel && current.size > CHUNK_SIZE;
      if ((startsChapter || tooLarge) && current.blocks.length) {
        current = { blocks: [], size: 0 };
        sections.push(current);
      }
      current.blocks.push(block);
      current.size += block.textContent.length + block.querySelectorAll('img').length * 3000;
    });

    return sections.filter((section) => section.blocks.length);
  }

  function nestEntries(entries) {
    const root = { level: 0, children: [] };
    const stack = [root];
    entries.forEach((entry) => {
      const node = { ...entry, children: [] };
      while (stack[stack.length - 1].level >= node.level) stack.pop();
      stack[stack.length - 1].children.push(node);
      stack.push(node);
    });
    return root.children;
  }

  function treeDepth(nodes) {
    return nodes.reduce((max, node) => Math.max(max, 1 + treeDepth(node.children)), 0);
  }

  /* ---------- EPUB file templates ---------- */

  function xhtmlPage({ title, lang, rtl, body, stylesheet }) {
    const link = stylesheet ? `<link rel="stylesheet" type="text/css" href="${stylesheet}"/>\n` : '';
    return (
      XML_DECLARATION +
      '<!DOCTYPE html>\n' +
      `<html xmlns="${XHTML_NS}" xmlns:epub="${OPS_NS}" lang="${lang}" xml:lang="${lang}" dir="${rtl ? 'rtl' : 'ltr'}">\n` +
      `<head>\n<meta charset="utf-8"/>\n<title>${escapeXml(title)}</title>\n${link}</head>\n` +
      `<body>\n${body}\n</body>\n</html>\n`
    );
  }

  function navList(nodes) {
    const items = nodes.map(
      (node) =>
        `<li><a href="${escapeXml(node.href)}">${escapeXml(node.title)}</a>${node.children.length ? navList(node.children) : ''}</li>`
    );
    return `<ol>${items.join('')}</ol>`;
  }

  function ncxPoints(nodes, counter) {
    return nodes
      .map((node) => {
        counter.n += 1;
        const id = counter.n;
        const inner = node.children.length ? ncxPoints(node.children, counter) : '';
        return (
          `<navPoint id="navPoint-${id}" playOrder="${id}"><navLabel><text>${escapeXml(node.title)}</text></navLabel>` +
          `<content src="${escapeXml(node.href)}"/>${inner}</navPoint>`
        );
      })
      .join('');
  }

  /* ---------- Main conversion ---------- */

  async function convert(file, onProgress) {
    const report = (percent) => {
      if (onProgress) onProgress(percent);
    };

    if (typeof mammoth === 'undefined') throw new Error(STR.docx.errLibrary);

    report(5);
    const buffer = await file.arrayBuffer();
    const props = await readCoreProperties(buffer);

    // 1) Word -> HTML (images are collected so they can be stored as real files)
    const images = [];
    let result;
    try {
      result = await mammoth.convertToHtml(
        { arrayBuffer: buffer },
        {
          styleMap: ['u => u'],
          convertImage: mammoth.images.imgElement(async (image) => {
            const original = await image.readAsArrayBuffer();
            let data = original;
            let mime = image.contentType;
            let ext = IMAGE_EXT[mime];
            if (!ext) {
              const converted = await rasterize(original, mime);
              if (!converted) return { src: UNSUPPORTED_SRC };
              data = converted.data;
              mime = converted.mime;
              ext = 'png';
            }
            const name = `image${pad(images.length + 1)}.${ext}`;
            images.push({ name, data, mime });
            return { src: `../images/${name}` };
          }),
        }
      );
    } catch (error) {
      console.error(error);
      throw new Error(STR.docx.errRead);
    }
    report(45);

    const html = String(result.value || '').replace(INVALID_XML, '');
    const doc = new DOMParser().parseFromString(`<!DOCTYPE html><html><body>${html}</body></html>`, 'text/html');
    doc.querySelectorAll(`img[src="${UNSUPPORTED_SRC}"]`).forEach((img) => img.remove());

    const blocks = Array.from(doc.body.children);
    const fullText = doc.body.textContent || '';
    if (!cleanText(fullText) && !images.length) throw new Error(STR.docx.errEmpty);

    // 2) Book information
    const title = props.title || stripDocxExt(file.name) || 'Book';
    const author = props.creator && !GENERIC_AUTHOR.test(props.creator) ? props.creator : '';
    const lang = detectLanguage(fullText, props.language);
    const rtl = isRtlLanguage(lang);
    const tocTitle = rtl ? STR.docx.tocTitleAr : STR.docx.tocTitleEn;

    // 3) Chapters and table of contents
    const splitLevel = pickSplitLevel(blocks);
    const sections = buildSections(blocks, splitLevel);

    const usedIds = new Set(Array.from(doc.querySelectorAll('[id]'), (el) => el.id));
    let idCounter = 0;
    const newId = () => {
      let id;
      do {
        idCounter += 1;
        id = `heading-${idCounter}`;
      } while (usedIds.has(id));
      usedIds.add(id);
      return id;
    };

    const entries = [];
    sections.forEach((section, index) => {
      section.file = `chapter${pad(index + 1)}.xhtml`;
      section.title = title;
      section.blocks.forEach((block, position) => {
        const heading = headingOf(block);
        if (!heading || heading.level > MAX_TOC_LEVEL) return;
        if (!block.id) block.id = newId();
        if (position === 0) section.title = heading.title;
        entries.push({
          level: heading.level,
          title: heading.title,
          href: `text/${section.file}${position === 0 ? '' : `#${block.id}`}`,
        });
      });
    });

    const firstHeading = headingOf(sections[0].blocks[0]);
    if (!firstHeading || firstHeading.level > MAX_TOC_LEVEL) {
      entries.unshift({ level: splitLevel || 1, title, href: `text/${sections[0].file}` });
    }
    const toc = nestEntries(entries);
    report(60);

    // 4) Internal links must point at the chapter file that now holds their target
    const idToFile = new Map();
    sections.forEach((section) => {
      section.blocks.forEach((block) => {
        if (block.id && !idToFile.has(block.id)) idToFile.set(block.id, section.file);
        block.querySelectorAll('[id]').forEach((el) => {
          if (!idToFile.has(el.id)) idToFile.set(el.id, section.file);
        });
      });
    });
    doc.querySelectorAll('a[href^="#"]').forEach((anchor) => {
      const id = safeDecode(anchor.getAttribute('href').slice(1));
      const target = idToFile.get(id);
      if (target) anchor.setAttribute('href', `${target}#${id}`);
      else anchor.removeAttribute('href');
    });

    // 5) Assemble the EPUB package
    const serializer = new XMLSerializer();
    const sectionBody = (section) => {
      const wrapper = doc.createElement('body');
      section.blocks.forEach((block) => wrapper.appendChild(block));
      return serializer
        .serializeToString(wrapper)
        .replace(/^<body[^>]*>/, '')
        .replace(/<\/body>\s*$/, '');
    };

    const zip = new JSZip();
    const add = (name, data, options = {}) => zip.file(name, data, { createFolders: false, ...options });
    add('mimetype', 'application/epub+zip', { compression: 'STORE' });
    add(
      'META-INF/container.xml',
      XML_DECLARATION +
        '<container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container">\n' +
        '  <rootfiles>\n    <rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/>\n  </rootfiles>\n' +
        '</container>\n'
    );

    add('OEBPS/styles/style.css', BASE_CSS);

    sections.forEach((section) => {
      add(
        `OEBPS/text/${section.file}`,
        xhtmlPage({ title: section.title, lang, rtl, body: sectionBody(section), stylesheet: '../styles/style.css' })
      );
    });
    images.forEach((image) => add(`OEBPS/images/${image.name}`, image.data));
    report(75);

    const navBody = `<nav epub:type="toc" id="toc">\n<h1>${escapeXml(tocTitle)}</h1>\n${navList(toc)}\n</nav>`;
    add('OEBPS/nav.xhtml', xhtmlPage({ title: tocTitle, lang, rtl, body: navBody }));

    const bookId = `urn:uuid:${uuid()}`;
    const counter = { n: 0 };
    add(
      'OEBPS/toc.ncx',
      XML_DECLARATION +
        `<ncx xmlns="${NCX_NS}" version="2005-1" xml:lang="${lang}">\n` +
        `<head><meta name="dtb:uid" content="${bookId}"/><meta name="dtb:depth" content="${treeDepth(toc)}"/>` +
        '<meta name="dtb:totalPageCount" content="0"/><meta name="dtb:maxPageNumber" content="0"/></head>\n' +
        `<docTitle><text>${escapeXml(title)}</text></docTitle>\n` +
        `<navMap>${ncxPoints(toc, counter)}</navMap>\n</ncx>\n`
    );

    const manifest = [
      '<item id="nav" href="nav.xhtml" media-type="application/xhtml+xml" properties="nav"/>',
      '<item id="ncx" href="toc.ncx" media-type="application/x-dtbncx+xml"/>',
      '<item id="css" href="styles/style.css" media-type="text/css"/>',
      ...sections.map(
        (section, i) => `<item id="chapter${pad(i + 1)}" href="text/${section.file}" media-type="application/xhtml+xml"/>`
      ),
      ...images.map((image, i) => `<item id="image${pad(i + 1)}" href="images/${image.name}" media-type="${image.mime}"/>`),
    ];
    const spine = sections.map((section, i) => `<itemref idref="chapter${pad(i + 1)}"/>`);
    const modified = new Date().toISOString().replace(/\.\d{3}Z$/, 'Z');

    add(
      'OEBPS/content.opf',
      XML_DECLARATION +
        `<package xmlns="${OPF_NS}" version="3.0" unique-identifier="book-id" xml:lang="${lang}">\n` +
        `<metadata xmlns:dc="${DC_NS}">\n` +
        `<dc:identifier id="book-id">${bookId}</dc:identifier>\n` +
        `<dc:title>${escapeXml(title)}</dc:title>\n` +
        (author ? `<dc:creator>${escapeXml(author)}</dc:creator>\n` : '') +
        `<dc:language>${lang}</dc:language>\n` +
        `<meta property="dcterms:modified">${modified}</meta>\n` +
        '</metadata>\n' +
        `<manifest>\n${manifest.join('\n')}\n</manifest>\n` +
        `<spine toc="ncx"${rtl ? ' page-progression-direction="rtl"' : ''}>\n${spine.join('\n')}\n</spine>\n` +
        '</package>\n'
    );

    const blob = await zip.generateAsync(
      { type: 'blob', mimeType: 'application/epub+zip', compression: 'DEFLATE' },
      (meta) => report(75 + meta.percent * 0.25)
    );
    report(100);

    return { blob, info: { title, author, language: lang, rtl, chapters: sections.length, images: images.length } };
  }

  return { convert };
})();
