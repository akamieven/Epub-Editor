'use strict';

/*
 * EpubToDocx: يحوّل حزمة EPUB مفتوحة (openPackage) إلى ملف Word (.docx) داخل المتصفح.
 * لا يحتاج إلى مكتبات إضافية سوى JSZip، ولا يُرفع أي ملف إلى الإنترنت.
 *
 * يعتمد على دوال موجودة في epub.js:
 *   byTag, joinPath, safeDecode, parseXml, manifestItems, readMetadata, findOldCover, findCoverPage
 *
 * ما يُنقل من خيارات المحرر:
 *   - العنوان والمؤلف واللغة  -> خصائص المستند (Core Properties) ولغة النص
 *   - الغلاف                  -> الصفحة الأولى من المستند
 *   - اتجاه النص              -> الفقرات والقوائم والجداول واتجاه القسم
 *   - الخط                    -> الخط الافتراضي للمستند، ويُضمَّن داخل الملف عند الإمكان
 */
const EpubToDocx = (() => {
  const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const NS_WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
  const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const NS_PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
  const NS_XLINK = 'http://www.w3.org/1999/xlink';
  const REL_BASE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

  // A4 portrait with 2.54 cm margins
  const PAGE_W = 11906;
  const PAGE_H = 16838;
  const MARGIN = 1440;
  const CONTENT_TW = PAGE_W - MARGIN * 2;
  const EMU_PER_TW = 635;
  const EMU_PER_PX = 9525;
  const CONTENT_EMU = CONTENT_TW * EMU_PER_TW;
  const MAX_IMG_H = 22 * 360000;
  const BASE_SZ = 24; // half-points (12 pt)

  const RTL_LANGS = ['ar', 'fa', 'ur', 'he', 'ps', 'ku', 'sd', 'ug', 'yi', 'dv'];
  const WORD_LANG = {
    ar: 'ar-SA', fa: 'fa-IR', ur: 'ur-PK', he: 'he-IL', ps: 'ps-AF', sd: 'sd-Arab-PK', ug: 'ug-CN',
    en: 'en-US', fr: 'fr-FR', tr: 'tr-TR', de: 'de-DE', es: 'es-ES', it: 'it-IT', ru: 'ru-RU',
  };

  const INVALID_XML = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g;
  const RTL_CHAR = /[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFF]/;
  const LATIN_LETTER = /[A-Za-z\u00C0-\u024F]/;
  const LATIN_SEG =
    /[A-Za-z\u00C0-\u024F][A-Za-z\u00C0-\u024F0-9'’\-.,:;/()\s]*[A-Za-z\u00C0-\u024F0-9)]|[A-Za-z\u00C0-\u024F]/g;

  const BLOCK_TAGS = new Set([
    'p', 'div', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'ul', 'ol', 'li', 'table', 'blockquote', 'pre', 'hr',
    'figure', 'figcaption', 'section', 'article', 'aside', 'nav', 'header', 'footer', 'main', 'dl', 'dt',
    'dd', 'address', 'center', 'form', 'fieldset', 'details', 'summary', 'body', 'html',
  ]);
  const PARA_TAGS = new Set(['p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'li', 'dt', 'dd', 'figcaption', 'summary', 'address']);
  const SKIP_TAGS = new Set([
    'script', 'style', 'head', 'title', 'meta', 'link', 'noscript', 'template', 'audio', 'video', 'object',
    'iframe', 'canvas', 'map', 'select', 'textarea', 'button',
  ]);

  const HEADING_SIZES = [36, 30, 28, 26, 24, 24];

  /* ---------- Small helpers ---------- */

  const esc = (value) =>
    String(value)
      .replace(INVALID_XML, '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');

  const dirOf = (path) => (path.includes('/') ? path.slice(0, path.lastIndexOf('/')) : '');
  const baseLang = (lang) => String(lang || '').split('-')[0].toLowerCase();
  const isRtlLang = (lang) => RTL_LANGS.includes(baseLang(lang));
  const clamp = (n, lo, hi) => Math.max(lo, Math.min(hi, n));

  function wordLang(lang) {
    if (!lang) return 'en-US';
    if (lang.includes('-')) return lang;
    return WORD_LANG[lang.toLowerCase()] || lang.toLowerCase();
  }

  function randomGuid() {
    const bytes = new Uint8Array(16);
    crypto.getRandomValues(bytes);
    bytes[6] = (bytes[6] & 0x0f) | 0x40;
    bytes[8] = (bytes[8] & 0x3f) | 0x80;
    const hex = Array.from(bytes, (b) => b.toString(16).padStart(2, '0')).join('').toUpperCase();
    return hex;
  }

  /* ---------- Images ---------- */

  function sniffImage(bytes) {
    const b = bytes;
    if (b.length > 24 && b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) {
      const dv = new DataView(b.buffer, b.byteOffset, b.byteLength);
      return { ext: 'png', w: dv.getUint32(16), h: dv.getUint32(20) };
    }
    if (b.length > 10 && b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) {
      return { ext: 'gif', w: b[6] | (b[7] << 8), h: b[8] | (b[9] << 8) };
    }
    if (b.length > 4 && b[0] === 0xff && b[1] === 0xd8) {
      let pos = 2;
      while (pos + 9 < b.length) {
        if (b[pos] !== 0xff) {
          pos += 1;
          continue;
        }
        const marker = b[pos + 1];
        if (marker === 0xff) {
          pos += 1;
          continue;
        }
        if (marker === 0xd8 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd9)) {
          pos += 2;
          continue;
        }
        const isSof = marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc;
        if (isSof) return { ext: 'jpg', w: (b[pos + 7] << 8) | b[pos + 8], h: (b[pos + 5] << 8) | b[pos + 6] };
        pos += 2 + ((b[pos + 2] << 8) | b[pos + 3]);
      }
    }
    return null;
  }

  // Formats Word cannot show (WebP, SVG, BMP...) are redrawn as PNG when the browser can decode them.
  async function rasterizeToPng(bytes, hintMime) {
    if (typeof document === 'undefined') return null;
    const MAX = 2400;
    const mime = hintMime && /^image\//.test(hintMime) ? hintMime : 'image/png';
    const blob = new Blob([bytes], { type: mime });
    let source = null;
    let width = 0;
    let height = 0;
    try {
      if (typeof createImageBitmap === 'function' && !/svg/i.test(mime)) {
        source = await createImageBitmap(blob);
        width = source.width;
        height = source.height;
      }
    } catch {
      source = null;
    }
    if (!source) {
      const url = URL.createObjectURL(blob);
      try {
        const img = new Image();
        img.src = url;
        await img.decode();
        source = img;
        width = img.naturalWidth || 800;
        height = img.naturalHeight || 600;
      } catch {
        return null;
      } finally {
        setTimeout(() => URL.revokeObjectURL(url), 2000);
      }
    }
    if (!width || !height) return null;
    const scale = Math.min(1, MAX / Math.max(width, height));
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.round(width * scale));
    canvas.height = Math.max(1, Math.round(height * scale));
    canvas.getContext('2d').drawImage(source, 0, 0, canvas.width, canvas.height);
    const out = await new Promise((resolve) => canvas.toBlob(resolve, 'image/png'));
    if (!out) return null;
    return { bytes: new Uint8Array(await out.arrayBuffer()), ext: 'png', w: canvas.width, h: canvas.height };
  }

  async function prepareImage(bytes, hintMime) {
    const sniffed = sniffImage(bytes);
    if (sniffed && sniffed.w > 0 && sniffed.h > 0) return { bytes, ext: sniffed.ext, w: sniffed.w, h: sniffed.h };
    return rasterizeToPng(bytes, hintMime);
  }

  function dataUriBytes(uri) {
    const match = /^data:([^;,]*)(;base64)?,(.*)$/s.exec(uri);
    if (!match) return null;
    try {
      if (match[2]) {
        const bin = atob(match[3]);
        const out = new Uint8Array(bin.length);
        for (let i = 0; i < bin.length; i += 1) out[i] = bin.charCodeAt(i);
        return { bytes: out, mime: match[1] };
      }
      return { bytes: new TextEncoder().encode(decodeURIComponent(match[3])), mime: match[1] };
    } catch {
      return null;
    }
  }

  /* ---------- Fonts ---------- */

  // Reads family/sub-family names and the embedding permission from a TrueType file.
  function readFontInfo(buffer) {
    try {
      const dv = new DataView(buffer);
      const tag = dv.getUint32(0);
      const isTrueType = tag === 0x00010000 || tag === 0x74727565; // 'true'
      const isCff = tag === 0x4f54544f; // 'OTTO'
      if (!isTrueType && !isCff) return null;

      const count = dv.getUint16(4);
      const tables = {};
      for (let i = 0; i < count; i += 1) {
        const o = 12 + i * 16;
        const name = String.fromCharCode(dv.getUint8(o), dv.getUint8(o + 1), dv.getUint8(o + 2), dv.getUint8(o + 3));
        tables[name] = { offset: dv.getUint32(o + 8), length: dv.getUint32(o + 12) };
      }

      const names = {};
      const nameTable = tables.name;
      if (nameTable) {
        const base = nameTable.offset;
        const n = dv.getUint16(base + 2);
        const strings = base + dv.getUint16(base + 4);
        for (let i = 0; i < n; i += 1) {
          const r = base + 6 + i * 12;
          const platform = dv.getUint16(r);
          const lang = dv.getUint16(r + 4);
          const id = dv.getUint16(r + 6);
          const len = dv.getUint16(r + 8);
          const off = strings + dv.getUint16(r + 10);
          if (id !== 1 && id !== 2) continue;
          let text = '';
          if (platform === 3 || platform === 0) {
            for (let k = 0; k + 1 < len; k += 2) text += String.fromCharCode(dv.getUint16(off + k));
          } else if (platform === 1) {
            for (let k = 0; k < len; k += 1) text += String.fromCharCode(dv.getUint8(off + k));
          } else continue;
          const preferred = platform === 3 && lang === 0x409;
          if (!names[id] || preferred) names[id] = text.trim();
        }
      }

      let restricted = false;
      if (tables['OS/2']) {
        const fsType = dv.getUint16(tables['OS/2'].offset + 8);
        restricted = (fsType & 0x0002) !== 0;
      }

      const sub = (names[2] || 'Regular').toLowerCase();
      return {
        family: names[1] || '',
        bold: /bold/.test(sub),
        embeddable: isTrueType && !restricted,
      };
    } catch {
      return null;
    }
  }

  // Word stores embedded fonts as .odttf: the first 32 bytes are XOR-ed with the font key.
  function obfuscateFont(buffer, guidHex) {
    const data = new Uint8Array(buffer.slice(0));
    const key = [];
    for (let i = 0; i < 16; i += 1) key.push(parseInt(guidHex.substr(i * 2, 2), 16));
    for (let i = 0; i < 32 && i < data.length; i += 1) data[i] ^= key[15 - (i % 16)];
    return data;
  }

  /* ---------- CSS (a small subset: tag, .class, #id and combinations) ---------- */

  function parseDeclarations(text) {
    const out = {};
    String(text || '')
      .split(';')
      .forEach((part) => {
        const i = part.indexOf(':');
        if (i < 0) return;
        const prop = part.slice(0, i).trim().toLowerCase();
        let value = part.slice(i + 1).trim();
        let important = false;
        if (/!important\s*$/i.test(value)) {
          important = true;
          value = value.replace(/\s*!important\s*$/i, '');
        }
        if (prop) out[prop] = { value: value.toLowerCase(), raw: value, important };
      });
    expandShorthands(out);
    return out;
  }

  function expandShorthands(map) {
    const margin = map.margin;
    if (margin) {
      const v = margin.value.split(/\s+/);
      const [t, r, b, l] = [v[0], v[1] ?? v[0], v[2] ?? v[0], v[3] ?? v[1] ?? v[0]];
      const make = (value) => ({ ...margin, value, raw: value });
      if (!map['margin-top']) map['margin-top'] = make(t);
      if (!map['margin-right']) map['margin-right'] = make(r);
      if (!map['margin-bottom']) map['margin-bottom'] = make(b);
      if (!map['margin-left']) map['margin-left'] = make(l);
    }
    const deco = map['text-decoration-line'];
    if (deco && !map['text-decoration']) map['text-decoration'] = deco;
  }

  function parseCss(text, rules, orderRef) {
    const source = String(text || '')
      .replace(/\/\*[\s\S]*?\*\//g, '')
      .replace(/<!--|-->/g, '')
      .replace(/@(import|charset|namespace)[^;]*;/gi, '');
    let i = 0;
    const n = source.length;
    while (i < n) {
      const open = source.indexOf('{', i);
      if (open < 0) break;
      const selector = source.slice(i, open).trim();
      let depth = 1;
      let j = open + 1;
      while (j < n && depth > 0) {
        if (source[j] === '{') depth += 1;
        else if (source[j] === '}') depth -= 1;
        j += 1;
      }
      const body = source.slice(open + 1, j - 1);
      i = j;
      if (!selector || selector.startsWith('@')) continue;

      const decls = parseDeclarations(body);
      selector.split(',').forEach((sel) => {
        const m = /^([a-z][a-z0-9]*|\*)?((?:[.#][\w-]+)*)$/i.exec(sel.trim());
        if (!m) return;
        const tag = m[1] && m[1] !== '*' ? m[1].toLowerCase() : null;
        const classes = [];
        let id = null;
        (m[2].match(/[.#][\w-]+/g) || []).forEach((part) => {
          if (part[0] === '.') classes.push(part.slice(1));
          else id = part.slice(1);
        });
        if (!tag && !classes.length && !id && m[1] !== '*') return;
        const spec = (id ? 100 : 0) + classes.length * 10 + (tag ? 1 : 0);
        orderRef.n += 1;
        rules.push({ tag, classes, id, spec, order: orderRef.n, decls });
      });
    }
  }

  function buildCssIndex(rules) {
    const index = { byId: new Map(), byClass: new Map(), byTag: new Map(), any: [] };
    const put = (map, key, rule) => {
      if (!map.has(key)) map.set(key, []);
      map.get(key).push(rule);
    };
    rules.forEach((rule) => {
      if (rule.id) put(index.byId, rule.id, rule);
      else if (rule.classes.length) put(index.byClass, rule.classes[0], rule);
      else if (rule.tag) put(index.byTag, rule.tag, rule);
      else index.any.push(rule);
    });
    return index;
  }

  function computeStyle(index, el, tag) {
    const id = el.getAttribute('id') || '';
    const classes = (el.getAttribute('class') || '').split(/\s+/).filter(Boolean);
    const candidates = new Set();
    if (id && index.byId.has(id)) index.byId.get(id).forEach((r) => candidates.add(r));
    classes.forEach((c) => index.byClass.has(c) && index.byClass.get(c).forEach((r) => candidates.add(r)));
    if (index.byTag.has(tag)) index.byTag.get(tag).forEach((r) => candidates.add(r));
    index.any.forEach((r) => candidates.add(r));

    const matched = [];
    candidates.forEach((r) => {
      if (r.tag && r.tag !== tag) return;
      if (r.id && r.id !== id) return;
      if (!r.classes.every((c) => classes.includes(c))) return;
      matched.push(r);
    });
    matched.sort((a, b) => a.spec - b.spec || a.order - b.order);

    const result = {};
    const important = {};
    const apply = (decls) => {
      Object.entries(decls).forEach(([prop, d]) => {
        if (d.important) important[prop] = d.value;
        else result[prop] = d.value;
      });
    };
    matched.forEach((r) => apply(r.decls));
    const inline = el.getAttribute('style');
    if (inline) apply(parseDeclarations(inline));
    return { ...result, ...important };
  }

  function toTwips(value, em = 240) {
    if (value == null) return null;
    const m = /^(-?[\d.]+)(px|pt|em|rem|ex|cm|mm|in|%)?$/i.exec(String(value).trim());
    if (!m) return null;
    const n = parseFloat(m[1]);
    if (Number.isNaN(n)) return null;
    switch ((m[2] || '').toLowerCase()) {
      case 'px': return n * 15;
      case 'pt': return n * 20;
      case 'em': case 'rem': return n * em;
      case 'ex': return (n * em) / 2;
      case 'cm': return n * 567;
      case 'mm': return n * 56.7;
      case 'in': return n * 1440;
      case '': return n === 0 ? 0 : null;
      default: return null;
    }
  }

  function parseAlign(value) {
    const v = String(value || '').trim();
    if (/center/.test(v)) return 'center';
    if (v === 'justify') return 'justify';
    if (v === 'left' || v === 'right' || v === 'start' || v === 'end') return v;
    return null;
  }

  function sizeFactor(value) {
    const v = String(value || '').trim();
    const keywords = { 'xx-small': 0.6, 'x-small': 0.75, small: 0.85, smaller: 0.85, medium: 1, large: 1.2, larger: 1.2, 'x-large': 1.5, 'xx-large': 2 };
    if (keywords[v]) return { rel: keywords[v] };
    const m = /^([\d.]+)(em|rem|%|pt|px)$/.exec(v);
    if (!m) return null;
    const n = parseFloat(m[1]);
    if (m[2] === 'em' || m[2] === 'rem') return { rel: n };
    if (m[2] === '%') return { rel: n / 100 };
    if (m[2] === 'pt') return { abs: n / 12 };
    return { abs: (n * 0.75) / 12 };
  }

  function parseColor(value) {
    const v = String(value || '').trim();
    let hex = null;
    let m = /^#([0-9a-f]{3})$/i.exec(v);
    if (m) hex = m[1].split('').map((c) => c + c).join('');
    m = /^#([0-9a-f]{6})$/i.exec(v);
    if (m) hex = m[1];
    m = /^rgba?\(\s*(\d+)[,\s]+(\d+)[,\s]+(\d+)/i.exec(v);
    if (m) hex = [m[1], m[2], m[3]].map((x) => clamp(parseInt(x, 10), 0, 255).toString(16).padStart(2, '0')).join('');
    const names = { red: 'FF0000', blue: '0000FF', green: '008000', gray: '808080', grey: '808080', brown: '8B4513', maroon: '800000', navy: '000080', purple: '800080', orange: 'FFA500' };
    if (names[v]) hex = names[v];
    if (!hex) return null;
    hex = hex.toUpperCase();
    const r = parseInt(hex.slice(0, 2), 16);
    const g = parseInt(hex.slice(2, 4), 16);
    const b = parseInt(hex.slice(4, 6), 16);
    const luminance = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
    if (luminance > 0.9 || hex === '000000') return null; // keep the page readable
    return hex;
  }

  function parseLengthPx(value) {
    const m = /^([\d.]+)(px|pt|em|rem|cm|mm|in|%)?$/i.exec(String(value || '').trim());
    if (!m) return null;
    const n = parseFloat(m[1]);
    const unit = (m[2] || 'px').toLowerCase();
    if (unit === '%') return { pct: n };
    const factor = { px: 1, pt: 4 / 3, em: 16, rem: 16, cm: 37.8, mm: 3.78, in: 96 }[unit];
    return { px: n * factor };
  }

  /* ---------- Script splitting for mixed Arabic / Latin text ---------- */

  function splitScripts(text, bidiPara) {
    const hasRtl = RTL_CHAR.test(text);
    if (!hasRtl && !bidiPara) return [{ text, rtl: false }];
    if (!LATIN_LETTER.test(text)) return [{ text, rtl: true }];
    const out = [];
    let last = 0;
    let m;
    LATIN_SEG.lastIndex = 0;
    while ((m = LATIN_SEG.exec(text))) {
      if (m.index > last) out.push({ text: text.slice(last, m.index), rtl: true });
      out.push({ text: m[0], rtl: false });
      last = m.index + m[0].length;
    }
    if (last < text.length) out.push({ text: text.slice(last), rtl: true });
    return out;
  }

  /* ---------- Static document parts ---------- */

  function stylesXml(fonts, langTag, bidiTag) {
    const headings = HEADING_SIZES.map((sz, i) => {
      const latinSz = Math.round((sz * fonts.latinSize) / BASE_SZ);
      const csSz = Math.round((sz * fonts.csSize) / BASE_SZ);
      return (
        `<w:style w:type="paragraph" w:styleId="Heading${i + 1}"><w:name w:val="heading ${i + 1}"/><w:basedOn w:val="Normal"/>` +
        `<w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/>` +
        `<w:spacing w:before="360" w:after="160"/><w:jc w:val="center"/><w:outlineLvl w:val="${i}"/></w:pPr>` +
        `<w:rPr><w:b/><w:bCs/><w:sz w:val="${latinSz}"/><w:szCs w:val="${csSz}"/></w:rPr></w:style>`
      );
    }).join('');

    return (
      XML_DECL +
      `<w:styles xmlns:w="${NS_W}"><w:docDefaults><w:rPrDefault><w:rPr>` +
      `<w:rFonts w:ascii="${esc(fonts.latin)}" w:hAnsi="${esc(fonts.latin)}" w:eastAsia="${esc(fonts.latin)}" w:cs="${esc(fonts.cs)}"/>` +
      `<w:sz w:val="${fonts.latinSize}"/><w:szCs w:val="${fonts.csSize}"/><w:lang w:val="${langTag}" w:eastAsia="en-US" w:bidi="${bidiTag}"/>` +
      '</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="336" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
      '<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/></w:style>' +
      '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/>' +
      '<w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>' +
      headings +
      '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:uiPriority w:val="99"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>' +
      '</w:styles>'
    );
  }

  function numberingXml(orderedNums) {
    const bulletChars = ['•', '–', '•', '–', '•', '–', '•', '–', '•'];
    const level = (i, fmt, text, extra = '') =>
      `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/>` +
      `<w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr>${extra}</w:lvl>`;
    let bullets = '';
    let decimals = '';
    for (let i = 0; i < 9; i += 1) {
      bullets += level(i, 'bullet', bulletChars[i], '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial" w:hint="default"/></w:rPr>');
      decimals += level(i, 'decimal', `%${i + 1}.`);
    }
    const nums = orderedNums
      .map(
        (n) =>
          `<w:num w:numId="${n.id}"><w:abstractNumId w:val="1"/><w:lvlOverride w:ilvl="${n.ilvl}"><w:startOverride w:val="${n.start}"/></w:lvlOverride></w:num>`
      )
      .join('');
    return (
      XML_DECL +
      `<w:numbering xmlns:w="${NS_W}">` +
      `<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>${bullets}</w:abstractNum>` +
      `<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/>${decimals}</w:abstractNum>` +
      '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
      nums +
      '</w:numbering>'
    );
  }

  /* ---------- Main conversion ---------- */

  async function convert(pkg, options, onProgress) {
    const report = (percent) => {
      if (onProgress) onProgress(percent);
    };
    const warnings = [];
    const meta = readMetadata(pkg);

    const title = options.title || meta.title || 'Book';
    const author = options.author || meta.creator || '';

    /* 1) Reading order */
    const items = manifestItems(pkg);
    const byId = new Map(items.map((item) => [item.getAttribute('id'), item]));
    const isHtml = (item) => /x?html/i.test(item.getAttribute('media-type') || '');
    const spineItems = byTag(pkg.spine, 'itemref')
      .map((ref) => byId.get(ref.getAttribute('idref')))
      .filter((item) => item && isHtml(item) && !/(^|\s)nav(\s|$)/.test(item.getAttribute('properties') || ''));
    if (!spineItems.length) throw new Error(STR.docxOut.errEmpty);

    /* 2) Cover */
    let coverInfo = null;
    try {
      let raw = null;
      if (options.coverFile) {
        raw = { bytes: new Uint8Array(await options.coverFile.arrayBuffer()), mime: options.coverFile.type };
      } else {
        const old = findOldCover(pkg);
        const entry = old && pkg.zip.file(joinPath(pkg.opfDir, old.getAttribute('href')));
        if (entry) raw = { bytes: await entry.async('uint8array'), mime: old.getAttribute('media-type') };
      }
      if (raw) coverInfo = await prepareImage(raw.bytes, raw.mime);
    } catch (error) {
      console.warn('Cover skipped:', error);
    }
    let coverPageHref = null;
    if (coverInfo) {
      try {
        coverPageHref = await findCoverPage(pkg);
      } catch {
        coverPageHref = null;
      }
    }

    /* 3) Parse every content file */
    const docs = [];
    for (let i = 0; i < spineItems.length; i += 1) {
      const item = spineItems[i];
      const href = item.getAttribute('href');
      const path = joinPath(pkg.opfDir, href);
      const entry = pkg.zip.file(path);
      if (entry) {
        const text = (await entry.async('text')).replace(/^\uFEFF/, '');
        let doc;
        try {
          doc = parseXml(text, 'application/xhtml+xml');
        } catch {
          doc = new DOMParser().parseFromString(text, 'text/html');
        }
        const body = byTag(doc, 'body')[0];
        if (body) {
          const textLength = (body.textContent || '').replace(/\s+/g, '').length;
          const isCoverPage = coverPageHref && href === coverPageHref && textLength < 80;
          if (!isCoverPage) docs.push({ path, doc, body });
        }
      }
      report(2 + ((i + 1) / spineItems.length) * 8);
    }
    if (!docs.length && !coverInfo) throw new Error(STR.docxOut.errEmpty);

    /* 4) Language, direction, font */
    const sample = docs.length ? (docs[0].body.textContent || '').slice(0, 20000) : '';
    const arabicCount = (sample.match(/[\u0600-\u06FF]/g) || []).length;
    const latinCount = (sample.match(/[A-Za-z]/g) || []).length;
    const lang = options.language || meta.language || (arabicCount >= latinCount ? 'ar' : 'en');
    const forcedDir = options.direction !== 'none' ? options.direction : null;
    const baseDir = forcedDir || (isRtlLang(lang) ? 'rtl' : 'ltr');
    const bookRtl = baseDir === 'rtl';

    const fonts = {
      latin: 'Times New Roman',
      cs: bookRtl ? 'Traditional Arabic' : 'Times New Roman',
      csSize: bookRtl ? 36 : 24,
      latinSize: bookRtl ? 28 : 24,
    };
    let embeddedFont = null;
    let forceBold = false;
    const userFont = options.font;
    if (userFont && userFont.type !== 'none') {
      let family = userFont.name;
      if (userFont.file) {
        const buffer = await userFont.file.arrayBuffer();
        const info = readFontInfo(buffer);
        if (info && info.family) family = info.family;
        if (info && info.embeddable) {
          embeddedFont = { family, bold: info.bold, buffer };
          forceBold = info.bold;
        } else {
          warnings.push(STR.docxOut.warnFontNotEmbedded(family));
        }
      } else {
        warnings.push(STR.docxOut.warnFontNotEmbedded(family));
      }
      fonts.latin = family;
      fonts.cs = family;
      fonts.csSize = 32;
      fonts.latinSize = bookRtl ? 26 : 24;
    }

    /* 5) Anchors: which ids exist, and which of them are linked to */
    const pagePaths = new Set(docs.map((d) => d.path));
    const idsByPage = new Map();
    docs.forEach(({ path, doc }) => {
      const ids = new Set();
      Array.from(doc.getElementsByTagName('*')).forEach((el) => {
        const id = el.getAttribute('id') || (el.localName === 'a' ? el.getAttribute('name') : '');
        if (id) ids.add(id);
      });
      idsByPage.set(path, ids);
    });

    const splitHref = (href, pagePath) => {
      const trimmed = String(href).trim();
      if (!trimmed) return null;
      if (trimmed.startsWith('#')) return { page: pagePath, frag: safeDecode(trimmed.slice(1)) };
      if (/^[a-z][a-z0-9+.-]*:/i.test(trimmed)) return { external: trimmed };
      const hashAt = trimmed.indexOf('#');
      const pathPart = hashAt < 0 ? trimmed : trimmed.slice(0, hashAt);
      const frag = hashAt < 0 ? '' : safeDecode(trimmed.slice(hashAt + 1));
      const page = pathPart ? joinPath(dirOf(pagePath), pathPart) : pagePath;
      return { page, frag };
    };

    const internalKey = (parts) => {
      if (!parts || parts.external || !pagePaths.has(parts.page)) return null;
      if (!parts.frag) return parts.page;
      return idsByPage.get(parts.page).has(parts.frag) ? `${parts.page}#${parts.frag}` : null;
    };

    const targets = new Set();
    docs.forEach(({ path, doc }) => {
      Array.from(doc.getElementsByTagName('*'))
        .filter((el) => el.localName === 'a' && el.getAttribute('href'))
        .forEach((a) => {
          const key = internalKey(splitHref(a.getAttribute('href'), path));
          if (key) targets.add(key);
        });
    });

    const bookmarkNames = new Map();
    const bookmarkName = (key) => {
      if (!bookmarkNames.has(key)) bookmarkNames.set(key, `bm_${bookmarkNames.size + 1}`);
      return bookmarkNames.get(key);
    };
    let bookmarkId = 0;

    /* 6) Images */
    const imageCache = new Map();
    const imageSrcOf = (el) => {
      if (el.localName === 'img') return el.getAttribute('src');
      return el.getAttributeNS(NS_XLINK, 'href') || el.getAttribute('xlink:href') || el.getAttribute('href');
    };
    const imageKey = (pagePath, src) => (/^data:/i.test(src) ? src : joinPath(dirOf(pagePath), src));

    for (let i = 0; i < docs.length; i += 1) {
      const { path, body } = docs[i];
      const nodes = Array.from(body.getElementsByTagName('*')).filter((el) => el.localName === 'img' || el.localName === 'image');
      for (const el of nodes) {
        const src = imageSrcOf(el);
        if (!src) continue;
        const key = imageKey(path, src.trim());
        if (imageCache.has(key)) continue;
        let info = null;
        try {
          let raw = null;
          if (/^data:/i.test(key)) raw = dataUriBytes(key);
          else {
            const entry = pkg.zip.file(key);
            if (entry) raw = { bytes: await entry.async('uint8array'), mime: '' };
          }
          if (raw) info = await prepareImage(raw.bytes, raw.mime);
        } catch (error) {
          console.warn(`Image skipped: ${key}`, error);
        }
        imageCache.set(key, info);
      }
      report(10 + ((i + 1) / docs.length) * 15);
    }

    /* ---------- Output state ---------- */
    const media = []; // { name, bytes }
    const mediaByKey = new Map();
    const relationships = []; // { id, type, target, external }
    const externalLinks = new Map();
    const orderedNums = [];
    let nextNumId = 2;
    let docPrId = 0;
    const nextRel = () => `rId${relationships.length + 10}`;

    const ctx = {
      pendingBm: [],
      breakNext: false,
      maxW: CONTENT_EMU,
      cssIndex: buildCssIndex([]),
      pagePath: '',
    };

    const imageRelId = (key, info) => {
      if (mediaByKey.has(key)) return mediaByKey.get(key);
      const name = `image${media.length + 1}.${info.ext}`;
      media.push({ name, bytes: info.bytes });
      const id = nextRel();
      relationships.push({ id, type: `${REL_BASE}/image`, target: `media/${name}` });
      mediaByKey.set(key, id);
      return id;
    };

    const drawingXml = (relId, cx, cy, descr) => {
      docPrId += 1;
      return (
        '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
        `<wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${docPrId}" name="Picture ${docPrId}" descr="${esc(descr || '')}"/>` +
        `<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="${NS_A}" noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
        `<a:graphic xmlns:a="${NS_A}"><a:graphicData uri="${NS_PIC}"><pic:pic xmlns:pic="${NS_PIC}">` +
        `<pic:nvPicPr><pic:cNvPr id="${docPrId}" name="Picture ${docPrId}"/><pic:cNvPicPr/></pic:nvPicPr>` +
        `<pic:blipFill><a:blip r:embed="${relId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
        `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
        '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>'
      );
    };

    /* ---------- Run and paragraph builders ---------- */

    const rPrXml = (rp, rtl, isHeading) => {
      let x = '';
      if (rp.extLink) x += '<w:rStyle w:val="Hyperlink"/>';
      if (rp.mono && !userFont) x += '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New"/>';
      let bold = rp.bold;
      if (forceBold && bold === undefined) bold = true;
      if (bold === true) x += '<w:b/><w:bCs/>';
      else if (bold === false) x += '<w:b w:val="0"/><w:bCs w:val="0"/>';
      if (rp.italic === true) x += '<w:i/><w:iCs/>';
      else if (rp.italic === false) x += '<w:i w:val="0"/><w:iCs w:val="0"/>';
      if (rp.smallCaps) x += '<w:smallCaps/>';
      if (rp.strike) x += '<w:strike/>';
      if (rp.color) x += `<w:color w:val="${rp.color}"/>`;
      if (!isHeading && rp.scale && Math.abs(rp.scale - 1) > 0.04) {
        x += `<w:sz w:val="${clamp(Math.round(fonts.latinSize * rp.scale), 12, 120)}"/><w:szCs w:val="${clamp(Math.round(fonts.csSize * rp.scale), 12, 160)}"/>`;
      }
      if (rp.underline) x += '<w:u w:val="single"/>';
      if (rp.vert) x += `<w:vertAlign w:val="${rp.vert}"/>`;
      if (rtl) x += '<w:rtl/>';
      return x ? `<w:rPr>${x}</w:rPr>` : '';
    };

    const textRunsXml = (text, rp, para, bidi) =>
      splitScripts(text, bidi)
        .map(
          (seg) =>
            `<w:r>${rPrXml(rp, seg.rtl, para.isHeading)}<w:t xml:space="preserve">${esc(seg.text)}</w:t></w:r>`
        )
        .join('');

    const newPara = (blk) => {
      const para = {
        blk,
        runs: [],
        isHeading: blk.level > 0,
        level: blk.level,
        pb: Boolean(blk.pb),
        num: null,
        contIndent: 0,
      };
      blk.pb = false;
      if (blk.numRef) {
        if (!blk.numRef.used) {
          para.num = blk.numRef;
          blk.numRef.used = true;
        } else {
          para.contIndent = (blk.numRef.ilvl + 1) * 720;
        }
      }
      ctx.pendingBm.splice(0).forEach((name) => para.runs.push({ bm: name }));
      return para;
    };

    const hasContent = (para) => para.runs.some((r) => r.br || r.tab || r.img || (r.text && r.text.trim() !== ''));

    const paraDir = (blk) => forcedDir || (blk.dir === 'rtl' || blk.dir === 'ltr' ? blk.dir : baseDir);

    const paragraphXml = (para, innerXml) => {
      const blk = para.blk;
      const bidi = paraDir(blk) === 'rtl';

      let align = null;
      if (forcedDir) {
        if (para.isHeading || blk.align === 'center') align = 'center';
        else align = bidi && !blk.pre ? 'justify' : 'left';
      }
      else align = blk.align || (para.isHeading ? 'center' : null);
      let jc = null;
      if (align === 'center') jc = 'center';
      else if (align === 'justify') jc = 'both';
      else if (align === 'left') jc = bidi ? 'right' : 'left';
      else if (align === 'right') jc = bidi ? 'left' : 'right';
      else if (align === 'start') jc = 'left';
      else if (align === 'end') jc = 'right';

      const startInd = clamp(Math.round(bidi ? blk.mR : blk.mL), 0, 6000) + para.contIndent;
      const endInd = clamp(Math.round(bidi ? blk.mL : blk.mR), 0, 6000);
      let ind = '';
      if (startInd) ind += ` w:left="${startInd}"`;
      if (endInd) ind += ` w:right="${endInd}"`;
      if (!para.isHeading && !para.num && blk.indent && align !== 'center') {
        const v = clamp(Math.round(blk.indent), -2000, 3000);
        if (v > 0) ind += ` w:firstLine="${v}"`;
        else if (v < 0) ind += ` w:hanging="${-v}"`;
      }

      let spacing = '';
      if (blk.spBefore != null) spacing += ` w:before="${clamp(Math.round(blk.spBefore), 0, 1440)}"`;
      if (blk.spAfter != null) spacing += ` w:after="${clamp(Math.round(blk.spAfter), 0, 1440)}"`;

      let pPr = '';
      if (para.isHeading) pPr += `<w:pStyle w:val="Heading${para.level}"/>`;
      if (para.pb || ctx.breakNext) {
        pPr += '<w:pageBreakBefore/>';
        ctx.breakNext = false;
      }
      if (para.num) pPr += `<w:numPr><w:ilvl w:val="${para.num.ilvl}"/><w:numId w:val="${para.num.numId}"/></w:numPr>`;
      if (blk.hr) pPr += '<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="808080"/></w:pBdr>';
      if (bidi) pPr += '<w:bidi/>';
      if (spacing) pPr += `<w:spacing${spacing}/>`;
      if (ind) pPr += `<w:ind${ind}/>`;
      if (jc) pPr += `<w:jc w:val="${jc}"/>`;
      return { xml: `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${innerXml}</w:p>` };
    };

    // Turns the collected runs of one paragraph into XML (or nothing, when it is empty).
    const finishPara = (para) => {
      if (!para) return '';
      const runs = para.runs;
      if (!para.blk.pre) {
        while (runs.length && runs[runs.length - 1].text !== undefined) {
          const last = runs[runs.length - 1];
          last.text = last.text.replace(/[ \t\r\n\f]+$/, '');
          if (last.text) break;
          runs.pop();
        }
      }
      if (!hasContent(para)) {
        runs.forEach((r) => r.bm && ctx.pendingBm.push(r.bm));
        if (para.num) para.num.used = false;
        return '';
      }

      // A paragraph made only of line breaks is a spacer: one empty paragraph per break.
      if (runs.every((r) => r.br || r.bm || (r.text !== undefined && r.text.trim() === ''))) {
        const count = Math.max(1, runs.filter((r) => r.br).length);
        let out = '';
        for (let i = 0; i < count; i += 1) {
          const bms = i === 0 ? runs.filter((r) => r.bm).map((r) => bookmarkXml(r.bm)).join('') : '';
          out += paragraphXml({ ...para, runs: [] }, bms).xml;
        }
        return out;
      }

      const dirIsRtl = paraDir(para.blk) === 'rtl';
      let inner = '';
      let i = 0;
      while (i < runs.length) {
        const run = runs[i];
        const link = run.rp && run.rp.link;
        if (link) {
          let group = '';
          while (i < runs.length && runs[i].rp && runs[i].rp.link === link) {
            group += runXml(runs[i], para, dirIsRtl);
            i += 1;
          }
          inner += link.anchor
            ? `<w:hyperlink w:anchor="${link.anchor}" w:history="1">${group}</w:hyperlink>`
            : `<w:hyperlink r:id="${link.rid}" w:history="1">${group}</w:hyperlink>`;
        } else {
          inner += runXml(run, para, dirIsRtl);
          i += 1;
        }
      }
      return paragraphXml(para, inner).xml;
    };

    const bookmarkXml = (name) => {
      bookmarkId += 1;
      return `<w:bookmarkStart w:id="${bookmarkId}" w:name="${name}"/><w:bookmarkEnd w:id="${bookmarkId}"/>`;
    };

    const runXml = (run, para, bidi) => {
      if (run.bm) return bookmarkXml(run.bm);
      if (run.br) return '<w:r><w:br/></w:r>';
      if (run.tab) return '<w:r><w:tab/></w:r>';
      if (run.img) return `<w:r>${run.img}</w:r>`;
      return textRunsXml(run.text, run.rp, para, bidi);
    };

    /* ---------- Style derivation ---------- */

    const deriveBlk = (el, tag, css, parent) => {
      const b = { ...parent };
      b.level = /^h[1-6]$/.test(tag) ? Number(tag[1]) : 0;
      b.spBefore = null;
      b.spAfter = null;
      b.pb = false;
      b.hr = false;
      if (tag === 'pre') b.pre = true;

      const align = parseAlign(css['text-align']) || (tag === 'center' ? 'center' : null) || parseAlign(el.getAttribute('align'));
      if (align) b.align = align;
      if (tag === 'th' && !b.align) b.align = 'center';

      const dirAttr = (el.getAttribute('dir') || css.direction || '').toLowerCase();
      if (dirAttr === 'rtl' || dirAttr === 'ltr') b.dir = dirAttr;

      const indent = toTwips(css['text-indent']);
      if (indent != null) b.indent = indent;

      if (tag !== 'body' && tag !== 'html') {
        const ml = toTwips(css['margin-left']);
        const mr = toTwips(css['margin-right']);
        if (ml != null) b.mL = parent.mL + ml;
        if (mr != null) b.mR = parent.mR + mr;
        const mt = toTwips(css['margin-top']);
        const mb = toTwips(css['margin-bottom']);
        if (mt != null) b.spBefore = mt;
        if (mb != null) b.spAfter = mb;
        if (tag === 'blockquote' && ml == null && mr == null) {
          b.mL = parent.mL + 720;
          b.mR = parent.mR + 720;
        }
        if (tag === 'dd' && ml == null) b.mL = parent.mL + 720;
      }

      const pbv = `${css['page-break-before'] || ''} ${css['break-before'] || ''}`;
      if (/\b(always|page|left|right)\b/.test(pbv)) b.pb = true;
      return b;
    };

    const deriveRp = (tag, css, parent, isBlock) => {
      const r = { ...parent };
      switch (tag) {
        case 'b': case 'strong': case 'th': case 'dt': r.bold = true; break;
        case 'i': case 'em': case 'cite': case 'dfn': case 'var': r.italic = true; break;
        case 'u': case 'ins': r.underline = true; break;
        case 's': case 'strike': case 'del': r.strike = true; break;
        case 'sup': r.vert = 'superscript'; break;
        case 'sub': r.vert = 'subscript'; break;
        case 'small': r.scale = (r.scale || 1) * 0.85; break;
        case 'big': r.scale = (r.scale || 1) * 1.2; break;
        case 'code': case 'tt': case 'kbd': case 'samp': case 'pre': r.mono = true; break;
        default: break;
      }
      const fw = css['font-weight'];
      if (fw) {
        if (/^(bold|bolder|[6-9]00)$/.test(fw)) r.bold = true;
        else if (/^(normal|lighter|[1-4]00|500)$/.test(fw)) r.bold = false;
      }
      const fs = css['font-style'];
      if (fs) {
        if (/italic|oblique/.test(fs)) r.italic = true;
        else if (fs === 'normal') r.italic = false;
      }
      const deco = css['text-decoration'];
      if (deco) {
        if (/underline/.test(deco)) r.underline = true;
        if (/line-through/.test(deco)) r.strike = true;
        if (/^none/.test(deco)) {
          r.underline = false;
          r.strike = false;
        }
      }
      const va = css['vertical-align'];
      if (va) {
        if (/^(super|text-top)/.test(va)) r.vert = 'superscript';
        else if (/^(sub|text-bottom)/.test(va)) r.vert = 'subscript';
        else if (va === 'baseline') r.vert = null;
      }
      if (/small-caps/.test(css['font-variant'] || '')) r.smallCaps = true;
      const color = css.color ? parseColor(css.color) : null;
      if (color) r.color = color;
      if (css['font-size'] && !/^h[1-6]$/.test(tag)) {
        const f = sizeFactor(css['font-size']);
        if (f) r.scale = f.abs !== undefined ? f.abs : (r.scale || 1) * f.rel;
      }
      return r;
    };

    /* ---------- Content walker ---------- */

    const flush = (st) => {
      if (st.cur) {
        const xml = finishPara(st.cur);
        if (xml) st.out.push(xml);
        st.cur = null;
      }
    };

    const ensurePara = (st, blk) => {
      if (!st.cur) st.cur = newPara(blk);
      return st.cur;
    };

    const addText = (st, blk, rp, data) => {
      if (blk.pre) {
        const para = ensurePara(st, blk);
        const lines = data.replace(/\r/g, '').split('\n');
        lines.forEach((line, index) => {
          if (index > 0) {
            if (!(index === 1 && lines[0] === '' && !para.runs.some((r) => r.text !== undefined))) para.runs.push({ br: true });
          }
          line.split('\t').forEach((piece, k) => {
            if (k > 0) para.runs.push({ tab: true });
            if (piece) para.runs.push({ text: piece, rp });
          });
        });
        return;
      }
      let text = data.replace(/[ \t\r\n\f]+/g, ' ');
      if (!text) return;
      if (!st.cur && text.trim() === '') return;
      const para = ensurePara(st, blk);
      const last = para.runs.length ? para.runs[para.runs.length - 1] : null;
      const atStart = !para.runs.some((r) => r.text !== undefined || r.img || r.br || r.tab);
      const afterSpace = last && last.text !== undefined && /\s$/.test(last.text);
      if (text.startsWith(' ') && (atStart || afterSpace || (last && (last.br || last.tab)))) text = text.slice(1);
      if (!text) return;
      para.runs.push({ text, rp });
    };

    const resolveLink = (href, pagePath) => {
      const parts = splitHref(href, pagePath);
      if (!parts) return null;
      if (parts.external) {
        if (!/^(https?:|mailto:|tel:)/i.test(parts.external)) return null;
        if (!externalLinks.has(parts.external)) {
          const id = nextRel();
          relationships.push({ id, type: `${REL_BASE}/hyperlink`, target: parts.external, external: true });
          externalLinks.set(parts.external, id);
        }
        return { rid: externalLinks.get(parts.external), ext: true };
      }
      const key = internalKey(parts);
      return key ? { anchor: bookmarkName(key) } : null;
    };

    const imageExtent = (el, css, info, maxW) => {
      const maxWpx = maxW / EMU_PER_PX;
      const maxHpx = MAX_IMG_H / EMU_PER_PX;
      const spec = (name) => {
        const v = css[name] || (el.getAttribute(name) || '').toLowerCase();
        return v && v !== 'auto' ? parseLengthPx(v) : null;
      };
      const ws = spec('width');
      const hs = spec('height');
      let w = info.w;
      let h = info.h;
      const toPx = (s, base) => (s.pct !== undefined ? (s.pct / 100) * base : s.px);
      if (ws && hs) {
        w = toPx(ws, maxWpx);
        h = toPx(hs, info.h);
      } else if (ws) {
        w = toPx(ws, maxWpx);
        h = (w * info.h) / info.w;
      } else if (hs && hs.px) {
        h = hs.px;
        w = (h * info.w) / info.h;
      }
      const scale = Math.min(1, maxWpx / w, maxHpx / h);
      w *= scale;
      h *= scale;
      return { cx: Math.max(1, Math.round(w * EMU_PER_PX)), cy: Math.max(1, Math.round(h * EMU_PER_PX)) };
    };

    const addImage = (el, css, blk, rp, st) => {
      const src = imageSrcOf(el);
      if (!src) return;
      const key = imageKey(ctx.pagePath, src.trim());
      const info = imageCache.get(key);
      if (!info) return;
      const { cx, cy } = imageExtent(el, css, info, ctx.maxW);
      const relId = imageRelId(key, info);
      const para = ensurePara(st, blk);
      para.runs.push({ img: drawingXml(relId, cx, cy, el.getAttribute('alt') || ''), rp });
    };

    const walk = (parent, blk, rp, st) => {
      for (let node = parent.firstChild; node; node = node.nextSibling) {
        if (node.nodeType === 3) addText(st, blk, rp, node.data);
        else if (node.nodeType === 1) handleElement(node, blk, rp, st);
      }
    };

    const bookmarksFor = (el, tag) => {
      const id = el.getAttribute('id') || (tag === 'a' ? el.getAttribute('name') : '');
      if (!id) return [];
      const key = `${ctx.pagePath}#${id}`;
      return targets.has(key) ? [bookmarkName(key)] : [];
    };

    const handleElement = (el, blk, rp, st) => {
      const tag = el.localName.toLowerCase();
      if (SKIP_TAGS.has(tag)) return;
      const css = computeStyle(ctx.cssIndex, el, tag);
      if (css.display === 'none' || el.hasAttribute('hidden')) return;

      const isBlock = BLOCK_TAGS.has(tag);
      if (isBlock) flush(st);
      const bms = bookmarksFor(el, tag);
      if (bms.length) {
        if (!isBlock && st.cur) bms.forEach((name) => st.cur.runs.push({ bm: name }));
        else bms.forEach((name) => ctx.pendingBm.push(name));
      }

      switch (tag) {
        case 'br': {
          ensurePara(st, blk).runs.push({ br: true });
          return;
        }
        case 'img':
          addImage(el, css, blk, rp, st);
          return;
        case 'svg': {
          const image = Array.from(el.getElementsByTagName('*')).find((x) => x.localName === 'image');
          if (image) addImage(image, computeStyle(ctx.cssIndex, image, 'image'), blk, rp, st);
          return;
        }
        case 'hr': {
          const b = deriveBlk(el, tag, css, blk);
          b.hr = true;
          b.spBefore = 120;
          b.spAfter = 120;
          const p = newPara(b);
          st.out.push(paragraphXml(p, '').xml);
          return;
        }
        case 'table':
          st.out.push(tableXml(el, blk, rp));
          return;
        case 'ul':
        case 'ol':
          listXml(el, tag, css, blk, rp, st);
          return;
        case 'a': {
          const href = el.getAttribute('href');
          const rp2 = deriveRp(tag, css, rp, false);
          const link = href ? resolveLink(href, ctx.pagePath) : null;
          if (link) {
            rp2.link = link;
            if (link.ext) rp2.extLink = true;
          }
          walk(el, blk, rp2, st);
          return;
        }
        default:
          break;
      }

      if (!isBlock) {
        walk(el, blk, deriveRp(tag, css, rp, false), st);
        return;
      }

      const blk2 = deriveBlk(el, tag, css, blk);
      const rp2 = deriveRp(tag, css, rp, true);
      if (PARA_TAGS.has(tag)) st.cur = newPara(blk2);
      walk(el, blk2, rp2, st);
      flush(st);
    };

    const listXml = (el, tag, css, blk, rp, st) => {
      flush(st);
      const depth = (blk.listDepth ?? -1) + 1;
      const ilvl = Math.min(depth, 8);
      let numId = 1;
      if (tag === 'ol') {
        numId = nextNumId;
        nextNumId += 1;
        const start = parseInt(el.getAttribute('start') || '1', 10);
        orderedNums.push({ id: numId, ilvl, start: Number.isFinite(start) ? start : 1 });
      }
      const listBlk = deriveBlk(el, tag, css, blk);
      listBlk.listDepth = depth;
      listBlk.numRef = null;
      const listRp = deriveRp(tag, css, rp, true);

      for (let node = el.firstChild; node; node = node.nextSibling) {
        if (node.nodeType === 3) {
          addText(st, listBlk, listRp, node.data);
          continue;
        }
        if (node.nodeType !== 1) continue;
        if (node.localName.toLowerCase() !== 'li') {
          handleElement(node, listBlk, listRp, st);
          continue;
        }
        const liCss = computeStyle(ctx.cssIndex, node, 'li');
        if (liCss.display === 'none') continue;
        flush(st);
        const bms = bookmarksFor(node, 'li');
        bms.forEach((name) => ctx.pendingBm.push(name));
        const liBlk = deriveBlk(node, 'li', liCss, listBlk);
        liBlk.numRef = { numId, ilvl, used: false };
        walk(node, liBlk, deriveRp('li', liCss, listRp, true), st);
        flush(st);
      }
      flush(st);
    };

    const cellsOf = (tr) => Array.from(tr.children).filter((c) => /^(td|th)$/i.test(c.localName));

    const tableXml = (table, blk, rp) => {
      const rows = [];
      const headerFlags = [];
      let caption = null;
      Array.from(table.children).forEach((child) => {
        const name = child.localName.toLowerCase();
        if (name === 'caption') caption = child;
        else if (name === 'tr') {
          rows.push(child);
          headerFlags.push(false);
        } else if (name === 'thead' || name === 'tbody' || name === 'tfoot') {
          Array.from(child.children)
            .filter((tr) => tr.localName.toLowerCase() === 'tr')
            .forEach((tr) => {
              rows.push(tr);
              headerFlags.push(name === 'thead');
            });
        }
      });
      if (!rows.length) return '';

      const tableCss = computeStyle(ctx.cssIndex, table, 'table');
      const tableDirAttr = (table.getAttribute('dir') || tableCss.direction || '').toLowerCase();
      const tableDir = forcedDir || (tableDirAttr === 'rtl' || tableDirAttr === 'ltr' ? tableDirAttr : blk.dir || baseDir);

      // Grid with row spans and column spans
      const grid = [];
      const placed = [];
      let cols = 0;
      rows.forEach((tr, r) => {
        grid[r] = grid[r] || [];
        let c = 0;
        cellsOf(tr).forEach((cell) => {
          while (grid[r][c]) c += 1;
          const cs = clamp(parseInt(cell.getAttribute('colspan') || '1', 10) || 1, 1, 60);
          const rs = clamp(parseInt(cell.getAttribute('rowspan') || '1', 10) || 1, 1, rows.length - r);
          const info = { cell, r, c, cs, rs };
          placed.push(info);
          for (let dr = 0; dr < rs; dr += 1) {
            grid[r + dr] = grid[r + dr] || [];
            for (let dc = 0; dc < cs; dc += 1) {
              if (dr === 0 && dc === 0) grid[r][c] = info;
              else grid[r + dr][c + dc] = dc === 0 ? { vmerge: true, span: cs } : { covered: true };
            }
          }
          c += cs;
        });
        cols = Math.max(cols, c);
      });
      cols = Math.max(1, cols);
      const colW = Math.floor(CONTENT_TW / cols);

      const cellContent = (cell, isHeader) => {
        const css = computeStyle(ctx.cssIndex, cell, cell.localName.toLowerCase());
        const cellBlk = deriveBlk(cell, cell.localName.toLowerCase(), css, { ...blk, mL: 0, mR: 0, indent: 0, numRef: null, listDepth: undefined, level: 0, align: null });
        const savedMax = ctx.maxW;
        ctx.maxW = Math.max(300000, Math.floor(savedMax / cols));
        const cellSt = { out: [], cur: null };
        walk(cell, cellBlk, deriveRp(cell.localName.toLowerCase(), css, isHeader ? { ...rp, bold: true } : rp, true), cellSt);
        flush(cellSt);
        ctx.maxW = savedMax;
        if (!cellSt.out.length) return '<w:p/>';
        if (cellSt.out[cellSt.out.length - 1].startsWith('<w:tbl>')) cellSt.out.push('<w:p/>');
        return cellSt.out.join('');
      };

      let rowsXml = '';
      rows.forEach((tr, r) => {
        let cells = '';
        let c = 0;
        while (c < cols) {
          const entry = grid[r][c];
          if (entry && entry.cell && entry.r === r) {
            const isHeader = /^th$/i.test(entry.cell.localName);
            let tcPr = `<w:tcW w:w="${colW * entry.cs}" w:type="dxa"/>`;
            if (entry.cs > 1) tcPr += `<w:gridSpan w:val="${entry.cs}"/>`;
            if (entry.rs > 1) tcPr += '<w:vMerge w:val="restart"/>';
            cells += `<w:tc><w:tcPr>${tcPr}</w:tcPr>${cellContent(entry.cell, isHeader)}</w:tc>`;
            c += entry.cs;
          } else if (entry && entry.vmerge) {
            let tcPr = `<w:tcW w:w="${colW * entry.span}" w:type="dxa"/>`;
            if (entry.span > 1) tcPr += `<w:gridSpan w:val="${entry.span}"/>`;
            cells += `<w:tc><w:tcPr>${tcPr}<w:vMerge/></w:tcPr><w:p/></w:tc>`;
            c += entry.span;
          } else if (entry && entry.covered) {
            c += 1;
          } else {
            cells += `<w:tc><w:tcPr><w:tcW w:w="${colW}" w:type="dxa"/></w:tcPr><w:p/></w:tc>`;
            c += 1;
          }
        }
        const trPr = `<w:trPr><w:cantSplit/>${headerFlags[r] ? '<w:tblHeader/>' : ''}</w:trPr>`;
        rowsXml += `<w:tr>${trPr}${cells}</w:tr>`;
      });

      const border = (side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="999999"/>`;
      const tblPr =
        (tableDir === 'rtl' ? '<w:bidiVisual/>' : '') +
        `<w:tblW w:w="${colW * cols}" w:type="dxa"/><w:jc w:val="center"/>` +
        `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(border).join('')}</w:tblBorders>` +
        '<w:tblLayout w:type="fixed"/>' +
        '<w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:left w:w="100" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar>';
      const grids = Array.from({ length: cols }, () => `<w:gridCol w:w="${colW}"/>`).join('');

      let before = '';
      if (caption) {
        const capSt = { out: [], cur: null };
        const capBlk = deriveBlk(caption, 'p', computeStyle(ctx.cssIndex, caption, 'caption'), { ...blk, align: 'center', level: 0, numRef: null });
        capBlk.align = 'center';
        walk(caption, capBlk, rp, capSt);
        flush(capSt);
        before = capSt.out.join('');
      }
      let lead = '';
      if (ctx.breakNext) {
        lead = '<w:p><w:pPr><w:pageBreakBefore/><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr></w:p>';
        ctx.breakNext = false;
      }
      const tbl = `<w:tbl><w:tblPr>${tblPr}</w:tblPr><w:tblGrid>${grids}</w:tblGrid>${rowsXml}</w:tbl>`;
      // A table must be followed by a paragraph before the next table or the end of a cell/body.
      return `${lead}${before}${tbl}<w:p><w:pPr><w:spacing w:before="0" w:after="60"/></w:pPr></w:p>`;
    };

    /* ---------- Build the body ---------- */

    const baseBlk = {
      level: 0, align: null, dir: null, indent: 0, mL: 0, mR: 0, spBefore: null, spAfter: null,
      pb: false, pre: false, numRef: null, hr: false,
    };
    const baseRp = {};
    const bodyOut = [];
    const cssCache = new Map();
    const cssTextCache = new Map();
    const startsWithHeading = (body) => {
      const stack = [body];
      while (stack.length) {
        const node = stack.pop();
        if (node.nodeType === 3) {
          if (node.data.trim()) {
            for (let p = node.parentNode; p && p !== body; p = p.parentNode) {
              if (/^h[1-3]$/i.test(p.localName)) return true;
            }
            return false;
          }
          continue;
        }
        if (node.nodeType === 1 && /^h[1-3]$/i.test(node.localName) && (node.textContent || '').trim()) return true;
        if (node.nodeType === 1 && /^(img|image|svg|table)$/i.test(node.localName)) return false;
        for (let k = node.childNodes.length - 1; k >= 0; k -= 1) stack.push(node.childNodes[k]);
      }
      return false;
    };

    // Cover page
    if (coverInfo) {
      const fit = Math.min(CONTENT_EMU / (coverInfo.w * EMU_PER_PX), MAX_IMG_H / (coverInfo.h * EMU_PER_PX));
      const cx = Math.round(coverInfo.w * EMU_PER_PX * fit);
      const cy = Math.round(coverInfo.h * EMU_PER_PX * fit);
      const relId = imageRelId('__cover__', coverInfo);
      bodyOut.push(
        `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r>${drawingXml(relId, cx, cy, title)}</w:r></w:p>`
      );
      ctx.breakNext = true;
    }

    for (let i = 0; i < docs.length; i += 1) {
      const { path, doc, body } = docs[i];
      ctx.pagePath = path;

      // Style sheets of this file
      const sheetPaths = byTag(doc, 'link')
        .filter((l) => /stylesheet/i.test(l.getAttribute('rel') || '') && l.getAttribute('href'))
        .map((l) => joinPath(dirOf(path), l.getAttribute('href')));
      const inlineSheets = byTag(doc, 'style').map((s) => s.textContent || '');
      const cacheKey = `${sheetPaths.join('|')}||${inlineSheets.join('\n')}`;
      if (!cssCache.has(cacheKey)) {
        const rules = [];
        const orderRef = { n: 0 };
        for (const sheet of sheetPaths) {
          if (!cssTextCache.has(sheet)) {
            const entry = pkg.zip.file(sheet);
            cssTextCache.set(sheet, entry ? await entry.async('text') : '');
          }
          parseCss(cssTextCache.get(sheet), rules, orderRef);
        }
        inlineSheets.forEach((css) => parseCss(css, rules, orderRef));
        cssCache.set(cacheKey, buildCssIndex(rules));
      }
      ctx.cssIndex = cssCache.get(cacheKey);
      ctx.maxW = CONTENT_EMU;

      if (i > 0 && startsWithHeading(body)) ctx.breakNext = true;
      const pageKey = path;
      if (targets.has(pageKey)) ctx.pendingBm.push(bookmarkName(pageKey));

      const htmlEl = doc.documentElement;
      const htmlCss = computeStyle(ctx.cssIndex, htmlEl, 'html');
      const bodyCss = computeStyle(ctx.cssIndex, body, 'body');
      const blkHtml = deriveBlk(htmlEl, 'html', htmlCss, baseBlk);
      const blkBody = deriveBlk(body, 'body', bodyCss, blkHtml);
      const rpBody = deriveRp('body', bodyCss, deriveRp('html', htmlCss, baseRp, true), true);

      const st = { out: [], cur: null };
      walk(body, blkBody, rpBody, st);
      flush(st);
      bodyOut.push(st.out.join(''));
      report(25 + ((i + 1) / docs.length) * 55);
    }

    // Anchors that never found a paragraph are written as an empty one so internal links still work
    if (ctx.pendingBm.length) {
      bodyOut.push(`<w:p>${ctx.pendingBm.splice(0).map(bookmarkXml).join('')}</w:p>`);
    }

    /* ---------- Package ---------- */

    const langTag = wordLang(lang);
    const bidiTag = isRtlLang(lang) ? langTag : 'ar-SA';
    const latinTag = isRtlLang(lang) ? 'en-US' : langTag;

    const sectPr =
      `<w:sectPr><w:pgSz w:w="${PAGE_W}" w:h="${PAGE_H}"/>` +
      `<w:pgMar w:top="${MARGIN}" w:right="${MARGIN}" w:bottom="${MARGIN}" w:left="${MARGIN}" w:header="708" w:footer="708" w:gutter="0"/>` +
      `<w:cols w:space="708"/>${bookRtl ? '<w:bidi/>' : ''}</w:sectPr>`;

    const documentXml =
      XML_DECL +
      `<w:document xmlns:w="${NS_W}" xmlns:r="${NS_R}" xmlns:wp="${NS_WP}" xmlns:a="${NS_A}" xmlns:pic="${NS_PIC}">` +
      `<w:body>${bodyOut.join('')}${sectPr}</w:body></w:document>`;

    const zip = new JSZip();
    const put = (name, data) => zip.file(name, data, { createFolders: false });
    const hasFont = Boolean(embeddedFont);
    const contentTypes =
      XML_DECL +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Default Extension="png" ContentType="image/png"/><Default Extension="jpg" ContentType="image/jpeg"/><Default Extension="gif" ContentType="image/gif"/>' +
      '<Default Extension="odttf" ContentType="application/vnd.openxmlformats-officedocument.obfuscatedFont"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
      '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>' +
      '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>' +
      (hasFont ? '<Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>' : '') +
      '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
      '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
      '</Types>';
    put('[Content_Types].xml', contentTypes);

    put(
      '_rels/.rels',
      XML_DECL +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        `<Relationship Id="rId1" Type="${REL_BASE}/officeDocument" Target="word/document.xml"/>` +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
        `<Relationship Id="rId3" Type="${REL_BASE}/extended-properties" Target="docProps/app.xml"/>` +
        '</Relationships>'
    );

    const now = new Date().toISOString().replace(/\.\d{3}Z$/, 'Z');
    put(
      'docProps/core.xml',
      XML_DECL +
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
        'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
        'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
        `<dc:title>${esc(title)}</dc:title>` +
        (author ? `<dc:creator>${esc(author)}</dc:creator>` : '') +
        `<dc:language>${esc(lang)}</dc:language>` +
        `<dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified>` +
        '</cp:coreProperties>'
    );
    put(
      'docProps/app.xml',
      XML_DECL +
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Epub Editor</Application></Properties>'
    );

    put('word/document.xml', documentXml);
    put('word/styles.xml', stylesXml(fonts, latinTag, bidiTag));
    put('word/numbering.xml', numberingXml(orderedNums));
    put(
      'word/settings.xml',
      XML_DECL +
        `<w:settings xmlns:w="${NS_W}"><w:zoom w:percent="100"/>` +
        (hasFont ? '<w:embedTrueTypeFonts/>' : '') +
        '<w:defaultTabStop w:val="720"/><w:characterSpacingControl w:val="doNotCompress"/>' +
        '<w:compat><w:doNotExpandShiftReturn/><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>' +
        `<w:themeFontLang w:val="${latinTag}" w:bidi="${bidiTag}"/></w:settings>`
    );

    const docRels = [
      `<Relationship Id="rId1" Type="${REL_BASE}/styles" Target="styles.xml"/>`,
      `<Relationship Id="rId2" Type="${REL_BASE}/settings" Target="settings.xml"/>`,
      `<Relationship Id="rId3" Type="${REL_BASE}/numbering" Target="numbering.xml"/>`,
    ];
    if (hasFont) docRels.push(`<Relationship Id="rId4" Type="${REL_BASE}/fontTable" Target="fontTable.xml"/>`);
    relationships.forEach((rel) => {
      docRels.push(
        `<Relationship Id="${rel.id}" Type="${rel.type}" Target="${esc(rel.target)}"${rel.external ? ' TargetMode="External"' : ''}/>`
      );
    });
    put(
      'word/_rels/document.xml.rels',
      XML_DECL + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${docRels.join('')}</Relationships>`
    );

    media.forEach((m) => put(`word/media/${m.name}`, m.bytes));

    if (hasFont) {
      const guid = randomGuid();
      const keyText = `{${guid.slice(0, 8)}-${guid.slice(8, 12)}-${guid.slice(12, 16)}-${guid.slice(16, 20)}-${guid.slice(20)}}`;
      put('word/fonts/font1.odttf', obfuscateFont(embeddedFont.buffer, guid));
      const slot = embeddedFont.bold ? 'embedBold' : 'embedRegular';
      put(
        'word/fontTable.xml',
        XML_DECL +
          `<w:fonts xmlns:w="${NS_W}" xmlns:r="${NS_R}"><w:font w:name="${esc(embeddedFont.family)}">` +
          '<w:charset w:val="00"/><w:family w:val="auto"/><w:pitch w:val="variable"/>' +
          `<w:${slot} r:id="rId1" w:fontKey="${keyText}"/></w:font></w:fonts>`
      );
      put(
        'word/_rels/fontTable.xml.rels',
        XML_DECL +
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          `<Relationship Id="rId1" Type="${REL_BASE}/font" Target="fonts/font1.odttf"/></Relationships>`
      );
    }

    const blob = await zip.generateAsync(
      {
        type: 'blob',
        mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        compression: 'DEFLATE',
      },
      (m) => report(80 + m.percent * 0.2)
    );
    report(100);
    return { blob, info: { warnings, images: media.length, hasCover: Boolean(coverInfo), fontEmbedded: hasFont } };
  }

  return { convert };
})();
