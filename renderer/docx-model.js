// Solarit – Word-Dokumentmodell (.docx = ZIP mit WordprocessingML)
// Wir arbeiten direkt auf dem XML von word/document.xml. Alles, was wir nicht anfassen
// (Kopf-/Fußzeilen, Kommentare, Felder, Makros …), bleibt unverändert in der Datei.
export const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const XML_NS = 'http://www.w3.org/XML/1998/namespace';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';

// Reihenfolge der Kindelemente laut Spezifikation – Word meldet sonst „unlesbarer Inhalt“
const RPR_ORDER = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow',
  'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern', 'position', 'sz',
  'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout',
  'specVanish', 'oMath', 'rPrChange'];
const PPR_ORDER = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr',
  'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap', 'overflowPunct',
  'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd', 'snapToGrid', 'spacing', 'ind',
  'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection', 'textAlignment', 'textboxTightWrap',
  'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange'];

// ------------------------------------------------------------ XML-Helfer
export const kids = (el, name) => (el ? [...el.children].filter((c) => c.namespaceURI === W && (!name || c.localName === name)) : []);
export const kid = (el, name) => kids(el, name)[0] || null;
export const attr = (el, name) => (el ? el.getAttributeNS(W, name) ?? el.getAttribute(`w:${name}`) : null);
export const isW = (el, name) => el && el.nodeType === 1 && el.namespaceURI === W && el.localName === name;

export function wEl(doc, name, attrs = {}) {
  const e = doc.createElementNS(W, `w:${name}`);
  for (const [k, v] of Object.entries(attrs)) e.setAttributeNS(W, `w:${k}`, String(v));
  return e;
}

/** Kindelement in Spezifikations-Reihenfolge einfügen/ersetzen. */
export function setOrdered(parent, el, order) {
  const name = el.localName;
  const old = kid(parent, name);
  if (old) { parent.replaceChild(el, old); return el; }
  const idx = order.indexOf(name);
  const after = kids(parent).find((c) => { const i = order.indexOf(c.localName); return i > idx || i === -1; });
  parent.insertBefore(el, after || null);
  return el;
}

export function ensureRPr(run) {
  let rPr = kid(run, 'rPr');
  if (!rPr) { rPr = wEl(run.ownerDocument, 'rPr'); run.insertBefore(rPr, run.firstChild); }
  return rPr;
}
export function ensurePPr(p) {
  let pPr = kid(p, 'pPr');
  if (!pPr) { pPr = wEl(p.ownerDocument, 'pPr'); p.insertBefore(pPr, p.firstChild); }
  return pPr;
}
export function setTextNode(t, text) {
  t.textContent = text;
  if (/^\s|\s$|\s\s/.test(text)) t.setAttributeNS(XML_NS, 'xml:space', 'preserve');
}

// ------------------------------------------------------------ Eigenschaften lesen
const onOff = (el) => { if (!el) return undefined; const v = attr(el, 'val'); return !(v === '0' || v === 'false' || v === 'off'); };

/** Zeicheneigenschaften (nur die gesetzten) */
export function readRPr(rPr) {
  const r = {};
  if (!rPr) return r;
  for (const k of ['b', 'i', 'strike', 'dstrike', 'caps', 'smallCaps', 'vanish']) { const v = onOff(kid(rPr, k)); if (v !== undefined) r[k] = v; }
  const u = kid(rPr, 'u'); if (u) r.u = attr(u, 'val') !== 'none';
  const sz = kid(rPr, 'sz'); if (sz) r.sz = +attr(sz, 'val');
  const c = kid(rPr, 'color'); if (c && attr(c, 'val') && attr(c, 'val') !== 'auto') r.color = attr(c, 'val');
  const h = kid(rPr, 'highlight'); if (h) r.highlight = attr(h, 'val');
  const shd = kid(rPr, 'shd'); if (shd && attr(shd, 'fill') && attr(shd, 'fill') !== 'auto') r.shd = attr(shd, 'fill');
  const va = kid(rPr, 'vertAlign'); if (va) r.vertAlign = attr(va, 'val');
  const f = kid(rPr, 'rFonts');
  if (f) {
    const font = attr(f, 'ascii') || attr(f, 'hAnsi');
    const theme = attr(f, 'asciiTheme') || attr(f, 'hAnsiTheme');
    if (font) r.font = font; else if (theme) r.fontTheme = theme;
  }
  const rs = kid(rPr, 'rStyle'); if (rs) r.rStyle = attr(rs, 'val');
  return r;
}

/** Absatzeigenschaften (nur die gesetzten) */
export function readPPr(pPr) {
  const p = {};
  if (!pPr) return p;
  const st = kid(pPr, 'pStyle'); if (st) p.pStyle = attr(st, 'val');
  const jc = kid(pPr, 'jc'); if (jc) p.jc = attr(jc, 'val');
  const sp = kid(pPr, 'spacing');
  if (sp) {
    for (const k of ['before', 'after', 'line']) if (attr(sp, k)) p[`sp_${k}`] = +attr(sp, k);
    if (attr(sp, 'lineRule')) p.lineRule = attr(sp, 'lineRule');
    if (attr(sp, 'beforeAutospacing') === '1') p.sp_before = 280;
    if (attr(sp, 'afterAutospacing') === '1') p.sp_after = 280;
  }
  const ind = kid(pPr, 'ind');
  if (ind) {
    const L = attr(ind, 'left') ?? attr(ind, 'start'); if (L) p.ind_left = +L;
    const R = attr(ind, 'right') ?? attr(ind, 'end'); if (R) p.ind_right = +R;
    if (attr(ind, 'firstLine')) p.ind_first = +attr(ind, 'firstLine');
    if (attr(ind, 'hanging')) p.ind_first = -attr(ind, 'hanging');
  }
  const np = kid(pPr, 'numPr');
  if (np) {
    const id = kid(np, 'numId'); const lvl = kid(np, 'ilvl');
    if (id) p.numId = attr(id, 'val');
    if (lvl) p.ilvl = +attr(lvl, 'val');
  }
  const ol = kid(pPr, 'outlineLvl'); if (ol) p.outlineLvl = +attr(ol, 'val');
  if (onOff(kid(pPr, 'pageBreakBefore'))) p.pageBreakBefore = true;
  if (onOff(kid(pPr, 'contextualSpacing'))) p.contextual = true;
  const shd = kid(pPr, 'shd'); if (shd && attr(shd, 'fill') && attr(shd, 'fill') !== 'auto') p.shd = attr(shd, 'fill');
  const bdr = kid(pPr, 'pBdr'); if (bdr) p.border = kids(bdr).map((b) => b.localName);
  return p;
}

// ------------------------------------------------------------ Dokument
export class DocxModel {
  static async load(bytes) {
    const zip = await window.JSZip.loadAsync(bytes);
    const m = new DocxModel();
    m.zip = zip;
    // Hauptdokument über die Paket-Beziehungen finden (meist word/document.xml)
    m.mainPath = 'word/document.xml';
    try {
      const rels = parseXml(await zip.file('_rels/.rels').async('string'));
      for (const r of rels.getElementsByTagNameNS(PKG_REL, 'Relationship')) {
        if (/\/officeDocument$/.test(r.getAttribute('Type'))) m.mainPath = r.getAttribute('Target').replace(/^\//, '');
      }
    } catch { /* Standardpfad */ }
    const main = zip.file(m.mainPath);
    if (!main) throw new Error('Keine Word-Datei (word/document.xml fehlt)');
    m.dir = m.mainPath.replace(/[^/]+$/, '');
    m.doc = parseXml(await main.async('string'));
    m.body = m.doc.getElementsByTagNameNS(W, 'body')[0];
    m.rels = await m.readRels(m.mainPath);
    m.styles = await m.readPart(`${m.dir}styles.xml`);
    m.numbering = await m.readPart(`${m.dir}numbering.xml`);
    m.theme = await m.readThemeFonts();
    m.indexStyles();
    m.indexNumbering();
    m.media = new Map();
    m.dirtyParts = new Set();
    return m;
  }

  async readPart(path) {
    const f = this.zip.file(path);
    return f ? parseXml(await f.async('string')) : null;
  }

  async readRels(partPath) {
    const relPath = partPath.replace(/([^/]+)$/, '_rels/$1.rels');
    const map = new Map();
    const f = this.zip.file(relPath);
    if (!f) return map;
    const x = parseXml(await f.async('string'));
    for (const r of x.getElementsByTagNameNS(PKG_REL, 'Relationship')) {
      map.set(r.getAttribute('Id'), { type: r.getAttribute('Type'), target: r.getAttribute('Target'), mode: r.getAttribute('TargetMode') });
    }
    return map;
  }

  async readThemeFonts() {
    const t = { major: 'Calibri Light', minor: 'Calibri' };
    const themeRel = [...this.rels.values()].find((r) => /\/theme$/.test(r.type));
    if (!themeRel) return t;
    const x = await this.readPart(this.dir + themeRel.target);
    if (!x) return t;
    const latin = (tag) => x.getElementsByTagNameNS(A_NS, tag)[0]?.getElementsByTagNameNS(A_NS, 'latin')[0]?.getAttribute('typeface');
    t.major = latin('majorFont') || t.major;
    t.minor = latin('minorFont') || t.minor;
    return t;
  }

  /** Bild/Medium als Blob-URL (zwischengespeichert) */
  async mediaUrl(rId, rels = this.rels, base = this.dir) {
    const rel = rels.get(rId);
    if (!rel || rel.mode === 'External') return null;
    const path = normalizePath(base + rel.target);
    if (this.media.has(path)) return this.media.get(path);
    const f = this.zip.file(path);
    if (!f) return null;
    const ext = path.split('.').pop().toLowerCase();
    const type = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp' }[ext];
    if (!type) return null; // EMF/WMF kann der Browser nicht anzeigen
    const url = URL.createObjectURL(new Blob([await f.async('uint8array')], { type }));
    this.media.set(path, url);
    return url;
  }

  // -------------------------------------------------------- Formatvorlagen
  indexStyles() {
    this.styleById = new Map();
    this.defaultPStyle = null;
    this.docDefaults = { rPr: {}, pPr: {} };
    if (!this.styles) return;
    const dd = this.styles.getElementsByTagNameNS(W, 'docDefaults')[0];
    if (dd) {
      this.docDefaults.rPr = readRPr(dd.getElementsByTagNameNS(W, 'rPr')[0]);
      this.docDefaults.pPr = readPPr(dd.getElementsByTagNameNS(W, 'pPr')[0]);
    }
    for (const s of this.styles.getElementsByTagNameNS(W, 'style')) {
      const id = attr(s, 'styleId');
      const info = {
        id, el: s, type: attr(s, 'type'),
        name: attr(kid(s, 'name'), 'val') || id,
        basedOn: attr(kid(s, 'basedOn'), 'val'),
        next: attr(kid(s, 'next'), 'val'),
        rPr: readRPr(kid(s, 'rPr')),
        pPr: readPPr(kid(s, 'pPr')),
        linkedChar: attr(kid(s, 'link'), 'val'),
      };
      this.styleById.set(id, info);
      if (info.type === 'paragraph' && attr(s, 'default') === '1') this.defaultPStyle = id;
    }
  }

  /** Eigenschaften einer Formatvorlage inkl. Vererbung (basedOn) */
  styleProps(id, kind) {
    const chain = [];
    const seen = new Set();
    let s = this.styleById.get(id);
    while (s && !seen.has(s.id)) { chain.unshift(s); seen.add(s.id); s = this.styleById.get(s.basedOn); }
    return Object.assign({}, ...chain.map((x) => x[kind]));
  }

  /** Effektive Absatzeigenschaften */
  pProps(p) {
    const direct = readPPr(kid(p, 'pPr'));
    const sid = direct.pStyle || this.defaultPStyle;
    return { ...this.docDefaults.pPr, ...this.styleProps(sid, 'pPr'), ...direct, pStyle: sid };
  }

  /** Effektive Zeicheneigenschaften eines Laufs */
  rProps(run, pStyleId) {
    const direct = readRPr(kid(run, 'rPr'));
    const fromChar = direct.rStyle ? this.styleProps(direct.rStyle, 'rPr') : {};
    return { ...this.docDefaults.rPr, ...this.styleProps(pStyleId, 'rPr'), ...fromChar, ...direct };
  }

  /** Absatzformatvorlage nach englischem Namen ("heading 1", "Title"…) finden */
  findStyleByName(name) {
    const n = name.toLowerCase();
    for (const s of this.styleById.values()) if (s.type === 'paragraph' && s.name.toLowerCase() === n) return s.id;
    return null;
  }

  /** Überschrift-Ebene eines Absatzes (1..9) oder 0 */
  headingLevel(p) {
    const pp = this.pProps(p);
    if (pp.outlineLvl != null && pp.outlineLvl < 9) return pp.outlineLvl + 1;
    const s = this.styleById.get(pp.pStyle);
    const m = s && /^heading (\d)$/i.exec(s.name);
    if (m) return +m[1];
    if (s && /^title$/i.test(s.name)) return 1;
    return 0;
  }

  /** Fehlende Standard-Formatvorlage (Überschriften, Titel) anlegen */
  ensureParagraphStyle(name) {
    let id = this.findStyleByName(name);
    if (id) return id;
    if (!this.styles) return null;
    const lvl = /heading (\d)/i.exec(name)?.[1];
    id = lvl ? `Heading${lvl}` : name.replace(/\s+/g, '');
    const doc = this.styles;
    const s = wEl(doc, 'style', { type: 'paragraph', styleId: id });
    s.append(wEl(doc, 'name', { val: name }));
    s.append(wEl(doc, 'basedOn', { val: this.defaultPStyle || 'Normal' }));
    s.append(wEl(doc, 'next', { val: this.defaultPStyle || 'Normal' }));
    s.append(wEl(doc, 'uiPriority', { val: lvl ? 9 : 10 }));
    s.append(wEl(doc, 'qFormat'));
    const pPr = wEl(doc, 'pPr');
    pPr.append(wEl(doc, 'keepNext'));
    pPr.append(wEl(doc, 'spacing', { before: lvl ? 360 - lvl * 40 : 0, after: lvl ? 80 : 120 }));
    if (lvl) pPr.append(wEl(doc, 'outlineLvl', { val: lvl - 1 }));
    s.append(pPr);
    const rPr = wEl(doc, 'rPr');
    rPr.append(wEl(doc, 'rFonts', { asciiTheme: 'majorHAnsi', hAnsiTheme: 'majorHAnsi' }));
    if (lvl && lvl <= 2) rPr.append(wEl(doc, 'b'));
    rPr.append(wEl(doc, 'color', { val: lvl ? '2F5496' : '1F2933' }));
    const size = { 1: 32, 2: 26, 3: 24 }[lvl] || (lvl ? 22 : 56);
    rPr.append(wEl(doc, 'sz', { val: size }));
    rPr.append(wEl(doc, 'szCs', { val: size }));
    s.append(rPr);
    doc.documentElement.append(s);
    this.dirtyParts.add('styles');
    this.indexStyles();
    return id;
  }

  // -------------------------------------------------------- Nummerierung
  indexNumbering() {
    this.abstract = new Map();
    this.nums = new Map();
    if (!this.numbering) return;
    for (const a of this.numbering.getElementsByTagNameNS(W, 'abstractNum')) {
      const levels = {};
      for (const l of kids(a, 'lvl')) {
        levels[+attr(l, 'ilvl')] = {
          fmt: attr(kid(l, 'numFmt'), 'val') || 'decimal',
          text: attr(kid(l, 'lvlText'), 'val') ?? '%1.',
          start: +(attr(kid(l, 'start'), 'val') || 1),
          pPr: readPPr(kid(l, 'pPr')),
          rPr: readRPr(kid(l, 'rPr')),
        };
      }
      this.abstract.set(attr(a, 'abstractNumId'), levels);
    }
    for (const n of this.numbering.getElementsByTagNameNS(W, 'num')) {
      const overrides = {};
      for (const o of kids(n, 'lvlOverride')) {
        const so = kid(o, 'startOverride');
        if (so) overrides[+attr(o, 'ilvl')] = +attr(so, 'val');
      }
      this.nums.set(attr(n, 'numId'), { abs: attr(kid(n, 'abstractNumId'), 'val'), overrides });
    }
  }

  numLevel(numId, ilvl) {
    const n = this.nums.get(String(numId));
    if (!n) return null;
    const lv = this.abstract.get(n.abs)?.[ilvl];
    return lv ? { ...lv, start: n.overrides[ilvl] ?? lv.start, abs: n.abs } : null;
  }

  // -------------------------------------------------------- Abschnitt / Seite
  pageSetup() {
    const sect = [...this.body.children].reverse().find((c) => isW(c, 'sectPr')) || this.body.getElementsByTagNameNS(W, 'sectPr')[0];
    const pg = kid(sect, 'pgSz');
    const mar = kid(sect, 'pgMar');
    const num = (el, k, d) => (el && attr(el, k) ? +attr(el, k) : d);
    return {
      w: num(pg, 'w', 11906), h: num(pg, 'h', 16838), // A4 in Twips
      top: num(mar, 'top', 1417), bottom: num(mar, 'bottom', 1134),
      left: num(mar, 'left', 1417), right: num(mar, 'right', 1417),
      header: num(mar, 'header', 708), footer: num(mar, 'footer', 708),
      sect,
    };
  }

  // -------------------------------------------------------- Speichern
  serializeMain() { return serialize(this.doc); }

  async save() {
    this.zip.file(this.mainPath, this.serializeMain());
    if (this.dirtyParts.has('styles') && this.styles) this.zip.file(`${this.dir}styles.xml`, serialize(this.styles));
    return this.zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 }, mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
  }

  /** Hauptdokument aus einem gespeicherten Stand wiederherstellen (Rückgängig) */
  restoreMain(xmlString) {
    this.doc = parseXml(xmlString.replace(/^<\?xml[^>]*\?>\s*/, ''));
    this.body = this.doc.getElementsByTagNameNS(W, 'body')[0];
  }

  // -------------------------------------------------------- Neues Dokument
  static async blank() {
    const zip = new window.JSZip();
    zip.file('[Content_Types].xml', `${XML_DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>`);
    zip.file('_rels/.rels', `${XML_DECL}<Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>`);
    zip.file('word/_rels/document.xml.rels', `${XML_DECL}<Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`);
    const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
    zip.file('docProps/core.xml', `${XML_DECL}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:creator>Solarit</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`);
    zip.file('docProps/app.xml', `${XML_DECL}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Solarit</Application></Properties>`);
    zip.file('word/styles.xml', `${XML_DECL}<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="de-DE"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>`
      + `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>`
      + [1, 2, 3].map((l) => `<w:style w:type="paragraph" w:styleId="Heading${l}"><w:name w:val="heading ${l}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="${[0, 360, 160, 160][l]}" w:after="80"/><w:outlineLvl w:val="${l - 1}"/></w:pPr><w:rPr><w:rFonts w:ascii="Calibri Light" w:hAnsi="Calibri Light"/>${l < 3 ? '<w:b/>' : ''}<w:color w:val="${['', 'C2410C', 'B45309', '92400E'][l]}"/><w:sz w:val="${['', 36, 30, 26][l]}"/><w:szCs w:val="${['', 36, 30, 26][l]}"/></w:rPr></w:style>`).join('')
      + `<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="10"/><w:qFormat/><w:pPr><w:spacing w:after="160"/><w:contextualSpacing/></w:pPr><w:rPr><w:rFonts w:ascii="Calibri Light" w:hAnsi="Calibri Light"/><w:color w:val="9A3412"/><w:kern w:val="28"/><w:sz w:val="56"/><w:szCs w:val="56"/></w:rPr></w:style></w:styles>`);
    zip.file('word/document.xml', `${XML_DECL}<w:document xmlns:w="${W}" xmlns:r="${R_NS}"><w:body><w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1134" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`);
    return DocxModel.load(await zip.generateAsync({ type: 'uint8array' }));
  }
}

/** XML-Teil als Text – mit genau EINER Kopfzeile (der Browser schreibt sie teils selbst mit) und Selbstprüfung */
function serialize(doc) {
  const body = new XMLSerializer().serializeToString(doc).replace(/^\s*<\?xml[^>]*\?>\s*/, '');
  const out = XML_DECL + body;
  // nie eine kaputte Datei schreiben: lieber Speichern abbrechen (Autosave meldet dann einen Fehler)
  const check = new DOMParser().parseFromString(out, 'application/xml');
  if (check.getElementsByTagName('parsererror')[0]) throw new Error('Interner Fehler: ungültiges XML – Speichern abgebrochen, Original bleibt unverändert');
  return out;
}

export function parseXml(s) {
  const d = new DOMParser().parseFromString(s, 'application/xml');
  const err = d.getElementsByTagName('parsererror')[0];
  if (err) throw new Error('Beschädigte Word-Datei (XML ungültig)');
  return d;
}

function normalizePath(p) {
  const out = [];
  for (const part of p.split('/')) { if (part === '..') out.pop(); else if (part && part !== '.') out.push(part); }
  return out.join('/');
}

export { RPR_ORDER, PPR_ORDER };
