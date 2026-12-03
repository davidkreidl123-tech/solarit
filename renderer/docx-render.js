// Solarit – stellt das Word-XML als bearbeitbares HTML dar.
// Jedes Textstück (<span class="t">) ist mit seinem <w:t> im XML verknüpft (Map unten),
// jeder Absatz (<div class="p">) mit seinem <w:p>. So können Änderungen exakt zurückgeschrieben werden.
import { W, R_NS, kids, kid, attr, isW } from './docx-model.js';

const twipPx = (t) => t / 15;            // 1 Twip = 1/20 pt, 1 pt = 4/3 px
const hpPx = (hp) => (hp / 2) * (4 / 3); // Halbpunkte -> px
const EMU_PX = 9525;

const HIGHLIGHT = {
  yellow: '#fff200', green: '#00ff00', cyan: '#00ffff', magenta: '#ff00ff', blue: '#0000ff', red: '#ff0000',
  darkBlue: '#000080', darkCyan: '#008080', darkGreen: '#008000', darkMagenta: '#800080', darkRed: '#800000',
  darkYellow: '#808000', darkGray: '#808080', lightGray: '#c0c0c0', black: '#000000', white: '#ffffff',
};
export const HIGHLIGHT_NAMES = HIGHLIGHT;

export class Renderer {
  constructor(model) {
    this.m = model;
    this.x2el = new WeakMap(); // XML-Knoten -> DOM
    this.el2x = new WeakMap(); // DOM -> XML-Knoten
    this.pItems = new WeakMap(); // Absatz-DOM -> [{x, el}] aller Inhaltselemente (für den Abgleich nach Eingaben)
    this.items = null;
  }
  track(x, el) { this.el2x.set(el, x); if (this.items) this.items.push({ x, el }); }

  /** Ganzes Dokument neu aufbauen */
  renderAll(host) {
    host.innerHTML = '';
    this.numCounters = new Map();
    this.footnote = 0;
    this.prevPStyle = null;
    this.renderBlocks(this.m.body, host);
    if (!host.querySelector('.p')) host.append(document.createElement('div'));
  }

  renderBlocks(container, host) {
    for (const c of kids(container)) {
      if (isW(c, 'p')) host.append(this.renderParagraph(c));
      else if (isW(c, 'tbl')) host.append(this.renderTable(c));
      else if (isW(c, 'sdt')) { const sc = kid(c, 'sdtContent'); if (sc) this.renderBlocks(sc, host); }
      else if (isW(c, 'customXml')) this.renderBlocks(c, host);
    }
  }

  // ---------------------------------------------------------- Absatz
  renderParagraph(p, keepLabel) {
    const m = this.m;
    const pp = m.pProps(p);
    const el = document.createElement('div');
    el.className = 'p';
    this.x2el.set(p, el);
    this.el2x.set(el, p);
    const st = el.style;

    // Nummerierung / Aufzählung
    let lvl = null;
    if (pp.numId && pp.numId !== '0') lvl = m.numLevel(pp.numId, pp.ilvl || 0);
    const ind = { left: pp.ind_left, right: pp.ind_right, first: pp.ind_first };
    if (lvl) {
      if (ind.left == null) ind.left = lvl.pPr.ind_left;
      if (ind.first == null) ind.first = lvl.pPr.ind_first;
    }
    // Abstände
    let before = pp.sp_before || 0;
    const after = pp.sp_after ?? 0;
    if (pp.contextual && this.prevPStyle === pp.pStyle) before = 0;
    this.prevPStyle = pp.pStyle;
    st.marginTop = `${twipPx(before)}px`;
    st.marginBottom = `${twipPx(after)}px`;
    if (pp.line) {
      if (!pp.lineRule || pp.lineRule === 'auto') st.lineHeight = String(+((pp.line / 240) * 1.17).toFixed(3));
      else st.lineHeight = `${twipPx(pp.line)}px`;
    }
    if (ind.left) st.paddingLeft = `${twipPx(ind.left)}px`;
    if (ind.right) st.paddingRight = `${twipPx(ind.right)}px`;
    if (ind.first) st.textIndent = `${twipPx(ind.first)}px`;
    st.textAlign = { center: 'center', right: 'right', end: 'right', both: 'justify', distribute: 'justify' }[pp.jc] || 'left';
    if (pp.shd) st.background = `#${pp.shd}`;
    if (pp.border?.includes('bottom')) st.borderBottom = '1px solid #9a7a55';
    if (pp.pageBreakBefore) el.classList.add('pb-before');
    const hl = m.headingLevel(p);
    if (hl) { el.dataset.h = hl; el.classList.add('heading'); }

    // Absatzmarke bestimmt Größe leerer Absätze
    const markProps = m.rProps({ children: [kid(kid(p, 'pPr'), 'rPr')].filter(Boolean) }, pp.pStyle);
    el.style.fontSize = `${hpPx(markProps.sz || 22)}px`;
    el.style.fontFamily = this.fontCss(markProps);

    if (lvl) {
      const label = document.createElement('span');
      label.className = 'num';
      label.contentEditable = 'false';
      label.textContent = keepLabel ?? this.numberLabel(pp.numId, pp.ilvl || 0, lvl);
      if (lvl.fmt === 'bullet') label.classList.add('bullet');
      Object.assign(label.style, this.runCss({ ...markProps, ...lvl.rPr }));
      el.append(label);
    }

    this.field = null;
    const outer = this.items;
    this.items = [];
    for (const c of kids(p)) if (!isW(c, 'pPr')) this.renderInline(c, el, pp);
    this.pItems.set(el, this.items);
    this.items = outer;
    if (!el.querySelector('.t, img, .tab, .lbr, .sym, .fld')) {
      const br = document.createElement('br');
      br.className = 'ph';
      el.append(br);
    }
    return el;
  }

  numberLabel(numId, ilvl, lvl) {
    const key = `${lvl.abs}`;
    let c = this.numCounters.get(key);
    if (!c) { c = []; this.numCounters.set(key, c); }
    c[ilvl] = (c[ilvl] ?? (lvl.start - 1)) + 1;
    c.length = ilvl + 1; // tiefere Ebenen zurücksetzen
    if (lvl.fmt === 'bullet') return bulletChar(lvl.text);
    if (lvl.fmt === 'none') return '';
    return lvl.text.replace(/%(\d)/g, (_, d) => {
      const L = +d - 1;
      const sub = this.m.numLevel(numId, L);
      return fmtNumber(c[L] ?? sub?.start ?? 1, L === ilvl ? lvl.fmt : sub?.fmt || 'decimal');
    }) + ' ';
  }

  renderInline(node, host, pp) {
    if (isW(node, 'r')) return this.renderRun(node, host, pp);
    if (isW(node, 'hyperlink')) {
      const a = document.createElement('span');
      a.className = 'link';
      const rel = this.m.rels.get(node.getAttributeNS(R_NS, 'id'));
      if (rel) a.dataset.href = rel.target;
      host.append(a);
      for (const c of kids(node)) this.renderInline(c, a, pp);
      return;
    }
    if (isW(node, 'del') || isW(node, 'moveFrom')) return; // gelöschter Text (Änderungsverfolgung)
    if (isW(node, 'sdt')) { const sc = kid(node, 'sdtContent'); if (sc) for (const c of kids(sc)) this.renderInline(c, host, pp); return; }
    if (['ins', 'moveTo', 'smartTag', 'customXml', 'fldSimple', 'dir', 'bdo'].includes(node.localName)) {
      for (const c of kids(node)) this.renderInline(c, host, pp);
    }
    // bookmarkStart/End, proofErr, commentRange… sind unsichtbar
  }

  renderRun(r, host, pp) {
    const props = this.m.rProps(r, pp.pStyle);
    if (props.vanish) return; // versteckter Text
    const css = this.runCss(props);
    const make = (tag, cls) => {
      const e = document.createElement(tag);
      e.className = cls;
      Object.assign(e.style, css);
      host.append(e);
      return e;
    };
    for (const c of kids(r)) {
      const name = c.localName;
      if (name === 'fldChar') {
        const t = attr(c, 'fldCharType');
        this.field = t === 'begin' ? 'instr' : t === 'separate' ? 'result' : null;
        continue;
      }
      if (this.field === 'instr') continue; // Feldcode nicht anzeigen
      if (name === 't') {
        const span = make('span', this.field === 'result' ? 'fld' : 't');
        span.textContent = c.textContent;
        if (this.field === 'result') span.contentEditable = 'false'; // Feldergebnis (z. B. Inhaltsverzeichnis) nicht zerschießen
        this.track(c, span);
        this.x2el.set(c, span);
      } else if (name === 'tab' || name === 'ptab') {
        const s = make('span', 'tab'); s.contentEditable = 'false'; s.textContent = ' ';
        this.track(c, s);
      } else if (name === 'br' || name === 'cr') {
        if (attr(c, 'type') === 'page') {
          const s = make('span', 'pbr'); s.contentEditable = 'false';
          this.track(c, s);
        } else {
          const b = document.createElement('br'); b.className = 'lbr'; host.append(b);
          this.track(c, b);
        }
      } else if (name === 'sym') {
        const s = make('span', 'sym'); s.contentEditable = 'false';
        const code = parseInt(attr(c, 'char') || '0', 16);
        s.textContent = symbolChar(code, attr(c, 'font'));
        this.track(c, s);
      } else if (name === 'noBreakHyphen') {
        const s = make('span', 'sym'); s.contentEditable = 'false'; s.textContent = '‑';
        this.track(c, s);
      } else if (name === 'drawing' || name === 'pict' || name === 'object') {
        this.renderImage(c, host);
      } else if (name === 'footnoteReference' || name === 'endnoteReference') {
        const s = make('sup', 'sym'); s.contentEditable = 'false'; s.textContent = String(++this.footnote);
        this.track(c, s);
      }
    }
  }

  renderImage(node, host) {
    const blip = node.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/main', 'blip')[0];
    const vimg = node.getElementsByTagNameNS('urn:schemas-microsoft-com:vml', 'imagedata')[0];
    const rId = blip?.getAttributeNS(R_NS, 'embed') || vimg?.getAttributeNS(R_NS, 'id');
    if (!rId) return;
    const img = document.createElement('img');
    img.className = 'img';
    img.contentEditable = 'false';
    img.draggable = false;
    const ext = node.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing', 'extent')[0];
    if (ext) {
      img.style.width = `${+ext.getAttribute('cx') / EMU_PX}px`;
      img.style.height = `${+ext.getAttribute('cy') / EMU_PX}px`;
    }
    if (node.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing', 'anchor')[0]) img.classList.add('floating');
    host.append(img);
    this.track(node, img);
    this.m.mediaUrl(rId).then((u) => { if (u) img.src = u; else img.classList.add('missing'); });
  }

  // ---------------------------------------------------------- Tabelle
  renderTable(tbl) {
    const t = document.createElement('table');
    t.className = 'tbl';
    t.contentEditable = 'true';
    this.x2el.set(tbl, t);
    this.el2x.set(tbl, t);
    const tblPr = kid(tbl, 'tblPr');
    const styleId = attr(kid(tblPr, 'tblStyle'), 'val');
    const sname = (this.m.styleById.get(styleId)?.name || styleId || '').toLowerCase();
    const borders = kid(tblPr, 'tblBorders');
    const hasBorders = (borders && kids(borders).some((b) => attr(b, 'val') && attr(b, 'val') !== 'none' && attr(b, 'val') !== 'nil'))
      || /grid|table grid|tabellenraster/.test(sname);
    if (hasBorders) t.classList.add('grid');
    const jc = attr(kid(tblPr, 'jc'), 'val');
    if (jc === 'center') t.style.margin = '0 auto';
    // vertikal verbundene Zellen: Zeilenzahl zählen
    const rows = kids(tbl, 'tr');
    const grid = rows.map((tr) => kids(tr, 'tc'));
    const colStart = (cells, i) => cells.slice(0, i).reduce((s, c) => s + (+attr(kid(kid(c, 'tcPr'), 'gridSpan'), 'val') || 1), 0);
    rows.forEach((tr, ri) => {
      const row = document.createElement('tr');
      grid[ri].forEach((tc, ci) => {
        const tcPr = kid(tc, 'tcPr');
        const vm = kid(tcPr, 'vMerge');
        if (vm && attr(vm, 'val') !== 'restart') return; // Fortsetzung einer verbundenen Zelle
        const td = document.createElement('td');
        const span = +attr(kid(tcPr, 'gridSpan'), 'val') || 1;
        if (span > 1) td.colSpan = span;
        if (vm) {
          const col = colStart(grid[ri], ci);
          let n = 1;
          for (let k = ri + 1; k < rows.length; k++) {
            const idx = grid[k].findIndex((_, j) => colStart(grid[k], j) === col);
            const next = grid[k][idx];
            const v = next && kid(kid(next, 'tcPr'), 'vMerge');
            if (v && attr(v, 'val') !== 'restart') n++; else break;
          }
          if (n > 1) td.rowSpan = n;
        }
        const w = kid(tcPr, 'tcW');
        if (w && attr(w, 'type') === 'dxa') td.style.width = `${twipPx(+attr(w, 'w'))}px`;
        const shd = kid(tcPr, 'shd');
        if (shd && attr(shd, 'fill') && attr(shd, 'fill') !== 'auto') td.style.background = `#${attr(shd, 'fill')}`;
        const va = attr(kid(tcPr, 'vAlign'), 'val');
        if (va) td.style.verticalAlign = va === 'center' ? 'middle' : va;
        this.prevPStyle = null;
        this.renderBlocks(tc, td);
        row.append(td);
      });
      t.append(row);
    });
    return t;
  }

  // ---------------------------------------------------------- CSS
  fontCss(props) {
    const theme = props.fontTheme ? (/major/i.test(props.fontTheme) ? this.m.theme.major : this.m.theme.minor) : null;
    const f = props.font || theme || this.m.theme.minor;
    return `"${f}", ${fallbackFor(f)}`;
  }

  runCss(p) {
    const css = {};
    if (p.b) css.fontWeight = '700';
    if (p.i) css.fontStyle = 'italic';
    const deco = [];
    if (p.u) deco.push('underline');
    if (p.strike || p.dstrike) deco.push('line-through');
    if (deco.length) css.textDecoration = deco.join(' ');
    if (p.sz) css.fontSize = `${hpPx(p.sz)}px`;
    if (p.color) css.color = `#${p.color}`;
    if (p.highlight && HIGHLIGHT[p.highlight]) css.backgroundColor = HIGHLIGHT[p.highlight];
    else if (p.shd) css.backgroundColor = `#${p.shd}`;
    if (p.vertAlign === 'superscript') { css.verticalAlign = 'super'; css.fontSize = `${hpPx((p.sz || 22) * 0.65)}px`; }
    if (p.vertAlign === 'subscript') { css.verticalAlign = 'sub'; css.fontSize = `${hpPx((p.sz || 22) * 0.65)}px`; }
    if (p.caps) css.textTransform = 'uppercase';
    if (p.smallCaps) css.fontVariant = 'small-caps';
    css.fontFamily = this.fontCss(p);
    return css;
  }
}

function fallbackFor(f) {
  if (/times|georgia|garamond|cambria|serif|book/i.test(f)) return '"Times New Roman", Georgia, serif';
  if (/courier|consol|mono/i.test(f)) return 'Consolas, "Courier New", monospace';
  return '"Segoe UI", Arial, sans-serif';
}

function fmtNumber(n, fmt) {
  switch (fmt) {
    case 'lowerLetter': return letters(n).toLowerCase();
    case 'upperLetter': return letters(n);
    case 'lowerRoman': return roman(n).toLowerCase();
    case 'upperRoman': return roman(n);
    case 'decimalZero': return String(n).padStart(2, '0');
    default: return String(n);
  }
}
function letters(n) { let s = ''; while (n > 0) { n--; s = String.fromCharCode(65 + (n % 26)) + s; n = Math.floor(n / 26); } return s; }
function roman(n) {
  const t = [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']];
  let s = '';
  for (const [v, r] of t) while (n >= v) { s += r; n -= v; }
  return s;
}
// Aufzählungszeichen aus Symbol/Wingdings auf normale Unicode-Zeichen abbilden
function bulletChar(text) {
  const c = (text || '•').codePointAt(0);
  const map = { 0xf0b7: '•', 0xf0a7: '▪', 0xf0d8: '➢', 0xf0fc: '✓', 0xf076: '❖', 0xf06f: '○', 0x6f: '○', 0xf0a8: '◆', 0xf0e0: '➔' };
  return (map[c] || (c >= 0xf000 ? '•' : text || '•')) + ' ';
}
function symbolChar(code, font) {
  if (/symbol|wingdings/i.test(font || '') && code >= 0xf000) return bulletChar(String.fromCodePoint(code)).trim();
  return String.fromCodePoint(code >= 0xf000 ? code - 0xf000 : code);
}
