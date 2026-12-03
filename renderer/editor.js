// Solarit – Editor: übersetzt Eingaben im HTML zurück in Word-XML.
//  • Normales Tippen/Löschen innerhalb eines Absatzes macht der Browser; danach gleicht reconcile() das XML ab.
//  • Alles Strukturelle (Enter, Löschen über Absatzgrenzen, Einfügen, Formatieren) läuft direkt auf dem XML,
//    danach wird neu dargestellt und der Cursor wiederhergestellt.
import { W, kids, kid, attr, isW, wEl, setOrdered, ensureRPr, ensurePPr, setTextNode, RPR_ORDER, PPR_ORDER } from './docx-model.js';
import { Renderer } from './docx-render.js';

const ITEM_SEL = '.t, .tab, .lbr, .pbr, .sym, .fld, img.img';
const ATOM = (el) => !el.classList.contains('t');
const PROPS_OF_RUN = new Set(['rPr']);

export class Editor {
  constructor(model, host, { onChange, onSelection }) {
    this.m = model;
    this.host = host;
    this.onChange = onChange || (() => {});
    this.onSelection = onSelection || (() => {});
    this.undoStack = [];
    this.redoStack = [];
    this.group = false;
    this.groupTimer = 0;
    this.pending = null; // Format für den nächsten getippten Text (z. B. Strg+B ohne Auswahl)
    this.readOnly = false;
    this.render();
    this.bind();
  }

  render() {
    this.r = new Renderer(this.m);
    this.r.renderAll(this.host);
  }

  setReadOnly(ro) {
    this.readOnly = ro;
    this.host.contentEditable = ro ? 'false' : 'true';
    this.host.querySelectorAll('table.tbl').forEach((t) => { t.contentEditable = ro ? 'false' : 'true'; });
  }

  // ======================================================== Hilfen: DOM <-> Modell
  paraEl(node) {
    const el = node?.nodeType === 1 ? node : node?.parentElement;
    const p = el?.closest('.p');
    return p && this.host.contains(p) ? p : null;
  }
  xmlP(pEl) { return this.r.el2x.get(pEl); }
  items(pEl) {
    return [...pEl.querySelectorAll(ITEM_SEL)].filter((e) => e.closest('.p') === pEl)
      .map((el) => ({ el, len: ATOM(el) ? 1 : el.textContent.length }));
  }
  paraLen(pEl) { return this.items(pEl).reduce((s, i) => s + i.len, 0); }

  /** Linearer Zeichen-Offset eines DOM-Punkts innerhalb seines Absatzes */
  linearOf(pEl, node, offset) {
    const probe = document.createRange();
    probe.setStart(node, offset);
    let L = 0;
    for (const it of this.items(pEl)) {
      if (it.el === node || it.el.contains(node)) {
        if (!ATOM(it.el)) {
          if (node.nodeType === 3) {
            // Offset im Textknoten + Länge vorheriger Textknoten im selben Span
            let pre = 0;
            for (const tn of textNodes(it.el)) { if (tn === node) break; pre += tn.length; }
            return L + pre + offset;
          }
          return L + (offset > 0 ? it.len : 0);
        }
        return L + (offset > 0 ? 1 : 0);
      }
      if (probe.comparePoint(it.el, 0) > 0) break; // Element liegt hinter dem Punkt
      L += it.len;
    }
    return L;
  }

  /** DOM-Punkt zu linearem Offset */
  domAt(pEl, L) {
    const items = this.items(pEl);
    let acc = 0;
    for (let i = 0; i < items.length; i++) {
      const it = items[i];
      if (!ATOM(it.el) && L <= acc + it.len) {
        const off = L - acc;
        for (const tn of textNodes(it.el)) { if (off <= tn.length) return [tn, off]; }
        return [it.el, it.el.childNodes.length];
      }
      if (ATOM(it.el) && L === acc) {
        // vor einem Atom: ans Ende des vorherigen Texts oder vor das Atom
        const prev = items[i - 1];
        if (prev && !ATOM(prev.el)) { const tns = textNodes(prev.el); const last = tns[tns.length - 1]; if (last) return [last, last.length]; }
        return [it.el.parentNode, [...it.el.parentNode.childNodes].indexOf(it.el)];
      }
      acc += it.len;
    }
    const last = items[items.length - 1];
    if (last && !ATOM(last.el)) { const tns = textNodes(last.el); const t = tns[tns.length - 1]; if (t) return [t, t.length]; }
    if (last) return [last.el.parentNode, [...last.el.parentNode.childNodes].indexOf(last.el) + 1];
    const ph = pEl.querySelector('br.ph');
    return ph ? [pEl, [...pEl.childNodes].indexOf(ph)] : [pEl, pEl.childNodes.length];
  }

  /** Aktuelle Auswahl als {a:{pEl,L}, b:{pEl,L}, collapsed} in Dokumentreihenfolge */
  selection() {
    const s = window.getSelection();
    if (!s.rangeCount) return null;
    const r = s.getRangeAt(0);
    const pa = this.paraEl(r.startContainer), pb = this.paraEl(r.endContainer);
    if (!pa || !pb || !this.r.el2x.get(pa) || !this.r.el2x.get(pb)) return null;
    return {
      a: { pEl: pa, L: this.linearOf(pa, r.startContainer, r.startOffset) },
      b: { pEl: pb, L: this.linearOf(pb, r.endContainer, r.endOffset) },
      collapsed: r.collapsed,
    };
  }

  setCaret(pEl, L) { this.setSel(pEl, L, pEl, L); }
  setSel(pa, La, pb, Lb) {
    const [an, ao] = this.domAt(pa, La);
    const [bn, bo] = this.domAt(pb, Lb);
    const s = window.getSelection();
    const r = document.createRange();
    try { r.setStart(an, ao); r.setEnd(bn, bo); } catch { return; }
    s.removeAllRanges();
    s.addRange(r);
  }

  // ======================================================== XML-Operationen
  /** Modell-Position für linearen Offset L im Absatz */
  pointAt(pEl, L) {
    let acc = 0;
    for (const it of this.items(pEl)) {
      const x = this.r.el2x.get(it.el);
      if (!ATOM(it.el) && L < acc + it.len) return { t: x, off: L - acc };
      if (L <= acc) return { before: x };
      if (!ATOM(it.el) && L === acc + it.len) return { t: x, off: it.len };
      acc += it.len;
    }
    return { end: true };
  }

  /** Schneidet den Absatz an einer Position; liefert den ersten Knoten (direktes Kind von p) dahinter oder null. */
  cutAt(p, pos) {
    if (pos.end) return null;
    if (pos.start) return kids(p).find((c) => !isW(c, 'pPr')) || null;
    if (pos.before) return this.cutBefore(p, ownChild(pos.before));
    const t = pos.t;
    const text = t.textContent;
    if (pos.off <= 0) return this.cutBefore(p, t);
    if (pos.off >= text.length) {
      const next = nextEl(t);
      return next ? this.cutBefore(p, next) : this.cutAfter(p, t.parentNode);
    }
    const t2 = t.cloneNode(false);
    setTextNode(t2, text.slice(pos.off));
    setTextNode(t, text.slice(0, pos.off));
    t.after(t2);
    return this.cutBefore(p, t2);
  }

  cutBefore(p, node) {
    let cur = node;
    while (cur.parentNode !== p) {
      const parent = cur.parentNode;
      const first = kids(parent).find((c) => !PROPS_OF_RUN.has(c.localName) && !isW(c, 'hyperlinkPr'));
      if (first === cur) { cur = parent; continue; } // nichts davor -> ohne Teilen hochsteigen
      const clone = parent.cloneNode(false);
      if (isW(parent, 'r')) { const rPr = kid(parent, 'rPr'); if (rPr) clone.append(rPr.cloneNode(true)); }
      let n = cur;
      while (n) { const nx = n.nextSibling; clone.append(n); n = nx; }
      parent.after(clone);
      cur = clone;
    }
    return cur;
  }

  cutAfter(p, node) {
    let n = node;
    while (n.parentNode !== p && !nextEl(n)) n = n.parentNode;
    if (n.parentNode === p) return nextEl(n);
    return this.cutBefore(p, nextEl(n));
  }

  /** Absatz teilen: alles ab tailStart in einen neuen Absatz dahinter */
  splitParagraph(p, tailStart) {
    const np = p.cloneNode(false);
    const pPr = kid(p, 'pPr');
    if (pPr) np.append(pPr.cloneNode(true));
    let n = tailStart;
    while (n) { const nx = n.nextSibling; np.append(n); n = nx; }
    p.after(np);
    return np;
  }

  mergeParagraphs(p, next) {
    for (const c of [...next.childNodes]) if (!isW(c, 'pPr')) p.append(c);
    next.remove();
    cleanRuns(p);
  }

  /** Lauf-Eigenschaften für neuen Text an Position L (vom vorherigen Text übernommen) */
  rPrAt(pEl, L) {
    let prev = null;
    let acc = 0;
    for (const it of this.items(pEl)) {
      if (acc >= L && prev) break;
      if (!ATOM(it.el)) prev = it.el;
      acc += it.len;
      if (acc >= L && prev) break;
    }
    const src = prev ? this.r.el2x.get(prev)?.parentNode : null;
    const rPr = src && isW(src, 'r') ? kid(src, 'rPr') : kid(kid(this.xmlP(pEl), 'pPr'), 'rPr');
    return rPr ? rPr.cloneNode(true) : null;
  }

  newRun(rPr, content) {
    const run = wEl(this.m.doc, 'r');
    if (rPr) {
      const clean = rPr.cloneNode(true);
      // Eigenschaften der Absatzmarke, die nicht in Läufe gehören
      for (const x of kids(clean)) if (['ins', 'del', 'moveFrom', 'moveTo', 'rPrChange'].includes(x.localName)) x.remove();
      run.append(clean);
    }
    run.append(content);
    return run;
  }

  /** Text (oder ein Element wie Tab/Umbruch) an Position L einfügen – über das Modell */
  insertAt(pEl, L, text, atomName) {
    const p = this.xmlP(pEl);
    let rPr = this.rPrAt(pEl, L);
    if (this.pending && !atomName) {
      rPr = rPr || wEl(this.m.doc, 'rPr');
      for (const [k, v] of Object.entries(this.pending)) applyProp(rPr, k, v, this.m);
      this.pending = null;
    }
    let content;
    if (atomName) content = wEl(this.m.doc, atomName);
    else { content = wEl(this.m.doc, 't'); setTextNode(content, text); }
    const run = this.newRun(rPr, content);
    const at = this.cutAt(p, this.pointAt(pEl, L));
    if (at) p.insertBefore(run, at); else p.append(run);
    const el = this.rerenderParagraph(pEl);
    this.setCaret(el, L + (atomName ? 1 : text.length));
    return el;
  }

  rerenderParagraph(pEl) {
    const p = this.xmlP(pEl);
    const label = pEl.querySelector(':scope > .num')?.textContent;
    const fresh = this.r.renderParagraph(p, label);
    pEl.replaceWith(fresh);
    return fresh;
  }

  /** Nach strukturellen Änderungen: alles neu darstellen, Cursor auf Absatz/Offset setzen */
  rerenderAll(p, L, p2, L2) {
    const scroll = this.host.closest('.viewer')?.scrollTop;
    this.r.renderAll(this.host);
    if (this.readOnly) this.setReadOnly(true);
    const v = this.host.closest('.viewer');
    if (v && scroll != null) v.scrollTop = scroll;
    if (p) {
      const a = this.r.x2el.get(p);
      const b = p2 ? this.r.x2el.get(p2) : a;
      if (a && b) this.setSel(a, Math.min(L, this.paraLen(a)), b, Math.min(L2 ?? L, this.paraLen(b)));
    }
  }

  // ======================================================== Abgleich nach Browser-Eingaben
  reconcile(pEl) {
    if (!pEl || !pEl.isConnected) return;
    const sel = this.selection();
    const caretL = sel && sel.a.pEl === pEl ? sel.a.L : null;
    let structural = false;
    const items = this.r.pItems.get(pEl) || [];
    for (const { x, el } of items) {
      const alive = el.isConnected && pEl.contains(el);
      if (!alive) { removeItem(x); structural = true; continue; }
      if (el.classList.contains('t')) {
        const text = el.textContent.replace(/\u200b/g, '');
        if (text !== x.textContent) {
          if (text) setTextNode(x, text); else { removeItem(x); structural = true; }
        }
      }
    }
    // Text, den der Browser außerhalb unserer Spans eingefügt hat
    const walker = document.createTreeWalker(pEl, NodeFilter.SHOW_TEXT);
    const strays = [];
    for (let n = walker.nextNode(); n; n = walker.nextNode()) {
      if (!n.parentElement.closest('.t, .num, .fld, .sym, .tab, .pbr') && n.data.replace(/[\u200b]/g, '')) strays.push(n);
    }
    if (strays.length) {
      structural = true;
      const p = this.xmlP(pEl);
      for (const s of strays) {
        const spans = [...pEl.querySelectorAll('.t')].filter((e) => e.isConnected);
        const before = spans.filter((e) => e.compareDocumentPosition(s) & Node.DOCUMENT_POSITION_FOLLOWING).pop();
        const after = spans.find((e) => e.compareDocumentPosition(s) & Node.DOCUMENT_POSITION_PRECEDING);
        const target = before || after;
        if (target) {
          const t = this.r.el2x.get(target);
          setTextNode(t, before ? t.textContent + s.data : s.data + t.textContent);
        } else {
          const tt = wEl(this.m.doc, 't'); setTextNode(tt, s.data);
          const mark = kid(kid(p, 'pPr'), 'rPr');
          p.append(this.newRun(mark, tt));
        }
        s.remove();
      }
    }
    if (structural) {
      const fresh = this.rerenderParagraph(pEl);
      if (caretL != null) this.setCaret(fresh, Math.min(caretL, this.paraLen(fresh)));
    }
    this.changed();
  }

  // ======================================================== Rückgängig
  snapshot() { return this.m.serializeMain(); }
  beginEdit(typing) {
    if (typing && this.group) { clearTimeout(this.groupTimer); this.groupTimer = setTimeout(() => { this.group = false; }, 900); return; }
    this.undoStack.push({ xml: this.snapshot(), caret: this.caretInfo() });
    if (this.undoStack.length > 150) this.undoStack.shift();
    this.redoStack.length = 0;
    this.group = typing;
    clearTimeout(this.groupTimer);
    if (typing) this.groupTimer = setTimeout(() => { this.group = false; }, 900);
  }
  caretInfo() {
    const s = this.selection();
    if (!s) return null;
    const all = [...this.host.querySelectorAll('.p')];
    return { i: all.indexOf(s.a.pEl), L: s.a.L };
  }
  restoreCaret(c) {
    if (!c) return;
    const all = [...this.host.querySelectorAll('.p')];
    const p = all[Math.min(c.i, all.length - 1)];
    if (p) this.setCaret(p, Math.min(c.L, this.paraLen(p)));
  }
  undo() { this.travel(this.undoStack, this.redoStack); }
  redo() { this.travel(this.redoStack, this.undoStack); }
  travel(from, to) {
    if (!from.length) return;
    this.group = false;
    const entry = from.pop();
    to.push({ xml: this.snapshot(), caret: this.caretInfo() });
    this.m.restoreMain(entry.xml);
    this.render();
    if (this.readOnly) this.setReadOnly(true);
    this.restoreCaret(entry.caret);
    this.changed();
  }

  changed() { this.onChange(); }

  // ======================================================== Strukturelle Bearbeitung
  /** Auswahl löschen (auch über mehrere Absätze). Liefert {pEl, L} der neuen Cursorposition. */
  deleteSelection(sel) {
    const { a, b } = sel;
    const pa = this.xmlP(a.pEl), pb = this.xmlP(b.pEl);
    if (pa.parentNode !== pb.parentNode) {
      window.__solaritToast?.('Auswahl über Tabellengrenzen hinweg – bitte Zelle für Zelle löschen.', 'warn');
      return null;
    }
    // 1) hinter dem Ende abschneiden, 2) am Anfang abschneiden, 3) Mitte entfernen, 4) Rest anhängen
    const tailStart = this.cutAt(pb, this.pointAt(b.pEl, b.L));
    const tailP = this.splitParagraph(pb, tailStart);
    const midStart = this.cutAt(pa, this.pointAt(a.pEl, a.L));
    const midP = this.splitParagraph(pa, midStart);
    let n = midP;
    while (n && n !== tailP) { const nx = n.nextElementSibling; n.remove(); n = nx; }
    this.mergeParagraphs(pa, tailP);
    return { p: pa, L: a.L };
  }

  splitAtCaret(sel) {
    const p = this.xmlP(sel.a.pEl);
    const atEnd = sel.a.L >= this.paraLen(sel.a.pEl);
    const tail = this.cutAt(p, this.pointAt(sel.a.pEl, sel.a.L));
    const np = this.splitParagraph(p, tail);
    // Nach einer Überschrift am Absatzende: Folgeformatvorlage (meist "Standard")
    if (atEnd) {
      const sid = attr(kid(kid(np, 'pPr'), 'pStyle'), 'val');
      const next = sid && this.m.styleById.get(sid)?.next;
      if (next && next !== sid) setOrdered(ensurePPr(np), wEl(this.m.doc, 'pStyle', { val: next }), PPR_ORDER);
    }
    return np;
  }

  /** Text an der Auswahl einfügen (mehrzeilig -> neue Absätze) */
  insertTextAtSelection(text) {
    let sel = this.selection();
    if (!sel) return;
    this.beginEdit(false);
    if (!sel.collapsed) {
      const pos = this.deleteSelection(sel);
      if (!pos) return;
      this.rerenderAll(pos.p, pos.L);
      sel = this.selection();
    }
    const lines = text.replace(/\r\n?/g, '\n').split('\n');
    let pEl = sel.a.pEl, L = sel.a.L;
    lines.forEach((line, i) => {
      if (i > 0) {
        const np = this.splitAtCaret({ a: { pEl, L } });
        this.rerenderAll(np, 0);
        pEl = this.r.x2el.get(np); L = 0;
      }
      if (line) { pEl = this.insertAt(pEl, L, line); L += line.length; }
    });
    this.changed();
  }

  // ======================================================== Formatierung
  /** Funktion auf alle Läufe der Auswahl anwenden */
  formatRuns(fn) {
    const sel = this.selection();
    if (!sel || sel.collapsed) return false;
    const { a, b } = sel;
    const pa = this.xmlP(a.pEl), pb = this.xmlP(b.pEl);
    if (pa.parentNode !== pb.parentNode) { window.__solaritToast?.('Bitte innerhalb einer Tabelle bzw. außerhalb formatieren.', 'warn'); return true; }
    this.beginEdit(false);
    const paras = [];
    for (let n = pa; n; n = n.nextElementSibling) { if (isW(n, 'p')) paras.push(n); if (n === pb) break; }
    for (const p of paras) {
      const pEl = this.r.x2el.get(p);
      const from = p === pa ? a.L : 0;
      const to = p === pb ? b.L : this.paraLen(pEl);
      if (to <= from) continue;
      const end = this.cutAt(p, this.pointAt(pEl, to));
      // Darstellung ist nach dem Schnitt noch gültig für Offsets davor
      const start = this.cutAt(p, this.pointAt(pEl, from));
      for (let n = start; n && n !== end; n = n.nextElementSibling) {
        const runs = isW(n, 'r') ? [n] : [...n.getElementsByTagNameNS(W, 'r')];
        for (const r of runs) fn(r);
      }
    }
    this.rerenderAll(pa, a.L, pb, b.L);
    this.changed();
    return true;
  }

  /** Zustand einer Eigenschaft am Anfang der Auswahl (für Umschalten & Toolbar) */
  propAtSelection(key) {
    const sel = this.selection();
    if (!sel) return undefined;
    if (this.pending && key in this.pending) return this.pending[key];
    const items = this.items(sel.a.pEl);
    let acc = 0, el = null;
    for (const it of items) { if (!ATOM(it.el)) el = it.el; if (acc + it.len > sel.a.L && el) break; acc += it.len; }
    const run = el ? this.r.el2x.get(el)?.parentNode : null;
    const pStyle = this.m.pProps(this.xmlP(sel.a.pEl)).pStyle;
    const props = run && isW(run, 'r') ? this.m.rProps(run, pStyle) : this.m.rProps({ children: [] }, pStyle);
    return props[key];
  }

  toggle(key) {
    const on = !this.propAtSelection(key);
    if (!this.formatRuns((r) => applyProp(ensureRPr(r), key, on, this.m))) {
      this.pending = { ...(this.pending || {}), [key]: on };
      this.onSelection();
    }
  }
  setRunProp(key, value) {
    if (!this.formatRuns((r) => applyProp(ensureRPr(r), key, value, this.m))) {
      this.pending = { ...(this.pending || {}), [key]: value };
      this.onSelection();
    }
  }

  /** Absatz-Eigenschaft für alle Absätze der Auswahl */
  formatParagraphs(fn) {
    const sel = this.selection();
    if (!sel) return;
    this.beginEdit(false);
    const pa = this.xmlP(sel.a.pEl), pb = this.xmlP(sel.b.pEl);
    const list = [pa];
    if (pa !== pb && pa.parentNode === pb.parentNode) {
      for (let n = pa.nextElementSibling; n; n = n.nextElementSibling) { if (isW(n, 'p')) list.push(n); if (n === pb) break; }
    }
    for (const p of list) fn(ensurePPr(p), p);
    this.rerenderAll(pa, sel.a.L, pb, sel.b.L);
    this.changed();
  }
  setAlign(jc) { this.formatParagraphs((pPr) => setOrdered(pPr, wEl(this.m.doc, 'jc', { val: jc }), PPR_ORDER)); }
  setStyle(name) {
    const id = name ? this.m.ensureParagraphStyle(name) : (this.m.defaultPStyle || null);
    this.formatParagraphs((pPr) => {
      if (id && id !== this.m.defaultPStyle) setOrdered(pPr, wEl(this.m.doc, 'pStyle', { val: id }), PPR_ORDER);
      else kid(pPr, 'pStyle')?.remove();
    });
  }
  currentStyleName() {
    const sel = this.selection();
    if (!sel) return '';
    const s = this.m.styleById.get(this.m.pProps(this.xmlP(sel.a.pEl)).pStyle);
    return s?.name || '';
  }

  // ======================================================== Ereignisse
  bind() {
    const host = this.host;
    host.addEventListener('beforeinput', (e) => this.onBeforeInput(e));
    host.addEventListener('input', () => {
      // Sicherheitsnetz: hat der Browser an uns vorbei Absätze erzeugt/zerlegt, die nicht zum Dokument gehören,
      // verwerfen wir diese DOM-Änderung und stellen den korrekten Stand aus dem Word-XML wieder her.
      const orphan = [...host.querySelectorAll('.p')].some((el) => !this.r.el2x.get(el));
      if (orphan) {
        const c = this.caretInfo();
        this.render();
        if (this.readOnly) this.setReadOnly(true);
        this.restoreCaret(c);
        return;
      }
      const s = window.getSelection();
      const pEl = s.rangeCount ? this.paraEl(s.getRangeAt(0).startContainer) : null;
      this.reconcile(pEl);
    });
    host.addEventListener('keydown', (e) => {
      // Rückgängig/Wiederholen immer selbst: Chromium meldet sie nur, wenn es eigene Schritte kennt
      if ((e.ctrlKey || e.metaKey) && !e.altKey) {
        const k = e.key.toLowerCase();
        if (k === 'z' && !e.shiftKey) { e.preventDefault(); this.undo(); return; }
        if (k === 'y' || (k === 'z' && e.shiftKey)) { e.preventDefault(); this.redo(); return; }
      }
      if (this.readOnly) return;
      if (e.key === 'Tab' && !e.ctrlKey && !e.altKey) {
        e.preventDefault();
        const sel = this.selection(); if (!sel) return;
        this.beginEdit(false);
        if (!sel.collapsed) { const pos = this.deleteSelection(sel); if (pos) this.rerenderAll(pos.p, pos.L); }
        const s2 = this.selection();
        this.insertAt(s2.a.pEl, s2.a.L, '', 'tab');
        this.changed();
      }
    });
    host.addEventListener('drop', (e) => e.preventDefault());
    host.addEventListener('dragstart', (e) => e.preventDefault());
    document.addEventListener('selectionchange', () => { if (host.contains(document.activeElement) || host === document.activeElement) { this.pendingCheck(); this.onSelection(); } });
  }

  pendingCheck() {
    // vorgemerktes Format verfällt, wenn der Cursor woandershin springt
    const s = this.selection();
    const key = s ? `${[...this.host.querySelectorAll('.p')].indexOf(s.a.pEl)}:${s.a.L}` : '';
    if (this.pending && this.pendingAt && this.pendingAt !== key) this.pending = null;
    this.pendingAt = key;
  }

  onBeforeInput(e) {
    if (this.readOnly) { e.preventDefault(); return; }
    const t = e.inputType;
    const sel = this.selection();
    if (!sel) { e.preventDefault(); return; }

    if (t === 'historyUndo') { e.preventDefault(); this.undo(); return; }
    if (t === 'historyRedo') { e.preventDefault(); this.redo(); return; }
    if (t.startsWith('format')) {
      e.preventDefault();
      const map = { formatBold: 'b', formatItalic: 'i', formatUnderline: 'u', formatStrikeThrough: 'strike' };
      if (map[t]) this.toggle(map[t]);
      return;
    }
    if (t === 'insertFromPaste' || t === 'insertFromDrop' || t === 'insertReplacementText') {
      e.preventDefault();
      const text = e.dataTransfer?.getData('text/plain') ?? e.data ?? '';
      if (text) this.insertTextAtSelection(text);
      return;
    }
    if (t === 'insertParagraph') {
      e.preventDefault();
      this.beginEdit(false);
      let s = sel;
      if (!s.collapsed) { const pos = this.deleteSelection(s); if (!pos) return; this.rerenderAll(pos.p, pos.L); s = this.selection(); }
      const np = this.splitAtCaret(s);
      this.rerenderAll(np, 0);
      this.changed();
      return;
    }
    if (t === 'insertLineBreak') {
      e.preventDefault();
      this.beginEdit(false);
      let s = sel;
      if (!s.collapsed) { const pos = this.deleteSelection(s); if (!pos) return; this.rerenderAll(pos.p, pos.L); s = this.selection(); }
      this.insertAt(s.a.pEl, s.a.L, '', 'br');
      this.changed();
      return;
    }
    // Auswahl vorhanden: immer über das Modell (Browser würde Spans/Absätze zerlegen)
    if (!sel.collapsed && (t.startsWith('insert') || t.startsWith('delete'))) {
      e.preventDefault();
      this.beginEdit(false);
      const pos = this.deleteSelection(sel);
      if (!pos) return;
      this.rerenderAll(pos.p, pos.L);
      if (t === 'insertText' && e.data) { const s = this.selection(); this.insertAt(s.a.pEl, s.a.L, e.data); }
      this.changed();
      return;
    }
    if (t === 'insertText' || t === 'insertCompositionText') {
      const inText = isInsideTextSpan(window.getSelection().anchorNode);
      if (inText && !this.pending) { this.beginEdit(true); return; } // Browser macht's, reconcile gleicht ab
      if (t === 'insertCompositionText') { this.beginEdit(true); return; } // IME: Abgleich danach
      e.preventDefault();
      this.beginEdit(true);
      this.insertAt(sel.a.pEl, sel.a.L, e.data || '');
      this.changed();
      return;
    }
    if (t.startsWith('delete')) {
      const back = t.includes('Backward');
      const len = this.paraLen(sel.a.pEl);
      // Absatzgrenze: zusammenführen statt den Browser machen zu lassen
      if ((back && sel.a.L === 0) || (!back && sel.a.L >= len)) {
        e.preventDefault();
        const p = this.xmlP(sel.a.pEl);
        const other = back ? p.previousElementSibling : p.nextElementSibling;
        if (back && kid(kid(p, 'pPr'), 'numPr') && sel.a.L === 0) {
          // wie Word: Rücktaste am Listenanfang entfernt zuerst das Aufzählungszeichen
          this.beginEdit(false);
          kid(kid(p, 'pPr'), 'numPr').remove();
          this.rerenderAll(p, 0);
          this.changed();
          return;
        }
        if (!other || !isW(other, 'p')) return; // Tabelle/Dokumentanfang: nichts tun
        this.beginEdit(false);
        if (back) { const L = this.paraLen(this.r.x2el.get(other)); this.mergeParagraphs(other, p); this.rerenderAll(other, L); }
        else { this.mergeParagraphs(p, other); this.rerenderAll(p, sel.a.L); }
        this.changed();
        return;
      }
      // Atom (Tab, Bild, Umbruch) direkt neben dem Cursor: im Modell entfernen
      const atom = this.atomBeside(sel.a.pEl, sel.a.L, back);
      if (atom) {
        e.preventDefault();
        this.beginEdit(false);
        removeItem(this.r.el2x.get(atom));
        const fresh = this.rerenderParagraph(sel.a.pEl);
        this.setCaret(fresh, back ? sel.a.L - 1 : sel.a.L);
        this.changed();
        return;
      }
      this.beginEdit(true); // normales Löschen im Text: Browser, danach Abgleich
    }
  }

  atomBeside(pEl, L, back) {
    let acc = 0;
    for (const it of this.items(pEl)) {
      const start = acc, end = acc + it.len;
      if (ATOM(it.el) && ((back && end === L) || (!back && start === L))) return it.el;
      acc = end;
    }
    return null;
  }

  /** Gesamter Text (für Wortzählung, Suche, Export) */
  plainText() { return [...this.host.querySelectorAll('.p')].map((p) => [...p.querySelectorAll('.t, .fld')].map((s) => s.textContent).join('')).join('\n'); }
}

// ======================================================== freie Helfer
function textNodes(el) {
  const out = [];
  const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
  for (let n = w.nextNode(); n; n = w.nextNode()) out.push(n);
  return out;
}
function isInsideTextSpan(node) {
  const el = node?.nodeType === 1 ? node : node?.parentElement;
  return !!el?.closest('.t');
}
function nextEl(n) { let s = n.nextSibling; while (s && s.nodeType !== 1) s = s.nextSibling; return s; }

/** Kind eines Laufs (t, tab, br, drawing …) -> dieses selbst; schneiden geschieht davor */
function ownChild(x) { return x; }

/** Inhaltselement aus dem XML entfernen; leere Läufe gleich mit */
function removeItem(x) {
  if (!x || !x.parentNode) return;
  const run = x.parentNode;
  x.remove();
  if (isW(run, 'r') && !kids(run).some((c) => c.localName !== 'rPr')) run.remove();
}

/** leere Läufe entfernen, benachbarte Läufe mit gleicher Formatierung verschmelzen */
function cleanRuns(p) {
  for (const r of [...p.getElementsByTagNameNS(W, 'r')]) if (!kids(r).some((c) => c.localName !== 'rPr')) r.remove();
  for (const r of [...p.getElementsByTagNameNS(W, 'r')]) {
    const nx = nextEl(r);
    if (!nx || !isW(nx, 'r') || nx.parentNode !== r.parentNode) continue;
    const a = kid(r, 'rPr'), b = kid(nx, 'rPr');
    const sa = a ? new XMLSerializer().serializeToString(a) : '', sb = b ? new XMLSerializer().serializeToString(b) : '';
    const lastA = kids(r).pop(), firstB = kids(nx).find((c) => c.localName !== 'rPr');
    if (sa === sb && isW(lastA, 't') && isW(firstB, 't') && kids(nx).filter((c) => c.localName !== 'rPr').length === 1) {
      setTextNode(lastA, lastA.textContent + firstB.textContent);
      nx.remove();
    }
  }
}

const HL_NAMES = ['yellow', 'green', 'cyan', 'magenta', 'blue', 'red', 'darkBlue', 'darkCyan', 'darkGreen', 'darkMagenta', 'darkRed', 'darkYellow', 'darkGray', 'lightGray', 'black'];

/** Zeicheneigenschaft im rPr setzen/entfernen – in Spezifikations-Reihenfolge */
export function applyProp(rPr, key, value, model) {
  const doc = rPr.ownerDocument;
  const set = (name, attrs) => setOrdered(rPr, wEl(doc, name, attrs), RPR_ORDER);
  const del = (name) => kid(rPr, name)?.remove();
  switch (key) {
    case 'b': case 'i': case 'strike':
      if (value) { set(key); if (key !== 'strike') set(`${key}Cs`); } else { set(key, { val: 0 }); if (key !== 'strike') del(`${key}Cs`); }
      break;
    case 'u': if (value) set('u', { val: 'single' }); else set('u', { val: 'none' }); break;
    case 'sz': set('sz', { val: Math.round(value) }); set('szCs', { val: Math.round(value) }); break;
    case 'color': if (value) set('color', { val: value.replace('#', '').toUpperCase() }); else del('color'); break;
    case 'highlight':
      if (value && HL_NAMES.includes(value)) set('highlight', { val: value }); else del('highlight');
      break;
    case 'font': if (value) set('rFonts', { ascii: value, hAnsi: value, cs: value, eastAsia: value }); else del('rFonts'); break;
    case 'vertAlign': if (value) set('vertAlign', { val: value }); else del('vertAlign'); break;
    default: break;
  }
  void model;
}
