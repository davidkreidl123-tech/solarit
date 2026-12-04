// Solarit – Befehle für das Claude-Plugin (über die lokale Agent-Brücke im Hauptprozess).
// Jede Änderung läuft durch den normalen Editor: Rückgängig (Strg+Z) und Autosave funktionieren wie beim Tippen.
import { applyProp } from './editor.js';
import { ensureRPr, W, kids, kid, isW } from './docx-model.js';

const STYLE_DE = { title: 'Titel', normal: 'Standard', subtitle: 'Untertitel', 'list paragraph': 'Listenabsatz', quote: 'Zitat' };
const HL = ['yellow', 'green', 'cyan', 'magenta', 'blue', 'red', 'darkBlue', 'darkCyan', 'darkGreen', 'darkMagenta', 'darkRed', 'darkYellow', 'darkGray', 'lightGray', 'black'];
const ALIGN = { left: 'left', links: 'left', center: 'center', zentriert: 'center', right: 'right', rechts: 'right', justify: 'both', both: 'both', blocksatz: 'both' };

export function installAgent(ctx) {
  const { S, toast } = ctx;
  let pill = null, pillTimer = 0;

  function activity(msg) {
    if (!pill) {
      pill = document.createElement('div');
      pill.className = 'agent-pill';
      document.body.append(pill);
    }
    pill.textContent = `✦ Claude: ${msg}`;
    pill.classList.add('on');
    clearTimeout(pillTimer);
    pillTimer = setTimeout(() => pill.classList.remove('on'), 2600);
  }

  // ---------------------------------------------------------------- Hilfen
  const docInfo = (d) => ({
    index: S.docs.indexOf(d) + 1, name: d.name, path: d.path, active: d === S.active,
    unsaved: !!d.dirty, readOnly: !!d.readOnly, paragraphs: paras(d).length,
    words: (d.editor.plainText().match(/\S+/g) || []).length,
  });

  function findDoc(ref) {
    if (ref == null || ref === '') { if (!S.active) throw new Error('Kein Dokument offen. Erst open_document oder new_document.'); return S.active; }
    if (typeof ref === 'number' || /^\d+$/.test(String(ref))) {
      const d = S.docs[Number(ref) - 1];
      if (!d) throw new Error(`Kein Dokument Nr. ${ref} (offen: ${S.docs.length})`);
      return d;
    }
    const r = String(ref).toLowerCase();
    const d = S.docs.find((x) => (x.path || '').toLowerCase() === r) || S.docs.find((x) => x.name.toLowerCase() === r)
      || S.docs.find((x) => x.name.toLowerCase().includes(r));
    if (!d) throw new Error(`Dokument „${ref}“ ist nicht offen`);
    return d;
  }
  async function useDoc(ref, write) {
    const d = findDoc(ref);
    if (S.active !== d) await ctx.activate(d);
    if (write) {
      if (d.readOnly) throw new Error('Dokument ist schreibgeschützt – speichere es erst mit save unter einem neuen Pfad');
      if (S.readMode) ctx.setReadMode(false);
    }
    return d;
  }

  const paras = (d) => [...d.body.querySelectorAll('.p')].filter((el) => d.editor.r.el2x.has(el));

  /** Text eines Absatzes; Länge entspricht exakt den Editor-Offsets (Objekte zählen als 1 Zeichen) */
  function paraString(ed, pEl) {
    let s = '';
    for (const it of ed.items(pEl)) {
      const c = it.el.classList;
      if (c.contains('t')) s += it.el.textContent;
      else if (c.contains('tab')) s += '\t';
      else if (c.contains('lbr')) s += '\u2028';
      else s += '\uFFFC';
    }
    return s;
  }
  function paraReadable(ed, pEl) {
    let s = '';
    for (const it of ed.items(pEl)) {
      const c = it.el.classList;
      if (c.contains('t') || c.contains('fld')) s += it.el.textContent;
      else if (c.contains('tab')) s += '\t';
      else if (c.contains('lbr')) s += '\n';
      else if (c.contains('pbr')) s += '[Seitenumbruch]';
      else if (it.el.tagName === 'IMG') s += '[Bild]';
    }
    return s;
  }
  function styleName(d, pEl) {
    const m = d.model;
    const id = m.pProps(d.editor.xmlP(pEl)).pStyle;
    const s = id && m.styleById.get(id);
    const n = (s?.name || 'Normal');
    const h = /^heading (\d)$/i.exec(n);
    return h ? `Überschrift ${h[1]}` : STYLE_DE[n.toLowerCase()] || n;
  }
  function normStyle(name) {
    const n = String(name || '').trim();
    const low = n.toLowerCase();
    if (!n || low === 'standard' || low === 'normal') return '';
    if (low === 'titel' || low === 'title') return 'Title';
    if (low === 'untertitel' || low === 'subtitle') return 'Subtitle';
    const h = /^(?:überschrift|ueberschrift|heading|h)\s*(\d)$/i.exec(n);
    if (h) return `heading ${h[1]}`;
    return n;
  }
  function paraAt(d, n) {
    const list = paras(d);
    const i = Number(n);
    if (!Number.isInteger(i) || i < 1 || i > list.length) throw new Error(`Absatz ${n} gibt es nicht (1–${list.length})`);
    return list[i - 1];
  }

  function makeRegex(find, { matchCase = false, wholeWord = false, regex = false } = {}) {
    if (!find) throw new Error('Suchtext fehlt');
    let src = regex ? find : find.replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/\s+/g, '\\s+');
    if (wholeWord) src = `(?<![\\p{L}\\p{N}_])${src}(?![\\p{L}\\p{N}_])`;
    return new RegExp(src, `g${matchCase ? '' : 'i'}u`);
  }
  /** Fundstellen als [{n, from, to, text}] (n = Absatznummer, 1-basiert) */
  function findAll(d, find, opts) {
    const re = makeRegex(find, opts);
    const out = [];
    paras(d).forEach((pEl, i) => {
      if (opts?.paragraph && Number(opts.paragraph) !== i + 1) return;
      const s = paraString(d.editor, pEl);
      re.lastIndex = 0;
      let m;
      while ((m = re.exec(s))) {
        if (!m[0].length) { re.lastIndex++; continue; }
        out.push({ n: i + 1, from: m.index, to: m.index + m[0].length, text: m[0], line: s });
      }
    });
    return out;
  }
  const snippet = (h) => {
    const a = Math.max(0, h.from - 40), b = Math.min(h.line.length, h.to + 40);
    return (a > 0 ? '…' : '') + h.line.slice(a, b).replace(/[\uFFFC\u2028]/g, ' ') + (b < h.line.length ? '…' : '');
  };
  function select(d, n, from, to) {
    const pEl = paraAt(d, n);
    d.editor.setSel(pEl, from, pEl, to);
    return pEl;
  }
  function pick(hits, occurrence, all) {
    if (!hits.length) return [];
    if (all) return hits;
    const k = Number(occurrence || 1);
    if (k < 1 || k > hits.length) throw new Error(`Nur ${hits.length} Fundstelle(n) vorhanden`);
    return [hits[k - 1]];
  }
  // kein requestAnimationFrame: das läuft nicht, solange das Fenster verdeckt/minimiert ist
  const settle = () => new Promise((r) => setTimeout(r, 30));

  function runProps(o) {
    const list = [];
    if (o.bold != null) list.push(['b', !!o.bold]);
    if (o.italic != null) list.push(['i', !!o.italic]);
    if (o.underline != null) list.push(['u', !!o.underline]);
    if (o.strike != null) list.push(['strike', !!o.strike]);
    if (o.size != null) { const pt = Number(o.size); if (!(pt >= 1 && pt <= 400)) throw new Error('size: Schriftgröße in pt (1–400)'); list.push(['sz', pt * 2]); }
    if (o.color != null) {
      const c = String(o.color).trim();
      if (c && !/^#?[0-9a-f]{6}$/i.test(c)) throw new Error('color: Hex-Farbe wie #C00000 oder leer zum Entfernen');
      list.push(['color', c ? (c.startsWith('#') ? c : `#${c}`) : '']);
    }
    if (o.highlight != null) {
      const h = String(o.highlight).trim();
      const v = HL.find((x) => x.toLowerCase() === h.toLowerCase());
      if (h && h !== 'none' && !v) throw new Error(`highlight: eine von ${HL.join(', ')} oder "none"`);
      list.push(['highlight', v || '']);
    }
    if (o.font != null) list.push(['font', String(o.font)]);
    return list;
  }
  function applyRunProps(d, props) {
    for (const [k, v] of props) d.editor.formatRuns((r) => applyProp(ensureRPr(r), k, v, d.model));
  }

  // ---------------------------------------------------------------- Befehle
  const M = {
    async status() {
      return {
        app: 'Solarit', docs: S.docs.map(docInfo), saveDir: S.settings.saveDir || null,
        autosave: S.settings.autosave, delaySeconds: S.settings.delay,
      };
    },

    async open({ path }) {
      if (!path) throw new Error('path fehlt');
      if (!(await window.solarit.exists(path))) throw new Error(`Datei nicht gefunden: ${path}`);
      const before = S.docs.length;
      await ctx.openPath(path);
      const d = S.docs.find((x) => x.path === path);
      if (!d) throw new Error('Datei konnte nicht geöffnet werden (keine gültige .docx?)');
      if (S.docs.length > before) activity(`${d.name} geöffnet`);
      return docInfo(d);
    },

    async new_document({ name } = {}) {
      await ctx.newDocument();
      const d = S.active;
      if (name && d.path) {
        const dir = d.path.replace(/[\\/][^\\/]*$/, '');
        const file = /\.docx$/i.test(name) ? name : `${name}.docx`;
        const target = await window.solarit.uniquePath(dir, file);
        await M.save({ path: target, _quiet: true });
      } else if (name) {
        d.name = /\.docx$/i.test(name) ? name : `${name}.docx`;
        ctx.renderTabs();
      }
      activity('neues Dokument');
      return docInfo(d);
    },

    async switch_document({ doc }) { const d = await useDoc(doc); return docInfo(d); },

    async close_document({ doc } = {}) {
      const d = findDoc(doc);
      const info = docInfo(d);
      await ctx.closeDoc(d);
      if (S.docs.includes(d)) throw new Error('Schließen abgebrochen');
      return { closed: info.name, saved: !info.unsaved || !!info.path };
    },

    async read({ doc, from = 1, to, maxChars = 60000 } = {}) {
      const d = await useDoc(doc);
      const list = paras(d);
      const a = Math.max(1, Number(from) || 1), b = Math.min(list.length, Number(to) || list.length);
      const out = [];
      let chars = 0, truncated = false;
      for (let i = a; i <= b; i++) {
        const pEl = list[i - 1];
        const text = paraReadable(d.editor, pEl);
        if (chars + text.length > maxChars && out.length) { truncated = true; break; }
        chars += text.length;
        const label = pEl.querySelector('.num')?.textContent?.trim();
        out.push({ n: i, style: styleName(d, pEl), list: label || undefined, table: pEl.closest('table.tbl') ? true : undefined, text });
      }
      return { doc: docInfo(d), from: a, to: out.length ? out[out.length - 1].n : a, total: list.length, truncated, paragraphs: out };
    },

    async search({ doc, query, matchCase, wholeWord, regex }) {
      const d = await useDoc(doc);
      const hits = findAll(d, query, { matchCase, wholeWord, regex });
      ctx.showSearch(query);
      return { count: hits.length, hits: hits.slice(0, 200).map((h, i) => ({ occurrence: i + 1, paragraph: h.n, text: h.text, context: snippet(h) })) };
    },

    async replace_text({ doc, find, replace = '', all = true, occurrence, matchCase, wholeWord, regex, paragraph }) {
      const d = await useDoc(doc, true);
      const hits = pick(findAll(d, find, { matchCase, wholeWord, regex, paragraph }), occurrence, all);
      if (!hits.length) return { replaced: 0 };
      const re = regex ? makeRegex(find, { matchCase, regex }) : null;
      // von hinten nach vorn, damit frühere Positionen gültig bleiben
      for (const h of [...hits].reverse()) {
        select(d, h.n, h.from, h.to);
        const text = re ? h.text.replace(new RegExp(re.source, re.flags.replace('g', '')), replace) : replace;
        if (text) d.editor.insertTextAtSelection(text);
        else d.editor.insertTextAtSelection('');
      }
      await settle();
      activity(`${hits.length}× ersetzt`);
      return { replaced: hits.length };
    },

    async insert_paragraphs({ doc, after = null, text = '', style, align }) {
      const d = await useDoc(doc, true);
      const list = paras(d);
      const lines = String(text).replace(/\r\n?/g, '\n').split('\n');
      let first;
      if (after === 0) {
        // ganz an den Anfang
        d.editor.setCaret(list[0], 0);
        d.editor.insertTextAtSelection(`${lines.join('\n')}\n`);
        first = 1;
      } else {
        const n = after == null ? list.length : Number(after);
        const pEl = paraAt(d, n);
        const empty = n === list.length && list.length === 1 && !paraString(d.editor, pEl).length;
        if (empty) { // leeres neues Dokument: ersten Absatz direkt füllen
          d.editor.setCaret(pEl, 0);
          d.editor.insertTextAtSelection(lines.join('\n'));
          first = 1;
        } else {
          d.editor.setCaret(pEl, d.editor.paraLen(pEl));
          d.editor.insertTextAtSelection(`\n${lines.join('\n')}`);
          first = n + 1;
        }
      }
      const last = first + lines.length - 1;
      if (style != null || align) {
        const pa = paraAt(d, first), pb = paraAt(d, last);
        d.editor.setSel(pa, 0, pb, d.editor.paraLen(pb));
        if (style != null) d.editor.setStyle(normStyle(style));
        if (align) d.editor.setAlign(ALIGN[String(align).toLowerCase()] || 'left');
      }
      await settle();
      activity(`${lines.length} Absatz/Absätze eingefügt`);
      return { inserted: lines.length, paragraphs: [first, last], total: paras(d).length };
    },

    async set_paragraph({ doc, paragraph, text, style, align, ...fmt }) {
      const d = await useDoc(doc, true);
      let pEl = paraAt(d, paragraph);
      if (text != null) {
        if (String(text).includes('\n')) throw new Error('text darf keine Zeilenumbrüche enthalten – dafür insert_paragraphs nutzen');
        d.editor.setSel(pEl, 0, pEl, d.editor.paraLen(pEl));
        d.editor.insertTextAtSelection(String(text));
        pEl = paraAt(d, paragraph);
      }
      const len = () => d.editor.paraLen(paraAt(d, paragraph));
      if (style != null) { pEl = paraAt(d, paragraph); d.editor.setSel(pEl, 0, pEl, len()); d.editor.setStyle(normStyle(style)); }
      if (align) { pEl = paraAt(d, paragraph); d.editor.setSel(pEl, 0, pEl, len()); d.editor.setAlign(ALIGN[String(align).toLowerCase()] || 'left'); }
      const props = runProps(fmt);
      if (props.length && len() > 0) { pEl = paraAt(d, paragraph); d.editor.setSel(pEl, 0, pEl, len()); applyRunProps(d, props); }
      await settle();
      activity(`Absatz ${paragraph} geändert`);
      pEl = paraAt(d, paragraph);
      return { paragraph: Number(paragraph), style: styleName(d, pEl), text: paraReadable(d.editor, pEl) };
    },

    async delete_paragraphs({ doc, from, to }) {
      const d = await useDoc(doc, true);
      const ed = d.editor;
      const list = paras(d);
      const a = Number(from), b = Number(to || from);
      if (!(a >= 1 && b >= a && b <= list.length)) throw new Error(`Bereich ${a}–${b} ungültig (1–${list.length})`);
      // direkt im Word-XML: die Absätze verschwinden ganz, die Nachbarn behalten ihre Formatvorlage
      ed.beginEdit(false);
      for (const pEl of list.slice(a - 1, b)) {
        const x = ed.xmlP(pEl);
        const parent = x.parentNode;
        const sect = kid(kid(x, 'pPr'), 'sectPr');
        const lastInCell = isW(parent, 'tc') && kids(parent, 'p').length <= 1;
        const lastInBody = isW(parent, 'body') && kids(parent, 'p').length + kids(parent, 'tbl').length <= 1;
        if (sect || lastInCell || lastInBody) {
          for (const c of [...x.children]) if (!(c.namespaceURI === W && c.localName === 'pPr')) c.remove(); // nur leeren
        } else x.remove();
      }
      ed.render();
      if (ed.readOnly) ed.setReadOnly(true);
      ed.changed();
      await settle();
      activity(`${b - a + 1} Absatz/Absätze gelöscht`);
      return { deleted: b - a + 1, total: paras(d).length };
    },

    async format_text({ doc, find, all = true, occurrence, matchCase, wholeWord, regex, paragraph, ...fmt }) {
      const d = await useDoc(doc, true);
      const props = runProps(fmt);
      if (!props.length) throw new Error('Kein Format angegeben (bold, italic, underline, strike, size, color, highlight, font)');
      let targets;
      if (find) targets = pick(findAll(d, find, { matchCase, wholeWord, regex, paragraph }), occurrence, all);
      else if (paragraph) { const p = paraAt(d, paragraph); targets = [{ n: Number(paragraph), from: 0, to: d.editor.paraLen(p) }]; }
      else throw new Error('find oder paragraph angeben');
      for (const h of [...targets].reverse()) { if (h.to > h.from) { select(d, h.n, h.from, h.to); applyRunProps(d, props); } }
      await settle();
      activity(`${targets.length} Stelle(n) formatiert`);
      return { formatted: targets.length };
    },

    async undo({ doc, steps = 1 } = {}) { const d = await useDoc(doc, true); let n = 0; for (; n < steps && d.editor.undoStack.length; n++) d.editor.undo(); activity('rückgängig'); return { undone: n }; },
    async redo({ doc, steps = 1 } = {}) { const d = await useDoc(doc, true); let n = 0; for (; n < steps && d.editor.redoStack.length; n++) d.editor.redo(); return { redone: n }; },

    async save({ doc, path, _quiet } = {}) {
      const d = findDoc(doc);
      if (path) {
        if (!/\.docx$/i.test(path)) throw new Error('path muss auf .docx enden');
        await window.solarit.writeFile(path, await d.model.save());
        ctx.adoptPath(d, path);
        if (!_quiet) activity(`gespeichert als ${d.name}`);
        return docInfo(d);
      }
      if (!d.path) {
        const dir = S.settings.saveDir && (await window.solarit.dirOk(S.settings.saveDir)) ? S.settings.saveDir : null;
        if (!dir) throw new Error('Neues Dokument ohne Speicherort: path angeben (z. B. C:\\Users\\…\\Dokument.docx)');
        return M.save({ doc, path: await window.solarit.uniquePath(dir, d.name) });
      }
      const ok = await ctx.save(d, { manual: true });
      if (!ok) throw new Error('Speichern fehlgeschlagen (Datei gesperrt oder schreibgeschützt?)');
      return docInfo(d);
    },

    async export_pdf({ doc, path }) {
      const d = await useDoc(doc);
      if (!path || !/\.pdf$/i.test(path)) throw new Error('path muss auf .pdf enden');
      await window.solarit.pdfHtml(await ctx.standaloneHtml(d), path, { w: d.page.w, h: d.page.h });
      activity('PDF exportiert');
      return { path };
    },
  };

  window.__agent = {
    async call(method, params) {
      const fn = M[method];
      if (!fn) return { __error: `Unbekannter Befehl: ${method}` };
      try { return (await fn(params || {})) ?? { ok: true }; } catch (e) { console.error(e); return { __error: e?.message || String(e) }; }
    },
  };
  void toast;
}
