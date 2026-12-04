// ============================================================
//  SOLARIT – Word-Dokumente lesen & bearbeiten, mit Autosave
// ============================================================
import { DocxModel, W, kids, kid, attr, isW } from './docx-model.js';
import { Editor } from './editor.js';
import { hydrateIcons, icon } from './icons.js';
import { installAgent } from './agent.js';

const api = window.solarit;
const $ = (s) => document.querySelector(s);
const clamp = (v, a, b) => Math.max(a, Math.min(b, v));
const fmtTime = (d) => d.toLocaleTimeString('de-DE', { hour: '2-digit', minute: '2-digit', second: '2-digit' });
const uid = () => Math.random().toString(36).slice(2, 10);

const S = {
  settings: { autosave: true, delay: 1.5, backup: true, spell: true, anim: true, theme: 'space', recent: [], session: null, zoom: 1, outline: false, saveDir: '' },
  docs: [], active: null, readMode: false, newCounter: 0,
};
window.__solarit = S;

// ------------------------------------------------------------ Hilfen
function toast(msg, kind = '') {
  const el = document.createElement('div');
  el.className = `toast ${kind}`;
  el.textContent = msg;
  $('#toasts').append(el);
  setTimeout(() => { el.classList.add('out'); setTimeout(() => el.remove(), 320); }, kind === 'err' ? 6000 : 2800);
}
window.__solaritToast = toast;
let settingsTimer = 0;
function persistSettings() { clearTimeout(settingsTimer); settingsTimer = setTimeout(() => api.saveSettings(S.settings).catch(() => {}), 400); }

function modal({ title, text = '', input = false, ok = 'OK', cancel = 'Abbrechen', value = '' }) {
  return new Promise((resolve) => {
    const back = document.createElement('div');
    back.className = 'modal-backdrop';
    back.innerHTML = `<div class="modal card"><div class="modal-head"><img src="../assets/logo.svg" class="modal-logo" alt=""><div><div class="modal-title"></div><div class="muted"></div></div></div>
      ${input ? '<input class="mi">' : ''}<div class="modal-foot">${cancel ? `<button class="pill-btn ghost" data-r="0">${cancel}</button>` : '<span></span>'}<button class="pill-btn" data-r="1">${ok}</button></div></div>`;
    back.querySelector('.modal-title').textContent = title;
    back.querySelector('.muted').textContent = text;
    const inp = back.querySelector('.mi');
    if (inp) inp.value = value;
    const done = (v) => { back.remove(); resolve(v); };
    back.addEventListener('click', (e) => { const r = e.target.closest('[data-r]'); if (r) done(r.dataset.r === '1' ? (input ? inp.value : true) : (input ? null : false)); });
    back.addEventListener('keydown', (e) => { if (e.key === 'Enter') done(input ? inp.value : true); if (e.key === 'Escape') done(input ? null : false); e.stopPropagation(); });
    document.body.append(back);
    (inp || back.querySelector('[data-r="1"]')).focus();
  });
}

// ------------------------------------------------------------ Autosave-Anzeige
function refreshSync() {
  const d = S.active;
  const el = $('#sync');
  let state = 'idle', text = 'Bereit';
  if (d) {
    if (!d.path) { state = 'pending'; text = 'Neu · Strg+S zum Speichern'; }
    else if (d.readOnly) { state = 'idle'; text = 'Nur lesen'; }
    else if (d.saving) { state = 'saving'; text = 'Speichert…'; }
    else if (d.error) { state = 'error'; text = 'Speichern fehlgeschlagen'; }
    else if (!S.settings.autosave) { state = d.dirty ? 'pending' : 'idle'; text = d.dirty ? 'Nicht gespeichert · Autosave aus' : 'Autosave aus'; }
    else if (d.dirty) { state = 'pending'; text = 'Änderungen…'; }
    else { state = 'saved'; text = d.lastSaved ? `Gespeichert · ${fmtTime(d.lastSaved)}` : 'Alles gespeichert'; }
  }
  el.dataset.state = state;
  $('#syncText').textContent = text;
  renderTabs();
}

// ------------------------------------------------------------ Dokumente & Tabs
function createDocView(model) {
  const wrap = document.createElement('div');
  wrap.className = 'docwrap';
  const paper = document.createElement('div');
  paper.className = 'paper';
  const body = document.createElement('div');
  body.className = 'doc-body';
  body.contentEditable = 'true';
  body.spellcheck = S.settings.spell;
  paper.append(body);
  wrap.append(paper);
  $('#viewer').append(wrap);
  const pg = model.pageSetup();
  paper.style.width = `${pg.w / 15}px`;
  paper.style.minHeight = `${pg.h / 15}px`;
  paper.style.padding = `${pg.top / 15}px ${pg.right / 15}px ${pg.bottom / 15}px ${pg.left / 15}px`;
  return { wrap, paper, body, page: pg };
}

async function loadHeaderFooter(d) {
  // Kopf-/Fußzeile (Standard) nur anzeigen – sie bleiben in der Datei unverändert
  try {
    const sect = d.page.sect;
    for (const kind of ['header', 'footer']) {
      const ref = kids(sect, `${kind}Reference`).find((r) => (attr(r, 'type') || 'default') === 'default');
      if (!ref) continue;
      const rel = d.model.rels.get(ref.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id'));
      if (!rel) continue;
      const x = await d.model.readPart(d.model.dir + rel.target);
      const text = x ? [...x.getElementsByTagNameNS(W, 'p')].map((p) => [...p.getElementsByTagNameNS(W, 't')].map((t) => t.textContent).join('')).filter(Boolean).join('  ·  ') : '';
      if (!text) continue;
      const el = document.createElement('div');
      el.className = 'hf';
      el.textContent = text;
      el.style.padding = `0 ${d.page.right / 15}px 0 ${d.page.left / 15}px`;
      if (kind === 'header') el.style.top = `${Math.max(8, d.page.header / 15)}px`; else el.style.bottom = `${Math.max(8, d.page.footer / 15)}px`;
      d.paper.append(el);
    }
  } catch { /* Kopfzeile ist nur Beiwerk */ }
}

async function openPath(p) {
  if (!p) return;
  const open = S.docs.find((d) => d.path === p);
  if (open) return activate(open);
  if (/\.doc$/i.test(p)) return toast('Das alte Word-Format (.doc) wird nicht unterstützt. Bitte in Word als .docx speichern.', 'warn');
  let file;
  try { file = await api.readFile(p); } catch (e) { return toast(`Datei konnte nicht gelesen werden: ${e.message}`, 'err'); }
  let model;
  try { model = await DocxModel.load(file.data); } catch (e) {
    const magic = String.fromCharCode(...file.data.slice(0, 4));
    if (magic.startsWith('ÐÏ')) return toast('Diese Datei ist passwortgeschützt oder im alten .doc-Format – Solarit kann sie nicht öffnen.', 'warn');
    return toast(`Keine gültige Word-Datei: ${e.message}`, 'err');
  }
  await addDoc({ path: p, name: file.name, model, readOnly: !file.writable });
  if (!file.writable) toast('Datei ist schreibgeschützt – Änderungen über „Speichern unter…“ sichern.', 'warn');
}

async function newDocument() {
  const model = await DocxModel.blank();
  S.newCounter++;
  // Fester Speicherort: Dokument sofort dort anlegen -> Autosave ab der ersten Sekunde
  const dir = await usableSaveDir();
  if (dir) {
    const path = await api.uniquePath(dir, 'Neues Dokument.docx');
    try {
      await api.writeFile(path, await model.save());
      const d = await addDoc({ path, name: path.split(/[\\/]/).pop(), model });
      d.backupPromise = Promise.resolve(); // neue Datei: keine Sicherung des „Originals“ nötig
      d.lastSaved = new Date();
      refreshSync();
    } catch (e) {
      toast(`Konnte nicht im Speicherort anlegen: ${e.message}`, 'err');
      await addDoc({ path: null, name: `Dokument ${S.newCounter}.docx`, model, isNew: true });
    }
  } else {
    await addDoc({ path: null, name: `Dokument ${S.newCounter}.docx`, model, isNew: true });
  }
  S.active.editor.setCaret(S.active.body.querySelector('.p'), 0);
  S.active.body.focus();
}

/** Fester Speicherort, falls gesetzt und beschreibbar */
async function usableSaveDir() {
  const dir = S.settings.saveDir;
  if (!dir) return null;
  if (await api.dirOk(dir)) return dir;
  toast(`Der feste Speicherort ist nicht erreichbar: ${dir}`, 'warn');
  return null;
}

function updateSaveDirLabel() {
  const dir = S.settings.saveDir;
  const l = $('#saveDirLabel');
  l.textContent = dir || 'Nicht festgelegt – neue Dokumente fragen beim ersten Speichern';
  l.title = dir || '';
  l.classList.toggle('set', !!dir);
  $('#clearSaveDir').hidden = !dir;
}
async function chooseSaveDir() {
  const dir = await api.chooseFolder(S.settings.saveDir);
  if (!dir) return;
  if (!(await api.dirOk(dir))) return toast('In diesen Ordner kann Solarit nicht schreiben.', 'err');
  S.settings.saveDir = dir;
  persistSettings();
  updateSaveDirLabel();
  toast(`Neue Dokumente werden jetzt in ${dir} gespeichert`);
}

async function addDoc({ path, name, model, readOnly = false, isNew = false }) {
  const view = createDocView(model);
  const d = { id: uid(), path, name, model, ...view, readOnly, isNew, dirty: !!isNew, dirtySince: 0, saving: false, error: false, saveTimer: 0, lastSaved: null, backupPromise: null, zoom: S.settings.zoom || 1, scroll: 0 };
  d.editor = new Editor(model, view.body, {
    onChange: () => { markDirty(d); scheduleStats(d); },
    onSelection: () => { if (d === S.active) updateFormatState(); },
  });
  if (readOnly) d.editor.setReadOnly(true);
  S.docs.push(d);
  if (path) addRecent(path);
  loadHeaderFooter(d);
  await activate(d);
  // neu geöffnete Dokumente oben beginnen (Bilder laden nach und könnten sonst verschieben)
  $('#viewer').scrollTop = 0;
  requestAnimationFrame(() => { if (S.active === d) $('#viewer').scrollTop = 0; });
  toast(`${name} geöffnet`);
  persistSession();
  return d;
}

async function activate(d) {
  if (S.active === d) return;
  if (S.active) { S.active.scroll = $('#viewer').scrollTop; S.active.wrap.hidden = true; }
  S.active = d;
  for (const x of S.docs) x.wrap.hidden = x !== d;
  document.body.classList.add('has-doc');
  applyZoom();
  $('#viewer').scrollTop = d.scroll || 0;
  setReadMode(S.readMode || d.readOnly, true);
  api.setTitle(`${d.name} – Solarit`);
  refreshSync();
  updateStats(d);
  buildOutline();
  closeSearch();
  updateFormatState();
  persistSession();
}

async function closeDoc(d) {
  if (!d) return;
  if (d.saving) await d.savingPromise;
  if (d.dirty && !d.readOnly) {
    if (d.path && S.settings.autosave) await save(d);
    else {
      await activate(d);
      const ok = await modal({ title: 'Änderungen speichern?', text: `${d.name} hat ungespeicherte Änderungen.`, ok: 'Speichern', cancel: 'Verwerfen' });
      if (ok && !(await save(d, { manual: true }))) return;
    }
  }
  clearTimeout(d.saveTimer);
  d.wrap.remove();
  const i = S.docs.indexOf(d);
  S.docs.splice(i, 1);
  if (S.active === d) {
    S.active = null;
    const next = S.docs[Math.min(i, S.docs.length - 1)];
    if (next) await activate(next);
    else { document.body.classList.remove('has-doc'); api.setTitle('Solarit'); refreshSync(); renderRecent(); $('#outline').hidden = true; }
  }
  persistSession();
  renderTabs();
}

function renderTabs() {
  const host = $('#tabs');
  host.innerHTML = '';
  for (const d of S.docs) {
    const t = document.createElement('div');
    t.className = `tab${d === S.active ? ' active' : ''}${d.dirty ? ' dirty' : ''}`;
    t.title = d.path || 'Neues Dokument (noch nicht gespeichert)';
    t.innerHTML = '<span class="tab-dot"></span><span class="tab-name"></span><button class="tab-x" data-tip="Schließen  Strg+W">×</button>';
    t.querySelector('.tab-name').textContent = d.name;
    t.addEventListener('mousedown', (e) => { if (e.button === 1) { e.preventDefault(); closeDoc(d); } });
    t.addEventListener('click', (e) => { if (e.target.closest('.tab-x')) closeDoc(d); else activate(d); });
    host.append(t);
  }
  const add = document.createElement('button');
  add.className = 'tab-add';
  add.textContent = '+';
  add.dataset.tip = 'Neues Dokument  Strg+N';
  add.onclick = () => newDocument();
  host.append(add);
}

function persistSession() {
  S.settings.session = { paths: S.docs.filter((d) => d.path).map((d) => d.path), active: S.active?.path || null };
  persistSettings();
}
function addRecent(p) {
  S.settings.recent = [{ path: p, name: p.split(/[\\/]/).pop(), t: Date.now() }, ...S.settings.recent.filter((r) => r.path !== p)].slice(0, 8);
  persistSettings();
}
async function renderRecent() {
  const list = $('#recentList');
  list.innerHTML = '';
  const items = [];
  for (const r of S.settings.recent) if (await api.exists(r.path)) items.push(r);
  $('#recent').hidden = !items.length;
  for (const r of items) {
    const b = document.createElement('button');
    b.className = 'recent-item';
    b.innerHTML = '<div class="recent-icon">DOCX</div><div class="recent-meta"><div class="recent-name"></div><div class="recent-path"></div></div><div class="recent-time"></div>';
    b.querySelector('.recent-name').textContent = r.name;
    b.querySelector('.recent-path').textContent = r.path.replace(/[\\/][^\\/]*$/, '');
    b.querySelector('.recent-time').textContent = new Date(r.t).toLocaleDateString('de-DE');
    b.onclick = () => openPath(r.path);
    list.append(b);
  }
}

// ------------------------------------------------------------ Autosave
function markDirty(d) {
  d.dirty = true;
  d.error = false;
  if (!d.dirtySince) d.dirtySince = Date.now();
  if (d.path && !d.readOnly && S.settings.backup && !d.backupPromise) d.backupPromise = api.backupFile(d.path).catch(() => null);
  clearTimeout(d.saveTimer);
  if (d.path && !d.readOnly && S.settings.autosave) d.saveTimer = setTimeout(() => save(d), S.settings.delay * 1000);
  if (d === S.active) refreshSync();
}
// Sicherheitsnetz bei Dauertippen: spätestens alle 20 s
setInterval(() => {
  for (const d of S.docs) if (d.dirty && d.path && !d.readOnly && !d.saving && S.settings.autosave && Date.now() - d.dirtySince > 20000) save(d);
}, 2000);

async function save(d, { manual = false } = {}) {
  if (!d) return false;
  clearTimeout(d.saveTimer);
  if (!d.path) return manual ? saveAs(d) : false;
  if (d.readOnly) { if (manual) return saveAs(d); return false; }
  if (!d.dirty && !manual) return true;
  if (d.saving) { d.saveAgain = true; return d.savingPromise; }
  d.saving = true;
  if (d === S.active) refreshSync();
  const since = d.dirtySince;
  d.dirty = false; d.dirtySince = 0;
  d.savingPromise = (async () => {
    let bytes, ok = false;
    try {
      if (d.backupPromise) await d.backupPromise;
      bytes = await d.model.save();
      await api.writeFile(d.path, bytes);
      d.lastSaved = new Date();
      d.error = false;
      if (manual) toast('Gespeichert ☀');
      ok = true;
    } catch (e) {
      d.dirty = true; d.dirtySince = since || Date.now(); d.error = true;
      if (bytes && !d.rescued) {
        try { const r = await api.rescueFile(d.path, bytes); d.rescued = true; toast(`Datei gesperrt (in Word geöffnet?) – Kopie gesichert: ${r}`, 'warn'); } catch { /* */ }
      }
      if (manual) toast(`Speichern fehlgeschlagen: ${e.message}`, 'err');
      if (S.settings.autosave) d.saveTimer = setTimeout(() => save(d), 5000);
    }
    d.saving = false;
    if (d.saveAgain) { d.saveAgain = false; if (d.dirty) save(d); }
    if (d === S.active) refreshSync();
    return ok;
  })();
  return d.savingPromise;
}

async function saveAs(d = S.active) {
  if (!d) return false;
  const target = await api.saveDialog(d.path || d.name, 'docx', S.settings.saveDir || null);
  if (!target) return false;
  try {
    const bytes = await d.model.save();
    await api.writeFile(target, bytes);
  } catch (e) { toast(`Speichern fehlgeschlagen: ${e.message}`, 'err'); return false; }
  adoptPath(d, target);
  toast(`Gespeichert als ${d.name}`);
  return true;
}
/** Dokument gehört ab jetzt zu dieser Datei (nach „Speichern unter“) */
function adoptPath(d, target) {
  clearTimeout(d.saveTimer);
  Object.assign(d, { path: target, name: target.split(/[\\/]/).pop(), readOnly: false, isNew: false, dirty: false, dirtySince: 0, lastSaved: new Date(), backupPromise: Promise.resolve(), error: false });
  d.editor.setReadOnly(S.readMode);
  addRecent(target);
  if (d === S.active) api.setTitle(`${d.name} – Solarit`);
  refreshSync();
  renderTabs();
  persistSession();
}

// ------------------------------------------------------------ Format-Zustand im Menüband
function updateFormatState() {
  const d = S.active;
  if (!d || S.readMode) return;
  const ed = d.editor;
  for (const [cmd, key] of [['bold', 'b'], ['italic', 'i'], ['underline', 'u'], ['strike', 'strike']]) {
    document.querySelector(`[data-cmd="${cmd}"]`).classList.toggle('on', !!ed.propAtSelection(key));
  }
  const sz = ed.propAtSelection('sz') || 22;
  if (document.activeElement !== $('#sizeInput')) $('#sizeInput').value = String(sz / 2).replace('.', ',');
  const name = ed.currentStyleName().toLowerCase();
  const sel = $('#styleSelect');
  sel.value = [...sel.options].some((o) => o.value.toLowerCase() === name) ? [...sel.options].find((o) => o.value.toLowerCase() === name).value : '';
  const sel2 = ed.selection();
  if (sel2) {
    const pp = d.model.pProps(ed.xmlP(sel2.a.pEl));
    const jc = { center: 'alignCenter', right: 'alignRight', end: 'alignRight', both: 'alignJustify', distribute: 'alignJustify' }[pp.jc] || 'alignLeft';
    document.querySelectorAll('.rb.al').forEach((b) => b.classList.toggle('on', b.dataset.cmd === jc));
  }
}

// ------------------------------------------------------------ Statistik & Gliederung
let statsTimer = 0;
function scheduleStats(d) { clearTimeout(statsTimer); statsTimer = setTimeout(() => { updateStats(d); buildOutline(); }, 600); }
function updateStats(d) {
  if (!d || d !== S.active) return;
  const text = d.editor.plainText();
  const words = (text.match(/[\p{L}\p{N}]+(?:[-'’][\p{L}\p{N}]+)*/gu) || []).length;
  const contentH = (d.page.h - d.page.top - d.page.bottom) / 15;
  const pages = Math.max(1, Math.ceil(d.body.scrollHeight / contentH));
  $('#stPages').textContent = `Seite${pages === 1 ? '' : 'n'}: ca. ${pages}`;
  $('#stWords').textContent = `${words.toLocaleString('de-DE')} Wörter`;
  $('#stChars').textContent = `${text.replace(/\n/g, '').length.toLocaleString('de-DE')} Zeichen`;
  $('#stMode').textContent = S.readMode || d.readOnly ? 'Lesemodus' : 'Bearbeiten';
}
function buildOutline() {
  const d = S.active;
  const list = $('#outlineList');
  if ($('#outline').hidden || !d) return;
  list.innerHTML = '';
  const hs = [...d.body.querySelectorAll('.p.heading')];
  if (!hs.length) { list.innerHTML = '<div class="empty">Keine Überschriften im Dokument.</div>'; return; }
  for (const h of hs) {
    const b = document.createElement('button');
    b.className = `h${Math.min(3, +h.dataset.h || 1)}`;
    b.textContent = h.textContent.trim() || '(leer)';
    b.onclick = () => { h.scrollIntoView({ block: 'start', behavior: 'smooth' }); h.classList.remove('flash'); void h.offsetWidth; h.classList.add('flash'); };
    list.append(b);
  }
}

// ------------------------------------------------------------ Zoom & Modus
function applyZoom() {
  const d = S.active;
  if (!d) return;
  d.paper.style.zoom = d.zoom;
  $('#zoomLabel').textContent = `${Math.round(d.zoom * 100)}%`;
}
function setZoom(z) { const d = S.active; if (!d) return; d.zoom = clamp(Math.round(z * 100) / 100, 0.4, 3); S.settings.zoom = d.zoom; persistSettings(); applyZoom(); }

function setReadMode(on, silent) {
  const d = S.active;
  S.readMode = !!on && !(d && d.readOnly && !on);
  document.body.classList.toggle('read-mode', !!on);
  document.querySelector('[data-cmd="read"]').classList.toggle('on', !!on);
  if (d) d.editor.setReadOnly(!!on || d.readOnly);
  if (!silent) toast(on ? 'Lesemodus – Dokument ist geschützt' : 'Bearbeiten aktiviert');
  if (d) updateStats(d);
}

// ------------------------------------------------------------ Suche
const search = { term: '', ranges: [], idx: -1 };
function openSearch() {
  if (!S.active) return;
  $('#searchbar').hidden = false;
  const sel = window.getSelection().toString().trim();
  if (sel && sel.length < 80) $('#searchInput').value = sel;
  $('#searchInput').focus(); $('#searchInput').select();
  runSearch($('#searchInput').value);
}
function closeSearch() {
  $('#searchbar').hidden = true;
  CSS.highlights?.delete('solarit-search'); CSS.highlights?.delete('solarit-current');
  search.ranges = []; search.idx = -1;
}
function runSearch(term) {
  search.term = term.trim();
  search.ranges = []; search.idx = -1;
  CSS.highlights.delete('solarit-search'); CSS.highlights.delete('solarit-current');
  const d = S.active;
  if (!d || !search.term) { $('#searchCount').textContent = ''; return; }
  const q = search.term.toLocaleLowerCase('de');
  for (const p of d.body.querySelectorAll('.p')) {
    const nodes = [];
    let text = '';
    const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT, { acceptNode: (n) => (n.parentElement.closest('.t, .fld') ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_REJECT) });
    for (let n = w.nextNode(); n; n = w.nextNode()) { nodes.push([n, text.length]); text += n.data; }
    const low = text.toLocaleLowerCase('de');
    let k = low.indexOf(q);
    while (k !== -1) {
      const at = (pos) => { for (let i = nodes.length - 1; i >= 0; i--) if (nodes[i][1] <= pos) return [nodes[i][0], pos - nodes[i][1]]; return null; };
      const s = at(k), e = at(k + q.length - 1);
      if (s && e) { const r = new Range(); r.setStart(s[0], s[1]); r.setEnd(e[0], e[1] + 1); search.ranges.push(r); }
      k = low.indexOf(q, k + q.length);
    }
  }
  CSS.highlights.set('solarit-search', new Highlight(...search.ranges));
  showHit(0);
}
function showHit(i) {
  const n = search.ranges.length;
  if (!n) { $('#searchCount').textContent = search.term ? '0 Treffer' : ''; return; }
  search.idx = (i + n) % n;
  const r = search.ranges[search.idx];
  CSS.highlights.set('solarit-current', new Highlight(r));
  $('#searchCount').textContent = `${search.idx + 1} / ${n}`;
  const v = $('#viewer'), rect = r.getBoundingClientRect(), vr = v.getBoundingClientRect();
  if (rect.top < vr.top + 40 || rect.bottom > vr.bottom - 40) v.scrollTop += rect.top - vr.top - v.clientHeight / 3;
}

// ------------------------------------------------------------ Farbpaletten
const TEXT_COLORS = ['#000000', '#404040', '#7F7F7F', '#C00000', '#FF0000', '#FF6A00', '#FFC000', '#92D050', '#00B050', '#00B0F0', '#0070C0', '#002060', '#7030A0', '#C2410C', '#9A3412', '#B45309', '#EC4899', '#FFFFFF'];
const MARKERS = [['yellow', '#fff200'], ['green', '#00ff00'], ['cyan', '#00ffff'], ['magenta', '#ff00ff'], ['red', '#ff0000'], ['blue', '#0000ff'], ['lightGray', '#c0c0c0'], ['darkYellow', '#808000'], ['darkGreen', '#008000'], ['darkCyan', '#008080'], ['darkMagenta', '#800080'], ['darkRed', '#800000']];
let lastColor = '#C00000', lastMarker = 'yellow';
function openPalette(kind, anchor) {
  const pal = $('#palette');
  pal.innerHTML = '';
  const list = kind === 'color' ? TEXT_COLORS.map((c) => [c, c]) : MARKERS;
  for (const [val, css] of list) {
    const b = document.createElement('button');
    b.style.setProperty('--c', css);
    b.onclick = () => { pal.hidden = true; applyColor(kind, val); };
    pal.append(b);
  }
  const none = document.createElement('button');
  none.className = 'none';
  none.textContent = kind === 'color' ? 'Automatisch' : 'Kein Textmarker';
  none.onclick = () => { pal.hidden = true; applyColor(kind, null); };
  pal.append(none);
  pal.hidden = false;
  const r = anchor.getBoundingClientRect();
  pal.style.top = `${r.bottom + 8}px`;
  pal.style.left = `${clamp(r.left - 60, 8, window.innerWidth - 220)}px`;
}
function applyColor(kind, val) {
  const ed = S.active?.editor; if (!ed) return;
  if (kind === 'color') { ed.setRunProp('color', val); if (val) { lastColor = val; $('#colorBtn').style.setProperty('--c', val); } }
  else { ed.setRunProp('highlight', val); if (val) { lastMarker = val; $('#markerBtn').style.setProperty('--c', MARKERS.find((m) => m[0] === val)[1]); } }
}

// ------------------------------------------------------------ Export, Drucken, Info
async function standaloneHtml(d) {
  const clone = d.body.cloneNode(true);
  clone.removeAttribute('contenteditable');
  clone.querySelectorAll('[contenteditable]').forEach((e) => e.removeAttribute('contenteditable'));
  for (const img of clone.querySelectorAll('img')) {
    if (!img.src.startsWith('blob:')) continue;
    const blob = await (await fetch(img.src)).blob();
    img.src = await new Promise((res) => { const fr = new FileReader(); fr.onload = () => res(fr.result); fr.readAsDataURL(blob); });
  }
  const pg = d.page;
  const css = `@page { size: ${pg.w / 15}px ${pg.h / 15}px; margin: ${pg.top / 15}px ${pg.right / 15}px ${pg.bottom / 15}px ${pg.left / 15}px; }
    html, body { margin: 0; background: #fff; color: #000; }
    .p { white-space: pre-wrap; word-wrap: break-word; min-height: 1em; } .t, .fld { white-space: pre-wrap; }
    .tab { display: inline-block; width: 36px; } .num { display: inline-block; min-width: 1.6em; text-indent: 0; }
    .link { color: #0b57d0; text-decoration: underline; } img.img { max-width: 100%; height: auto; } img.floating { display: block; margin: 6px auto; }
    table.tbl { border-collapse: collapse; margin: 4px 0 10px; } table.tbl td { padding: 2px 6px; vertical-align: top; } table.tbl.grid td { border: 1px solid #8c8c8c; }
    .pbr { display: block; break-after: page; height: 0; } .pb-before { break-before: page; } br.ph { display: none; }`;
  return `<!doctype html><html lang="de"><head><meta charset="utf-8"><title>${escapeHtml(d.name)}</title><style>${css}</style></head><body>${clone.innerHTML}</body></html>`;
}
const escapeHtml = (s) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

async function exportPdf() {
  const d = S.active; if (!d) return;
  const target = await api.saveDialog(d.name.replace(/\.\w+$/, '.pdf'), 'pdf', S.settings.saveDir || null);
  if (!target) return;
  try { await api.pdfHtml(await standaloneHtml(d), target, { w: d.page.w, h: d.page.h }); toast('PDF gespeichert ☀'); } catch (e) { toast(`PDF-Export fehlgeschlagen: ${e.message}`, 'err'); }
}
async function printDoc() {
  const d = S.active; if (!d) return;
  try { const r = await api.printHtml(await standaloneHtml(d)); if (!r.ok && r.reason && r.reason !== 'cancelled') toast(`Drucken fehlgeschlagen: ${r.reason}`, 'err'); } catch (e) { toast(`Drucken fehlgeschlagen: ${e.message}`, 'err'); }
}
async function exportText() {
  const d = S.active; if (!d) return;
  const target = await api.saveDialog(d.name.replace(/\.\w+$/, '.txt'), 'txt', S.settings.saveDir || null);
  if (!target) return;
  await api.writeFile(target, new TextEncoder().encode(d.editor.plainText()));
  toast('Text gespeichert');
}
async function docInfo() {
  const d = S.active; if (!d) return;
  const text = d.editor.plainText();
  const words = (text.match(/[\p{L}\p{N}]+/gu) || []).length;
  const lines = [
    d.path || 'Noch nicht gespeichert',
    '',
    `Wörter: ${words.toLocaleString('de-DE')}`,
    `Zeichen (mit Leerzeichen): ${text.replace(/\n/g, '').length.toLocaleString('de-DE')}`,
    `Absätze: ${d.body.querySelectorAll('.p').length}`,
    `Tabellen: ${d.body.querySelectorAll('table.tbl').length} · Bilder: ${d.body.querySelectorAll('img.img').length}`,
    `Überschriften: ${d.body.querySelectorAll('.p.heading').length}`,
    `Seitenformat: ${Math.round(d.page.w / 56.7)} × ${Math.round(d.page.h / 56.7)} mm`,
  ];
  await modal({ title: `Dokument-Info · ${d.name}`, text: lines.join('\n'), ok: 'Schließen', cancel: '' });
}

function openMenu() {
  closeMenu();
  const items = [
    ['pdf', 'Als PDF exportieren…', exportPdf], ['print', 'Drucken…  Strg+P', printDoc], ['text', 'Als Text (.txt) speichern…', exportText],
    'hr', ['info', 'Dokument-Info', docInfo], ['save', 'Backup-Ordner öffnen', () => api.openBackups()],
  ];
  const m = document.createElement('div');
  m.className = 'menu'; m.id = 'menu';
  for (const it of items) {
    if (it === 'hr') { m.append(document.createElement('hr')); continue; }
    const b = document.createElement('button');
    b.innerHTML = `${icon(it[0])}<span></span>`;
    b.querySelector('span').textContent = it[1];
    b.onclick = (e) => { e.stopPropagation(); closeMenu(); it[2](); };
    m.append(b);
  }
  document.body.append(m);
  const r = $('#moreBtn').getBoundingClientRect();
  m.style.top = `${r.bottom + 10}px`;
  m.style.left = `${clamp(r.right - m.offsetWidth, 8, window.innerWidth - m.offsetWidth - 8)}px`;
  setTimeout(() => document.addEventListener('click', closeMenu, { once: true }), 0);
}
function closeMenu() { $('#menu')?.remove(); }

// ------------------------------------------------------------ Einstellungen & Theme
function applyTheme() {
  document.body.dataset.theme = S.settings.theme === 'dawn' ? 'dawn' : 'space';
  $('#themeBtn').innerHTML = icon(S.settings.theme === 'dawn' ? 'moon' : 'sun');
}
function applyAnim() {
  const on = S.settings.anim && document.hasFocus() && !window.matchMedia('(prefers-reduced-motion: reduce)').matches;
  document.body.classList.toggle('animate', on);
}
window.addEventListener('focus', applyAnim);
window.addEventListener('blur', applyAnim);

function openSettings() {
  const s = S.settings;
  $('#optAutosave').checked = s.autosave; $('#optDelay').value = s.delay; $('#optDelayLabel').textContent = `${s.delay}s`;
  $('#optBackup').checked = s.backup; $('#optSpell').checked = s.spell; $('#optAnim').checked = s.anim; $('#optAgent').checked = s.agentBridge !== false;
  updateSaveDirLabel();
  $('#settings').hidden = false;
}
$('#optAutosave').onchange = (e) => { S.settings.autosave = e.target.checked; persistSettings(); if (S.settings.autosave) S.docs.forEach((d) => d.dirty && d.path && save(d)); refreshSync(); };
$('#optDelay').oninput = (e) => { S.settings.delay = +e.target.value; $('#optDelayLabel').textContent = `${S.settings.delay}s`; persistSettings(); };
$('#optBackup').onchange = (e) => { S.settings.backup = e.target.checked; persistSettings(); };
$('#optSpell').onchange = (e) => { S.settings.spell = e.target.checked; S.docs.forEach((d) => { d.body.spellcheck = S.settings.spell; }); persistSettings(); };
$('#optAgent').onchange = async (e) => { S.settings.agentBridge = e.target.checked; persistSettings(); await api.agentBridge(e.target.checked); };
$('#optAnim').onchange = (e) => { S.settings.anim = e.target.checked; applyAnim(); persistSettings(); };
$('#settings').addEventListener('click', (e) => { if (e.target.id === 'settings') $('#settings').hidden = true; });

// ------------------------------------------------------------ Updates
const U = { info: null, phase: 'idle' }; // idle | available | downloading | ready
function showUpdate(info) {
  U.info = info;
  if (U.phase === 'downloading' || U.phase === 'ready') return;
  U.phase = 'available';
  $('#updateTitle').textContent = `Solarit ${info.latest} ist da ☀`;
  $('#updateSub').textContent = `Du hast ${info.current}${info.size ? ` · ${(info.size / 1048576).toFixed(0)} MB` : ''}`;
  $('#updateNotes').textContent = (info.notes || '').trim().slice(0, 600);
  $('#updateBar').hidden = true;
  $('#updateBtn').textContent = info.canAutoUpdate ? 'Jetzt aktualisieren' : 'Download-Seite öffnen';
  $('#updateBtn').disabled = false;
  $('#updateCard').hidden = false;
  $('#updateState').textContent = `Version ${info.latest} verfügbar`;
}
async function startUpdate() {
  if (U.phase === 'ready') {
    $('#updateBtn').disabled = true;
    $('#updateBtn').textContent = 'Startet neu…';
    for (const d of S.docs) { if (d.saving) await d.savingPromise; if (d.dirty && d.path && !d.readOnly) await save(d); }
    try { await api.installUpdate(); } catch (e) { toast(e.message, 'err'); $('#updateBtn').disabled = false; }
    return;
  }
  if (U.phase !== 'available') return;
  if (!U.info.canAutoUpdate) { if (U.info.page) api.openExternal(U.info.page); return; }
  U.phase = 'downloading';
  $('#updateBar').hidden = false;
  $('#updateFill').style.width = '0%';
  $('#updateBtn').disabled = true;
  $('#updateBtn').textContent = 'Lädt…';
  try {
    await api.downloadUpdate();
    U.phase = 'ready';
    $('#updateFill').style.width = '100%';
    $('#updateBtn').disabled = false;
    $('#updateBtn').textContent = 'Neu starten & installieren';
    $('#updateSub').textContent = 'Bereit – deine Dokumente werden vorher gespeichert';
  } catch (e) {
    U.phase = 'available';
    $('#updateBtn').disabled = false;
    $('#updateBtn').textContent = 'Erneut versuchen';
    toast(`Update-Download fehlgeschlagen: ${e.message}`, 'err');
  }
}
api.onUpdateStatus((s) => {
  if (s.type === 'progress') {
    $('#updateFill').style.width = `${Math.round(s.progress * 100)}%`;
    $('#updateBtn').textContent = `Lädt… ${Math.round(s.progress * 100)}%`;
  } else if (s.type === 'checked') {
    $('#updateCheckBtn').disabled = false;
    if (s.available) showUpdate(s);
    else {
      $('#updateState').textContent = s.error ? s.error : `Du hast die neueste Version (${s.current})`;
      if (s.manual) toast(s.error ? s.error : 'Solarit ist auf dem neuesten Stand ☀');
    }
  } else if (s.type === 'error') {
    $('#updateCheckBtn').disabled = false;
    $('#updateState').textContent = 'Prüfung fehlgeschlagen';
    if (s.manual) toast(`Update-Prüfung fehlgeschlagen: ${s.message}`, 'err');
  }
});

// ------------------------------------------------------------ Befehle
const SIZES =[8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 28, 32, 36, 40, 48, 60, 72];
function stepSize(dir) {
  const ed = S.active?.editor; if (!ed) return;
  const cur = (ed.propAtSelection('sz') || 22) / 2;
  const next = dir > 0 ? SIZES.find((s) => s > cur) || cur + 4 : [...SIZES].reverse().find((s) => s < cur) || Math.max(1, cur - 1);
  ed.setRunProp('sz', next * 2);
  updateFormatState();
}
const ed = () => S.active?.editor;
const CMD = {
  open: async () => { for (const p of (await api.openDialog()) || []) await openPath(p); },
  newDoc: newDocument,
  save: () => save(S.active, { manual: true }),
  saveAs: () => saveAs(),
  undo: () => ed()?.undo(), redo: () => ed()?.redo(),
  bold: () => { ed()?.toggle('b'); updateFormatState(); },
  italic: () => { ed()?.toggle('i'); updateFormatState(); },
  underline: () => { ed()?.toggle('u'); updateFormatState(); },
  strike: () => { ed()?.toggle('strike'); updateFormatState(); },
  sizeUp: () => stepSize(1), sizeDown: () => stepSize(-1),
  color: () => openPalette('color', $('#colorBtn')),
  marker: () => openPalette('marker', $('#markerBtn')),
  alignLeft: () => ed()?.setAlign('left'), alignCenter: () => ed()?.setAlign('center'),
  alignRight: () => ed()?.setAlign('right'), alignJustify: () => ed()?.setAlign('both'),
  zoomIn: () => setZoom((S.active?.zoom || 1) * 1.1), zoomOut: () => setZoom((S.active?.zoom || 1) / 1.1), zoomReset: () => setZoom(1),
  search: () => ($('#searchbar').hidden ? openSearch() : closeSearch()),
  searchNext: () => showHit(search.idx + 1), searchPrev: () => showHit(search.idx - 1), searchClose: closeSearch,
  outline: () => { $('#outline').hidden = !$('#outline').hidden; S.settings.outline = !$('#outline').hidden; document.querySelector('[data-cmd="outline"]').classList.toggle('on', S.settings.outline); persistSettings(); buildOutline(); },
  read: () => setReadMode(!S.readMode),
  more: openMenu,
  theme: () => { S.settings.theme = S.settings.theme === 'dawn' ? 'space' : 'dawn'; applyTheme(); persistSettings(); },
  settings: openSettings, settingsClose: () => { $('#settings').hidden = true; },
  chooseSaveDir,
  updateGo: startUpdate,
  updateDismiss: () => { $('#updateCard').hidden = true; },
  updateNotesLink: () => U.info?.page && api.openExternal(U.info.page),
  updateCheck: () => { $('#updateCheckBtn').disabled = true; $('#updateState').textContent = 'Suche…'; api.checkUpdate(); },
  clearSaveDir: () => { S.settings.saveDir = ''; persistSettings(); updateSaveDirLabel(); toast('Fester Speicherort entfernt'); },
  openBackups: () => api.openBackups(),
};

// Klicks im Menüband sollen die Textauswahl im Dokument nicht wegnehmen
$('#ribbon').addEventListener('mousedown', (e) => { if (e.target.closest('.rb, .zoom-label')) e.preventDefault(); });
$('#palette').addEventListener('mousedown', (e) => e.preventDefault());
document.addEventListener('click', (e) => {
  const b = e.target.closest('[data-cmd]');
  if (b && CMD[b.dataset.cmd]) { CMD[b.dataset.cmd](); return; }
  if (!e.target.closest('#palette, .swatch-btn')) $('#palette').hidden = true;
});
$('#styleSelect').addEventListener('change', (e) => { ed()?.setStyle(e.target.value); S.active?.body.focus(); buildOutline(); });
$('#sizeInput').addEventListener('keydown', (e) => {
  e.stopPropagation();
  if (e.key === 'Enter') {
    const v = parseFloat(e.target.value.replace(',', '.'));
    if (v > 0 && v <= 400) ed()?.setRunProp('sz', v * 2);
    S.active?.body.focus();
  }
});
$('#searchInput').addEventListener('input', (e) => runSearch(e.target.value));
$('#searchInput').addEventListener('keydown', (e) => {
  e.stopPropagation();
  if (e.key === 'Enter') showHit(search.idx + (e.shiftKey ? -1 : 1));
  if (e.key === 'Escape') { closeSearch(); S.active?.body.focus(); }
});

document.addEventListener('keydown', (e) => {
  const mod = e.ctrlKey || e.metaKey;
  if (!mod) { if (e.key === 'Escape') { closeMenu(); $('#palette').hidden = true; } return; }
  const k = e.key.toLowerCase();
  const inDoc = !!e.target.closest?.('.doc-body');
  const map = {
    o: CMD.open, n: CMD.newDoc, f: openSearch, p: printDoc, w: () => S.active && closeDoc(S.active),
    l: CMD.alignLeft, e: CMD.alignCenter, r: CMD.alignRight, j: CMD.alignJustify,
    '+': CMD.zoomIn, '=': CMD.zoomIn, '-': CMD.zoomOut, 0: CMD.zoomReset,
  };
  if (k === 's') { e.preventDefault(); return e.shiftKey ? CMD.saveAs() : CMD.save(); }
  if (e.key === 'Tab') { e.preventDefault(); const i = S.docs.indexOf(S.active); if (S.docs.length > 1) activate(S.docs[(i + (e.shiftKey ? -1 : 1) + S.docs.length) % S.docs.length]); return; }
  if (e.key === '<' || e.key === '>') { e.preventDefault(); stepSize(e.key === '>' ? 1 : -1); return; }
  // Strg+Z/Y außerhalb des Dokuments (im Dokument kommt es als historyUndo/Redo)
  if (!inDoc && (k === 'z' || k === 'y')) { e.preventDefault(); return k === 'y' || e.shiftKey ? CMD.redo() : CMD.undo(); }
  if (map[k]) { e.preventDefault(); map[k](); }
});

// Strg + Mausrad = Zoom
$('#viewer').addEventListener('wheel', (e) => { if (!e.ctrlKey || !S.active) return; e.preventDefault(); setZoom(S.active.zoom * (e.deltaY < 0 ? 1.08 : 1 / 1.08)); }, { passive: false });
// Links im Dokument mit Strg+Klick öffnen (wie in Word)
$('#viewer').addEventListener('click', (e) => {
  const a = e.target.closest('.link');
  if (a && a.dataset.href && (e.ctrlKey || S.readMode)) api.openExternal(a.dataset.href);
});

// Tooltips
const tip = $('#tooltip');
document.addEventListener('mouseover', (e) => {
  const t = e.target.closest('[data-tip]');
  if (!t) { tip.hidden = true; return; }
  tip.textContent = t.dataset.tip;
  tip.hidden = false;
  const r = t.getBoundingClientRect();
  tip.style.left = `${clamp(r.left + r.width / 2 - tip.offsetWidth / 2, 8, window.innerWidth - tip.offsetWidth - 8)}px`;
  tip.style.top = `${r.bottom + 8}px`;
});
document.addEventListener('mousedown', () => { tip.hidden = true; });

// Drag & Drop
let dragDepth = 0;
window.addEventListener('dragenter', (e) => { if ([...e.dataTransfer.types].includes('Files')) { dragDepth++; $('#drop').hidden = false; } });
window.addEventListener('dragleave', () => { if (--dragDepth <= 0) { dragDepth = 0; $('#drop').hidden = true; } });
window.addEventListener('dragover', (e) => e.preventDefault());
window.addEventListener('drop', async (e) => {
  e.preventDefault(); dragDepth = 0; $('#drop').hidden = true;
  const paths = [...e.dataTransfer.files].map((f) => api.pathForFile(f)).filter((p) => /\.(docx|docm|dotx|doc)$/i.test(p));
  if (!paths.length) return toast('Bitte Word-Dateien (.docx) ablegen.', 'warn');
  for (const p of paths) await openPath(p);
});

// Schließen: alles sichern
api.onBeforeClose(async () => {
  try {
    persistSession();
    for (const d of [...S.docs]) {
      if (d.saving) await d.savingPromise;
      if (!d.dirty || d.readOnly) continue;
      if (d.path && S.settings.autosave) await save(d);
      else {
        await activate(d);
        if (await modal({ title: 'Änderungen speichern?', text: `${d.name} hat ungespeicherte Änderungen.`, ok: 'Speichern', cancel: 'Verwerfen' })) await save(d, { manual: true });
      }
    }
    clearTimeout(settingsTimer);
    await api.saveSettings(S.settings);
  } finally { api.closeOk(); }
});
api.onOpenPath((p) => openPath(p));

// ------------------------------------------------------------ Start
(async () => {
  document.body.classList.add(`platform-${api.platform}`);
  if (api.platform === 'darwin') document.querySelectorAll('[data-tip]').forEach((el) => { el.dataset.tip = el.dataset.tip.replace(/Strg\+?/g, '⌘'); });
  hydrateIcons();
  const saved = await api.loadSettings();
  S.settings = { ...S.settings, ...saved };
  applyTheme();
  applyAnim();
  $('#colorBtn').style.setProperty('--c', lastColor);
  $('#markerBtn').style.setProperty('--c', '#fff200');
  if (S.settings.outline) { $('#outline').hidden = false; document.querySelector('[data-cmd="outline"]').classList.add('on'); }
  refreshSync();
  renderRecent();
  const info = await api.appInfo();
  $('#versionLabel').textContent = `Solarit ${info.version}${info.repo ? ` · github.com/${info.repo}` : ''}`;
  if (info.justUpdated) toast(`Solarit wurde auf ${info.version} aktualisiert ☀`);
  const sess = S.settings.session;
  if (sess?.paths?.length) {
    for (const p of sess.paths) if (await api.exists(p)) await openPath(p);
    const act = S.docs.find((d) => d.path === sess.active);
    if (act) await activate(act);
  }
  const pending = await api.getPendingFile();
  if (pending) openPath(pending);
})();

// Claude-Plugin
installAgent({
  S, toast, openPath, newDocument, save, closeDoc, activate, setReadMode, renderTabs, adoptPath, standaloneHtml,
  showSearch(term) { $('#searchbar').hidden = false; $('#searchInput').value = term; runSearch(term); },
});

window.__solaritApi = { openPath, newDocument, save, saveAs, closeDoc, activate, exportPdf, printDoc, docInfo, setReadMode, runSearch, setZoom, CMD };
void kid; void isW;
