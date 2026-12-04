// Solarit – Hauptprozess (Fenster, Dateizugriff, Autosave-Backend, Drucken/PDF, Updater)
const { app, BrowserWindow, ipcMain, dialog, shell, nativeTheme, Menu } = require('electron');
const IS_MAC = process.platform === 'darwin';
const path = require('path');
const fs = require('fs');
const fsp = fs.promises;

// Testläufe (SOLARIT_SCREENSHOT) bekommen ein eigenes Profil, damit sie eine laufende Instanz nicht stören
if (process.env.SOLARIT_SCREENSHOT) {
  app.setPath('userData', process.env.SOLARIT_PROFILE || path.join(app.getPath('temp'), 'solarit-test-profile'));
}

const USER = app.getPath('userData');

// ---------------------------------------------------------------- Startsicherheit
const STARTLOG = path.join(USER, 'startup.log');
function slog(msg) {
  try {
    fs.mkdirSync(USER, { recursive: true });
    fs.appendFileSync(STARTLOG, `${new Date().toISOString()} ${msg}\n`);
  } catch { /* egal */ }
}
try { if (fs.statSync(STARTLOG).size > 200000) fs.unlinkSync(STARTLOG); } catch { /* */ }
slog(`start v${app.getVersion()} ${process.platform}-${process.arch} exe=${process.execPath}`);

process.on('uncaughtException', (err) => {
  slog(`FEHLER ${err && err.stack}`);
  try { dialog.showErrorBox('Solarit – unerwarteter Fehler', `${err && err.message}\n\nDetails stehen in:\n${STARTLOG}`); } catch { /* */ }
});

const NOGPU_FLAG = path.join(USER, 'disable-gpu');
if (fs.existsSync(NOGPU_FLAG)) { app.disableHardwareAcceleration(); slog('Grafikbeschleunigung aus (nach früherem GPU-Absturz)'); }
let gpuCrashes = 0;
app.on('child-process-gone', (_e, d) => {
  slog(`Prozess beendet: ${d.type} ${d.reason} ${d.exitCode}`);
  if (d.type === 'GPU' && d.reason !== 'clean-exit' && !fs.existsSync(NOGPU_FLAG) && ++gpuCrashes >= 2) {
    try { fs.writeFileSync(NOGPU_FLAG, new Date().toISOString()); } catch { /* */ }
    slog('GPU mehrfach abgestürzt -> Neustart ohne Grafikbeschleunigung');
    app.relaunch();
    app.exit(0);
  }
});

const BACKUP_DIR = path.join(USER, 'backups');
const SETTINGS = path.join(USER, 'settings.json');
const MAX_BACKUPS = 30;
const DOC_RE = /\.(docx|docm|dotx)$/i;

let win = null;
let pendingFile = null;
const bridge = require('./agent-bridge').create({ app, getWindow: () => win, userDir: USER });

function fileFromArgv(argv) {
  const f = argv.slice(1).find((a) => /\.(docx|docm|dotx|doc)$/i.test(a) && fs.existsSync(a));
  return f ? path.resolve(f) : null;
}

app.on('open-file', (e, file) => {
  e.preventDefault();
  if (win && !win.isDestroyed()) { win.webContents.send('open-path', file); win.show(); } else pendingFile = file;
});

if (!app.requestSingleInstanceLock()) {
  app.quit();
} else {
  app.on('second-instance', (_e, argv) => {
    const f = fileFromArgv(argv);
    if (win) {
      if (win.isMinimized()) win.restore();
      win.show();
      win.focus();
      if (f) win.webContents.send('open-path', f);
    }
  });
}

function createWindow() {
  nativeTheme.themeSource = 'dark';
  win = new BrowserWindow({
    width: 1360,
    height: 900,
    minWidth: 860,
    minHeight: 560,
    backgroundColor: '#04060f',
    title: 'Solarit',
    icon: path.join(__dirname, 'assets', 'icon.png'),
    ...(IS_MAC
      ? { titleBarStyle: 'hiddenInset', trafficLightPosition: { x: 16, y: 15 } }
      : { titleBarStyle: 'hidden', titleBarOverlay: { color: '#00000000', symbolColor: '#ffd9a0', height: 44 } }),
    show: false,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false,
      spellcheck: true,
    },
  });
  // Rechtschreibprüfung auf Deutsch (und Englisch) – wie in Word
  try { win.webContents.session.setSpellCheckerLanguages(['de-DE', 'en-US']); } catch { /* nicht überall verfügbar */ }
  if (IS_MAC) {
    Menu.setApplicationMenu(Menu.buildFromTemplate([{ role: 'appMenu' }, { role: 'editMenu' }, { role: 'windowMenu' }]));
  } else win.removeMenu();

  // Rechtsklick: Rechtschreibvorschläge + Kopieren/Einfügen
  win.webContents.on('context-menu', (_e, params) => {
    const items = [];
    for (const s of params.dictionarySuggestions.slice(0, 6)) items.push({ label: s, click: () => win.webContents.replaceMisspelling(s) });
    if (params.misspelledWord) {
      items.push({ label: 'Zum Wörterbuch hinzufügen', click: () => win.webContents.session.addWordToSpellCheckerDictionary(params.misspelledWord) });
      items.push({ type: 'separator' });
    }
    if (params.isEditable || params.selectionText) {
      items.push({ label: 'Ausschneiden', role: 'cut', enabled: params.editFlags.canCut });
      items.push({ label: 'Kopieren', role: 'copy', enabled: params.editFlags.canCopy });
      items.push({ label: 'Einfügen', role: 'paste', enabled: params.editFlags.canPaste });
    }
    if (items.length) Menu.buildFromTemplate(items).popup({ window: win });
  });

  win.loadFile(path.join(__dirname, 'renderer', 'index.html'));
  win.once('ready-to-show', () => { slog('Fenster bereit'); win.show(); });
  setTimeout(() => { if (win && !win.isDestroyed() && !win.isVisible()) { slog('Fenster per Zeitlimit angezeigt'); win.show(); } }, 4000);
  win.webContents.on('render-process-gone', (_e, d) => {
    slog(`Oberfläche abgestürzt: ${d.reason}`);
    if (d.reason === 'clean-exit') return;
    const r = dialog.showMessageBoxSync(win, {
      type: 'error', title: 'Solarit', buttons: ['Neu laden', 'Beenden'],
      message: 'Die Solarit-Oberfläche ist abgestürzt.', detail: 'Deine Dokumente wurden automatisch gespeichert.',
    });
    if (r === 0) win.reload(); else { allowClose = true; app.quit(); }
  });

  let allowClose = false;
  win.on('close', (e) => {
    if (allowClose) return;
    e.preventDefault();
    win.webContents.send('before-close');
    setTimeout(() => { allowClose = true; win && win.close(); }, 6000);
  });
  ipcMain.removeAllListeners('close-ok');
  ipcMain.once('close-ok', () => { allowClose = true; win.close(); });

  // Test-Hook: SOLARIT_SCREENSHOT=pfad.png -> Testcode ausführen, Screenshot, beenden
  if (process.env.SOLARIT_SCREENSHOT) {
    win.webContents.on('console-message', (_e, level, msg) => console.log(`[renderer:${level}] ${msg}`));
    win.webContents.once('did-finish-load', () => {
      setTimeout(async () => {
        const code = process.env.SOLARIT_EVAL || (process.env.SOLARIT_EVAL_FILE ? fs.readFileSync(process.env.SOLARIT_EVAL_FILE, 'utf8') : '');
        if (code) {
          try { await win.webContents.executeJavaScript(code); } catch (err) { console.error(err); }
          await new Promise((r) => setTimeout(r, Number(process.env.SOLARIT_WAIT || 2500)));
        }
        const img = await win.webContents.capturePage();
        fs.writeFileSync(process.env.SOLARIT_SCREENSHOT, img.toPNG());
        allowClose = true;
        app.quit();
      }, Number(process.env.SOLARIT_DELAY || 2500));
    });
  }
}

// Testmodus: echte Tastendrücke einspeisen (wie von der Tastatur) – nur wenn SOLARIT_SCREENSHOT gesetzt ist
ipcMain.handle('test-keys', async (_e, steps) => {
  if (!process.env.SOLARIT_SCREENSHOT || !win) return false;
  const wc = win.webContents;
  const pause = () => new Promise((r) => setTimeout(r, 25));
  for (const s of steps) {
    if (s.text) {
      for (const ch of s.text) { wc.sendInputEvent({ type: 'char', keyCode: ch }); await pause(); }
    } else {
      const ev = { keyCode: s.key, modifiers: s.mods || [] };
      wc.sendInputEvent({ type: 'keyDown', ...ev });
      if (s.key.length === 1 && !(s.mods || []).length) wc.sendInputEvent({ type: 'char', ...ev });
      if (s.key === 'Enter') wc.sendInputEvent({ type: 'char', keyCode: '\r', modifiers: s.mods || [] }); // wie eine echte Tastatur
      wc.sendInputEvent({ type: 'keyUp', ...ev });
      await pause();
    }
  }
  await new Promise((r) => setTimeout(r, 120));
  return true;
});

// ---------------------------------------------------------------- IPC: Dateien
const TEST_OUT = process.env.SOLARIT_SCREENSHOT ? process.env.SOLARIT_TEST_OUT : null;
ipcMain.handle('get-pending-file', () => { const f = pendingFile; pendingFile = null; return f; });

ipcMain.handle('open-dialog', async () => {
  const r = await dialog.showOpenDialog(win, {
    title: 'Word-Dokument öffnen',
    filters: [{ name: 'Word-Dokumente', extensions: ['docx', 'docm', 'dotx', 'doc'] }, { name: 'Alle Dateien', extensions: ['*'] }],
    properties: ['openFile', 'multiSelections'],
  });
  return r.canceled ? null : r.filePaths;
});

// Fester Speicherort: Ordner wählen, prüfen, freien Dateinamen finden
ipcMain.handle('choose-folder', async (_e, current) => {
  if (TEST_OUT) return TEST_OUT;
  const r = await dialog.showOpenDialog(win, {
    title: 'Festen Speicherort für Solarit wählen', defaultPath: current || app.getPath('documents'),
    properties: ['openDirectory', 'createDirectory'],
  });
  return r.canceled ? null : r.filePaths[0];
});
ipcMain.handle('dir-ok', async (_e, dir) => {
  try { await fsp.mkdir(dir, { recursive: true }); await fsp.access(dir, fs.constants.W_OK); return true; } catch { return false; }
});
ipcMain.handle('unique-path', (_e, dir, name) => {
  const ext = path.extname(name);
  const stem = path.basename(name, ext);
  let p = path.join(dir, name);
  for (let i = 2; fs.existsSync(p); i++) p = path.join(dir, `${stem} (${i})${ext}`);
  return p;
});

ipcMain.handle('save-dialog', async (_e, defaultPath, kind = 'docx', dir = null) => {
  if (TEST_OUT) return path.join(TEST_OUT, path.basename(defaultPath || `Dokument.${kind}`));
  // nur ein Dateiname -> im festen Speicherort vorschlagen
  if (dir && defaultPath && !path.isAbsolute(defaultPath)) defaultPath = path.join(dir, defaultPath);
  const filters = {
    docx: [{ name: 'Word-Dokument', extensions: ['docx'] }],
    pdf: [{ name: 'PDF', extensions: ['pdf'] }],
    txt: [{ name: 'Textdatei', extensions: ['txt'] }],
    html: [{ name: 'Webseite', extensions: ['html'] }],
  }[kind];
  const r = await dialog.showSaveDialog(win, { title: 'Speichern unter', defaultPath, filters });
  return r.canceled ? null : r.filePath;
});

ipcMain.handle('read-file', async (_e, p) => {
  const buf = await fsp.readFile(p);
  let writable = true;
  try { await fsp.access(p, fs.constants.W_OK); } catch { writable = false; }
  return { data: new Uint8Array(buf), writable, name: path.basename(p), size: buf.length };
});

// Atomares Schreiben: tmp-Datei -> fsync -> rename über Original
ipcMain.handle('write-file', async (_e, p, data) => {
  const tmp = p + '.solarit-tmp';
  const fh = await fsp.open(tmp, 'w');
  try {
    await fh.writeFile(Buffer.from(data));
    await fh.sync();
  } finally {
    await fh.close();
  }
  for (let i = 0; ; i++) {
    try { await fsp.rename(tmp, p); break; } catch (err) {
      // Datei kurz gesperrt (Virenscanner, Indexer – oder in Word geöffnet) -> erneut versuchen
      if (i >= 8) { await fsp.unlink(tmp).catch(() => {}); throw err; }
      await new Promise((r) => setTimeout(r, 150 * (i + 1)));
    }
  }
  return { savedAt: Date.now() };
});

ipcMain.handle('backup-file', async (_e, p) => {
  await fsp.mkdir(BACKUP_DIR, { recursive: true });
  const ext = path.extname(p);
  const stamp = new Date().toISOString().replace(/[:T]/g, '-').slice(0, 19);
  const dst = path.join(BACKUP_DIR, `${path.basename(p, ext)}_${stamp}${ext}`);
  await fsp.copyFile(p, dst);
  const files = await Promise.all((await fsp.readdir(BACKUP_DIR)).map(async (f) => {
    const full = path.join(BACKUP_DIR, f);
    return { full, t: (await fsp.stat(full)).mtimeMs };
  }));
  files.sort((a, b) => a.t - b.t);
  for (const f of files.slice(0, Math.max(0, files.length - MAX_BACKUPS))) await fsp.unlink(f.full).catch(() => {});
  return dst;
});

ipcMain.handle('rescue-file', async (_e, p, data) => {
  await fsp.mkdir(BACKUP_DIR, { recursive: true });
  const ext = path.extname(p) || '.docx';
  const dst = path.join(BACKUP_DIR, `${path.basename(p, ext)}_WIEDERHERSTELLUNG${ext}`);
  await fsp.writeFile(dst, Buffer.from(data));
  return dst;
});

ipcMain.handle('load-settings', async () => {
  try { return JSON.parse(await fsp.readFile(SETTINGS, 'utf8')); } catch { return {}; }
});
ipcMain.handle('save-settings', async (_e, s) => {
  await fsp.mkdir(USER, { recursive: true });
  await fsp.writeFile(SETTINGS, JSON.stringify(s, null, 2));
});
ipcMain.handle('exists', (_e, p) => fs.existsSync(p));
ipcMain.handle('open-backups', async () => { await fsp.mkdir(BACKUP_DIR, { recursive: true }); shell.openPath(BACKUP_DIR); });
ipcMain.handle('set-title', (_e, t) => { if (win) win.setTitle(t); });
ipcMain.handle('open-external', (_e, url) => { if (/^(https?:|mailto:)/i.test(String(url))) shell.openExternal(url); });

// ---------------------------------------------------------------- Drucken & PDF
// Der Renderer liefert eine fertige, eigenständige HTML-Seite (Bilder als data:-URLs).
async function withDocWindow(html, fn) {
  const dir = path.join(app.getPath('temp'), 'solarit-print');
  await fsp.mkdir(dir, { recursive: true });
  const file = path.join(dir, `doc-${Date.now()}.html`);
  await fsp.writeFile(file, html, 'utf8');
  const pw = new BrowserWindow({ show: false, webPreferences: { sandbox: true, javascript: false } });
  try {
    await pw.loadFile(file);
    return await fn(pw);
  } finally {
    pw.destroy();
    fsp.unlink(file).catch(() => {});
  }
}
ipcMain.handle('print-html', (_e, html) => withDocWindow(html, (pw) => new Promise((resolve) => {
  pw.webContents.print({ silent: false, printBackground: true }, (ok, reason) => resolve({ ok, reason }));
})));
ipcMain.handle('pdf-html', async (_e, html, target, page) => {
  const data = await withDocWindow(html, (pw) => pw.webContents.printToPDF({
    printBackground: true, preferCSSPageSize: true,
    pageSize: page ? { width: page.w / 1440, height: page.h / 1440 } : 'A4', // Twips -> Zoll
    margins: { marginType: 'none' },
  }));
  await fsp.writeFile(target, data);
  return { bytes: data.length };
});

// ---------------------------------------------------------------- Updater
const updater = require('./updater');
let lastUpdate = null;
let downloaded = null;
async function checkForUpdates(manual = false) {
  try {
    const info = await updater.check();
    lastUpdate = info;
    if ((info.available || manual) && win) win.webContents.send('update-status', { type: 'checked', ...info, manual });
    return info;
  } catch (err) {
    if (manual && win) win.webContents.send('update-status', { type: 'error', message: err.message, manual });
    return { available: false, error: err.message };
  }
}
ipcMain.handle('app-info', () => ({
  version: app.getVersion(), repo: updater.REPO, packaged: app.isPackaged, platform: process.platform,
  canAutoUpdate: updater.canAutoUpdate(), justUpdated: process.argv.includes('--updated'),
}));
// Claude-Plugin: lokale Agent-Brücke an/aus
ipcMain.handle('agent-bridge', (_e, on) => { if (on === true) bridge.start(); else if (on === false) bridge.stop(); return bridge.running(); });
ipcMain.handle('update-check', () => checkForUpdates(true));
ipcMain.handle('update-download', async () => {
  const info = lastUpdate && lastUpdate.available ? lastUpdate : await updater.check();
  if (!info.available) throw new Error('Kein Update verfügbar');
  downloaded = await updater.download(info, (p) => win && win.webContents.send('update-status', { type: 'progress', progress: p }));
  return true;
});
ipcMain.handle('update-install', async () => {
  if (!downloaded) throw new Error('Update noch nicht heruntergeladen');
  await updater.installAndRestart(downloaded);
  setTimeout(() => win && win.close(), 200);
  return true;
});

app.whenReady().then(() => {
  pendingFile = pendingFile || fileFromArgv(process.argv);
  createWindow();
  let st = {};
  try { st = JSON.parse(fs.readFileSync(SETTINGS, 'utf8')); } catch { /* erste Ausführung */ }
  if (st.agentBridge !== false) bridge.start();
  if (app.isPackaged && updater.REPO && !process.env.SOLARIT_SCREENSHOT) {
    setTimeout(() => checkForUpdates(false), 6000);
    setInterval(() => checkForUpdates(false), 6 * 60 * 60 * 1000);
  }
});
app.on('window-all-closed', () => app.quit());
