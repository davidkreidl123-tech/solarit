// Solarit-Werkzeuge für Claude. Absatznummern sind 1-basiert und entsprechen der Ausgabe von read_document.
'use strict';

const doc = { type: ['string', 'integer'], description: 'Welches offene Dokument: Nummer (1, 2, …), Dateiname oder Pfad. Leer = aktives Dokument.' };
const findOpts = {
  matchCase: { type: 'boolean', description: 'Groß-/Kleinschreibung beachten (Standard: nein)' },
  wholeWord: { type: 'boolean', description: 'Nur ganze Wörter' },
  regex: { type: 'boolean', description: 'find ist ein regulärer Ausdruck (JavaScript); bei replace_text sind $1 usw. erlaubt' },
  paragraph: { type: 'integer', description: 'Nur in diesem Absatz suchen' },
  all: { type: 'boolean', description: 'Alle Fundstellen (Standard: true)' },
  occurrence: { type: 'integer', description: 'Nur die n-te Fundstelle (1-basiert), wenn all=false' },
};
const fmt = {
  bold: { type: 'boolean' }, italic: { type: 'boolean' }, underline: { type: 'boolean' }, strike: { type: 'boolean' },
  size: { type: 'number', description: 'Schriftgröße in pt' },
  color: { type: 'string', description: 'Schriftfarbe als Hex, z. B. #C00000; leer = automatisch' },
  highlight: { type: 'string', description: 'Textmarker: yellow, green, cyan, magenta, blue, red, darkBlue, darkCyan, darkGreen, darkMagenta, darkRed, darkYellow, darkGray, lightGray, black oder none' },
  font: { type: 'string', description: 'Schriftart, z. B. Calibri' },
};
const style = { type: 'string', description: 'Formatvorlage: Standard, Titel, Untertitel, Überschrift 1–9 oder ein Vorlagenname aus dem Dokument' };
const align = { type: 'string', enum: ['left', 'center', 'right', 'justify'] };

function docLine(d) {
  return `${d.index}. ${d.name}${d.active ? ' (aktiv)' : ''} – ${d.paragraphs} Absätze, ${d.words} Wörter`
    + `${d.unsaved ? ', ungespeichert' : ''}${d.readOnly ? ', schreibgeschützt' : ''}\n   ${d.path || '(noch nicht gespeichert)'}`;
}

module.exports = [
  {
    name: 'status', method: 'status',
    description: 'Zeigt, welche Word-Dokumente in Solarit offen sind (Nummer, Name, Pfad, Absätze, ungespeichert?), den festen Speicherort und Autosave. Startet Solarit, falls es nicht läuft.',
    inputSchema: { type: 'object', properties: {} },
    annotations: { readOnlyHint: true },
    format: (r) => (r.docs.length ? r.docs.map(docLine).join('\n') : 'Kein Dokument offen.')
      + `\nAutosave: ${r.autosave ? `an (${r.delaySeconds}s)` : 'aus'} · Fester Speicherort: ${r.saveDir || 'keiner'}`,
  },
  {
    name: 'open_document', method: 'open',
    description: 'Öffnet eine .docx-Datei in Solarit (als neuer Tab, oder wechselt hin, wenn sie schon offen ist).',
    inputSchema: { type: 'object', properties: { path: { type: 'string', description: 'Pfad zur .docx-Datei' } }, required: ['path'] },
    format: (d) => `Geöffnet:\n${docLine(d)}`,
  },
  {
    name: 'new_document', method: 'new_document',
    description: 'Legt ein neues, leeres Word-Dokument an. Mit festem Speicherort wird es dort sofort gespeichert (Autosave ab dann).',
    inputSchema: { type: 'object', properties: { name: { type: 'string', description: 'Dateiname, z. B. "Bewerbung"' } } },
    format: (d) => `Neu:\n${docLine(d)}`,
  },
  {
    name: 'switch_document', method: 'switch_document',
    description: 'Macht ein offenes Dokument zum aktiven Tab.',
    inputSchema: { type: 'object', properties: { doc }, required: ['doc'] },
    format: (d) => `Aktiv:\n${docLine(d)}`,
  },
  {
    name: 'close_document', method: 'close_document',
    description: 'Schließt ein Dokument (vorher wird automatisch gespeichert, falls es einen Pfad hat).',
    inputSchema: { type: 'object', properties: { doc } },
  },
  {
    name: 'read_document', method: 'read',
    description: 'Liest den Text als nummerierte Absätze: [Nr] (Formatvorlage) Text. Diese Nummern brauchen insert_paragraphs, set_paragraph, delete_paragraphs. Lange Dokumente mit from/to abschnittweise lesen.',
    inputSchema: { type: 'object', properties: { doc, from: { type: 'integer', description: 'erster Absatz (Standard 1)' }, to: { type: 'integer', description: 'letzter Absatz' }, maxChars: { type: 'integer', description: 'Höchstzahl Zeichen (Standard 60000)' } } },
    annotations: { readOnlyHint: true },
    format: (r) => {
      const head = `${r.doc.name} – Absätze ${r.from}–${r.to} von ${r.total}${r.truncated ? ' (gekürzt, mit from weiterlesen)' : ''}\n`;
      return head + r.paragraphs.map((p) => `[${p.n}]${p.style !== 'Standard' ? ` (${p.style})` : ''}${p.table ? ' (Tabelle)' : ''} ${p.list ? `${p.list} ` : ''}${p.text}`).join('\n');
    },
  },
  {
    name: 'search', method: 'search',
    description: 'Sucht Text im Dokument und markiert die Treffer in Solarit. Liefert Absatznummer und Kontext je Treffer.',
    inputSchema: { type: 'object', properties: { doc, query: { type: 'string' }, matchCase: findOpts.matchCase, wholeWord: findOpts.wholeWord, regex: findOpts.regex }, required: ['query'] },
    annotations: { readOnlyHint: true },
    format: (r) => `${r.count} Treffer\n` + r.hits.map((h) => `#${h.occurrence} Absatz ${h.paragraph}: ${h.context}`).join('\n'),
  },
  {
    name: 'replace_text', method: 'replace_text',
    description: 'Ersetzt Text (Formatierung der Stelle bleibt erhalten). Standard: alle Fundstellen. Mit Strg+Z in Solarit rückgängig machbar.',
    inputSchema: { type: 'object', properties: { doc, find: { type: 'string' }, replace: { type: 'string', description: 'Ersatztext (leer = löschen)' }, ...findOpts }, required: ['find', 'replace'] },
    format: (r) => `${r.replaced} Stelle(n) ersetzt.`,
  },
  {
    name: 'insert_paragraphs', method: 'insert_paragraphs',
    description: 'Fügt neue Absätze ein. Jede Zeile von text wird ein Absatz. after = Nummer des Absatzes, hinter dem eingefügt wird (0 = ganz am Anfang, weglassen = am Ende).',
    inputSchema: { type: 'object', properties: { doc, after: { type: 'integer' }, text: { type: 'string' }, style, align }, required: ['text'] },
    format: (r) => `${r.inserted} Absatz/Absätze eingefügt (jetzt Nr. ${r.paragraphs[0]}–${r.paragraphs[1]}, insgesamt ${r.total}).`,
  },
  {
    name: 'set_paragraph', method: 'set_paragraph',
    description: 'Ändert einen Absatz: neuen Text setzen und/oder Formatvorlage, Ausrichtung und Zeichenformat für den ganzen Absatz.',
    inputSchema: { type: 'object', properties: { doc, paragraph: { type: 'integer' }, text: { type: 'string', description: 'neuer Text (ohne Zeilenumbrüche)' }, style, align, ...fmt }, required: ['paragraph'] },
    format: (r) => `[${r.paragraph}] (${r.style}) ${r.text}`,
  },
  {
    name: 'delete_paragraphs', method: 'delete_paragraphs',
    description: 'Löscht die Absätze from bis to (einschließlich).',
    inputSchema: { type: 'object', properties: { doc, from: { type: 'integer' }, to: { type: 'integer' } }, required: ['from'] },
    annotations: { destructiveHint: true },
    format: (r) => `${r.deleted} Absatz/Absätze gelöscht, jetzt ${r.total}.`,
  },
  {
    name: 'format_text', method: 'format_text',
    description: 'Formatiert Textstellen (find) oder einen ganzen Absatz (paragraph): fett, kursiv, unterstrichen, durchgestrichen, Größe, Farbe, Textmarker, Schriftart. false schaltet aus.',
    inputSchema: { type: 'object', properties: { doc, find: { type: 'string' }, ...findOpts, ...fmt } },
    format: (r) => `${r.formatted} Stelle(n) formatiert.`,
  },
  {
    name: 'undo', method: 'undo',
    description: 'Macht die letzten Änderungen rückgängig (wie Strg+Z).',
    inputSchema: { type: 'object', properties: { doc, steps: { type: 'integer', description: 'Anzahl Schritte (Standard 1)' } } },
  },
  {
    name: 'redo', method: 'redo',
    description: 'Stellt rückgängig gemachte Änderungen wieder her (wie Strg+Y).',
    inputSchema: { type: 'object', properties: { doc, steps: { type: 'integer' } } },
  },
  {
    name: 'save', method: 'save',
    description: 'Speichert sofort (Autosave speichert sonst nach 1,5 s von selbst). Mit path: unter neuem Namen/Ort speichern – das Dokument arbeitet danach mit der neuen Datei weiter.',
    inputSchema: { type: 'object', properties: { doc, path: { type: 'string', description: 'Ziel .docx (optional)' } } },
    format: (d) => `Gespeichert:\n${docLine(d)}`,
  },
  {
    name: 'export_pdf', method: 'export_pdf', timeout: 180000,
    description: 'Exportiert das Dokument als PDF.',
    inputSchema: { type: 'object', properties: { doc, path: { type: 'string', description: 'Ziel .pdf' } }, required: ['path'] },
    format: (r) => `PDF gespeichert: ${r.path}`,
  },
  {
    name: 'screenshot', method: 'screenshot',
    description: 'Bildschirmfoto des Solarit-Fensters, um Layout und Formatierung zu prüfen.',
    inputSchema: { type: 'object', properties: { maxWidth: { type: 'integer', description: 'max. Breite in Pixeln (Standard 1400)' } } },
    annotations: { readOnlyHint: true },
  },
  {
    name: 'show_window', method: 'focus',
    description: 'Holt das Solarit-Fenster in den Vordergrund.',
    inputSchema: { type: 'object', properties: {} },
  },
];
