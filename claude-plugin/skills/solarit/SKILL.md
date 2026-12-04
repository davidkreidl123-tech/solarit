---
name: solarit
description: Word-Dokumente (.docx) in Solarit bearbeiten – öffnen, lesen, umschreiben, Absätze einfügen/löschen, formatieren, als PDF exportieren. Verwenden, wenn der Benutzer ein Word-Dokument schreiben, korrigieren, umformulieren, gliedern oder formatieren lassen will oder "in Solarit" arbeiten möchte.
---

# In Solarit arbeiten

Solarit ist der Word-Editor des Benutzers. Die Werkzeuge `mcp__plugin_solarit_solarit__*` steuern das laufende Programm; der Benutzer sieht jede Änderung live. Solarit speichert ~1,5 s nach jeder Änderung automatisch in die .docx (vorher wird einmal eine Sicherung des Originals angelegt). Alles lässt sich mit `undo` oder Strg+Z zurücknehmen.

## Ablauf
1. `status` – welche Dokumente sind offen? Sonst `open_document` mit Pfad oder `new_document`.
2. `read_document` – Text als `[Nr] (Formatvorlage) Text`. Bei langen Dokumenten mit `from`/`to` abschnittweise.
3. Bearbeiten:
   - Wörter/Sätze ändern → `replace_text` (behält die Formatierung der Stelle). Für einen einzelnen Treffer `all: false, occurrence: n`.
   - Ganzen Absatz neu schreiben → `set_paragraph` mit `text`.
   - Neue Absätze → `insert_paragraphs` (`after` = Absatznummer, 0 = Anfang, weglassen = Ende; jede Zeile = ein Absatz; `style` z. B. "Überschrift 1").
   - Absätze entfernen → `delete_paragraphs`.
   - Hervorheben/Formatieren → `format_text` (find oder paragraph) bzw. `set_paragraph` mit style/align/bold/…
4. Nach Einfügen oder Löschen verschieben sich die Absatznummern: vor weiteren nummernbasierten Änderungen erneut `read_document` aufrufen (oder von hinten nach vorn arbeiten).
5. Optisch prüfen → `screenshot`. Fertig → `save` (optional; Autosave läuft ohnehin). PDF → `export_pdf`.

## Hinweise
- Tabellenzellen erscheinen als eigene Absätze mit „(Tabelle)“. Löschen über Tabellengrenzen hinweg geht nicht.
- Kommentare, Kopf-/Fußzeilen, Felder und Makros bleiben unangetastet.
- Größere Umbauten kurz ankündigen; der Benutzer kann jederzeit rückgängig machen.
- Antwortet ein Werkzeug mit „nicht installiert“, auf https://github.com/davidkreidl123-tech/solarit/releases/latest verweisen.
