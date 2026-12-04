# ☀ Solarit

Word-Dokumente (`.docx`) lesen und bearbeiten – mit Autosave, im Design „Sonne im All“
(blau-schwarze Galaxie mit glühender Sonne; alternativ hell: „Morgensonne“).

## Herunterladen
Neueste Version unter **[Releases](https://github.com/davidkreidl123-tech/solarit/releases/latest)**:

| System | Datei | So geht's |
|---|---|---|
| **Windows** | **`Solarit-Setup-X.Y.Z.exe`** | doppelklicken – installiert ohne Adminrechte, Desktop-Verknüpfung, startet Solarit |
| Windows (portabel) | `Solarit-win-x64-vX.Y.Z.zip` | erst **entpacken**, dann `Solarit\Solarit.exe` – nicht direkt im ZIP starten |
| **macOS** (Apple Silicon M1–M4) | `Solarit-mac-arm64-vX.Y.Z.zip` | entpacken → `Solarit.app` in **Programme** ziehen |
| **macOS** (Intel) | `Solarit-mac-x64-vX.Y.Z.zip` | wie oben |
| **Linux** (x86-64) | `Solarit-linux-x86_64-vX.Y.Z.AppImage` | `chmod +x Solarit-*.AppImage` → starten |

**Erster Start:** Solarit ist nicht digital signiert.
Windows: „Der Computer wurde durch Windows geschützt“ → *Weitere Informationen* → *Trotzdem ausführen*.
macOS: *Systemeinstellungen → Datenschutz & Sicherheit → „Dennoch öffnen“*.
Startet Solarit nicht, steht der Grund in `%APPDATA%\solarit\startup.log`.

**Updates** kommen automatisch: Solarit prüft beim Start und alle 6 Stunden, zeigt eine Karte
„Solarit X ist da“, lädt, speichert deine Dokumente und startet neu – ohne PC-Neustart.

## Funktionen
- **Öffnet `.docx`** originalgetreu: Formatvorlagen, Überschriften, Aufzählungen & Nummerierung,
  Tabellen (inkl. verbundener Zellen & Schattierung), Bilder, Links, Tabulatoren, Seitenumbrüche,
  Kopf-/Fußzeile, Seitengröße & Ränder
- **Bearbeiten im Dokument**: Tippen, Enter, Umschalt+Enter, Tab, Fett/Kursiv/Unterstrichen/Durchgestrichen,
  Schriftfarbe, Textmarker, Schriftgröße, Formatvorlagen (Titel, Überschrift 1–3), Ausrichtung,
  Rückgängig/Wiederholen, Rechtschreibprüfung (Deutsch/Englisch)
- **Autosave** direkt in die `.docx` (atomar, Sicherung des Originals vor der ersten Änderung,
  Wiederherstellungskopie, falls die Datei gesperrt ist – z. B. gleichzeitig in Word geöffnet)
- **Fester Speicherort** (Einstellungen): neue Dokumente werden dort sofort angelegt und automatisch
  gesichert; „Speichern unter“ und Exporte schlagen diesen Ordner vor
- Tabs, Suche (Strg+F), Gliederung, Wort-/Zeichenzählung, Zoom, Lesemodus
- **Als PDF exportieren**, Drucken, Als Text speichern, Dokument-Info
- Nur Geändertes wird zurückgeschrieben – Kommentare, Felder, Makros, Kopf-/Fußzeilen bleiben unberührt

**Nicht unterstützt:** das alte Binärformat `.doc` (Word 97–2003) und passwortgeschützte Dateien.

## Claude-Plugin: Claude arbeitet direkt in Solarit
Mit dem Plugin kann Claude (Claude Code / Claude-Desktop-App) im laufenden Solarit arbeiten – Word-Dokumente öffnen, lesen, umschreiben, Absätze einfügen/löschen, formatieren und als PDF exportieren.
Du siehst jede Änderung live, Autosave speichert sie, und Strg+Z macht sie rückgängig.

**Installieren** (in Claude Code eingeben):
```
/plugin marketplace add davidkreidl123-tech/solarit
/plugin install solarit@solarit
```
Voraussetzungen: Solarit ist installiert und [Node.js](https://nodejs.org) ist vorhanden. Läuft Solarit nicht, startet das Plugin es selbst.

**Sicherheit:** Solarit öffnet dafür nur eine lokale Schnittstelle (127.0.0.1, zufälliger Port, geheimer Schlüssel in
`%APPDATA%\solarit\agent-bridge.json`). Abschalten: Einstellungen → „Claude-Zugriff“.

## Entwickeln
```powershell
npm install
npm start
npm run build        # Solarit.exe + ZIP nach dist\
npm run install-app  # nach %LOCALAPPDATA%\Programs\Solarit + Verknüpfungen
```
