# 03: Exportieren

**What to build:** Format, Sprache und Stil wählen (letzte Einstellungen vorausgewählt), exportieren, dann „Datei öffnen“, „Ordner öffnen“ oder „Zurück zum Bearbeiten“.

**Blocked by:** 02 (Erster Durchstich: neues Fenster bis Schrittliste)

**Status:** ready-for-agent

- [x] Alle sechs Formate, drei Stile und drei Sprachen funktionieren
- [x] Speicherort ist vorausgewählt und änderbar
- [x] Fehler beim Export werden verständlich gemeldet und nichts geht verloren

## Comments

- Exportlogik liegt im Kern (`export_guide`, `free_base`); die alte Oberfläche nutzt sie ebenfalls.
- Offen: Ordnerauswahl („Ändern“), „Datei öffnen“ und „Ordner öffnen“ von Hand prüfen.
- Die Vorschau folgt mit Aufgabe 13.
- 2026-12-04: Ordnerauswahl und Öffnen vom Nutzer getestet und bestätigt.
