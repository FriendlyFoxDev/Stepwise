# 01: Kern von der Oberfläche trennen

**What to build:** Aufnahmelogik, Nachbearbeitung nach dem Stoppen, Änderungen an Schritten und „Rückgängig“ lassen sich ohne Oberfläche benutzen. Das heutige Programm verhält sich für den Nutzer unverändert.

**Blocked by:** None (can start immediately)

**Status:** ready-for-agent

- [x] Der Kern lässt sich ohne Fenster laden und testen
- [x] Nachbearbeitung nach dem Stoppen und „Rückgängig“ liegen im Kern und haben Tests
- [ ] Aufnehmen, Bearbeiten und Exportieren funktionieren im heutigen Programm wie bisher

## Comments

- Kern ist die Klasse `Guide` in `stepwise.py`, Tests: `.venv\Scripts\python -m unittest discover tests`.
- Dritter Punkt offen: Alt/Neu-Vergleich der Bearbeitungsschritte war identisch; echte Aufnahme und Export wurden nicht von Hand geprüft.
- Bildebenen (Zuschneiden, Markierungen, Lupe, Legende) und Dokumentangaben werden noch in der Oberfläche geändert.
- Vorhandener Fehler (alt und neu): „Automatischer Text“ wird sofort überschrieben, wenn der Cursor nach dem Tippen noch im Textfeld steht.

2026-12-05: Die alte Oberfläche ist entfernt; der Vergleich mit dem früheren Programm entfällt damit.
