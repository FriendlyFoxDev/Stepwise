# 07: Schwärzen und Verpixeln

**What to build:** Stellen von Hand schwärzen oder verpixeln; Passwortfelder und erkannte sensible Daten werden weiterhin automatisch unkenntlich gemacht.

**Blocked by:** 03 (Exportieren), 04 (Bearbeiten: Grundlagen)

**Status:** ready-for-agent

- [x] Bereiche sind im Bild ziehbar, änderbar und entfernbar
- [x] Automatische Treffer sind mit einem Klick entfernbar
- [x] Geprüft: In jedem Exportformat ist das Unkenntliche fest ins Bild gerechnet, das Original steckt nicht in der Datei

2026-12-04: Vom Nutzer getestet und bestätigt. Export-Prüfung steckt in tests/test_web.py (Redaction).
