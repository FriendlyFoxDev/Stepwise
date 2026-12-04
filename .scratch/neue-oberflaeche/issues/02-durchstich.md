# 02: Erster Durchstich: neues Fenster bis Schrittliste

**What to build:** Ein neues Programmfenster (Web-Oberfläche, WebView2) zeigt die Startansicht. Man startet und stoppt eine echte Aufnahme und sieht danach die Schritte mit Vorschaubild, Text und großem Bild.

**Blocked by:** 01 (Kern von der Oberfläche trennen)

**Status:** ready-for-agent

- [x] Startansicht mit Aufnahmeknopf und Stopp-Kürzel
- [x] Aufnahmeanzeige erscheint und ist in keinem Screenshot zu sehen
- [x] Nach dem Stoppen erscheint die Bearbeiten-Ansicht mit den echten Schritten
- [x] Aussehen folgt dem abgenommenen Entwurf, hell und dunkel

## Comments

- Start: `.venv\Scripts\python stepwise_web.py` (`stepwise_web.py`, `web/`).
- Geprüft mit nachgestelltem Rekorder in echten Fenstern. Offen: echte Aufnahme von Hand (Anzeige nicht in Screenshots, echte Schritte, Klick auf Stopp nicht als Schritt, Aussehen).
- Noch nicht in der neuen Oberfläche: Pause/Notiz (10), Speichern und Wiederherstellung (09), andere Oberflächensprachen als Deutsch (12). Die Kürzel für Pause und Notiz werden geschluckt, ohne etwas zu tun.
- 2026-12-04: Echte Aufnahme vom Nutzer getestet und bestätigt.
