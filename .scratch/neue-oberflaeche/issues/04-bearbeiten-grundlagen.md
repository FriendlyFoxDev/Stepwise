# 04: Bearbeiten: Grundlagen

**What to build:** Text direkt ändern, Bild ausblenden, Schritt löschen mit „Rückgängig“, Schritte durch Ziehen umsortieren.

**Blocked by:** 02 (Erster Durchstich: neues Fenster bis Schrittliste)

**Status:** ready-for-agent

- [x] Änderungen wirken sofort, ohne dass die Liste flackert oder springt
- [x] Löschen fragt nicht nach, sondern bietet „Rückgängig“ an
- [x] Werkzeuge stehen in den Gruppen „Bild“ und „Schritt“
- [x] Kein Symbol ohne Text, jedes Werkzeug erklärt sich beim Darüberfahren

## Comments

- Umgesetzt, im echten Fenster mit nachgestelltem Rekorder geprüft (Ziehen per nachgestelltem Ereignis).
- Offen: Prüfung von Hand durch den Nutzer.
- Kein „Mehr“ in den Gruppen, solange es nichts darin gibt (Aufgaben 08, 10, 11).
- Nebenbei behoben: „Rückgängig“ während der Suche nach sensiblen Daten konnte die Verpixelung verlieren.
- 2026-12-04: Vom Nutzer getestet und bestätigt.
