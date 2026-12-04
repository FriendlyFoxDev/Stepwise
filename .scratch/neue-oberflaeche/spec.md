# Neue Oberfläche

Entscheidung zur Technik: `docs/adr/0001-web-oberflaeche-mit-python-kern.md`. Begriffe: `GLOSSARY.md`.

## Ziel

Jemand öffnet Stepwise und nutzt alles ohne Anleitung. Maßstab: eine gut aussehende Anleitung mit so wenig Aufwand wie möglich. Bedienung flüssig, Optik modern.

## Gestaltung

Feste Regel des Nutzers: funktional, intuitiv und vor allem optisch sexy.

Gewählt: Variante A (Schrittliste mit Vorschaubildern links, großes Bild rechts), Werkzeuge in die Gruppen „Bild“ und „Schritt“ geteilt, Vorschau der Anleitung beim Export. Die drei Varianten liegen im Branch `prototyp/drei-varianten`.

Lupe und die sechs Klickmarken sind neu gestaltet (Referenz: `prototype/neue-oberflaeche.prototype.html`); Klickmarke und Lupe sind im Bild ziehbar. Offen: Der Export zeichnet in Python und muss dieselbe Optik liefern wie die Oberfläche.

## Ansichten (eine je Phase)

- **Start:** großer Aufnahmeknopf, klein darunter das Stopp-Kürzel, „Letzte Anleitungen“, frühere Anleitung öffnen, Einstellungen.
- **Bearbeiten:** Bild ausblenden und Text umformulieren sofort erreichbar; Schritt löschen mit Rückgängig; Schritt mit vorherigem zusammenführen (Knopf oder Ziehen; Texte aneinandergehängt, Bild des ausgewählten Schritts bleibt); Lupe und Markierungen direkt im Bild ziehen, vergrößern, entfernen. Die Lupe ist innerhalb des Bildes frei platzierbar, getrennt vom vergrößerten Punkt, mit vorgeschlagener Startposition; Zoomstärke als einziger Regler an der Lupe.
- **Exportieren:** Format, Sprache, Stil mit den letzten Einstellungen; Speicherort vorausgewählt; danach „Datei öffnen“, „Ordner öffnen“, „Zurück zum Bearbeiten“.

## Überall

- Seltenes hinter klar beschriftetem „Mehr“.
- Keine Symbole ohne Text; jedes Werkzeug erklärt sich beim Darüberfahren in einem Satz.

## Speichern

Automatisch, nur lokal, nie automatisch gelöscht, einzeln löschbar. Beim Umbau prüfen, dass Geschwärztes im Export fest ins Bild gerechnet ist.

## Rahmen

Voller Funktionsumfang (sechs Formate, drei Stile, drei Sprachen, zentrale Einstellungen, alte `.stepwise`-Dateien), nur Windows. Die alte Version wird während des Umbaus nicht genutzt.

## Abnahme

Zuerst ein klickbarer Entwurf der drei Ansichten. Vorgeschlagen, vom Nutzer durch seine eigene Definition von „bestmöglich“ (siehe Ziel) beantwortet, aber nicht ausdrücklich bestätigt: Tests mit Personen, die Stepwise nicht kennen, bis zwei nacheinander ohne Stocken durchkommen.
