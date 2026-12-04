---
status: accepted
---

# Neue Web-Oberfläche, Python-Kern bleibt, nur Windows

Die Oberfläche wirkt in Ablauf, Reaktion und Optik holprig, und das Ziel ist, dass jemand Stepwise ohne Anleitung vollständig nutzen kann. Wir bauen deshalb nur die Oberfläche neu, als HTML/CSS in einem eigenen Programmfenster (WebView2), behalten Aufnahme, Texterzeugung, Bildbearbeitung und Export in Python und stellen die Linux-Version vorerst ein.

## Considered Options

- Qt mit Python-Kern: verworfen zugunsten der Web-Oberfläche, mit der flüssige Übergänge, freies Ziehen und eine moderne Optik gut machbar sind.
- Kompletter Neubau in einer anderen Sprache (z. B. C#): verworfen, weil Aufnahme und Export neu geschrieben werden müssten, obwohl die besprochenen Probleme vor allem in der Oberfläche liegen.

## Consequences

- Funktionsumfang bleibt erhalten: sechs Exportformate, drei Stile, drei Sprachen, zentrale Einstellungen, alte `.stepwise`-Dateien.
- Auf Linux entfällt auch das bisher mögliche Öffnen, Bearbeiten und Exportieren.
