# Word Barrierefreiheits-Fixer (100 % JavaScript · Ohne Server)

Eine vollständig client-seitige Web-App ohne Backend, ohne KI und ohne externe Bibliotheken. Alle `.docx`-Dateien werden **direkt im Browser** analysiert und mit 1 Klick barrierefrei aufbereitet (orientiert an **WCAG 2.1 AA**, **BITV 2.0** und **EN 301 549**).

## Nutzung & Hosting

- **Lokal ohne Webserver:** Einfach `index.html` per Doppelklick im Browser öffnen (Chrome, Edge, Firefox oder Safari 16.4+).
- **Auf jedem Webspace / Webserver:** Den gesamten Ordner (5 Dateien: `index.html`, `styles.css`, `mini-zip.js`, `a11y-engine.js`, `app.js`) auf einen beliebigen statischen Webserver hochladen (Apache, Nginx, Shared Hosting, GitHub Pages, Synology NAS, S3 …) – kein Python, kein PHP, kein Node.js erforderlich.

## Dateien

- `index.html` – Semantische, barrierefreie Benutzeroberfläche
- `styles.css` – Kontrastreiches Design mit automatischem Hell-/Dunkelmodus
- `mini-zip.js` – Reiner JS-ZIP-Reader & -Writer (nutzt native `CompressionStream`/`DecompressionStream`)
- `a11y-engine.js` – Komplette OOXML-Analyse- und 1-Klick-Reparatur-Engine
- `app.js` – Browser-Steuerung, Drag & Drop, Direkt-Editor für Bild-Alt-Texte und Download

## Automatische 1-Klick-Fixes

- **Dokument-Hauptsprache** (`WCAG 3.1.1`): Setzt die Hauptsprache in `word/styles.xml`.
- **Dokumenttitel** (`WCAG 2.4.2`): Ergänzt fehlenden Titel (`dc:title`).
- **Überschriftenstruktur** (`WCAG 1.3.1, 2.4.6`): Wandelt visuelle „Fake-Überschriften“ in echte Word-Formatvorlagen um und schließt übersprungene Ebenen.
- **Bilder & Alternativtexte** (`WCAG 1.1.1`): Markiert Kopf-/Fußzeilen-Grafiken & kleine Zierelemente als dekorativ (`adec:decorative`), übernimmt Bildunterschriften als Alt-Text und bietet einen Direkt-Editor mit Vorschau.
- **Tabellen** (`WCAG 1.3.1`): Setzt Tabellenkopfzeilen (`w:tblHeader`) und Zeilenumbruch-Schutz (`w:cantSplit`); meldet verbundene/verschachtelte Zellen.
- **Echte Listen** (`WCAG 1.3.1`): Wandelt manuelle Aufzählungen (`-`, `•`, `1.`) in echte Word-Listen um.
- **Leere Absätze & Leerzeichen** (`WCAG 1.3.1, 1.3.2`): Ersetzt überflüssige leere Absätze durch saubere Absatzabstände.
- **Farbkontraste** (`WCAG 1.4.3`): Passt kontrastarme Textfarben unter Erhalt des Farbtons auf WCAG AA (≥ 4,5:1 bzw. 3:1) an.
- **Hyperlinks** (`WCAG 2.4.4`): Ergänzt beschreibende QuickInfos, kürzt rohe lange URLs und meldet nichtssagende Linktexte.
- **Optionale Layout-Fixes**: Blocksatz → Linksbündig und Anhebung kleiner Schriftgrößen (< 10 pt → 11 pt).
