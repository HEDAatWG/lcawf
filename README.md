# LCA Workflow

Alles Technische der Bachelorarbeit «Ökobilanz des Tragwerks nach SIA 2032, von den Modelldaten zum
Dashboard»: das interaktive Prozessmodell (BPMN 2.0, ISO/IEC 19510), die Office-Skripte der Excel-Mappe und ihre
Dokumentation. Die Seite dient als Übersicht und als Anleitung für neue Nutzerinnen und Nutzer.

Online: <https://hedaatwg.github.io/lcawf/>

## Aufbau

| Ordner / Datei | Inhalt | Ändern für neue Inhalte? |
|---|---|---|
| `index.html` | Seitengerüst des Prozessmodells | nein |
| `assets/css/style.css` | Gestaltung, hell und dunkel | nein |
| `assets/js/app.js` | zeichnet das BPMN-Diagramm, Detailfeld, Rundgang, Zoom | nein |
| `daten/prozess.js` | **der ganze Inhalt**: Bahnen, Elemente, Flüsse, Texte, Unterlagen | **ja** |
| `dokumente/` | Unterlagen, die zu einem Element gehören (HTML-Seiten, PDF) | ja |
| `bilder/` | Bilder für das Detailfeld (PNG, JPG, WebP, SVG) | ja |
| `werkzeuge/pruefen.js` | prüft `daten/prozess.js` vor dem Hochladen | nein |
| `dokumente/bpmn/` | das Modell als BPMN-Dateien (XML nach ISO/IEC 19510), nie von Hand ändern | nein |
| `werkzeuge/bpmn_erstellen.js` | erzeugt `dokumente/bpmn/` aus `daten/prozess.js` | nein |
| `werkzeuge/pdf_erstellen.py` | erzeugt das BPMN-PDF aus `daten/prozess.js` | nein |
| `werkzeuge/bilder_erstellen.py` | erzeugt aus `daten/prozess.js` die nummerierten Teilbilder und das Word-Dokument in `dokumente/prozessbilder/` | nein |
| `werkzeuge/skript_zu_pdf.py` | druckt das Office-Skript als PDF, nach jeder Änderung an `Aktualisieren.ts` | nein |
| `werkzeuge/md_zu_pdf.py` | erzeugt ein PDF aus einer Markdown-Datei in `dokumente/` | nein |
| `ids/lca-modellpruefung.ids` | IDS-Datei für den Flinker IFC Viewer: eBKP-H-Nummer, Ökowerte mit Rohdichte, Material je Bauteil und Schicht | ja |
| `office-skripte/` | Quellcode der Office-Skripte (TypeScript), siehe [`office-skripte/README.md`](office-skripte/README.md) | ja |

Wichtige Dokumente in `dokumente/`:

| Datei | Inhalt |
|---|---|
| `lca-workflow-bpmn.pdf` | Prozessmodell mit Beschreibung aller Schritte (erzeugt) |
| `office-skript-aktualisieren.pdf` | Code von «Aktualisieren» zum Ausdrucken, mit Inhalt und Zeilennummern (erzeugt) |
| `office-skripte.md` / `.pdf` | Einführung in Office-Skripte und TypeScript, das Skript «Aktualisieren» |
| `rechenregeln.md` | Rechenregeln der Ökobilanz-Mappe, umgesetzt in «Aktualisieren» |
| `iso-19650-cde.html` | Rollen und CDE-Zustände nach ISO 19650 im Workflow |
| `ifc-materialkette-dtv.html` | wie Bauteil, Material und Code im Revit-IFC (DTV) zusammenhängen |

Nach jeder Änderung prüfen, das PDF neu erzeugen und im Browser ansehen:

```
node werkzeuge/pruefen.js
python werkzeuge/pdf_erstellen.py
python werkzeuge/bilder_erstellen.py
```

Das PDF (`dokumente/lca-workflow-bpmn.pdf`, auf der Seite im Menü «Download») entsteht aus derselben
Datendatei: Diagramme mit nummerierten Schritten, Legende und eine Beschreibung aller Schritte.
So lässt sich der Prozess auch nur mit dem PDF verstehen. Das Skript braucht Node.js und
`pip install reportlab`. `pruefen.js` meldet, wenn das PDF älter ist als die Daten.

Im selben Menü stehen die vier BPMN-Dateien aus `dokumente/bpmn/`. Kommt ein Diagramm dazu, in
`index.html` eine Zeile ergänzen.

`pruefen.js` setzt ausserdem die Versionsnummer `?v=…` in `index.html`. So lädt der Browser nach
einer Änderung die neuen Dateien und nicht alte aus seinem Zwischenspeicher.

`index.html` lässt sich direkt per Doppelklick öffnen, ein Webserver ist nicht nötig.

Das PDF zu den Office-Skripten nach einer Änderung an `dokumente/office-skripte.md` neu erzeugen:

```
python werkzeuge/md_zu_pdf.py dokumente/office-skripte.md
```

### Modell prüfen (IDS)

`ids/lca-modellpruefung.ids` im Flinker IFC Viewer importieren und eine Prüfung anhaken: grün = erfüllt,
rot = nicht erfüllt. Prüfung 1 (eBKP-H-Nummer) und 3 (Material je Bauteil) färben die
Bauteile im 3D-Modell. Prüfung 2 (Ökowerte je Material) und 4 (Material je Schicht) färben nur die Tabelle,
weil Materialien und Schichten keine eigene Geometrie haben.

Excel-Dateien und IFC-Modelle gehören nicht ins Repository (Projektdaten, Namen von Autorinnen und Autoren).
Sie liegen nur lokal im Ordner `lokal/`, den Git ignoriert:

| Ordner | Inhalt |
|---|---|
| `lokal/modelle/` | IFC-Modelle |
| `lokal/exporte/` | Exporte aus dem IFC Viewer |
| `lokal/vorlagen/` | aktuelle Excel-Vorlage und Power-BI-Vorlage |
| `lokal/mappen/` | aktuelle Projektmappen |
| `lokal/alt/` | frühere Vorlagen und Mappen |

## Element ergänzen

Ein Element ist ein Eintrag in `elemente` eines Diagramms in `daten/prozess.js`:

```js
{ id: 'export', typ: 'service', lane: 'modellierung', x: 474, y: 240, titel: 'IFC exportieren',
  text: 'Was hier passiert, in ein bis zwei Sätzen.',
  anleitung: ['Erster Schritt.', 'Zweiter Schritt.'],          // nummerierte Anleitung
  hinweise: ['Wichtiger Hinweis.'],                              // gelb hervorgehoben
  offen: ['Was noch geklärt werden muss.'],                     // «Noch offen», pruefen.js meldet es
  werkzeuge: ['Autodesk Revit'],
  bilder: [{ datei: 'bilder/ifc-export-einstellungen.png', text: 'Export-Einstellungen in Revit' }],
  unterlagen: [{ titel: 'IFC Materialkette DTV', datei: 'dokumente/ifc-materialkette-dtv.html', art: 'seite' }] }
```

- `id`: nur Kleinbuchstaben, Ziffern und `-`. Sie steht in der Adresse, z. B. `index.html#export`,
  und lässt sich so aus der Arbeit direkt verlinken.
- `typ` (BPMN): `start`, `ende`, `benutzer` (von Hand am Computer), `service` (automatisch),
  `skript`, `manuell` (ohne Computer), `teilprozess`, `aufruf`, `gateway` (exklusiv), `datenobjekt`, `datenspeicher`.
- `x`, `y`: Mitte des Elements. Eine Aufgabe ist 104 × 62 gross, ein Gateway 40 × 40.
- `zeilen`: optional, bricht den Titel von Hand um, z. B. `['Daten exportieren', '(Voreinstellung)']`.
- `beschriftung`: optional für Gateways, Ereignisse und Daten: `{ x, y, anker: 'start' | 'middle' | 'end' }`.
- `baum`: optional, ein Ordner- oder Dateibaum als Text (siehe `sharepoint`).
- `dateien`: optional, Dateitypen mit Erklärung, z. B. `[['.ifc', 'IFC-Export aus Revit']]`.
- `sammlung: true`: bei einem Datenobjekt, zeichnet das BPMN-Zeichen für mehrere Dateien.
- `siehe`: optional, ids anderer Elemente, auf die das Detailfeld unter «Siehe auch» verweist.

Unterlagen (`art`): `seite` und `bild` öffnen sich in einem Fenster auf der Seite, `pdf` und `link`
in einem neuen Tab.

## Fluss ergänzen

```js
{ von: 'pruefen', nach: 'qualitaet' }                                   // Ablauf, gerade Linie
{ von: 'qualitaet', nach: 'bcf', label: 'nein', labelBei: [597, 428, 'start'] }
{ von: 'anpassen', nach: 'zusammen-modell', punkte: [[590, 209], [590, 160], [383, 160], [383, 220]] }
{ art: 'daten', von: 'export', nach: 'modell-ifc' }                     // Daten lesen oder schreiben
```

Ohne `punkte` wird ein Ablauf gerade bzw. mit einem Knick gezeichnet. Für Schleifen und Umwege die
Punkte selbst angeben: erster Punkt auf dem Rand der Quelle, letzter auf dem Rand des Ziels.

## Teilprozess ergänzen

1. Unter `diagramme` ein neues Diagramm mit eigener id, Bahnen, Elementen und Flüssen anlegen
   (Vorlage: `office-skript`).
2. Im übergeordneten Diagramm ein Element mit `typ: 'teilprozess'` und `diagramm: '<id>'` setzen.
   Wird derselbe Ablauf an mehreren Stellen gebraucht, überall `typ: 'aufruf'` verwenden.

Der Ablauf öffnet sich über das Detailfeld oder mit Doppelklick, die Adresse ist `#<id>`.

## Regeln für das BPMN

Massgebend ist ISO/IEC 19510:2013 (BPMN 2.0.1). Die Namensregeln stammen aus Freund/Rücker,
«Praxishandbuch BPMN», 7. Auflage. Die Norm schreibt keine Namen vor.

| Regel | Quelle |
|---|---|
| Zwischen dem Namen einer Bahn und ihrem Inhalt steht keine Linie, beim Pool schon | Norm 10.8 und 9.3 |
| Ein mehrmals gebrauchter Ablauf ist eine Aufruf-Aktivität mit dickem Rand | Norm 10.3.6, Buch 2.8.2 |
| Ein Pool enthält genau einen Prozess, unabhängige Abläufe haben eigene Pools | Norm 9.3 |
| Mehrere Wege in dieselbe Aufgabe werden vorher mit einem Gateway zusammengeführt | Norm 10.3 (empfohlen) |
| Startereignis ohne Eingang, Endereignis ohne Ausgang, beide immer zusammen | Norm 10.5.2 und 10.5.3 |
| Ein Gateway verzweigt oder führt zusammen, für beides zwei Gateways | Norm 10.6.1, Buch 2.3.1 |
| Fortsetzung in einem anderen Bild der Arbeit: Link-Ereignis, Doppelkreis mit Pfeil, beide Enden gleich benannt | Norm 10.5.4, Buch 2.6.8 |
| Zustand eines Datenobjekts in eckigen Klammern, z. B. «Excel-Mappe [abgefüllt]» | Norm 10.4.1 |
| Aufgaben heissen Objekt + Verb («IFC exportieren»), Ereignisse Objekt + Zustand («Projekt bereit») | Buch 2.2 und 6.1.3 |
| Gateway als Frage, jede Antwort steht an ihrem Ausgang | Buch 2.3.1 |

DMN wird bewusst nicht verwendet. Die vier Entscheide im Ablauf sind einfache Ja/Nein- oder
Dreifach-Fragen, die eine Person beantwortet. Dafür genügt das Gateway (Buch 4.6.8). Die einzigen
mehrstufigen Regeln, zum Beispiel woher ein Kennwert kommt, stehen in `dokumente/rechenregeln.md`
und laufen im Office-Skript.

Die Schrittnummern, die Farben und die Zeile mit den Werkzeugen sind Ergänzungen, die die Norm
erlaubt (2.2.3 und 7.5). `pruefen.js` prüft die Verbindungsregeln und den mehrmals gebrauchten Ablauf.

## Nummern der Schritte

`abschnitte` in `daten/prozess.js` legt die Nummern fest: 5.3 ist der dritte Schritt im fünften Abschnitt.
Die Seite, das PDF und die Bilder lesen sie von dort, sie sind also überall gleich. Eine neue Aufgabe oder
einen neuen Entscheid im passenden Abschnitt eintragen, dazu im Rundgang und mit der Lage im Bild in
`werkzeuge/bilder_erstellen.py`. `pruefen.js` meldet Schritte ohne Nummer.

## Rundgang

`rundgang` in `daten/prozess.js` legt die Reihenfolge fest, in der neue Nutzer durch den Ablauf
geführt werden. Neue Elemente an der passenden Stelle einfügen.
