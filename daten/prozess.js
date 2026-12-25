/*
 * Inhalt des LCA Workflows als BPMN-Modell.
 *
 * Nur diese Datei wird für neue Inhalte geändert. Darstellung (assets/css) und Logik (assets/js)
 * bleiben gleich. Wie man Elemente, Flüsse, Bilder und Dokumente ergänzt, steht in README.md.
 * Nach jeder Änderung prüfen: node werkzeuge/pruefen.js
 *
 * Koordinaten: x und y sind die Mitte des Elements in Zeichnungseinheiten (wie Punkte im PDF).
 * Typen (BPMN 2.0):
 *   start, ende                     Start- und Endereignis
 *   benutzer, service, skript,      Aufgaben: von Hand am Computer, automatisch, Skript,
 *   manuell                         ohne Computer
 *   teilprozess                     zugeklappter Teilprozess, öffnet das Diagramm in «diagramm»
 *   gateway                         exklusives Gateway (Entscheid oder Zusammenführung)
 *   datenobjekt, datenspeicher      Datei bzw. Ablage oder Datenbank
 * Flüsse: art 'ablauf' (Sequenzfluss) oder 'daten' (Datenassoziation).
 */
window.PROZESS = {
  titel: 'LCA Workflow',
  untertitel: 'Ökobilanz des Tragwerks nach SIA 2032, von den Modelldaten bis zum Dashboard',
  stand: '25.12.2026',
  adresse: 'https://hedaatwg.github.io/lcawf/',   // Online-Adresse, für Links im PDF
  pdf: 'dokumente/lca-workflow-bpmn.pdf',         // erzeugt mit: python werkzeuge/pdf_erstellen.py
  einstieg: [
    'Das Diagramm zeigt den ganzen Ablauf in der Notation BPMN 2.0. Jede Bahn steht für eine Tätigkeit und das Programm, in dem sie stattfindet.',
    'Ein Klick auf ein Element zeigt, was dort passiert, wie man vorgeht und welche Unterlagen es gibt. Der Rundgang führt Schritt für Schritt durch den ganzen Ablauf.'
  ],
  unterlagen: [
    { titel: 'Repository ifc-to-excel (Skripte und Rechenregeln)', datei: 'https://github.com/HEDAatWG/ifc-to-excel', art: 'link' }
  ],
  rundgang: ['start', 'grundlagen', 'materialdatenbank', 'modell', 'export', 'modell-ifc', 'pruefen', 'qualitaet',
    'bcf', 'anpassen', 'datenexport', 'workbook', 'werte', 'skript', 'ergebnisse', 'anpassung', 'ablegen',
    'sharepoint', 'laden', 'vergleich', 'ende'],

  diagramme: {
    haupt: {
      titel: 'LCA Workflow',
      breite: 1250, hoehe: 800,
      lanes: [
        { id: 'modellierung', name: 'Modellierung', werkzeug: 'Revit', y0: 100, y1: 300, farbe: 1 },
        { id: 'oekobilanz', name: 'Prüfung und Aufbereitung', werkzeug: 'Excel', y0: 300, y1: 620, farbe: 2 },
        { id: 'auswertung', name: 'Auswertung', werkzeug: 'Power BI', y0: 620, y1: 760, farbe: 3 }
      ],
      elemente: [
        { id: 'start', typ: 'start', lane: 'oekobilanz', x: 140, y: 460, titel: 'Projektstart',
          text: 'Ein Projekt oder ein neuer Modellstand wird bilanziert. Der Ablauf läuft für jede Variante und jeden Stand einmal durch.' },

        { id: 'grundlagen', typ: 'benutzer', lane: 'oekobilanz', x: 226, y: 460, titel: 'Grundlagen bereitstellen',
          text: 'Die KBOB-Werte und die EPD-Werte werden vereinheitlicht und in der Materialdatenbank geführt. Dazu kommen die eBKP-H-Nummern, nach denen die Bauteile eingeteilt werden.',
          anleitung: [
            'KBOB-Ökobilanzdaten in der gewünschten Version bereitstellen.',
            'Fehlende Produkte mit EPD-Werten ergänzen.',
            'KBOB- und EPD-Werte in der Materialdatenbank vereinheitlichen.',
            'eBKP-H-Nummern für die Bauteile festlegen.'
          ] },

        { id: 'materialdatenbank', typ: 'datenspeicher', lane: 'oekobilanz', x: 140, y: 350, titel: 'Materialdatenbank',
          zeilen: ['Materialdatenbank', 'KBOB, EPD'], beschriftung: { x: 166, y: 346, anker: 'start' },
          text: 'Die vereinheitlichten Umweltkennwerte aus KBOB und EPD. Daraus kommt das Material für die Modellierung in Revit.' },

        { id: 'modell', typ: 'benutzer', lane: 'modellierung', x: 226, y: 240, titel: 'Modell in Revit erstellen',
          text: 'Das Gebäudemodell entsteht in Revit, mit dem Material aus der Materialdatenbank und den Bauteilen mit eBKP-H-Nummer.',
          anleitung: [
            'Materialien aus der Materialdatenbank verwenden. Die KBOB-Kennwerte gehören als Material-Eigenschaften (wg_KBOB_Oeko_…) zum Material.',
            'Jedem Bauteiltyp die eBKP-H-Nummer zuweisen.',
            'Wo bekannt, Bewehrungsgehalt (wg_Bewehrungsgehalt, kg/m³) und Lebensdauer (wg_Lebensdauer) eintragen.'
          ],
          werkzeuge: ['Autodesk Revit'] },

        { id: 'zusammen-modell', typ: 'gateway', lane: 'modellierung', x: 383, y: 240, titel: 'Zusammenführung',
          ohneBeschriftung: true,
          text: 'Hier treffen das neue Modell und das angepasste Modell zusammen. Beide gehen in den IFC-Export.' },

        { id: 'export', typ: 'service', lane: 'modellierung', x: 474, y: 240, titel: 'IFC exportieren',
          text: 'Revit exportiert das Modell als IFC4 im Design Transfer View. Andere Exporte, zum Beispiel der Reference View, enthalten die nötigen Daten nicht.',
          anleitung: [
            'In Revit als IFC4 Design Transfer View exportieren.',
            'Die Datei nach Projekt, Variante und Stand benennen, zum Beispiel Projekt_Variante1_Stand1.ifc.',
            'Die Datei im Projektordner auf SharePoint ablegen.'
          ],
          hinweise: ['Die IFC-Datei wird nach dem Export nie bearbeitet. Fehler werden im Modell in Revit behoben und neu exportiert.'],
          werkzeuge: ['Autodesk Revit, IFC-Export'],
          siehe: ['sharepoint'],
          unterlagen: [{ titel: 'IFC Materialkette DTV: so hängen Bauteil, Material und Code im IFC zusammen', datei: 'dokumente/ifc-materialkette-dtv.html', art: 'seite' }] },

        { id: 'modell-ifc', typ: 'datenobjekt', lane: 'oekobilanz', x: 390, y: 344, titel: 'Modell.ifc',
          beschriftung: { x: 371, y: 348, anker: 'end' },
          text: 'Die exportierte IFC-Datei, eine pro Variante und Stand. Wie Bauteil, Typ, Schichten, Profile, Material, Material-Eigenschaften und Assembly Code darin zusammenhängen, zeigt das Schema «IFC Materialkette DTV».',
          unterlagen: [{ titel: 'IFC Materialkette DTV', datei: 'dokumente/ifc-materialkette-dtv.html', art: 'seite' }] },

        { id: 'pruefen', typ: 'benutzer', lane: 'oekobilanz', x: 474, y: 460, titel: 'IFC im Viewer prüfen',
          text: 'Die IFC-Datei wird im IFC Viewer von Flinker direkt in Excel geprüft, bevor Daten exportiert werden. Eine Auswahl im 3D-Viewer hebt die passenden Zeilen in Excel hervor und umgekehrt.',
          anleitung: [
            'Excel öffnen und im Menüband «IFC Viewer» (Flinker Add-in) starten.',
            'Die IFC-Datei aus dem Projektordner laden.',
            'Modell und Daten prüfen.',
            'Gefundene Mängel als Topic erfassen.'
          ],
          werkzeuge: ['Microsoft Excel', 'Flinker IFC Viewer for Excel'],
          unterlagen: [{ titel: 'Flinker: IFC Viewer Add-in für Excel (Dokumentation)', datei: 'https://docs.flinker.app/docs/ifc-viewer-for-microsoft-excel.html', art: 'link' }] },

        { id: 'qualitaet', typ: 'gateway', lane: 'oekobilanz', x: 590, y: 460, titel: 'Qualität ok?',
          beschriftung: { x: 590, y: 497, anker: 'middle' },
          text: 'Stimmt die Qualität des Modells, geht es weiter zum Datenexport. Sonst werden die Mängel als BCF-Datei an die Modellierung zurückgegeben.' },

        { id: 'bcf', typ: 'benutzer', lane: 'oekobilanz', x: 590, y: 354, titel: 'Topics erfassen, BCF speichern',
          text: 'Mängel werden im IFC Viewer als Topics erfasst und als BCF-Datei gespeichert. Die modellierende Person passt das Modell danach in Revit an.',
          anleitung: [
            'Im IFC Viewer «Add topic» wählen.',
            'Titel, Typ «Issue», Status, Zuständigkeit und Beschreibung ausfüllen, wenn nötig einen Viewpoint ergänzen.',
            'Mit «Save topics» die BCF-Datei speichern und der modellierenden Person geben.'
          ],
          hinweise: ['Revit öffnet BCF-Dateien nur mit einem Plugin, zum Beispiel dem BCF Manager von BIMcollab. Vorher die BCF-Version prüfen (2.1 oder 3.0).'],
          werkzeuge: ['Flinker IFC Viewer for Excel'] },

        { id: 'bcf-datei', typ: 'datenobjekt', lane: 'oekobilanz', x: 703, y: 352, titel: 'BCF-Datei',
          beschriftung: { x: 722, y: 356, anker: 'start' },
          text: 'Die Topics mit den Mängeln, die in Revit behoben werden müssen.' },

        { id: 'anpassen', typ: 'benutzer', lane: 'modellierung', x: 590, y: 240, titel: 'Modell anpassen',
          text: 'Die modellierende Person öffnet die BCF-Datei in Revit, behebt die Mängel und gibt das Modell erneut als IFC aus.',
          anleitung: ['BCF-Datei in Revit öffnen.', 'Die Topics abarbeiten und den Status nachführen.', 'Das Modell neu exportieren.'],
          werkzeuge: ['Autodesk Revit', 'BCF-Plugin für Revit'] },

        { id: 'datenexport', typ: 'benutzer', lane: 'oekobilanz', x: 688, y: 460, titel: 'Daten exportieren',
          zeilen: ['Daten exportieren', '(Voreinstellung)'],
          text: 'Stimmt die Qualität, werden die nötigen Daten mit einer Voreinstellung direkt ins Excel-Workbook exportiert.',
          hinweise: ['Das Office-Skript «Aktualisieren» liest die Tabellen Elemente, Bauteil_Material, Materialien und Profiles. Der Export muss diese Tabellen mit denselben Spaltennamen liefern.'] },

        { id: 'workbook', typ: 'datenobjekt', lane: 'oekobilanz', x: 688, y: 550, titel: 'Excel-Workbook',
          text: 'Die Ökobilanz-Mappe, eine pro Variante und Stand. Sie enthält die Rohtabellen aus dem IFC, das Blatt «Annahmen» mit den Eingaben und die Ergebnistabellen des Office-Skripts.' },

        { id: 'zusammen-werte', typ: 'gateway', lane: 'oekobilanz', x: 770, y: 460, titel: 'Zusammenführung',
          ohneBeschriftung: true,
          text: 'Hier treffen der erste Durchgang und jede weitere Anpassung zusammen.' },

        { id: 'werte', typ: 'benutzer', lane: 'oekobilanz', x: 854, y: 460, titel: 'Werte anpassen',
          text: 'Werte, die im Modell fehlen, werden in Excel eingegeben: Ständeranteil bei Holzrahmenwänden, Material der Armierung, Aushubvolumen, Folienmaterial, Fläche Baugrubenabschluss und Energiebezugsfläche.',
          anleitung: [
            'Im Blatt «Annahmen» die Vorgaben setzen, zum Beispiel Armierungsstahl und Holzständeranteil.',
            'Eingaben in den gelben Spalten machen.'
          ],
          hinweise: ['Farben der Mappe: Eingaben gelb (#FFFFCC), Zwischenergebnisse grau (#F2F2F2), Ergebnisse grün (#CCFFCC).'],
          werkzeuge: ['Microsoft Excel'] },

        { id: 'skript', typ: 'teilprozess', lane: 'oekobilanz', x: 970, y: 460, titel: 'Office-Skript «Aktualisieren»',
          zeilen: ['Office-Skript', '«Aktualisieren»'], diagramm: 'office-skript',
          text: 'Das Office-Skript rechnet aus Rohtabellen, Annahmen und Eingaben vier Tabellen: Materialliste, Bauteilkatalog, Bauteile und Masterliste. Eingaben bleiben beim Aktualisieren erhalten.',
          anleitung: ['In Excel «Automatisieren › Aktualisieren» ausführen.', 'Die Kurzfassung im Ausgabefenster lesen.'],
          hinweise: ['Office-Skripte liegen nicht in der Mappe, sondern als .osts-Datei. Im SharePoint-Ordner «Office-Skripte» sind sie für alle zugänglich.'],
          siehe: ['sharepoint'],
          werkzeuge: ['Microsoft Excel, Automatisieren'],
          unterlagen: [{ titel: 'Office-Skript Aktualisieren.ts (GitHub)', datei: 'https://github.com/HEDAatWG/ifc-to-excel/blob/main/office_scripts/Aktualisieren.ts', art: 'link' },
            { titel: 'Rechenregeln der Ökobilanz-Mappe (GitHub)', datei: 'https://github.com/HEDAatWG/ifc-to-excel/blob/main/docs/Rechenregeln.md', art: 'link' }] },

        { id: 'ergebnisse', typ: 'benutzer', lane: 'oekobilanz', x: 1086, y: 460, titel: 'Ergebnisse prüfen',
          text: 'Die Ergebnisse werden geprüft. Materialliste und Bauteilkatalog lassen sich übersteuern, zum Beispiel über die KBOB-Auswahl, die Schichtdicke oder die Lebensdauer.',
          anleitung: [
            'Status und Prüfhinweise in Materialliste und Bauteilen durchgehen.',
            'Die QS-Prüfungen der Mappe kontrollieren.',
            'Wenn nötig in Materialliste oder Bauteilkatalog übersteuern und das Skript erneut ausführen.'
          ] },

        { id: 'anpassung', typ: 'gateway', lane: 'oekobilanz', x: 1172, y: 460, titel: 'Anpassung nötig?',
          zeilen: ['Anpassung', 'nötig?'], beschriftung: { x: 1164, y: 509, anker: 'end' },
          text: 'Muss noch etwas angepasst werden, geht es zurück zu «Werte anpassen». Sonst wird die Datei abgelegt.' },

        { id: 'ablegen', typ: 'benutzer', lane: 'oekobilanz', x: 900, y: 555, titel: 'Excel-Datei ablegen',
          text: 'Die geprüfte Mappe wird im Projektordner auf SharePoint abgelegt, neben der IFC-Datei mit demselben Namen.',
          anleitung: ['Die Mappe wie die IFC-Datei benennen, zum Beispiel Projekt_Variante1_Stand1.xlsx.', 'Im Projektordner auf SharePoint speichern.'],
          siehe: ['sharepoint'] },

        { id: 'sharepoint', typ: 'datenspeicher', lane: 'oekobilanz', x: 785, y: 555, titel: 'SharePoint-Ordner',
          beschriftung: { x: 782, y: 600, anker: 'start' },
          text: 'Die Ablage aller Projekte auf SharePoint. Jedes Projekt hat einen eigenen Ordner, alle gleich aufgebaut. Die Office-Skripte liegen in einem eigenen Ordner, damit alle sie ausführen können.',
          anleitung: [
            'Für ein neues Projekt einen Projektordner anlegen, aufgebaut wie die bestehenden.',
            'Pro Variante und Stand eine .ifc und eine .xlsx mit demselben Namen ablegen: Projekt_VarianteN_StandM.',
            'Projekt.pbix liegt im Projektordner und liest alle .xlsx dieses Ordners.'
          ],
          dateien: [['.ifc', 'IFC-Export aus Revit'], ['.xlsx', 'geprüfte Excel-Datei'], ['.pbix', 'Power BI, liest alle .xlsx'], ['.osts', 'Office-Skript, im Ordner Office-Skripte']],
          baum: 'SharePoint/\n├── Office-Skripte/\n├── Projektordner_1/\n│   ├── Projekt.pbix\n│   ├── Projekt_Variante1_Stand1.ifc\n│   ├── Projekt_Variante1_Stand1.xlsx\n│   ├── Projekt_Variante1_Stand2.ifc\n│   ├── Projekt_Variante1_Stand2.xlsx\n│   ├── Projekt_Variante2_Stand1.ifc\n│   ├── Projekt_Variante2_Stand1.xlsx\n│   ├── Projekt_Variante2_Stand2.ifc\n│   └── Projekt_Variante2_Stand2.xlsx\n├── Projektordner_2/\n└── …' },

        { id: 'laden', typ: 'service', lane: 'auswertung', x: 900, y: 690, titel: 'Daten laden',
          text: 'Power BI liest mit dem Connector «SharePoint-Ordner» alle Excel-Dateien des Projektordners und fasst Dateien mit gleichem Aufbau zusammen.',
          anleitung: ['In Projekt.pbix die Daten aktualisieren.', 'Im Power Query nach Projektordner und Endung .xlsx filtern.'],
          hinweise: ['Power BI übernimmt die Spalten der ersten Datei als Vorlage. Prüfen, ob Spalten fehlen, die nur in anderen Dateien vorkommen.'],
          werkzeuge: ['Microsoft Power BI'],
          siehe: ['sharepoint'],
          unterlagen: [{ titel: 'Microsoft: Connector SharePoint-Ordner', datei: 'https://learn.microsoft.com/power-query/connectors/sharepointfolder', art: 'link' }] },

        { id: 'vergleich', typ: 'benutzer', lane: 'auswertung', x: 1040, y: 690, titel: 'Varianten und Stände vergleichen',
          zeilen: ['Varianten und', 'Stände vergleichen'],
          text: 'Im Dashboard werden Varianten und Stände verglichen, aufbereitet für die jeweiligen Adressaten.',
          anleitung: [
            'Kennzahlen lesen: THGE / m²·a, THGE / m³·a, THGE / m³, THGE gesamt, biogener Kohlenstoff (informativ).',
            'Zur Einordnung Projektdaten, Änderungen in Excel und Modellgenauigkeit beachten.',
            'Ansichten nutzen: 3D, Karte, Betrachtungszeitraum, Diagramme.'
          ],
          werkzeuge: ['Microsoft Power BI'] },

        { id: 'ende', typ: 'ende', lane: 'auswertung', x: 1147, y: 690, titel: 'Dashboard bereit',
          text: 'Die Ergebnisse der Variante bzw. des Standes stehen im Dashboard zur Verfügung.' }
      ],
      fluesse: [
        { von: 'start', nach: 'grundlagen' },
        { von: 'grundlagen', nach: 'modell', punkte: [[262, 429], [262, 271]] },
        { von: 'modell', nach: 'zusammen-modell' },
        { von: 'zusammen-modell', nach: 'export' },
        { von: 'export', nach: 'pruefen' },
        { von: 'pruefen', nach: 'qualitaet' },
        { von: 'qualitaet', nach: 'bcf', label: 'nein', labelBei: [597, 428, 'start'] },
        { von: 'bcf', nach: 'anpassen' },
        { von: 'anpassen', nach: 'zusammen-modell', punkte: [[590, 209], [590, 160], [383, 160], [383, 220]] },
        { von: 'qualitaet', nach: 'datenexport', label: 'ja', labelBei: [621, 453, 'middle'] },
        { von: 'datenexport', nach: 'zusammen-werte' },
        { von: 'zusammen-werte', nach: 'werte' },
        { von: 'werte', nach: 'skript' },
        { von: 'skript', nach: 'ergebnisse' },
        { von: 'ergebnisse', nach: 'anpassung' },
        { von: 'anpassung', nach: 'zusammen-werte', label: 'ja', labelBei: [1165, 428, 'end'], punkte: [[1172, 440], [1172, 385], [770, 385], [770, 440]] },
        { von: 'anpassung', nach: 'ablegen', label: 'nein', labelBei: [1178, 540, 'start'], punkte: [[1172, 480], [1172, 555], [952, 555]] },
        { von: 'ablegen', nach: 'laden' },
        { von: 'laden', nach: 'vergleich' },
        { von: 'vergleich', nach: 'ende' },

        { art: 'daten', von: 'grundlagen', nach: 'materialdatenbank', punkte: [[192, 429], [155, 368]] },
        { art: 'daten', von: 'materialdatenbank', nach: 'modell', punkte: [[140, 332], [140, 240], [174, 240]] },
        { art: 'daten', von: 'export', nach: 'modell-ifc', punkte: [[444, 271], [403, 327]] },
        { art: 'daten', von: 'modell-ifc', nach: 'pruefen', punkte: [[403, 361], [440, 429]] },
        { art: 'daten', von: 'bcf', nach: 'bcf-datei', punkte: [[642, 352], [690, 352]] },
        { art: 'daten', von: 'bcf-datei', nach: 'anpassen', punkte: [[703, 335], [703, 240], [642, 240]] },
        { art: 'daten', von: 'datenexport', nach: 'workbook', punkte: [[688, 491], [688, 533]] },
        { art: 'daten', von: 'ablegen', nach: 'sharepoint', punkte: [[848, 555], [805, 555]] },
        { art: 'daten', von: 'sharepoint', nach: 'laden', punkte: [[775, 573], [775, 690], [848, 690]] }
      ]
    },

    'office-skript': {
      titel: 'Office-Skript «Aktualisieren»',
      breite: 900, hoehe: 400,
      lanes: [{ id: 'skript-bahn', name: 'Office-Skript', werkzeug: 'Excel', y0: 40, y1: 370, farbe: 2 }],
      elemente: [
        { id: 'skript-start', typ: 'start', lane: 'skript-bahn', x: 150, y: 205, titel: 'Skript gestartet',
          text: 'Das Skript wird in Excel über «Automatisieren › Aktualisieren» gestartet.' },
        { id: 'lesen', typ: 'skript', lane: 'skript-bahn', x: 270, y: 205, titel: 'Daten lesen',
          text: 'Das Skript liest Rohtabellen, Annahmen, Spaltenzuordnung, KBOB-Liste, SIA 2032 Anhang C und die Eingaben in Materialliste und Bauteilkatalog. Jede Tabelle mit wenigen Abfragen.' },
        { id: 'rechnen', typ: 'skript', lane: 'skript-bahn', x: 410, y: 205, titel: 'Rechnen ohne Excel',
          text: 'Gerechnet wird nur mit den gelesenen Daten. Wo das Modell einen Wert hat, gilt er. Eine Eingabe übersteuert ihn. Fehlt er, wird er wo möglich aus der KBOB-Liste ergänzt.' },
        { id: 'schreiben', typ: 'skript', lane: 'skript-bahn', x: 550, y: 205, titel: 'Tabellen schreiben',
          text: 'Die vier Tabellen werden als Werte geschrieben, ohne Formeln. Die Tabellen bleiben bestehen, nur die Zahl ihrer Zeilen ändert sich.' },
        { id: 'dropdowns', typ: 'skript', lane: 'skript-bahn', x: 690, y: 205, titel: 'Dropdowns setzen',
          text: 'Die Auswahllisten der Eingabespalten werden neu gesetzt, zum Beispiel KBOB-Kategorie und KBOB-Material.' },
        { id: 'skript-ende', typ: 'ende', lane: 'skript-bahn', x: 800, y: 205, titel: 'Tabellen aktuell',
          text: 'Alle Ergebnistabellen sind aktuell. Eine Kurzfassung steht im Ausgabefenster des Skripts.' },

        { id: 'in-roh', typ: 'datenobjekt', lane: 'skript-bahn', x: 180, y: 112, titel: 'Rohtabellen', beschriftung: { x: 180, y: 84, anker: 'middle' },
          text: 'Elemente, Bauteil_Material, Materialien und Profiles aus dem IFC.' },
        { id: 'in-annahmen', typ: 'datenobjekt', lane: 'skript-bahn', x: 250, y: 112, titel: 'Annahmen', beschriftung: { x: 250, y: 84, anker: 'middle' },
          text: 'Das Blatt mit den Vorgaben, zum Beispiel KBOB-Version, Mengenquelle, Armierungsstahl und Holzständeranteil.' },
        { id: 'in-kbob', typ: 'datenobjekt', lane: 'skript-bahn', x: 320, y: 112, titel: 'KBOB-Liste', beschriftung: { x: 320, y: 84, anker: 'middle' },
          text: 'KBOB-Ökobilanzdaten in mehreren Versionen und SIA 2032 Anhang C für die Lebensdauer.' },
        { id: 'in-eingaben', typ: 'datenobjekt', lane: 'skript-bahn', x: 390, y: 112, titel: 'Eingaben', beschriftung: { x: 390, y: 84, anker: 'middle' },
          text: 'Die gelben Eingabespalten in Materialliste und Bauteilkatalog. Sie bleiben beim Aktualisieren erhalten.' },

        { id: 't-materialliste', typ: 'datenobjekt', lane: 'skript-bahn', x: 445, y: 305, titel: 'Materialliste',
          text: 'Ein Material pro Zeile: Modellwerte, KBOB-Ergänzung, Eingaben und die verwendeten Kennwerte mit Quelle.' },
        { id: 't-bauteilkatalog', typ: 'datenobjekt', lane: 'skript-bahn', x: 515, y: 305, titel: 'Bauteilkatalog', beschriftung: { x: 515, y: 345, anker: 'middle' },
          text: 'Ein Bauteiltyp mit einer Schicht oder einem Profil pro Zeile. Material und Lebensdauer lassen sich übersteuern.' },
        { id: 't-bauteile', typ: 'datenobjekt', lane: 'skript-bahn', x: 585, y: 305, titel: 'Bauteile',
          text: 'Ein Bauteil pro Zeile: Volumen, Fläche, Quellen, Abweichungen, Summen und Prüfhinweis.' },
        { id: 't-masterliste', typ: 'datenobjekt', lane: 'skript-bahn', x: 655, y: 305, titel: 'Masterliste',
          text: 'Ein Bauteil mit einer Schicht oder einem Profil pro Zeile, dazu Bewehrung und Holzständer als eigene Zeilen. Grundlage aller Summen.' }
      ],
      fluesse: [
        { von: 'skript-start', nach: 'lesen' },
        { von: 'lesen', nach: 'rechnen' },
        { von: 'rechnen', nach: 'schreiben' },
        { von: 'schreiben', nach: 'dropdowns' },
        { von: 'dropdowns', nach: 'skript-ende' },
        { art: 'daten', von: 'in-roh', nach: 'lesen' },
        { art: 'daten', von: 'in-annahmen', nach: 'lesen' },
        { art: 'daten', von: 'in-kbob', nach: 'lesen' },
        { art: 'daten', von: 'in-eingaben', nach: 'lesen' },
        { art: 'daten', von: 'schreiben', nach: 't-materialliste' },
        { art: 'daten', von: 'schreiben', nach: 't-bauteilkatalog' },
        { art: 'daten', von: 'schreiben', nach: 't-bauteile' },
        { art: 'daten', von: 'schreiben', nach: 't-masterliste' }
      ]
    }
  }
};
