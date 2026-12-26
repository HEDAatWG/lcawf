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
 *   datenobjekt, datenspeicher      Datei bzw. Ablage oder Datenbank (sammlung: true = mehrere Dateien)
 * Flüsse: art 'ablauf' (Sequenzfluss) oder 'daten' (Datenassoziation).
 */
window.PROZESS = {
  titel: 'LCA Workflow',
  untertitel: 'Ökobilanz des Tragwerks nach SIA 2032, von den Modelldaten bis zum Dashboard',
  stand: '26.12.2026',
  adresse: 'https://hedaatwg.github.io/lcawf/',   // Online-Adresse, für Links im PDF
  pdf: 'dokumente/lca-workflow-bpmn.pdf',         // erzeugt mit: python werkzeuge/pdf_erstellen.py
  einstieg: [
    'Das Diagramm zeigt den ganzen Ablauf in der Notation BPMN 2.0. Jede Bahn steht für eine Tätigkeit und das Programm, in dem sie stattfindet.',
    'Ein Klick auf ein Element zeigt, was dort passiert, wie man vorgeht und welche Unterlagen es gibt. Der Rundgang führt Schritt für Schritt durch den ganzen Ablauf.'
  ],
  unterlagen: [
    { titel: 'Repository ifc-to-excel (Skripte und Rechenregeln)', datei: 'https://github.com/HEDAatWG/ifc-to-excel', art: 'link' }
  ],
  rundgang: ['start', 'grundlagen', 'materialdatenbank', 'modell', 'export', 'sharepoint-ifc', 'modell-ifc', 'vorlage',
    'viewer', 'ids', 'abfuellen', 'kontrolle', 'qualitaet', 'bcf', 'anpassen', 'werte', 'skript', 'ergebnisse',
    'anpassung', 'ablegen', 'sharepoint', 'pbi-vorlage', 'laden', 'vergleich', 'ende'],

  diagramme: {
    haupt: {
      titel: 'LCA Workflow',
      breite: 1900, hoehe: 840,
      lanes: [
        { id: 'modellierung', name: 'Modellierung', werkzeug: 'Revit', y0: 100, y1: 300, farbe: 1 },
        { id: 'oekobilanz', name: 'Prüfung und Aufbereitung', werkzeug: 'Excel', y0: 300, y1: 620, farbe: 2 },
        { id: 'auswertung', name: 'Auswertung', werkzeug: 'Power BI', y0: 620, y1: 780, farbe: 3 }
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
          text: 'Revit exportiert das Modell als IFC4 im Design Transfer View und legt die Datei im SharePoint-Ordner des Projekts ab. Andere Exporte, zum Beispiel der Reference View, enthalten die nötigen Daten nicht.',
          anleitung: [
            'In Revit als IFC4 Design Transfer View exportieren.',
            'Die Datei nach Projekt, Variante und Stand benennen, zum Beispiel Projekt_Variante1_Stand1.ifc.',
            'Die Datei im Projektordner auf SharePoint ablegen, im selben Ordner wie später die Excel-Datei.'
          ],
          hinweise: ['Die IFC-Datei wird nach dem Export nie bearbeitet. Fehler werden im Modell in Revit behoben und neu exportiert.'],
          werkzeuge: ['Autodesk Revit, IFC-Export'],
          siehe: ['sharepoint'],
          unterlagen: [{ titel: 'IFC Materialkette DTV: so hängen Bauteil, Material und Code im IFC zusammen', datei: 'dokumente/ifc-materialkette-dtv.html', art: 'seite' }] },

        { id: 'sharepoint-ifc', typ: 'datenspeicher', lane: 'oekobilanz', x: 400, y: 350, titel: 'SharePoint-Ordner',
          beschriftung: { x: 400, y: 384, anker: 'middle' },
          text: 'Derselbe SharePoint-Ordner wie bei der Ablage der Excel-Datei. Die IFC-Datei liegt im Projektordner neben der Excel-Datei mit demselben Namen.',
          siehe: ['sharepoint'] },

        { id: 'modell-ifc', typ: 'datenobjekt', lane: 'oekobilanz', x: 560, y: 350, titel: 'Modell.ifc',
          beschriftung: { x: 579, y: 354, anker: 'start' },
          text: 'Die exportierte IFC-Datei, eine pro Variante und Stand. Wie Bauteil, Typ, Schichten, Profile, Material, Material-Eigenschaften und Assembly Code darin zusammenhängen, zeigt das Schema «IFC Materialkette DTV».',
          unterlagen: [{ titel: 'IFC Materialkette DTV', datei: 'dokumente/ifc-materialkette-dtv.html', art: 'seite' }] },

        { id: 'vorlage', typ: 'benutzer', lane: 'oekobilanz', x: 474, y: 460, titel: 'Excel-Vorlage öffnen',
          text: 'Für jede Variante und jeden Stand wird die Excel-Vorlage des Workflows geöffnet. Sie enthält die Tabellen, das Abfüll-Skript und die Auswertung.',
          anleitung: ['Die Excel-Vorlage des Workflows öffnen.', 'Als neue Datei speichern, benannt wie die IFC-Datei, zum Beispiel Projekt_Variante1_Stand1.xlsx.'],
          werkzeuge: ['Microsoft Excel'] },

        { id: 'excel-vorlage', typ: 'datenobjekt', lane: 'oekobilanz', x: 474, y: 560, titel: 'Excel-Vorlage',
          text: 'Die Vorlage für diesen Workflow, aus der für jede Variante und jeden Stand eine eigene Mappe entsteht.' },

        { id: 'viewer', typ: 'benutzer', lane: 'oekobilanz', x: 600, y: 460, titel: 'IFC im Viewer öffnen',
          text: 'Die IFC-Datei wird im IFC Viewer von Flinker direkt in Excel geöffnet. Eine Auswahl im 3D-Viewer hebt die passenden Zeilen in Excel hervor und umgekehrt.',
          anleitung: ['Im Menüband «IFC Viewer» (Flinker Add-in) starten.', 'Die IFC-Datei aus dem Projektordner auf SharePoint laden.'],
          werkzeuge: ['Flinker IFC Viewer for Excel'],
          unterlagen: [{ titel: 'Flinker: IFC Viewer Add-in für Excel (Dokumentation)', datei: 'https://docs.flinker.app/docs/ifc-viewer-for-microsoft-excel.html', art: 'link' }] },

        { id: 'ids', typ: 'service', lane: 'oekobilanz', x: 726, y: 460, titel: 'IDS-Prüfung und Datenausgabe',
          zeilen: ['IDS-Prüfung und', 'Datenausgabe'],
          text: 'Mit einem vorbereiteten IDS gibt der Viewer die nötigen Daten aus. Im gleichen Schritt prüft er die Qualität des IFC gegen die Anforderungen im IDS.',
          anleitung: ['Das vorbereitete IDS laden.', 'Prüfung starten und das Ergebnis ansehen.', 'Die Daten ausgeben lassen.'],
          werkzeuge: ['Flinker IFC Viewer for Excel'] },

        { id: 'ids-datei', typ: 'datenobjekt', lane: 'oekobilanz', x: 726, y: 350, titel: 'IDS-Datei',
          beschriftung: { x: 745, y: 354, anker: 'start' },
          text: 'Die vorbereitete IDS-Datei (Information Delivery Specification). Sie legt fest, welche Daten das IFC enthalten muss und welche ausgegeben werden.' },

        { id: 'abfuellen', typ: 'skript', lane: 'oekobilanz', x: 852, y: 460, titel: 'Tabellen abfüllen',
          zeilen: ['Tabellen abfüllen', '(Office-Skript)'],
          text: 'Ein Office-Skript füllt die ausgegebenen Daten in die Tabellen der Mappe ab.',
          offen: ['Welche Tabellen das Skript abfüllt, wird noch ergänzt.'],
          werkzeuge: ['Microsoft Excel, Automatisieren'] },

        { id: 'workbook', typ: 'datenobjekt', lane: 'oekobilanz', x: 852, y: 560, titel: 'Excel-Mappe',
          text: 'Die Mappe dieser Variante bzw. dieses Standes, entstanden aus der Excel-Vorlage. Sie enthält die abgefüllten Tabellen und später die Ergebnisse.' },

        { id: 'kontrolle', typ: 'benutzer', lane: 'oekobilanz', x: 978, y: 460, titel: 'Modell in Excel kontrollieren',
          zeilen: ['Modell in Excel', 'kontrollieren'],
          text: 'Zusätzlich zur IDS-Prüfung lässt sich das Modell direkt in Excel mit den Tabellen kontrollieren. Der Viewer zeigt die Elemente zu den gewählten Zeilen.',
          anleitung: ['Die Tabellen durchgehen.', 'Auffällige Zeilen auswählen und im Viewer ansehen.', 'Fehlende oder falsche Daten als Topic erfassen.'] },

        { id: 'qualitaet', typ: 'gateway', lane: 'oekobilanz', x: 1074, y: 460, titel: 'Qualität ok?',
          beschriftung: { x: 1074, y: 497, anker: 'middle' },
          text: 'Fehlen Daten oder stimmt die Qualität nicht, gehen die Mängel als BCF-Datei an die Modellierung zurück. Ist man zufrieden, geht es weiter zur Aufbereitung.' },

        { id: 'bcf', typ: 'benutzer', lane: 'oekobilanz', x: 1074, y: 354, titel: 'Topics erfassen, BCF speichern',
          text: 'Mängel werden im IFC Viewer als Topics erfasst und als BCF-Datei gespeichert. Die modellierende Person passt das Modell danach in Revit an.',
          anleitung: [
            'Im IFC Viewer «Add topic» wählen.',
            'Titel, Typ «Issue», Status, Zuständigkeit und Beschreibung ausfüllen, wenn nötig einen Viewpoint ergänzen.',
            'Mit «Save topics» die BCF-Datei speichern und der modellierenden Person geben.'
          ],
          hinweise: ['Revit öffnet BCF-Dateien nur mit einem Plugin, zum Beispiel dem BCF Manager von BIMcollab. Vorher die BCF-Version prüfen (2.1 oder 3.0).'],
          werkzeuge: ['Flinker IFC Viewer for Excel'] },

        { id: 'bcf-datei', typ: 'datenobjekt', lane: 'oekobilanz', x: 1187, y: 352, titel: 'BCF-Datei',
          beschriftung: { x: 1206, y: 356, anker: 'start' },
          text: 'Die Topics mit den Mängeln, die in Revit behoben werden müssen.' },

        { id: 'anpassen', typ: 'benutzer', lane: 'modellierung', x: 1074, y: 240, titel: 'Modell anpassen',
          text: 'Die modellierende Person öffnet die BCF-Datei in Revit, behebt die Mängel und gibt das Modell erneut als IFC aus.',
          anleitung: ['BCF-Datei in Revit öffnen.', 'Die Topics abarbeiten und den Status nachführen.', 'Das Modell neu exportieren.'],
          werkzeuge: ['Autodesk Revit', 'BCF-Plugin für Revit'] },

        { id: 'zusammen-werte', typ: 'gateway', lane: 'oekobilanz', x: 1150, y: 460, titel: 'Zusammenführung',
          ohneBeschriftung: true,
          text: 'Hier treffen der erste Durchgang und jede weitere Anpassung zusammen.' },

        { id: 'werte', typ: 'benutzer', lane: 'oekobilanz', x: 1246, y: 460, titel: 'Modell in Excel anreichern',
          zeilen: ['Modell in Excel', 'anreichern'],
          text: 'Das Modell wird in Excel mit Daten angereichert oder verändert, zum Beispiel Ständeranteil bei Holzrahmenwänden, Material der Armierung, Aushubvolumen, Folienmaterial, Fläche Baugrubenabschluss und Energiebezugsfläche.',
          anleitung: [
            'Im Blatt «Annahmen» die Vorgaben setzen, zum Beispiel Armierungsstahl und Holzständeranteil.',
            'Eingaben in den gelben Spalten machen.'
          ],
          hinweise: ['Farben der Mappe: Eingaben gelb (#FFFFCC), Zwischenergebnisse grau (#F2F2F2), Ergebnisse grün (#CCFFCC).'],
          werkzeuge: ['Microsoft Excel'] },

        { id: 'skript', typ: 'teilprozess', lane: 'oekobilanz', x: 1372, y: 460, titel: 'Office-Skript «Aktualisieren»',
          zeilen: ['Office-Skript', '«Aktualisieren»'], diagramm: 'office-skript',
          text: 'Das Office-Skript rechnet aus den Tabellen, Annahmen und Eingaben vier Tabellen: Materialliste, Bauteilkatalog, Bauteile und Masterliste. Eingaben bleiben beim Aktualisieren erhalten.',
          anleitung: ['In Excel «Automatisieren › Aktualisieren» ausführen.', 'Die Kurzfassung im Ausgabefenster lesen.'],
          hinweise: ['Office-Skripte liegen nicht in der Mappe, sondern als .osts-Datei. Im SharePoint-Ordner «Office-Skripte» sind sie für alle zugänglich.'],
          werkzeuge: ['Microsoft Excel, Automatisieren'],
          siehe: ['sharepoint'],
          unterlagen: [{ titel: 'Office-Skript Aktualisieren.ts (GitHub)', datei: 'https://github.com/HEDAatWG/ifc-to-excel/blob/main/office_scripts/Aktualisieren.ts', art: 'link' },
            { titel: 'Rechenregeln der Ökobilanz-Mappe (GitHub)', datei: 'https://github.com/HEDAatWG/ifc-to-excel/blob/main/docs/Rechenregeln.md', art: 'link' }] },

        { id: 'ergebnisse', typ: 'benutzer', lane: 'oekobilanz', x: 1498, y: 460, titel: 'Ergebnisse prüfen',
          text: 'Die Ergebnisse werden geprüft. Materialliste und Bauteilkatalog lassen sich übersteuern, zum Beispiel über die KBOB-Auswahl, die Schichtdicke oder die Lebensdauer.',
          anleitung: [
            'Status und Prüfhinweise in Materialliste und Bauteilen durchgehen.',
            'Die QS-Prüfungen der Mappe kontrollieren.',
            'Wenn nötig in Materialliste oder Bauteilkatalog übersteuern und das Skript erneut ausführen.'
          ] },

        { id: 'anpassung', typ: 'gateway', lane: 'oekobilanz', x: 1590, y: 460, titel: 'Anpassung nötig?',
          zeilen: ['Anpassung', 'nötig?'], beschriftung: { x: 1618, y: 492, anker: 'start' },
          text: 'Muss noch etwas angepasst werden, geht es zurück zum Anreichern. Sonst wird die Datei abgelegt.' },

        { id: 'ablegen', typ: 'benutzer', lane: 'oekobilanz', x: 1460, y: 555, titel: 'Excel-Datei ablegen',
          text: 'Die fertige Mappe wird im Projektordner auf SharePoint abgelegt, neben der IFC-Datei mit demselben Namen.',
          anleitung: ['Die Mappe wie die IFC-Datei benennen, zum Beispiel Projekt_Variante1_Stand1.xlsx.', 'Im Projektordner auf SharePoint speichern.'],
          siehe: ['sharepoint'] },

        { id: 'sharepoint', typ: 'datenspeicher', lane: 'oekobilanz', x: 1590, y: 560, titel: 'SharePoint-Ordner',
          beschriftung: { x: 1616, y: 564, anker: 'start' },
          text: 'Die Ablage aller Projekte auf SharePoint. Jedes Projekt hat einen eigenen Ordner, alle gleich aufgebaut, mit IFC- und Excel-Dateien. Die Office-Skripte liegen in einem eigenen Ordner, damit alle sie ausführen können.',
          anleitung: [
            'Für ein neues Projekt einen Projektordner anlegen, aufgebaut wie die bestehenden.',
            'Pro Variante und Stand eine .ifc und eine .xlsx mit demselben Namen ablegen: Projekt_VarianteN_StandM.',
            'Projekt.pbix liegt im Projektordner und liest alle .xlsx dieses Ordners.'
          ],
          dateien: [['.ifc', 'IFC-Export aus Revit'], ['.xlsx', 'geprüfte Excel-Datei'], ['.pbix', 'Power BI, liest alle .xlsx'], ['.osts', 'Office-Skript, im Ordner Office-Skripte']],
          baum: 'SharePoint/\n├── Office-Skripte/\n├── Projektordner_1/\n│   ├── Projekt.pbix\n│   ├── Projekt_Variante1_Stand1.ifc\n│   ├── Projekt_Variante1_Stand1.xlsx\n│   ├── Projekt_Variante1_Stand2.ifc\n│   ├── Projekt_Variante1_Stand2.xlsx\n│   ├── Projekt_Variante2_Stand1.ifc\n│   ├── Projekt_Variante2_Stand1.xlsx\n│   ├── Projekt_Variante2_Stand2.ifc\n│   └── Projekt_Variante2_Stand2.xlsx\n├── Projektordner_2/\n└── …' },

        { id: 'pbi-vorlage', typ: 'benutzer', lane: 'auswertung', x: 1460, y: 690, titel: 'Power-BI-Vorlage öffnen',
          zeilen: ['Power-BI-Vorlage', 'öffnen'],
          text: 'Für die Visualisierung wird eine der Power-BI-Vorlagen geöffnet, je nachdem, was gezeigt werden soll und für wen.',
          anleitung: ['Die passende Power-BI-Vorlage wählen.', 'Öffnen und als Projekt.pbix im Projektordner speichern.'],
          werkzeuge: ['Microsoft Power BI'] },

        { id: 'pbi-vorlagen', typ: 'datenobjekt', sammlung: true, lane: 'auswertung', x: 1340, y: 690, titel: 'Power-BI-Vorlagen',
          text: 'Mehrere Vorlagen für Power BI, je nach Zweck der Auswertung und Adressaten.' },

        { id: 'laden', typ: 'service', lane: 'auswertung', x: 1590, y: 690, titel: 'Daten laden',
          text: 'Power BI liest mit dem Connector «SharePoint-Ordner» alle Excel-Dateien des Projektordners und fasst Dateien mit gleichem Aufbau zusammen.',
          anleitung: ['In Projekt.pbix die Daten aktualisieren.', 'Im Power Query nach Projektordner und Endung .xlsx filtern.'],
          hinweise: ['Power BI übernimmt die Spalten der ersten Datei als Vorlage. Prüfen, ob Spalten fehlen, die nur in anderen Dateien vorkommen.'],
          werkzeuge: ['Microsoft Power BI'],
          siehe: ['sharepoint'],
          unterlagen: [{ titel: 'Microsoft: Connector SharePoint-Ordner', datei: 'https://learn.microsoft.com/power-query/connectors/sharepointfolder', art: 'link' }] },

        { id: 'vergleich', typ: 'benutzer', lane: 'auswertung', x: 1716, y: 690, titel: 'Varianten und Stände vergleichen',
          zeilen: ['Varianten und', 'Stände vergleichen'],
          text: 'Im Dashboard werden Varianten und Stände verglichen, aufbereitet für die jeweiligen Adressaten.',
          anleitung: [
            'Kennzahlen lesen: THGE / m²·a, THGE / m³·a, THGE / m³, THGE gesamt, biogener Kohlenstoff (informativ).',
            'Zur Einordnung Projektdaten, Änderungen in Excel und Modellgenauigkeit beachten.',
            'Ansichten nutzen: 3D, Karte, Betrachtungszeitraum, Diagramme.'
          ],
          werkzeuge: ['Microsoft Power BI'] },

        { id: 'ende', typ: 'ende', lane: 'auswertung', x: 1814, y: 690, titel: 'Dashboard bereit',
          text: 'Die Ergebnisse der Variante bzw. des Standes stehen im Dashboard zur Verfügung.' }
      ],
      fluesse: [
        { von: 'start', nach: 'grundlagen' },
        { von: 'grundlagen', nach: 'modell', punkte: [[262, 429], [262, 271]] },
        { von: 'modell', nach: 'zusammen-modell' },
        { von: 'zusammen-modell', nach: 'export' },
        { von: 'export', nach: 'vorlage' },
        { von: 'vorlage', nach: 'viewer' },
        { von: 'viewer', nach: 'ids' },
        { von: 'ids', nach: 'abfuellen' },
        { von: 'abfuellen', nach: 'kontrolle' },
        { von: 'kontrolle', nach: 'qualitaet' },
        { von: 'qualitaet', nach: 'bcf', label: 'nein', labelBei: [1081, 428, 'start'] },
        { von: 'bcf', nach: 'anpassen' },
        { von: 'anpassen', nach: 'zusammen-modell', punkte: [[1074, 209], [1074, 160], [383, 160], [383, 220]] },
        { von: 'qualitaet', nach: 'zusammen-werte', label: 'ja', labelBei: [1112, 453, 'middle'] },
        { von: 'zusammen-werte', nach: 'werte' },
        { von: 'werte', nach: 'skript' },
        { von: 'skript', nach: 'ergebnisse' },
        { von: 'ergebnisse', nach: 'anpassung' },
        { von: 'anpassung', nach: 'zusammen-werte', label: 'ja', labelBei: [1583, 428, 'end'], punkte: [[1590, 440], [1590, 395], [1150, 395], [1150, 440]] },
        { von: 'anpassung', nach: 'ablegen', label: 'nein', labelBei: [1583, 500, 'end'], punkte: [[1590, 480], [1590, 506], [1460, 506], [1460, 524]] },
        { von: 'ablegen', nach: 'pbi-vorlage' },
        { von: 'pbi-vorlage', nach: 'laden' },
        { von: 'laden', nach: 'vergleich' },
        { von: 'vergleich', nach: 'ende' },

        { art: 'daten', von: 'grundlagen', nach: 'materialdatenbank', punkte: [[192, 429], [155, 368]] },
        { art: 'daten', von: 'materialdatenbank', nach: 'modell', punkte: [[140, 332], [140, 240], [174, 240]] },
        { art: 'daten', von: 'export', nach: 'sharepoint-ifc', punkte: [[440, 271], [412, 333]] },
        { art: 'daten', von: 'export', nach: 'modell-ifc', punkte: [[510, 271], [552, 333]] },
        { art: 'daten', von: 'modell-ifc', nach: 'viewer', punkte: [[566, 367], [590, 429]] },
        { art: 'daten', von: 'excel-vorlage', nach: 'vorlage', punkte: [[474, 543], [474, 491]] },
        { art: 'daten', von: 'ids-datei', nach: 'ids', punkte: [[726, 367], [726, 429]] },
        { art: 'daten', von: 'abfuellen', nach: 'workbook', punkte: [[852, 491], [852, 543]] },
        { art: 'daten', von: 'bcf', nach: 'bcf-datei', punkte: [[1126, 352], [1174, 352]] },
        { art: 'daten', von: 'bcf-datei', nach: 'anpassen', punkte: [[1187, 335], [1187, 240], [1126, 240]] },
        { art: 'daten', von: 'ablegen', nach: 'sharepoint', punkte: [[1512, 560], [1570, 560]] },
        { art: 'daten', von: 'pbi-vorlagen', nach: 'pbi-vorlage', punkte: [[1353, 690], [1408, 690]] },
        { art: 'daten', von: 'sharepoint', nach: 'laden', punkte: [[1590, 578], [1590, 659]] }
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
