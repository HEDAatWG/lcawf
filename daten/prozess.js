/*
 * Inhalt des LCA Workflows als BPMN-Modell.
 *
 * Nur diese Datei wird für neue Inhalte geändert. Darstellung (assets/css) und Logik (assets/js)
 * bleiben gleich. Wie man Elemente, Flüsse, Bilder und Dokumente ergänzt, steht in README.md.
 * Nach jeder Änderung prüfen und das PDF neu erzeugen:
 *   node werkzeuge/pruefen.js
 *   python werkzeuge/pdf_erstellen.py
 *   python werkzeuge/bilder_erstellen.py
 *   node werkzeuge/bpmn_erstellen.js
 *
 * Koordinaten: x und y sind die Mitte des Elements in Zeichnungseinheiten (wie Punkte im PDF).
 * Typen (BPMN 2.0, ISO/IEC 19510; Regeln dazu in README.md):
 *   start, ende                     Start- und Endereignis
 *   benutzer, service, skript,      Aufgaben: von Hand am Computer, automatisch, Skript,
 *   manuell                         ohne Computer
 *   teilprozess                     zugeklappter Teilprozess, öffnet das Diagramm in «diagramm»
 *   aufruf                          Aufruf-Aktivität (dicker Rand): ruft ein Diagramm auf, das mehrmals gebraucht wird
 *   gateway                         exklusives Gateway (Entscheid oder Zusammenführung)
 *   datenobjekt, datenspeicher      Datei bzw. Ablage oder Datenbank (sammlung: true = mehrere Dateien)
 * Flüsse: art 'ablauf' (Sequenzfluss) oder 'daten' (Datenassoziation).
 * Diagramme: 'haupt' ist der Ablauf pro Modellstand. Diagramme mit «uebergeordnet» sind eigene
 * Prozesse mit anderem Takt, Diagramme eines Teilprozesses werden ohne Pool gezeichnet.
 * Hat eine Bahn die Angabe «pool», bildet sie einen eigenen Pool mit diesem Namen (ein Pool = ein Prozess).
 * Bahnen: Rollen nach ISO 19650 (Autor:in, Informationsmanagement, Projektleitung).
 */
window.PROZESS = {
  titel: 'LCA Workflow',
  untertitel: 'Ökobilanz des Tragwerks nach SIA 2032, von den Modelldaten bis zum Dashboard',
  stand: '30.12.2026',
  adresse: 'https://hedaatwg.github.io/lcawf/',   // Online-Adresse, für Links im PDF
  pdf: 'dokumente/lca-workflow-bpmn.pdf',         // erzeugt mit: python werkzeuge/pdf_erstellen.py
  einstieg: [
    'Das Diagramm zeigt den Ablauf für einen Modellstand in der Notation BPMN 2.0. Die Bahnen sind die Rollen nach ISO 19650: Autor:in, Informationsmanagement und Projektleitung.',
    'Ein Klick auf ein Element zeigt, was dort passiert, wie man vorgeht und welche Unterlagen es gibt. Der Rundgang führt Schritt für Schritt durch alle Prozesse.',
    'Die Nummern sind überall gleich, auf dieser Seite, im PDF und in den Bildern der Arbeit: 5.3 ist der dritte Schritt im Abschnitt 5.'
  ],
  unterlagen: [
    { titel: 'ISO 19650 im LCA Workflow: Rollen und CDE-Zustände', datei: 'dokumente/iso-19650-cde.html', art: 'seite' },
    { titel: 'Office-Skripte: Einführung für die Bachelorarbeit (PDF)', datei: 'dokumente/office-skripte.pdf', art: 'pdf' },
    { titel: 'BPMN-Dateien zum Öffnen in bpmn.io oder Camunda Modeler (GitHub)', datei: 'https://github.com/HEDAatWG/lcawf/tree/main/dokumente/bpmn', art: 'link' },
    { titel: 'Quellcode und Dokumentation im Repository lcawf', datei: 'https://github.com/HEDAatWG/lcawf', art: 'link' }
  ],
  // Einzige Quelle der Schrittnummern für Seite, PDF und Bilder: Der dritte Schritt im fünften Abschnitt
  // hat die Nummer 5.3. Nummeriert sind alle Aufgaben und Entscheide, nicht Ereignisse und Dateien.
  abschnitte: [
    { titel: 'Grundlagen pflegen', schritte: ['gp-pflegen', 'gp-bauteile'] },
    { titel: 'Projekt vorbereiten', schritte: ['pv-ordner', 'pv-pbi'] },
    { titel: 'Modell erstellen und exportieren', schritte: ['modell', 'export'] },
    { titel: 'IFC prüfen und Daten ausgeben', schritte: ['vorlage', 'viewer', 'ids'] },
    { titel: 'Daten einlesen und Qualität kontrollieren', schritte: ['abfuellen', 'kontrolle', 'qualitaet', 'bcf', 'anpassen'] },
    { titel: 'Eingaben übernehmen und Modell anreichern', schritte: ['frueher', 'uebernehmen', 'werte'] },
    { titel: 'Berechnen und Ergebnisse prüfen', schritte: ['skript', 'ergebnisse', 'anpassung'] },
    { titel: 'Office-Skript «Aktualisieren» im Detail', schritte: ['lesen', 'rechnen', 'schreiben', 'stand'] },
    { titel: 'Freigeben und veröffentlichen', schritte: ['ablegen', 'freigabe', 'freigegeben', 'veroeffentlichen'] },
    { titel: 'Varianten und Stände vergleichen', schritte: ['laden', 'vergleich'] }
  ],
  // Reihenfolge des Rundgangs: die Schritte wie oben, dazu Ereignisse und Dateien
  rundgang: ['gp-pflegen', 'gp-bauteile', 'pv-ordner', 'pv-pbi',
    'start', 'materialdatenbank', 'bauteilliste', 'modell', 'export', 'sharepoint-ifc', 'modell-ifc', 'vorlage', 'viewer', 'ids', 'ids-bericht',
    'abfuellen', 'workbook', 'kontrolle', 'qualitaet', 'bcf', 'anpassen', 'frueher', 'uebernehmen', 'werte', 'aenderungen',
    'skript', 'ergebnisse', 'anpassung', 'lesen', 'rechnen', 'schreiben', 'stand', 'ablegen', 'sp-geteilt', 'freigabe', 'freigegeben', 'veroeffentlichen', 'sp-veroeff',
    'laden', 'vergleich', 'ende'],

  diagramme: {
    haupt: {
      titel: 'LCA Workflow',
      breite: 2320, hoehe: 840,
      lanes: [
        { id: 'autor', name: 'Autor:in', werkzeug: 'Aufgabenteam · Revit', y0: 100, y1: 300, farbe: 1 },
        { id: 'im', name: 'Informationsmanagement', werkzeug: 'Prüfung und Ökobilanz · Excel, Power BI', y0: 300, y1: 620, farbe: 2 },
        { id: 'pl', name: 'Projektleitung', werkzeug: 'Freigabe und Entscheid', y0: 620, y1: 790, farbe: 3 }
      ],
      elemente: [
        { id: 'start', typ: 'start', lane: 'autor', x: 140, y: 240, titel: 'Modellstand zu bilanzieren',
          zeilen: ['Modellstand', 'zu bilanzieren'],
          text: 'Eine Variante oder ein neuer Modellstand soll bilanziert werden. Der Ablauf läuft für jede Variante und jeden Stand einmal durch. Grundlagen und Projektordner sind vorbereitet.',
          siehe: ['gp-pflegen', 'gp-bauteile', 'pv-ordner'] },

        { id: 'modell', typ: 'benutzer', lane: 'autor', x: 226, y: 240, titel: 'Modell in Revit erstellen',
          text: 'Das Gebäudemodell entsteht in Revit, mit den Materialien aus der Materialdatenbank und den Bauteilen aus der Bauteilliste.',
          anleitung: [
            'Materialien aus der Materialdatenbank verwenden. Die KBOB-Kennwerte gehören als Material-Eigenschaften (wg_KBOB_Oeko_…) zum Material.',
            'Bauteiltypen nach der Bauteilliste anlegen und ihnen die eBKP-H-Nummer aus der Liste zuweisen.',
            'Wo bekannt, Bewehrungsgehalt (wg_Bewehrungsgehalt, kg/m³) und Lebensdauer (wg_Lebensdauer) eintragen.'
          ],
          werkzeuge: ['Autodesk Revit'] },

        { id: 'materialdatenbank', typ: 'datenspeicher', lane: 'im', x: 250, y: 350, titel: 'Materialdatenbank',
          zeilen: ['Materialdatenbank', 'KBOB, EPD'], beschriftung: { x: 276, y: 346, anker: 'start' },
          text: 'Die vereinheitlichten Umweltkennwerte aus KBOB und EPD. Sie wird im eigenen Prozess «Grundlagen pflegen» nachgeführt und hier nur gelesen.',
          siehe: ['gp-pflegen'] },

        { id: 'bauteilliste', typ: 'datenspeicher', lane: 'im', x: 196, y: 430, titel: 'Bauteilliste',
          zeilen: ['Bauteilliste', 'feiner als eBKP-H'], beschriftung: { x: 222, y: 426, anker: 'start' },
          text: 'Die Liste der Bauteile, feiner gegliedert als der eBKP-H. Sie wird im eigenen Prozess «Grundlagen pflegen» nachgeführt und hier nur gelesen.',
          siehe: ['gp-bauteile'] },

        { id: 'zusammen-modell', typ: 'gateway', lane: 'autor', x: 383, y: 240, titel: 'Zusammenführung',
          ohneBeschriftung: true,
          text: 'Hier treffen das neue Modell und das angepasste Modell zusammen. Beide gehen in den IFC-Export.' },

        { id: 'export', typ: 'benutzer', lane: 'autor', x: 474, y: 240, titel: 'IFC exportieren',
          text: 'Revit exportiert das Modell als IFC4 im Design Transfer View. Die Datei wird im Projektordner unter «02_Geteilt» abgelegt, damit das Informationsmanagement sie prüfen kann. Andere Exporte, zum Beispiel der Reference View, enthalten die nötigen Daten nicht.',
          anleitung: [
            'In Revit als IFC4 Design Transfer View exportieren.',
            'Die Datei nach Projekt, Variante und Stand benennen, zum Beispiel Projekt_Variante1_Stand1.ifc.',
            'Im Projektordner unter «02_Geteilt» ablegen.'
          ],
          hinweise: ['Die IFC-Datei wird nach dem Export nie bearbeitet. Fehler werden im Modell in Revit behoben und neu exportiert.'],
          werkzeuge: ['Autodesk Revit, IFC-Export'],
          siehe: ['sp-geteilt'],
          unterlagen: [{ titel: 'IFC Materialkette DTV: so hängen Bauteil, Material und Code im IFC zusammen', datei: 'dokumente/ifc-materialkette-dtv.html', art: 'seite' }] },

        { id: 'sharepoint-ifc', typ: 'datenspeicher', lane: 'im', x: 400, y: 350, titel: 'SharePoint-Ordner [Geteilt]',
          zeilen: ['SharePoint-Ordner', '[Geteilt]'], beschriftung: { x: 400, y: 384, anker: 'middle' },
          text: 'Derselbe Projektordner wie bei der Ablage der Excel-Datei. Die IFC-Datei liegt im Zustand «Geteilt» und wird nach der Freigabe zusammen mit der Mappe veröffentlicht.',
          siehe: ['sp-geteilt'] },

        { id: 'modell-ifc', typ: 'datenobjekt', lane: 'im', x: 560, y: 350, titel: 'Modell.ifc',
          beschriftung: { x: 579, y: 354, anker: 'start' },
          text: 'Die exportierte IFC-Datei, eine pro Variante und Stand. Wie Bauteil, Typ, Schichten, Profile, Material, Material-Eigenschaften und Assembly Code darin zusammenhängen, zeigt das Schema «IFC Materialkette DTV».',
          unterlagen: [{ titel: 'IFC Materialkette DTV', datei: 'dokumente/ifc-materialkette-dtv.html', art: 'seite' }] },

        { id: 'vorlage', typ: 'benutzer', lane: 'im', x: 474, y: 460, titel: 'Excel-Vorlage öffnen',
          text: 'Die Excel-Vorlage des Workflows wird als neue Mappe geöffnet. Diese Mappe wird im ganzen Ablauf befüllt und angereichert und bleibt dieselbe Datei.',
          anleitung: ['Die Excel-Vorlage öffnen.', 'Als neue Mappe speichern, benannt wie die IFC-Datei, zum Beispiel Projekt_Variante1_Stand1.xlsx, im Projektordner unter «01_In_Arbeit».'],
          werkzeuge: ['Microsoft Excel'] },

        { id: 'excel-vorlage', typ: 'datenobjekt', lane: 'im', x: 474, y: 560, titel: 'Excel-Vorlage',
          text: 'Die Vorlage für diesen Workflow, aus der für jede Variante und jeden Stand eine eigene Mappe entsteht.' },

        { id: 'viewer', typ: 'benutzer', lane: 'im', x: 600, y: 460, titel: 'IFC im Viewer öffnen',
          text: 'Die IFC-Datei wird im IFC Viewer von Flinker direkt in Excel geöffnet. Eine Auswahl im 3D-Viewer hebt die passenden Zeilen in Excel hervor und umgekehrt.',
          anleitung: ['Im Menüband «IFC Viewer» (Flinker Add-in) starten.', 'Die IFC-Datei aus «02_Geteilt» laden.'],
          werkzeuge: ['Flinker IFC Viewer for Excel'],
          unterlagen: [{ titel: 'Flinker: IFC Viewer Add-in für Excel (Dokumentation)', datei: 'https://docs.flinker.app/docs/ifc-viewer-for-microsoft-excel.html', art: 'link' }] },

        { id: 'ids', typ: 'benutzer', lane: 'im', x: 726, y: 460, titel: 'IFC prüfen und Daten ausgeben',
          zeilen: ['IFC prüfen und', 'Daten ausgeben'],
          text: 'Der Viewer prüft das IFC mit der IDS-Datei gegen die Informationsanforderungen und färbt das Ergebnis ein. Mängel werden gleich als Topics erfasst und als BCF-Datei gespeichert. Danach gibt der Viewer alle Eigenschaften der Bauteile in die Mappe aus.',
          anleitung: ['Die IDS-Datei mit «Import IDS» laden.', 'Die vier Prüfungen nacheinander anhaken: eBKP-H-Nummer, Ökowerte je Material, Material je Bauteil, Material je Schicht. Grün ist erfüllt, rot nicht.', 'Nicht erfüllte Anforderungen mit «Add topic» als Topics erfassen und mit «Save topics» als BCF-Datei speichern.', 'Die Prüfung ausschalten, alle Eigenschaften anwählen und die Bauteile mit «Save to Excel» ausgeben. In der Mappe entsteht ein neues Blatt «IFC Properties».', 'Danach die Projektdaten (Projekt, Gebäude, Geschosse) ebenso mit «Save to Excel» ausgeben. Das ist freiwillig und ergibt ein zweites Blatt.'],
          werkzeuge: ['Flinker IFC Viewer for Excel'],
          unterlagen: [{ titel: 'IDS-Datei für die Modellprüfung (GitHub)', datei: 'https://github.com/HEDAatWG/lcawf/blob/main/ids/lca-modellpruefung.ids', art: 'link' }, { titel: 'ISO 19650: IDS als Informationsanforderung', datei: 'dokumente/iso-19650-cde.html', art: 'seite' }] },

        { id: 'ids-datei', typ: 'datenobjekt', lane: 'im', x: 726, y: 350, titel: 'IDS-Datei',
          beschriftung: { x: 745, y: 354, anker: 'start' },
          text: 'Die vorbereitete IDS-Datei (Information Delivery Specification). Sie hält die Informationsanforderungen maschinenlesbar fest: eBKP-H-Nummer, Ökowerte und Rohdichte der Materialien, Material je Bauteil und Schicht.' },

        { id: 'ids-bericht', typ: 'datenobjekt', lane: 'im', x: 726, y: 560, titel: 'IDS-Prüfbericht', zeilen: ['IDS-Prüfbericht', 'Tabelle in Excel'],
          text: 'Das Ergebnis der IDS-Prüfung als flache Tabelle in der Mappe. Sie belegt, welche Anforderungen das IFC erfüllt, und bleibt mit der Mappe abgelegt.' },

        { id: 'abfuellen', typ: 'aufruf', lane: 'im', x: 852, y: 460, titel: 'Export einlesen (Office-Skript)',
          zeilen: ['Export einlesen', '(Office-Skript)'], diagramm: 'office-skript',
          text: 'Der erste Lauf des Office-Skripts «Aktualisieren». Es liest den Export des Viewers direkt und füllt Materialliste, Bauteilkatalog, Bauteile und Masterliste. Die Projektdaten stellt es im Blatt «Projektdaten» untereinander dar. Alle Angaben kommen aus dem Modell.',
          anleitung: ['Das Blatt «IFC Properties» mit den Bauteilen offen lassen.', 'In Excel «Automatisieren › Aktualisieren» ausführen.', 'Die Kurzfassung im Ausgabefenster lesen.'],
          siehe: ['skript'],
          unterlagen: [{ titel: 'Office-Skripte: Einführung (PDF)', datei: 'dokumente/office-skripte.pdf', art: 'pdf' }],
          werkzeuge: ['Microsoft Excel, Automatisieren'] },

        { id: 'workbook', typ: 'datenobjekt', lane: 'im', x: 852, y: 560, titel: 'Excel-Mappe [abgefüllt]', zeilen: ['Excel-Mappe', '[abgefüllt]'],
          text: 'Die Mappe dieser Variante bzw. dieses Standes. Sie wird aus der Vorlage geöffnet und bleibt durch den ganzen Ablauf dieselbe Datei: erst abgefüllt, dann angereichert. Sie ist der qualitätsgesicherte Datenpool für Power BI.' },

        { id: 'kontrolle', typ: 'benutzer', lane: 'im', x: 978, y: 460, titel: 'Modell in Excel kontrollieren',
          zeilen: ['Modell in Excel', 'kontrollieren'],
          text: 'Zusätzlich zur IDS-Prüfung lässt sich das Modell direkt in Excel mit den Tabellen kontrollieren. Der Viewer zeigt die Elemente zu den gewählten Zeilen.',
          anleitung: ['Die QS-Prüfungen und die Prüfhinweise durchgehen.', 'Im Blatt «Ansicht» auf eine Zeile klicken: Der Viewer zeigt die Bauteile dazu.', 'Fehlende oder falsche Daten für die Topics in Schritt 5.4 notieren.'] },

        { id: 'qualitaet', typ: 'gateway', lane: 'im', x: 1074, y: 460, titel: 'Qualität ok?',
          beschriftung: { x: 1074, y: 497, anker: 'middle' },
          text: 'Der Entscheid gilt für die IDS-Prüfung und die Kontrolle in Excel zusammen. Fehlen Daten oder stimmt die Qualität nicht, gehen alle BCF-Dateien an die Autor:in zurück. Ist man zufrieden, geht es weiter zur Aufbereitung.' },

        { id: 'bcf', typ: 'benutzer', lane: 'im', x: 1074, y: 354, titel: 'Topics erfassen, BCF speichern',
          text: 'Die Mängel aus der Kontrolle in Excel oder aus der Ergebnisprüfung werden im IFC Viewer als Topics erfasst. Beim Speichern entsteht eine neue BCF-Datei, zusätzlich zu jener aus der IDS-Prüfung (Schritt 4.3). Die Autor:in erhält alle Dateien und passt das Modell danach in Revit an.',
          anleitung: [
            'Im IFC Viewer «Add topic» wählen.',
            'Titel, Typ «Issue», Status, Zuständigkeit und Beschreibung ausfüllen, wenn nötig einen Viewpoint ergänzen.',
            'Mit «Save topics» eine neue BCF-Datei speichern. Der Dateiname soll zeigen, woher die Topics stammen, zum Beispiel «IDS» oder «Kontrolle».',
            'Alle BCF-Dateien dieses Standes der Autor:in geben, auch jene aus der IDS-Prüfung.'
          ],
          hinweise: ['Revit öffnet BCF-Dateien nur mit einem Plugin, zum Beispiel dem BCF Manager von BIMcollab. Vorher die BCF-Version prüfen (2.1 oder 3.0).'],
          werkzeuge: ['Flinker IFC Viewer for Excel'] },

        { id: 'bcf-datei', typ: 'datenobjekt', sammlung: true, lane: 'im', x: 960, y: 352, titel: 'BCF-Dateien',
          beschriftung: { x: 941, y: 356, anker: 'end' },
          text: 'Alle Topics, die in Revit behoben werden müssen. Jedes Speichern ergibt eine eigene Datei: eine aus der IDS-Prüfung (4.3) und eine aus der Kontrolle in Excel oder der Ergebnisprüfung (5.4).' },

        { id: 'anpassen', typ: 'benutzer', lane: 'autor', x: 1074, y: 240, titel: 'Modell anpassen',
          text: 'Die Autor:in öffnet die BCF-Dateien in Revit, behebt die Mängel und gibt das Modell erneut als IFC aus.',
          anleitung: ['BCF-Dateien in Revit öffnen.', 'Die Topics abarbeiten und den Status nachführen.', 'Das Modell neu exportieren.'],
          werkzeuge: ['Autodesk Revit', 'BCF-Plugin für Revit'] },

        { id: 'zusammen-bcf', typ: 'gateway', lane: 'im', x: 1180, y: 354, titel: 'Zusammenführung', ohneBeschriftung: true,
          text: 'Hier treffen die Mängel aus der Kontrolle und die Modellfehler aus der Ergebnisprüfung zusammen. Beide gehen als Topics an die Autor:in.' },

        { id: 'frueher', typ: 'gateway', lane: 'im', x: 1150, y: 460, titel: 'Bisherige Eingaben übernehmen?', zeilen: ['Bisherige Eingaben', 'übernehmen?'],
          beschriftung: { x: 1172, y: 492, anker: 'start' },
          text: 'Sollen Eingaben aus einer bisherigen Mappe weiter gelten? Das kann die Mappe eines früheren Standes sein oder die aus dem laufenden Durchgang, wenn das Modell korrigiert wurde. Gibt es keine Eingaben oder sollen sie nicht mehr gelten, geht es direkt zum Anreichern.' },

        { id: 'uebernehmen', typ: 'benutzer', lane: 'im', x: 1246, y: 560, titel: 'Eingaben übernehmen', zeilen: ['Eingaben', 'übernehmen'],
          text: 'Die Eingaben der gewählten bisherigen Mappe werden in die neue Mappe kopiert. Das Office-Skript «Aktualisieren» füllt damit die gelben Felder aus. So bleiben die Annahmen gleich und die Stände lassen sich in Power BI direkt vergleichen.',
          anleitung: [
            'In der bisherigen Mappe unten im Blatt «Annahmen» alle Zeilen der Liste «Eigene Eingaben» kopieren.',
            'In der neuen Mappe in dieselbe Liste als Werte einfügen, ab der ersten freien Zeile, und «Aktualisieren» ausführen.',
            'Die Spalte «Status» durchgehen. Bei «prüfen» gilt der Modellwert. Soll die Eingabe gelten, «ja» eintragen und erneut «Aktualisieren».'
          ],
          hinweise: ['Der Modellwert hat Vorrang: Hat er sich seit der Eingabe geändert, muss die Eingabe bestätigt werden.'],
          unterlagen: [{ titel: 'Office-Skripte: Einführung (PDF)', datei: 'dokumente/office-skripte.pdf', art: 'pdf' }],
          werkzeuge: ['Microsoft Excel, Automatisieren'] },

        { id: 'zusammen-uebernahme', typ: 'gateway', lane: 'im', x: 1342, y: 460, titel: 'Zusammenführung', ohneBeschriftung: true,
          text: 'Hier treffen die Wege mit und ohne übernommene Eingaben zusammen.' },

        { id: 'zusammen-werte', typ: 'gateway', lane: 'im', x: 1438, y: 460, titel: 'Zusammenführung', ohneBeschriftung: true,
          text: 'Hier treffen der erste Durchgang, jede weitere Anpassung und eine abgelehnte Freigabe zusammen.' },

        { id: 'werte', typ: 'benutzer', lane: 'im', x: 1534, y: 460, titel: 'Modell in Excel anreichern',
          zeilen: ['Modell in Excel', 'anreichern'],
          text: 'Das Modell wird in Excel mit Daten angereichert oder verändert, zum Beispiel Holzständeranteil, Material der Armierung, Schalung, Folienmaterial und Energiebezugsfläche. Was im Tragwerksmodell fehlt, etwa Aushub, Fassade oder Gebäudetechnik, lässt sich mit Vorprojektwerten nach SIA 2032 ergänzen.',
          anleitung: [
            'Im Blatt «Eingaben_Allgemein» die Vorgaben setzen, zum Beispiel Armierungsstahl, Schalung, Energiebezugsfläche und Nutzungskategorie.',
            'Eingaben in den gelben Spalten von Materialliste und Bauteilkatalog machen, zum Beispiel Material, Schichtdicke, Lebensdauer, Bewehrungsgehalt oder Holzständeranteil. Leer heisst: Der Modellwert gilt, beim Holzständeranteil 0 %.',
            'Wenn nötig im Blatt «Eingaben_Ergänzungen» Vorarbeiten, Hülle, Ausbau und Gebäudetechnik mit «Ja» zuschalten. Aushub, Baugrubenabschluss und Pfählung lassen sich direkt, über Masse oder aus dem Modell bestimmen. Dafür braucht es kein Skript.',
            'Steht oben auf dem Blatt «Ergebnisse veraltet», sind Einstellungen oder Eingaben noch nicht eingerechnet. Das erledigt der nächste Schritt.',
            '«Aktualisieren» hält jede Eingabe in der Liste «Eigene Eingaben» im Blatt «Annahmen» fest.'
          ],
          hinweise: ['Farben der Mappe: Eingaben gelb (#FFFFCC), Zwischenergebnisse grau (#F2F2F2), Ergebnisse grün (#CCFFCC).'],
          werkzeuge: ['Microsoft Excel'] },

        { id: 'aenderungen', typ: 'datenobjekt', lane: 'im', x: 1534, y: 560, titel: 'Eigene Eingaben',
          text: 'Die Liste «Eigene Eingaben» im Blatt «Annahmen» enthält jede Eingabe, die vom Modell oder vom Standard abweicht, mit Modellwert und Eingabe. «Aktualisieren» führt sie bei jedem Lauf nach. Sie dient auch zum Übernehmen in den nächsten Stand. Power BI zeigt die Änderungen später zur Einordnung der Ergebnisse.' },

        { id: 'skript', typ: 'aufruf', lane: 'im', x: 1660, y: 460, titel: 'Ökobilanz rechnen (Office-Skript)',
          zeilen: ['Ökobilanz rechnen', '(Office-Skript)'], diagramm: 'office-skript',
          text: 'Der zweite Lauf desselben Office-Skripts «Aktualisieren», jetzt mit den Eingaben. Es rechnet aus den Tabellen, Annahmen und Eingaben vier Tabellen: Materialliste, Bauteilkatalog, Bauteile und Masterliste. Eingaben bleiben erhalten, solange der Modellwert dazu gleich bleibt, und stehen gesammelt im Blatt «Annahmen».',
          anleitung: ['In Excel «Automatisieren › Aktualisieren» ausführen.', 'Die Kurzfassung im Ausgabefenster lesen.'],
          hinweise: ['Office-Skripte liegen nicht in der Mappe, sondern als .osts-Datei. Im SharePoint-Ordner «Office-Skripte» sind sie für alle zugänglich.'],
          werkzeuge: ['Microsoft Excel, Automatisieren'],
          siehe: ['sp-veroeff'],
          unterlagen: [{ titel: 'Office-Skript Aktualisieren.ts (GitHub)', datei: 'https://github.com/HEDAatWG/lcawf/blob/main/office-skripte/Aktualisieren.ts', art: 'link' },
            { titel: 'Office-Skript zum Ausdrucken (PDF)', datei: 'dokumente/office-skript-aktualisieren.pdf', art: 'pdf' },
            { titel: 'Office-Skripte: Einführung (PDF)', datei: 'dokumente/office-skripte.pdf', art: 'pdf' },
            { titel: 'Rechenregeln der Ökobilanz-Mappe (GitHub)', datei: 'https://github.com/HEDAatWG/lcawf/blob/main/dokumente/rechenregeln.md', art: 'link' }] },

        { id: 'ergebnisse', typ: 'benutzer', lane: 'im', x: 1786, y: 460, titel: 'Ergebnisse prüfen',
          text: 'Die Ergebnisse werden geprüft. Materialliste und Bauteilkatalog lassen sich übersteuern, zum Beispiel über die KBOB-Auswahl, die Schichtdicke oder die Lebensdauer.',
          anleitung: [
            'Status und Prüfhinweise in Materialliste und Bauteilen durchgehen.',
            'Im Blatt «Übersicht» die Totale und die Elementgruppen ansehen, im Blatt «QS» die Prüfungen.',
            'Im Blatt «Grenzwerte_Rechner» die Bilanz mit SIA 390/1, Minergie, ECO und SNBS vergleichen.',
            'Wenn nötig in Materialliste oder Bauteilkatalog übersteuern und das Skript erneut ausführen.'
          ] },

        { id: 'anpassung', typ: 'gateway', lane: 'im', x: 1878, y: 460, titel: 'Ergebnisse in Ordnung?',
          zeilen: ['Ergebnisse', 'in Ordnung?'], beschriftung: { x: 1906, y: 496, anker: 'start' },
          text: 'Sind die Ergebnisse in Ordnung, wird die Mappe zur Freigabe geteilt. Ist eine Eingabe in Excel falsch, geht es zurück zum Anreichern. Ist das Modell falsch, geht der Fehler als BCF-Datei an die Autor:in.' },

        { id: 'ablegen', typ: 'benutzer', lane: 'im', x: 1748, y: 555, titel: 'Mappe zur Freigabe teilen',
          zeilen: ['Mappe zur', 'Freigabe teilen'],
          text: 'Die fertige Mappe, der qualitätsgesicherte Datenpool, wird in den Zustand «Geteilt» verschoben, neben die IFC-Datei mit demselben Namen. Die Projektleitung wird zur Freigabe aufgefordert.',
          anleitung: ['Die Mappe von «01_In_Arbeit» nach «02_Geteilt» verschieben.', 'Die Projektleitung informieren.'],
          siehe: ['sp-geteilt'] },

        { id: 'sp-geteilt', typ: 'datenspeicher', lane: 'im', x: 1878, y: 560, titel: 'SharePoint-Ordner [Geteilt]',
          zeilen: ['SharePoint-Ordner', '[Geteilt]'], beschriftung: { x: 1878, y: 594, anker: 'middle' },
          text: 'Die Ablage aller Projekte auf SharePoint, die gemeinsame Datenumgebung (CDE) nach ISO 19650. Jedes Projekt hat einen Ordner mit vier Zuständen: In Arbeit, Geteilt, Veröffentlicht, Archiviert. Power BI liest nur «Veröffentlicht».',
          anleitung: [
            'Für ein neues Projekt den Projektordner mit den vier Zustandsordnern anlegen.',
            'Pro Variante und Stand eine .ifc und eine .xlsx mit demselben Namen führen: Projekt_VarianteN_StandM.',
            'Dateien wandern von «01_In_Arbeit» über «02_Geteilt» nach «03_Veroeffentlicht». Überholte Stände kommen nach «04_Archiviert».'
          ],
          dateien: [['.ifc', 'IFC-Export aus Revit'], ['.xlsx', 'Mappe, qualitätsgesicherter Datenpool'], ['.pbix', 'Power BI, liest die .xlsx aus «03_Veroeffentlicht»'], ['.osts', 'Office-Skript, im Ordner Office-Skripte']],
          baum: 'SharePoint/\n├── Office-Skripte/\n├── Projektordner_1/\n│   ├── Projekt.pbix\n│   ├── 01_In_Arbeit/\n│   │   └── Projekt_Variante2_Stand2.xlsx\n│   ├── 02_Geteilt/\n│   │   └── Projekt_Variante2_Stand2.ifc\n│   ├── 03_Veroeffentlicht/\n│   │   ├── Projekt_Variante1_Stand1.ifc\n│   │   ├── Projekt_Variante1_Stand1.xlsx\n│   │   ├── Projekt_Variante2_Stand1.ifc\n│   │   └── Projekt_Variante2_Stand1.xlsx\n│   └── 04_Archiviert/\n├── Projektordner_2/\n└── …',
          unterlagen: [{ titel: 'ISO 19650 im LCA Workflow: Rollen und CDE-Zustände', datei: 'dokumente/iso-19650-cde.html', art: 'seite' }] },

        { id: 'freigabe', typ: 'benutzer', lane: 'pl', x: 1748, y: 700, titel: 'Stand prüfen und freigeben',
          zeilen: ['Stand prüfen', 'und freigeben'],
          text: 'Die Projektleitung prüft den geteilten Stand nach dem Vier-Augen-Prinzip: IDS-Prüfbericht, QS-Prüfungen, Liste der eigenen Eingaben und die wichtigsten Kennzahlen.',
          anleitung: ['IDS-Prüfbericht und das Blatt «Übersicht» mit Totalen und QS-Meldungen ansehen.', 'Die Liste «Eigene Eingaben» im Blatt «Annahmen» durchgehen.', 'Freigeben oder mit Begründung zurückweisen.'] },

        { id: 'freigegeben', typ: 'gateway', lane: 'pl', x: 1850, y: 700, titel: 'Freigegeben?',
          beschriftung: { x: 1850, y: 662, anker: 'middle' },
          text: 'Ist der Stand freigegeben, wird er veröffentlicht. Sonst geht er mit Begründung zurück zum Anreichern.' },

        { id: 'veroeffentlichen', typ: 'benutzer', lane: 'im', x: 1990, y: 555, titel: 'Stand veröffentlichen',
          zeilen: ['Stand', 'veröffentlichen'],
          text: 'Nach der Freigabe werden IFC und Mappe in den Zustand «Veröffentlicht» verschoben. Ein überholter Stand derselben Variante kommt ins Archiv.',
          anleitung: ['IFC und Mappe von «02_Geteilt» nach «03_Veroeffentlicht» verschieben.', 'Ist der Stand überholt, den alten nach «04_Archiviert» verschieben.'],
          siehe: ['sp-geteilt'] },

        { id: 'sp-veroeff', typ: 'datenspeicher', lane: 'im', x: 2053, y: 470, titel: 'SharePoint-Ordner [Veröffentlicht]',
          zeilen: ['SharePoint-Ordner', '[Veröffentlicht]'], beschriftung: { x: 2079, y: 466, anker: 'start' },
          text: 'Derselbe Projektordner im Zustand «Veröffentlicht». Nur von hier liest Power BI.',
          siehe: ['sp-geteilt'] },

        { id: 'laden', typ: 'benutzer', lane: 'im', x: 2116, y: 555, titel: 'Daten laden',
          text: 'Power BI liest mit dem Connector «SharePoint-Ordner» alle Mappen aus «03_Veroeffentlicht» und fasst Dateien mit gleichem Aufbau zusammen.',
          anleitung: ['Projekt.pbix öffnen und die Daten aktualisieren.', 'Der Parameter «Ordner» zeigt auf «03_Veroeffentlicht» des Projekts. Jede Mappe darin wird ein Stand.', 'Die Abfragen sind Module im Blatt «Power_BI» der Mappe: Bilanz, SIA 390/1, Labels, Betrieb und Mobilität, Kontrolle. Jede Power-BI-Vorlage enthält nur die Module, die sie braucht.', 'Die Grenzwerte (T_GW_…) kommen aus einer einzigen Mappe.'],
          hinweise: ['Fehlt eine Tabelle in einer älteren Mappe, fehlt dort nur dieser Teil. Prüfen, ob alle Stände erscheinen.'],
          werkzeuge: ['Microsoft Power BI'],
          unterlagen: [{ titel: 'Microsoft: Connector SharePoint-Ordner', datei: 'https://learn.microsoft.com/power-query/connectors/sharepointfolder', art: 'link' }] },

        { id: 'projekt-pbix', typ: 'datenobjekt', lane: 'im', x: 2230, y: 555, titel: 'Projekt.pbix',
          text: 'Die Power-BI-Datei des Projekts, einmal pro Projekt aus einer Vorlage angelegt.',
          siehe: ['pv-pbi'] },

        { id: 'vergleich', typ: 'benutzer', lane: 'pl', x: 2116, y: 700, titel: 'Varianten und Stände vergleichen',
          zeilen: ['Varianten und', 'Stände vergleichen'],
          text: 'Im Dashboard werden Varianten und Stände verglichen, aufbereitet für die jeweiligen Adressaten.',
          anleitung: [
            'Kennzahlen lesen: THGE / m²·a, THGE / m³·a, THGE / m³, THGE gesamt, biogener Kohlenstoff (informativ).',
            'Zur Einordnung Projektdaten, Änderungen in Excel (aus der Liste «Eigene Eingaben») und Modellgenauigkeit beachten.',
            'Ansichten nutzen: 3D, Karte, Betrachtungszeitraum, Diagramme.'
          ],
          werkzeuge: ['Microsoft Power BI'] },

        { id: 'ende', typ: 'ende', lane: 'pl', x: 2214, y: 700, titel: 'Varianten verglichen', zeilen: ['Varianten', 'verglichen'],
          text: 'Die Variante bzw. der Stand ist freigegeben, steht im Dashboard und ist mit den anderen verglichen.' }
      ],
      fluesse: [
        { von: 'start', nach: 'modell' },
        { von: 'modell', nach: 'zusammen-modell' },
        { von: 'zusammen-modell', nach: 'export' },
        { von: 'export', nach: 'vorlage' },
        { von: 'vorlage', nach: 'viewer' },
        { von: 'viewer', nach: 'ids' },
        { von: 'ids', nach: 'abfuellen' },
        { von: 'abfuellen', nach: 'kontrolle' },
        { von: 'kontrolle', nach: 'qualitaet' },
        { von: 'qualitaet', nach: 'zusammen-bcf', label: 'nein', labelBei: [1081, 424, 'start'], punkte: [[1074, 440], [1074, 405], [1180, 405], [1180, 374]] },
        { von: 'zusammen-bcf', nach: 'bcf' },
        { von: 'bcf', nach: 'anpassen' },
        { von: 'anpassen', nach: 'zusammen-modell', punkte: [[1074, 209], [1074, 160], [383, 160], [383, 220]] },
        { von: 'qualitaet', nach: 'frueher', label: 'ja', labelBei: [1112, 453, 'middle'] },
        { von: 'frueher', nach: 'zusammen-uebernahme', label: 'nein', labelBei: [1196, 453, 'middle'] },
        { von: 'frueher', nach: 'uebernehmen', label: 'ja', labelBei: [1157, 515, 'start'], punkte: [[1150, 480], [1150, 560], [1194, 560]] },
        { von: 'uebernehmen', nach: 'zusammen-uebernahme', punkte: [[1298, 560], [1342, 560], [1342, 480]] },
        { von: 'zusammen-uebernahme', nach: 'zusammen-werte' },
        { von: 'zusammen-werte', nach: 'werte' },
        { von: 'werte', nach: 'skript' },
        { von: 'skript', nach: 'ergebnisse' },
        { von: 'ergebnisse', nach: 'anpassung' },
        { von: 'anpassung', nach: 'zusammen-werte', label: 'Eingabe falsch', labelBei: [1871, 388, 'end'], punkte: [[1878, 440], [1878, 395], [1438, 395], [1438, 440]] },
        { von: 'anpassung', nach: 'ablegen', label: 'ja', labelBei: [1871, 500, 'end'], punkte: [[1878, 480], [1878, 506], [1748, 506], [1748, 524]] },
        { von: 'anpassung', nach: 'zusammen-bcf', label: 'Modell falsch', labelBei: [1954, 400, 'start'], punkte: [[1898, 460], [1948, 460], [1948, 312], [1180, 312], [1180, 334]] },
        { von: 'ablegen', nach: 'freigabe' },
        { von: 'freigabe', nach: 'freigegeben' },
        { von: 'freigegeben', nach: 'zusammen-werte', label: 'nein', labelBei: [1857, 752, 'start'], punkte: [[1850, 720], [1850, 765], [1438, 765], [1438, 480]] },
        { von: 'freigegeben', nach: 'veroeffentlichen', label: 'ja', labelBei: [1890, 693, 'middle'], punkte: [[1870, 700], [1990, 700], [1990, 586]] },
        { von: 'veroeffentlichen', nach: 'laden' },
        { von: 'laden', nach: 'vergleich' },
        { von: 'vergleich', nach: 'ende' },

        { art: 'daten', von: 'materialdatenbank', nach: 'modell', punkte: [[250, 332], [250, 271]] },
        { art: 'daten', von: 'bauteilliste', nach: 'modell', punkte: [[196, 412], [196, 271]] },
        { art: 'daten', von: 'export', nach: 'sharepoint-ifc', punkte: [[440, 271], [412, 333]] },
        { art: 'daten', von: 'export', nach: 'modell-ifc', punkte: [[510, 271], [552, 333]] },
        { art: 'daten', von: 'modell-ifc', nach: 'viewer', punkte: [[566, 367], [590, 429]] },
        { art: 'daten', von: 'excel-vorlage', nach: 'vorlage', punkte: [[474, 543], [474, 491]] },
        { art: 'daten', von: 'ids-datei', nach: 'ids', punkte: [[726, 367], [726, 429]] },
        { art: 'daten', von: 'ids', nach: 'ids-bericht', punkte: [[726, 491], [726, 543]] },
        { art: 'daten', von: 'ids', nach: 'bcf-datei', punkte: [[760, 429], [760, 397], [960, 397], [960, 369]] },
        { art: 'daten', von: 'abfuellen', nach: 'workbook', punkte: [[852, 491], [852, 543]] },
        { art: 'daten', von: 'bcf', nach: 'bcf-datei', punkte: [[1022, 352], [973, 352]] },
        { art: 'daten', von: 'bcf-datei', nach: 'anpassen', punkte: [[960, 335], [960, 240], [1022, 240]] },
        { art: 'daten', von: 'werte', nach: 'aenderungen', punkte: [[1534, 491], [1534, 543]] },
        { art: 'daten', von: 'ablegen', nach: 'sp-geteilt', punkte: [[1800, 560], [1858, 560]] },
        { art: 'daten', von: 'veroeffentlichen', nach: 'sp-veroeff', punkte: [[2010, 524], [2038, 488]] },
        { art: 'daten', von: 'sp-veroeff', nach: 'laden', punkte: [[2068, 488], [2096, 524]] },
        { art: 'daten', von: 'projekt-pbix', nach: 'laden', punkte: [[2217, 555], [2168, 555]] }
      ]
    },

    grundlagen: {
      titel: 'Grundlagen pflegen',
      uebergeordnet: 'haupt',
      beschreibung: 'Zwei eigene Prozesse mit eigenem Takt, nicht bei jedem Modellstand: Die Materialdatenbank wird nachgeführt, wenn eine neue KBOB-Version oder neue EPD vorliegen, die Bauteilliste, wenn ein Bauteil fehlt oder sich ändert.',
      breite: 620, hoehe: 450,
      lanes: [{ id: 'gp-im', pool: 'Materialdatenbank pflegen', name: 'Informationsmanagement', werkzeug: 'Ökobilanz-Grundlagen', y0: 100, y1: 305, farbe: 2 },
        { id: 'gp-im-bauteile', pool: 'Bauteilliste pflegen', name: 'Informationsmanagement', werkzeug: 'Ökobilanz-Grundlagen', y0: 325, y1: 500, farbe: 2 }],
      elemente: [
        { id: 'gp-start', typ: 'start', lane: 'gp-im', x: 150, y: 190, titel: 'Neue KBOB-Version oder EPD',
          zeilen: ['Neue KBOB-Version', 'oder EPD'],
          text: 'Eine neue Version der KBOB-Ökobilanzdaten erscheint oder für ein Produkt liegt eine neue EPD vor.' },
        { id: 'gp-pflegen', typ: 'benutzer', lane: 'gp-im', x: 290, y: 190, titel: 'Materialdatenbank pflegen',
          zeilen: ['Materialdatenbank', 'pflegen'],
          text: 'Die KBOB-Werte und die EPD-Werte werden vereinheitlicht und in der Materialdatenbank geführt.',
          anleitung: [
            'KBOB-Ökobilanzdaten in der gewünschten Version bereitstellen.',
            'Fehlende Produkte mit EPD-Werten ergänzen.',
            'KBOB- und EPD-Werte in der Materialdatenbank vereinheitlichen.'
          ] },
        { id: 'gp-db', typ: 'datenspeicher', lane: 'gp-im', x: 290, y: 272, titel: 'Materialdatenbank',
          beschriftung: { x: 316, y: 276, anker: 'start' },
          text: 'Die vereinheitlichten Umweltkennwerte aus KBOB und EPD. Revit liest sie bei der Modellierung.',
          siehe: ['materialdatenbank'] },
        { id: 'gp-ende', typ: 'ende', lane: 'gp-im', x: 440, y: 190, titel: 'Materialdatenbank aktuell',
          zeilen: ['Materialdatenbank', 'aktuell'],
          text: 'Die Materialdatenbank ist auf dem neuen Stand und steht für die Modellierung bereit.' },

        { id: 'gp-start-bauteile', typ: 'start', lane: 'gp-im-bauteile', x: 150, y: 380, titel: 'Bauteil fehlt oder ändert sich',
          zeilen: ['Bauteil fehlt', 'oder ändert sich'],
          text: 'Für die Modellierung fehlt ein Bauteil in der Liste oder ein bestehendes ändert sich.' },
        { id: 'gp-bauteile', typ: 'benutzer', lane: 'gp-im-bauteile', x: 290, y: 380, titel: 'Bauteilliste pflegen',
          text: 'Die Bauteilliste gliedert die Bauteile feiner als der eBKP-H. Jedes Bauteil der Liste gehört zu einer eBKP-H-Nummer. Die Angaben fliessen in die Modellierung in Revit ein.',
          anleitung: [
            'Fehlende Bauteile ergänzen und geänderte anpassen.',
            'Jedem Bauteil die eBKP-H-Nummer zuordnen.',
            'Die Liste für die Modellierung in Revit bereitstellen.'
          ] },
        { id: 'gp-liste', typ: 'datenspeicher', lane: 'gp-im-bauteile', x: 290, y: 462, titel: 'Bauteilliste',
          beschriftung: { x: 316, y: 466, anker: 'start' },
          text: 'Die Liste der Bauteile, feiner gegliedert als der eBKP-H. Sie dient als Grundlage für die Modellierung in Revit.',
          siehe: ['bauteilliste'] },
        { id: 'gp-ende-bauteile', typ: 'ende', lane: 'gp-im-bauteile', x: 440, y: 380, titel: 'Bauteilliste aktuell',
          text: 'Die Bauteilliste ist nachgeführt und steht für die Modellierung bereit.' }
      ],
      fluesse: [
        { von: 'gp-start', nach: 'gp-pflegen' },
        { von: 'gp-pflegen', nach: 'gp-ende' },
        { art: 'daten', von: 'gp-pflegen', nach: 'gp-db', punkte: [[290, 221], [290, 254]] },
        { von: 'gp-start-bauteile', nach: 'gp-bauteile' },
        { von: 'gp-bauteile', nach: 'gp-ende-bauteile' },
        { art: 'daten', von: 'gp-bauteile', nach: 'gp-liste', punkte: [[290, 411], [290, 444]] }
      ]
    },

    projekt: {
      titel: 'Projekt vorbereiten',
      uebergeordnet: 'haupt',
      beschreibung: 'Eigener Prozess, einmal pro Projekt: Projektordner mit den CDE-Zuständen anlegen und die passende Power-BI-Vorlage öffnen. Danach läuft der LCA Workflow für jeden Modellstand.',
      breite: 780, hoehe: 280,
      lanes: [{ id: 'pv-im', name: 'Informationsmanagement', werkzeug: 'SharePoint, Power BI', y0: 100, y1: 330, farbe: 2 }],
      elemente: [
        { id: 'pv-start', typ: 'start', lane: 'pv-im', x: 150, y: 210, titel: 'Neues Projekt',
          text: 'Ein neues Projekt soll mit dem LCA Workflow bilanziert werden.' },
        { id: 'pv-ordner', typ: 'benutzer', lane: 'pv-im', x: 280, y: 210, titel: 'Projektordner anlegen',
          zeilen: ['Projektordner', 'anlegen'],
          text: 'Auf SharePoint entsteht der Projektordner mit den vier Zustandsordnern nach ISO 19650.',
          anleitung: ['Projektordner anlegen, aufgebaut wie die bestehenden.', 'Darin «01_In_Arbeit», «02_Geteilt», «03_Veroeffentlicht» und «04_Archiviert» anlegen.'],
          siehe: ['sp-geteilt'] },
        { id: 'pv-sp', typ: 'datenspeicher', lane: 'pv-im', x: 280, y: 298, titel: 'SharePoint-Ordner',
          beschriftung: { x: 306, y: 302, anker: 'start' },
          text: 'Der neue Projektordner mit den Zustandsordnern.',
          siehe: ['sp-geteilt'] },
        { id: 'pv-pbi', typ: 'benutzer', lane: 'pv-im', x: 450, y: 210, titel: 'Power-BI-Vorlage wählen und öffnen',
          zeilen: ['Power-BI-Vorlage', 'wählen und öffnen'],
          text: 'Je nach Zweck und Adressaten wird eine der Power-BI-Vorlagen gewählt und als Projekt.pbix im Projektordner gespeichert.',
          anleitung: ['Die passende Power-BI-Vorlage wählen.', 'Öffnen und als Projekt.pbix im Projektordner speichern.', 'Beim Öffnen die Parameter eingeben: Ordner «03_Veroeffentlicht» des Projekts und die Mappe mit den Grenzwerten.'],
          werkzeuge: ['Microsoft Power BI'] },
        { id: 'pv-vorlagen', typ: 'datenobjekt', sammlung: true, lane: 'pv-im', x: 450, y: 126, titel: 'Power-BI-Vorlagen',
          beschriftung: { x: 469, y: 130, anker: 'start' },
          text: 'Mehrere Vorlagen für Power BI, je nach Zweck der Auswertung und Adressaten.' },
        { id: 'pv-pbix', typ: 'datenobjekt', lane: 'pv-im', x: 450, y: 296, titel: 'Projekt.pbix',
          beschriftung: { x: 469, y: 300, anker: 'start' },
          text: 'Die Power-BI-Datei des Projekts. Sie liest im LCA Workflow die veröffentlichten Mappen.',
          siehe: ['laden'] },
        { id: 'pv-ende', typ: 'ende', lane: 'pv-im', x: 590, y: 210, titel: 'Projekt bereit',
          text: 'Projektordner und Power-BI-Datei sind bereit. Der LCA Workflow kann für jeden Modellstand laufen.',
          siehe: ['start'] }
      ],
      fluesse: [
        { von: 'pv-start', nach: 'pv-ordner' },
        { von: 'pv-ordner', nach: 'pv-pbi' },
        { von: 'pv-pbi', nach: 'pv-ende' },
        { art: 'daten', von: 'pv-ordner', nach: 'pv-sp', punkte: [[280, 241], [280, 280]] },
        { art: 'daten', von: 'pv-vorlagen', nach: 'pv-pbi', punkte: [[450, 143], [450, 179]] },
        { art: 'daten', von: 'pv-pbi', nach: 'pv-pbix', punkte: [[450, 241], [450, 279]] }
      ]
    },

    'office-skript': {
      titel: 'Office-Skript «Aktualisieren»',
      beschreibung: 'Das Skript läuft zweimal pro Stand: in Schritt 5.1 zum Einlesen des Exports und in Schritt 7.1 zum Rechnen mit den Eingaben. Darum ist es ein eigener Prozess, den beide Schritte aufrufen.',
      breite: 900, hoehe: 400,
      lanes: [{ id: 'skript-bahn', name: 'Office-Skript', werkzeug: 'Excel', y0: 40, y1: 370, farbe: 2 }],
      elemente: [
        { id: 'skript-start', typ: 'start', lane: 'skript-bahn', x: 150, y: 205, titel: 'Skript gestartet',
          text: 'Das Skript wird in Excel über «Automatisieren › Aktualisieren» gestartet.' },
        { id: 'lesen', typ: 'skript', lane: 'skript-bahn', x: 270, y: 205, titel: 'Daten lesen',
          text: 'Das Skript liest den Export des Viewers, Annahmen, Spaltenzuordnung, KBOB-Liste, SIA 2032 Anhang C, die Eingaben in Materialliste und Bauteilkatalog und die Liste der eigenen Eingaben. Jede Tabelle mit wenigen Abfragen.' },
        { id: 'rechnen', typ: 'skript', lane: 'skript-bahn', x: 410, y: 205, titel: 'Tabellen berechnen',
          text: 'Gerechnet wird ohne Excel, nur mit den gelesenen Daten. Wo das Modell einen Wert hat, gilt er. Eine Eingabe übersteuert ihn. Fehlt er, wird er wo möglich aus der KBOB-Liste ergänzt.' },
        { id: 'schreiben', typ: 'skript', lane: 'skript-bahn', x: 550, y: 205, titel: 'Tabellen schreiben',
          text: 'Die vier Tabellen und die Liste der eigenen Eingaben werden als Werte geschrieben, ohne Formeln. Die Tabellen bleiben bestehen, nur die Zahl ihrer Zeilen ändert sich. Im Bauteilkatalog trennt eine dickere Linie die Bauteiltypen.' },
        { id: 'stand', typ: 'skript', lane: 'skript-bahn', x: 690, y: 205, titel: 'Stand festhalten',
          text: 'Das Skript trägt ein, mit welchen Einstellungen gerechnet wurde. Ändert danach jemand eine Einstellung oder Eingabe, zeigt die Mappe «Ergebnisse veraltet», bis das Skript wieder läuft.' },
        { id: 'skript-ende', typ: 'ende', lane: 'skript-bahn', x: 800, y: 205, titel: 'Tabellen aktuell',
          text: 'Alle Ergebnistabellen sind aktuell. Eine Kurzfassung steht im Ausgabefenster des Skripts.' },

        { id: 'in-roh', typ: 'datenobjekt', lane: 'skript-bahn', x: 180, y: 112, titel: 'Viewer-Export', beschriftung: { x: 180, y: 84, anker: 'middle' },
          text: 'Das Blatt «IFC Properties» aus dem IFC Viewer: eine Zeile je Bauteil, die Schichten nebeneinander in Spalten. Dazu, wenn vorhanden, das Blatt mit den Projektdaten.' },
        { id: 'in-annahmen', typ: 'datenobjekt', lane: 'skript-bahn', x: 250, y: 112, titel: 'Annahmen', beschriftung: { x: 250, y: 84, anker: 'middle' },
          text: 'Das Blatt mit den Vorgaben, zum Beispiel KBOB-Version, Mengenquelle, Armierungsstahl und Schalung.' },
        { id: 'in-kbob', typ: 'datenobjekt', lane: 'skript-bahn', x: 320, y: 112, titel: 'KBOB-Liste', beschriftung: { x: 320, y: 84, anker: 'middle' },
          text: 'KBOB-Ökobilanzdaten in mehreren Versionen und SIA 2032 Anhang C für die Lebensdauer.' },
        { id: 'in-eingaben', typ: 'datenobjekt', lane: 'skript-bahn', x: 390, y: 112, titel: 'Eingaben', beschriftung: { x: 390, y: 84, anker: 'middle' },
          text: 'Die gelben Eingabespalten in Materialliste und Bauteilkatalog, dazu übernommene Eingaben aus einer bisherigen Mappe. Sie bleiben erhalten, solange der Modellwert gleich bleibt.' },

        { id: 't-materialliste', typ: 'datenobjekt', lane: 'skript-bahn', x: 445, y: 305, titel: 'Materialliste',
          text: 'Ein Material pro Zeile: Modellwerte, KBOB-Ergänzung, Eingaben und die verwendeten Kennwerte mit Quelle.' },
        { id: 't-bauteilkatalog', typ: 'datenobjekt', lane: 'skript-bahn', x: 515, y: 305, titel: 'Bauteilkatalog', beschriftung: { x: 515, y: 345, anker: 'middle' },
          text: 'Ein Bauteiltyp mit einer Schicht oder einem Profil pro Zeile. Material, Schichtdicke, Lebensdauer, Bewehrungsgehalt und Holzständeranteil lassen sich eingeben.' },
        { id: 't-bauteile', typ: 'datenobjekt', lane: 'skript-bahn', x: 585, y: 305, titel: 'Bauteile',
          text: 'Ein Bauteil pro Zeile: Volumen, Fläche, Quellen, Abweichungen, Summen und Prüfhinweis.' },
        { id: 't-masterliste', typ: 'datenobjekt', lane: 'skript-bahn', x: 655, y: 305, titel: 'Masterliste',
          text: 'Ein Bauteil mit einer Schicht oder einem Profil pro Zeile, dazu Bewehrung, Holzständer und Schalung als eigene Zeilen. Grundlage aller Summen.' },
        { id: 't-projektdaten', typ: 'datenobjekt', lane: 'skript-bahn', x: 725, y: 305, titel: 'Projektdaten', beschriftung: { x: 725, y: 345, anker: 'middle' },
          text: 'Angaben zum Projekt, die Geschosse und der ganze Export der Projektdaten, untereinander statt nebeneinander.' }
      ],
      fluesse: [
        { von: 'skript-start', nach: 'lesen' },
        { von: 'lesen', nach: 'rechnen' },
        { von: 'rechnen', nach: 'schreiben' },
        { von: 'schreiben', nach: 'stand' },
        { von: 'stand', nach: 'skript-ende' },
        { art: 'daten', von: 'in-roh', nach: 'lesen' },
        { art: 'daten', von: 'in-annahmen', nach: 'lesen' },
        { art: 'daten', von: 'in-kbob', nach: 'lesen' },
        { art: 'daten', von: 'in-eingaben', nach: 'lesen' },
        { art: 'daten', von: 'schreiben', nach: 't-materialliste' },
        { art: 'daten', von: 'schreiben', nach: 't-bauteilkatalog' },
        { art: 'daten', von: 'schreiben', nach: 't-bauteile' },
        { art: 'daten', von: 'schreiben', nach: 't-masterliste' },
        { art: 'daten', von: 'schreiben', nach: 't-projektdaten' }
      ]
    }
  }
};
