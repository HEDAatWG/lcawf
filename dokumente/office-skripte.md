# Office-Skripte im LCA Workflow

Einführung für die Bachelorarbeit: Herkunft, Technik, Sprache, Funktionsweise und das Skript «Aktualisieren». Stand 31.12.2026.

## Kurz gesagt

Office-Skripte sind kleine Programme, die Abläufe in Excel automatisieren. Sie sind in **TypeScript** geschrieben, laufen in Excel im Web, unter Windows und auf dem Mac und greifen nur auf die geöffnete Mappe zu. Im LCA Workflow erledigen sie alles, was früher Python-Skripte und Formeln gemacht haben: den Export des IFC Viewers einlesen und die Ökobilanz rechnen und die Eingaben eines früheren Standes übernehmen. Beides macht das Skript «Aktualisieren».

- Starten: in Excel im Menüband **Automatisieren**, oder über eine Schaltfläche in der Mappe, oder aus Power Automate.
- Speicherort: eine Datei mit der Endung `.osts` in OneDrive oder SharePoint, nicht in der Mappe selbst.
- Quelle im Repository: der Code liegt als `.ts`-Datei im Ordner `office-skripte/`.

## Wie Office-Skripte entstanden sind

Microsoft stellte Office-Skripte im **Januar 2020** als öffentliche Vorschau für **Excel im Web** vor. Im **Frühling 2021** wurden sie für Excel im Web allgemein verfügbar. Später kamen die Desktop-Versionen dazu: Excel für Windows ab **Version 2210** und Excel für Mac.

Der Hintergrund: VBA-Makros, die klassische Automatisierung in Excel, laufen nur in der Desktop-Version und haben vollen Zugriff auf den Computer. Für Excel im Browser und für die Zusammenarbeit über die Cloud brauchte es eine Lösung, die überall läuft und sicherer ist. Office-Skripte sind diese Lösung. Sie ersetzen VBA nicht vollständig, sind aber die Richtung, in die Microsoft die Automatisierung in Excel weiterentwickelt.

Zum Einstieg gibt es einen **Aufzeichner** (Action Recorder): Er zeichnet Klicks und Eingaben in Excel auf und schreibt daraus ein Skript. Im **Code-Editor** lässt sich das Skript danach anpassen oder ganz von Hand schreiben.

## Die Technik dahinter

### Wo ein Skript läuft

Ein Office-Skript läuft nicht im Excel-Programm selbst, sondern in einer abgeschirmten JavaScript-Umgebung. Es spricht mit der Mappe über eine Programmierschnittstelle (API) mit dem Namen `ExcelScript`. Das hat zwei Folgen:

- **Sicherheit:** Ein Skript sieht nur die Mappe, in der es läuft. Es kommt nicht an Dateien auf dem Computer, an andere Mappen oder an andere Programme heran.
- **Rundgänge:** Jede Abfrage an die Mappe, zum Beispiel `getValues()`, ist ein Rundgang zwischen Skript und Excel. Excel im Web führt das über das Internet aus. Viele kleine Abfragen machen ein Skript langsam, wenige grosse machen es schnell.

Der Code wird synchron geschrieben, also Zeile für Zeile. Microsoft wandelt ihn beim Ausführen intern in asynchrone Abschnitte um. Man muss sich darum nicht kümmern, sollte aber wissen, dass jede `get…`-Methode auf Excel wartet.

### Was es braucht

| Voraussetzung | Angabe von Microsoft |
|---|---|
| Programm | Excel im Web, Excel für Windows ab Version 2210, Excel für Mac |
| Lizenz | Microsoft 365 für Unternehmen oder Bildung, z. B. Business, E3, E5, A3, A5 |
| Speicher | OneDrive for Business, Freigabelinks innerhalb der Organisation erlaubt |
| Verbindung | Internet, «verbundene Erfahrungen» in Office eingeschaltet |

Private Microsoft-365-Abos können Office-Skripte nur als Vorschau nutzen.

### Grenzen

| Grenze | Wert |
|---|---|
| Datenmenge pro Abfrage (Excel im Web) | 5 MB |
| Grösse eines Bereichs | 5 Millionen Zellen |
| Zeit für einen Lauf aus Power Automate | 120 Sekunden |
| Aufrufe aus Power Automate | 1 600 pro Person und Tag |
| Skript ruft anderes Skript auf | nicht möglich |
| Automatischer Start bei einer Änderung in der Mappe | nicht möglich, Skripte starten nur von Hand oder aus Power Automate |
| Zugriff auf das Internet (`fetch`) | in Power Automate nicht möglich |

Für den Workflow heisst das: Nach einer Anpassung in der Mappe muss man «Aktualisieren» selbst auslösen. Weil ein Skript nur die geöffnete Mappe sieht, kopiert man die Eingaben eines früheren Standes von Hand in die neue Mappe. Zuordnen und Ausfüllen übernimmt danach das Skript.

### Wo die Skripte liegen

Excel speichert ein Skript als `.osts`-Datei, standardmässig im eigenen OneDrive unter `Dokumente/Office Scripts/`. Excel führt ein Skript nur aus, wenn es im OneDrive der Person liegt, in einem SharePoint-Ordner oder mit der Mappe geteilt ist.

- Ein Skript im **eigenen OneDrive** gehört dieser Person. Verlässt sie die Firma, ist es weg.
- Ein Skript in **SharePoint** gehört dem Team. Alle mit Zugriff auf den Ordner können es ausführen. Im LCA Workflow liegt es deshalb im SharePoint-Ordner `Office-Skripte/`.
- Die `.osts`-Datei enthält den Code verpackt. Die lesbare Quelle für die Bachelorarbeit und für Änderungen ist die `.ts`-Datei in diesem Repository.

## Office-Skripte und VBA im Vergleich

| | VBA-Makros | Office-Skripte |
|---|---|---|
| Sprache | Visual Basic for Applications | TypeScript |
| Läuft in | Excel für Windows und Mac (Desktop) | Excel im Web, Windows, Mac |
| Gespeichert | in der Mappe (`.xlsm`) | als `.osts` in OneDrive oder SharePoint, Mappe bleibt `.xlsx` |
| Zugriff | ganzer Computer, andere Programme | nur die geöffnete Mappe |
| Auslöser | Schaltflächen, Ereignisse in der Mappe | von Hand, Schaltfläche, Power Automate |
| Lizenz | in Excel enthalten | Microsoft 365 für Unternehmen oder Bildung |

Darum bleibt die Mappe im Workflow eine normale `.xlsx`, und Power BI kann sie ohne Weiteres lesen.

## TypeScript in fünf Minuten

TypeScript ist JavaScript mit **Typen**. Microsoft hat die Sprache 2012 veröffentlicht. Typen sagen, welche Art von Wert eine Variable enthält, zum Beispiel Zahl oder Text. Der Editor prüft das schon beim Schreiben und meldet Fehler, bevor das Skript läuft. Office-Skripte verwenden TypeScript in der Version 4.0.3.

### Variablen und Typen

```
const version = "V9.0";             // const: Wert bleibt gleich
let anzahl = 0;                      // let: Wert darf sich ändern
let dichte: number = 2400;           // Typ ausdrücklich angegeben
let name: string = "Beton C30/37";
let bilanzrelevant: boolean = true;
let dicken: number[] = [0.2, 0.05];  // Liste (Array) von Zahlen
```

Die wichtigsten Typen sind `number` (Zahl), `string` (Text), `boolean` (wahr oder falsch) und Listen wie `number[]`. Ein Wert, der mehrere Typen haben kann, wird mit `|` beschrieben. So steht es in «Aktualisieren» für eine Excel-Zelle:

```
type Wert = string | number | boolean;   // eine Zelle ist Text, Zahl oder wahr/falsch
```

### Objekte und eigene Typen

Ein Objekt fasst mehrere Werte unter Namen zusammen. Mit `interface` oder `type` beschreibt man seinen Aufbau:

```
type Zeile = { [spalte: string]: Wert };   // Zeile einer Tabelle: Spaltenname -> Wert

const material: Zeile = { "Material": "Beton C30/37", "Dichte (kg/m3)": 2400 };
material["Dichte (kg/m3)"];               // 2400
```

So arbeitet «Aktualisieren»: Eine Zeile einer Tabelle ist ein Objekt mit den Spaltennamen von Excel. Was im Code steht, findet man unter demselben Namen in der Mappe.

### Funktionen

Eine Funktion bekommt Werte (Parameter) und gibt ein Ergebnis zurück. Die Typen stehen hinter dem Doppelpunkt:

```
function masse(volumen: number, dichte: number): number {
  return volumen * dichte;
}
```

### Bedingungen und Schleifen

```
if (dichte > 0) {
  anzahl = anzahl + 1;
} else {
  console.log("Dichte fehlt");
}

for (const d of dicken) {     // für jedes Element der Liste
  console.log(d);
}
```

### Listen verarbeiten

Statt Schleifen schreibt man oft kurze Pfeilfunktionen (`=>`). In Office-Skripten müssen solche Rückruffunktionen Pfeilfunktionen sein.

```
const summe = dicken.reduce((s, d) => s + d, 0);       // alle Dicken addieren
const dick = dicken.filter((d) => d > 0.1);            // nur Dicken über 0.1 m
const texte = dicken.map((d) => `${d * 1000} mm`);     // Text mit eingesetztem Wert
```

### Fehler melden

```
if (!table) throw new Error("Tabelle T_Materialliste fehlt in der Mappe.");
```

`throw` bricht das Skript ab und zeigt die Meldung im Ausgabefenster.

### Was in Office-Skripten nicht erlaubt ist

- der Typ `any` (beliebiger Typ), weder ausdrücklich noch stillschweigend
- `eval` und Bibliotheken aus dem Internet
- Generatorfunktionen und `Array.sort` mit Excel-Objekten
- eigene Namen `Excel`, `ExcelScript` und `console`, diese sind reserviert

## Wie ein Office-Skript aufgebaut ist

Jedes Skript hat eine Funktion `main`. Excel ruft sie beim Start auf und übergibt die Mappe:

```
function main(workbook: ExcelScript.Workbook) {
  const blatt = workbook.getWorksheet("Annahmen");
  const zelle = blatt.getRange("B2");
  console.log(zelle.getValue());     // Wert lesen und im Ausgabefenster zeigen
  zelle.setValue(42);                // Wert schreiben
}
```

Das Objektmodell folgt dem Aufbau von Excel:

| Objekt | Bedeutung | Beispiel |
|---|---|---|
| `Workbook` | die Mappe | `workbook.getTable("T_Materialliste")` |
| `Worksheet` | ein Blatt | `workbook.getWorksheet("Annahmen")` |
| `Range` | ein Bereich von Zellen | `blatt.getRange("A1:C10")` |
| `Table` | eine formatierte Excel-Tabelle | `table.getRangeBetweenHeaderAndTotal()` |
| `NamedItem` | ein benannter Bereich | `workbook.getNamedItem("LCA_KBOB_Version")` |

Methoden beginnen mit `get…` (lesen) oder `set…` (schreiben). `getValues()` liefert einen Bereich als zweidimensionale Liste: Zeilen, darin Zellen. `setValues()` schreibt eine solche Liste zurück. Gibt es ein Objekt nicht, liefert `get…` den Wert `undefined`. Darum prüft «Aktualisieren» nach jedem `getTable`, ob die Tabelle da ist.

## Das Muster Lesen, Rechnen, Schreiben

Weil jede Abfrage ein Rundgang ist, arbeitet «Aktualisieren» in drei Schritten:

1. **Lesen:** jede Tabelle mit wenigen Abfragen ganz einlesen.
2. **Rechnen:** nur mit den gelesenen Daten, ohne Excel.
3. **Schreiben:** die Ergebnisse in grossen Blöcken zurückschreiben, 1 000 Zeilen pro Abfrage.

Eine frühere Fassung fragte beim Lesen für jede Zeile neu nach. Beim Hybrid-Modell waren das 3 792 Abfragen. Die heutige Fassung braucht unter 100, unabhängig von der Grösse des Modells, und rechnet in weniger als einer Sekunde. Microsoft empfiehlt dasselbe: Daten vor Schleifen lesen und lokal halten, kein `try…catch` in Schleifen, wenige `console.log`.

## Das Skript «Aktualisieren»

Die Datei `office-skripte/Aktualisieren.ts` hat rund 1 500 Zeilen in acht Abschnitten. `main` steht zuoberst und zeigt den ganzen Ablauf auf einer Seite:

| Abschnitt | Inhalt |
|---|---|
| 1 Ablauf | `main`: Lesen, Rechnen, Schreiben, Kurzfassung ausgeben |
| 2 Festlegungen | Betonklassen, Luftschichten, Blockgrösse, Eingabespalten und Spalten der Tabellen |
| 3 Datentypen | was ein `Eingang`, ein `Modell` und ein `Teil` (Schicht oder Profil) enthalten |
| 4 Lesen | Einstellungen, KBOB-Liste, SIA 2032 Anhang C, Export der Bauteile und Export der Projektdaten |
| 5 Eigene Eingaben | prüfen, übernehmen, als Liste sichern |
| 6 Rechnen | Bauteile, Materialliste, Bauteilkatalog, Masterliste mit Summen |
| 7 Schreiben | Tabellen als Werte, Trennlinien im Bauteilkatalog, Projektdaten, Stand der Ergebnisse |
| 8 Hilfsfunktionen | Zahlen und Texte sicher umwandeln |

Zum Lesen reicht zuerst `main`, danach `rechne` und `baueMasterliste`: Dort steht die ganze Rechnung. Farben, Zahlenformate und Dropdowns kommen aus der Vorlage und nicht aus dem Skript.

Es liest den Export des IFC Viewers (Blatt «IFC Properties»), dazu `T_Spalten` (Spaltenzuordnung), `T_KBOB_Material`, `T_Amortisation` und die bisherigen Eingaben in `T_Materialliste` und `T_Bauteilkatalog`. Die Annahmen stehen als benannte Zellen `LCA_…` auf dem Blatt «Eingaben_Allgemein», zum Beispiel `LCA_KBOB_Version`, `LCA_Bew_Stahl` oder `LCA_Schalung_Aktiv`. Der Holzständeranteil steht je Bauteiltyp und Schicht im Bauteilkatalog.

Die Einstellungen liest es aus der Tabelle `T_Stand` («Eingaben_Allgemein», Abschnitt 8) und trägt dort am Schluss ein, womit gerechnet wurde. Ändert danach jemand eine Einstellung oder eine Eingabe, zeigt die Mappe «Ergebnisse veraltet», bis das Skript wieder läuft.

Gibt es in der Mappe auch den Export der Projektdaten, stellt das Skript ihn im Blatt «Projektdaten» senkrecht dar: die wichtigsten Angaben, die Geschosse und daneben jede Angabe des Exports. Ohne diesen Export läuft es trotzdem.

Es schreibt `T_Materialliste`, `T_Bauteilkatalog`, `T_Bauteile` und `T_Masterliste`. Bewehrung, Holzständer und Schalung sind in der Masterliste eigene Zeilen. Die Regeln dahinter stehen in `dokumente/rechenregeln.md`.

Der Viewer schreibt eine Zeile je Bauteil, die Schichten stehen nebeneinander in Spalten. «Aktualisieren» macht daraus eine Zeile je Schicht. Die Spaltennamen stehen in der Spaltenzuordnung `T_Spalten` und lassen sich dort anpassen.

Das Blatt «Ansicht» enthält zwei Pivots auf der Masterliste: nach Material und nach Bauteil. Ein Klick auf eine Zeile zeigt die Bauteile im IFC Viewer, weil die Masterliste die Spalte `GlobalId` enthält.

### Eingaben sichern und in einen neuen Stand übernehmen

Bei jedem Lauf schreibt «Aktualisieren» alle Eingaben, die vom Modell oder vom Standard der Vorlage abweichen, in die Liste «Eigene Eingaben» (Tabelle `T_Eingaben`, unten im Blatt «Annahmen»): eine Zeile je Eingabe mit Bauteiltyp, Schicht, Feld, Modellwert und Eingabe. Für einen neuen Stand:

1. In der neuen Mappe den neuen Export mit «Aktualisieren» einlesen.
2. In der alten Mappe alle Zeilen der Liste kopieren und in der neuen Mappe in dieselbe Liste als Werte einfügen, ab der ersten freien Zeile.
3. Nochmals «Aktualisieren» ausführen. Die gelben Felder sind ausgefüllt, die Spalte «Status» zeigt das Ergebnis je Zeile.

Der Modellwert hat Vorrang. Hat er sich seit der Eingabe geändert, bleibt das Feld leer und der Status lautet «prüfen». Mit «ja» in der Spalte «Übernehmen (ja)» und einem erneuten Lauf gilt die Eingabe trotzdem.

| Status | Was tun |
|---|---|
| aktiv | nichts, die Eingabe gilt |
| aktiv: gilt jetzt für 19 statt 20 Bauteile | prüfen, ob die Eingabe noch passt, dann «ja» eintragen |
| prüfen | Modellwert und Eingabe vergleichen, bei Bedarf «ja» eintragen |
| nicht gefunden | Bezeichnung oder Schicht auf den neuen Namen ändern, «ja» eintragen |
| nicht mehr nötig | nichts, das Modell liefert den Wert jetzt selbst |
| nicht übernommen | in der neuen Mappe steht schon eine andere Eingabe, bei Bedarf «ja» eintragen |
| entfernt | nichts, das Feld wurde von Hand geleert. Mit «ja» kommt die Eingabe zurück |

## Einrichten und ändern

1. In Excel **Automatisieren › Neues Skript** wählen.
2. Den Inhalt von `office-skripte/Aktualisieren.ts` einfügen und unter dem Namen «Aktualisieren» speichern.
3. Über **Speichern unter** in den SharePoint-Ordner `Office-Skripte/` legen, damit das Team es nutzen kann.
4. Wenn gewünscht, im Skriptbereich eine **Schaltfläche** in die Mappe einfügen.

Für Änderungen gilt: zuerst die `.ts`-Datei im Repository ändern und committen, dann den Code in Excel ersetzen. So bleibt nachvollziehbar, welche Fassung der Bachelorarbeit zugrunde liegt. Testen immer an einer Kopie der Mappe.

## Was sonst noch wichtig ist

- **Keine Ereignisse:** Ein Skript startet nie von selbst. Nach jeder Anpassung muss jemand «Aktualisieren» auslösen. Das steht deshalb ausdrücklich im Workflow.
- **Eingaben bleiben erhalten:** «Aktualisieren» schreibt Werte, keine Formeln. Eingaben in den gelben Spalten liest es vorher ein und schreibt sie wieder hin. Ändert sich der Modellwert dazu, gilt das Modell, und die Eingabe steht zum Bestätigen in der Liste «Eigene Eingaben».
- **Tabellen nicht umbauen:** Das Skript erkennt Tabellen und Spalten über ihre Namen. Wer Spalten umbenennt oder Tabellen löscht, bekommt eine Fehlermeldung. Abhilfe: die Mappe neu aus der Vorlage anlegen.
- **Internet und Lizenz:** Ohne Verbindung und ohne passende Microsoft-365-Lizenz laufen keine Skripte, auch in Excel für Windows nicht.
- **Power Automate:** Skripte lassen sich auch aus einem Flow starten, zum Beispiel nach dem Ablegen einer Datei. Dafür gelten 120 Sekunden pro Lauf. Für den Workflow ist das eine mögliche Erweiterung, heute nicht nötig.
- **Planen von Skripten:** Microsoft hat das zeitgesteuerte Ausführen direkt in Excel vorübergehend abgeschaltet.

## Quellen

- Microsoft Learn: Office Scripts in Excel, <https://learn.microsoft.com/en-us/office/dev/scripts/overview/excel>
- Microsoft Learn: Platform limits and requirements, <https://learn.microsoft.com/en-us/office/dev/scripts/testing/platform-limits>
- Microsoft Learn: TypeScript restrictions in Office Scripts, <https://learn.microsoft.com/en-us/office/dev/scripts/develop/typescript-restrictions>
- Microsoft Learn: Scripting fundamentals, <https://learn.microsoft.com/en-us/office/dev/scripts/develop/scripting-fundamentals>
- Microsoft Learn: Office Scripts file storage and ownership, <https://learn.microsoft.com/en-us/office/dev/scripts/overview/script-storage>
- Microsoft Learn: Improve the performance of your Office Scripts, <https://learn.microsoft.com/en-us/office/dev/scripts/develop/web-client-performance>
- Microsoft Learn: Differences between Office Scripts and VBA macros, <https://learn.microsoft.com/en-us/office/dev/scripts/resources/vba-differences>
- Microsoft Tech Community: Announcing Office Scripts (Preview), Januar 2020, <https://techcommunity.microsoft.com/t5/excel-blog/announcing-office-scripts-preview/ba-p/1093559>
