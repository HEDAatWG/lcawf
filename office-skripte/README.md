# Office-Skripte

Die Office-Skripte des LCA Workflows. Die `.ts`-Dateien hier sind die Quelle: Änderungen zuerst
hier machen und committen, dann den Code in Excel ersetzen. Eine Einführung in Office-Skripte und
TypeScript steht in [`dokumente/office-skripte.pdf`](../dokumente/office-skripte.pdf).

| Skript | Schritt im Workflow | Stand |
|---|---|---|
| [`Aktualisieren.ts`](Aktualisieren.ts) | Office-Skript «Aktualisieren»: rechnet Materialliste, Bauteilkatalog, Bauteile und Masterliste | fertig |
| (kein eigenes Skript) | Export einlesen nach der IDS-Prüfung: erster Lauf von «Aktualisieren» | fertig |
| (kein eigenes Skript) | Eingaben übernehmen: Zeilen in «Annahmen_Übernahme» einfügen, dann «Aktualisieren» | fertig |

Zum Ausdrucken: [`dokumente/office-skript-aktualisieren.pdf`](../dokumente/office-skript-aktualisieren.pdf). Nach jeder
Änderung am Skript neu erzeugen: `python werkzeuge/skript_zu_pdf.py`.

## Einrichten in Excel

1. Excel öffnen, **Automatisieren › Neues Skript**.
2. Den Inhalt der `.ts`-Datei einfügen und unter dem Namen des Skripts speichern, z. B. «Aktualisieren».
3. Über **Speichern unter** in den SharePoint-Ordner `Office-Skripte/` legen, damit das Team es ausführen kann.
4. Ausführen über **Automatisieren › Aktualisieren** oder eine Schaltfläche in der Mappe.

Voraussetzungen: Excel im Web, Excel für Windows ab Version 2210 oder Excel für Mac, eine Microsoft-365-Lizenz
für Unternehmen oder Bildung und eine Internetverbindung.

## «Aktualisieren»: was das Skript erwartet

Das Skript liest und schreibt Tabellen und benannte Zellen über ihre Namen. Fehlt eine Tabelle oder weichen
die Spalten einer Ergebnistabelle ab, bricht es mit einer Meldung ab, ohne etwas zu ändern.

| Art | Namen |
|---|---|
| Export des IFC Viewers | Blatt «IFC Properties» mit den Spalten `GlobalId`, `Entity` und `IfcMaterial…` (Tabellenname beliebig) |
| Import und Ansichten | benannte Zellen `LCA_Imp_…` (Blatt Import), Pivots `P_Material` und `P_Bauteilkatalog` |
| Zuordnung und Grundlagen | `T_Spalten` (Spaltenzuordnung), `T_KBOB_Material`, `T_Amortisation` |
| Annahmen (benannte Zellen) | `LCA_KBOB_Version`, `LCA_Mengenquelle`, `LCA_Vol_Basis`, `LCA_Bew_Aktiv`, `LCA_Bew_Stahl`, `LCA_Holz_Anteil`, `LCA_Holz_Material`, `LCA_Holz_Kennung`, `LCA_Holz_Bauteil`, `LCA_Kennung_Mager`, `LCA_Mat_OhneWirkung`, `LCA_Lebensdauer_Quelle`, `LCA_Amort_Variante`, `LCA_Tol_Vol`, `LCA_Tol_Flaeche`, `LCA_Tol_Dicke` |
| Eingaben (gelesen und erhalten) | `T_Materialliste`, `T_Bauteilkatalog`, benannte Zellen `EIN_…` der Eingabeblätter (Liste in `T_Eingabefelder`) |
| Eingaben sichern und übernehmen | `T_Annahmen_Export` (geschrieben), `T_Annahmen_Uebernahme` (gelesen, Status geschrieben) |
| Ergebnisse (geschrieben) | `T_Materialliste`, `T_Bauteilkatalog`, `T_Bauteile`, `T_Masterliste` |

Die Vorlage dazu ist `Oekobilanz_template_v3.xlsx` (liegt nicht im Repository, siehe `.gitignore`).
Mappen aus der Vorlage v2 laufen mit diesem Skript nicht, ihnen fehlen die Blätter für die Annahmen.

### Export aus dem Viewer

Der Viewer gibt eine Zeile je Bauteil aus, die Schichten stehen nebeneinander in Spalten
(`IfcMaterial.ForLayerSet.Layer[1]…`). Das Skript macht daraus eine Zeile je Schicht oder Profil.

- **Welcher Export gilt?** Das offene Blatt, wenn es ein Export ist. Sonst der zuletzt verwendete (Blatt Import).
- **Material am Bauteil und am Typ:** Es gilt das am Bauteil. Der Viewer liefert bei manchen Bauteilen beide.
- **Spaltennamen** stehen in `T_Spalten`. Bei Materialien steht dort nur das Ende des Namens, z. B. `Material.Name`.
- **Einheiten:** Längen, Flächen und Volumen müssen in m, m² und m³ sein, sonst bricht das Skript ab.
- **Nötige Spalten:** alle Namen aus `T_Spalten`, dazu die Spalten `.Unit`, `LayerThickness`, `Profile.XDim` und `Profile.YDim`.

### Bauteile im Viewer zeigen

Die Blätter «Ansicht Material» und «Ansicht Bauteilkatalog» sind Pivots auf der Masterliste. Ein Klick auf eine
Zeile zeigt die Bauteile im IFC Viewer. Das geht, weil die Masterliste die Spalte `GlobalId` hat. Geändert wird in
der Materialliste und im Bauteilkatalog, danach «Aktualisieren».

### Eingaben in einen neuen Stand übernehmen

1. In der alten Mappe «Aktualisieren» ausführen. Das Blatt «Annahmen_Export» listet danach alle Eingaben.
2. Dort die Zeilen ab A6 kopieren und in der neuen Mappe im Blatt «Annahmen_Übernahme» in A6 als Werte einfügen.
3. In der neuen Mappe «Aktualisieren» ausführen. Die gelben Felder sind ausgefüllt.
4. Die Spalte «Status» durchgehen. Bei «prüfen» gilt der Modellwert. Soll die Eingabe gelten: «ja» in die
   Spalte «Übernehmen (ja)» schreiben und erneut «Aktualisieren».

Die Regeln der Zuordnung stehen in Abschnitt 9 der Rechenregeln.

Die Rechenregeln stehen in [`dokumente/rechenregeln.md`](../dokumente/rechenregeln.md).

## Herkunft

`Aktualisieren.ts` und die Rechenregeln stammen aus dem früheren Repository `HEDAatWG/ifc-to-excel`
(Stand Commit `1f3e646` vom 16.12.2026). Die Python-Skripte von dort braucht der Workflow nicht mehr: Die Daten
kommen jetzt über den Flinker IFC Viewer mit IDS in die Mappe.
