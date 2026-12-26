# Office-Skripte

Die Office-Skripte des LCA Workflows. Die `.ts`-Dateien hier sind die Quelle: Änderungen zuerst
hier machen und committen, dann den Code in Excel ersetzen. Eine Einführung in Office-Skripte und
TypeScript steht in [`dokumente/office-skripte.pdf`](../dokumente/office-skripte.pdf).

| Skript | Schritt im Workflow | Stand |
|---|---|---|
| [`Aktualisieren.ts`](Aktualisieren.ts) | Office-Skript «Aktualisieren»: rechnet Materialliste, Bauteilkatalog, Bauteile und Masterliste | fertig |
| `Abfuellen.ts` | Tabellen abfüllen nach der IDS-Prüfung | noch offen, Tabellen werden ergänzt |
| `EingabenUebernehmen.ts` | Eingaben aus dem früheren Stand übernehmen | noch offen |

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
| Rohtabellen aus dem Modell | `T_Elemente`, `T_Bauteil_Material`, `T_Materialien`, `T_Profiles` |
| Zuordnung und Grundlagen | `T_Spalten` (Spaltenzuordnung), `T_KBOB_Material`, `T_Amortisation` |
| Annahmen (benannte Zellen) | `LCA_KBOB_Version`, `LCA_Mengenquelle`, `LCA_Vol_Basis`, `LCA_Bew_Aktiv`, `LCA_Bew_Stahl`, `LCA_Holz_Anteil`, `LCA_Holz_Material`, `LCA_Holz_Kennung`, `LCA_Holz_Bauteil`, `LCA_Kennung_Mager`, `LCA_Mat_OhneWirkung`, `LCA_Lebensdauer_Quelle`, `LCA_Amort_Variante`, `LCA_Tol_Vol`, `LCA_Tol_Flaeche`, `LCA_Tol_Dicke` |
| Eingaben (gelesen und erhalten) | `T_Materialliste`, `T_Bauteilkatalog` |
| Ergebnisse (geschrieben) | `T_Materialliste`, `T_Bauteilkatalog`, `T_Bauteile`, `T_Masterliste` |

Die Modellspalten findet das Skript über die Spaltenzuordnung `T_Spalten`. Liefert das Abfüll-Skript andere
Spaltennamen, genügt es, dort die Zuordnung anzupassen. Die Tabellennamen müssen stimmen.

Die Rechenregeln stehen in [`dokumente/rechenregeln.md`](../dokumente/rechenregeln.md).

## Herkunft

`Aktualisieren.ts` und die Rechenregeln stammen aus dem früheren Repository `HEDAatWG/ifc-to-excel`
(Stand Commit `1f3e646` vom 16.12.2026). Die Python-Skripte von dort braucht der Workflow nicht mehr: Die Daten
kommen jetzt über den Flinker IFC Viewer mit IDS in die Mappe.
