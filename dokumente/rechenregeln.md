# Rechenregeln der Ökobilanz-Mappe

Stand: Formeln der Vorlage `Oekobilanz_template.xlsx` (Blätter Materialkennwerte, Bauteilbilanz,
Materialbilanz), ausgelesen am 16.12.2026. Diese Regeln werden ins Office Script „Aktualisieren“
übernommen und dort gegen die heutigen Ergebnisse geprüft (Hybrid-Modell: THG 2183.097 t).

Schreibweise: `Annahme: …` = Eingabe auf dem Blatt Annahmen, `Spalte: …` = Modellspalte laut
Spaltenzuordnung.

## 1 Materialkennwerte (je Material des Modells)

| Grösse | Regel |
|---|---|
| Material-ID, Name, Klasse, KBOB-Bezeichnung, KBOB-ID | aus `Materialien` (Spaltenzuordnung) |
| Kennwerte Modell | Dichte, THG, PEnr, UBP aus den Material-Psets (wg_KBOB_Oeko_…) |
| KBOB-Listenversion | `Annahme: KBOB-Version`; „Modell“ = Modellwerte, für Listenwerte gilt dann V9.0 |
| Dichte verwendet | Übersteuerung; sonst Rohdichte aus der KBOB-Liste (Version + KBOB-ID), wenn > 0; sonst Modellwert |
| THG, PEnr, UBP verwendet | Übersteuerung; sonst KBOB-Liste (Version + KBOB-ID); sonst Modellwert |
| C biogen verwendet | Übersteuerung; sonst immer aus der KBOB-Liste (bei „Modell“: V9.0); sonst 0 |
| Quelle | „Modell“, „KBOB Vx“ oder „Modell (nicht in Vx)“; „–“ ohne KBOB-ID |
| Bilanzrelevant | Nein, wenn der Name genau „Air“ oder „Luft“ ist (fest im Skript, `LUFT`) |
| Bewehrbar | Klasse = „Concrete“ und KBOB-Bezeichnung enthält nicht `Annahme: Kennung unbewehrter Beton` („Mager“) |
| Holzständer | Ja, wenn mindestens eine Schicht mit diesem Material im Bauteilkatalog einen Holzständeranteil hat (Abschnitt 10) |
| Status | Nicht bilanzrelevant / Kennwerte fehlen (keine KBOB-ID) / Dichte fehlt / Faktor prüfen (UBP = 0 oder UBP/THG ausserhalb 100–10'000) / OK |

## 2 Bauteil (je Element)

| Grösse | Regel |
|---|---|
| Geschoss, Typ, eBKP-H Nr/Bezeichnung, Haus | aus `Elemente`; leer → „nicht zugeordnet“ |
| Volumen Revit | `Spalte: Dimensions.Volume` |
| Volumen Qto netto / brutto | grösster Wert aller Qto-Spalten mit Volumen (`Qto_*.NetVolume` bzw. `Qto_*.GrossVolume`), für jede Bauteilklasse |
| Volumen verwendet | `Annahme: Mengenquelle` (Standard Qto) Revit: Revit, sonst Qto. Qto: Qto (netto oder bei `Volumenbasis` brutto, wenn vorhanden), sonst Revit |
| Quelle Volumen | Revit / Qto netto / Qto brutto / fehlt; „Ersatzquelle“, wenn nicht die gewählte Quelle |
| Fläche | Qto-Fläche nach Klasse (Slab, Wall, Covering; netto/brutto) bei Mengenquelle Qto; sonst Revit-Fläche; sonst Qto |
| Bauteildicke Modell | grösster Wert aus Wand-Breite (Qto), Default Thickness, Thickness |
| Lebensdauer | Modellwert (`wg_Lebensdauer`); sonst, ausser bei der Wahl „nur Modell“, SIA 2032 Anhang C über die eBKP-H-Nummer (längste passende Gruppe; bei mehreren Ausführungen `Annahme: kürzeste/längste/Mittel`); sonst leer |
| Bewehrungsgehalt | `Spalte: wg_Bewehrungsgehalt` (kg/m³) |

## 3 Materialzeile (je Element × Schicht bzw. Profil aus `Bauteil_Material`)

| Grösse | Regel |
|---|---|
| Anteilsmethode | Schicht mit Dicke → „Schichtdicke“; mehrteiliges Profilset → „Profilfläche“, wenn alle Profile XDim·YDim haben, sonst „gleichmässig“; sonst „100 %“ |
| Volumenanteil | Schichtdicke / Summe Schichtdicken (0, wenn Summe 0) · Profilfläche / Summe · 1/Anzahl · 1 |
| Volumen Material | Volumen Bauteil × Volumenanteil |
| Dichte | verwendete Dichte, wenn Material bilanzrelevant und > 0; sonst leer |
| Holzständer-Anteil | Eingabe im Bauteilkatalog je Bauteiltyp und Schicht; leer = 0 (Abschnitt 10) |
| Masse | Volumen Material × (1 − Holzständer-Anteil) × Dichte; leer ohne Volumen oder Dichte |
| THG, UBP, PEnr Material | Masse × verwendeter Faktor |
| C biogen | Masse × C biogen verwendet + C biogen Holz |
| Bewehrung (kg) | wenn `Annahme: Bewehrung berücksichtigen` = Ja und Material bewehrbar: Bewehrungsgehalt × Volumen Material; sonst 0 |
| Wirkung Bewehrung | Bewehrung × Faktoren des `Annahme: Armierungsstahl` (KBOB-Liste, Suche über die Bezeichnung) |
| Masse Holz | Volumen Material × Holzständer-Anteil × Dichte des `Annahme: Holzständer (Material)` (KBOB-Liste über die Bezeichnung) |
| Wirkung Holz | Masse Holz × Faktoren dieses Holzes; C biogen ebenso |
| Schalung | eigene Zeile je geschaltem Bauteil (Abschnitt 10) |
| Summen | THG/UBP/PEnr gesamt = Material + Bewehrung + Holz + Schalung; Masse ohne Schalung |
| Lebensdauer | die des Bauteils |
| THG pro Jahr | THG gesamt / Lebensdauer (leer ohne Lebensdauer) |
| Prüfhinweis | Material nicht in Faktorentabelle / Status des Materials / Kein Volumen / Schichtdicke 0 / Anteil geschätzt (gleichmässig) / OK |

## 4 Kennzahlen

| Grösse | Regel |
|---|---|
| THG, UBP, PEnr, Masse, C biogen gesamt | Summen der Materialzeilen |
| EBF | Eingabe von Hand (Eingaben_Allgemein, Abschnitt 5); ohne Eingabe keine Werte pro m² |

## 5 Änderungen im neuen Aufbau (umgesetzt im Office Script)

Kennwerte eines Materials (Dichte, THG, PEnr, UBP), in dieser Reihenfolge:

1. Eingabe in der Materialliste
2. KBOB-Auswahl per Dropdown (Kategorie und Material, Version laut Annahmen)
3. **Modellwert** (Standard, wo vorhanden; Dichte nur, wenn > 0)
4. KBOB-Liste über die KBOB-ID des Modells, wenn der Modellwert fehlt

C biogen hat keinen Modellwert: Eingabe, sonst KBOB (Auswahl bzw. Modell-ID), sonst 0.
Die Annahme „KBOB-Version“ ersetzt damit keine Modellwerte mehr; sie bestimmt nur die Version
für Auswahl und Ergänzung („Modell“ = V9.0).

Weitere Änderungen gegenüber den Formeln:

- KBOB-IDs werden nach ihren Zahlen verglichen („1.002“ = „01.002“).
- Werte der KBOB-Liste, die als Text gespeichert sind (z. B. Rohdichte „2250.3“), gelten als Zahl.
  Die Formeln lasen sie als 0.
- Beton (für die Bewehrung) sind die Materialklassen „Concrete“ und „Beton“, da Revit die Klasse
  in der Programmsprache schreibt. Die Formeln kannten nur „Concrete“.
- Status „Kennwerte fehlen“, wenn kein THG-Wert vorliegt (statt: keine KBOB-ID).

Geprüft: Mit abgeschalteter Ergänzung liefert das Script für das Hybrid-Modell bei allen
2428 Positionen dieselben Werte wie die Formeln (THG 2183.097 t). Mit Ergänzung: 2187.021 t
(Backstein erhält die Rohdichte aus der KBOB-Liste).

Tabelle `T_Bauteile` (je Bauteil) übernimmt die Grössen der früheren Bauteilbilanz (Volumen,
Quellen, Abweichungen, Flächen, Summen, Prüfhinweis); geprüft: dieselben Werte bei allen 1154
Bauteilen. Die QS-Prüfungen, die Annahmen und die Schlüsselzahlen sind Formeln auf
`T_Masterliste`, `T_Bauteile` und `T_Materialliste`. In Power BI hängen alle Tabellen über
die Spalte «Stand» (Dateiname der Mappe) an `T_Projekt`. Nie über die GlobalId verknüpfen: Power BI
unterscheidet keine Gross-/Kleinschreibung, IFC-GlobalIds schon.

Beschlossener Aufbau:

- Bewehrung, Holzständer und Schalung werden in der Masterliste eigene Zeilen mit eigenem Material
  (Armierungsstahl, Holz bzw. Schalungsplatte aus der Materialliste) statt Zusatzspalten.
- Lebensdauer gilt je Schicht: Modell → Anhang C → Übersteuerung im Bauteilkatalog.
- Das Material einer Schicht kann im Bauteilkatalog je Typ und Schicht ersetzt werden
  (nur Materialien aus der Materialliste).
- Kennwerte eines Materials können in der Materialliste über KBOB-Kategorie und KBOB-Material
  (zwei Dropdowns) übersteuert werden.

## 6 Folien, Flächenmaterialien und Schichtdicke

**KBOB „Rohdichte/Flächenmasse“.** Die KBOB-Liste führt in einer Spalte die Rohdichte (kg/m³)
oder die Flächenmasse (kg/m²); die Spalte „Bezug“ nennt die Einheit der Faktoren (kg, m², m, m³).
Die Mappe übernimmt beides in `T_KBOB_Material` (Spalten „Einheit Rohdichte“, „Bezug“; Quelle:
Original-Listen v5.0–V9.0, für V4.0 die Angaben aus v5.0). Bei Bezug „kg“ ist die Flächenmasse nicht
gekennzeichnet; als kg/m² markiert sind deshalb von Hand: Elastomerbitumen-Dichtungsbahnen
09.003.12–.19 (4.0–5.76) und Holzwolle-Vliese 09.010.01/.02 (0.28/0.54). Die Mappe enthält nur
Einträge mit Bezug „kg“; Einträge mit Bezug m² (Beläge, Beschichtungen) rechnet das Script mit
Faktoren je m², falls sie ergänzt werden.

**Mengenbezug eines Materials** (Materialliste): Eingabe „Mengenbezug (Wahl)“ > Einheit des gewählten
KBOB-Eintrags > „Volumen“, wenn das Modell eine Rohdichte hat > Einheit des KBOB-Eintrags über die
Modell-ID bzw. die Annahmen > „Volumen“.

**Schichtfläche** = Bauteilvolumen ÷ Summe der Schichtdicken laut Modell. Öffnungen sind im Volumen
abgezogen (geprüft: Wände mit Öffnungen −0.5 % zur Qto-Nettofläche, −26 % zur Bruttofläche). Fehlt das
Volumen, gilt die Bauteilfläche. Bauteile mit nur einem Material: Bauteilfläche.

**Schicht** (Volumen-Material): Volumen = Schichtfläche × Dicke; Dicke = Eingabe im Bauteilkatalog,
sonst Modell. Ohne Eingabe ist das genau Bauteilvolumen × Dicke ÷ Summe der Dicken. Eine Eingabe
ändert nur das Volumen dieser Schicht. Der Prüfhinweis des Bauteils sagt es, QS 14 und 15 werten es nicht als Fehler.

**Flächen-Material**: Masse = Schichtfläche × Flächengewicht; die Dicke hat keinen Einfluss. Bei Schichten mit
Holzständern ist die Schichtfläche in der Masterliste ohne deren Anteil.
Faktoren je m²: Wirkung = Schichtfläche × Faktor.

## 7 Summen aus der Masterliste

Die Masterliste ist die Grundlage aller Ergebnisse. Die anderen Tabellen summieren ihre Zeilen
(Hauptzeilen = Schicht, Profil oder Material, also ohne die Zeilen Bewehrung, Holzständer und Schalung):

| Tabelle | Spalten | Summe über |
|---|---|---|
| Bauteile | THG, UBP, PEnr, C biogen, THG pro Jahr | alle Zeilen des Bauteils |
| Bauteile | Masse | alle Zeilen des Bauteils ohne Schalung |
| Bauteile | Summe Volumenanteile, Bewehrbare Zeilen | Hauptzeilen des Bauteils |
| Bauteilkatalog | Anzahl Bauteile, Volumen Material | Hauptzeilen mit diesem Katalog-Schlüssel |
| Materialliste | Zeilen in Masterliste, Volumen in Masterliste | alle Zeilen mit diesem Material |

Jede dieser Summen lässt sich in Excel mit SUMMEWENNS über die Masterliste nachprüfen.

## 8 Einlesen aus dem IFC Viewer und Bewehrungsgehalt

Seit dem 26.12.2026 liest «Aktualisieren» den Listenexport des Flinker IFC Viewers statt der Rohtabellen
`Elemente`, `Bauteil_Material`, `Materialien` und `Profiles`. Die Rechenregeln oben gelten unverändert.

- **Grundsatz:** Der Modellwert gilt, bis eine Eingabe in einer gelben Spalte ihn übersteuert (neuer Modellstand: Abschnitt 9).
- **Bewehrungsgehalt:** Eingabe im Bauteilkatalog, sonst Modell (`wg_Bewehrungsgehalt`). Nur bei bewehrbarem Material.
- **Anzahl Bauteile** in der Materialliste zählt jetzt alle Bauteile mit dem Material. Der frühere Export zählte zu tief.

Geprüft am Beispielprojekt 2 (226 Bauteile, 516 Schichten und Profile): Das bisherige Skript mit den Rohtabellen
aus Python und das neue mit dem Viewer-Export liefern in allen vier Tabellen dieselben Werte (THG 539.416 t),
ausser bei «Anzahl Bauteile» in 11 Materialien.

Am 26.12.2026 zusätzlich direkt gegen die IFC-Dateien nachgerechnet (Volumen, Schichten, Profile, Bewehrung je Bauteil,
Dichte und Kennwerte aus der Materialliste):

| Modell | Bauteile | Abweichungen bei Volumen, Schichten, Typ | THG |
|---|---|---|---|
| Beispielprojekt 2, Stand 2 | 226 | 0 | 540.472 t |
| Hybrid | 1154 | 0 | 2187.021 t, davon Bewehrung 423.497 t |

Diese Werte gelten mit Mengenquelle Revit. Seit Vorlage v5 ist Qto der Standard: Das Beispielprojekt bleibt gleich,
Hybrid ergibt 2186.666 t (bei den Stabbauteilen `IfcMember` ist das Qto-Volumen 0.06 m³ kleiner). Den 88 Belägen
fehlt Qto, dort gilt das Revit-Volumen.

Diese Werte sind ohne Schalung. Mit Schalung stehen sie in Abschnitt 10.

Verkleidete Stützen teilt das Skript nach Profilfläche auf, die Anteile stimmen mit den Profilen im IFC überein.

## 9 Eingaben über Modellstände hinweg

«Aktualisieren» sichert jede Eingabe, die vom Modell oder vom Standard der Vorlage abweicht, in der Liste
`T_Eingaben` (Blatt Annahmen). Zeilen aus einer anderen Mappe erkennt es an der Kennung der Mappe (`LCA_Mappe_ID`) und
füllt damit die Eingaben eines früheren Standes wieder ein. Dieselben Regeln gelten, wenn
ein neuer Export in dieselbe Mappe kommt.

| Eingabe in | Zuordnung |
|---|---|
| Materialliste | Name des Materials |
| Bauteilkatalog | Bauteiltyp, sonst Typ-ID aus Revit; dann Material der Schicht und ihr Vorkommen im Typ («1 von 2») |
| Eingabeblätter | Name der Zelle (`EIN_…`), Liste in `T_Eingabefelder` |

- **Modellwert zuerst:** Eine Eingabe gilt nur, wenn der Modellwert noch derselbe ist wie bei der Eingabe. Sonst gilt das
  Modell und der Status lautet «prüfen», bis die Zeile mit «ja» bestätigt ist.
- **Schichten:** Die Schichtnummer zählt nicht. Fällt eine Schicht davor weg, bleibt die Eingabe bei der richtigen Schicht.
  Hat ein Typ nicht mehr gleich viele Schichten mit demselben Material, ist die Zuordnung unklar: «prüfen».
- **Zahl der Bauteile:** Gilt eine Eingabe im Bauteilkatalog für mehr oder weniger Bauteile als vorher, bleibt sie aktiv
  und der Status nennt beide Zahlen, bis sie mit «ja» bestätigt ist.
- **Modell liefert den Wert:** Entspricht der neue Modellwert der Eingabe, entfällt sie.
- **Annahme zur Typ-ID:** Sie bleibt beim Umbenennen eines Typs in Revit gleich. Ein neu angelegter Typ hat eine neue ID und
  wird als «nicht gefunden» gemeldet. Stand 2 des
  Beispielprojekts bestätigt gleiche IDs bei unveränderten Typen. Umbenannt wurde dort kein Typ, das ist noch zu prüfen.

## 10 Holzständer und Schalung

**Holzständer.** Der Holzständeranteil (Volumenanteil, 0 bis 100 %) ist eine Eingabe im Bauteilkatalog, je Bauteiltyp und
Schicht. Leer heisst 0 %. Er ersetzt die frühere Annahme, die für alle Schichten mit einem bestimmten Material galt.

- Volumen und Fläche der Schicht × (1 − Anteil) bleiben beim Material der Schicht.
- Volumen × Anteil wird eine eigene Zeile «Holzständer» mit dem Holz aus `Annahme: Holzständer (Material)`.
- Ein Anteil ausserhalb 0 bis 100 % zählt als 0, der Prüfhinweis meldet «Holzständeranteil ungültig».

**Schalung.** Masse = Bauteilfläche × geschalte Seiten × Dicke der Platte ÷ Nutzungen × Rohdichte der Platte.
Wirkung = Masse × Faktoren der Platte.

| Bauteil | Geschalte Seiten |
|---|---|
| Wand mit eBKP-H C02 | 2 |
| Decke (`IfcSlab`) mit eBKP-H C04 | 1 |
| Bodenplatte, Stütze, Träger, Belag | 0 |
| Typname enthält `Annahme: Kennung vorfabrizierte Bauteile` („vorfab“) | 0 |

- Nur Bauteile mit einer bewehrbaren Betonschicht, also ohne Magerbeton. Je Bauteil gibt es höchstens eine Zeile «Schalung».
- Wände und Decken ohne eBKP-H-Nummer werden wie C02 bzw. C04 behandelt.
- Standard der Vorlage: 3- und 5-Schicht Massivholzplatte, 2.7 cm, 5 Nutzungen (Quelle: Anleitung LCA-Tool Greg 2024.1,
  Folie 25). Abschaltbar mit `Annahme: Schalung berücksichtigen`.
- Das Volumen bleibt leer, der biogene Kohlenstoff ist 0 und die Masse zählt nicht zum Total, weil die Platten nicht im
  Gebäude bleiben.
- Die Lebensdauer ist die des Bauteils.

Geprüft am 30.12.2026 mit der aktuellen Vorlage (Mengenquelle Qto): Die Schalung ist für jedes Bauteil unabhängig
nachgerechnet. Ohne Schalung ergeben sich die Werte aus Abschnitt 8.

| Modell | THG ohne Schalung | Schalung | THG gesamt |
|---|---|---|---|
| Beispielprojekt 2, Stand 1 | 539.416 t | 9.318 t (61 Bauteile) | 548.734 t |
| Beispielprojekt 2, Stand 2 | 540.472 t | 9.318 t (61 Bauteile) | 549.791 t |
| Hybrid | 2186.666 t | 14.544 t (142 Bauteile) | 2201.210 t |

## 11 Ergänzungen ausserhalb des Modells

Vorarbeiten, Hülle, Ausbau und Gebäudetechnik rechnet die Mappe mit Formeln im Blatt «Eingaben_Ergänzungen» (Tabelle
`T_Ergaenzungen`), nicht das Skript: Menge × Vorprojektwert je Einheit und Jahr (SIA 2032, Anhang D) × Amortisationszeit.
Sie stehen nicht in der Masterliste. Die Vorprojektwerte enthalten weder UBP noch Masse noch biogenen Kohlenstoff, diese
Totale gelten darum nur für das Modell. Die Übersicht zählt Modell und Ergänzungen zusammen, in Power BI macht das die Abfrage «Bilanz».

**Mengen der Vorarbeiten** (Eingaben_Ergänzungen, Abschnitt 1). Es gilt die erste Angabe, die ausgefüllt ist:

| Position | 1. direkt | 2. über Masse | 3. aus dem Modell |
|---|---|---|---|
| Aushub (m³) | Volumen | Fläche der Baugrube × (Tiefe + Zuschlag) | Bodenplatte × (Tiefe + Zuschlag), die Tiefe ist immer einzugeben |
| Baugrubenabschluss (m²) | Fläche | Länge × Höhe | Aussenwand unter Terrain |
| Pfählung (m² Bodenplatte) | Fläche | Anzahl × Länge ÷ 1.5 m/m² | Bodenplatte |

Der Zuschlag ist 1 m (Vereinfachung nach SIA 2032, Tabelle 2) und lässt sich ändern. Ist nur eines von zwei Massen
eingegeben, bleibt die Menge leer und die Mappe meldet, was fehlt. Die Kennwerte gelten für eine Rühlwand und für
Mikrobohrpfähle. Für andere Arten sind sie nur eine Näherung.

## 12 Betrieb und Mobilität

Auch diese beiden Blätter rechnen mit Formeln. Nutzungskategorie, Bauvorhaben und EBF kommen für Ergänzungen, Betrieb,
Mobilität und Grenzwertvergleich aus denselben Feldern in «Eingaben_Allgemein».

- **Betrieb** zählt erst, wenn Nutzungskategorie, beide Heizsysteme und die Gebäudehüllzahl (oder der Heizwärmebedarf)
  eingegeben sind.
- **Mobilität** zählt erst, wenn für jede Personengruppe der Nutzung PE und THG eingetragen sind, 0 wenn es sie nicht gibt.
- Fehlt einer der beiden Bereiche, zeigen Grenzwerte_Rechner und Power BI kein Total nach SIA 390/1.
- **Erdwärmesonde:** QS 48 meldet, wenn die Position in den Ergänzungen und das Heizsystem im Betrieb nicht zusammenpassen.
- **Photovoltaik und Solarkollektoren** zählen in der Erstellung, im Betrieb gibt es dafür keine Gutschrift.

## 13 Prüfung der Fassung vom 31.12.2026

Das Skript wurde gekürzt und neu geordnet. Alte und neue Fassung liefern in 54 Fällen (5 Modellexporte, verschiedene
Einstellungen, Eingaben und deren Übernahme) dieselben Ergebnisse. Unterschiede gibt es nur im Wortlaut eines Prüfhinweises
und in Anzeigespalten (Schichtfläche bei Holzständern, Qto-Fläche brutto).

Danach kam das Qto-Volumen aller Klassen dazu. Vorher fehlten Treppenläufe, wenn sie kein Revit-Volumen haben. Beide
Varianten sind für jedes Bauteil unabhängig aus dem Export nachgerechnet:

| Modell | Bauteile | Abweichungen | THG | Masse |
|---|---|---|---|---|
| Hybrid, mit eigenen Eingaben | 1154 | 0 | 2037.212 t | 16510.981 t |
| Testmodell mit Treppen und Pfählen | 392 | 0 | 655.164 t (vorher 651.919 t, ohne 16 Treppenläufe) | 5840.628 t |
