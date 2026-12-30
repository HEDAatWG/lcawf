/**
 * Ökobilanz aktualisieren – Office Script der Ökobilanz-Mappe
 *
 * Ablauf (Funktion main, gleich unten)
 *   1. Lesen      Listenexport des Flinker IFC Viewers (eine Zeile je Bauteil, Schichten in Spalten),
 *                 Annahmen, Spaltenzuordnung, KBOB-Liste, SIA 2032 Anhang C und die Eingaben in
 *                 Materialliste und Bauteilkatalog
 *   2. Rechnen    nur mit diesen Daten, ohne Excel (Funktion compute)
 *   3. Schreiben  vier Tabellen mit Werten (keine Formeln), die Dropdowns der Eingabespalten und
 *                 die Liste der Eingaben (Blatt Annahmen)
 *
 * Die vier Tabellen
 *   Materialliste   ein Material pro Zeile: Kennwerte (Dichte, THG, PEnr, UBP ...) und ihre Quelle
 *   Bauteilkatalog  ein Bauteiltyp × Schicht bzw. Profil pro Zeile: Material, Dicke, Lebensdauer,
 *                   Bewehrungsgehalt, Holzständeranteil
 *   Bauteile        ein Bauteil pro Zeile: Volumen, Fläche, Prüfhinweise, Summen
 *   Masterliste     ein Bauteil × Schicht bzw. Profil pro Zeile, dazu Bewehrung, Holzständer und
 *                   Schalung als eigene Zeilen: Menge, Kennwerte, Wirkung, Lebensdauer
 *
 * Grundsätze
 *   - Wo das Modell einen Wert hat, gilt er. Eine Eingabe (gelbe Spalte) übersteuert ihn; fehlt er,
 *     wird er wo möglich aus der KBOB-Liste ergänzt. Eine Spalte nennt jeweils die Quelle.
 *   - Eingaben bleiben beim Aktualisieren erhalten, solange der Modellwert gleich bleibt. Hat er sich
 *     geändert oder passt die Schicht nicht mehr eindeutig, gilt das Modell. Die Eingabe steht dann
 *     mit "prüfen" in der Liste der Eingaben (Blatt Annahmen) und lässt sich dort mit "ja" bestätigen.
 *   - Die Liste der Eingaben sichert auch: ihre Zeilen in die Liste einer neuen Mappe kopieren und
 *     das Script starten. Die Felder werden wieder ausgefüllt.
 *   - Die Tabellen bleiben bestehen, nur die Zahl ihrer Zeilen ändert sich. So zeigen die Formeln
 *     der Mappe (Übersicht, QS, Annahmen ...) weiter auf sie.
 *
 * Geschwindigkeit: Jede Abfrage an Excel (z.B. getValues) ist ein Rundgang zwischen Script und
 * Mappe und kostet Zeit. Das Script liest deshalb jede Tabelle mit wenigen Abfragen, rechnet ohne
 * Excel und schreibt in grossen Blöcken. Keine Abfrage steht in einer Schleife über Zeilen.
 *
 * Rechenregeln im Detail: dokumente/rechenregeln.md (Repository lcawf)
 */

// =============================================================================
// 1 Ablauf
// =============================================================================

function main(workbook: ExcelScript.Workbook) {
  // 1. Lesen: alle Daten aus der Mappe holen
  const viewer = findExport(workbook);
  const input = readInput(workbook, viewer);

  // 2. Rechnen: ohne Zugriff auf Excel
  const out = compute(input);

  // 3. Schreiben: die vier Tabellen, dann die Dropdowns der Eingabespalten
  const materialliste = writeTable(workbook, "T_Materialliste", out.materialliste);
  const katalog = writeTable(workbook, "T_Bauteilkatalog", out.katalog);
  writeTable(workbook, "T_Bauteile", out.bauteile);
  writeTable(workbook, "T_Masterliste", out.masterliste);
  writeDropdowns(workbook, materialliste, katalog, out);
  writeTable(workbook, "T_Eingaben", out.eingaben);
  writeImport(workbook, viewer, input);
  refreshPivots(workbook);

  // Kurzfassung im Ausgabefenster des Scripts
  for (const line of input.meldungen.concat(out.summary)) console.log(line);
}

// =============================================================================
// 2 Einstellungen im Script
// =============================================================================

// Fehlt ein Modellwert (Dichte, THG, PEnr, UBP), wird er über die KBOB-ID des Modells aus der
// KBOB-Liste ergänzt. false = fehlende Werte bleiben leer (wie die frühere Mappe).
const MODELLWERTE_AUS_KBOB_ERGAENZEN = true;

/** Luftschichten: Materialien mit genau diesem Namen werden nicht bilanziert. */
const MATERIAL_OHNE_WIRKUNG = ["Air", "Luft"];

// Materialklassen, die als Beton gelten (Revit schreibt die Klasse in der Sprache des Programms)
const BETON_KLASSEN = ["Concrete", "Beton"];

// So viele Zeilen schickt das Script auf einmal an Excel
const ZEILEN_JE_BLOCK = 1000;

// =============================================================================
// 3 Spalten der vier Tabellen
// =============================================================================
// Reihenfolge wie in Excel; die Tabellen der Vorlage haben genau diese Spalten. Eine Eingabe steht
// direkt hinter dem Wert, den sie übersteuert; dahinter folgt der verwendete Wert.
// Eingabespalten erkennt das Script am Namen: "(Wahl)" am Ende oder "Eingabe" im Namen.

const ML_COLS = [  // Materialliste
  "Material-Nr", "Material", "Herkunft", "Im Modell", "Materialklasse", "Anzahl Bauteile",
  "KBOB-ID Modell", "KBOB-Bezeichnung Modell", "KBOB-Kategorie (Wahl)", "KBOB-Material (Wahl)",
  "KBOB-ID", "KBOB-Bezeichnung",
  "Mengenbezug Modell", "Mengenbezug (Wahl)", "Mengenbezug", "Faktoren je",
  "Dichte Modell (kg/m3)", "Dichte Eingabe (kg/m3)", "Dichte (kg/m3)",
  "Flächengewicht Eingabe (kg/m2)", "Flächengewicht (kg/m2)",
  "THG Modell (kg CO2e/kg)", "THG Eingabe (kg CO2e/kg)", "THG (kg CO2e/kg)",
  "PEnr Modell (kWh/kg)", "PEnr Eingabe (kWh/kg)", "PEnr (kWh/kg)",
  "UBP Modell (UBP/kg)", "UBP Eingabe (UBP/kg)", "UBP (UBP/kg)",
  "C biogen Eingabe (kg C/kg)", "C biogen (kg C/kg)",
  "Quelle Kennwerte", "Bilanzrelevant", "Bewehrbar", "Holzständer", "Status",
  "Zeilen in Masterliste", "Volumen in Masterliste (m3)",
];
const KB_COLS = [  // Bauteilkatalog
  "Schlüssel", "eBKP-H Nr", "eBKP-H Bezeichnung", "Bauteiltyp", "Nr", "Komponente",
  "Anzahl Bauteile", "Im Modell",
  "Material Modell", "Material (Wahl)", "Material",
  "Schichtdicke Modell (m)", "Schichtdicke Eingabe (m)", "Schichtdicke (m)",
  "Lebensdauer Modell (a)", "Lebensdauer Anhang C (a)", "Lebensdauer Eingabe (a)",
  "Lebensdauer (a)",
  "Bewehrungsgehalt Modell (kg/m3)", "Bewehrungsgehalt Eingabe (kg/m3)", "Bewehrungsgehalt (kg/m3)",
  "Holzständeranteil Eingabe (%)", "Holzständeranteil (%)",
  "Volumen Material (m3)", "Typ-ID", "Vorkommen",
];
// Liste der Eingaben auf dem Blatt Annahmen: eine Zeile je Eingabe
const EI_COLS = [
  "Nr", "Bereich", "Bezeichnung", "Schicht", "Feld", "Modellwert", "Eingabe", "Übernehmen (ja)",
  "Status", "Schlüssel", "Blatt", "Modell", "Typ-ID", "Vorkommen", "Bauteile", "Mappe",
];
// Eingabespalten und die Spalte mit dem Modellwert, der sich nicht geändert haben darf
const KB_EINGABEN: { [eingabe: string]: string } = {
  "Material (Wahl)": "Material Modell", "Schichtdicke Eingabe (m)": "Schichtdicke Modell (m)",
  "Lebensdauer Eingabe (a)": "Lebensdauer Modell (a)",
  "Bewehrungsgehalt Eingabe (kg/m3)": "Bewehrungsgehalt Modell (kg/m3)",
  "Holzständeranteil Eingabe (%)": "",  // kein Modellwert
};
const ML_EINGABEN: { [eingabe: string]: string } = {
  "KBOB-Kategorie (Wahl)": "KBOB-ID Modell", "KBOB-Material (Wahl)": "KBOB-ID Modell",
  "Mengenbezug (Wahl)": "Dichte Modell (kg/m3)", "Dichte Eingabe (kg/m3)": "Dichte Modell (kg/m3)",
  "Flächengewicht Eingabe (kg/m2)": "", "THG Eingabe (kg CO2e/kg)": "THG Modell (kg CO2e/kg)",
  "PEnr Eingabe (kWh/kg)": "PEnr Modell (kWh/kg)", "UBP Eingabe (UBP/kg)": "UBP Modell (UBP/kg)",
  "C biogen Eingabe (kg C/kg)": "",
};
// Die Spalte GlobalId braucht der Flinker Viewer, um Zeilen und Pivots den Bauteilen zuzuordnen.
const BA_COLS = [  // Bauteile
  "GlobalId", "Klasse", "Name", "Geschoss", "Haus", "eBKP-H Nr", "eBKP-H Bezeichnung",
  "Prüfhinweis", "Bauteil-Nr", "Bauteiltyp", "Volumen Revit (m3)", "Volumen Qto (m3)",
  "Volumen Qto brutto (m3)", "Volumen verwendet (m3)", "Quelle Volumen", "Ersatzquelle verwendet",
  "Abweichung Revit zu Qto", "Fläche (m2)", "Fläche Qto (m2)", "Fläche Volumen/Dicke (m2)",
  "Abweichung Fläche", "Bauteildicke Modell (m)", "Summe Schichtdicke (m)", "Abweichung Dicke (m)",
  "Bewehrungsgehalt (kg/m3)", "Lebensdauer Modell (a)", "Lebensdauer Anhang C (a)",
  "Anzahl Materialzeilen", "Summe Volumenanteile", "Bewehrbare Zeilen", "Masse (kg)",
  "THG (kg CO2e)", "UBP", "PEnr (kWh)", "C biogen (kg C)", "THG pro Jahr (kg CO2e/a)",
];
const MA_COLS = [  // Masterliste
  "Zeile", "GlobalId", "Bauteil-Nr", "Klasse", "Name", "Geschoss", "Haus", "eBKP-H Nr",
  "eBKP-H Bezeichnung", "Bauteiltyp", "Katalog-Schlüssel", "Nr", "Komponente", "Material Modell",
  "Material", "Material-Nr", "Quelle Material", "Bewehrbar", "Materialdefinition",
  "Schichtdicke Modell (m)", "Schichtdicke (m)", "Anteilsmethode", "Volumenanteil",
  "Volumen Bauteil (m3)", "Quelle Volumen", "Fläche Bauteil (m2)", "Schichtfläche (m2)",
  "Volumen Material (m3)", "Mengenbezug", "Dichte (kg/m3)", "Flächengewicht (kg/m2)", "Masse (kg)",
  "Faktoren je", "THG-Faktor (kg CO2e/kg)", "UBP-Faktor (UBP/kg)", "PEnr-Faktor (kWh/kg)",
  "C biogen-Faktor (kg C/kg)", "THG (kg CO2e)", "UBP", "PEnr (kWh)", "C biogen (kg C)",
  "Lebensdauer (a)", "Quelle Lebensdauer", "THG pro Jahr (kg CO2e/a)", "Prüfhinweis",
  "Anzahl Bauteile",  // 1 in der ersten Zeile je Bauteil und Material, sonst 0 (für die Pivots)
];

// Farben (Vorgabe): Eingaben gelb, Zwischenergebnisse grau, Ergebnisse grün, Modellwerte ohne
const FARBE_EINGABE = "#FFFFCC";
const FARBE_ZWISCHEN = "#F2F2F2";
const FARBE_ERGEBNIS = "#CCFFCC";
const RESULT_COLS = [
  "Masse (kg)", "THG (kg CO2e)", "UBP", "PEnr (kWh)", "C biogen (kg C)", "THG pro Jahr (kg CO2e/a)",
];
const MODEL_COLS = [  // Werte direkt aus dem Modell
  "Material-Nr", "Material", "Herkunft", "Im Modell", "Materialklasse", "Anzahl Bauteile",
  "KBOB-ID Modell", "KBOB-Bezeichnung Modell", "Dichte Modell (kg/m3)", "THG Modell (kg CO2e/kg)",
  "PEnr Modell (kWh/kg)", "UBP Modell (UBP/kg)", "Schlüssel", "eBKP-H Nr", "eBKP-H Bezeichnung",
  "Bauteiltyp", "Nr", "Komponente", "Material Modell", "Schichtdicke Modell (m)",
  "Lebensdauer Modell (a)", "Bewehrungsgehalt Modell (kg/m3)", "GlobalId", "Klasse", "Name", "Geschoss", "Haus", "Bauteil-Nr",
  "Volumen Revit (m3)", "Volumen Qto (m3)", "Volumen Qto brutto (m3)", "Bauteildicke Modell (m)",
  "Zeile", "Katalog-Schlüssel", "Materialdefinition",
  "Mengenbezug Modell", "Summe Schichtdicke (m)", "Typ-ID", "Vorkommen",
].concat(EI_COLS.filter((c) => c !== "Übernehmen (ja)"));

/** Eingabespalte (gelb)? Ihr Inhalt bleibt beim Aktualisieren erhalten. */
function isInput(col: string): boolean {
  return col.endsWith("(Wahl)") || col.endsWith("(ja)") || col.indexOf("Eingabe ") >= 0;
}

/** Farbe einer Spalte; "" = keine Farbe. */
function columnColor(col: string): string {
  if (isInput(col)) return FARBE_EINGABE;
  if (RESULT_COLS.indexOf(col) >= 0) return FARBE_ERGEBNIS;
  if (MODEL_COLS.indexOf(col) >= 0) return "";
  return FARBE_ZWISCHEN;
}

// =============================================================================
// 4 Lesen
// =============================================================================

type Cell = string | number | boolean;   // Wert einer Excel-Zelle
type Row = { [col: string]: Cell };      // Zeile als Spaltenname -> Wert

/** Eine Tabelle: Spaltennamen und Zeilen (Werte in der Reihenfolge der Spalten). */
interface Table {
  headers: string[];
  rows: Cell[][];
}

/** Annahmen (benannte Zellen LCA_... auf dem Blatt Eingaben_Allgemein). */
interface Settings {
  mengenquelle: string;       // "Revit" oder "Qto"
  volBasis: string;           // "netto" oder "brutto"
  kbobVersion: string;        // "Modell" oder z.B. "V9.0"
  lebensdauerQuelle: string;  // "Modell, sonst Anhang C" oder "nur Modell"
  amortVariante: string;      // mehrere Gruppen in Anhang C: "kürzeste", "längste" oder Mittelwert
  bewAktiv: string;           // Bewehrung berücksichtigen: "Ja" / "Nein"
  bewStahl: string;           // KBOB-Bezeichnung des Armierungsstahls
  kennungMager: string;       // Text in der KBOB-Bezeichnung von unbewehrtem Beton
  holzMaterial: string;       // KBOB-Bezeichnung des Holzes der Ständer
  schalungAktiv: string;      // Schalung berücksichtigen: "Ja" / "Nein"
  schalungMaterial: string;   // KBOB-Bezeichnung der Schalungsplatte
  schalungDicke: number;      // Dicke der Platte (m)
  schalungNutzungen: number;  // Nutzungen je Platte
  schalungKennung: string;    // Typname enthält diesen Text: vorfabriziert, keine Schalung
  tolVol: number;             // Toleranz Volumen Revit zu Qto (Anteil, z.B. 0.05)
  tolDicke: number;           // Toleranz Summe Schichtdicken zu Bauteildicke (m)
  tolFlaeche: number;         // Toleranz Fläche Qto zu Volumen/Dicke (Anteil)
}

/** Alles, was die Rechnung braucht. */
interface Input {
  settings: Settings;
  elemente: { [sp: string]: Cell[] };     // Spalten der Elemente, nach Sp_-Namen
  elementCount: number;
  materialien: { [sp: string]: Cell[] };  // Spalten der Materialien, nach Sp_M_-Namen
  materialCount: number;
  bauteilMaterial: Table;  // Spalten von BM_COLS (unten)
  profiles: Table;         // Profile-ID, ProfileDef.XDim [m], ProfileDef.YDim [m]
  kbob: Table;             // KBOB-Liste, alle Versionen
  amortisation: Table;     // SIA 2032 Anhang C: eBKP-H Gruppe, Amortisationszeit (a)
  materialliste: Table | null;  // bisherige Materialliste (für die Eingaben)
  katalog: Table | null;        // bisheriger Bauteilkatalog (für die Eingaben)
  meldungen: string[];          // Hinweise vom Einlesen für das Ausgabefenster
  kennzahlen: { [name: string]: Cell };  // Angaben zum Import (benannte Zellen LCA_Imp_...)
  liste: Annahme[];             // bisherige Liste der Eingaben, mit eingefügten Zeilen
  projekt: Annahme[];           // Eingaben der Eingabeblätter, die vom Standard abweichen
  mappe: string;                // Kennung dieser Mappe
}

// Gelesene Spalten des Viewer-Exports, mit ihrem technischen Namen. Welche Export-Spalte
// dazugehört, steht auf dem Blatt Spaltenzuordnung (Tabelle T_Spalten). Bei den Materialien steht
// dort nur das Ende des Spaltennamens (z.B. "Material.Name"); davor kommt die Schicht oder das
// Profil, z.B. "IfcMaterial.ForLayerSet.Layer[1].".
const SP_ELEMENTE = [
  "Sp_ID", "Sp_Klasse", "Sp_Name", "Sp_Geschoss", "Sp_TypName", "Sp_Haus", "Sp_VolRevit",
  "Sp_QNetBeam", "Sp_QNetColumn", "Sp_QNetFooting", "Sp_QNetMember", "Sp_QNetSlab", "Sp_QNetWall",
  "Sp_QGrossBeam", "Sp_QGrossColumn", "Sp_QGrossFooting", "Sp_QGrossMember", "Sp_QGrossSlab",
  "Sp_QGrossWall", "Sp_WandBreite", "Sp_DickeDefault", "Sp_Dicke", "Sp_Bewehrung",
  "Sp_Lebensdauer", "Sp_eBKP_Nr", "Sp_eBKP_Bez", "Sp_FlRevit", "Sp_FlNetSlab", "Sp_FlNetWall",
  "Sp_FlNetCov", "Sp_FlGrossSlab", "Sp_FlGrossWall", "Sp_FlGrossCov", "Sp_CovNet", "Sp_CovGross",
  "Sp_TypID",
];
const SP_MATERIALIEN = [
  "Sp_M_ID", "Sp_M_Name", "Sp_M_Klasse", "Sp_M_Anzahl", "Sp_M_Dichte", "Sp_M_Bez",
  "Sp_M_KBOBID", "Sp_M_THG", "Sp_M_PE", "Sp_M_UBP",
];
// Masse: hier prüft das Script die Einheit in der Spalte "... .Unit"
const SP_MASSE = SP_ELEMENTE.filter((sp) => /^Sp_(Vol|QNet|QGross|WandBreite|Dicke|Fl|Cov)/.test(sp));
const EINHEITEN = ["METRE", "SQUARE_METRE", "CUBIC_METRE"];

// Zeilen des Exports, die keine Bauteile sind
const KEINE_BAUTEILE = ["IfcProject", "IfcSite", "IfcBuilding", "IfcBuildingStorey", "IfcSpace",
  "IfcZone", "IfcOpeningElement"];
// Schreibweise der IFC-Klassen (der Viewer schreibt sie gross, z.B. IFCSLAB)
const IFC_KLASSEN = KEINE_BAUTEILE.concat(["IfcSlab", "IfcWall", "IfcWallStandardCase", "IfcColumn",
  "IfcBeam", "IfcMember", "IfcFooting", "IfcPile", "IfcPlate", "IfcCovering", "IfcRoof", "IfcStair",
  "IfcStairFlight", "IfcRamp", "IfcRampFlight", "IfcRailing", "IfcCurtainWall", "IfcDoor",
  "IfcWindow", "IfcBuildingElementProxy", "IfcReinforcingBar", "IfcReinforcingMesh",
  "IfcElementAssembly", "IfcDiscreteAccessory", "IfcMechanicalFastener", "IfcFurniture"]);

// Aufbau der Tabelle Bauteil × Schicht bzw. Profil, die aus dem Export entsteht
const BM_COLS = [
  "Element-ID", "Nr", "Materialdefinition-Klasse", "Profile-ID", "Material-ID",
  "LayerThickness [m]",
];

function readInput(workbook: ExcelScript.Workbook, viewer: ViewerExport): Input {
  // 0. Liste der Eingaben: zuerst die Felder der Eingabeblätter ausfüllen. An der Kennung der Mappe
  //    erkennt das Script Zeilen, die aus einer anderen Mappe eingefügt wurden.
  const mappe = str(readNamed(workbook, "LCA_Mappe_ID")) || "M" + Date.now().toString(36);
  const liste = readListe(workbook, mappe);
  const projekt = projektEingaben(workbook, liste);

  // 1. Annahmen
  const text = (name: string) => str(readNamed(workbook, name)).trim();
  const zahl = (name: string) => num(readNamed(workbook, name)) || 0;
  const settings: Settings = {
    mengenquelle: text("LCA_Mengenquelle"), volBasis: text("LCA_Vol_Basis"),
    kbobVersion: text("LCA_KBOB_Version"),
    lebensdauerQuelle: text("LCA_Lebensdauer_Quelle"), amortVariante: text("LCA_Amort_Variante"),
    bewAktiv: text("LCA_Bew_Aktiv"), bewStahl: text("LCA_Bew_Stahl"),
    kennungMager: text("LCA_Kennung_Mager"), holzMaterial: text("LCA_Holz_Material"),
    schalungAktiv: text("LCA_Schalung_Aktiv"), schalungMaterial: text("LCA_Schalung_Material"),
    schalungDicke: zahl("LCA_Schalung_Dicke"), schalungNutzungen: zahl("LCA_Schalung_Nutzungen"),
    schalungKennung: text("LCA_Schalung_Kennung"), tolVol: zahl("LCA_Tol_Vol"),
    tolDicke: zahl("LCA_Tol_Dicke"), tolFlaeche: zahl("LCA_Tol_Flaeche"),
  };

  // 2. Spaltenzuordnung: technischer Name (Sp_...) -> Spaltenname im IFC-Export
  const zuordnung = readTable(workbook, "T_Spalten");
  const exportName: { [sp: string]: string } = {};
  for (const r of zuordnung.rows) {
    exportName[str(val(zuordnung, r, "Name (technisch)"))] =
      str(val(zuordnung, r, "Spaltenname im Export"));
  }

  // 3. Viewer-Export: Bauteile, Materialien, Schichten und Profile
  const modell = readViewer(viewer, exportName);

  // 4. Übrige Tabellen
  return {
    settings,
    elemente: modell.elemente, elementCount: modell.elementCount,
    materialien: modell.materialien, materialCount: modell.materialCount,
    bauteilMaterial: modell.bauteilMaterial, profiles: modell.profiles,
    meldungen: modell.meldungen, kennzahlen: merge(modell.kennzahlen, { "LCA_Mappe_ID": mappe }),
    liste, projekt, mappe,
    kbob: readTable(workbook, "T_KBOB_Material"),
    amortisation: readTable(workbook, "T_Amortisation"),
    materialliste: readTable(workbook, "T_Materialliste"),
    katalog: readTable(workbook, "T_Bauteilkatalog"),
  };
}

// -----------------------------------------------------------------------------
// 4.1 Listenexport des Flinker IFC Viewers
// -----------------------------------------------------------------------------

/** Die Exporttabelle des Viewers ("Save to Excel"), z.B. IFCPropertiesTable. */
interface ViewerExport {
  table: ExcelScript.Table;
  name: string;
  blatt: string;
  headers: string[];
  index: { [header: string]: number };
  n: number;                             // Zahl der Zeilen
  werte: { [header: string]: Cell[] };   // schon gelesene Spalten
}

/**
 * Exporttabelle finden. Jeder Export aus dem Viewer legt ein neues Blatt an. Es gilt: das offene
 * Blatt, wenn es ein Export ist; sonst der zuletzt verwendete Export; sonst der einzige.
 */
function findExport(workbook: ExcelScript.Workbook): ViewerExport {
  const gefunden: ViewerExport[] = [];
  for (const table of workbook.getTables()) {
    if (/^T_/.test(table.getName())) continue;  // Tabellen der Vorlage
    const headers = table.getHeaderRowRange().getValues()[0].map((v) => str(v));
    if (headers.indexOf("GlobalId") < 0 || headers.indexOf("Entity") < 0) continue;
    if (!headers.some((h) => /^IfcMaterial\./.test(h))) continue;
    const index: { [header: string]: number } = {};
    headers.forEach((h, i) => { index[h] = i; });
    gefunden.push({
      table, name: table.getName(), blatt: table.getWorksheet().getName(), headers, index,
      n: table.getRowCount(), werte: {},
    });
  }
  const offen = workbook.getActiveWorksheet().getName();
  const letzter = str(readNamed(workbook, "LCA_Imp_Tabelle"));
  const export_ = gefunden.filter((x) => x.blatt === offen)[0]
    || gefunden.filter((x) => x.name === letzter)[0]
    || (gefunden.length === 1 ? gefunden[0] : undefined);
  if (export_) return export_;
  throw new Error(gefunden.length === 0
    ? "Kein Export des IFC Viewers gefunden. Im Viewer «Save to Excel» wählen (mit GlobalId, Entity "
      + "und den Materialspalten) und das Script erneut starten."
    : "Mehrere Exporte gefunden (" + gefunden.map((x) => x.blatt).join(", ")
      + "). Bitte das Blatt mit dem gewünschten Export öffnen und das Script erneut starten.");
}

/** Spalten des Exports lesen. Nahe beieinander liegende Spalten kommen in einer Abfrage. */
function ladeSpalten(x: ViewerExport, namen: string[]) {
  const spalten = unique(namen).filter((h) => h in x.index && !(h in x.werte))
    .map((h) => x.index[h]).sort((a, b) => a - b);
  if (x.n === 0) return;
  const body = x.table.getRangeBetweenHeaderAndTotal();
  const sheet = x.table.getWorksheet();
  const r0 = body.getRowIndex();
  const c0 = body.getColumnIndex();
  let i = 0;
  while (i < spalten.length) {
    let j = i;  // Block: höchstens 12 Spalten, Lücken bis 3 Spalten werden mitgelesen
    while (j + 1 < spalten.length && spalten[j + 1] - spalten[j] <= 4
      && spalten[j + 1] - spalten[i] < 12) j++;
    const von = spalten[i];
    const werte = sheet.getRangeByIndexes(r0, c0 + von, x.n, spalten[j] - von + 1).getValues();
    for (let k = i; k <= j; k++) {
      x.werte[x.headers[spalten[k]]] = werte.map((r) => r[spalten[k] - von]);
    }
    i = j + 1;
  }
}

/** Wert einer Export-Spalte ("" wenn es sie nicht gibt). */
function ex(x: ViewerExport, header: string, i: number): Cell {
  return x.werte[header] ? x.werte[header][i] : "";
}

/** Eine Schicht oder ein Profil im Export: der Anfang seiner Spaltennamen. */
interface MaterialPosition {
  gruppe: string;  // gleiche Gruppe = ein Aufbau, z.B. "ForLayerSet.Layer"
  nr: number;
  prefix: string;  // z.B. "IfcMaterial.ForLayerSet.Layer[1]."
  def: string;     // Materialdefinition-Klasse
}

/**
 * Viewer-Export in die Form bringen, mit der die Rechnung arbeitet: Bauteile, Materialien und
 * eine Zeile je Bauteil × Schicht bzw. Profil. Werte werden nicht verändert.
 */
function readViewer(x: ViewerExport, exportName: { [sp: string]: string }) {
  const meldungen: string[] = [];

  // 1. Schichten und Profile: welche Positionen kennt der Export? Die Zuordnung am Bauteil
  //    ("For...Set") geht vor. Der Viewer liefert bei manchen Bauteilen zusätzlich die des Typs.
  const matName = exportName["Sp_M_Name"] || "Material.Name";
  const positionen: MaterialPosition[] = [];
  const muster: [RegExp, string][] = [
    [/^IfcMaterial\.(ForLayerSet\.Layer)\[(\d+)\]\./, "IfcMaterialLayerSet"],
    [/^IfcMaterial\.(ForProfileSet\.MaterialProfile)\[(\d+)\]\./, "IfcMaterialProfileSet"],
    [/^IfcMaterial\.(Layer)\[(\d+)\]\./, "IfcMaterialLayerSet"],
    [/^IfcMaterial\.(MaterialProfile)\[(\d+)\]\./, "IfcMaterialProfileSet"],
  ];
  for (const [re, def] of muster) {
    const prefixe: { [prefix: string]: MaterialPosition } = {};
    for (const h of x.headers) {
      const m = re.exec(h);
      if (m) prefixe[m[0]] = { gruppe: m[1], nr: Number(m[2]), prefix: m[0], def };
    }
    Object.keys(prefixe).map((p) => prefixe[p]).sort((a, b) => a.nr - b.nr)
      .forEach((p) => positionen.push(p));
  }
  const gruppen = unique(positionen.map((p) => p.gruppe));

  // 2. Benötigte Spalten lesen und die Einheiten der Masse prüfen
  const bauteilSpalten = SP_ELEMENTE.map((sp) => exportName[sp] || "").filter((h) => h !== "");
  const mass = SP_MASSE.map((sp) => exportName[sp] || "").filter((h) => h !== "");
  for (const p of positionen) {
    mass.push(p.prefix + "LayerThickness", p.prefix + "Profile.XDim", p.prefix + "Profile.YDim");
  }
  const matSpalten = SP_MATERIALIEN.map((sp) => exportName[sp] || "").filter((h) => h !== "");
  const direkt = (suffix: string) => "IfcMaterial." + suffix.replace(/^Material\./, "");
  const spalten = bauteilSpalten.concat(mass, mass.map((h) => h + ".Unit"),
    ["GlobalId", "Entity", "FileName", "IfcMaterial.Materials"], matSpalten.map((h) => direkt(h)));
  for (const p of positionen) matSpalten.forEach((m) => spalten.push(p.prefix + m));
  ladeSpalten(x, spalten);
  for (const h of mass) {
    const falsch = (x.werte[h + ".Unit"] || []).map((v) => str(v))
      .filter((v) => v !== "" && EINHEITEN.indexOf(v) < 0);
    if (falsch.length) {
      throw new Error(`Spalte «${h}»: Einheit ${falsch[0]} statt Meter, Quadrat- oder Kubikmeter.`);
    }
  }

  // 3. Bauteile
  const klasseVon = (i: number) => {
    const roh = str(ex(x, "Entity", i));
    return IFC_KLASSEN.filter((k) => same(k, roh))[0] || roh;
  };
  const zeilen: number[] = [];
  const ids: { [id: string]: boolean } = {};
  for (let i = 0; i < x.n; i++) {
    const id = str(ex(x, "GlobalId", i));
    if (id === "" || KEINE_BAUTEILE.indexOf(klasseVon(i)) >= 0) continue;
    if (ids[id]) {
      throw new Error(`GlobalId ${id} kommt mehrfach vor. Bitte nur ein Modell exportieren. `
        + "Es wurde nichts geändert.");
    }
    ids[id] = true;
    zeilen.push(i);
  }
  if (zeilen.length === 0) throw new Error("Der Export enthält keine Bauteile.");
  const elemente: { [sp: string]: Cell[] } = {};
  for (const sp of SP_ELEMENTE) {
    const h = exportName[sp];
    if (h && x.werte[h]) elemente[sp] = zeilen.map((i) => x.werte[h][i]);
  }
  elemente["Sp_ID"] = zeilen.map((i) => ex(x, "GlobalId", i));
  elemente["Sp_Klasse"] = zeilen.map((i) => klasseVon(i));

  // 4. Materialien (je Name eines) und eine Zeile je Schicht bzw. Profil
  const materialNr: { [name: string]: number } = {};
  const materialien: { [sp: string]: Cell[] } = {};
  for (const sp of SP_MATERIALIEN) materialien[sp] = [];
  let materialCount = 0;
  const material = (name: string, wert: (suffix: string) => Cell): number => {
    let m = name in materialNr ? materialNr[name] : -1;
    if (m < 0) {
      m = materialCount++;
      materialNr[name] = m;
      for (const sp of SP_MATERIALIEN) materialien[sp].push("");
      materialien["Sp_M_ID"][m] = name;
      materialien["Sp_M_Name"][m] = name;
      materialien["Sp_M_Anzahl"][m] = 0;
    }
    for (const sp of SP_MATERIALIEN) {  // fehlt ein Kennwert, gilt der nächste gefundene
      if (str(materialien[sp][m]) === "" && exportName[sp]) {
        materialien[sp][m] = wert(exportName[sp]);
      }
    }
    return m;
  };
  const teile: Cell[][] = [];     // Spalten wie BM_COLS
  const profile: Cell[][] = [];
  let doppelt = 0;
  let nurListe = 0;
  for (const i of zeilen) {
    const id = str(ex(x, "GlobalId", i));
    const name = (p: MaterialPosition) => str(ex(x, p.prefix + matName, i)).trim();
    const vorhanden = (p: MaterialPosition) => name(p) !== ""
      || num(ex(x, p.prefix + "LayerThickness", i)) !== null;
    const belegt = gruppen.filter((g) => positionen.some((p) => p.gruppe === g && vorhanden(p)));
    if (belegt.length > 1) doppelt++;
    const amBauteil: number[] = [];
    const teil = (nr: number, def: string, m: number, dicke: Cell) => {
      teile.push([id, nr, def, id + "|" + nr, m < 0 ? "" : materialien["Sp_M_ID"][m], dicke]);
      if (m >= 0 && amBauteil.indexOf(m) < 0) amBauteil.push(m);
    };
    if (belegt.length > 0) {
      for (const p of positionen) {
        if (p.gruppe !== belegt[0] || !vorhanden(p)) continue;
        const m = name(p) === "" ? -1 : material(name(p), (sf) => ex(x, p.prefix + sf, i));
        teil(p.nr, p.def, m, ex(x, p.prefix + "LayerThickness", i));
        if (p.def === "IfcMaterialProfileSet") {
          profile.push([id + "|" + p.nr, ex(x, p.prefix + "Profile.XDim", i),
            ex(x, p.prefix + "Profile.YDim", i)]);
        }
      }
    } else {
      // Material direkt am Bauteil; sonst die Sammelspalte (ohne Dicken, jedes zu 100 %)
      const einzel = str(ex(x, direkt(matName), i)).trim();
      const liste = einzel !== "" ? [einzel]
        : str(ex(x, "IfcMaterial.Materials", i)).split(";")[0].split(", ").map((t) => t.trim())
          .filter((t) => t !== "");
      if (einzel === "" && liste.length > 0) nurListe++;
      liste.forEach((t, k) => teil(k + 1, einzel !== "" ? "IfcMaterial" : "IfcMaterialList",
        material(t, (sf) => (einzel !== "" ? ex(x, direkt(sf), i) : "")), ""));
    }
    for (const m of amBauteil) {
      materialien["Sp_M_Anzahl"][m] = (num(materialien["Sp_M_Anzahl"][m]) || 0) + 1;
    }
  }

  const datei = str(ex(x, "FileName", zeilen[0]));
  meldungen.push(`Export «${x.blatt}» (${datei}): ${zeilen.length} Bauteile, ${teile.length} `
    + `Schichten und Profile, ${materialCount} Materialien, ${x.n - zeilen.length} Zeilen ohne Bauteil`);
  if (doppelt) {
    meldungen.push(`${doppelt} Bauteile mit Material am Bauteil und am Typ: nur das am Bauteil gilt.`);
  }
  if (nurListe) meldungen.push(`${nurListe} Bauteile nur mit Materialnamen, ohne Schichten.`);
  return {
    elemente, elementCount: zeilen.length, materialien, materialCount,
    bauteilMaterial: { headers: BM_COLS, rows: teile } as Table,
    profiles: {
      headers: ["Profile-ID", "ProfileDef.XDim [m]", "ProfileDef.YDim [m]"], rows: profile,
    } as Table,
    meldungen,
    kennzahlen: {
      "LCA_Imp_Tabelle": x.name, "LCA_Imp_Blatt": x.blatt, "LCA_Imp_Datei": datei,
      "LCA_Imp_Zeilen": x.n, "LCA_Imp_Bauteile": zeilen.length, "LCA_Imp_Teile": teile.length,
      "LCA_Imp_Materialien": materialCount, "LCA_Imp_Doppelt": doppelt, "LCA_Imp_NurListe": nurListe,
    } as { [name: string]: Cell },
  };
}

// -----------------------------------------------------------------------------
// 4.2 Tabellen und Annahmen der Mappe
// -----------------------------------------------------------------------------

/**
 * Tabelle lesen; leere Zeilen entfallen. Ohne `columns` die ganze Tabelle, sonst nur diese
 * Spalten (bei den grossen Rohtabellen viel weniger Daten). Spalten, die es nicht gibt, fehlen
 * im Ergebnis. Abfragen an Excel: Tabelle, Kopfzeile, Zeilenzahl und eine für alle Werte bzw.
 * eine je Spalte.
 */
function readTable(workbook: ExcelScript.Workbook, name: string, columns?: string[]): Table {
  const table = workbook.getTable(name);
  if (!table) throw new Error(`Tabelle ${name} fehlt in der Mappe.`);
  const all = table.getHeaderRowRange().getValues()[0].map((v) => str(v));
  const headers = !columns ? all
    : columns.filter((c, i) => colIndex(all, c) >= 0 && columns.indexOf(c) === i);
  if (table.getRowCount() === 0) return { headers, rows: [] };

  const body = table.getRangeBetweenHeaderAndTotal();
  let rows: Cell[][];
  if (!columns) {
    rows = body.getValues();
  } else {
    // je Spalte eine Abfrage, dann zu Zeilen zusammensetzen
    const values = headers.map((h) => body.getColumn(colIndex(all, h)).getValues());
    rows = values.length === 0 ? [] : values[0].map((_, r) => values.map((col) => col[r][0]));
  }
  return { headers, rows: rows.filter((r) => r.some((c) => str(c) !== "")) };
}

/**
 * Liste der Eingaben lesen (Blatt Annahmen). Offen, also einzusetzen, sind Zeilen aus einer anderen
 * Mappe und mit "ja" bestätigte. Erledigte Meldungen des letzten Laufs entfallen.
 */
function readListe(workbook: ExcelScript.Workbook, mappe: string): Annahme[] {
  // Eingefügte Zeilen unter der Tabelle gehören dazu (je nach Einstellung wächst sie nicht von selbst)
  const table = workbook.getTable("T_Eingaben");
  const used = table ? table.getWorksheet().getUsedRange(true) : undefined;
  if (table && used) {
    const range = table.getRange();
    const darunter = used.getRowIndex() + used.getRowCount() - range.getRowIndex() - range.getRowCount();
    if (darunter > 0) table.resize(range.getResizedRange(darunter, 0));
  }
  const t = readTable(workbook, "T_Eingaben");
  const list: Annahme[] = [];
  for (const r of t.rows) {
    const text = (col: string) => str(val(t, r, col)).trim();
    if (["Projekt", "Materialliste", "Bauteilkatalog"].indexOf(text("Bereich")) < 0) continue;
    const x = annahme(text("Bereich"), text("Bezeichnung"), text("Schicht"), text("Feld"),
      val(t, r, "Modellwert"), val(t, r, "Eingabe"), text("Modell"), text("Status"));
    x.blatt = text("Blatt");
    x.schluessel = text("Schlüssel");
    x.typId = text("Typ-ID");
    x.nr = val(t, r, "Nr");
    x.vorkommen = text("Vorkommen");
    x.bauteile = val(t, r, "Bauteile");
    x.ja = same(text("Übernehmen (ja)"), "ja");
    x.aktiv = text("Mappe") === mappe && /^aktiv/.test(x.status);
    x.offen = !x.aktiv && (x.ja || text("Mappe") !== mappe);
    if (/^(entfernt|nicht mehr nötig)/.test(x.status) && !x.ja) continue;
    list.push(x);
  }
  return list;
}

/**
 * Eingaben der Eingabeblätter: offene Zeilen der Liste in ihre Felder schreiben, dann alle
 * Felder zurückgeben, die vom Standard der Vorlage abweichen. Die Felder stehen in der Tabelle
 * T_Eingabefelder (Name der Zelle, Standard, heutiger Wert als Formel).
 */
function projektEingaben(workbook: ExcelScript.Workbook, liste: Annahme[]): Annahme[] {
  let t = readTable(workbook, "T_Eingabefelder");
  // Von Hand geleerte Felder melden: letztes Mal aktiv, jetzt wieder auf dem Standard
  const abweichend = (r: Cell[]) => !gleich(val(t, r, "Wert"), val(t, r, "Standard"));
  const vorher = t.rows.filter((r) => abweichend(r)).map((r) => str(val(t, r, "Name")));
  for (const x of liste) {
    if (x.bereich === "Projekt" && x.aktiv && vorher.indexOf(x.schluessel) < 0) x.status = ENTFERNT;
  }
  const neu: string[] = [];
  for (const x of liste) {
    if (x.bereich !== "Projekt" || !x.offen) continue;
    const r = t.rows.filter((z) => str(val(t, z, "Name")) === x.schluessel)[0];
    const item = r ? workbook.getNamedItem(x.schluessel) : undefined;
    const range = item ? item.getRange() : undefined;
    if (!r || !range) {
      x.status = "nicht gefunden: Feld gibt es in dieser Vorlage nicht";
      continue;
    }
    const heute = val(t, r, "Wert");
    if (!x.ja && !gleich(heute, x.eingabe) && abweichend(r)) {
      x.status = `nicht übernommen: hier steht schon ${zeige(heute)}`;
      continue;
    }
    if (!gleich(heute, x.eingabe)) range.setValue(x.eingabe);
    x.status = UEBERNOMMEN;
    neu.push(x.schluessel);
  }
  if (neu.length) {
    workbook.getApplication().calculate(ExcelScript.CalculationType.full);
    t = readTable(workbook, "T_Eingabefelder");
  }
  return t.rows.filter((r) => abweichend(r)).map((r) => {
    const x = annahme("Projekt", str(val(t, r, "Bezeichnung")), "", "Wert", val(t, r, "Standard"),
      val(t, r, "Wert"), "", "aktiv");
    x.blatt = str(val(t, r, "Blatt"));
    x.schluessel = str(val(t, r, "Name"));
    if (neu.indexOf(x.schluessel) >= 0) x.status = "aktiv (neu übernommen)";
    return x;
  });
}

/** Wert einer benannten Zelle, z.B. LCA_Mengenquelle ("" wenn es den Namen nicht gibt). */
function readNamed(workbook: ExcelScript.Workbook, name: string): Cell {
  const item = workbook.getNamedItem(name);
  const range = item ? item.getRange() : undefined;
  return range ? range.getValue() : "";
}

// =============================================================================
// 5 Rechnen (ohne Excel)
// =============================================================================

/** Ergebnis der Rechnung. */
interface Output {
  materialliste: Table;
  katalog: Table;
  bauteile: Table;
  masterliste: Table;
  eingaben: Table;           // Liste der Eingaben (Blatt Annahmen)
  kbobKategorien: string[];  // Dropdown "KBOB-Kategorie (Wahl)"
  kbobListe: Cell[][];       // [Kategorie, Material] nach Kategorie sortiert, für "KBOB-Material"
  summary: string[];         // Kurzfassung für das Ausgabefenster
}

function compute(inp: Input): Output {
  const s = inp.settings;

  // 1. Grundlagen: KBOB-Liste, Materialien, Bauteile, deren Schichten und Profile
  const kbob = readKbob(inp.kbob, kbobVersion(s));
  const offen: Annahme[] = [];  // Eingaben dieser Mappe, die nicht mehr zum Modell passen
  const materials = buildMaterials(inp, kbob, offen);
  const elements = buildElements(inp);
  const elById: { [id: string]: Bauteil } = {};  // Bauteil je Element-ID
  const elNr: { [id: string]: number } = {};      // Bauteil-Nr je Element-ID
  elements.forEach((el, i) => {
    if (!(el.id in elById)) {
      elById[el.id] = el;
      elNr[el.id] = i + 1;
    }
  });
  const parts = buildParts(inp, elById);
  const aufbau = buildAufbau(parts);

  // 2. Bauteilkatalog: Modellwerte und bisherige Eingaben je Bauteiltyp × Schicht
  const katalog = buildKatalog(parts);
  setzeKatalogEingaben(katalog, inp, offen);

  // 3. Masterliste: Menge, Kennwerte und Wirkung je Schicht bzw. Profil
  const master = buildMasterliste(s, parts, aufbau, materials, elNr, katalog);

  // 4. Summen aus der Masterliste für Katalog, Bauteile und Materialliste
  const katRows = katalogRows(katalog, master, s);
  const baRows = bauteileRows(elements, elNr, aufbau, master, s);
  const mlRows = materiallisteRows(materials, master);

  // 5. Listen für die KBOB-Dropdowns, nach Kategorie und Bezeichnung sortiert
  const sortiert = kbob.slice().sort((a, b) =>
    a.category.localeCompare(b.category) || a.name.localeCompare(b.name));
  const kategorien = unique(sortiert.map((e) => e.category)).filter((c) => c !== "");

  // 6. Liste der Eingaben: die aktiven, dann alles, was noch zu entscheiden ist
  const datei = str(inp.kennzahlen["LCA_Imp_Datei"]);
  const aktiv = inp.projekt.concat(eingabenAus(mlRows, "Materialliste"),
    eingabenAus(katRows, "Bauteilkatalog"));
  meldeEntfernte(inp);
  const liste = aktiv.concat(offeneZeilen(inp.liste.concat(offen), aktiv));
  for (const x of liste) if (x.modell === "" || /^aktiv/.test(x.status)) x.modell = datei;
  const zahl = (re: RegExp) => liste.filter((x) => re.test(x.status)).length;
  const zuPruefen = zahl(/^(prüfen|nicht gefunden|nicht übernommen)/);
  const andereZahl = zahl(/statt \d+ Bauteile/);

  const total = (col: string) => master.reduce((sum, r) => sum + (num(r[col]) || 0), 0);
  // Masse ohne Schalung, wie in der Übersicht: die Platten bleiben nicht im Gebäude
  const masse = master.reduce((sum, r) =>
    sum + (r["Komponente"] === "Schalung" ? 0 : num(r["Masse (kg)"]) || 0), 0);
  return {
    materialliste: { headers: ML_COLS, rows: mlRows.map((r) => toRow(ML_COLS, r)) },
    katalog: { headers: KB_COLS, rows: katRows.map((r) => toRow(KB_COLS, r)) },
    bauteile: { headers: BA_COLS, rows: baRows.map((r) => toRow(BA_COLS, r)) },
    masterliste: { headers: MA_COLS, rows: master.map((r) => toRow(MA_COLS, r)) },
    eingaben: { headers: EI_COLS, rows: liste.map((x) => listenZeile(x, inp.mappe)) },
    kbobKategorien: kategorien,
    kbobListe: sortiert.map((e) => [e.category, e.name]),
    summary: [
      `Eingaben: ${aktiv.length} aktiv, ${zahl(/neu übernommen/)} neu übernommen, ${zuPruefen} zu prüfen`
        + (andereZahl ? `, ${andereZahl} gelten für eine andere Zahl Bauteile` : "")
        + (zuPruefen + andereZahl ? " (Blatt Annahmen)" : ""),
      `Masterliste: ${master.length} Zeilen, Bauteile: ${baRows.length}, ` +
        `Katalog: ${katRows.length}, Materialliste: ${mlRows.length}`,
      `THG ${(total("THG (kg CO2e)") / 1000).toFixed(3)} t CO2e, ` +
        `Masse ${(masse / 1000).toFixed(3)} t, ` +
        `UBP ${(total("UBP") / 1e6).toFixed(3)} Mio., ` +
        `PEnr ${(total("PEnr (kWh)") / 1000).toFixed(3)} MWh, ` +
        `C biogen ${(total("C biogen (kg C)") / 1000).toFixed(3)} t`,
    ],
  };
}

// -----------------------------------------------------------------------------
// 5.1 KBOB-Liste
// -----------------------------------------------------------------------------

/** Ein Eintrag der KBOB-Liste. */
interface KbobEntry {
  id: string; name: string; category: string;
  dichte: number | null;  // Rohdichte (kg/m3) oder Flächenmasse (kg/m2), siehe einheit
  einheit: string;        // "kg/m3" oder "kg/m2"
  bezug: string;          // Bezug der Faktoren: "kg" oder "m2"
  thg: number | null; pe: number | null; ubp: number | null; c: number | null;
}

/** Version der KBOB-Liste für Auswahl und Ergänzung ("Modell" -> V9.0). */
function kbobVersion(s: Settings): string {
  return same(s.kbobVersion, "Modell") || s.kbobVersion === "" ? "V9.0" : s.kbobVersion;
}

/** Einträge einer Version der KBOB-Liste. */
function readKbob(t: Table, version: string): KbobEntry[] {
  const rows = t.rows.filter((r) => str(val(t, r, "Version")) === version);
  return rows.map((r) => ({
    id: str(val(t, r, "ID-Nr")), name: str(val(t, r, "Bezeichnung")),
    category: str(val(t, r, "Materialkategorie")),
    dichte: numText(val(t, r, "Rohdichte (kg/m3)")),
    einheit: str(val(t, r, "Einheit Rohdichte")) || "kg/m3",
    bezug: str(val(t, r, "Bezug")) || "kg",
    thg: numText(val(t, r, "THG (kg CO2e/kg)")), pe: numText(val(t, r, "PEnr (kWh/kg)")),
    ubp: numText(val(t, r, "UBP (UBP/kg)")),
    c: numText(val(t, r, "Biogener Kohlenstoff (kg C/kg)")),
  }));
}

// -----------------------------------------------------------------------------
// 5.2 Materialliste
// -----------------------------------------------------------------------------

/** Ein Material der Materialliste. */
interface Material {
  nr: number;                 // Material-Nr = Position in der Liste
  name: string;
  herkunft: string;           // "Modell", "Benutzer", "Annahmen (Bewehrung)" ...
  imModell: boolean;
  klasse: string;             // Materialklasse, z.B. "Concrete"
  anzahl: Cell;               // Anzahl Bauteile laut Modell
  kbobIdModell: string; kbobNameModell: string;
  modell: { dichte: number | null; thg: number | null; pe: number | null; ubp: number | null };
  inputs: Row;                // Eingabespalten der bisherigen Materialliste
  defaultKbob: string;        // KBOB-Bezeichnung aus den Annahmen (Armierungsstahl, Holz, Schalung)
  // verwendete Werte (setKennwerte):
  kbobId: string; kbobName: string;
  mengenbezugModell: string;  // "Volumen", wenn das Modell eine Rohdichte hat
  mengenbezug: string;        // "Volumen" (Masse über Rohdichte) oder "Fläche" (Flächengewicht)
  faktorJe: string;           // Faktoren je "kg" oder je "m2"
  dichte: number | null; flaechengewicht: number | null;
  thg: number | null; pe: number | null; ubp: number | null; c: number;
  quelle: string;             // Quellen der Kennwerte, z.B. "Modell; KBOB V9.0 (Modell-ID)"
  bilanzrelevant: boolean; bewehrbar: boolean;
  holzstaender: boolean;      // mindestens eine Schicht mit Holzständeranteil (buildMasterliste)
  status: string;             // "OK", "Kennwerte fehlen", "Dichte fehlt" ...
}

function buildMaterials(inp: Input, kbob: KbobEntry[], offen: Annahme[]): Material[] {
  const s = inp.settings;
  const list: Material[] = [];
  const byName: { [nameLower: string]: Material } = {};
  const add = (name: string, herkunft: string): Material => {
    const mat: Material = {
      nr: 0, name, herkunft, imModell: false, klasse: "", anzahl: "",
      kbobIdModell: "", kbobNameModell: "",
      modell: { dichte: null, thg: null, pe: null, ubp: null }, inputs: {}, defaultKbob: "",
      kbobId: "", kbobName: "", mengenbezugModell: "", mengenbezug: "Volumen", faktorJe: "kg",
      dichte: null, flaechengewicht: null, thg: null, pe: null, ubp: null, c: 0, quelle: "",
      bilanzrelevant: true, bewehrbar: false, holzstaender: false, status: "",
    };
    list.push(mat);
    byName[name.toLowerCase()] = mat;
    return mat;
  };

  // 1. Bisherige Liste: Reihenfolge und Eingaben bleiben (auch selbst ergänzte Materialien)
  const old = inp.materialliste;
  const bisher: { [nameLower: string]: Row } = {};  // Modellwerte des letzten Laufs
  if (old) {
    for (const r of old.rows) {
      const name = str(val(old, r, "Material")).trim();
      if (name === "" || byName[name.toLowerCase()]) continue;
      const mat = add(name, str(val(old, r, "Herkunft")) || "Benutzer");
      if (mat.herkunft === "Benutzer") mat.klasse = str(val(old, r, "Materialklasse"));
      for (const c of ML_COLS) {
        if (isInput(c)) mat.inputs[c] = val(old, r, c);
      }
      bisher[name.toLowerCase()] = {};
      for (const c of ML_COLS) bisher[name.toLowerCase()][c] = val(old, r, c);
    }
  }

  // 2. Materialien des Modells (neu oder aktualisiert)
  const m = (sp: string, i: number) => spValue(inp.materialien, sp, i);
  for (let i = 0; i < inp.materialCount; i++) {
    const name = str(m("Sp_M_Name", i)).trim() || str(m("Sp_M_ID", i));
    const mat = byName[name.toLowerCase()] || add(name, "Modell");
    if (mat.imModell) continue;  // gleicher Name zweimal im Modell: der erste gilt
    mat.herkunft = "Modell";
    mat.imModell = true;
    mat.klasse = str(m("Sp_M_Klasse", i));
    mat.anzahl = m("Sp_M_Anzahl", i);
    mat.kbobIdModell = str(m("Sp_M_KBOBID", i));
    mat.kbobNameModell = str(m("Sp_M_Bez", i));
    mat.modell = {
      dichte: num(m("Sp_M_Dichte", i)), thg: num(m("Sp_M_THG", i)),
      pe: num(m("Sp_M_PE", i)), ubp: num(m("Sp_M_UBP", i)),
    };
  }

  // 3. Armierungsstahl, Holz der Holzständer und Schalung aus den Annahmen, falls nicht im Modell
  const ensure = (kbobName: string, herkunft: string) => {
    if (kbobName === "") return;
    if (list.some((x) => x.imModell && same(x.kbobNameModell, kbobName))) return;
    const mat = byName[kbobName.toLowerCase()] || add(kbobName, herkunft);
    if (!mat.imModell) {
      mat.herkunft = herkunft;
      mat.defaultKbob = kbobName;
      mat.imModell = true;
    }
  };
  ensure(s.bewStahl, "Annahmen (Bewehrung)");
  ensure(s.holzMaterial, "Annahmen (Holzständer)");
  if (same(s.schalungAktiv, "Ja")) ensure(s.schalungMaterial, "Annahmen (Schalung)");

  // 4. Eingaben: bisherige prüfen, dann die eines früheren Standes einsetzen
  for (const mat of list) {
    const alt = bisher[mat.name.toLowerCase()];
    const jetzt = materialModellwerte(mat);
    if (!alt || !mat.imModell) continue;
    for (const feld of Object.keys(ML_EINGABEN)) {
      const eingabe = mat.inputs[feld];
      if (str(eingabe) === "") continue;
      const m = ML_EINGABEN[feld];
      if (m === "" || gleich(alt[m], jetzt[m])) continue;
      mat.inputs[feld] = "";
      offen.push(annahme("Materialliste", mat.name, "", feld, alt[m], eingabe, "",
        gleich(eingabe, jetzt[m]) ? UNNOETIG : `prüfen: Modellwert jetzt ${zeige(jetzt[m])}`));
    }
  }
  for (const x of inp.liste) {
    if (x.bereich !== "Materialliste" || !x.offen) continue;
    let mat = byName[x.bezeichnung.toLowerCase()];
    if (x.feld === "Eigenes Material") {
      if (!mat) {
        mat = add(x.bezeichnung, "Benutzer");
        mat.klasse = str(x.eingabe);
        mat.inputs["Hinweis Eigenes Material"] = " (neu übernommen)";
      }
      x.status = UEBERNOMMEN;
      continue;
    }
    if (!mat || !(x.feld in ML_EINGABEN)) {
      x.status = "nicht gefunden: Material anpassen und mit ja bestätigen";
      continue;
    }
    const m = ML_EINGABEN[x.feld];
    setzeEingabe(x, mat.inputs, m === "" ? "" : materialModellwerte(mat)[m],
      /\(Wahl\)$/.test(x.feld) ? "" : undefined);
  }

  // 5. Nummern und verwendete Kennwerte
  list.forEach((mat, i) => {
    mat.nr = i + 1;
    setKennwerte(mat, kbob, s);
  });
  return list;
}

/** Modellwerte eines Materials nach den Spalten der Materialliste. */
function materialModellwerte(mat: Material): Row {
  const o = (x: number | null): Cell => (x === null ? "" : x);
  return {
    "KBOB-ID Modell": mat.kbobIdModell, "Dichte Modell (kg/m3)": o(mat.modell.dichte),
    "THG Modell (kg CO2e/kg)": o(mat.modell.thg), "PEnr Modell (kWh/kg)": o(mat.modell.pe),
    "UBP Modell (UBP/kg)": o(mat.modell.ubp),
  };
}

/**
 * Verwendete Kennwerte eines Materials. Reihenfolge: Eingabe > KBOB-Auswahl (Dropdown) >
 * Modell > KBOB über die KBOB-ID des Modells > KBOB über die Bezeichnung aus den Annahmen.
 */
function setKennwerte(mat: Material, kbob: KbobEntry[], s: Settings) {
  const byName = (name: string) => (name === "" ? undefined
    : kbob.find((e) => same(e.name, name)));
  const wahl = byName(str(mat.inputs["KBOB-Material (Wahl)"]));
  const byIdRaw = mat.kbobIdModell === "" ? undefined
    : kbob.find((e) => idKey(e.id) === idKey(mat.kbobIdModell));
  const byId = MODELLWERTE_AUS_KBOB_ERGAENZEN ? byIdRaw : undefined;
  const byDefault = byName(mat.defaultKbob);
  const quellen: string[] = [];
  const label = (e: KbobEntry) => "KBOB " + kbobVersion(s)
    + (e === wahl ? " (Wahl)" : e === byId ? " (Modell-ID)" : " (Annahmen)");

  // Mengenbezug: Eingabe > KBOB-Auswahl > Modell (hat es eine Rohdichte: Volumen) > KBOB über
  // Modell-ID bzw. Annahmen. Ein KBOB-Eintrag mit Flächenmasse (kg/m2) ergibt "Fläche".
  const modellDichte = mat.modell.dichte !== null && mat.modell.dichte > 0;
  mat.mengenbezugModell = modellDichte ? "Volumen" : "";
  const kbobMenge = wahl || (modellDichte ? undefined : byId || byDefault);
  const bezugWahl = str(mat.inputs["Mengenbezug (Wahl)"]);
  mat.mengenbezug = bezugWahl === "Volumen" || bezugWahl === "Fläche" ? bezugWahl
    : kbobMenge && kbobMenge.einheit === "kg/m2" ? "Fläche" : "Volumen";

  // Rohdichte (bei Mengenbezug Volumen) bzw. Flächengewicht (bei Fläche)
  const dichteEingabe = num(mat.inputs["Dichte Eingabe (kg/m3)"]);
  const fgEingabe = num(mat.inputs["Flächengewicht Eingabe (kg/m2)"]);
  const hat = (e: KbobEntry | undefined, einheit: string) =>
    !!e && e.einheit === einheit && e.dichte !== null && e.dichte > 0;
  mat.dichte = null;
  mat.flaechengewicht = null;
  if (mat.mengenbezug === "Volumen") {
    if (dichteEingabe !== null) { mat.dichte = dichteEingabe; quellen.push("Eingabe"); }
    else if (wahl && hat(wahl, "kg/m3")) { mat.dichte = wahl.dichte; quellen.push(label(wahl)); }
    else if (modellDichte) { mat.dichte = mat.modell.dichte; quellen.push("Modell"); }
    else if (byId && hat(byId, "kg/m3")) { mat.dichte = byId.dichte; quellen.push(label(byId)); }
    else if (byDefault && hat(byDefault, "kg/m3")) {
      mat.dichte = byDefault.dichte;
      quellen.push(label(byDefault));
    }
  } else {
    const e = [wahl, byId, byDefault].find((x) => hat(x, "kg/m2"));
    if (fgEingabe !== null) { mat.flaechengewicht = fgEingabe; quellen.push("Eingabe"); }
    else if (e) { mat.flaechengewicht = e.dichte; quellen.push(label(e)); }
  }

  // Faktoren THG, PEnr, UBP; der KBOB-Eintrag, aus dem sie stammen, bestimmt "je kg" oder "je m2"
  let faktorQuelle: KbobEntry | undefined;
  const pick = (field: "thg" | "pe" | "ubp", inputCol: string): number | null => {
    const eingabe = num(mat.inputs[inputCol]);
    const kbobWert = (e: KbobEntry | undefined) => !!e && e[field] !== null;
    // Wert aus einem KBOB-Eintrag übernehmen und den Eintrag als Quelle merken
    const ausKbob = (e: KbobEntry): number | null => {
      quellen.push(label(e));
      faktorQuelle = e;
      return e[field];
    };
    if (eingabe !== null) { quellen.push("Eingabe"); return eingabe; }
    if (wahl && kbobWert(wahl)) return ausKbob(wahl);
    if (mat.modell[field] !== null) { quellen.push("Modell"); return mat.modell[field]; }
    if (byId && kbobWert(byId)) return ausKbob(byId);
    if (byDefault && kbobWert(byDefault)) return ausKbob(byDefault);
    return null;
  };
  mat.thg = pick("thg", "THG Eingabe (kg CO2e/kg)");
  mat.pe = pick("pe", "PEnr Eingabe (kWh/kg)");
  mat.ubp = pick("ubp", "UBP Eingabe (UBP/kg)");
  mat.faktorJe = faktorQuelle && faktorQuelle.bezug === "m2" ? "m2" : "kg";

  // C biogen: kein Modellwert; Eingabe, sonst KBOB (auch ohne die Ergänzung oben), sonst 0
  const cEingabe = num(mat.inputs["C biogen Eingabe (kg C/kg)"]);
  const cKbob = wahl || byIdRaw || byDefault;
  mat.c = cEingabe !== null ? cEingabe : cKbob && cKbob.c !== null ? cKbob.c : 0;

  // KBOB-Eintrag, Quelle und Eigenschaften
  const used = wahl || (mat.kbobIdModell !== "" ? undefined : byDefault);
  mat.kbobId = used ? used.id : mat.kbobIdModell;
  mat.kbobName = used ? used.name : mat.kbobNameModell;
  mat.quelle = unique(quellen).join("; ") || "–";
  mat.bilanzrelevant = !MATERIAL_OHNE_WIRKUNG.some((n) => same(mat.name, n));
  mat.bewehrbar = BETON_KLASSEN.some((k) => same(mat.klasse, k))
    && (s.kennungMager === "" || !contains(mat.kbobName, s.kennungMager));

  // Status: was fehlt oder auffällt. "Faktor prüfen" ist eine Plausibilitätsprüfung: UBP = 0
  // oder UBP/THG ausserhalb 100 bis 10'000 deutet auf einen falschen Kennwert hin.
  const ratio = mat.thg !== null && mat.thg > 0 && mat.ubp !== null ? mat.ubp / mat.thg : null;
  const flaecheOhneGewicht = mat.mengenbezug === "Fläche" && mat.faktorJe === "kg"
    && mat.flaechengewicht === null;
  mat.status = !mat.bilanzrelevant ? "Nicht bilanzrelevant"
    : mat.thg === null ? "Kennwerte fehlen"
    : mat.mengenbezug === "Volumen" && (mat.dichte === null || mat.dichte <= 0) ? "Dichte fehlt"
    : flaecheOhneGewicht ? "Flächengewicht fehlt"
    : mat.thg > 0 && (mat.ubp === 0 || (ratio !== null && (ratio < 100 || ratio > 10000)))
      ? "Faktor prüfen"
    : "OK";
}

// -----------------------------------------------------------------------------
// 5.3 Bauteile
// -----------------------------------------------------------------------------

/** Ein Bauteil (Zeile der Rohtabelle Elemente) mit den Grössen für die Bilanz. */
interface Bauteil {
  id: string; klasse: string; name: string; geschoss: string;
  haus: string; ebkpNr: string; ebkpBez: string;  // leer: "nicht zugeordnet"
  typ: string;                 // Typname laut Modell
  typId: string;               // Nummer des Typs in Revit (bleibt beim Umbenennen gleich)
  katalogTyp: string;          // Typ für den Katalog; ohne Typname "ohne Typ: <Klasse>"
  volumen: number | null;      // verwendetes Volumen
  quelleVolumen: string;       // "Revit", "Qto netto", "Qto brutto" oder "fehlt"
  ersatz: boolean;             // nicht die gewählte Mengenquelle verwendet
  volRevit: number | null; qNet: number | null; qGross: number | null;
  abwRevitQto: number | null;  // Volumen Revit / Qto netto - 1
  flaeche: number | null;      // verwendete Fläche
  flaecheQto: number | null;   // Qto-Fläche nach Klasse (Slab, Wall, Covering)
  dicke: number | null;        // Bauteildicke laut Modell
  bewehrung: number | null;    // Bewehrungsgehalt (kg/m3)
  lebensdauerModell: Cell;
  lebensdauerC: number | null; // Lebensdauer nach SIA 2032 Anhang C
}

function buildElements(inp: Input): Bauteil[] {
  const s = inp.settings;
  const e = inp.elemente;
  const qto = same(s.mengenquelle, "Qto");    // Mengenquelle laut Annahmen: Qto statt Revit
  const brutto = same(s.volBasis, "brutto");  // Volumenbasis laut Annahmen
  const gruppen = readAnhangC(inp.amortisation);
  const list: Bauteil[] = [];
  for (let i = 0; i < inp.elementCount; i++) {
    const col = (sp: string) => spValue(e, sp, i);
    // grösster Wert mehrerer Spalten (Qto steht je nach Klasse in einer anderen); 0 -> null
    const maxNum = (sps: string[]): number | null => {
      const m = Math.max(0, ...sps.map((sp) => num(col(sp)) || 0));
      return m === 0 ? null : m;
    };
    const klasse = str(col("Sp_Klasse"));

    // Volumen: die gewählte Quelle (Revit oder Qto), sonst die andere als Ersatz
    const r = num(col("Sp_VolRevit"));
    const qNet = maxNum(["Sp_QNetBeam", "Sp_QNetColumn", "Sp_QNetFooting", "Sp_QNetMember",
      "Sp_QNetSlab", "Sp_QNetWall"]);
    const qGross = maxNum(["Sp_QGrossBeam", "Sp_QGrossColumn", "Sp_QGrossFooting",
      "Sp_QGrossMember", "Sp_QGrossSlab", "Sp_QGrossWall"]);
    const useGross = brutto && qGross !== null;
    const q = useGross ? qGross : qNet;
    const qLabel = useGross ? "Qto brutto" : "Qto netto";
    let volumen: number | null;
    let quelle: string;
    if (qto) {
      volumen = q !== null ? q : r;
      quelle = qNet !== null ? qLabel : r !== null ? "Revit" : "fehlt";
    } else {
      volumen = r !== null ? r : q;
      quelle = r !== null ? "Revit" : qNet !== null ? qLabel : "fehlt";
    }
    const ersatz = quelle !== "fehlt"
      && (qto ? quelle === "Revit" || (brutto && quelle === "Qto netto") : quelle !== "Revit");

    // Fläche: Qto-Fläche nach Klasse (bei Volumenbasis brutto die Bruttofläche) oder Revit
    const art = same(klasse, "IfcSlab") ? "Slab" : same(klasse, "IfcWall") ? "Wall"
      : same(klasse, "IfcCovering") ? "Cov" : "";
    const flaecheAus = (sp: string) => (art !== "" && e[sp] ? num(col(sp)) || 0 : 0);
    const nRev = num(col("Sp_FlRevit")) || 0;
    const nQto = brutto && art !== "" && e["Sp_FlGross" + art]
      ? flaecheAus("Sp_FlGross" + art) : flaecheAus("Sp_FlNet" + art);
    const flaeche = qto && nQto > 0 ? nQto : nRev > 0 ? nRev : nQto > 0 ? nQto : null;

    const haus = str(col("Sp_Haus"));
    const ebkpNr = str(col("Sp_eBKP_Nr"));
    const typ = str(col("Sp_TypName"));
    list.push({
      id: str(col("Sp_ID")), klasse, name: str(col("Sp_Name")), geschoss: str(col("Sp_Geschoss")),
      haus: haus === "" ? "nicht zugeordnet" : haus,
      ebkpNr: ebkpNr === "" ? "nicht zugeordnet" : ebkpNr,
      ebkpBez: ebkpNr === "" ? "nicht zugeordnet" : str(col("Sp_eBKP_Bez")),
      typ, typId: str(col("Sp_TypID")), katalogTyp: typ !== "" ? typ : "ohne Typ: " + klasse,
      volumen, quelleVolumen: quelle, ersatz, volRevit: r, qNet, qGross,
      abwRevitQto: r !== null && qNet !== null ? r / qNet - 1 : null,
      flaeche, flaecheQto: nQto > 0 ? nQto : null,
      dicke: maxNum(["Sp_WandBreite", "Sp_DickeDefault", "Sp_Dicke"]),
      bewehrung: num(col("Sp_Bewehrung")),
      lebensdauerModell: col("Sp_Lebensdauer"),
      lebensdauerC: anhangC(ebkpNr === "" ? "nicht zugeordnet" : ebkpNr, gruppen, s.amortVariante),
    });
  }
  return list;
}

/** Eine Gruppe aus SIA 2032 Anhang C. */
interface AnhangC {
  gruppe: string;        // eBKP-H-Gruppe, z.B. "C02.01"
  jahre: number | null;  // Amortisationszeit
}

function readAnhangC(t: Table): AnhangC[] {
  return t.rows.map((r) => ({
    gruppe: str(val(t, r, "eBKP-H Gruppe")), jahre: num(val(t, r, "Amortisationszeit (a)")),
  }));
}

/**
 * Lebensdauer nach SIA 2032 Anhang C für eine eBKP-H-Nummer, z.B. "C02.01.01".
 * Es gelten die Gruppen, die die Nummer genau treffen oder einschliessen ("C02" schliesst
 * "C02.01.01" ein), davon die längsten (genauesten). Trifft keine, gelten die Gruppen unter der
 * Nummer (Nummer "C02" -> Gruppen "C02.01", "C02.02" ...). Bei mehreren Gruppen entscheidet die
 * Annahme: kürzeste, längste oder Mittelwert.
 */
function anhangC(code: string, gruppen: AnhangC[], variante: string): number | null {
  const c = code.toLowerCase();
  const treffer = gruppen.filter((x) => x.gruppe !== ""
    && (c === x.gruppe.toLowerCase() || c.startsWith(x.gruppe.toLowerCase() + ".")));
  let sel: AnhangC[];
  if (treffer.length > 0) {
    const laengste = Math.max(...treffer.map((x) => x.gruppe.length));
    sel = treffer.filter((x) => x.gruppe.length === laengste);
  } else {
    sel = gruppen.filter((x) => x.gruppe.toLowerCase().startsWith(c)
      && code.length >= 3 && c !== "nicht zugeordnet");
  }
  const jahre = sel.map((x) => x.jahre).filter((y): y is number => y !== null);
  if (jahre.length === 0) return null;
  if (same(variante, "kürzeste")) return Math.min(...jahre);
  if (same(variante, "längste")) return Math.max(...jahre);
  return jahre.reduce((a, b) => a + b, 0) / jahre.length;
}

// -----------------------------------------------------------------------------
// 5.4 Schichten und Profile (Rohtabelle Bauteil_Material)
// -----------------------------------------------------------------------------

/** Eine Schicht, ein Profil oder das Material eines Bauteils. */
interface Part {
  elementId: string;
  el: Bauteil | undefined;  // das Bauteil (fehlt, wenn die Element-ID nicht in Elemente steht)
  nr: Cell;                 // Position im Schichtaufbau bzw. Profilset
  def: string;              // Materialdefinition-Klasse, z.B. IfcMaterialLayerSet
  komponente: string;       // "Schicht", "Profil" oder "Material"
  key: string;              // Katalog-Schlüssel "Bauteiltyp | Nr"
  dicke: number | null;     // Schichtdicke laut Modell (nur Schichten)
  profil: number | null;    // Profilfläche XDim × YDim (nur Profile)
  matName: string;          // Material laut Modell
}

/** Summen über alle Teile eines Bauteils (für die Anteile am Bauteilvolumen). */
interface Aufbau {
  teile: number;        // Zahl der Teile
  summeDicke: number;   // Summe der Schichtdicken
  summeProfil: number;  // Summe der Profilflächen
  mitProfil: number;    // Teile mit Profilfläche
}

function buildParts(inp: Input, elById: { [id: string]: Bauteil }): Part[] {
  // Materialname je Material-ID des Modells
  const matName: { [id: string]: string } = {};
  for (let i = 0; i < inp.materialCount; i++) {
    const id = str(spValue(inp.materialien, "Sp_M_ID", i));
    matName[id] = str(spValue(inp.materialien, "Sp_M_Name", i)).trim() || id;
  }
  // Profilfläche XDim × YDim je Profile-ID
  const pt = inp.profiles;
  const profilFlaeche: { [id: string]: number | null } = {};
  for (const r of pt.rows) {
    const x = num(val(pt, r, "ProfileDef.XDim [m]"));
    const y = num(val(pt, r, "ProfileDef.YDim [m]"));
    profilFlaeche[str(val(pt, r, "Profile-ID"))] = x !== null && y !== null ? x * y : null;
  }

  const bm = inp.bauteilMaterial;
  return bm.rows.map((r) => {
    const elementId = str(val(bm, r, "Element-ID"));
    const el = elById[elementId];
    const def = str(val(bm, r, "Materialdefinition-Klasse"));
    const schicht = same(def, "IfcMaterialLayerSet");
    const profil = same(def, "IfcMaterialProfileSet");
    const nr = val(bm, r, "Nr");
    return {
      elementId, el, nr, def,
      komponente: schicht ? "Schicht" : profil ? "Profil" : "Material",
      key: (el ? el.katalogTyp : "") + " | " + str(nr),
      dicke: schicht ? num(val(bm, r, "LayerThickness [m]")) || 0 : null,
      profil: profil ? profilFlaeche[str(val(bm, r, "Profile-ID"))] || null : null,
      matName: matName[str(val(bm, r, "Material-ID"))] || "",
    };
  });
}

function buildAufbau(parts: Part[]): { [elementId: string]: Aufbau } {
  const aufbau: { [elementId: string]: Aufbau } = {};
  for (const p of parts) {
    if (!aufbau[p.elementId]) {
      aufbau[p.elementId] = { teile: 0, summeDicke: 0, summeProfil: 0, mitProfil: 0 };
    }
    const a = aufbau[p.elementId];
    a.teile++;
    a.summeDicke += p.dicke || 0;
    if (p.profil !== null && p.profil > 0) {
      a.summeProfil += p.profil;
      a.mitProfil++;
    }
  }
  return aufbau;
}

// -----------------------------------------------------------------------------
// 5.5 Bauteilkatalog
// -----------------------------------------------------------------------------

/**
 * Bauteilkatalog: eine Zeile je Bauteiltyp × Position im Aufbau (Schlüssel "Typ | Nr"), mit den
 * Modellwerten des ersten Bauteils dieses Typs. Lebensdauer und Bewehrungsgehalt: ein Wert für
 * alle Bauteile oder "uneinheitlich". Vorkommen: das wievielte gleiche Material im Aufbau.
 */
function buildKatalog(parts: Part[]): { [key: string]: Row } {
  const katalog: { [key: string]: Row } = {};
  const werte: { [key: string]: { ld: string[]; bew: string[]; ldWert: Cell; bewWert: Cell } } = {};
  for (const p of parts) {
    const el = p.el;
    if (!katalog[p.key]) {
      katalog[p.key] = {
        "Schlüssel": p.key, "eBKP-H Nr": el ? el.ebkpNr : "",
        "eBKP-H Bezeichnung": el ? el.ebkpBez : "", "Bauteiltyp": el ? el.katalogTyp : "",
        "Nr": p.nr, "Komponente": p.komponente, "Im Modell": "Ja",
        "Material Modell": p.matName, "Schichtdicke Modell (m)": p.dicke === null ? "" : p.dicke,
        "Lebensdauer Anhang C (a)": el && el.lebensdauerC !== null ? el.lebensdauerC : "",
        "Typ-ID": el ? el.typId : "",
      };
      for (const feld of Object.keys(KB_EINGABEN)) katalog[p.key][feld] = "";
      werte[p.key] = { ld: [], bew: [], ldWert: "", bewWert: "" };
    }
    if (!el) continue;
    const w = werte[p.key];
    if (w.ld.indexOf(str(el.lebensdauerModell)) < 0) w.ld.push(str(el.lebensdauerModell));
    const b: Cell = el.bewehrung === null ? "" : el.bewehrung;
    if (w.bew.indexOf(str(b)) < 0) w.bew.push(str(b));
    w.ldWert = el.lebensdauerModell;
    w.bewWert = b;
  }
  const jeTyp: { [typ: string]: Row[] } = {};
  for (const key of Object.keys(katalog)) {
    const k = katalog[key];
    const w = werte[key];
    k["Lebensdauer Modell (a)"] = w.ld.length > 1 ? "uneinheitlich" : w.ldWert;
    k["Bewehrungsgehalt Modell (kg/m3)"] = w.bew.length > 1 ? "uneinheitlich" : w.bewWert;
    const typ = str(k["Bauteiltyp"]);
    (jeTyp[typ] = jeTyp[typ] || []).push(k);
  }
  for (const typ of Object.keys(jeTyp)) {
    const zeilen = jeTyp[typ].sort((a, b) => (num(a["Nr"]) || 0) - (num(b["Nr"]) || 0));
    for (const k of zeilen) {
      const gleiche = zeilen.filter((z) => same(z["Material Modell"], k["Material Modell"]));
      k["Vorkommen"] = `${gleiche.indexOf(k) + 1} von ${gleiche.length}`;
    }
  }
  return katalog;
}

/**
 * Eingaben in den Bauteilkatalog setzen: zuerst die bisherigen dieser Mappe, dann die eines
 * früheren Standes. Der Typ wird über den Namen gefunden, sonst über die Typ-ID aus Revit; die
 * Schicht über ihr Material und das Vorkommen, nicht über die Nummer. So landet eine Eingabe nie
 * auf einer anderen Schicht, wenn im Modell eine Schicht dazukommt oder wegfällt.
 */
function setzeKatalogEingaben(katalog: { [key: string]: Row }, inp: Input, offen: Annahme[]) {
  const zeilen = Object.keys(katalog).map((key) => katalog[key]);
  // Eingaben dieser Mappe. Zahl der Bauteile: wie in der Liste, mit "ja" bestätigt die heutige
  const eintraege = inp.katalog ? eingabenAus(tableRows(inp.katalog), "Bauteilkatalog") : [];
  const ausMappe = eintraege.length;
  for (const x of eintraege) {
    const alt = inp.liste.filter((y) => y.aktiv && !y.ja && key(y) === key(x))[0];
    if (alt) x.bauteile = alt.bauteile;
  }
  inp.liste.filter((x) => x.bereich === "Bauteilkatalog" && x.offen)
    .forEach((x) => eintraege.push(x));

  eintraege.forEach((x, i) => {
    // Typ
    const nachName = zeilen.filter((k) => same(k["Bauteiltyp"], x.bezeichnung));
    const nachId = x.typId === "" ? [] : zeilen.filter((k) => str(k["Typ-ID"]) === x.typId);
    const typ = nachName.length ? nachName : nachId;
    const umbenannt = nachName.length === 0 && nachId.length > 0;
    // Schicht: gleiches Material, gleiches Vorkommen
    const gleiche = typ.filter((k) => same(k["Material Modell"], x.schicht))
      .sort((a, b) => (num(a["Nr"]) || 0) - (num(b["Nr"]) || 0));
    const vk = x.vorkommen.split(" von ").map((n) => Number(n));
    const eindeutig = vk.length === 2 && vk[1] === gleiche.length;
    if (!(x.feld in KB_EINGABEN) || typ.length === 0) {
      x.status = "nicht gefunden: Bauteiltyp anpassen und mit ja bestätigen";
    } else if (gleiche.length === 0) {
      x.status = "nicht gefunden: Schicht anpassen und mit ja bestätigen";
    } else if (!eindeutig && !x.ja) {
      x.status = `prüfen: Material kommt jetzt ${gleiche.length}-mal vor, vorher ${vk[1] || 1}-mal`;
    } else {
      const k = gleiche[Math.min(gleiche.length, Math.max(1, vk[0] || 1)) - 1];
      setzeEingabe(x, k, k[KB_EINGABEN[x.feld]], undefined);
      if (x.status === UEBERNOMMEN) {
        k["Hinweis " + x.feld] = (i < ausMappe ? "" : " (neu übernommen)")
          + (umbenannt ? ` (Typ hiess ${x.bezeichnung})` : "");
        k["Bauteile " + x.feld] = x.ja ? "" : x.bauteile;
      }
    }
    if (i < ausMappe && x.status !== UEBERNOMMEN) offen.push(x);
  });
}

// -----------------------------------------------------------------------------
// 5.5b Liste der Eingaben: sichern und übernehmen
// -----------------------------------------------------------------------------

// Status einer Eingabe. Aktive Zeilen beginnen mit "aktiv", danach zählen sie die Formeln der Mappe.
const UEBERNOMMEN = "übernommen";
const UNNOETIG = "nicht mehr nötig: Modell liefert den Wert";
const ENTFERNT = "entfernt: Feld wurde geleert, mit ja wieder einsetzen";

/** Eine Eingabe als Zeile der Liste T_Eingaben. */
interface Annahme {
  bereich: string;      // "Projekt", "Materialliste" oder "Bauteilkatalog"
  blatt: string;
  bezeichnung: string;  // Feldname, Material oder Bauteiltyp
  schicht: string;      // Material der Schicht laut Modell (Bauteilkatalog)
  feld: string;         // Eingabespalte
  modellwert: Cell;     // Modellwert bzw. Standard, als die Eingabe gemacht wurde
  eingabe: Cell;
  modell: string;       // IFC-Datei
  schluessel: string;   // Projekt: Name der Zelle; Bauteilkatalog: "Typ | Nr" (zur Information)
  typId: string;
  nr: Cell;
  vorkommen: string;
  bauteile: Cell;       // Zahl der Bauteile, für die die Eingabe gemacht wurde (Bauteilkatalog)
  ja: boolean;          // von Hand bestätigt
  aktiv: boolean;       // war beim letzten Lauf in dieser Mappe aktiv
  offen: boolean;       // noch einzusetzen (aus einer anderen Mappe oder bestätigt)
  status: string;
}

function annahme(bereich: string, bezeichnung: string, schicht: string, feld: string,
  modellwert: Cell, eingabe: Cell, modell: string, status: string): Annahme {
  return {
    bereich, blatt: bereich, bezeichnung, schicht, feld, modellwert, eingabe, modell,
    schluessel: "", typId: "", nr: "", vorkommen: "", bauteile: "", ja: false, aktiv: false,
    offen: false, status,
  };
}

function listenZeile(x: Annahme, mappe: string): Cell[] {
  return [x.nr, x.bereich, x.bezeichnung, x.schicht, x.feld, x.modellwert, x.eingabe, "", x.status,
    x.schluessel, x.blatt, x.modell, x.typId, x.vorkommen, x.bauteile, mappe];
}

/** Kennzeichen einer Eingabe: gleiches Feld am gleichen Ort. */
function key(x: Annahme): string {
  return [x.bereich, x.bezeichnung, x.schicht, x.feld, x.bereich === "Projekt" ? x.schluessel : "",
    x.vorkommen].join("|").toLowerCase();
}

/** Gleicher Wert? Zahlen mit Rundungstoleranz, auch wenn eine davon als Text vorliegt. */
function gleich(a: Cell | undefined, b: Cell | undefined): boolean {
  const x = numText(a);
  const y = numText(b);
  if (x !== null && y !== null) return Math.abs(x - y) <= 1e-6 * Math.max(1, Math.abs(x));
  return same(str(a).trim(), str(b).trim());
}

function zeige(v: Cell): string {
  return str(v) === "" ? "leer" : typeof v === "number" ? String(Number(v.toPrecision(6))) : str(v);
}

/**
 * Eine Eingabe in die Zeile ziel setzen, wenn der Modellwert noch derselbe ist (oder mit "ja"
 * bestätigt). Setzt x.status. vergleich: Modellwert, mit dem die Eingabe übereinstimmen könnte.
 */
function setzeEingabe(x: Annahme, ziel: Row, modellwert: Cell, vergleich: Cell | undefined) {
  const v = vergleich === undefined ? modellwert : vergleich;
  if (str(v) !== "" && gleich(x.eingabe, v)) {
    x.status = UNNOETIG;
  } else if (str(ziel[x.feld]) !== "" && !gleich(ziel[x.feld], x.eingabe)) {
    x.status = `nicht übernommen: hier steht schon ${zeige(ziel[x.feld])}`;
  } else if (!x.ja && !gleich(x.modellwert, modellwert)) {
    x.status = `prüfen: Modellwert jetzt ${zeige(modellwert)}`;
  } else {
    ziel[x.feld] = x.eingabe;
    if (x.offen) ziel["Hinweis " + x.feld] = " (neu übernommen)";
    x.status = UEBERNOMMEN;
  }
}

/**
 * Alle Eingaben in den Zeilen der Materialliste oder des Bauteilkatalogs, dazu selbst ergänzte
 * Materialien. Gilt eine Eingabe für mehr oder weniger Bauteile als früher (z.B. weil eine Wand den
 * Typ gewechselt hat), steht das im Status.
 */
function eingabenAus(rows: Row[], bereich: string): Annahme[] {
  const material = bereich === "Materialliste";
  const felder = material ? ML_EINGABEN : KB_EINGABEN;
  const list: Annahme[] = [];
  for (const r of rows) {
    const name = str(r[material ? "Material" : "Bauteiltyp"]);
    const status = (feld: string) => "aktiv" + str(r["Hinweis " + feld]);
    if (material && r["Herkunft"] === "Benutzer") {
      list.push(annahme(bereich, name, "", "Eigenes Material", "", str(r["Materialklasse"]), "",
        status("Eigenes Material")));
    }
    for (const feld of Object.keys(felder)) {
      if (str(r[feld]) === "") continue;
      const m = felder[feld];
      const x = annahme(bereich, name, material ? "" : str(r["Material Modell"]), feld,
        m === "" ? "" : r[m], r[feld], "", status(feld));
      if (!material) {
        x.schluessel = str(r["Schlüssel"]);
        x.typId = str(r["Typ-ID"]);
        x.nr = r["Nr"];
        x.vorkommen = str(r["Vorkommen"]);
        const heute = num(r["Anzahl Bauteile"]);
        const frueher = num(r["Bauteile " + feld]);
        x.bauteile = frueher !== null ? frueher : r["Anzahl Bauteile"];
        if (heute !== null && frueher !== null && heute !== frueher) {
          x.status += `: gilt jetzt für ${heute} statt ${frueher} Bauteile, mit ja bestätigen`;
        }
      }
      list.push(x);
    }
  }
  return list;
}

/** Zeilen der Liste melden, deren Eingabe seit dem letzten Lauf von Hand geleert wurde. */
function meldeEntfernte(inp: Input) {
  const da: { [key: string]: boolean } = {};
  const alt = (inp.materialliste ? eingabenAus(tableRows(inp.materialliste), "Materialliste") : [])
    .concat(inp.katalog ? eingabenAus(tableRows(inp.katalog), "Bauteilkatalog") : []);
  for (const x of alt) da[key(x)] = true;
  for (const x of inp.liste) {
    if (x.aktiv && x.bereich !== "Projekt" && !da[key(x)]) x.status = ENTFERNT;
  }
}

/** Zeilen ohne aktive Eingabe: zu prüfen, nicht gefunden, entfernt ... Je Eingabe die neueste. */
function offeneZeilen(list: Annahme[], aktiv: Annahme[]): Annahme[] {
  const gueltig: { [key: string]: Annahme } = {};
  for (const x of aktiv) gueltig[key(x)] = x;
  const letzte: { [key: string]: number } = {};
  list.forEach((x, i) => { if (!/^(aktiv|übernommen)/.test(x.status)) letzte[key(x)] = i; });
  return list.filter((x, i) => {
    const a = gueltig[key(x)];
    return letzte[key(x)] === i
      && (!a || (/^nicht übernommen/.test(x.status) && !gleich(a.eingabe, x.eingabe)));
  });
}

// -----------------------------------------------------------------------------
// 5.6 Masterliste
// -----------------------------------------------------------------------------

/** Menge eines Teils. */
interface Menge {
  dicke: number | null;    // verwendete Schichtdicke (Eingabe im Katalog oder Modell)
  flaeche: number | null;  // Schichtfläche
  methode: string;         // wie der Anteil am Bauteilvolumen bestimmt wurde
  anteil: number;          // Anteil am Bauteilvolumen
  volumen: number | null;  // Volumen des Materials
}

/**
 * Masterliste: je Teil (Schicht, Profil, Material) eine Hauptzeile, dazu bei bewehrbaren Schichten
 * eine Zeile Bewehrung, bei Schichten mit Holzständern eine Zeile Holzständer und je geschaltem
 * Bauteil eine Zeile Schalung.
 * Wirkung = Masse × Faktor (bei Faktoren je m2: Schichtfläche × Faktor).
 */
function buildMasterliste(
  s: Settings, parts: Part[], aufbau: { [elementId: string]: Aufbau }, materials: Material[],
  elNr: { [id: string]: number }, katalog: { [key: string]: Row },
): Row[] {
  const byName: { [nameLower: string]: Material } = {};
  for (const m of materials) byName[m.name.toLowerCase()] = m;
  // Armierungsstahl, Holz der Holzständer und Schalungsplatte laut Annahmen: das Material des
  // Modells mit dieser KBOB-Bezeichnung, sonst das Material mit diesem Namen (von buildMaterials
  // ergänzt)
  const ausAnnahmen = (kbobName: string) => (kbobName === "" ? undefined
    : materials.find((m) => m.imModell && same(m.kbobNameModell, kbobName))
      || byName[kbobName.toLowerCase()]);
  const rebar = ausAnnahmen(s.bewStahl);
  const holz = ausAnnahmen(s.holzMaterial);
  const schalung = same(s.schalungAktiv, "Ja") ? ausAnnahmen(s.schalungMaterial) : undefined;
  const geschalt: { [id: string]: boolean } = {};  // Schalung nur einmal je Bauteil
  const bewehrungAktiv = same(s.bewAktiv, "Ja");

  const rows: Row[] = [];
  for (const p of parts) {
    const el = p.el;
    const k = katalog[p.key];
    const hints: string[] = [];

    // a) Material: eine Wahl im Bauteilkatalog ersetzt das Material des Modells
    let mat: Material | undefined = byName[p.matName.toLowerCase()];
    let quelleMat = "Modell";
    const wahl = str(k["Material (Wahl)"]);
    if (wahl !== "") {
      if (byName[wahl.toLowerCase()]) {
        mat = byName[wahl.toLowerCase()];
        quelleMat = "Katalog";
      } else hints.push("Katalog-Material nicht in Materialliste");
    }

    // b) Menge: Schichtfläche, Dicke, Anteil am Bauteilvolumen, Volumen
    const m = mengeDesTeils(p, aufbau[p.elementId], num(k["Schichtdicke Eingabe (m)"]));

    // c) Lebensdauer: Eingabe im Katalog > Modell > Anhang C (wenn in den Annahmen gewählt)
    const ld = lebensdauer(num(k["Lebensdauer Eingabe (a)"]), el, s);
    const ldJahre = num(ld.wert);

    // d) Anteil der Holzständer an dieser Schicht (Eingabe im Bauteilkatalog)
    const anteilHolz = holzAnteil(k);
    if (anteilHolz === null) hints.push("Holzständeranteil ungültig (0 bis 100 %)");
    const h = anteilHolz || 0;
    if (h > 0 && mat) mat.holzstaender = true;  // Spalte Holzständer der Materialliste

    // Eine Zeile der Masterliste. Hauptzeile: Komponente des Teils (Schicht, Profil, Material).
    const zeile = (komponente: string, material: Material | undefined, volumen: number | null,
      masse: number | null, dichte: Cell, flaeche: number | null, hinweis: string): Row => {
      const haupt = komponente === p.komponente;
      // Wirkung = Basis × Faktor; Basis = Masse, bei Faktoren je m2 die Schichtfläche
      const basis = material && material.faktorJe === "m2" ? flaeche : masse;
      const wirkung = (faktor: number | null): Cell => (basis === null || !material ? ""
        : basis * (faktor === null ? 0 : faktor));
      const thg = wirkung(material ? material.thg : null);
      return {
        "GlobalId": p.elementId, "Bauteil-Nr": elNr[p.elementId] || "",
        "Klasse": el ? el.klasse : "", "Name": el ? el.name : "", "Geschoss": el ? el.geschoss : "",
        "Haus": el ? el.haus : "", "eBKP-H Nr": el ? el.ebkpNr : "",
        "eBKP-H Bezeichnung": el ? el.ebkpBez : "", "Bauteiltyp": el ? el.katalogTyp : "",
        "Katalog-Schlüssel": p.key, "Nr": p.nr, "Komponente": komponente,
        "Material Modell": haupt ? p.matName : "",
        "Material": material ? material.name : p.matName,
        "Material-Nr": material ? material.nr : "",
        "Quelle Material": haupt ? quelleMat : "Annahmen",
        "Bewehrbar": haupt && material && material.bewehrbar ? "Ja" : "Nein",
        "Materialdefinition": p.def,
        "Schichtdicke Modell (m)": haupt && p.dicke !== null ? p.dicke : "",
        "Schichtdicke (m)": haupt && m.dicke !== null ? m.dicke : "",
        "Anteilsmethode": haupt ? m.methode : "", "Volumenanteil": haupt ? m.anteil : "",
        "Volumen Bauteil (m3)": el && el.volumen !== null ? el.volumen : "",
        "Quelle Volumen": el ? el.quelleVolumen : "fehlt",
        "Fläche Bauteil (m2)": el && el.flaeche !== null ? el.flaeche : "",
        "Schichtfläche (m2)": haupt && m.flaeche !== null ? m.flaeche : "",
        "Volumen Material (m3)": volumen === null ? "" : volumen,
        "Mengenbezug": material ? material.mengenbezug : "",
        "Dichte (kg/m3)": dichte,
        "Flächengewicht (kg/m2)": material && material.mengenbezug === "Fläche"
          && material.flaechengewicht !== null ? material.flaechengewicht : "",
        "Masse (kg)": masse === null ? "" : masse,
        "Faktoren je": material ? material.faktorJe : "",
        "THG-Faktor (kg CO2e/kg)": material && material.thg !== null ? material.thg : "",
        "UBP-Faktor (UBP/kg)": material && material.ubp !== null ? material.ubp : "",
        "PEnr-Faktor (kWh/kg)": material && material.pe !== null ? material.pe : "",
        "C biogen-Faktor (kg C/kg)": !material ? "" : komponente === "Schalung" ? 0 : material.c,
        "THG (kg CO2e)": thg,
        "UBP": wirkung(material ? material.ubp : null),
        "PEnr (kWh)": wirkung(material ? material.pe : null),
        "C biogen (kg C)": komponente === "Schalung" ? 0 : wirkung(material ? material.c : null),
        "Lebensdauer (a)": ld.wert, "Quelle Lebensdauer": ld.quelle,
        "THG pro Jahr (kg CO2e/a)": ldJahre !== null && ldJahre > 0 && typeof thg === "number"
          ? thg / ldJahre : "",
        "Prüfhinweis": hinweis,
      };
    };

    // e) Hauptzeile. Masse = Volumen × Rohdichte; bei Flächenmaterial (z.B. Abdichtungsbahn)
    //    Schichtfläche × Flächengewicht, die Dicke spielt dann keine Rolle.
    const flaechenMaterial = !!mat && mat.mengenbezug === "Fläche";
    const dichte = mat && mat.bilanzrelevant && !flaechenMaterial && mat.dichte !== null
      && mat.dichte > 0 ? mat.dichte : null;
    const fg = mat && mat.bilanzrelevant && flaechenMaterial && mat.flaechengewicht !== null
      ? mat.flaechengewicht : null;
    const volHaupt = m.volumen === null ? null : m.volumen * (1 - h);  // ohne Holzständer
    const flHaupt = m.flaeche === null ? null : m.flaeche * (1 - h);   // ebenso die Fläche
    const masse = flaechenMaterial
      ? (flHaupt === null || fg === null ? null : flHaupt * fg)
      : (volHaupt === null || dichte === null ? null : volHaupt * dichte);
    if (!mat) hints.push("Material nicht in Materialliste");
    else if (["OK", "Nicht bilanzrelevant", "Faktor prüfen"].indexOf(mat.status) >= 0) {
      if (flaechenMaterial && m.flaeche === null) hints.push("Keine Fläche");
      else if (!flaechenMaterial && m.volumen === null) hints.push("Kein Volumen");
      else if (!flaechenMaterial && m.dicke === 0 && mat.status !== "Nicht bilanzrelevant") {
        hints.push("Schichtdicke 0");
      } else if (m.methode === "gleichmässig") hints.push("Anteil geschätzt (gleichmässig)");
    } else hints.push(mat.status);
    if (m.methode === "100 %" && aufbau[p.elementId].teile > 1) {
      hints.push("Mehrere Materialien zu je 100 %");
    }
    if (!el) hints.push("Bauteil nicht in Elemente");
    const bewehrbar = !!mat && mat.bewehrbar && bewehrungAktiv;
    // Bewehrungsgehalt: Eingabe im Katalog > Modell
    const bewEingabe = num(k["Bewehrungsgehalt Eingabe (kg/m3)"]);
    const bewehrung = bewEingabe !== null ? bewEingabe : el ? el.bewehrung : null;
    if (bewehrbar && el && bewehrung === null) hints.push("Bewehrungsgehalt fehlt");
    rows.push(zeile(p.komponente, mat, volHaupt, masse, dichte === null ? "" : dichte, flHaupt,
      hints.length ? hints.join("; ") : "OK"));

    // f) Bewehrung: Bewehrungsgehalt (kg/m3) × Volumen der Schicht, mit dem Armierungsstahl
    if (bewehrbar && m.volumen !== null && el && bewehrung !== null && bewehrung > 0) {
      rows.push(zeile("Bewehrung", rebar, null, bewehrung * m.volumen, "", null,
        rebar && rebar.thg !== null ? "OK" : "Armierungsstahl ohne Kennwerte"));
    }

    // g) Holzständer: der Anteil h der Schicht als Holz
    if (h > 0 && m.volumen !== null) {
      const volHolz = m.volumen * h;
      const dHolz = holz && holz.dichte !== null ? holz.dichte : null;
      rows.push(zeile("Holzständer", holz, volHolz, dHolz === null ? null : volHolz * dHolz,
        dHolz === null ? "" : dHolz, null, dHolz === null ? "Holz ohne Dichte" : "OK"));
    }

    // h) Schalung: einmal je Bauteil, bei der ersten Betonschicht. Volumen leer und Kohlenstoff 0,
    //    weil die Platten nicht im Gebäude bleiben.
    const seiten = schalungsSeiten(el, s);
    if (schalung && el && seiten > 0 && mat && mat.bewehrbar && !geschalt[el.id]) {
      geschalt[el.id] = true;
      const volPlatte = el.flaeche !== null && s.schalungNutzungen > 0
        ? el.flaeche * seiten * s.schalungDicke / s.schalungNutzungen : null;
      const dPlatte = schalung.dichte;
      rows.push(zeile("Schalung", schalung, null,
        volPlatte === null || dPlatte === null ? null : volPlatte * dPlatte,
        dPlatte === null ? "" : dPlatte, null,
        volPlatte === null ? "Keine Fläche"
          : dPlatte === null || schalung.thg === null ? "Schalung ohne Kennwerte" : "OK"));
    }
  }
  const gezaehlt: { [bauteilMaterial: string]: boolean } = {};
  rows.forEach((r, i) => {
    r["Zeile"] = i + 1;
    const key = str(r["GlobalId"]) + "|" + str(r["Material"]);
    r["Anzahl Bauteile"] = gezaehlt[key] ? 0 : 1;
    gezaehlt[key] = true;
  });
  return rows;
}

/**
 * Menge eines Teils.
 * Schicht: Schichtfläche = Bauteilvolumen ÷ Summe der Schichtdicken (Öffnungen sind im Volumen
 * abgezogen), ohne Volumen die Bauteilfläche. Volumen = Schichtfläche × Dicke; Dicke = Eingabe im
 * Katalog, sonst Modell. Ohne Eingabe ist das Bauteilvolumen × Dicke ÷ Summe der Dicken.
 * Profil: Anteil nach Profilfläche, ohne Profilflächen gleichmässig. Sonst 100 %.
 */
function mengeDesTeils(p: Part, a: Aufbau, dickeEingabe: number | null): Menge {
  const el = p.el;
  const volBauteil = el ? el.volumen : null;
  if (p.dicke !== null) {
    const dicke = dickeEingabe !== null ? dickeEingabe : p.dicke;
    const flaeche = volBauteil !== null && a.summeDicke > 0 ? volBauteil / a.summeDicke
      : el && el.flaeche !== null ? el.flaeche : null;
    return {
      dicke, flaeche,
      methode: (dickeEingabe !== null ? "Schichtdicke (Katalog)" : "Schichtdicke")
        + (volBauteil === null && flaeche !== null ? ", Bauteilfläche" : ""),
      anteil: volBauteil !== null && volBauteil > 0 && flaeche !== null
        ? flaeche * dicke / volBauteil : a.summeDicke > 0 ? dicke / a.summeDicke : 0,
      volumen: flaeche === null ? null : flaeche * dicke,
    };
  }
  let methode = "100 %";
  let anteil = 1;
  if (same(p.def, "IfcMaterialProfileSet") && a.teile > 1) {
    if (a.mitProfil === a.teile && a.summeProfil > 0) {
      methode = "Profilfläche";
      anteil = (p.profil || 0) / a.summeProfil;
    } else {
      methode = "gleichmässig";
      anteil = 1 / a.teile;
    }
  }
  return {
    dicke: null,
    flaeche: el && el.flaeche !== null && a.teile === 1 ? el.flaeche : null,  // nur ein Material
    methode, anteil,
    volumen: volBauteil === null ? null : volBauteil * anteil,
  };
}

/** Lebensdauer eines Teils: Eingabe im Katalog > Modell > Anhang C (wenn gewählt). */
function lebensdauer(eingabe: number | null, el: Bauteil | undefined, s: Settings) {
  if (eingabe !== null) return { wert: eingabe as Cell, quelle: "Katalog" };
  if (el && str(el.lebensdauerModell) !== "") {
    return { wert: el.lebensdauerModell, quelle: "Modell" };
  }
  if (el && anhangCGewaehlt(s) && el.lebensdauerC !== null) {
    return { wert: el.lebensdauerC as Cell, quelle: "Anhang C" };
  }
  return { wert: "" as Cell, quelle: "fehlt" };
}

/** Sollen fehlende Lebensdauern aus SIA 2032 Anhang C ergänzt werden? (Annahmen) */
function anhangCGewaehlt(s: Settings): boolean {
  return contains(s.lebensdauerQuelle, "Anhang C");
}

/** Holzständeranteil einer Katalogzeile (0 bis 1). Leer = 0; null = ungültige Eingabe. */
function holzAnteil(k: Row): number | null {
  const eingabe = k["Holzständeranteil Eingabe (%)"];
  if (str(eingabe) === "") return 0;
  const h = num(eingabe);
  return h !== null && h >= 0 && h <= 1 ? h : null;
}

/** Geschalte Seiten: Betonwand 2, Betondecke 1, sonst 0 (Bodenplatte, vorfabrizierter Typ ...). */
function schalungsSeiten(el: Bauteil | undefined, s: Settings): number {
  if (!el || (s.schalungKennung !== "" && contains(el.katalogTyp, s.schalungKennung))) return 0;
  const gruppe = (g: string) => same(el.ebkpNr, "nicht zugeordnet")
    || el.ebkpNr.toUpperCase().startsWith(g);
  if (/^IfcWall/i.test(el.klasse)) return gruppe("C02") ? 2 : 0;
  return same(el.klasse, "IfcSlab") && gruppe("C04") ? 1 : 0;
}

/** Hauptzeile eines Teils? (nicht Bewehrung, Holzständer oder Schalung) */
function isHauptzeile(r: Row): boolean {
  return ["Bewehrung", "Holzständer", "Schalung"].indexOf(str(r["Komponente"])) < 0;
}

// -----------------------------------------------------------------------------
// 5.7 Summen aus der Masterliste
// -----------------------------------------------------------------------------

/** Bauteilkatalog mit den Summen seiner Teile, sortiert nach eBKP-H, Typ und Nr. */
function katalogRows(katalog: { [key: string]: Row }, master: Row[], s: Settings): Row[] {
  // Summen je Schlüssel über die Hauptzeilen
  interface Summe {
    bauteile: { [id: string]: boolean };
    volumen: number;
    bewehrbar: boolean;
    material: Cell;       // verwendetes Material (der letzten Zeile)
    dicke: Cell;          // verwendete Schichtdicke (der letzten Zeile)
  }
  const sum: { [key: string]: Summe } = {};
  for (const r of master) {
    if (!isHauptzeile(r)) continue;
    const key = str(r["Katalog-Schlüssel"]);
    if (!sum[key]) {
      sum[key] = {
        bauteile: {}, volumen: 0, bewehrbar: false, material: "", dicke: "",
      };
    }
    const x = sum[key];
    const id = str(r["GlobalId"]);
    x.bauteile[id] = true;
    x.volumen += num(r["Volumen Material (m3)"]) || 0;
    if (r["Bewehrbar"] === "Ja") x.bewehrbar = true;
    x.material = r["Material"];
    x.dicke = r["Schichtdicke (m)"];
  }

  const keys = Object.keys(katalog).sort((a, b) => {
    const ka = katalog[a], kb = katalog[b];
    return str(ka["eBKP-H Nr"]).localeCompare(str(kb["eBKP-H Nr"]))
      || str(ka["Bauteiltyp"]).localeCompare(str(kb["Bauteiltyp"]))
      || (num(ka["Nr"]) || 0) - (num(kb["Nr"]) || 0);
  });
  const rows = keys.map((key) => {
    const k = katalog[key];
    const x = sum[key];
    const ldModell = k["Lebensdauer Modell (a)"];
    // verwendete Lebensdauer wie in der Masterliste: Eingabe > Modell > Anhang C
    const ldEingabe = num(k["Lebensdauer Eingabe (a)"]);
    const ld: Cell = ldEingabe !== null ? ldEingabe
      : ldModell === "uneinheitlich" ? "je Bauteil"
      : str(ldModell) !== "" ? ldModell
      : anhangCGewaehlt(s) ? k["Lebensdauer Anhang C (a)"] : "";
    // Bewehrungsgehalt ebenso, nur bei bewehrbarem Material: Eingabe > Modell
    const bewModell = k["Bewehrungsgehalt Modell (kg/m3)"];
    const bewEingabe = num(k["Bewehrungsgehalt Eingabe (kg/m3)"]);
    const bew: Cell = !x.bewehrbar ? "" : bewEingabe !== null ? bewEingabe
      : bewModell === "uneinheitlich" ? "je Bauteil" : bewModell;
    return merge(k, {
      "Bewehrungsgehalt (kg/m3)": bew,
      "Holzständeranteil (%)": holzAnteil(k) || 0,
      "Anzahl Bauteile": Object.keys(x.bauteile).length, "Material": x.material,
      "Schichtdicke (m)": x.dicke, "Lebensdauer (a)": ld,
      "Volumen Material (m3)": x.volumen,
    });
  });

  return rows;
}

/** Bauteile: Grössen, Prüfhinweise und Summen der Masterliste je Bauteil. */
function bauteileRows(
  elements: Bauteil[], elNr: { [id: string]: number }, aufbau: { [elementId: string]: Aufbau },
  master: Row[], s: Settings,
): Row[] {
  // Summen je Bauteil
  interface Summe {
    anteil: number; bewehrbar: number; hinweise: number;  // über die Hauptzeilen
    ohneBewehrung: number;  // bewehrbare Zeilen ohne Bewehrungsgehalt
    masse: number; thg: number; ubp: number; pe: number; c: number; thgJahr: number;
  }
  const leer = (): Summe => ({
    anteil: 0, bewehrbar: 0, hinweise: 0, ohneBewehrung: 0, masse: 0, thg: 0, ubp: 0, pe: 0, c: 0, thgJahr: 0,
  });
  const sum: { [id: string]: Summe } = {};
  for (const r of master) {
    const id = str(r["GlobalId"]);
    if (!sum[id]) sum[id] = leer();
    const x = sum[id];
    if (isHauptzeile(r)) {
      x.anteil += num(r["Volumenanteil"]) || 0;
      if (r["Bewehrbar"] === "Ja") x.bewehrbar++;
      if (r["Prüfhinweis"] !== "OK") x.hinweise++;
      if (contains(r["Prüfhinweis"], "Bewehrungsgehalt fehlt")) x.ohneBewehrung++;
    }
    if (r["Komponente"] !== "Schalung") x.masse += num(r["Masse (kg)"]) || 0;
    x.thg += num(r["THG (kg CO2e)"]) || 0;
    x.ubp += num(r["UBP"]) || 0;
    x.pe += num(r["PEnr (kWh)"]) || 0;
    x.c += num(r["C biogen (kg C)"]) || 0;
    x.thgJahr += num(r["THG pro Jahr (kg CO2e/a)"]) || 0;
  }

  const pct = (x: number) => (x * 100).toFixed(1) + "%";
  const o = (x: number | null): Cell => (x === null ? "" : x);
  return elements.map((el) => {
    const a = aufbau[el.id] || { teile: 0, summeDicke: 0, summeProfil: 0, mitProfil: 0 };
    const x = sum[el.id] || leer();
    // Vergleiche: Summe der Schichtdicken mit der Bauteildicke, Volumen ÷ Dicke mit der Qto-Fläche
    const summeDicke = a.summeDicke > 0 ? a.summeDicke : null;
    const abwDicke = el.dicke !== null && summeDicke !== null ? summeDicke - el.dicke : null;
    const dk = el.dicke !== null ? el.dicke : summeDicke !== null ? summeDicke : 0;
    const flVD = el.flaecheQto !== null && dk > 0 && el.volumen !== null && el.volumen > 0
      ? el.volumen / dk : null;
    const abwFl = el.flaecheQto !== null && flVD !== null ? flVD / el.flaecheQto - 1 : null;
    // Prüfhinweise
    const h: string[] = [];
    if (el.quelleVolumen === "fehlt") h.push("Kein Volumen");
    if (el.ersatz) h.push("Ersatzquelle Volumen: " + el.quelleVolumen);
    if (el.abwRevitQto !== null && Math.abs(el.abwRevitQto) > s.tolVol) {
      h.push("Volumenabweichung Revit/Qto " + pct(el.abwRevitQto));
    }
    if (abwDicke !== null && Math.abs(abwDicke) > s.tolDicke) {
      h.push("Schichtdicken weichen ab (" + (abwDicke * 1000).toFixed(0) + " mm)");
    }
    if (abwFl !== null && Math.abs(abwFl) > s.tolFlaeche) {
      h.push("Fläche Qto weicht von Volumen/Dicke ab " + pct(abwFl));
    }
    if (a.teile === 0) h.push("Keine Materialzuordnung");
    else if (Math.abs(x.anteil - 1) > 0.001) h.push("Volumenanteile ungleich 100%");
    if (el.haus === "nicht zugeordnet") h.push("Haus nicht zugeordnet");
    if (el.ebkpNr === "nicht zugeordnet") h.push("eBKP-H nicht zugeordnet");
    if (x.ohneBewehrung > 0) h.push("Bewehrungsgehalt fehlt");
    if (x.hinweise > 0) h.push("Material: siehe Masterliste");
    return {
      "GlobalId": el.id, "Klasse": el.klasse, "Name": el.name, "Geschoss": el.geschoss,
      "Haus": el.haus, "eBKP-H Nr": el.ebkpNr, "eBKP-H Bezeichnung": el.ebkpBez,
      "Prüfhinweis": h.length ? h.join("; ") : "OK", "Bauteil-Nr": elNr[el.id] || "",
      "Bauteiltyp": el.typ, "Volumen Revit (m3)": o(el.volRevit), "Volumen Qto (m3)": o(el.qNet),
      "Volumen Qto brutto (m3)": o(el.qGross), "Volumen verwendet (m3)": o(el.volumen),
      "Quelle Volumen": el.quelleVolumen, "Ersatzquelle verwendet": el.ersatz ? "Ja" : "Nein",
      "Abweichung Revit zu Qto": o(el.abwRevitQto), "Fläche (m2)": o(el.flaeche),
      "Fläche Qto (m2)": o(el.flaecheQto), "Fläche Volumen/Dicke (m2)": o(flVD),
      "Abweichung Fläche": o(abwFl), "Bauteildicke Modell (m)": o(el.dicke),
      "Summe Schichtdicke (m)": o(summeDicke), "Abweichung Dicke (m)": o(abwDicke),
      "Bewehrungsgehalt (kg/m3)": o(el.bewehrung), "Lebensdauer Modell (a)": el.lebensdauerModell,
      "Lebensdauer Anhang C (a)": o(el.lebensdauerC), "Anzahl Materialzeilen": a.teile,
      "Summe Volumenanteile": x.anteil, "Bewehrbare Zeilen": x.bewehrbar, "Masse (kg)": x.masse,
      "THG (kg CO2e)": x.thg, "UBP": x.ubp, "PEnr (kWh)": x.pe, "C biogen (kg C)": x.c,
      "THG pro Jahr (kg CO2e/a)": x.thgJahr,
    };
  });
}

/** Materialliste mit der Zahl der Zeilen und dem Volumen je Material in der Masterliste. */
function materiallisteRows(materials: Material[], master: Row[]): Row[] {
  const zeilen: { [nr: string]: number } = {};
  const volumen: { [nr: string]: number } = {};
  for (const r of master) {
    const nr = str(r["Material-Nr"]);
    if (nr === "") continue;
    zeilen[nr] = (zeilen[nr] || 0) + 1;
    volumen[nr] = (volumen[nr] || 0) + (num(r["Volumen Material (m3)"]) || 0);
  }
  const o = (x: number | null): Cell => (x === null ? "" : x);
  return materials.map((mat) => merge(mat.inputs, {
    "Material-Nr": mat.nr, "Material": mat.name, "Herkunft": mat.herkunft,
    "Im Modell": mat.imModell ? "Ja" : "Nein", "Materialklasse": mat.klasse,
    "Anzahl Bauteile": mat.anzahl, "KBOB-ID Modell": mat.kbobIdModell,
    "KBOB-Bezeichnung Modell": mat.kbobNameModell, "KBOB-ID": mat.kbobId,
    "KBOB-Bezeichnung": mat.kbobName, "Mengenbezug Modell": mat.mengenbezugModell,
    "Mengenbezug": mat.mengenbezug, "Faktoren je": mat.faktorJe,
    "Dichte Modell (kg/m3)": o(mat.modell.dichte), "Dichte (kg/m3)": o(mat.dichte),
    "Flächengewicht (kg/m2)": o(mat.flaechengewicht),
    "THG Modell (kg CO2e/kg)": o(mat.modell.thg), "THG (kg CO2e/kg)": o(mat.thg),
    "PEnr Modell (kWh/kg)": o(mat.modell.pe), "PEnr (kWh/kg)": o(mat.pe),
    "UBP Modell (UBP/kg)": o(mat.modell.ubp), "UBP (UBP/kg)": o(mat.ubp),
    "C biogen (kg C/kg)": mat.c, "Quelle Kennwerte": mat.quelle,
    "Bilanzrelevant": mat.bilanzrelevant ? "Ja" : "Nein",
    "Bewehrbar": mat.bewehrbar ? "Ja" : "Nein", "Holzständer": mat.holzstaender ? "Ja" : "Nein",
    "Status": mat.status, "Zeilen in Masterliste": zeilen[mat.nr] || 0,
    "Volumen in Masterliste (m3)": volumen[mat.nr] || 0,
  }));
}

// =============================================================================
// 6 Schreiben
// =============================================================================

/**
 * Ergebnis in eine Tabelle der Mappe schreiben. Die Tabelle bleibt bestehen (Formeln zeigen auf
 * sie), nur die Zahl ihrer Zeilen wird angepasst. Ihre Spalten müssen genau denen des Scripts
 * entsprechen. Gibt den Datenbereich der Tabelle zurück (für die Dropdowns).
 */
function writeTable(workbook: ExcelScript.Workbook, name: string, data: Table,
  farbig: boolean = true): ExcelScript.Range {
  const neu = "Bitte die Mappe neu aus der aktuellen Vorlage anlegen.";
  const table = workbook.getTable(name);
  if (!table) throw new Error(`Tabelle ${name} fehlt. ${neu}`);
  const headers = table.getHeaderRowRange().getValues()[0].map((v) => str(v));
  if (headers.join("|") !== data.headers.join("|")) {
    throw new Error(`Tabelle ${name}: Die Spalten weichen vom Script ab. ${neu}`);
  }
  const nCols = data.headers.length;

  // 1. Zahl der Zeilen anpassen (eine Tabelle hat mindestens eine Zeile)
  const nRows = Math.max(1, data.rows.length);
  const have = table.getRowCount();
  if (have > nRows) table.deleteRowsAt(nRows, have - nRows);
  const leereZeile: Cell[] = data.headers.map(() => "");
  for (let n = have; n < nRows; n += ZEILEN_JE_BLOCK) {
    const leer: Cell[][] = [];
    for (let i = 0; i < Math.min(ZEILEN_JE_BLOCK, nRows - n); i++) leer.push(leereZeile);
    table.addRows(-1, leer);
  }

  // 2. Spalten formatieren. Spalten nur mit Text als Text, sonst macht Excel z.B. aus "06.012"
  //    die Zahl 6.012 (Eingabespalten nicht, dort darf man Zahlen eintragen). Farbe nach Art.
  const body = table.getRangeBetweenHeaderAndTotal();
  data.headers.forEach((h, i) => {
    const column = body.getColumn(i);
    const textOnly = !isInput(h) && data.rows.every((r) => typeof r[i] !== "number");
    column.setNumberFormat(h.endsWith("(%)") ? "0.0%" : textOnly ? "@" : "General");
    if (!farbig) return;
    const color = columnColor(h);
    if (color === "") column.getFormat().getFill().clear();
    else column.getFormat().getFill().setColor(color);
  });

  // 3. Werte schreiben, in Blöcken von ZEILEN_JE_BLOCK Zeilen
  if (data.rows.length === 0) body.clear(ExcelScript.ClearApplyTo.contents);
  const sheet = table.getWorksheet();
  const r0 = body.getRowIndex();
  const c0 = body.getColumnIndex();
  for (let i = 0; i < data.rows.length; i += ZEILEN_JE_BLOCK) {
    const block = data.rows.slice(i, i + ZEILEN_JE_BLOCK);
    sheet.getRangeByIndexes(r0 + i, c0, block.length, nCols).setValues(block);
  }
  return body;
}

/**
 * Dropdowns der Eingabespalten: KBOB-Kategorie und -Material in der Materialliste (Listen auf
 * dem Blatt "Listen"), Mengenbezug, und im Bauteilkatalog die Materialien der Materialliste.
 * Dazu die Gültigkeitsprüfung für den Holzständeranteil.
 */
function writeDropdowns(workbook: ExcelScript.Workbook, materialliste: ExcelScript.Range,
  katalog: ExcelScript.Range, out: Output) {
  // 1. Hilfslisten: Spalte A die Kategorien, Spalten C:D Kategorie und Material
  const sheet = workbook.getWorksheet("Listen") || workbook.addWorksheet("Listen");
  sheet.getRange("A:D").clear(ExcelScript.ClearApplyTo.contents);
  sheet.getRange("A1:D1").setValues([["KBOB-Kategorie", "", "Kategorie", "KBOB-Material"]]);
  const nk = Math.max(1, out.kbobKategorien.length);
  const nl = Math.max(1, out.kbobListe.length);
  if (out.kbobKategorien.length) {
    sheet.getRangeByIndexes(1, 0, nk, 1).setValues(out.kbobKategorien.map((k) => [k]));
  }
  if (out.kbobListe.length) sheet.getRangeByIndexes(1, 2, nl, 2).setValues(out.kbobListe);

  // 2. Namen der Listen (neu angelegt, da sich ihre Länge ändern kann)
  const setName = (name: string, formula: string) => {
    const item = workbook.getNamedItem(name);
    if (item) item.delete();
    workbook.addNamedItem(name, formula);
  };
  setName("LCA_Liste_Kategorien", `=Listen!$A$2:$A$${nk + 1}`);
  setName("LCA_Liste_KatSpalte", `=Listen!$C$2:$C$${nl + 1}`);
  setName("LCA_Liste_Material", `=Listen!$D$2:$D$${nl + 1}`);
  setName("LCA_Materialnamen", "=T_Materialliste[Material]");

  // 3. Dropdowns (Gültigkeitsprüfung mit Liste)
  const dropdown = (range: ExcelScript.Range, source: string) => {
    const dv = range.getDataValidation();
    dv.clear();
    dv.setRule({ list: { inCellDropDown: true, source } });
    dv.setErrorAlert({
      showAlert: true, style: ExcelScript.DataValidationAlertStyle.stop, title: "Auswahl",
      message: "Bitte einen Wert aus der Liste wählen.",
    });
  };
  const ml = (col: string) => materialliste.getColumn(ML_COLS.indexOf(col));
  const kategorie = ml("KBOB-Kategorie (Wahl)");
  dropdown(kategorie, "=LCA_Liste_Kategorien");
  // KBOB-Material: nur die Materialien der Kategorie in derselben Zeile. Die Formel (OFFSET =
  // BEREICH.VERSCHIEBEN) zeigt auf den Ausschnitt der Liste in Listen!D mit dieser Kategorie.
  const zelle = kategorie.getCell(0, 0).getAddress().split("!")[1].replace(/\$/g, "");
  dropdown(ml("KBOB-Material (Wahl)"), `=OFFSET(Listen!$D$1,MATCH(${zelle},LCA_Liste_KatSpalte,0),`
    + `0,MAX(1,COUNTIF(LCA_Liste_KatSpalte,${zelle})),1)`);
  dropdown(ml("Mengenbezug (Wahl)"), "Volumen,Fläche");
  dropdown(katalog.getColumn(KB_COLS.indexOf("Material (Wahl)")), "=LCA_Materialnamen");

  // 4. Holzständeranteil: nur Werte von 0 bis 100 %
  const anteil = katalog.getColumn(KB_COLS.indexOf("Holzständeranteil Eingabe (%)"))
    .getDataValidation();
  anteil.clear();
  anteil.setRule({
    decimal: {
      formula1: "0", formula2: "1", operator: ExcelScript.DataValidationOperator.between,
    },
  });
  anteil.setErrorAlert({
    showAlert: true, style: ExcelScript.DataValidationAlertStyle.stop, title: "Holzständeranteil",
    message: "Wert zwischen 0 % und 100 % eingeben.",
  });
}

/**
 * Angaben zum Import: Kennzahlen in die benannten Zellen LCA_Imp_... (Blatt Spaltenzuordnung) und in der
 * Spaltenzuordnung die Position jeder Spalte im Export (0 = im Export nicht vorhanden).
 */
function writeImport(workbook: ExcelScript.Workbook, x: ViewerExport, input: Input) {
  for (const name of Object.keys(input.kennzahlen)) {
    const item = workbook.getNamedItem(name);
    const range = item ? item.getRange() : undefined;
    if (range) range.setValue(input.kennzahlen[name]);
  }
  const table = workbook.getTable("T_Spalten");
  if (!table) return;
  const t = readTable(workbook, "T_Spalten");
  const nummern = t.rows.map((r) => {
    const name = str(val(t, r, "Spaltenname im Export"));
    if (name === "") return [0];
    if (!same(val(t, r, "Tabelle"), "Materialien")) return [(name in x.index ? x.index[name] : -1) + 1];
    for (let i = 0; i < x.headers.length; i++) {  // Material: erste Schicht bzw. erstes Profil
      const h = x.headers[i];
      if (/^IfcMaterial\./.test(h) && h.slice(-name.length - 1) === "." + name) return [i + 1];
    }
    return [0];
  });
  table.getRangeBetweenHeaderAndTotal().getColumn(colIndex(t.headers, "Spalten-Nr"))
    .setValues(nummern);
}

/** Pivots der Ansichten neu berechnen. Klick auf eine Zeile zeigt die Bauteile im Viewer. */
function refreshPivots(workbook: ExcelScript.Workbook) {
  for (const name of ["P_Material", "P_Bauteilkatalog"]) {
    const pivot = workbook.getPivotTable(name);
    if (pivot) pivot.refresh();
    else console.log(`Pivot ${name} fehlt, die Ansicht wird nicht aktualisiert.`);
  }
}

// =============================================================================
// 7 Hilfsfunktionen
// =============================================================================

/** Zahl oder null. Text gilt nicht als Zahl (wie N() in Excel). */
function num(v: Cell | undefined): number | null {
  return typeof v === "number" && isFinite(v) ? v : null;
}

/** Zahl auch aus Text ("2250.3"); für die KBOB-Liste, deren Werte teils als Text vorliegen. */
function numText(v: Cell | undefined): number | null {
  if (typeof v === "string" && v.trim() !== "") {
    const n = Number(v.trim());
    return isFinite(n) ? n : null;
  }
  return num(v);
}

/** Text ("" für keinen Wert). */
function str(v: Cell | undefined): string {
  return v === undefined || v === null ? "" : String(v);
}

/** Gleich, ohne Gross-/Kleinschreibung (wie "=" in Excel). */
function same(a: Cell | undefined, b: Cell | undefined): boolean {
  return str(a).toLowerCase() === str(b).toLowerCase();
}

/** b ist in a enthalten, ohne Gross-/Kleinschreibung (wie SUCHEN in Excel). */
function contains(a: Cell | undefined, b: string): boolean {
  return str(a).toLowerCase().indexOf(b.toLowerCase()) >= 0;
}

/** Liste ohne Wiederholungen (erstes Vorkommen bleibt). */
function unique(values: string[]): string[] {
  return values.filter((v, i) => values.indexOf(v) === i);
}

/** KBOB-ID vergleichbar machen: "1.002" und "01.002" sind gleich. */
function idKey(id: Cell | undefined): string {
  return str(id).trim().split(".")
    .map((p) => (/^\d+$/.test(p) ? String(Number(p)) : p.toLowerCase())).join(".");
}

/** Position einer Spalte (ohne Gross-/Kleinschreibung); -1, wenn sie fehlt. */
function colIndex(headers: string[], name: string): number {
  for (let i = 0; i < headers.length; i++) {
    if (same(headers[i], name)) return i;
  }
  return -1;
}

/** Wert einer Tabellenzeile in einer benannten Spalte ("" wenn die Spalte fehlt). */
function val(t: Table, row: Cell[], name: string): Cell {
  const i = colIndex(t.headers, name);
  return i < 0 ? "" : row[i];
}

/** Wert der Zeile i einer Rohtabellen-Spalte nach Sp_-Namen ("" wenn die Spalte fehlt). */
function spValue(cols: { [sp: string]: Cell[] }, sp: string, i: number): Cell {
  return cols[sp] ? cols[sp][i] : "";
}

/** Zeilen einer Tabelle als Spaltenname -> Wert. */
function tableRows(t: Table): Row[] {
  return t.rows.map((r) => {
    const row: Row = {};
    t.headers.forEach((h, i) => { row[h] = r[i]; });
    return row;
  });
}

/** Zeile als Werte in der Reihenfolge cols; fehlende Werte leer. */
function toRow(cols: string[], values: Row): Cell[] {
  return cols.map((c) => (values[c] === undefined ? "" : values[c]));
}

/** Zwei Zeilen zusammenführen; Werte aus b gehen vor. */
function merge(a: Row, b: Row): Row {
  const out: Row = {};
  for (const k of Object.keys(a)) out[k] = a[k];
  for (const k of Object.keys(b)) out[k] = b[k];
  return out;
}
