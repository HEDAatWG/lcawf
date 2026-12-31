/**
 * Ökobilanz aktualisieren – Office Script der Ökobilanz-Mappe
 *
 * Ablauf (Funktion main, gleich unten)
 *   1. Lesen      Listenexport des Flinker IFC Viewers (eine Zeile je Bauteil), Einstellungen,
 *                 KBOB-Liste, SIA 2032 Anhang C und die Eingaben in den gelben Spalten
 *   2. Rechnen    nur mit diesen Daten, ohne Excel
 *   3. Schreiben  die Ergebnisse als Werte in die Tabellen der Mappe
 *
 * Die vier Tabellen
 *   Materialliste   ein Material pro Zeile: Kennwerte (Dichte, THG, PEnr, UBP ...) und ihre Quelle
 *   Bauteilkatalog  ein Bauteiltyp × Schicht pro Zeile: Material, Dicke, Lebensdauer, Bewehrung ...
 *   Bauteile        ein Bauteil pro Zeile: Volumen, Fläche, Prüfhinweise, Summen
 *   Masterliste     ein Bauteil × Schicht pro Zeile, dazu Bewehrung, Holzständer und Schalung
 *
 * So liest sich das Script
 *   - Eine Zeile einer Tabelle ist ein Objekt mit den Spaltennamen von Excel, z.B.
 *     material["Dichte (kg/m3)"]. Was hier steht, findet man unter demselben Namen in der Mappe.
 *   - Eine leere Zelle ist "". num(...) macht daraus null, damit leer nicht als 0 zählt.
 *
 * Grundsätze
 *   - Reihenfolge der Werte: Eingabe > KBOB-Wahl > Modell > KBOB-Liste. Eine Spalte nennt die Quelle.
 *   - Eine Eingabe gilt, solange der Modellwert gleich bleibt. Sonst gilt das Modell, und die Eingabe
 *     steht mit "prüfen" in der Liste der Eingaben (Blatt Annahmen). Mit "ja" gilt sie wieder.
 *   - Formate, Farben und Dropdowns kommen aus der Vorlage, nicht aus dem Script.
 *   - Jede Abfrage an Excel kostet Zeit. Gelesen wird in grossen Blöcken, nie Zeile für Zeile.
 *
 * Rechenregeln im Detail: dokumente/rechenregeln.md (Repository lcawf)
 */

// =============================================================================
// 1 Ablauf
// =============================================================================

function main(workbook: ExcelScript.Workbook) {
  // 1. Lesen
  const viewer = findeExport(workbook);
  const eingang = leseMappe(workbook, viewer);
  const modell = leseModell(viewer, eingang.spalten);
  const projekt = leseProjekt(workbook, modell.kennzahlen["LCA_Imp_Datei"]);

  // 2. Rechnen: ohne Zugriff auf Excel
  const ergebnis = rechne(eingang, modell);

  // 3. Schreiben
  schreibeTabelle(workbook, "T_Materialliste", ML_SPALTEN, ergebnis.materialien);
  const katalog = schreibeTabelle(workbook, "T_Bauteilkatalog", KB_SPALTEN, ergebnis.katalog);
  trenneBauteiltypen(katalog, ergebnis.katalog);
  schreibeTabelle(workbook, "T_Bauteile", BA_SPALTEN, modell.bauteile);
  schreibeTabelle(workbook, "T_Masterliste", MA_SPALTEN, ergebnis.masterliste);
  schreibeTabelle(workbook, "T_Eingaben", EI_SPALTEN, ergebnis.eingaben);
  schreibeProjekt(workbook, projekt);
  schreibeStand(workbook, eingang, modell, viewer);
  workbook.refreshAllPivotTables();

  // Kurzfassung im Ausgabefenster
  modell.meldungen.concat(projekt.meldung, ergebnis.meldungen).forEach((m) => console.log(m));
}

// =============================================================================
// 2 Festlegungen
// =============================================================================

const LUFT = ["Air", "Luft"];             // Materialien ohne Wirkung (Luftschichten)
const BETON = ["Concrete", "Beton"];      // Materialklassen, die als Beton gelten
const NZ = "nicht zugeordnet";            // Haus oder eBKP-H fehlt im Modell
const ZEILEN_JE_BLOCK = 1000;             // so viele Zeilen gehen auf einmal an Excel

// Eingabespalten (gelb) und der Modellwert, der sich nicht geändert haben darf ("" = keiner)
const ML_EINGABEN: { [feld: string]: string } = {
  "KBOB-Kategorie (Wahl)": "KBOB-ID Modell", "KBOB-Material (Wahl)": "KBOB-ID Modell",
  "Mengenbezug (Wahl)": "Dichte Modell (kg/m3)", "Dichte Eingabe (kg/m3)": "Dichte Modell (kg/m3)",
  "Flächengewicht Eingabe (kg/m2)": "", "THG Eingabe (kg CO2e/kg)": "THG Modell (kg CO2e/kg)",
  "PEnr Eingabe (kWh/kg)": "PEnr Modell (kWh/kg)", "UBP Eingabe (UBP/kg)": "UBP Modell (UBP/kg)",
  "C biogen Eingabe (kg C/kg)": "",
};
const KB_EINGABEN: { [feld: string]: string } = {
  "Material (Wahl)": "Material Modell", "Schichtdicke Eingabe (m)": "Schichtdicke Modell (m)",
  "Lebensdauer Eingabe (a)": "Lebensdauer Modell (a)",
  "Bewehrungsgehalt Eingabe (kg/m3)": "Bewehrungsgehalt Modell (kg/m3)",
  "Holzständeranteil Eingabe (%)": "",
};

// Spalten der Tabellen, in der Reihenfolge der Vorlage
const ML_SPALTEN = [  // Materialliste
  "Material-Nr", "Material", "Herkunft", "Im Modell", "Materialklasse", "Anzahl Bauteile",
  "KBOB-ID Modell", "KBOB-Bezeichnung Modell", "KBOB-Kategorie (Wahl)", "KBOB-Material (Wahl)",
  "KBOB-ID", "KBOB-Bezeichnung", "Mengenbezug Modell", "Mengenbezug (Wahl)", "Mengenbezug",
  "Faktoren je", "Dichte Modell (kg/m3)", "Dichte Eingabe (kg/m3)", "Dichte (kg/m3)",
  "Flächengewicht Eingabe (kg/m2)", "Flächengewicht (kg/m2)",
  "THG Modell (kg CO2e/kg)", "THG Eingabe (kg CO2e/kg)", "THG (kg CO2e/kg)",
  "PEnr Modell (kWh/kg)", "PEnr Eingabe (kWh/kg)", "PEnr (kWh/kg)",
  "UBP Modell (UBP/kg)", "UBP Eingabe (UBP/kg)", "UBP (UBP/kg)",
  "C biogen Eingabe (kg C/kg)", "C biogen (kg C/kg)", "Quelle Kennwerte", "Bilanzrelevant",
  "Bewehrbar", "Holzständer", "Status", "Zeilen in Masterliste", "Volumen in Masterliste (m3)",
];
const KB_SPALTEN = [  // Bauteilkatalog
  "Schlüssel", "eBKP-H Nr", "eBKP-H Bezeichnung", "Bauteiltyp", "Nr", "Komponente",
  "Anzahl Bauteile", "Im Modell", "Material Modell", "Material (Wahl)", "Material",
  "Schichtdicke Modell (m)", "Schichtdicke Eingabe (m)", "Schichtdicke (m)",
  "Lebensdauer Modell (a)", "Lebensdauer Anhang C (a)", "Lebensdauer Eingabe (a)", "Lebensdauer (a)",
  "Bewehrungsgehalt Modell (kg/m3)", "Bewehrungsgehalt Eingabe (kg/m3)", "Bewehrungsgehalt (kg/m3)",
  "Holzständeranteil Eingabe (%)", "Holzständeranteil (%)", "Volumen Material (m3)", "Typ-ID",
  "Vorkommen",
];
const BA_SPALTEN = [  // Bauteile (an GlobalId erkennt der Viewer das Bauteil)
  "GlobalId", "Klasse", "Name", "Geschoss", "Haus", "eBKP-H Nr", "eBKP-H Bezeichnung",
  "Prüfhinweis", "Bauteil-Nr", "Bauteiltyp", "Volumen Revit (m3)", "Volumen Qto (m3)",
  "Volumen Qto brutto (m3)", "Volumen verwendet (m3)", "Quelle Volumen", "Ersatzquelle verwendet",
  "Abweichung Revit zu Qto", "Fläche (m2)", "Fläche Qto (m2)", "Fläche Volumen/Dicke (m2)",
  "Abweichung Fläche", "Bauteildicke Modell (m)", "Summe Schichtdicke (m)", "Abweichung Dicke (m)",
  "Bewehrungsgehalt (kg/m3)", "Lebensdauer Modell (a)", "Lebensdauer Anhang C (a)",
  "Anzahl Materialzeilen", "Summe Volumenanteile", "Bewehrbare Zeilen", "Masse (kg)",
  "THG (kg CO2e)", "UBP", "PEnr (kWh)", "C biogen (kg C)", "THG pro Jahr (kg CO2e/a)",
];
const MA_SPALTEN = [  // Masterliste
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
const EI_SPALTEN = [  // Liste der Eingaben (Blatt Annahmen)
  "Nr", "Bereich", "Bezeichnung", "Schicht", "Feld", "Modellwert", "Eingabe", "Übernehmen (ja)",
  "Status", "Schlüssel", "Blatt", "Modell", "Typ-ID", "Vorkommen", "Bauteile", "Mappe",
];

// =============================================================================
// 3 Datentypen
// =============================================================================

type Wert = string | number | boolean;        // Inhalt einer Zelle
type Zeile = { [spalte: string]: Wert };      // Zeile einer Tabelle: Spaltenname -> Wert

/** Was die Mappe ausser dem Modell enthält. */
interface Eingang {
  mappe: string;           // Kennung dieser Mappe
  spalten: Zeile[];        // Spaltenzuordnung: technischer Name -> Spalte im Export
  einstellungen: Zeile;    // Name der Zelle (LCA_...) -> Wert
  kbob: Zeile[];           // KBOB-Liste in der gewählten Version
  anhangC: Zeile[];        // SIA 2032 Anhang C
  materialliste: Zeile[];  // Tabellen des letzten Laufs, mit den Eingaben
  katalog: Zeile[];
  liste: Zeile[];          // Liste der Eingaben, mit eingefügten Zeilen
  projekt: Zeile[];        // geänderte Felder der Eingabeblätter
}

/** Was das Modell enthält. */
interface Modell {
  bauteile: Zeile[];
  materialien: Zeile[];
  teile: Teil[];
  kennzahlen: Zeile;       // Angaben zum Import (Zellen LCA_Imp_...)
  meldungen: string[];
}

/** Eine Schicht, ein Profil oder das einzige Material eines Bauteils. */
interface Teil {
  bauteil: Zeile;
  nr: number;              // Position im Aufbau
  definition: string;      // z.B. IfcMaterialLayerSet
  komponente: string;      // "Schicht", "Profil" oder "Material"
  schluessel: string;      // Zeile im Bauteilkatalog: "Bauteiltyp | Nr"
  material: string;
  dicke: number | null;    // nur Schichten
  profil: number | null;   // Fläche XDim × YDim, nur Profile
}

// =============================================================================
// 4 Lesen
// =============================================================================

/** Tabelle als Zeilen lesen; leere Zeilen entfallen. */
function leseTabelle(workbook: ExcelScript.Workbook, name: string): Zeile[] {
  const tabelle = workbook.getTable(name);
  if (!tabelle) throw new Error(`Tabelle ${name} fehlt. Bitte die aktuelle Vorlage verwenden.`);
  const [kopf, ...werte] = tabelle.getRange().getValues();
  return werte.filter((w) => w.some((v) => text(v) !== "")).map((w) => {
    const zeile: Zeile = {};
    kopf.forEach((spalte, i) => { zeile[text(spalte)] = w[i]; });
    return zeile;
  });
}

/** Zelle mit diesem Namen, z.B. LCA_Mappe_ID. */
function zelle(workbook: ExcelScript.Workbook, name: string): ExcelScript.Range | undefined {
  const eintrag = workbook.getNamedItem(name);
  return eintrag ? eintrag.getRange() : undefined;
}

function leseZelle(workbook: ExcelScript.Workbook, name: string): string {
  const range = zelle(workbook, name);
  return range ? text(range.getValue()) : "";
}

function leseMappe(workbook: ExcelScript.Workbook, viewer: ViewerExport): Eingang {
  // Zuerst die eingefügten Eingaben in ihre Felder setzen, dann erst die Einstellungen lesen
  const mappe = leseZelle(workbook, "LCA_Mappe_ID") || "M" + Date.now().toString(36);
  const liste = leseListe(workbook, mappe);
  const projekt = setzeProjektEingaben(workbook, liste);

  const einstellungen: Zeile = {};
  for (const r of leseTabelle(workbook, "T_Stand")) einstellungen[text(r["Name"])] = r["Jetzt"];
  const version = kbobVersion(einstellungen);
  return {
    mappe, liste, projekt, einstellungen,
    spalten: leseTabelle(workbook, "T_Spalten"),
    kbob: leseTabelle(workbook, "T_KBOB_Material").filter((r) => text(r["Version"]) === version),
    anhangC: leseTabelle(workbook, "T_Amortisation"),
    materialliste: leseTabelle(workbook, "T_Materialliste"),
    katalog: leseTabelle(workbook, "T_Bauteilkatalog"),
  };
}

/** Version der KBOB-Liste. Bei "Modell" ergänzt V9.0, was im Modell fehlt. */
function kbobVersion(s: Zeile): string {
  const version = text(s["LCA_KBOB_Version"]);
  return version === "" || gleichText(version, "Modell") ? "V9.0" : version;
}

// -----------------------------------------------------------------------------
// 4.1 Export des Flinker IFC Viewers: Bauteile
// -----------------------------------------------------------------------------

/** Exporttabelle des Viewers ("Save to Excel"). */
interface ViewerExport {
  tabelle: ExcelScript.Table;
  blatt: string;
  kopf: string[];
  zeilen: number;
  werte: { [spalte: string]: Wert[] };   // gelesene Spalten
}

// Zeilen des Exports, die keine Bauteile sind
const KEINE_BAUTEILE = ["IfcProject", "IfcSite", "IfcBuilding", "IfcBuildingStorey", "IfcSpace",
  "IfcZone", "IfcOpeningElement"];
// Schreibweise der IFC-Klassen (der Viewer schreibt sie gross, z.B. IFCSLAB)
const IFC_KLASSEN = KEINE_BAUTEILE.concat(["IfcSlab", "IfcWall", "IfcWallStandardCase", "IfcColumn",
  "IfcBeam", "IfcMember", "IfcFooting", "IfcPile", "IfcPlate", "IfcCovering", "IfcRoof", "IfcStair",
  "IfcStairFlight", "IfcRamp", "IfcRampFlight", "IfcRailing", "IfcCurtainWall", "IfcDoor",
  "IfcWindow", "IfcBuildingElementProxy", "IfcReinforcingBar", "IfcReinforcingMesh",
  "IfcElementAssembly", "IfcDiscreteAccessory", "IfcMechanicalFastener", "IfcFurniture"]);

// Wo der Export Schichten und Profile führt: Anfang der Spaltennamen und Materialdefinition.
// Die ersten zwei gelten für das Bauteil, die anderen für seinen Typ. Das Bauteil geht vor.
const AUFBAUTEN: [RegExp, string][] = [
  [/^IfcMaterial\.ForLayerSet\.Layer\[(\d+)\]\./, "IfcMaterialLayerSet"],
  [/^IfcMaterial\.ForProfileSet\.MaterialProfile\[(\d+)\]\./, "IfcMaterialProfileSet"],
  [/^IfcMaterial\.Layer\[(\d+)\]\./, "IfcMaterialLayerSet"],
  [/^IfcMaterial\.MaterialProfile\[(\d+)\]\./, "IfcMaterialProfileSet"],
];

// Spalte der Materialliste -> technischer Name in der Spaltenzuordnung
const MATERIALSPALTEN: { [spalte: string]: string } = {
  "Materialklasse": "Sp_M_Klasse", "KBOB-ID Modell": "Sp_M_KBOBID",
  "KBOB-Bezeichnung Modell": "Sp_M_Bez", "Dichte Modell (kg/m3)": "Sp_M_Dichte",
  "THG Modell (kg CO2e/kg)": "Sp_M_THG", "PEnr Modell (kWh/kg)": "Sp_M_PE",
  "UBP Modell (UBP/kg)": "Sp_M_UBP",
};

/** Tabellen in der Mappe, die nicht zur Vorlage gehören (die Exporte des Viewers). */
function leseExporte(workbook: ExcelScript.Workbook): ViewerExport[] {
  return workbook.getTables().filter((t) => !t.getName().startsWith("T_")).map((tabelle) => ({
    tabelle, blatt: tabelle.getWorksheet().getName(),
    kopf: tabelle.getHeaderRowRange().getValues()[0].map((v) => text(v)),
    zeilen: tabelle.getRowCount(), werte: {},
  }));
}

/** Export der Bauteile: das offene Blatt, sonst der zuletzt verwendete, sonst der einzige. */
function findeExport(workbook: ExcelScript.Workbook): ViewerExport {
  const exporte = leseExporte(workbook).filter((x) => x.kopf.indexOf("GlobalId") >= 0
    && x.kopf.indexOf("Entity") >= 0 && x.kopf.some((h) => h.startsWith("IfcMaterial.")));
  const offen = workbook.getActiveWorksheet().getName();
  const letzter = leseZelle(workbook, "LCA_Imp_Tabelle");
  const treffer = exporte.find((x) => x.blatt === offen)
    || exporte.find((x) => x.tabelle.getName() === letzter)
    || (exporte.length === 1 ? exporte[0] : undefined);
  if (treffer) return treffer;
  throw new Error(exporte.length === 0
    ? "Kein Export des IFC Viewers gefunden. Im Viewer «Save to Excel» wählen (mit GlobalId, Entity "
      + "und den Materialspalten) und das Script erneut starten."
    : "Mehrere Exporte gefunden (" + exporte.map((x) => x.blatt).join(", ")
      + "). Bitte das Blatt mit dem gewünschten Export öffnen und das Script erneut starten.");
}

/** Spalten des Exports lesen. Nahe beieinander liegende Spalten kommen in einer Abfrage. */
function ladeSpalten(x: ViewerExport, namen: string[]) {
  const nummern = x.kopf.map((_, i) => i).filter((i) => namen.indexOf(x.kopf[i]) >= 0);
  const daten = x.tabelle.getRangeBetweenHeaderAndTotal();
  let i = 0;
  while (i < nummern.length) {
    const von = nummern[i];
    let j = i;  // Block: höchstens 12 Spalten, Lücken bis 3 Spalten werden mitgelesen
    while (nummern[j + 1] - nummern[j] <= 4 && nummern[j + 1] - von < 12) j++;
    const block = daten.getColumn(von).getResizedRange(0, nummern[j] - von).getValues();
    for (const nr of nummern.slice(i, j + 1)) x.werte[x.kopf[nr]] = block.map((r) => r[nr - von]);
    i = j + 1;
  }
}

/** Export in Bauteile, Materialien und Teile (Schichten, Profile) zerlegen. */
function leseModell(x: ViewerExport, spalten: Zeile[]): Modell {
  const name: { [technisch: string]: string } = {};  // technischer Name -> Spalte im Export
  for (const r of spalten) {
    const technisch = text(r["Name (technisch)"]);
    const spalte = text(r["Spaltenname im Export"]);
    if (spalte.indexOf("*") < 0) name[technisch] = spalte;
    // "Qto_*.NetVolume" steht für alle passenden Spalten, je Klasse gibt es eine eigene
    else x.kopf.filter((h) => passt(h, spalte)).forEach((h) => { name[technisch + " " + h] = h; });
  }
  const wert = (spalte: string, i: number): Wert => (x.werte[spalte] ? x.werte[spalte][i] : "");

  // 1. Welche Schichten und Profile kennt der Export? prefix z.B. "IfcMaterial.Layer[1]."
  const positionen: { stufe: number; nr: number; prefix: string; definition: string }[] = [];
  AUFBAUTEN.forEach(([muster, definition], stufe) => {
    const treffer = x.kopf.map((h) => muster.exec(h));
    const prefixe = ohneDoppelte(treffer.map((m) => (m ? m[0] : "")).filter((p) => p !== ""));
    prefixe.forEach((prefix) => {
      const m = muster.exec(prefix);
      if (m) positionen.push({ stufe, nr: Number(m[1]), prefix, definition });
    });
  });
  positionen.sort((a, b) => a.stufe - b.stufe || a.nr - b.nr);

  // 2. Nur die nötigen Spalten lesen, bei Massen auch die Einheit prüfen
  const materialSpalte = (technisch: string) => name[technisch].replace(/^Material\./, "");
  const direkt = "IfcMaterial.";  // Material ohne Schichten
  const vonMaterial = Object.keys(MATERIALSPALTEN).map((s) => MATERIALSPALTEN[s]).concat("Sp_M_Name")
    .filter((t) => name[t]);
  const masse = Object.keys(name)
    .filter((t) => /^Sp_(Vol|QNet|QGross|WandBreite|Dicke|Fl|Cov)/.test(t)).map((t) => name[t]);
  positionen.forEach((p) => masse.push(p.prefix + "LayerThickness", p.prefix + "Profile.XDim",
    p.prefix + "Profile.YDim"));
  const noetig = ["GlobalId", "Entity", "FileName", "IfcMaterial.Materials"].concat(
    Object.keys(name).filter((t) => !t.startsWith("Sp_M_")).map((t) => name[t]),
    masse, masse.map((m) => m + ".Unit"), vonMaterial.map((t) => direkt + materialSpalte(t)));
  positionen.forEach((p) => vonMaterial.forEach((t) => noetig.push(p.prefix + name[t])));
  ladeSpalten(x, noetig.filter((s) => s !== ""));
  for (const m of masse) {
    const falsch = (x.werte[m + ".Unit"] || []).map((v) => text(v))
      .find((v) => ["", "METRE", "SQUARE_METRE", "CUBIC_METRE"].indexOf(v) < 0);
    if (falsch) throw new Error(`Spalte «${m}»: Einheit ${falsch} statt Meter, m2 oder m3.`);
  }

  // 3. Zeile für Zeile: das Bauteil, seine Teile und deren Materialien
  const bauteile: Zeile[] = [];
  const materialien: Zeile[] = [];
  const teile: Teil[] = [];
  const nachName: { [material: string]: Zeile } = {};
  const gesehen: { [id: string]: boolean } = {};
  let doppelt = 0;
  let nurListe = 0;
  for (let i = 0; i < x.zeilen; i++) {
    const id = text(wert("GlobalId", i));
    const roh = text(wert("Entity", i));
    const klasse = IFC_KLASSEN.find((k) => gleichText(k, roh)) || roh;
    if (id === "" || KEINE_BAUTEILE.indexOf(klasse) >= 0) continue;
    if (gesehen[id]) {
      throw new Error(`GlobalId ${id} kommt mehrfach vor. Bitte nur ein Modell exportieren. `
        + "Es wurde nichts geändert.");
    }
    gesehen[id] = true;
    const b: Zeile = { "GlobalId": id, "Klasse": klasse, "Bauteil-Nr": bauteile.length + 1 };
    for (const t of Object.keys(name)) if (!t.startsWith("Sp_M_")) b[t] = wert(name[t], i);
    const typ = text(b["Sp_TypName"]);
    b["Katalog-Typ"] = typ !== "" ? typ : "ohne Typ: " + klasse;
    bauteile.push(b);

    // Ein Teil anhängen. prefix: wo seine Materialspalten stehen ("" = nur der Name ist bekannt)
    const amBauteil: string[] = [];
    const neuesTeil = (nr: number, definition: string, material: string, prefix: string) => {
      const schicht = definition === "IfcMaterialLayerSet";
      const profil = definition === "IfcMaterialProfileSet";
      const xDim = num(wert(prefix + "Profile.XDim", i));
      const yDim = num(wert(prefix + "Profile.YDim", i));
      teile.push({
        bauteil: b, nr, definition, material,
        komponente: schicht ? "Schicht" : profil ? "Profil" : "Material",
        schluessel: b["Katalog-Typ"] + " | " + nr,
        dicke: schicht ? num(wert(prefix + "LayerThickness", i)) || 0 : null,
        profil: profil && xDim !== null && yDim !== null ? xDim * yDim : null,
      });
      if (material === "") return;
      if (!nachName[material]) {
        nachName[material] = { "Material": material, "Anzahl Bauteile": 0 };
        materialien.push(nachName[material]);
      }
      const m = nachName[material];
      for (const spalte of Object.keys(MATERIALSPALTEN)) {  // leer: der nächste gefundene Wert gilt
        const t = MATERIALSPALTEN[spalte];
        if (text(m[spalte]) !== "" || prefix === "" || !name[t]) continue;
        m[spalte] = wert(prefix + (prefix === direkt ? materialSpalte(t) : name[t]), i);
      }
      if (amBauteil.indexOf(material) < 0) {
        amBauteil.push(material);
        m["Anzahl Bauteile"] = zahl(m["Anzahl Bauteile"]) + 1;
      }
    };

    const materialVon = (prefix: string) => text(wert(prefix + name["Sp_M_Name"], i)).trim();
    const belegt = positionen.filter((p) => materialVon(p.prefix) !== ""
      || num(wert(p.prefix + "LayerThickness", i)) !== null);
    const einzel = text(wert(direkt + materialSpalte("Sp_M_Name"), i)).trim();
    if (belegt.length > 0) {
      const gilt = belegt.filter((p) => p.stufe === belegt[0].stufe);
      if (gilt.length < belegt.length) doppelt++;
      gilt.forEach((p) => neuesTeil(p.nr, p.definition, materialVon(p.prefix), p.prefix));
    } else if (einzel !== "") {
      neuesTeil(1, "IfcMaterial", einzel, direkt);
    } else {  // nur eine Aufzählung von Namen, ohne Dicken
      const namen = text(wert("IfcMaterial.Materials", i)).split(";")[0].split(", ")
        .map((t) => t.trim()).filter((t) => t !== "");
      if (namen.length > 0) nurListe++;
      namen.forEach((t, k) => neuesTeil(k + 1, "IfcMaterialList", t, ""));
    }
  }
  if (bauteile.length === 0) throw new Error("Der Export enthält keine Bauteile.");

  const erste = x.werte["GlobalId"].map((v) => text(v)).indexOf(text(bauteile[0]["GlobalId"]));
  const datei = text(wert("FileName", erste));
  const meldungen = [`Export «${x.blatt}» (${datei}): ${bauteile.length} Bauteile, ${teile.length} `
    + `Schichten und Profile, ${materialien.length} Materialien, `
    + `${x.zeilen - bauteile.length} Zeilen ohne Bauteil`];
  if (doppelt) meldungen.push(`${doppelt} Bauteile mit Material am Bauteil und am Typ: nur das am `
    + "Bauteil gilt.");
  if (nurListe) meldungen.push(`${nurListe} Bauteile nur mit Materialnamen, ohne Schichten.`);
  return {
    bauteile, materialien, teile, meldungen,
    kennzahlen: {
      "LCA_Imp_Tabelle": x.tabelle.getName(), "LCA_Imp_Blatt": x.blatt, "LCA_Imp_Datei": datei,
      "LCA_Imp_Zeilen": x.zeilen, "LCA_Imp_Bauteile": bauteile.length,
      "LCA_Imp_Teile": teile.length, "LCA_Imp_Materialien": materialien.length,
      "LCA_Imp_Doppelt": doppelt, "LCA_Imp_NurListe": nurListe,
    },
  };
}

// -----------------------------------------------------------------------------
// 4.2 Export des Flinker IFC Viewers: Projektdaten
// -----------------------------------------------------------------------------

/** Projektdaten: der Export hat eine Zeile mit Hunderten von Spalten, hier wird er senkrecht. */
interface Projekt {
  alle: Zeile[];                        // jede Spalte des Exports als eigene Zeile
  geschosse: Zeile[];
  werte: { [spalte: string]: Wert };    // Wert je Spalte; Objekt nur mit Klasse, z.B. IFCSITE.Name
  meldung: string;
}

function leseProjekt(workbook: ExcelScript.Workbook, datei: Wert): Projekt {
  const projekt: Projekt = {
    alle: [], geschosse: [], werte: {},
    meldung: "Kein Export der Projektdaten gefunden, das Blatt Projektdaten bleibt leer.",
  };
  const exporte = leseExporte(workbook).filter((x) => x.kopf.indexOf("GlobalId") < 0
    && x.kopf.some((h) => h.startsWith("IfcProject."))).map((x) => {
    const werte = x.tabelle.getRangeBetweenHeaderAndTotal().getValues()[0];
    return { kopf: x.kopf, werte, datei: text(werte[x.kopf.findIndex((h) => /\.FileName$/.test(h))]) };
  });
  const x = exporte.find((e) => e.datei === datei) || exporte[0];
  if (!x) return projekt;
  projekt.meldung = x.datei === datei ? `Projektdaten aus ${x.datei}`
    : `Achtung: Die Projektdaten stammen aus ${x.datei}, die Bauteile aus ${datei}.`;

  const einheit: { [spalte: string]: Wert } = {};
  x.kopf.forEach((h, i) => { if (h.endsWith(".Unit")) einheit[h.slice(0, -5)] = x.werte[i]; });
  const geschosse: { [objekt: string]: Zeile } = {};
  x.kopf.forEach((h, i) => {
    if (h.endsWith(".Unit") && x.kopf.indexOf(h.slice(0, -5)) >= 0) return;  // steht als Einheit
    // "Spatial Structure.EG (IFCBUILDINGSTOREY) #39.Other.Type" -> Objekt, Gruppe, Merkmal
    const m = /^[^.]+\.((.*?) \((IFC\w+)\) #\d+)\.(.+)$/.exec(h);
    const objekt = m ? m[1] : h.split(".")[0];
    const rest = m ? m[4] : h.slice(objekt.length + 1);
    const punkt = rest.indexOf(".");
    projekt.alle.push({
      "Objekt": objekt, "Gruppe": punkt < 0 ? "" : rest.slice(0, punkt),
      "Merkmal": rest.slice(punkt + 1), "Wert": alsText(x.werte[i]), "Einheit": einheit[h] || "",
    });
    const kurz = m ? `${m[3]}.${rest}` : h;
    if (!(kurz in projekt.werte)) projekt.werte[kurz] = x.werte[i];
    if (m && m[3] === "IFCBUILDINGSTOREY") {
      const g = geschosse[m[1]] = geschosse[m[1]] || { "Geschoss": alsText(m[2]) };
      if (rest === "Elevation") g["Höhe (m)"] = x.werte[i];
      if (rest === "GlobalId") g["GlobalId"] = x.werte[i];
    }
  });
  projekt.geschosse = Object.keys(geschosse).map((g) => geschosse[g])
    .sort((a, b) => zahl(b["Höhe (m)"]) - zahl(a["Höhe (m)"]));
  return projekt;
}

/** Wert für die Anzeige: Koordinaten in Grad, Platzhalter der Revit-Vorlage als "nicht ausgefüllt". */
function projektWert(v: Wert): Wert {
  const grad = /^(-?\d+), (\d+), (\d+)(?:, (\d+))?$/.exec(text(v));
  if (grad) {
    const betrag = Math.abs(Number(grad[1])) + Number(grad[2]) / 60
      + (Number(grad[3]) + Number(grad[4] || 0) / 1e6) / 3600;
    return Number((grad[1].startsWith("-") ? -betrag : betrag).toFixed(6));
  }
  return /^<.*>$| definieren( \(|$)|^Ifc\w+\.\w+ \(/.test(text(v)) ? "nicht ausgefüllt" : alsText(v);
}

// =============================================================================
// 5 Eigene Eingaben: prüfen, übernehmen und als Liste sichern
// =============================================================================
// Die Liste (T_Eingaben, Blatt Annahmen) hält jede Eingabe mit dem Modellwert fest, zu dem sie
// gemacht wurde. In eine neue Mappe kopiert, füllt sie dort die Felder wieder aus.
// Spalten nur im Script: ja (von Hand bestätigt), offen (noch einzusetzen), aktiv (galt zuletzt).

const UEBERNOMMEN = "übernommen";
const UNNOETIG = "nicht mehr nötig: Modell liefert den Wert";
const ENTFERNT = "entfernt: Feld wurde geleert, mit ja wieder einsetzen";

/** Liste lesen. Zeilen aus einer anderen Mappe und bestätigte Zeilen sind noch einzusetzen. */
function leseListe(workbook: ExcelScript.Workbook, mappe: string): Zeile[] {
  // Unter der Tabelle eingefügte Zeilen gehören dazu
  const tabelle = workbook.getTable("T_Eingaben");
  const benutzt = tabelle ? tabelle.getWorksheet().getUsedRange(true) : undefined;
  if (tabelle && benutzt) {
    const range = tabelle.getRange();
    const darunter = benutzt.getRowIndex() + benutzt.getRowCount() - range.getRowIndex()
      - range.getRowCount();
    if (darunter > 0) tabelle.resize(range.getResizedRange(darunter, 0));
  }
  return leseTabelle(workbook, "T_Eingaben").filter((x) => {
    x["ja"] = gleichText(text(x["Übernehmen (ja)"]).trim(), "ja");
    x["aktiv"] = text(x["Mappe"]) === mappe && text(x["Status"]).startsWith("aktiv");
    x["offen"] = !x["aktiv"] && (x["ja"] || text(x["Mappe"]) !== mappe);
    const erledigt = /^(entfernt|nicht mehr nötig)/.test(text(x["Status"])) && !x["ja"];
    return !erledigt
      && ["Projekt", "Materialliste", "Bauteilkatalog"].indexOf(text(x["Bereich"])) >= 0;
  });
}

/** Kennzeichen einer Eingabe: gleiches Feld am gleichen Ort. */
function kennzeichen(x: Zeile): string {
  return [x["Bereich"], x["Bezeichnung"], x["Schicht"], x["Feld"], x["Vorkommen"],
    x["Bereich"] === "Projekt" ? x["Schlüssel"] : ""].map((v) => text(v)).join("|").toLowerCase();
}

/**
 * Offene Eingaben der Eingabeblätter in ihre Felder setzen. Ergebnis: alle Felder, die vom Standard
 * der Vorlage abweichen. Die Tabelle T_Eingabefelder kennt Zelle, Standard und heutigen Wert.
 */
function setzeProjektEingaben(workbook: ExcelScript.Workbook, liste: Zeile[]): Zeile[] {
  const geaendert = (f: Zeile) => !gleich(f["Wert"], f["Standard"]);
  let felder = leseTabelle(workbook, "T_Eingabefelder");
  const neu: string[] = [];
  for (const x of liste.filter((e) => e["Bereich"] === "Projekt")) {
    const name = text(x["Schlüssel"]);
    const feld = felder.find((f) => f["Name"] === name);
    if (x["aktiv"] && !(feld && geaendert(feld))) x["Status"] = ENTFERNT;
    if (!x["offen"]) continue;
    const range = feld ? zelle(workbook, name) : undefined;
    if (!feld || !range) {
      x["Status"] = "nicht gefunden: Feld gibt es in dieser Vorlage nicht";
    } else if (!x["ja"] && geaendert(feld) && !gleich(feld["Wert"], x["Eingabe"])) {
      x["Status"] = `nicht übernommen: hier steht schon ${zeige(feld["Wert"])}`;
    } else {
      range.setValue(x["Eingabe"]);
      x["Status"] = UEBERNOMMEN;
      neu.push(name);
    }
  }
  if (neu.length) {
    workbook.getApplication().calculate(ExcelScript.CalculationType.full);
    felder = leseTabelle(workbook, "T_Eingabefelder");
  }
  return felder.filter((f) => geaendert(f)).map((f) => ({
    "Bereich": "Projekt", "Blatt": f["Blatt"], "Bezeichnung": f["Bezeichnung"], "Feld": "Wert",
    "Schlüssel": f["Name"], "Modellwert": f["Standard"], "Eingabe": f["Wert"],
    "Status": neu.indexOf(text(f["Name"])) >= 0 ? "aktiv (neu übernommen)" : "aktiv",
  }));
}

/**
 * Alle Eingaben in den Zeilen der Materialliste oder des Bauteilkatalogs, dazu eigene Materialien.
 * Zusätze im Status stehen in der Zeile unter "Hinweis <Feld>" und "Bauteile <Feld>".
 */
function sammleEingaben(zeilen: Zeile[], bereich: string): Zeile[] {
  const material = bereich === "Materialliste";
  const felder = material ? ML_EINGABEN : KB_EINGABEN;
  const eingaben: Zeile[] = [];
  for (const r of zeilen) {
    const neu = (feld: string, modellwert: Wert, eingabe: Wert): Zeile => {
      const x: Zeile = {
        "Bereich": bereich, "Blatt": bereich, "Bezeichnung": r[material ? "Material" : "Bauteiltyp"],
        "Schicht": material ? "" : r["Material Modell"], "Feld": feld, "Modellwert": modellwert,
        "Eingabe": eingabe, "Status": "aktiv" + text(r["Hinweis " + feld]),
      };
      eingaben.push(x);
      return x;
    };
    if (material && r["Herkunft"] === "Benutzer") neu("Eigenes Material", "", r["Materialklasse"]);
    for (const feld of Object.keys(felder)) {
      if (text(r[feld]) === "") continue;
      const x = neu(feld, felder[feld] === "" ? "" : r[felder[feld]], r[feld]);
      if (material) continue;
      for (const s of ["Schlüssel", "Typ-ID", "Nr", "Vorkommen"]) x[s] = r[s];
      // Gilt die Eingabe für mehr oder weniger Bauteile als früher?
      const heute = num(r["Anzahl Bauteile"]);
      const frueher = num(r["Bauteile " + feld]);
      x["Bauteile"] = frueher !== null ? frueher : r["Anzahl Bauteile"];
      if (heute !== null && frueher !== null && heute !== frueher) {
        x["Status"] += `: gilt jetzt für ${heute} statt ${frueher} Bauteile, mit ja bestätigen`;
      }
    }
  }
  return eingaben;
}

/** Eine Eingabe in die Zeile setzen, wenn der Modellwert noch derselbe ist oder mit "ja". */
function setzeEingabe(x: Zeile, ziel: Zeile, modellwert: Wert) {
  const feld = text(x["Feld"]);
  const auswahl = feld.startsWith("KBOB") || feld.startsWith("Mengenbezug");  // kein Modellwert
  if (!auswahl && text(modellwert) !== "" && gleich(x["Eingabe"], modellwert)) {
    x["Status"] = UNNOETIG;
  } else if (text(ziel[feld]) !== "" && !gleich(ziel[feld], x["Eingabe"])) {
    x["Status"] = `nicht übernommen: hier steht schon ${zeige(ziel[feld])}`;
  } else if (!x["ja"] && !gleich(x["Modellwert"], modellwert)) {
    x["Status"] = `prüfen: Modellwert jetzt ${zeige(modellwert)}`;
  } else {
    ziel[feld] = x["Eingabe"];
    if (x["offen"]) ziel["Hinweis " + feld] = " (neu übernommen)";
    x["Status"] = UEBERNOMMEN;
  }
}

/** Eingaben in die Materialliste setzen. Ergebnis: bisherige Eingaben, die nicht mehr passen. */
function setzeMaterialEingaben(materialien: Zeile[], eingang: Eingang): Zeile[] {
  const bisherige = sammleEingaben(eingang.materialliste, "Materialliste")
    .filter((x) => x["Feld"] !== "Eigenes Material");
  const offene = eingang.liste.filter((x) => x["Bereich"] === "Materialliste" && x["offen"]);
  for (const x of bisherige.concat(offene)) {
    const feld = text(x["Feld"]);
    let material = materialien.find((m) => gleichText(m["Material"], x["Bezeichnung"]));
    if (feld === "Eigenes Material") {
      if (!material) {
        material = {
          "Material": x["Bezeichnung"], "Herkunft": "Benutzer", "Materialklasse": x["Eingabe"],
          "Hinweis Eigenes Material": " (neu übernommen)",
        };
        materialien.push(material);
      }
      x["Status"] = UEBERNOMMEN;
    } else if (!material || !(feld in ML_EINGABEN)) {
      x["Status"] = "nicht gefunden: Material anpassen und mit ja bestätigen";
    } else if (!x["offen"] && !material["Im Modell"]) {
      material[feld] = x["Eingabe"];  // Material zurzeit nicht im Modell: Eingabe aufbewahren
      x["Status"] = UEBERNOMMEN;
    } else {
      setzeEingabe(x, material, ML_EINGABEN[feld] === "" ? "" : material[ML_EINGABEN[feld]] || "");
    }
  }
  return bisherige.filter((x) => x["Status"] !== UEBERNOMMEN);
}

/**
 * Eingaben in den Bauteilkatalog setzen. Der Typ wird über den Namen gefunden, sonst über die Typ-ID
 * aus Revit; die Schicht über ihr Material und das Vorkommen, nicht über die Nummer. So landet eine
 * Eingabe nie auf einer anderen Schicht, wenn im Modell eine Schicht dazukommt oder wegfällt.
 * Ergebnis: bisherige Eingaben, die nicht mehr passen.
 */
function setzeKatalogEingaben(katalog: Zeile[], eingang: Eingang): Zeile[] {
  const bisherige = sammleEingaben(eingang.katalog, "Bauteilkatalog");
  for (const x of bisherige) {  // Zahl der Bauteile wie in der Liste; "ja" bestätigt die heutige
    const alt = eingang.liste.find((y) => y["aktiv"] && !y["ja"] && kennzeichen(y) === kennzeichen(x));
    if (alt) x["Bauteile"] = alt["Bauteile"];
  }
  const offene = eingang.liste.filter((x) => x["Bereich"] === "Bauteilkatalog" && x["offen"]);
  for (const x of bisherige.concat(offene)) {
    const feld = text(x["Feld"]);
    const nachName = katalog.filter((k) => gleichText(k["Bauteiltyp"], x["Bezeichnung"]));
    const nachId = katalog.filter((k) => text(x["Typ-ID"]) !== "" && k["Typ-ID"] === text(x["Typ-ID"]));
    const typ = nachName.length ? nachName : nachId;
    const schichten = typ.filter((k) => gleichText(k["Material Modell"], x["Schicht"]));
    const [nr, von] = text(x["Vorkommen"]).split(" von ").map((n) => Number(n));
    if (!(feld in KB_EINGABEN) || typ.length === 0) {
      x["Status"] = "nicht gefunden: Bauteiltyp anpassen und mit ja bestätigen";
    } else if (schichten.length === 0) {
      x["Status"] = "nicht gefunden: Schicht anpassen und mit ja bestätigen";
    } else if (von !== schichten.length && !x["ja"]) {
      x["Status"] = `prüfen: Material kommt jetzt ${schichten.length}-mal vor, vorher ${von || 1}-mal`;
    } else {
      const k = schichten[Math.min(schichten.length, nr || 1) - 1];
      setzeEingabe(x, k, KB_EINGABEN[feld] === "" ? "" : k[KB_EINGABEN[feld]]);
      if (x["Status"] !== UEBERNOMMEN) continue;
      if (!nachName.length) {
        k["Hinweis " + feld] = text(k["Hinweis " + feld]) + ` (Typ hiess ${x["Bezeichnung"]})`;
      }
      k["Bauteile " + feld] = x["ja"] ? "" : x["Bauteile"];
    }
  }
  return bisherige.filter((x) => x["Status"] !== UEBERNOMMEN);
}

/** Neue Liste: die aktiven Eingaben, darunter alles, was noch zu entscheiden ist. */
function baueListe(aktiv: Zeile[], unpassend: Zeile[], eingang: Eingang, datei: Wert): Zeile[] {
  // Seit dem letzten Lauf von Hand geleerte Felder melden
  const vorhanden = sammleEingaben(eingang.materialliste, "Materialliste")
    .concat(sammleEingaben(eingang.katalog, "Bauteilkatalog")).map((x) => kennzeichen(x));
  for (const x of eingang.liste) {
    if (x["aktiv"] && x["Bereich"] !== "Projekt" && vorhanden.indexOf(kennzeichen(x)) < 0) {
      x["Status"] = ENTFERNT;
    }
  }
  // Je Eingabe zählt die neueste Zeile. Gilt am selben Ort schon eine andere, bleibt nur der Hinweis
  const offen = eingang.liste.concat(unpassend)
    .filter((x) => !/^(aktiv|übernommen)/.test(text(x["Status"])));
  const letzte = offen.filter((x, i) => {
    const gilt = aktiv.find((a) => kennzeichen(a) === kennzeichen(x));
    return !offen.slice(i + 1).some((y) => kennzeichen(y) === kennzeichen(x))
      && (!gilt || (text(x["Status"]).startsWith("nicht übernommen")
        && !gleich(gilt["Eingabe"], x["Eingabe"])));
  });
  return aktiv.concat(letzte).map((x) => {
    x["Modell"] = text(x["Modell"]) || datei;
    x["Mappe"] = eingang.mappe;
    x["Übernehmen (ja)"] = "";
    return x;
  });
}

// =============================================================================
// 6 Rechnen (ohne Excel)
// =============================================================================

interface Ergebnis {
  materialien: Zeile[];
  katalog: Zeile[];
  masterliste: Zeile[];
  eingaben: Zeile[];
  meldungen: string[];
}

function rechne(eingang: Eingang, modell: Modell): Ergebnis {
  const s = eingang.einstellungen;

  // 1. Bauteile: Volumen, Fläche, Lebensdauer
  modell.bauteile.forEach((b) => berechneBauteil(b, s, eingang.anhangC));

  // 2. Materialliste und Bauteilkatalog: Modellwerte, dann die Eingaben darüber
  const materialien = baueMaterialliste(eingang, modell);
  const unpassend = setzeMaterialEingaben(materialien, eingang);
  materialien.forEach((m, i) => {
    m["Material-Nr"] = i + 1;
    setzeKennwerte(m, eingang.kbob, s);
  });
  const katalog = baueKatalog(modell.teile);
  setzeKatalogEingaben(katalog, eingang).forEach((x) => unpassend.push(x));

  // 3. Masterliste. Sie zählt zugleich die Summen für Katalog, Bauteile und Materialliste zusammen
  const masterliste = baueMasterliste(modell.teile, materialien, katalog, s);
  modell.bauteile.forEach((b) => pruefeBauteil(b, s));

  // 4. Liste der Eingaben
  const aktiv = eingang.projekt.concat(sammleEingaben(materialien, "Materialliste"),
    sammleEingaben(katalog, "Bauteilkatalog"));
  const eingaben = baueListe(aktiv, unpassend, eingang, modell.kennzahlen["LCA_Imp_Datei"]);

  // 5. Kurzfassung
  const anzahl = (muster: RegExp) => eingaben.filter((x) => muster.test(text(x["Status"]))).length;
  const pruefen = anzahl(/^(prüfen|nicht gefunden|nicht übernommen)/);
  const andereZahl = anzahl(/statt \d+ Bauteile/);
  const total = (spalte: string, durch: number) =>
    (masterliste.reduce((summe, r) => summe + zahl(r[spalte]), 0) / durch).toFixed(3);
  const masse = modell.bauteile.reduce((summe, b) => summe + zahl(b["Masse (kg)"]), 0) / 1000;
  return {
    materialien, katalog, masterliste, eingaben,
    meldungen: [
      `Eingaben: ${aktiv.length} aktiv, ${anzahl(/neu übernommen/)} neu übernommen, `
        + `${pruefen} zu prüfen`
        + (andereZahl ? `, ${andereZahl} gelten für eine andere Zahl Bauteile` : "")
        + (pruefen + andereZahl ? " (Blatt Annahmen)" : ""),
      `Masterliste: ${masterliste.length} Zeilen, Bauteile: ${modell.bauteile.length}, `
        + `Katalog: ${katalog.length}, Materialliste: ${materialien.length}`,
      `THG ${total("THG (kg CO2e)", 1000)} t CO2e, Masse ${masse.toFixed(3)} t, `
        + `UBP ${total("UBP", 1e6)} Mio., PEnr ${total("PEnr (kWh)", 1000)} MWh, `
        + `C biogen ${total("C biogen (kg C)", 1000)} t`,
    ],
  };
}

// -----------------------------------------------------------------------------
// 6.1 Bauteile
// -----------------------------------------------------------------------------

/** Volumen, Fläche, Dicke und Lebensdauer eines Bauteils. Sp_...: Rohwerte aus dem Export. */
function berechneBauteil(b: Zeile, s: Zeile, anhangC: Zeile[]) {
  const qto = gleichText(s["LCA_Mengenquelle"], "Qto");  // sonst Revit
  const brutto = gleichText(s["LCA_Vol_Basis"], "brutto");
  // Grösster Wert aller Spalten mit diesem Anfang: Qto steht je nach Klasse in einer anderen
  const groesster = (muster: RegExp) => positiv(Math.max(0, ...Object.keys(b)
    .filter((k) => muster.test(k)).map((k) => zahl(b[k]))));

  // Volumen: die gewählte Quelle, sonst die andere als Ersatz
  const revit = num(b["Sp_VolRevit"]);
  const netto = groesster(/^Sp_QNet/);
  const qBrutto = groesster(/^Sp_QGross/);
  const mitBrutto = brutto && qBrutto !== null;
  const ausQto = {
    quelle: mitBrutto ? "Qto brutto" : "Qto netto", wert: mitBrutto ? qBrutto : netto,
    ersatz: !qto || (brutto && !mitBrutto),
  };
  const ausRevit = { quelle: "Revit", wert: revit, ersatz: qto };
  const volumen = (qto ? [ausQto, ausRevit] : [ausRevit, ausQto]).find((v) => v.wert !== null)
    || { quelle: "fehlt", wert: null, ersatz: false };

  // Fläche: Qto nach Klasse (netto oder brutto), sonst Revit
  const art = b["Klasse"] === "IfcSlab" ? "Slab" : b["Klasse"] === "IfcWall" ? "Wall"
    : b["Klasse"] === "IfcCovering" ? "Cov" : "";
  const flNetto = positiv(num(b["Sp_FlNet" + art]));
  const flBrutto = positiv(num(b["Sp_FlGross" + art]));
  const flQto = art === "" ? null : brutto && flBrutto !== null ? flBrutto : flNetto;
  const flRevit = positiv(num(b["Sp_FlRevit"]));

  const ebkp = text(b["Sp_eBKP_Nr"]);
  Object.assign(b, {
    "Name": b["Sp_Name"], "Geschoss": b["Sp_Geschoss"], "Haus": text(b["Sp_Haus"]) || NZ,
    "eBKP-H Nr": ebkp || NZ, "eBKP-H Bezeichnung": ebkp ? b["Sp_eBKP_Bez"] : NZ,
    "Bauteiltyp": b["Sp_TypName"], "Typ-ID": text(b["Sp_TypID"]),
    "Volumen Revit (m3)": leer(revit), "Volumen Qto (m3)": leer(netto),
    "Volumen Qto brutto (m3)": leer(qBrutto), "Volumen verwendet (m3)": leer(volumen.wert),
    "Quelle Volumen": volumen.quelle, "Ersatzquelle verwendet": volumen.ersatz ? "Ja" : "Nein",
    "Abweichung Revit zu Qto": revit !== null && netto !== null ? revit / netto - 1 : "",
    "Fläche (m2)": leer(qto && flQto !== null ? flQto : flRevit !== null ? flRevit : flQto),
    "Fläche Qto (m2)": leer(flQto),
    "Bauteildicke Modell (m)": leer(groesster(/^Sp_(WandBreite|DickeDefault|Dicke)$/)),
    "Bewehrungsgehalt (kg/m3)": leer(num(b["Sp_Bewehrung"])),
    "Lebensdauer Modell (a)": b["Sp_Lebensdauer"],
    "Lebensdauer Anhang C (a)":
      leer(lebensdauerAnhangC(ebkp, anhangC, text(s["LCA_Amort_Variante"]))),
  });
  for (const summe of ["Anzahl Materialzeilen", "Summe Volumenanteile", "Bewehrbare Zeilen",
    "Masse (kg)", "THG (kg CO2e)", "UBP", "PEnr (kWh)", "C biogen (kg C)",
    "THG pro Jahr (kg CO2e/a)"]) b[summe] = 0;
}

/**
 * Lebensdauer nach SIA 2032 Anhang C für eine eBKP-H-Nummer, z.B. "C02.01.01". Es gilt die genauste
 * Gruppe, die die Nummer einschliesst (hier "C02.01"). Gibt es keine, gelten die Gruppen darunter.
 * Bei mehreren entscheidet die Einstellung: kürzeste, längste oder Mittelwert.
 */
function lebensdauerAnhangC(ebkp: string, anhangC: Zeile[], variante: string): number | null {
  if (ebkp === "") return null;
  const nummer = ebkp.toLowerCase();
  const gruppe = (r: Zeile) => text(r["eBKP-H Gruppe"]).toLowerCase();
  const darueber = anhangC.filter((r) => gruppe(r) !== "" && (nummer + ".").startsWith(gruppe(r) + "."));
  const genauste = Math.max(...darueber.map((r) => gruppe(r).length));
  const gilt = darueber.length > 0 ? darueber.filter((r) => gruppe(r).length === genauste)
    : anhangC.filter((r) => nummer.length >= 3 && gruppe(r).startsWith(nummer));
  const jahre = gilt.map((r) => num(r["Amortisationszeit (a)"])).filter((j): j is number => j !== null);
  if (jahre.length === 0) return null;
  if (gleichText(variante, "kürzeste")) return Math.min(...jahre);
  if (gleichText(variante, "längste")) return Math.max(...jahre);
  return jahre.reduce((a, b) => a + b, 0) / jahre.length;
}

/** Vergleiche und Prüfhinweise eines Bauteils, nachdem die Masterliste gerechnet ist. */
function pruefeBauteil(b: Zeile, s: Zeile) {
  const prozent = (x: number) => (x * 100).toFixed(1) + "%";
  const summeDicke = num(b["Summe Schichtdicke (m)"]);
  const dicke = num(b["Bauteildicke Modell (m)"]);
  const flaecheQto = num(b["Fläche Qto (m2)"]);
  const volumen = positiv(num(b["Volumen verwendet (m3)"]));
  const teiler = dicke !== null ? dicke : summeDicke;

  const abwDicke = dicke !== null && summeDicke !== null ? summeDicke - dicke : null;
  const flaeche = flaecheQto !== null && volumen !== null && teiler ? volumen / teiler : null;
  const abwFlaeche = flaecheQto !== null && flaeche !== null ? flaeche / flaecheQto - 1 : null;
  const abwVolumen = num(b["Abweichung Revit zu Qto"]);
  b["Abweichung Dicke (m)"] = leer(abwDicke);
  b["Fläche Volumen/Dicke (m2)"] = leer(flaeche);
  b["Abweichung Fläche"] = leer(abwFlaeche);

  const h: string[] = [];
  if (b["Quelle Volumen"] === "fehlt") h.push("Kein Volumen");
  if (b["Ersatzquelle verwendet"] === "Ja") h.push("Ersatzquelle Volumen: " + b["Quelle Volumen"]);
  if (abwVolumen !== null && Math.abs(abwVolumen) > zahl(s["LCA_Tol_Vol"])) {
    h.push("Volumenabweichung Revit/Qto " + prozent(abwVolumen));
  }
  if (abwDicke !== null && Math.abs(abwDicke) > zahl(s["LCA_Tol_Dicke"])) {
    h.push("Schichtdicken weichen ab (" + (abwDicke * 1000).toFixed(0) + " mm)");
  }
  if (abwFlaeche !== null && Math.abs(abwFlaeche) > zahl(s["LCA_Tol_Flaeche"])) {
    h.push("Fläche Qto weicht von Volumen/Dicke ab " + prozent(abwFlaeche));
  }
  if (b["Anzahl Materialzeilen"] === 0) h.push("Keine Materialzuordnung");
  else if (Math.abs(zahl(b["Summe Volumenanteile"]) - 1) > 0.001) {
    h.push(b["Dicke geändert"] ? "Volumenanteile durch Eingabe der Schichtdicke geändert"
      : "Volumenanteile ungleich 100%");
  }
  if (b["Haus"] === NZ) h.push("Haus nicht zugeordnet");
  if (b["eBKP-H Nr"] === NZ) h.push("eBKP-H nicht zugeordnet");
  if (b["Bewehrung fehlt"]) h.push("Bewehrungsgehalt fehlt");
  if (b["Hinweis Material"]) h.push("Material: siehe Masterliste");
  b["Prüfhinweis"] = h.join("; ") || "OK";
}

// -----------------------------------------------------------------------------
// 6.2 Materialliste
// -----------------------------------------------------------------------------

/** Materialien: die bisherigen in ihrer Reihenfolge, dann neue des Modells, dann die Vorgaben. */
function baueMaterialliste(eingang: Eingang, modell: Modell): Zeile[] {
  const s = eingang.einstellungen;
  const materialien: Zeile[] = [];
  const material = (name: string, herkunft: string): Zeile => {
    let m = materialien.find((x) => gleichText(x["Material"], name));
    if (!m) {
      m = { "Material": name, "Herkunft": herkunft };
      materialien.push(m);
    }
    return m;
  };
  for (const alt of eingang.materialliste) {
    const name = text(alt["Material"]).trim();
    if (name === "") continue;
    const m = material(name, text(alt["Herkunft"]) || "Benutzer");
    if (m["Herkunft"] === "Benutzer") m["Materialklasse"] = alt["Materialklasse"];
  }
  for (const neu of modell.materialien) {
    const m = material(text(neu["Material"]), "Modell");
    if (!m["Im Modell"]) Object.assign(m, neu, { "Herkunft": "Modell", "Im Modell": "Ja" });
  }
  // Armierungsstahl, Holzständer und Schalung kommen aus den Einstellungen, wenn das Modell sie nicht hat
  const vorgabe = (kbobName: string, zweck: string) => {
    if (kbobName === "" || materialien.some((m) => m["Im Modell"]
      && gleichText(m["KBOB-Bezeichnung Modell"], kbobName))) return;
    const m = material(kbobName, "");
    if (m["Im Modell"]) return;
    m["Herkunft"] = `Annahmen (${zweck})`;
    m["Vorgabe"] = kbobName;
    m["Im Modell"] = "Ja";
  };
  vorgabe(text(s["LCA_Bew_Stahl"]), "Bewehrung");
  vorgabe(text(s["LCA_Holz_Material"]), "Holzständer");
  if (gleichText(s["LCA_Schalung_Aktiv"], "Ja")) vorgabe(text(s["LCA_Schalung_Material"]), "Schalung");
  return materialien;
}

/** Verwendete Kennwerte. Reihenfolge: Eingabe > KBOB-Wahl > Modell > KBOB über ID oder Vorgabe. */
function setzeKennwerte(m: Zeile, kbob: Zeile[], s: Zeile) {
  const nachName = (name: Wert) => (text(name) === "" ? undefined
    : kbob.find((e) => gleichText(e["Bezeichnung"], name)));
  const id = text(m["KBOB-ID Modell"]);
  const wahl = nachName(m["KBOB-Material (Wahl)"]);
  const nachId = id === "" ? undefined : kbob.find((e) => idText(e["ID-Nr"]) === idText(id));
  const vorgabe = nachName(m["Vorgabe"]);
  const liste = "KBOB " + kbobVersion(s);

  // Den ersten vorhandenen Wert nehmen und seine Quelle merken
  const quellen: string[] = [];
  const waehle = (eingabe: Wert, modellwert: number | null,
    ausKbob: (e: Zeile) => number | null): { wert: number | null; eintrag?: Zeile } => {
    const k = [
      { quelle: "Eingabe", wert: num(eingabe) },
      { quelle: liste + " (Wahl)", wert: wahl ? ausKbob(wahl) : null, eintrag: wahl },
      { quelle: "Modell", wert: modellwert },
      { quelle: liste + " (Modell-ID)", wert: nachId ? ausKbob(nachId) : null, eintrag: nachId },
      { quelle: liste + " (Annahmen)", wert: vorgabe ? ausKbob(vorgabe) : null, eintrag: vorgabe },
    ].find((x) => x.wert !== null);
    if (!k) return { wert: null };
    quellen.push(k.quelle);
    return k;
  };

  // Mengenbezug: "Volumen" (Masse über die Rohdichte) oder "Fläche" (über das Flächengewicht).
  // Ein KBOB-Eintrag mit kg/m2 ergibt Fläche, eine Rohdichte im Modell ergibt Volumen.
  const modellDichte = positiv(num(m["Dichte Modell (kg/m3)"]));
  const eintrag = wahl || (modellDichte !== null ? undefined : nachId || vorgabe);
  const bezug = text(m["Mengenbezug (Wahl)"])
    || (eintrag && eintrag["Einheit Rohdichte"] === "kg/m2" ? "Fläche" : "Volumen");
  const volumen = bezug !== "Fläche";
  const dichteAus = (e: Zeile) => ((text(e["Einheit Rohdichte"]) || "kg/m3") === (volumen ? "kg/m3" : "kg/m2")
    ? positiv(zahlAusText(e["Rohdichte (kg/m3)"])) : null);
  const dichte = volumen ? waehle(m["Dichte Eingabe (kg/m3)"], modellDichte, dichteAus).wert : null;
  const gewicht = volumen ? null : waehle(m["Flächengewicht Eingabe (kg/m2)"], null, dichteAus).wert;

  // Faktoren. Der KBOB-Eintrag, aus dem sie stammen, bestimmt, ob sie je kg oder je m2 gelten
  let jeM2 = false;
  const faktor = (groesse: string, einheit: string): number | null => {
    const f = waehle(m[`${groesse} Eingabe (${einheit})`], num(m[`${groesse} Modell (${einheit})`]),
      (e) => zahlAusText(e[`${groesse} (${einheit})`]));
    if (f.eintrag) jeM2 = f.eintrag["Bezug"] === "m2";
    m[`${groesse} (${einheit})`] = leer(f.wert);
    return f.wert;
  };
  const thg = faktor("THG", "kg CO2e/kg");
  faktor("PEnr", "kWh/kg");
  const ubp = faktor("UBP", "UBP/kg");
  const kbobC = wahl || nachId || vorgabe;  // biogener Kohlenstoff steht nie im Modell
  const c = num(m["C biogen Eingabe (kg C/kg)"]);

  const benutzt = wahl || (id !== "" ? undefined : vorgabe);
  const bezeichnung = benutzt ? benutzt["Bezeichnung"] : m["KBOB-Bezeichnung Modell"];
  const relevant = !LUFT.some((l) => gleichText(l, m["Material"]));
  const bewehrbar = BETON.some((k) => gleichText(k, m["Materialklasse"]))
    && !enthaelt(bezeichnung, s["LCA_Kennung_Mager"]);
  // Plausibel ist UBP/THG zwischen 100 und 10'000, ausserhalb ist meist ein Kennwert falsch
  const auffaellig = thg !== null && thg > 0 && ubp !== null && (ubp / thg < 100 || ubp / thg > 10000);
  Object.assign(m, {
    "Im Modell": m["Im Modell"] || "Nein",
    "KBOB-ID": benutzt ? benutzt["ID-Nr"] : id, "KBOB-Bezeichnung": bezeichnung,
    "Mengenbezug Modell": modellDichte !== null ? "Volumen" : "", "Mengenbezug": bezug,
    "Faktoren je": jeM2 ? "m2" : "kg", "Dichte (kg/m3)": leer(dichte),
    "Flächengewicht (kg/m2)": leer(gewicht),
    "C biogen (kg C/kg)": c !== null ? c
      : kbobC ? zahlAusText(kbobC["Biogener Kohlenstoff (kg C/kg)"]) || 0 : 0,
    "Quelle Kennwerte": ohneDoppelte(quellen).join("; ") || "–",
    "Bilanzrelevant": relevant ? "Ja" : "Nein", "Bewehrbar": bewehrbar ? "Ja" : "Nein",
    "Holzständer": "Nein", "Zeilen in Masterliste": 0, "Volumen in Masterliste (m3)": 0,
    "Status": !relevant ? "Nicht bilanzrelevant" : thg === null ? "Kennwerte fehlen"
      : volumen && !positiv(dichte) ? "Dichte fehlt"
      : !volumen && !jeM2 && gewicht === null ? "Flächengewicht fehlt"
      : auffaellig ? "Faktor prüfen" : "OK",
  });
}

// -----------------------------------------------------------------------------
// 6.3 Bauteilkatalog
// -----------------------------------------------------------------------------

/**
 * Bauteilkatalog: eine Zeile je Bauteiltyp × Position im Aufbau, mit den Modellwerten des ersten
 * Bauteils. Lebensdauer und Bewehrungsgehalt können sich je Bauteil unterscheiden ("uneinheitlich").
 * Vorkommen: das wievielte gleiche Material im Aufbau, z.B. "1 von 2".
 */
function baueKatalog(teile: Teil[]): Zeile[] {
  const nachSchluessel: { [schluessel: string]: Zeile } = {};
  for (const t of teile) {
    const b = t.bauteil;
    const k = nachSchluessel[t.schluessel] || {
      "Schlüssel": t.schluessel, "eBKP-H Nr": b["eBKP-H Nr"],
      "eBKP-H Bezeichnung": b["eBKP-H Bezeichnung"], "Bauteiltyp": b["Katalog-Typ"], "Nr": t.nr,
      "Komponente": t.komponente, "Im Modell": "Ja", "Material Modell": t.material,
      "Schichtdicke Modell (m)": leer(t.dicke), "Typ-ID": b["Typ-ID"],
      "Lebensdauer Anhang C (a)": b["Lebensdauer Anhang C (a)"],
      "Anzahl Bauteile": 0, "Volumen Material (m3)": 0, "Bewehrungsgehalt (kg/m3)": "",
    };
    nachSchluessel[t.schluessel] = k;
    merke(k, "Lebensdauer Modell (a)", b["Lebensdauer Modell (a)"], "uneinheitlich");
    merke(k, "Bewehrungsgehalt Modell (kg/m3)", b["Bewehrungsgehalt (kg/m3)"], "uneinheitlich");
  }
  const katalog = Object.keys(nachSchluessel).map((s) => nachSchluessel[s]).sort((a, b) =>
    text(a["eBKP-H Nr"]).localeCompare(text(b["eBKP-H Nr"]))
    || text(a["Bauteiltyp"]).localeCompare(text(b["Bauteiltyp"])) || zahl(a["Nr"]) - zahl(b["Nr"]));
  for (const k of katalog) {
    const gleiche = katalog.filter((x) => x["Bauteiltyp"] === k["Bauteiltyp"]
      && gleichText(x["Material Modell"], k["Material Modell"]));
    k["Vorkommen"] = `${gleiche.indexOf(k) + 1} von ${gleiche.length}`;
  }
  return katalog;
}

/** Wert eintragen; steht schon ein anderer dort, stattdessen den Ersatztext. */
function merke(zeile: Zeile, spalte: string, wert: Wert, ersatz: string) {
  zeile[spalte] = !(spalte in zeile) || zeile[spalte] === wert ? wert : ersatz;
}

// -----------------------------------------------------------------------------
// 6.4 Masterliste
// -----------------------------------------------------------------------------

/** Mengen einer Zeile der Masterliste (null = unbekannt). */
interface Menge {
  volumen: number | null;
  flaeche: number | null;
  dichte: number | null;
  masse: number | null;
}

/** Masterliste: je Teil eine Hauptzeile, dazu Bewehrung, Holzständer und Schalung. */
function baueMasterliste(teile: Teil[], materialien: Zeile[], katalog: Zeile[], s: Zeile): Zeile[] {
  const zeilen: Zeile[] = [];
  const nachName: { [name: string]: Zeile } = {};
  for (const m of materialien) nachName[text(m["Material"]).toLowerCase()] = m;
  const nachSchluessel: { [schluessel: string]: Zeile } = {};
  for (const k of katalog) nachSchluessel[text(k["Schlüssel"])] = k;
  // Material aus den Einstellungen: im Modell mit dieser KBOB-Bezeichnung, sonst mit diesem Namen
  const vorgabe = (name: Wert) => materialien.find((m) => m["Im Modell"] === "Ja"
    && text(name) !== "" && gleichText(m["KBOB-Bezeichnung Modell"], name))
    || nachName[text(name).toLowerCase()];
  const stahl = vorgabe(s["LCA_Bew_Stahl"]);
  const holz = vorgabe(s["LCA_Holz_Material"]);
  const platte = gleichText(s["LCA_Schalung_Aktiv"], "Ja") ? vorgabe(s["LCA_Schalung_Material"]) : undefined;

  summiereAufbau(teile);
  for (const t of teile) {
    const b = t.bauteil;
    const k = nachSchluessel[t.schluessel];
    const hinweise: string[] = [];

    // a) Material: eine Wahl im Bauteilkatalog ersetzt das Material des Modells
    const wahl = nachName[text(k["Material (Wahl)"]).toLowerCase()];
    const material = wahl || nachName[t.material.toLowerCase()];
    if (!wahl && text(k["Material (Wahl)"]) !== "") {
      hinweise.push("Katalog-Material nicht in Materialliste");
    }

    // b) Anteil am Bauteil, Lebensdauer, Bewehrungsgehalt, Holzständeranteil
    const anteil = berechneAnteil(t, num(k["Schichtdicke Eingabe (m)"]));
    const [jahre, quelleJahre] = lebensdauer(k, b, s);
    const eingabeBew = num(k["Bewehrungsgehalt Eingabe (kg/m3)"]);
    const gehalt = eingabeBew !== null ? eingabeBew : num(b["Bewehrungsgehalt (kg/m3)"]);
    const h = holzanteil(k);
    if (h === null) hinweise.push("Holzständeranteil ungültig (0 bis 100 %)");
    const holzTeil = h || 0;
    const bewehrbar = !!material && material["Bewehrbar"] === "Ja";
    const bewehrt = bewehrbar && gleichText(s["LCA_Bew_Aktiv"], "Ja");

    // Zeile anhängen: gemeinsame Angaben, Wirkung und Summen macht masterZeile
    const neueZeile = (komponente: string, mat: Zeile | undefined, menge: Menge, hinweis: string) => {
      const r = masterZeile(t, komponente, mat, menge, jahre);
      r["Quelle Lebensdauer"] = quelleJahre;
      r["Prüfhinweis"] = hinweis;
      zeilen.push(r);
      return r;
    };

    // c) Hauptzeile: Volumen und Fläche ohne den Anteil der Holzständer
    const flaechenMaterial = !!material && material["Mengenbezug"] === "Fläche";
    const relevant = !!material && material["Bilanzrelevant"] === "Ja";
    const volumen = mal(anteil.volumen, 1 - holzTeil);
    const flaeche = mal(anteil.flaeche, 1 - holzTeil);
    const dichte = material && relevant && !flaechenMaterial
      ? positiv(num(material["Dichte (kg/m3)"])) : null;
    const gewicht = material && relevant && flaechenMaterial
      ? num(material["Flächengewicht (kg/m2)"]) : null;
    const masse = flaechenMaterial ? mal(flaeche, gewicht) : mal(volumen, dichte);
    pruefeTeil(t, material, anteil, hinweise);
    if (bewehrt && gehalt === null) {
      hinweise.push("Bewehrungsgehalt fehlt");
      b["Bewehrung fehlt"] = true;
    }
    if (hinweise.length) b["Hinweis Material"] = true;
    Object.assign(neueZeile(t.komponente, material, { volumen, flaeche, dichte, masse },
      hinweise.join("; ") || "OK"), {
      "Material Modell": t.material, "Quelle Material": wahl ? "Katalog" : "Modell",
      "Bewehrbar": bewehrbar ? "Ja" : "Nein", "Schichtdicke Modell (m)": leer(t.dicke),
      "Schichtdicke (m)": leer(anteil.dicke), "Anteilsmethode": anteil.methode,
      "Volumenanteil": anteil.anteil,
    });

    // d) Bewehrung: Bewehrungsgehalt × Volumen der Schicht
    if (bewehrt && anteil.volumen !== null && gehalt !== null && gehalt > 0) {
      neueZeile("Bewehrung", stahl,
        { volumen: null, flaeche: null, dichte: null, masse: gehalt * anteil.volumen },
        stahl && stahl["THG (kg CO2e/kg)"] !== "" ? "OK" : "Armierungsstahl ohne Kennwerte");
    }

    // e) Holzständer: ihr Anteil an der Schicht als Holz
    if (holzTeil > 0 && material) material["Holzständer"] = "Ja";
    if (holzTeil > 0 && anteil.volumen !== null) {
      const v = anteil.volumen * holzTeil;
      const d = holz ? num(holz["Dichte (kg/m3)"]) : null;
      neueZeile("Holzständer", holz, { volumen: v, flaeche: null, dichte: d, masse: mal(v, d) },
        d === null ? "Holz ohne Dichte" : "OK");
    }

    // f) Schalung: einmal je Bauteil, bei der ersten Betonschicht. Die Platten bleiben nicht im
    //    Gebäude: kein Volumen und kein biogener Kohlenstoff
    const seiten = schalungsSeiten(b, s);
    const nutzungen = zahl(s["LCA_Schalung_Nutzungen"]);
    if (platte && seiten > 0 && bewehrbar && !b["geschalt"]) {
      b["geschalt"] = true;
      const v = nutzungen > 0 ? mal(num(b["Fläche (m2)"]),
        seiten * zahl(s["LCA_Schalung_Dicke"]) / nutzungen) : null;
      const d = num(platte["Dichte (kg/m3)"]);
      const r = neueZeile("Schalung", platte,
        { volumen: null, flaeche: null, dichte: d, masse: mal(v, d) },
        v === null ? "Keine Fläche"
          : d === null || platte["THG (kg CO2e/kg)"] === "" ? "Schalung ohne Kennwerte" : "OK");
      r["C biogen-Faktor (kg C/kg)"] = 0;
      r["C biogen (kg C)"] = 0;
    }

    // g) Verwendete Werte im Bauteilkatalog zeigen
    k["Anzahl Bauteile"] = zahl(k["Anzahl Bauteile"]) + 1;
    k["Volumen Material (m3)"] = zahl(k["Volumen Material (m3)"]) + (volumen || 0);
    k["Material"] = material ? material["Material"] : t.material;
    k["Schichtdicke (m)"] = leer(anteil.dicke);
    k["Holzständeranteil (%)"] = holzTeil;
    merke(k, "Lebensdauer (a)", jahre, "je Bauteil");
    if (bewehrbar) {
      if (k["Bewehrungsgehalt (kg/m3)"] === "") delete k["Bewehrungsgehalt (kg/m3)"];
      merke(k, "Bewehrungsgehalt (kg/m3)", leer(gehalt), "je Bauteil");
    }
    b["Summe Volumenanteile"] = zahl(b["Summe Volumenanteile"]) + anteil.anteil;
    if (bewehrbar) b["Bewehrbare Zeilen"] = zahl(b["Bewehrbare Zeilen"]) + 1;
    if (anteil.dicke !== t.dicke) b["Dicke geändert"] = true;
  }
  summiere(zeilen, teile, nachName);
  return zeilen;
}

/** Eine Zeile der Masterliste mit Angaben zum Bauteil, Kennwerten und Wirkung. */
function masterZeile(t: Teil, komponente: string, m: Zeile | undefined, menge: Menge, jahre: Wert): Zeile {
  const b = t.bauteil;
  // Wirkung = Masse × Faktor; bei Faktoren je m2 die Schichtfläche × Faktor
  const basis = !m ? null : m["Faktoren je"] === "m2" ? menge.flaeche : menge.masse;
  const wirkung = (faktor: string): Wert => (m ? leer(mal(basis, zahl(m[faktor]))) : "");
  const thg = wirkung("THG (kg CO2e/kg)");
  const r: Zeile = {
    "GlobalId": b["GlobalId"], "Katalog-Schlüssel": t.schluessel, "Nr": t.nr,
    "Bauteiltyp": b["Katalog-Typ"], "Materialdefinition": t.definition, "Komponente": komponente,
    "Quelle Material": "Annahmen", "Bewehrbar": "Nein",
    "Volumen Bauteil (m3)": b["Volumen verwendet (m3)"], "Fläche Bauteil (m2)": b["Fläche (m2)"],
    "Material": m ? m["Material"] : t.material,
    "Volumen Material (m3)": leer(menge.volumen), "Schichtfläche (m2)": leer(menge.flaeche),
    "Dichte (kg/m3)": leer(menge.dichte), "Masse (kg)": leer(menge.masse),
    "THG (kg CO2e)": thg, "UBP": wirkung("UBP (UBP/kg)"), "PEnr (kWh)": wirkung("PEnr (kWh/kg)"),
    "C biogen (kg C)": wirkung("C biogen (kg C/kg)"), "Lebensdauer (a)": jahre,
    "THG pro Jahr (kg CO2e/a)": thg !== "" && zahl(jahre) > 0 ? zahl(thg) / zahl(jahre) : "",
  };
  for (const s of ["Bauteil-Nr", "Klasse", "Name", "Geschoss", "Haus", "eBKP-H Nr",
    "eBKP-H Bezeichnung", "Quelle Volumen"]) r[s] = b[s];
  if (m) Object.assign(r, {
    "Material-Nr": m["Material-Nr"], "Mengenbezug": m["Mengenbezug"], "Faktoren je": m["Faktoren je"],
    "Flächengewicht (kg/m2)": m["Flächengewicht (kg/m2)"],
    "THG-Faktor (kg CO2e/kg)": m["THG (kg CO2e/kg)"], "UBP-Faktor (UBP/kg)": m["UBP (UBP/kg)"],
    "PEnr-Faktor (kWh/kg)": m["PEnr (kWh/kg)"], "C biogen-Faktor (kg C/kg)": m["C biogen (kg C/kg)"],
  });
  return r;
}

/** Zahl der Teile, Summe der Schichtdicken und der Profilflächen je Bauteil. */
function summiereAufbau(teile: Teil[]) {
  for (const { bauteil: b, dicke, profil } of teile) {
    b["Anzahl Materialzeilen"] = zahl(b["Anzahl Materialzeilen"]) + 1;
    if (dicke) b["Summe Schichtdicke (m)"] = zahl(b["Summe Schichtdicke (m)"]) + dicke;
    if (profil !== null && profil > 0) {
      b["Summe Profilfläche"] = zahl(b["Summe Profilfläche"]) + profil;
      b["Teile mit Profilfläche"] = zahl(b["Teile mit Profilfläche"]) + 1;
    }
  }
}

/** Anteil eines Teils am Bauteilvolumen. */
interface Anteil {
  methode: string;
  anteil: number;
  dicke: number | null;    // verwendete Schichtdicke
  flaeche: number | null;
  volumen: number | null;
}

/**
 * Schicht: Schichtfläche = Bauteilvolumen ÷ Summe der Schichtdicken (Öffnungen sind im Volumen
 * abgezogen), ohne Volumen die Bauteilfläche. Volumen = Schichtfläche × Dicke (Eingabe oder Modell).
 * Profil: Anteil nach Profilfläche, ohne Profilflächen gleichmässig. Sonst 100 %.
 */
function berechneAnteil(t: Teil, eingabe: number | null): Anteil {
  const b = t.bauteil;
  const volumen = num(b["Volumen verwendet (m3)"]);
  const flaeche = num(b["Fläche (m2)"]);
  const teile = zahl(b["Anzahl Materialzeilen"]);
  if (t.dicke !== null) {
    const summe = zahl(b["Summe Schichtdicke (m)"]);
    const dicke = eingabe !== null ? eingabe : t.dicke;
    const f = volumen !== null && summe > 0 ? volumen / summe : flaeche;
    return {
      dicke, flaeche: f, volumen: mal(f, dicke),
      methode: (eingabe !== null ? "Schichtdicke (Katalog)" : "Schichtdicke")
        + (volumen === null && f !== null ? ", Bauteilfläche" : ""),
      anteil: volumen !== null && volumen > 0 && f !== null ? f * dicke / volumen
        : summe > 0 ? dicke / summe : 0,
    };
  }
  let methode = "100 %";
  let anteil = 1;
  if (t.komponente === "Profil" && teile > 1) {
    const alle = b["Teile mit Profilfläche"] === teile;
    methode = alle ? "Profilfläche" : "gleichmässig";
    anteil = alle ? (t.profil || 0) / zahl(b["Summe Profilfläche"]) : 1 / teile;
  }
  return { methode, anteil, dicke: null, flaeche: teile === 1 ? flaeche : null, volumen: mal(volumen, anteil) };
}

/** Prüfhinweise zu Material und Menge eines Teils. */
function pruefeTeil(t: Teil, material: Zeile | undefined, a: Anteil, hinweise: string[]) {
  const status = material ? text(material["Status"]) : "Material nicht in Materialliste";
  const flaechenMaterial = !!material && material["Mengenbezug"] === "Fläche";
  if (["OK", "Nicht bilanzrelevant", "Faktor prüfen"].indexOf(status) < 0) hinweise.push(status);
  else if (flaechenMaterial && a.flaeche === null) hinweise.push("Keine Fläche");
  else if (!flaechenMaterial && a.volumen === null) hinweise.push("Kein Volumen");
  else if (!flaechenMaterial && a.dicke === 0 && status !== "Nicht bilanzrelevant") {
    hinweise.push("Schichtdicke 0");
  } else if (a.methode === "gleichmässig") hinweise.push("Anteil geschätzt (gleichmässig)");
  if (a.methode === "100 %" && zahl(t.bauteil["Anzahl Materialzeilen"]) > 1) {
    hinweise.push("Mehrere Materialien zu je 100 %");
  }
}

/** Lebensdauer und ihre Quelle: Eingabe im Katalog > Modell > Anhang C (wenn eingestellt). */
function lebensdauer(k: Zeile, b: Zeile, s: Zeile): [Wert, string] {
  if (num(k["Lebensdauer Eingabe (a)"]) !== null) return [k["Lebensdauer Eingabe (a)"], "Katalog"];
  if (text(b["Lebensdauer Modell (a)"]) !== "") return [b["Lebensdauer Modell (a)"], "Modell"];
  if (enthaelt(s["LCA_Lebensdauer_Quelle"], "Anhang C") && b["Lebensdauer Anhang C (a)"] !== "") {
    return [b["Lebensdauer Anhang C (a)"], "Anhang C"];
  }
  return ["", "fehlt"];
}

/** Holzständeranteil einer Katalogzeile (0 bis 1). Leer = 0; null = ungültige Eingabe. */
function holzanteil(k: Zeile): number | null {
  if (text(k["Holzständeranteil Eingabe (%)"]) === "") return 0;
  const h = num(k["Holzständeranteil Eingabe (%)"]);
  return h !== null && h >= 0 && h <= 1 ? h : null;
}

/** Geschalte Seiten: Betonwand 2, Betondecke 1, sonst 0 (Bodenplatte, vorfabrizierter Typ ...). */
function schalungsSeiten(b: Zeile, s: Zeile): number {
  if (enthaelt(b["Katalog-Typ"], s["LCA_Schalung_Kennung"])) return 0;
  const gruppe = (g: string) => b["eBKP-H Nr"] === NZ || text(b["eBKP-H Nr"]).toUpperCase().startsWith(g);
  if (text(b["Klasse"]).startsWith("IfcWall")) return gruppe("C02") ? 2 : 0;
  return b["Klasse"] === "IfcSlab" && gruppe("C04") ? 1 : 0;
}

/** Zeilen nummerieren und je Bauteil und Material zusammenzählen. */
function summiere(zeilen: Zeile[], teile: Teil[], nachName: { [name: string]: Zeile }) {
  const bauteile: { [id: string]: Zeile } = {};
  for (const t of teile) bauteile[text(t.bauteil["GlobalId"])] = t.bauteil;
  const gezaehlt: { [bauteilMaterial: string]: boolean } = {};
  zeilen.forEach((r, i) => {
    r["Zeile"] = i + 1;
    const paar = r["GlobalId"] + "|" + r["Material"];
    r["Anzahl Bauteile"] = gezaehlt[paar] ? 0 : 1;
    gezaehlt[paar] = true;

    const b = bauteile[text(r["GlobalId"])];
    for (const s of ["Masse (kg)", "THG (kg CO2e)", "UBP", "PEnr (kWh)", "C biogen (kg C)",
      "THG pro Jahr (kg CO2e/a)"]) {
      if (s === "Masse (kg)" && r["Komponente"] === "Schalung") continue;  // bleibt nicht im Gebäude
      b[s] = zahl(b[s]) + zahl(r[s]);
    }
    const m = nachName[text(r["Material"]).toLowerCase()];
    if (!m) return;
    m["Zeilen in Masterliste"] = zahl(m["Zeilen in Masterliste"]) + 1;
    m["Volumen in Masterliste (m3)"] = zahl(m["Volumen in Masterliste (m3)"]) + zahl(r["Volumen Material (m3)"]);
  });
}

// =============================================================================
// 7 Schreiben
// =============================================================================

/**
 * Zeilen in eine Tabelle der Mappe schreiben. Die Tabelle bleibt bestehen, weil Formeln auf sie
 * zeigen, nur ihre Länge ändert sich. Alle Zeilen erhalten das Format der ersten.
 */
function schreibeTabelle(workbook: ExcelScript.Workbook, name: string, spalten: string[],
  zeilen: Zeile[]): ExcelScript.Range {
  const tabelle = workbook.getTable(name);
  const kopf = tabelle ? tabelle.getHeaderRowRange() : undefined;
  if (!tabelle || !kopf || kopf.getValues()[0].join("|") !== spalten.join("|")) {
    throw new Error(`Tabelle ${name} fehlt oder hat andere Spalten als das Script. `
      + "Bitte die Mappe neu aus der aktuellen Vorlage anlegen.");
  }
  // 1. Länge anpassen (mindestens eine Zeile), alte Werte und Formate darunter entfernen
  const anzahl = Math.max(1, zeilen.length);
  const bisher = tabelle.getRowCount();
  if (anzahl < bisher) {
    const rest = kopf.getOffsetRange(anzahl + 1, 0).getResizedRange(bisher - anzahl - 1, 0);
    rest.clear(ExcelScript.ClearApplyTo.contents);
    rest.clear(ExcelScript.ClearApplyTo.formats);
  }
  if (anzahl !== bisher) tabelle.resize(kopf.getResizedRange(anzahl, 0));

  // 2. Format der ersten Zeile nach unten kopieren, dann die Werte in Blöcken schreiben
  const erste = kopf.getOffsetRange(1, 0);
  const daten = erste.getResizedRange(anzahl - 1, 0);
  if (anzahl > 1) {
    erste.getOffsetRange(1, 0).getResizedRange(anzahl - 2, 0)
      .copyFrom(erste, ExcelScript.RangeCopyType.formats);
  }
  const werte = (zeilen.length ? zeilen : [{} as Zeile])
    .map((z) => spalten.map((s) => (z[s] === undefined ? "" : z[s])));
  for (let i = 0; i < werte.length; i += ZEILEN_JE_BLOCK) {
    const block = werte.slice(i, i + ZEILEN_JE_BLOCK);
    erste.getOffsetRange(i, 0).getResizedRange(block.length - 1, 0).setValues(block);
  }
  return daten;
}

/** Bauteilkatalog: dickere Linie über der ersten Zeile jedes Bauteiltyps. */
function trenneBauteiltypen(daten: ExcelScript.Range, katalog: Zeile[]) {
  katalog.forEach((k, i) => {
    if (i === 0 || k["Bauteiltyp"] === katalog[i - 1]["Bauteiltyp"]) return;
    const linie = daten.getRow(i).getFormat().getRangeBorder(ExcelScript.BorderIndex.edgeTop);
    linie.setStyle(ExcelScript.BorderLineStyle.continuous);
    linie.setWeight(ExcelScript.BorderWeight.medium);
  });
}

/** Blatt Projektdaten: ausgewählte Angaben, Geschosse und darunter der ganze Export. */
function schreibeProjekt(workbook: ExcelScript.Workbook, projekt: Projekt) {
  // Welche Spalte des Exports zu welcher Angabe gehört, steht in der Tabelle; mehrere mit " | "
  const angaben = leseTabelle(workbook, "T_Projektdaten");
  for (const a of angaben) {
    const werte = text(a["Spalte im Export"]).split(" | ").map((s) => projekt.werte[s])
      .filter((v) => text(v) !== "").map((v) => projektWert(v));
    const treffer = werte.find((v) => v !== "nicht ausgefüllt");
    a["Wert"] = treffer !== undefined ? treffer : werte.length ? "nicht ausgefüllt" : "";
  }
  schreibeTabelle(workbook, "T_Projektdaten", ["Angabe", "Wert", "Spalte im Export"], angaben);
  schreibeTabelle(workbook, "T_Geschosse", ["Geschoss", "Höhe (m)", "GlobalId"], projekt.geschosse);
  schreibeTabelle(workbook, "T_Projektexport", ["Objekt", "Gruppe", "Merkmal", "Wert", "Einheit"],
    projekt.alle);
  const hinweis = zelle(workbook, "LCA_Projekt_Hinweis");
  if (hinweis) hinweis.setValue(projekt.meldung);
}

/** Womit gerechnet wurde: Einstellungen, Angaben zum Import und gefundene Spalten des Exports. */
function schreibeStand(workbook: ExcelScript.Workbook, eingang: Eingang, modell: Modell, x: ViewerExport) {
  const schreibeSpalte = (tabelle: string, name: string, werte: Wert[]) => {
    const t = workbook.getTable(tabelle);
    const spalte = t ? t.getColumnByName(name) : undefined;
    if (spalte) spalte.getRangeBetweenHeaderAndTotal().setValues(werte.map((w) => [w]));
  };
  modell.kennzahlen["LCA_Mappe_ID"] = eingang.mappe;
  for (const name of Object.keys(modell.kennzahlen)) {
    const range = zelle(workbook, name);
    if (range) range.setValue(modell.kennzahlen[name]);
  }
  // Position jeder Spalte im Export (0 = nicht vorhanden). Bei Materialien die erste Schicht
  schreibeSpalte("T_Spalten", "Spalten-Nr", eingang.spalten.map((r) => {
    const name = text(r["Spaltenname im Export"]);
    if (name === "") return 0;
    return 1 + (gleichText(r["Tabelle"], "Materialien")
      ? x.kopf.findIndex((h) => h.startsWith("IfcMaterial.") && h.endsWith("." + name))
      : x.kopf.findIndex((h) => passt(h, name)));
  }));
  // Zuletzt: was jetzt gilt, ist eingerechnet. Ändert sich danach etwas, meldet die Mappe "veraltet"
  workbook.getApplication().calculate(ExcelScript.CalculationType.full);
  schreibeSpalte("T_Stand", "Letzter Lauf", leseTabelle(workbook, "T_Stand").map((r) => r["Jetzt"]));
}

// =============================================================================
// 8 Hilfsfunktionen
// =============================================================================

/** Zahl oder null. Text gilt nicht als Zahl. */
function num(v: Wert | undefined): number | null {
  return typeof v === "number" && isFinite(v) ? v : null;
}

/** Zahl; leer und Text zählen als 0. */
function zahl(v: Wert | undefined): number {
  return num(v) || 0;
}

/** Zahl auch aus Text ("2250.3"); in der KBOB-Liste stehen Werte teils als Text. */
function zahlAusText(v: Wert | undefined): number | null {
  return typeof v === "string" && v.trim() !== "" ? num(Number(v)) : num(v);
}

/** Nur Werte über 0, sonst null. */
function positiv(v: number | null): number | null {
  return v !== null && v > 0 ? v : null;
}

/** a × b; null, wenn etwas fehlt. */
function mal(a: number | null, b: number | null): number | null {
  return a === null || b === null ? null : a * b;
}

/** Wert für eine Zelle: null wird leer. */
function leer(v: number | null): Wert {
  return v === null ? "" : v;
}

/** Text ("" für keinen Wert). */
function text(v: Wert | undefined): string {
  return v === undefined || v === null ? "" : String(v);
}

/** Text, den Excel nicht in eine Zahl oder ein Datum umwandelt (z.B. die Projektnummer "001"). */
function alsText(v: Wert): Wert {
  return typeof v === "string" && v !== "" ? "'" + v : v;
}

/** Gleicher Text, ohne Gross- und Kleinschreibung. */
function gleichText(a: Wert | undefined, b: Wert | undefined): boolean {
  return text(a).toLowerCase() === text(b).toLowerCase();
}

/** b steht in a, ohne Gross- und Kleinschreibung. Ein leeres b zählt nicht. */
function enthaelt(a: Wert | undefined, b: Wert | undefined): boolean {
  return text(b) !== "" && text(a).toLowerCase().indexOf(text(b).toLowerCase()) >= 0;
}

/** Spaltenname gleich dem Muster; ein "*" im Muster steht für beliebigen Text. */
function passt(name: string, muster: string): boolean {
  const [anfang, ende] = muster.split("*");
  return ende === undefined ? name === muster : name.startsWith(anfang) && name.endsWith(ende);
}

/** Gleicher Wert? Zahlen mit Rundungstoleranz, auch wenn eine davon als Text vorliegt. */
function gleich(a: Wert | undefined, b: Wert | undefined): boolean {
  const x = zahlAusText(a);
  const y = zahlAusText(b);
  if (x !== null && y !== null) return Math.abs(x - y) <= 1e-6 * Math.max(1, Math.abs(x));
  return gleichText(text(a).trim(), text(b).trim());
}

/** Wert für eine Meldung. */
function zeige(v: Wert | undefined): string {
  return typeof v === "number" ? String(Number(v.toPrecision(6))) : text(v) || "leer";
}

/** KBOB-ID vergleichbar machen: "1.002" und "01.002" sind gleich. */
function idText(id: Wert): string {
  return text(id).trim().toLowerCase().split(".")
    .map((t) => (/^\d+$/.test(t) ? String(Number(t)) : t)).join(".");
}

/** Liste ohne Wiederholungen. */
function ohneDoppelte(liste: string[]): string[] {
  return liste.filter((v, i) => liste.indexOf(v) === i);
}
