/*
 * Prüft daten/prozess.js, bevor eine Änderung veröffentlicht wird.
 * Aufruf im Ordner des Repositorys:  node werkzeuge/pruefen.js
 *
 * Fehler   verhindern eine saubere Darstellung und müssen behoben werden.
 * Hinweise sind Empfehlungen (z. B. Gateway ohne Beschriftung der Ausgänge).
 */
'use strict';
const fs = require('fs'), path = require('path'), vm = require('vm');

const wurzel = path.join(__dirname, '..');
const quelle = fs.readFileSync(path.join(wurzel, 'daten', 'prozess.js'), 'utf8');
const ctx = { window: {} };
try { vm.runInNewContext(quelle, ctx, { filename: 'daten/prozess.js' }); }
catch (e) { console.log('FEHLER daten/prozess.js lässt sich nicht lesen: ' + e.message); process.exit(1); }
const P = ctx.window.PROZESS;

let fehler = 0, hinweise = 0;
const F = (...a) => { fehler++; console.log('FEHLER  ', ...a); };
const H = (...a) => { hinweise++; console.log('HINWEIS ', ...a); };

const TYPEN = ['start', 'ende', 'benutzer', 'service', 'skript', 'manuell', 'teilprozess', 'aufruf', 'gateway', 'datenobjekt', 'datenspeicher'];
const AUFGABE = ['benutzer', 'service', 'skript', 'manuell', 'teilprozess', 'aufruf'];
const HALB = { aufgabe: [52, 31], gateway: [20, 20], start: [16, 16], ende: [16, 16], datenobjekt: [13, 17], datenspeicher: [20, 18] };
const halb = e => HALB[AUFGABE.includes(e.typ) ? 'aufgabe' : e.typ] || [0, 0];
const IDFORM = /^[a-z0-9-]+$/;

function datei(d, wo) {
  if (!d || /^https?:\/\//.test(d)) return;
  if (!fs.existsSync(path.join(wurzel, d))) F(wo + ': Datei fehlt: ' + d);
}

const alle = {};
let anzahl = 0;
for (const [did, d] of Object.entries(P.diagramme)) {
  if (!IDFORM.test(did)) F('Diagramm-id «' + did + '»: nur a-z, 0-9 und -');
  const lanes = Object.fromEntries(d.lanes.map(l => [l.id, l]));
  const x0 = 40 + 28 + 36, x1 = d.breite - 40;
  for (const e of d.elemente) {
    anzahl++;
    const wo = did + '/' + e.id;
    if (!IDFORM.test(e.id)) F(wo + ': id nur mit a-z, 0-9 und - (sie steht in der Adresse #id)');
    if (alle[e.id]) F(wo + ': id gibt es schon in ' + alle[e.id].did);
    alle[e.id] = { e, did };
    if (!TYPEN.includes(e.typ)) F(wo + ': unbekannter typ «' + e.typ + '»');
    if (!e.titel) F(wo + ': titel fehlt');
    if (!e.text) H(wo + ': kein text für das Detailfeld');
    const l = lanes[e.lane];
    if (!l) F(wo + ': lane «' + e.lane + '» gibt es nicht');
    else {
      const [hw, hh] = halb(e);
      if (e.y - hh < l.y0 || e.y + hh > l.y1) F(wo + ': liegt nicht ganz in der Bahn ' + l.id);
      if (e.x - hw < x0 || e.x + hw > x1) F(wo + ': liegt ausserhalb des Pools (x ' + x0 + ' bis ' + x1 + ')');
    }
    if (AUFGABE.includes(e.typ)) {
      const z = e.zeilen || [];
      if (z.length > 3 || z.some(s => s.length > 19)) F(wo + ': zeilen zu lang (höchstens 3 Zeilen mit 19 Zeichen)');
    }
    if (['teilprozess', 'aufruf'].includes(e.typ) && !P.diagramme[e.diagramm]) F(wo + ': ' + e.typ + ' ohne gültiges diagramm');
    if (e.typ === 'teilprozess' && Object.values(P.diagramme).flatMap(q => q.elemente).filter(q => q.diagramm === e.diagramm).length > 1) F(wo + ': Ablauf wird mehrmals gebraucht, dafür typ «aufruf» verwenden (ISO/IEC 19510, 10.3.6)');
    (e.offen || []).forEach(t => H(wo + ': noch offen: ' + t));
    (e.unterlagen || []).forEach(u => datei(u.datei, wo));
    (e.siehe || []).forEach(id => { if (!quelle.includes("id: '" + id + "'")) F(wo + ': siehe «' + id + '» gibt es nicht'); });
    (e.bilder || []).forEach(b => datei(b.datei, wo));
  }
  // Überlappungen
  for (let i = 0; i < d.elemente.length; i++) for (let j = i + 1; j < d.elemente.length; j++) {
    const a = d.elemente[i], b = d.elemente[j], [aw, ah] = halb(a), [bw, bh] = halb(b);
    if (Math.abs(a.x - b.x) < aw + bw + 6 && Math.abs(a.y - b.y) < ah + bh + 6) F(did + ': ' + a.id + ' und ' + b.id + ' überlappen');
  }
  // Flüsse
  const idx = Object.fromEntries(d.elemente.map(e => [e.id, e]));
  const aus = {}, ein = {};
  for (const f of d.fluesse) {
    const wo = did + ': Fluss ' + f.von + ' → ' + f.nach, a = idx[f.von], b = idx[f.nach];
    if (!a || !b) { F(wo + ': Element fehlt in diesem Diagramm'); continue; }
    const art = f.art || 'ablauf';
    const daten = x => x.typ === 'datenobjekt' || x.typ === 'datenspeicher';
    if (art === 'ablauf') {
      if (daten(a) || daten(b)) F(wo + ': Sequenzfluss mit Datenobjekt, art: «daten» verwenden');
      if (a.typ === 'ende') F(wo + ': ein Endereignis hat keinen Ausgang');
      if (b.typ === 'start') F(wo + ': ein Startereignis hat keinen Eingang');
      (aus[f.von] = aus[f.von] || []).push(f);
      (ein[f.nach] = ein[f.nach] || []).push(f);
      if (!f.punkte && a.x !== b.x && a.y !== b.y) H(wo + ': nicht gerade, wird automatisch geknickt; mit punkte genau festlegen');
    } else if (art === 'daten') {
      if (!daten(a) && !daten(b)) F(wo + ': Datenassoziation ohne Datenobjekt oder Datenspeicher');
    } else F(wo + ': unbekannte art «' + art + '»');
    if (f.label && f.label.length > 14) H(wo + ': label länger als 14 Zeichen');
  }
  for (const e of d.elemente) {
    const o = aus[e.id] || [], i = ein[e.id] || [];
    // Verbindungsregeln nach ISO/IEC 19510 (10.5.2, 10.5.3, 10.6.1)
    if (e.typ === 'start' && !o.length) F(did + '/' + e.id + ': Startereignis ohne Ausgang');
    if (e.typ === 'ende' && !i.length) F(did + '/' + e.id + ': Endereignis ohne Eingang');
    if (e.typ === 'gateway' && o.length < 2 && i.length < 2) F(did + '/' + e.id + ': ein Gateway muss verzweigen oder zusammenführen');
    if (e.typ === 'gateway' && o.length > 1 && i.length > 1) H(did + '/' + e.id + ': verzweigt und führt zusammen, besser zwei Gateways');
    if (AUFGABE.includes(e.typ) && !i.length) H(did + '/' + e.id + ': Aufgabe ohne Eingang');
    if (e.typ === 'gateway' && o.length > 1 && o.some(f => !f.label)) H(did + '/' + e.id + ': Gateway mit mehreren Ausgängen, nicht alle beschriftet');
    if (AUFGABE.includes(e.typ) && !o.length) H(did + '/' + e.id + ': Aufgabe ohne Ausgang');
  }
  // Jedes Element muss vom Start aus erreichbar sein und zu einem Ende führen, kein Ablauf verlässt seinen Pool
  const ablauf = d.fluesse.filter(f => (f.art || 'ablauf') === 'ablauf' && idx[f.von] && idx[f.nach]);
  const folge = (typ, a, b) => { const s = new Set(d.elemente.filter(e => e.typ === typ).map(e => e.id)); for (const id of s) ablauf.forEach(f => { if (f[a] === id) s.add(f[b]); }); return s; };
  const vor = folge('start', 'von', 'nach'), zurueck = folge('ende', 'nach', 'von');
  for (const e of d.elemente) if (e.typ !== 'datenobjekt' && e.typ !== 'datenspeicher') {
    if (!vor.has(e.id)) F(did + '/' + e.id + ': vom Startereignis aus nicht erreichbar');
    if (!zurueck.has(e.id)) F(did + '/' + e.id + ': führt zu keinem Endereignis');
    if (AUFGABE.includes(e.typ) && (ein[e.id] || []).length > 1) H(did + '/' + e.id + ': mehrere Eingänge, besser vorher mit einem Gateway zusammenführen');
  }
  for (const f of ablauf) if ((lanes[idx[f.von].lane] || {}).pool !== (lanes[idx[f.nach].lane] || {}).pool) F(did + ': Fluss ' + f.von + ' → ' + f.nach + ' verlässt den Pool');
  if (!d.elemente.some(e => e.typ === 'start')) H(did + ': kein Startereignis');
  if (!d.elemente.some(e => e.typ === 'ende')) H(did + ': kein Endereignis');
}
Object.keys(P.diagramme).forEach(did => { if (alle[did]) F('Diagramm «' + did + '» hat dieselbe id wie ein Element (Adresse #' + did + ' wäre doppelt)'); });
(P.rundgang || []).forEach(id => { if (!alle[id]) F('rundgang: «' + id + '» gibt es nicht'); });
// Nummern: jede Aufgabe und jeder Entscheid genau einmal, im Rundgang in derselben Reihenfolge
const schritte = (P.abschnitte || []).flatMap(a => a.schritte);
schritte.forEach((id, i) => {
  if (!alle[id]) F('abschnitte: «' + id + '» gibt es nicht');
  if (schritte.indexOf(id) !== i) F('abschnitte: «' + id + '» kommt mehrmals vor');
});
for (const d of Object.values(P.diagramme)) for (const e of d.elemente)
  if ((AUFGABE.includes(e.typ) || (e.typ === 'gateway' && !e.ohneBeschriftung)) && !schritte.includes(e.id)) F('abschnitte: «' + e.id + '» hat keine Nummer');
if ((P.rundgang || []).filter(id => schritte.includes(id)).join() !== schritte.join()) F('rundgang: Reihenfolge der Schritte weicht von «abschnitte» ab');
(P.unterlagen || []).forEach(u => datei(u.datei, 'unterlagen'));

// Versionsnummer in index.html: neue Dateien werden geladen statt alter aus dem Browser-Speicher
const DATEIEN = ['assets/css/style.css', 'assets/js/app.js', 'daten/prozess.js'];
const version = require('crypto').createHash('sha1')
  .update(DATEIEN.map(d => fs.readFileSync(path.join(wurzel, d), 'utf8').replace(/\r\n/g, '\n')).join('\n')).digest('hex').slice(0, 8);
const indexPfad = path.join(wurzel, 'index.html');
let index = fs.readFileSync(indexPfad, 'utf8');
const neu = DATEIEN.reduce((h, d) => h.replace(new RegExp('"' + d.replace(/[./]/g, '\\$&') + '(\\?v=[0-9a-f]*)?"'), '"' + d + '?v=' + version + '"'), index);
// Dateien im Download-Menü
for (const [, d] of index.matchAll(/href="([^"]+)" download/g)) if (!fs.existsSync(path.join(wurzel, d))) F('index.html: Download fehlt: ' + d);
if (neu !== index) {
  fs.writeFileSync(indexPfad, neu);
  console.log('GESETZT  Versionsnummer in index.html: ' + version);
}

{
  const pdf = path.join(wurzel, 'dokumente', 'office-skript-aktualisieren.pdf'), ts = path.join(wurzel, 'office-skripte', 'Aktualisieren.ts');
  if (!fs.existsSync(pdf) || fs.statSync(pdf).mtimeMs < fs.statSync(ts).mtimeMs) H('Das PDF des Office-Skripts ist älter als Aktualisieren.ts. Neu erzeugen: python werkzeuge/skript_zu_pdf.py');
}
if (P.pdf) {
  const pdf = path.join(wurzel, P.pdf), daten = path.join(wurzel, 'daten', 'prozess.js');
  if (!fs.existsSync(pdf)) F('PDF fehlt: ' + P.pdf + ' (python werkzeuge/pdf_erstellen.py)');
  else if (fs.statSync(pdf).mtimeMs < fs.statSync(daten).mtimeMs) H('Das PDF ist älter als daten/prozess.js. Neu erzeugen: python werkzeuge/pdf_erstellen.py');
}
{
  const w = path.join(wurzel, 'dokumente', 'prozessbilder', 'prozess-schritt-fuer-schritt.docx'), daten = path.join(wurzel, 'daten', 'prozess.js');
  if (!fs.existsSync(w) || fs.statSync(w).mtimeMs < fs.statSync(daten).mtimeMs) H('Die Prozessbilder sind älter als daten/prozess.js. Neu erzeugen: python werkzeuge/bilder_erstellen.py');
}
if (require('child_process').spawnSync(process.execPath, [path.join(__dirname, 'bpmn_erstellen.js'), '--pruefen']).status) H('Die BPMN-Dateien passen nicht zu daten/prozess.js. Neu erzeugen: node werkzeuge/bpmn_erstellen.js');
console.log(`${anzahl} Elemente in ${Object.keys(P.diagramme).length} Diagrammen: ${fehler} Fehler, ${hinweise} Hinweise`);
process.exit(fehler ? 1 : 0);
