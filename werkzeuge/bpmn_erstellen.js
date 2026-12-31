/*
 * Erzeugt aus daten/prozess.js je Diagramm eine Datei im Austauschformat BPMN 2.0 (XML, ISO/IEC 19510).
 * Aufruf im Ordner des Repositorys:  node werkzeuge/bpmn_erstellen.js
 * Mit --pruefen wird nichts geschrieben, nur verglichen (Rückgabe 1, wenn eine Datei veraltet ist).
 * Ergebnis: dokumente/bpmn/*.bpmn, lesbar mit bpmn.io, Camunda Modeler und anderen BPMN-Werkzeugen.
 *
 * daten/prozess.js bleibt die einzige Quelle: Die .bpmn-Dateien nie von Hand ändern, sondern neu erzeugen.
 * Braucht nur Node.js, keine weiteren Pakete.
 *
 * Aufbau einer Datei
 *   Logik       collaboration (Pool), process (Bahnen, Elemente, Flüsse), dataStore
 *   Zeichnung   BPMNDiagram mit Lage und Grösse, angeordnet wie auf der Seite
 * Texte, Anleitungen, Hinweise und Unterlagen stehen als Klartext in <documentation>.
 */
'use strict';
const fs = require('fs'), path = require('path'), vm = require('vm');

const WURZEL = path.join(__dirname, '..');
const ZIEL = path.join(WURZEL, 'dokumente', 'bpmn');
const DATEINAME = { haupt: 'lca-workflow' };              // sonst heisst die Datei wie das Diagramm
const POOL_X = 40, POOL_KOPF = 30;                        // Breite des Pool-Kopfs wie in bpmn.io

const ctx = { window: {} };
vm.runInNewContext(fs.readFileSync(path.join(WURZEL, 'daten', 'prozess.js'), 'utf8'), ctx, { filename: 'daten/prozess.js' });
const P = ctx.window.PROZESS;
const NAMENSRAUM = P.adresse + 'bpmn';

// Typ in prozess.js -> Element in BPMN 2.0
const BPMN = {
  start: 'startEvent', ende: 'endEvent', benutzer: 'userTask', service: 'serviceTask', skript: 'scriptTask',
  manuell: 'manualTask', teilprozess: 'callActivity',   // Teilprozesse liegen als eigene Datei vor, darum ein Aufruf
  aufruf: 'callActivity', gateway: 'exclusiveGateway',
  datenobjekt: 'dataObjectReference', datenspeicher: 'dataStoreReference'
};
const AUFGABEN = ['benutzer', 'service', 'skript', 'manuell', 'teilprozess', 'aufruf'];
// Aufgaben etwas grösser als auf der Seite (dort 104 x 62), sonst verdeckt in bpmn.io das Symbol den Text
const AUF_SEITE = [52, 31];
const HALB = { aufgabe: [54, 40], gateway: [20, 20], start: [16, 16], ende: [16, 16], datenobjekt: [13, 17], datenspeicher: [20, 18] };
const istAufgabe = e => AUFGABEN.includes(e.typ);
const istDaten = e => e.typ === 'datenobjekt' || e.typ === 'datenspeicher';
// Sehr lange Wörter wie «Materialdatenbank» brauchen eine breitere Aufgabe, sonst werden sie getrennt. Beim Aufruf bleibt so Platz für das Pluszeichen
const halb = e => !istAufgabe(e) ? HALB[e.typ] : e.typ === 'aufruf' || e.titel.split(' ').some(w => w.length > 16) ? [58, HALB.aufgabe[1]] : HALB.aufgabe;
const dateiname = did => (DATEINAME[did] || did) + '.bpmn';
const prozessId = did => 'prozess-' + did;

const ALLE = {}, NUMMER = {};
for (const d of Object.values(P.diagramme)) d.elemente.forEach(e => { ALLE[e.id] = e; });
(P.abschnitte || []).forEach((a, i) => a.schritte.forEach((id, k) => { NUMMER[id] = `${i + 1}.${k + 1}`; }));
// Diagramme, die ein anderes Diagramm aufruft: ohne eigenen Pool, wie auf der Seite
const AUFGERUFEN = new Set(Object.values(ALLE).map(e => e.diagramm).filter(Boolean));

// ---------------------------------------------------------------------------
// XML
// ---------------------------------------------------------------------------
const esc = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
// Ein XML-Element; inhalt: Text oder Liste von Zeilen, die eingerückt werden
function xml(name, attr, inhalt) {
  const a = Object.entries(attr || {}).filter(([, v]) => v != null && v !== '').map(([k, v]) => ` ${k}="${esc(v)}"`).join('');
  if (typeof inhalt === 'string') return [`<${name}${a}>${esc(inhalt)}</${name}>`];
  const zeilen = (inhalt || []).flat(Infinity);
  if (!zeilen.length) return [`<${name}${a}/>`];
  // Mehrzeiliger Text ist ein einziger Eintrag der Liste, seine Folgezeilen bleiben darum uneingerückt
  return [`<${name}${a}>`, ...zeilen.map(z => '  ' + z), `</${name}>`];
}
const rund = n => Math.round(n * 10) / 10;
const bounds = (x, y, b, h) => xml('dc:Bounds', { x: rund(x), y: rund(y), width: rund(b), height: rund(h) });

// ---------------------------------------------------------------------------
// Texte
// ---------------------------------------------------------------------------
const link = datei => /^https?:\/\//.test(datei) ? datei : P.adresse + datei;

function dokumentation(e) {
  const t = [];
  if (NUMMER[e.id]) t.push('Schritt ' + NUMMER[e.id]);
  if (e.text) t.push(e.text);
  if (e.anleitung) t.push('Anleitung:\n' + e.anleitung.map((s, i) => `${i + 1}. ${s}`).join('\n'));
  if (e.hinweise) t.push('Hinweise:\n' + e.hinweise.map(s => '- ' + s).join('\n'));
  if (e.offen) t.push('Noch offen:\n' + e.offen.map(s => '- ' + s).join('\n'));
  if (e.dateien) t.push('Dateien:\n' + e.dateien.map(([typ, s]) => `- ${typ}: ${s}`).join('\n'));
  if (e.baum) t.push(Array.isArray(e.baum) ? e.baum.join('\n') : String(e.baum));
  if (e.werkzeuge) t.push('Werkzeuge: ' + e.werkzeuge.join('; '));
  if (e.unterlagen) t.push('Unterlagen:\n' + e.unterlagen.map(u => `- ${u.titel}: ${link(u.datei)}`).join('\n'));
  if (e.siehe) t.push('Siehe auch: ' + e.siehe.map(id => (NUMMER[id] ? NUMMER[id] + ' ' : '') + ALLE[id].titel).join('; '));
  t.push('Online: ' + P.adresse + '#' + e.id);
  return xml('bpmn:documentation', {}, t.join('\n\n'));
}

// ---------------------------------------------------------------------------
// Geometrie (Regeln wie in assets/js/app.js)
// ---------------------------------------------------------------------------
function rand(e, tx, ty) {
  const [hw, hh] = halb(e), dx = tx - e.x, dy = ty - e.y;
  const s = 1 / Math.max(Math.abs(dx) / hw, Math.abs(dy) / hh);
  return [e.x + dx * s, e.y + dy * s];
}

// Fester Endpunkt auf dem Rand einer Aufgabe der Seite: auf den Rand der grösseren Aufgabe schieben
function anRand([x, y], e) {
  if (!istAufgabe(e)) return [x, y];
  const dx = x - e.x, dy = y - e.y, [hw, hh] = halb(e);
  if (Math.abs(dy) >= AUF_SEITE[1]) return [x, e.y + Math.sign(dy) * hh];
  if (Math.abs(dx) >= AUF_SEITE[0] - 1) return [e.x + Math.sign(dx) * hw, y];
  return [x, y];
}

function weg(f, a, b) {
  if (f.punkte) return f.punkte.map((p, i) => i === 0 ? anRand(p, a) : i === f.punkte.length - 1 ? anRand(p, b) : p);
  const [aw, ah] = halb(a), [bw, bh] = halb(b);
  if (f.art === 'daten') return [rand(a, b.x, b.y), rand(b, a.x, a.y)];
  if (a.y === b.y) { const s = Math.sign(b.x - a.x); return [[a.x + s * aw, a.y], [b.x - s * bw, b.y]]; }
  if (a.x === b.x) { const s = Math.sign(b.y - a.y); return [[a.x, a.y + s * ah], [b.x, b.y - s * bh]]; }
  const sx = Math.sign(b.x - a.x), sy = Math.sign(b.y - a.y);
  return [[a.x + sx * aw, a.y], [b.x, a.y], [b.x, b.y - sy * bh]];
}

// Feld für eine Beschriftung. BPMN-Werkzeuge schreiben mit 11 px, zentriert und höchstens etwa 90 breit.
// Ragt das Feld in eine Aufgabe, rückt es seitlich weg.
function beschriftung(name, x, y, anker, aufgaben, umbruch) {
  const breite = s => s.length * 6.2, zeilen = [];
  if (umbruch && umbruch.join(' ') === name) zeilen.push(...umbruch);
  else for (const w of name.split(' ')) {
    const z = zeilen.length ? zeilen[zeilen.length - 1] + ' ' + w : '';
    if (z && breite(z) <= 90) zeilen[zeilen.length - 1] = z; else zeilen.push(w);
  }
  const b = Math.max(...zeilen.map(breite)) + 4, h = zeilen.length * 14, oben = y - 10;
  let links = anker === 'start' ? x : anker === 'end' ? x - b : x - b / 2;
  for (const a of aufgaben) {
    const [hw, hh] = halb(a);
    if (oben >= a.y + hh || oben + h <= a.y - hh || links >= a.x + hw || links + b <= a.x - hw) continue;
    links = links + b / 2 < a.x ? a.x - hw - 3 - b : a.x + hw + 3;
  }
  return xml('bpmndi:BPMNLabel', {}, [bounds(links, oben, b, h)]);
}

// ---------------------------------------------------------------------------
// Ein Diagramm
// ---------------------------------------------------------------------------
function erstelle(did, d) {
  const idx = Object.fromEntries(d.elemente.map(e => [e.id, e]));
  const fluesse = d.fluesse.map(f => ({ ...f, art: f.art || 'ablauf', id: `${f.art === 'daten' ? 'daten' : 'fluss'}-${f.von}-${f.nach}` }));
  const ablauf = fluesse.filter(f => f.art === 'ablauf'), daten = fluesse.filter(f => f.art === 'daten');
  const pool = !AUFGERUFEN.has(did);
  // Ein Pool pro Prozess: Bahnen mit «pool» bilden je einen eigenen, sonst umfasst einer alle Bahnen
  const prozesse = d.lanes.some(l => l.pool) ? d.lanes.map(l => ({ id: l.id, name: l.pool, lanes: [l] })) : [{ id: did, name: d.titel, lanes: d.lanes }];
  const aufgaben = d.elemente.filter(istAufgabe);
  const name = e => e.ohneBeschriftung ? null : e.titel;

  // Datenspeicher: Zustand in eckigen Klammern gehört zum Verweis, der Speicher selbst ist derselbe
  const speicher = new Map();
  for (const e of d.elemente) if (e.typ === 'datenspeicher') {
    const n = e.titel.replace(/\s*\[.*\]$/, '');
    if (!speicher.has(n)) speicher.set(n, 'speicher-' + e.id);
  }

  const elementXml = e => {
    const attr = { id: e.id, name: name(e) }, inhalt = [dokumentation(e)];
    if (e.typ === 'datenobjekt') {
      const obj = 'objekt-' + e.id;
      // Zustand als eigenes Element, die Norm setzt die Beschriftung daraus zusammen: Name [Zustand] (12.3.1)
      const [, n, zustand] = e.titel.match(/^(.*?)(?:\s*\[(.*)\])?$/);
      attr.name = n;
      if (zustand) inhalt.push(xml('bpmn:dataState', { id: 'zustand-' + e.id, name: zustand }));
      return [xml('bpmn:dataObject', { id: obj, isCollection: e.sammlung ? 'true' : null }),
        xml('bpmn:dataObjectReference', { ...attr, dataObjectRef: obj }, inhalt)];
    }
    if (e.typ === 'datenspeicher')
      return xml('bpmn:dataStoreReference', { ...attr, dataStoreRef: speicher.get(e.titel.replace(/\s*\[.*\]$/, '')) }, inhalt);

    const ein = ablauf.filter(f => f.nach === e.id), aus = ablauf.filter(f => f.von === e.id);
    inhalt.push(ein.map(f => xml('bpmn:incoming', {}, f.id)), aus.map(f => xml('bpmn:outgoing', {}, f.id)));
    if (e.typ === 'gateway') attr.gatewayDirection = aus.length > 1 ? (ein.length > 1 ? 'Mixed' : 'Diverging') : 'Converging';
    if (e.diagramm) attr.calledElement = prozessId(e.diagramm);
    // Datenassoziationen gehören in BPMN zur Aufgabe. Eine Eingabe braucht ein Ziel, dafür die Eigenschaft (wie bpmn.io)
    const liest = daten.filter(f => f.nach === e.id), schreibt = daten.filter(f => f.von === e.id);
    if (liest.length) inhalt.push(xml('bpmn:property', { id: 'eingang-' + e.id, name: '__targetRef_placeholder' }));
    inhalt.push(liest.map(f => xml('bpmn:dataInputAssociation', { id: f.id },
      [xml('bpmn:sourceRef', {}, f.von), xml('bpmn:targetRef', {}, 'eingang-' + e.id)])));
    inhalt.push(schreibt.map(f => xml('bpmn:dataOutputAssociation', { id: f.id }, [xml('bpmn:targetRef', {}, f.nach)])));
    return xml('bpmn:' + BPMN[e.typ], attr, inhalt);
  };

  const bahnen = q => pool ? xml('bpmn:laneSet', { id: 'bahnen-' + q.id }, q.lanes.map(l =>
    xml('bpmn:lane', { id: 'bahn-' + l.id, name: l.name }, [
      l.werkzeug ? xml('bpmn:documentation', {}, l.werkzeug) : [],
      d.elemente.filter(e => e.lane === l.id && !istDaten(e)).map(e => xml('bpmn:flowNodeRef', {}, e.id))
    ]))) : [];

  // Zeichnung
  const x1 = d.breite - POOL_X;
  const form = (id, extra, inhalt) => xml('bpmndi:BPMNShape', { id: 'form-' + id, bpmnElement: id, ...extra }, inhalt);
  const formen = [
    pool ? prozesse.map(q => { const o = q.lanes[0].y0, u = q.lanes[q.lanes.length - 1].y1; return form('pool-' + q.id, { isHorizontal: 'true' }, [bounds(POOL_X, o, x1 - POOL_X, u - o)]); }) : [],
    pool ? d.lanes.map(l => form('bahn-' + l.id, { isHorizontal: 'true' }, [bounds(POOL_X + POOL_KOPF, l.y0, x1 - POOL_X - POOL_KOPF, l.y1 - l.y0)])) : [],
    d.elemente.map(e => {
      const [hw, hh] = halb(e), b = e.beschriftung || { x: e.x, y: e.y + hh + 15, anker: 'middle' };
      return form(e.id, { isMarkerVisible: e.typ === 'gateway' ? 'true' : null }, [
        bounds(e.x - hw, e.y - hh, 2 * hw, 2 * hh),
        !istAufgabe(e) && name(e) ? beschriftung(name(e), b.x, b.y, b.anker, aufgaben, e.zeilen) : []
      ]);
    })
  ];
  const kanten = fluesse.map(f => {
    const p = weg(f, idx[f.von], idx[f.nach]);
    const [lx, ly, la] = f.labelBei || [(p[0][0] + p[1][0]) / 2 + 6, (p[0][1] + p[1][1]) / 2 - 6, 'start'];
    return xml('bpmndi:BPMNEdge', { id: 'kante-' + f.id, bpmnElement: f.id }, [
      p.map(([x, y]) => xml('di:waypoint', { x: rund(x), y: rund(y) })),
      f.label ? beschriftung(f.label, lx, ly, la, aufgaben) : []
    ]);
  });

  const aufrufe = [...new Set(d.elemente.map(e => e.diagramm).filter(Boolean))];
  return ['<?xml version="1.0" encoding="UTF-8"?>',
    `<!-- Erzeugt aus daten/prozess.js mit werkzeuge/bpmn_erstellen.js, Stand ${P.stand}. Nicht von Hand ändern. -->`,
    ...xml('bpmn:definitions', {
      xmlns: NAMENSRAUM,                                  // Verweise ohne Präfix (QName) zeigen so auf die eigenen Elemente
      'xmlns:bpmn': 'http://www.omg.org/spec/BPMN/20100524/MODEL',
      'xmlns:bpmndi': 'http://www.omg.org/spec/BPMN/20100524/DI',
      'xmlns:dc': 'http://www.omg.org/spec/DD/20100524/DC',
      'xmlns:di': 'http://www.omg.org/spec/DD/20100524/DI',
      id: 'definitionen-' + did, name: d.titel, targetNamespace: NAMENSRAUM,
      exporter: 'lcawf bpmn_erstellen.js', exporterVersion: P.stand
    }, [
      aufrufe.map(a => xml('bpmn:import', { importType: 'http://www.omg.org/spec/BPMN/20100524/MODEL', location: dateiname(a), namespace: NAMENSRAUM })),
      pool ? xml('bpmn:collaboration', { id: 'kollaboration-' + did }, prozesse.map(q => xml('bpmn:participant', { id: 'pool-' + q.id, name: q.name, processRef: prozessId(q.id) }))) : [],
      prozesse.map(q => {
        const drin = e => q.lanes.some(l => l.id === e.lane);
        return xml('bpmn:process', { id: prozessId(q.id), name: q.name, isExecutable: 'false' }, [
          xml('bpmn:documentation', {}, d.beschreibung || P.untertitel),
          bahnen(q), d.elemente.filter(drin).map(elementXml),
          ablauf.filter(f => drin(idx[f.von])).map(f => xml('bpmn:sequenceFlow', { id: f.id, name: f.label, sourceRef: f.von, targetRef: f.nach }))
        ]);
      }),
      [...speicher].map(([n, id]) => xml('bpmn:dataStore', { id, name: n })),
      xml('bpmndi:BPMNDiagram', { id: 'zeichnung-' + did, name: d.titel },
        [xml('bpmndi:BPMNPlane', { id: 'ebene-' + did, bpmnElement: pool ? 'kollaboration-' + did : prozessId(did) }, [formen, kanten])])
    ])].join('\n') + '\n';
}

const NUR_PRUEFEN = process.argv.includes('--pruefen');
if (!NUR_PRUEFEN) fs.mkdirSync(ZIEL, { recursive: true });
for (const [did, d] of Object.entries(P.diagramme)) {
  const datei = path.join(ZIEL, dateiname(did)), inhalt = erstelle(did, d);
  if (NUR_PRUEFEN) {
    if (!fs.existsSync(datei) || fs.readFileSync(datei, 'utf8').replace(/\r\n/g, '\n') !== inhalt) { console.log('veraltet: ' + dateiname(did)); process.exitCode = 1; }
    continue;
  }
  fs.writeFileSync(datei, inhalt);
  console.log(`dokumente/bpmn/${dateiname(did)}: ${d.elemente.length} Elemente, ${d.fluesse.length} Flüsse`);
}
