/*
 * Darstellung des BPMN-Modells aus daten/prozess.js.
 * Für neue Inhalte muss diese Datei nicht geändert werden.
 *
 * Aufbau
 *   1 Grundlagen       Grössen, Typen, kleine Helfer
 *   2 Geometrie        Ränder der Formen, Wege der Flüsse
 *   3 Zeichnen         SVG für Bahnen, Elemente und Flüsse
 *   4 Auswahl          Hervorheben, Detailfeld, Rundgang, Adresse (#id)
 *   5 Bedienung        Zoom, Verschieben, Filter, Dialog für Unterlagen
 */
'use strict';
{
  // ===========================================================================
  // 1 Grundlagen
  // ===========================================================================
  const P = window.PROZESS;
  const SVGNS = 'http://www.w3.org/2000/svg';
  const AUFGABEN = ['benutzer', 'service', 'skript', 'manuell', 'teilprozess', 'aufruf'];
  const HALB = { aufgabe: [52, 31], gateway: [20, 20], start: [16, 16], ende: [16, 16], datenobjekt: [13, 17], datenspeicher: [20, 18] };
  const TYPTEXT = {
    start: 'Startereignis', ende: 'Endereignis', benutzer: 'Benutzeraufgabe', service: 'Serviceaufgabe',
    skript: 'Skriptaufgabe', manuell: 'Manuelle Aufgabe', teilprozess: 'Teilprozess', aufruf: 'Aufruf-Aktivität', gateway: 'Exklusives Gateway',
    datenobjekt: 'Datenobjekt', datenspeicher: 'Datenspeicher'
  };
  const AUSFUEHRUNG = {
    benutzer: 'Von Hand am Computer.', manuell: 'Von Hand, ohne Computer.', service: 'Läuft automatisch.',
    skript: 'Läuft automatisch als Skript.', teilprozess: 'Enthält einen eigenen Ablauf. «Ablauf öffnen» zeigt ihn.',
    aufruf: 'Ruft einen Ablauf auf, der mehrmals gebraucht wird. «Ablauf öffnen» zeigt ihn.'
  };
  const POOL_X = 40, POOL_KOPF = 28;

  const hatAblauf = e => e.typ === 'teilprozess' || e.typ === 'aufruf';
  const istAufgabe = e => AUFGABEN.includes(e.typ);
  const istDaten = e => e.typ === 'datenobjekt' || e.typ === 'datenspeicher';
  const halb = e => HALB[istAufgabe(e) ? 'aufgabe' : e.typ];
  const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const $ = id => document.getElementById(id);
  const mk = (tag, cls, text) => {
    const e = document.createElement(tag);
    if (cls) e.className = cls;
    if (text != null) e.textContent = text;
    return e;
  };

  // Alle Elemente aller Diagramme, über ihre id auffindbar
  const ALLE = {};
  for (const [did, d] of Object.entries(P.diagramme)) {
    d.id = did;
    d.lanes.forEach((l, i) => { l.nr = i; });
    d.elemente.forEach(e => { e.diagramm_id = did; ALLE[e.id] = e; });
    d.fluesse.forEach((f, i) => { f.art = f.art || 'ablauf'; f.nr = i; });
  }
  // Schrittnummern wie im PDF und in den Bildern der Arbeit: Abschnitt.Schritt, z. B. 5.3
  const NUMMER = {}, ABSCHNITT = {};
  (P.abschnitte || []).forEach((a, i) => a.schritte.forEach((id, k) => { NUMMER[id] = `${i + 1}.${k + 1}`; ABSCHNITT[id] = `${i + 1}: ${a.titel}`; }));
  const mitNummer = e => (NUMMER[e.id] ? NUMMER[e.id] + ' ' : '') + e.titel;
  // Übergeordnetes Diagramm eines Teilprozesses (für die Brotkrumen)
  const ELTERN = {};
  for (const e of Object.values(ALLE)) if (hatAblauf(e) && e.diagramm) ELTERN[e.diagramm] = e;

  // Titel in Zeilen umbrechen (etwa 17 Zeichen pro Zeile in einer Aufgabe)
  function zeilen(e, max = 17) {
    if (e.zeilen) return e.zeilen;
    const out = [];
    let z = '';
    for (const w of e.titel.split(' ')) {
      if (z && (z + ' ' + w).length > max) { out.push(z); z = w; } else z = z ? z + ' ' + w : w;
    }
    if (z) out.push(z);
    return out;
  }

  // ===========================================================================
  // 2 Geometrie
  // ===========================================================================
  // Punkt auf dem Rand von e in Richtung (tx, ty), für gerade Datenassoziationen
  function rand(e, tx, ty) {
    const [hw, hh] = halb(e), dx = tx - e.x, dy = ty - e.y;
    const s = 1 / Math.max(Math.abs(dx) / hw, Math.abs(dy) / hh);
    return [e.x + dx * s, e.y + dy * s];
  }

  // Weg eines Flusses als Liste von Punkten
  function weg(f, d) {
    if (f.punkte) return f.punkte;
    const a = d.idx[f.von], b = d.idx[f.nach], [aw, ah] = halb(a), [bw, bh] = halb(b);
    if (f.art === 'daten') return [rand(a, b.x, b.y), rand(b, a.x, a.y)];
    if (a.y === b.y) { const s = Math.sign(b.x - a.x); return [[a.x + s * aw, a.y], [b.x - s * bw, b.y]]; }
    if (a.x === b.x) { const s = Math.sign(b.y - a.y); return [[a.x, a.y + s * ah], [b.x, b.y - s * bh]]; }
    const sx = Math.sign(b.x - a.x), sy = Math.sign(b.y - a.y);   // erst waagrecht, dann senkrecht
    return [[a.x + sx * aw, a.y], [b.x, a.y], [b.x, b.y - sy * bh]];
  }

  // ===========================================================================
  // 3 Zeichnen
  // ===========================================================================
  function icon(typ, x, y) {
    if (typ === 'benutzer') return `<g class="ic"><circle cx="${x}" cy="${y - 3}" r="2.8"/><path d="M${x - 5} ${y + 6}C${x - 5} ${y - 1} ${x + 5} ${y - 1} ${x + 5} ${y + 6}Z"/></g>`;
    if (typ === 'service') {
      let s = '<g class="ic">';
      for (let i = 0; i < 8; i++) {
        const a = i * Math.PI / 4;
        s += `<line class="zahn" x1="${x + 4 * Math.cos(a)}" y1="${y + 4 * Math.sin(a)}" x2="${x + 6.4 * Math.cos(a)}" y2="${y + 6.4 * Math.sin(a)}"/>`;
      }
      return s + `<circle class="voll" cx="${x}" cy="${y}" r="4.4"/><circle cx="${x}" cy="${y}" r="1.7"/></g>`;
    }
    if (typ === 'skript') return `<g class="ic"><rect x="${x - 4.5}" y="${y - 6}" width="9" height="12" rx="1.5"/><path d="M${x - 2.5} ${y - 3}h5M${x - 2.5} ${y}h5M${x - 2.5} ${y + 3}h5"/></g>`;
    if (typ === 'manuell') return `<g class="ic"><path d="M${x - 6} ${y + 1}h4v-6a1.3 1.3 0 0 1 2.6 0v4h5a1.3 1.3 0 0 1 0 2.6h-2a1.3 1.3 0 0 1 0 2.6h-1.5a1.2 1.2 0 0 1 0 2.4h-8z"/></g>`;
    return '';
  }

  function text(x, y, lines, anker, cls, leise) {
    return lines.map((z, i) => `<text class="${cls}${i && leise ? ' bs2' : ''}" x="${x}" y="${y + i * 13}" text-anchor="${anker}">${esc(z)}</text>`).join('');
  }

  // Nummer des Schrittes oben rechts am Element
  function plakette(x, y, nr) {
    const b = 5 + 2.6 * nr.length;
    return `<g class="nr"><rect x="${x - b}" y="${y - 8}" width="${2 * b}" height="16" rx="8"/><text x="${x}" y="${y + 3.2}" text-anchor="middle">${esc(nr)}</text></g>`;
  }

  function element(e, lane) {
    const { x, y } = e;
    let s = '', bs = '';
    if (istAufgabe(e)) {
      const z = zeilen(e);
      s = `<rect class="form" x="${x - 52}" y="${y - 31}" width="104" height="62" rx="8"/>` + icon(e.typ, x - 40, y - 19) +
        text(x, y + 4 - (z.length - 1) * 6.5, z, 'middle', 'tt');
      if (hatAblauf(e)) s += `<rect class="plus" x="${x - 6}" y="${y + 17}" width="12" height="12"/><path class="plus" d="M${x - 3.5} ${y + 23}h7M${x} ${y + 19.5}v7"/>`;
    } else if (e.typ === 'gateway') {
      s = `<path class="form" d="M${x} ${y - 20}L${x + 20} ${y}L${x} ${y + 20}L${x - 20} ${y}Z"/><path class="kreuz" d="M${x - 6} ${y - 6}L${x + 6} ${y + 6}M${x - 6} ${y + 6}L${x + 6} ${y - 6}"/>`;
    } else if (e.typ === 'start' || e.typ === 'ende') {
      s = `<circle class="form ${e.typ}" cx="${x}" cy="${y}" r="16"/>`;
    } else if (e.typ === 'datenobjekt') {
      s = `<path class="form" d="M${x - 13} ${y - 17}h18l8 8v26h-26z"/><path class="falz" d="M${x + 5} ${y - 17}v8h8"/>`;
      if (e.sammlung) s += `<path class="sammlung" d="M${x - 4} ${y + 5}v8M${x} ${y + 5}v8M${x + 4} ${y + 5}v8"/>`;   // BPMN: mehrere Dateien
    } else if (e.typ === 'datenspeicher') {
      s = `<path class="form" d="M${x - 20} ${y - 13}v26a20 5 0 0 0 40 0v-26"/><ellipse class="form" cx="${x}" cy="${y - 13}" rx="20" ry="5"/>` +
        `<path class="falz" d="M${x - 20} ${y - 8}a20 5 0 0 0 40 0M${x - 20} ${y - 3}a20 5 0 0 0 40 0"/>`;
    }
    if (!istAufgabe(e) && !e.ohneBeschriftung) {
      const b = e.beschriftung || { x, y: y + halb(e)[1] + 15, anker: 'middle' };
      bs = text(b.x, b.y, e.zeilen || [e.titel], b.anker, 'bs', istDaten(e));
    }
    if (NUMMER[e.id]) s += plakette(x + halb(e)[0], y - halb(e)[1], NUMMER[e.id]);
    const fl = lane ? ' f' + (lane.farbe || lane.nr + 1) : '';
    return `<g class="el t-${e.typ}${fl}" data-id="${esc(e.id)}" tabindex="0" role="button" aria-label="${esc(mitNummer(e) +', ' + TYPTEXT[e.typ])}">` +
      `<rect class="treffer" x="${x - halb(e)[0] - 6}" y="${y - halb(e)[1] - 6}" width="${2 * halb(e)[0] + 12}" height="${2 * halb(e)[1] + 12}"/>${s}${bs}</g>`;
  }

  function fluss(f, d) {
    const p = weg(f, d);
    let s = `<path class="fl ${f.art}" data-nr="${f.nr}" d="M${p.map(q => q.join(' ')).join('L')}" marker-end="url(#m-${f.art})"/>`;
    if (f.label) {
      const [lx, ly, la] = f.labelBei || [(p[0][0] + p[1][0]) / 2 + 6, (p[0][1] + p[1][1]) / 2 - 6, 'start'];
      s += `<text class="fll" data-nr="${f.nr}" x="${lx}" y="${ly}" text-anchor="${la}">${esc(f.label)}</text>`;
    }
    return s;
  }

  function zeichne(d) {
    d.idx = {};
    d.elemente.forEach(e => { d.idx[e.id] = e; });
    const x1 = d.breite - POOL_X, y0 = d.lanes[0].y0, y1 = d.lanes[d.lanes.length - 1].y1;
    const marker = (id, cls, d) => `<marker id="${id}" viewBox="0 0 10 10" refX="10" refY="5" markerWidth="9" markerHeight="9" markerUnits="userSpaceOnUse" orient="auto"><path class="${cls}" d="${d}"/></marker>`;
    let s = '<defs>' + marker('m-ablauf', 'spitze', 'M0 0L10 5L0 10z') + marker('m-ablauf-an', 'spitze an', 'M0 0L10 5L0 10z') +
      marker('m-daten', 'spitze-offen', 'M0 0L10 5L0 10') + marker('m-daten-an', 'spitze-offen an', 'M0 0L10 5L0 10') + '</defs><g class="bahnen">';
    if (ELTERN[d.id]) {
      // Aufgeklappter Teilprozess: in BPMN ohne eigenen Pool, nur der Rahmen der Aktivität mit ihrem Namen (Aufruf: dicker Rand)
      const f = d.lanes[0].farbe || 2;
      s += `<rect class="tp-rahmen f${f}${ELTERN[d.id].typ === 'aufruf' ? ' aufruf' : ''}" x="${POOL_X}" y="${y0}" width="${x1 - POOL_X}" height="${y1 - y0}" rx="14"/>` +
        `<text class="tp-name" x="${POOL_X + 16}" y="${y0 + 24}">${esc(d.titel)}</text></g>`;
    } else {
    for (const l of d.lanes) {   // ISO/IEC 19510, 10.8: keine Linie zwischen Name und Inhalt der Bahn
      const lx = POOL_X + POOL_KOPF;
      s += `<rect class="lane f${l.farbe || l.nr + 1}" x="${lx}" y="${l.y0}" width="${x1 - lx}" height="${l.y1 - l.y0}"/>` +
        `<text class="lanename" transform="translate(${lx + 17} ${(l.y0 + l.y1) / 2}) rotate(-90)" text-anchor="middle">${esc(l.name)}</text>` +
        `<text class="lanetool" transform="translate(${lx + 30} ${(l.y0 + l.y1) / 2}) rotate(-90)" text-anchor="middle">${esc(l.werkzeug || '')}</text>`;
    }
    // Ein Pool pro Prozess: Bahnen mit «pool» haben einen eigenen, sonst umfasst einer alle Bahnen
    for (const q of d.lanes.some(l => l.pool) ? d.lanes : [{ pool: d.titel, y0, y1 }])
      s += `<rect class="poolkopf" x="${POOL_X}" y="${q.y0}" width="${POOL_KOPF}" height="${q.y1 - q.y0}"/>` +
        `<text class="poolname" transform="translate(${POOL_X + 18} ${(q.y0 + q.y1) / 2}) rotate(-90)" text-anchor="middle">${esc(q.pool)}</text>`;
    s += '</g>';
    }
    s += '<g class="fluesse">' + d.fluesse.map(f => fluss(f, d)).join('') + '</g>';
    const lanes = Object.fromEntries(d.lanes.map(l => [l.id, l]));
    s += '<g class="elemente">' + d.elemente.map(e => element(e, lanes[e.lane])).join('') + '</g>';
    svg.setAttribute('viewBox', `0 ${y0 - 20} ${d.breite} ${y1 - y0 + 40}`);
    svg.innerHTML = s;
    W = d.breite; H = y1 - y0 + 40;
  }

  // ===========================================================================
  // 4 Auswahl, Detailfeld, Rundgang
  // ===========================================================================
  const svg = document.createElementNS(SVGNS, 'svg');
  svg.setAttribute('class', 'bpmn');
  svg.setAttribute('role', 'group');
  let W = 0, H = 0, z = 1, eigenerZoom = false;
  let D = null, sel = null, filter = 'alle';

  function zeigeDiagramm(did) {
    if (D && D.id === did) return;
    D = P.diagramme[did];
    zeichne(D);
    svg.setAttribute('aria-label', 'BPMN-Diagramm ' + D.titel);
    brotkrumen();
    eigenerZoom = false;
    einpassen();
  }

  function brotkrumen() {
    const nav = $('pfad');
    nav.textContent = '';
    const kette = [];
    const eltern = d => ELTERN[d.id] ? P.diagramme[ELTERN[d.id].diagramm_id] : (d.uebergeordnet ? P.diagramme[d.uebergeordnet] : null);
    for (let d = D; d; d = eltern(d)) kette.unshift(d);
    kette.forEach((d, i) => {
      if (i) nav.append(mk('span', 'trenner', '›'));
      if (i === kette.length - 1) nav.append(mk('span', 'aktuell', d.titel));
      else {
        const b = mk('button', 'krume', d.titel);
        b.type = 'button';
        b.onclick = () => waehle(null, d.id);
        nav.append(b);
      }
    });
  }

  function verbunden(id) {
    const s = new Set([id]);
    D.fluesse.forEach(f => { if (f.von === id) s.add(f.nach); if (f.nach === id) s.add(f.von); });
    return s;
  }

  function sichtbar(e) {
    if (filter === 'hand') return e.typ === 'benutzer' || e.typ === 'manuell';
    if (filter === 'auto') return e.typ === 'service' || e.typ === 'skript' || hatAblauf(e);
    if (filter === 'unterlagen') return !!(e.unterlagen || e.bilder || e.baum);
    return true;
  }

  function hervorheben() {
    const nah = sel ? verbunden(sel) : null;
    svg.querySelectorAll('.el').forEach(g => {
      const e = ALLE[g.dataset.id];
      g.classList.toggle('sel', e.id === sel);
      g.classList.toggle('dim', sel ? !nah.has(e.id) : !sichtbar(e));
      g.setAttribute('aria-pressed', e.id === sel ? 'true' : 'false');
    });
    svg.querySelectorAll('[data-nr]').forEach(p => {
      const f = D.fluesse[p.dataset.nr], an = !!sel && (f.von === sel || f.nach === sel);
      p.classList.toggle('an', an);
      p.classList.toggle('dim', sel ? !an : !(sichtbar(D.idx[f.von]) || sichtbar(D.idx[f.nach])));
      if (p.tagName === 'path') p.setAttribute('marker-end', `url(#m-${f.art}${an ? '-an' : ''})`);
    });
  }

  function waehle(id, did, zentrieren) {
    if (id && !ALLE[id]) id = null;
    zeigeDiagramm(id ? ALLE[id].diagramm_id : (did || D.id));
    sel = id;
    hervorheben();
    panel();
    const h = id || (D.id === 'haupt' ? '' : D.id);   // Adresse: #element oder #teilprozess
    if (decodeURIComponent(location.hash.slice(1)) !== h) history.replaceState(null, '', h ? '#' + h : location.pathname + location.search);
    if (id && zentrieren) zentriere(ALLE[id]);
  }

  function knopf(text, cls, fn) {
    const b = mk('button', cls, text);
    b.type = 'button';
    b.onclick = fn;
    return b;
  }

  function abschnitt(titel, inhalt, cls) {
    const s = mk('section', 'abschnitt' + (cls ? ' ' + cls : ''));
    s.append(mk('h3', null, titel), inhalt);
    return s;
  }

  function liste(eintraege, geordnet) {
    const l = mk(geordnet ? 'ol' : 'ul', geordnet ? 'schritte' : 'punkte');
    eintraege.forEach(t => l.append(mk('li', null, t)));
    return l;
  }

  function verweis(id, zusatz) {
    const e = ALLE[id], b = knopf('', 'verweis', () => waehle(id, null, true));
    b.append(mk('span', 'vtyp t-' + e.typ), mk('span', 'vname', mitNummer(e)));
    if (zusatz) b.append(mk('span', 'vzusatz', zusatz));
    return b;
  }

  function unterlagenListe(liste) {
    const box = mk('div', 'verweise');
    for (const u of liste) {
      const extern = u.art === 'link' || u.art === 'pdf';
      const a = mk('a', 'unterlage');
      a.href = u.datei;
      a.append(mk('span', 'uart', { seite: 'Seite', pdf: 'PDF', bild: 'Bild', link: 'Web' }[u.art] || 'Datei'), mk('span', 'vname', u.titel));
      if (extern) { a.target = '_blank'; a.rel = 'noopener'; } else a.onclick = ev => { ev.preventDefault(); oeffne(u); };
      box.append(a);
    }
    return box;
  }

  function panel() {
    const p = $('panel');
    p.textContent = '';
    if (!sel) return uebersicht(p);
    const e = ALLE[sel];

    const kopf = mk('div', 'kopf');
    kopf.append(knopf('← Übersicht', 'zurueck', () => waehle(null)));
    const typ = mk('p', 'typ', TYPTEXT[e.typ]);
    kopf.append(typ, mk('h2', null, mitNummer(e)));
    p.append(kopf);

    const r = P.rundgang.indexOf(e.id);
    if (r >= 0) {
      const nav = mk('div', 'rundgang');
      nav.append(knopf('←', 'rk', () => waehle(P.rundgang[r - 1], null, true)), mk('span', 'rtext', ABSCHNITT[e.id] ? 'Abschnitt ' + ABSCHNITT[e.id] : 'Rundgang'),
        knopf('→', 'rk', () => waehle(P.rundgang[r + 1], null, true)));
      nav.firstChild.disabled = r === 0;
      nav.lastChild.disabled = r === P.rundgang.length - 1;
      p.append(nav);
    }

    if (AUSFUEHRUNG[e.typ]) p.append(mk('p', 'ausfuehrung', AUSFUEHRUNG[e.typ]));
    if (e.text) p.append(abschnitt('Was passiert hier', mk('p', null, e.text)));
    if (hatAblauf(e) && e.diagramm) p.append(knopf('Ablauf öffnen ⊞', 'haupt-knopf', () => waehle(null, e.diagramm)));
    if (e.anleitung) p.append(abschnitt('So gehst du vor', liste(e.anleitung, true)));
    if (e.baum) p.append(abschnitt('Ordnerstruktur', mk('pre', 'baum', e.baum)));
    if (e.dateien) {
      const dl = mk('dl', 'dateien');
      e.dateien.forEach(([k, t]) => dl.append(mk('dt', null, k), mk('dd', null, t)));
      p.append(abschnitt('Dateien', dl));
    }
    if (e.offen) p.append(abschnitt('Noch offen', liste(e.offen), 'offen'));
    if (e.hinweise) p.append(abschnitt('Wichtig', liste(e.hinweise), 'hinweis'));
    if (e.werkzeuge) p.append(abschnitt('Werkzeuge', liste(e.werkzeuge)));
    if (e.bilder) {
      const g = mk('div', 'bilder');
      for (const b of e.bilder) {
        const fig = mk('figure');
        const img = mk('img');
        img.src = b.datei; img.alt = b.text || ''; img.loading = 'lazy';
        img.onclick = () => oeffne({ titel: b.text || e.titel, datei: b.datei, art: 'bild' });
        fig.append(img);
        if (b.text) fig.append(mk('figcaption', null, b.text));
        g.append(fig);
      }
      p.append(abschnitt('Bilder', g));
    }
    if (e.unterlagen) p.append(abschnitt('Unterlagen', unterlagenListe(e.unterlagen)));
    if (e.siehe) {
      const box = mk('div', 'verweise');
      e.siehe.forEach(id => box.append(verweis(id, ALLE[id].baum ? 'Ordnerstruktur' : null)));
      p.append(abschnitt('Siehe auch', box));
    }

    const gruppen = { 'Kommt von': [], 'Geht weiter an': [], 'Liest': [], 'Schreibt': [] };
    D.fluesse.forEach(f => {
      const daten = f.art === 'daten';
      if (f.nach === e.id) gruppen[daten && !istDaten(e) ? 'Liest' : 'Kommt von'].push([f.von, f.label]);
      if (f.von === e.id) gruppen[daten && !istDaten(e) ? 'Schreibt' : 'Geht weiter an'].push([f.nach, f.label]);
    });
    for (const [t, l] of Object.entries(gruppen)) {
      if (!l.length) continue;
      const box = mk('div', 'verweise');
      l.forEach(([id, label]) => box.append(verweis(id, label)));
      p.append(abschnitt(t, box));
    }
  }

  function uebersicht(p) {
    const kopf = mk('div', 'kopf');
    kopf.append(mk('p', 'typ', D.id === 'haupt' ? 'Übersicht' : (ELTERN[D.id] ? (ELTERN[D.id].typ === 'aufruf' ? 'Aufgerufener Prozess' : 'Teilprozess') : D.lanes.some(l => l.pool) ? 'Eigene Prozesse' : 'Eigener Prozess')), mk('h2', null, D.titel));
    p.append(kopf);
    if (D.id === 'haupt') {
      P.einstieg.forEach(t => p.append(mk('p', null, t)));
      p.append(knopf('Rundgang starten →', 'haupt-knopf', () => waehle(P.rundgang[0], null, true)));
      if (P.abschnitte) {
        const box = mk('div', 'verweise');
        P.abschnitte.forEach((a, i) => { const b = knopf('', 'verweis', () => waehle(a.schritte[0], null, true)); b.append(mk('span', 'vnr', i + 1), mk('span', 'vname', a.titel)); box.append(b); });
        p.append(abschnitt('Abschnitte', box));
      }
      if (P.unterlagen) p.append(abschnitt('Unterlagen', unterlagenListe(P.unterlagen)));
    } else {
      const el = ELTERN[D.id];
      if (D.beschreibung) p.append(mk('p', null, D.beschreibung));
      if (D.uebergeordnet) p.append(knopf('← Zurück zu ' + P.diagramme[D.uebergeordnet].titel, 'haupt-knopf', () => waehle(null, D.uebergeordnet)));
      if (el && el.text && !D.beschreibung) p.append(mk('p', null, el.text));
      if (el) p.append(knopf('← Zurück zu ' + P.diagramme[el.diagramm_id].titel, 'haupt-knopf', () => waehle(el.id, null, true)));
    }
    p.append(abschnitt('Legende (BPMN 2.0, ISO/IEC 19510)', legende()));
  }

  function legende() {
    const box = mk('div', 'legende');
    const eintraege = [
      ['start', 'Start'], ['ende', 'Ende'], ['benutzer', 'Aufgabe von Hand'], ['service', 'Automatische Aufgabe'],
      ['skript', 'Skript'], ['teilprozess', 'Teilprozess, zum Öffnen'], ['aufruf', 'Aufruf eines Ablaufs, zum Öffnen'], ['gateway', 'Entscheid oder Zusammenführung'],
      ['datenobjekt', 'Datei'], ['sammlung', 'Mehrere Dateien'], ['datenspeicher', 'Ablage oder Datenbank'], ['ablauf', 'Ablauf (Sequenzfluss)'], ['daten', 'Daten lesen oder schreiben'],
      ['nummer', 'Nummer des Schrittes: Abschnitt und Schritt']
    ];
    const benutzt = new Set(Object.values(ALLE).map(e => e.typ));
    for (const [typ, t] of eintraege) {
      if (TYPTEXT[typ] && !benutzt.has(typ)) continue;   // nur Symbole, die vorkommen
      const m = document.createElementNS(SVGNS, 'svg');
      m.setAttribute('viewBox', '-26 -20 52 40');
      m.setAttribute('class', 'muster');
      m.setAttribute('aria-hidden', 'true');
      if (typ === 'ablauf' || typ === 'daten') m.innerHTML = `<path class="fl ${typ}" d="M-22 0H20" marker-end="url(#l-${typ})"/><defs><marker id="l-${typ}" viewBox="0 0 10 10" refX="10" refY="5" markerWidth="8" markerHeight="8" markerUnits="userSpaceOnUse" orient="auto"><path class="${typ === 'ablauf' ? 'spitze' : 'spitze-offen'}" d="M0 0L10 5L0 10${typ === 'ablauf' ? 'z' : ''}"/></marker></defs>`;
      else if (typ === 'nummer') m.innerHTML = plakette(0, 0, '5.3');
      else {
        const e = { id: 'x', typ: typ === 'sammlung' ? 'datenobjekt' : typ, sammlung: typ === 'sammlung', x: 0, y: 0, titel: '', ohneBeschriftung: true, zeilen: [] };
        m.innerHTML = `<g transform="scale(${istAufgabe(e) ? 0.4 : 0.8})">${element(e, { nr: 1 })}</g>`;
        m.querySelector('.el').removeAttribute('tabindex');
        m.querySelector('.el').removeAttribute('role');
      }
      box.append(m, mk('span', null, t));
    }
    return box;
  }

  // ===========================================================================
  // 5 Bedienung
  // ===========================================================================
  const vp = $('vp'), stage = $('stage');
  stage.append(svg);

  function setzeZoom(nz, mitte) {
    nz = Math.max(0.3, Math.min(2.5, Math.round(nz * 100) / 100));
    const cx = (vp.scrollLeft + vp.clientWidth / 2) / z, cy = (vp.scrollTop + vp.clientHeight / 2) / z;
    z = nz;
    svg.style.width = W * z + 'px';
    svg.style.height = H * z + 'px';
    $('zval').textContent = Math.round(z * 100) + ' %';
    if (mitte !== false) { vp.scrollLeft = cx * z - vp.clientWidth / 2; vp.scrollTop = cy * z - vp.clientHeight / 2; }
  }
  function einpassen() {
    const breit = (vp.clientWidth - 16) / W;   // schmale Bildschirme: nur nach der Breite einpassen
    setzeZoom(vp.clientWidth < 700 ? breit : Math.min(breit, (vp.clientHeight - 16) / H), false);
    vp.scrollLeft = 0; vp.scrollTop = 0;
  }
  function zentriere(e) {
    const ruhig = matchMedia('(prefers-reduced-motion: reduce)').matches;
    const y0 = D.lanes[0].y0 - 20;
    vp.scrollTo({ left: e.x * z - vp.clientWidth / 2, top: (e.y - y0) * z - vp.clientHeight / 2, behavior: ruhig ? 'auto' : 'smooth' });
  }
  $('zin').onclick = () => { eigenerZoom = true; setzeZoom(z * 1.2); };
  $('zout').onclick = () => { eigenerZoom = true; setzeZoom(z / 1.2); };
  $('zfit').onclick = () => { eigenerZoom = false; einpassen(); };
  addEventListener('resize', () => { if (!eigenerZoom) einpassen(); });

  // Klick und Tastatur auf Elementen
  svg.addEventListener('click', ev => {
    const g = ev.target.closest('.el');
    if (g) { ev.stopPropagation(); waehle(g.dataset.id === sel ? null : g.dataset.id); }
  });
  svg.addEventListener('dblclick', ev => {
    const g = ev.target.closest('.el'), e = g && ALLE[g.dataset.id];
    if (e && hatAblauf(e) && e.diagramm) waehle(null, e.diagramm);
  });
  svg.addEventListener('keydown', ev => {
    const g = ev.target.closest('.el');
    if (g && (ev.key === 'Enter' || ev.key === ' ')) { ev.preventDefault(); waehle(g.dataset.id); }
  });
  document.addEventListener('keydown', ev => {
    if (ev.key === 'Escape' && sel && !$('dialog').open) waehle(null);
  });

  // Ziehen verschiebt die Ansicht, ein Klick ins Leere hebt die Auswahl auf
  let zug = null;
  vp.addEventListener('pointerdown', ev => {
    if (ev.pointerType !== 'mouse' || ev.button !== 0 || ev.target.closest('.el')) return;
    zug = { x: ev.clientX, y: ev.clientY, l: vp.scrollLeft, t: vp.scrollTop, bewegt: false };
  });
  addEventListener('pointermove', ev => {
    if (!zug) return;
    const dx = ev.clientX - zug.x, dy = ev.clientY - zug.y;
    if (!zug.bewegt && Math.abs(dx) + Math.abs(dy) > 4) { zug.bewegt = true; vp.classList.add('zieht'); }
    if (zug.bewegt) { vp.scrollLeft = zug.l - dx; vp.scrollTop = zug.t - dy; }
  });
  addEventListener('pointerup', () => {
    if (!zug) return;
    if (!zug.bewegt && sel) waehle(null);
    zug = null;
    vp.classList.remove('zieht');
  });

  // Filter
  const filterKnoepfe = [['alle', 'Alle'], ['hand', 'Von Hand'], ['auto', 'Automatisch'], ['unterlagen', 'Mit Unterlagen']];
  for (const [f, t] of filterKnoepfe) {
    const b = knopf(t, 'chip', () => {
      filter = f;
      document.querySelectorAll('#filter .chip').forEach(c => c.setAttribute('aria-pressed', c === b ? 'true' : 'false'));
      if (sel) waehle(null); else hervorheben();
    });
    b.setAttribute('aria-pressed', f === 'alle' ? 'true' : 'false');
    $('filter').append(b);
  }

  // Dialog für Seiten und Bilder
  function oeffne(u) {
    const dlg = $('dialog'), inhalt = $('dinhalt');
    $('dtitel').textContent = u.titel;
    $('dneu').href = u.datei;
    inhalt.textContent = '';
    if (u.art === 'bild') { const img = mk('img'); img.src = u.datei; img.alt = u.titel; inhalt.append(img); }
    else {
      const f = mk('iframe');
      f.src = u.datei; f.title = u.titel;
      f.onload = () => { try { f.contentDocument.documentElement.dataset.theme = istDunkel() ? 'dark' : 'light'; } catch (e) { /* fremde Seite */ } };
      inhalt.append(f);
    }
    dlg.showModal();
  }
  $('dzu').onclick = () => $('dialog').close();
  $('dialog').addEventListener('click', ev => { if (ev.target === $('dialog')) $('dialog').close(); });

  // Hell oder dunkel, die Wahl bleibt im Browser gespeichert
  const wurzel = document.documentElement;
  const istDunkel = () => wurzel.dataset.theme ? wurzel.dataset.theme === 'dark' : matchMedia('(prefers-color-scheme: dark)').matches;
  function themaKnopf() {
    const b = $('thema'), d = istDunkel();
    b.textContent = d ? '☀' : '☾';
    b.setAttribute('aria-label', d ? 'Helles Design' : 'Dunkles Design');
    b.title = b.getAttribute('aria-label');
  }
  $('thema').onclick = () => {
    wurzel.dataset.theme = istDunkel() ? 'light' : 'dark';
    try { localStorage.setItem('lcawf-thema', wurzel.dataset.theme); } catch (e) { /* ohne Speicher gilt die Wahl bis zum Neuladen */ }
    themaKnopf();
  };
  matchMedia('(prefers-color-scheme: dark)').addEventListener('change', themaKnopf);
  themaKnopf();
  if (P.pdf) $('pdf').href = P.pdf;

  // Download-Menü: schliesst nach der Wahl, bei einem Klick daneben und mit Escape
  const menue = $('download');
  document.addEventListener('click', ev => { if (!menue.contains(ev.target) || ev.target.closest('a')) menue.open = false; });
  menue.addEventListener('keydown', ev => {
    if (ev.key !== 'Escape' || !menue.open) return;
    ev.stopPropagation();   // sonst schliesst Escape auch das gewählte Element
    menue.open = false;
    menue.querySelector('summary').focus();
  });

  // Start: Element oder Teilprozess aus der Adresse
  function ausAdresse() {
    const h = decodeURIComponent(location.hash.slice(1));
    if (ALLE[h]) waehle(h, null, true);
    else waehle(null, P.diagramme[h] ? h : 'haupt');
  }
  $('titel').textContent = P.titel;
  $('untertitel').textContent = P.untertitel;
  $('stand').textContent = 'Stand ' + P.stand;
  addEventListener('hashchange', ausAdresse);
  ausAdresse();
}
