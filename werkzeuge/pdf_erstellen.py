"""
Erzeugt dokumente/lca-workflow-bpmn.pdf aus daten/prozess.js.

Nach jeder Änderung an daten/prozess.js ausführen, damit PDF und Seite übereinstimmen:
    python werkzeuge/pdf_erstellen.py
Voraussetzungen: Node.js (liest die Datendatei) und  pip install reportlab

Inhalt des PDF (A3 quer):
  1  Hauptdiagramm in BPMN 2.0 mit nummerierten Schritten und Legende
  2  eigene, aufgerufene und Teilprozesse, je eine Seite
  3  Beschreibung jedes Schrittes nach Abschnitten, in der Reihenfolge des Rundgangs:
     was passiert, Vorgehen, Hinweise, Werkzeuge, Ordnerstruktur, Unterlagen
Die Geometrie (Formen, Wege der Flüsse) folgt denselben Regeln wie assets/js/app.js.
"""
import json, math, os, subprocess, sys
from xml.sax.saxutils import escape

from reportlab.lib.colors import HexColor, white
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import A3, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (BaseDocTemplate, Flowable, Frame, KeepTogether, NextPageTemplate,
                                PageBreak, PageTemplate, Paragraph, Preformatted, Spacer)

WURZEL = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ZIEL = os.path.join(WURZEL, 'dokumente', 'lca-workflow-bpmn.pdf')

# --- Daten lesen ------------------------------------------------------------------------------
JS = ("const vm=require('vm'),fs=require('fs');const c={window:{}};"
      "vm.runInNewContext(fs.readFileSync('daten/prozess.js','utf8'),c);"
      "process.stdout.write(JSON.stringify(c.window.PROZESS))")
P = json.loads(subprocess.run(['node', '-e', JS], cwd=WURZEL, capture_output=True, check=True).stdout.decode('utf-8'))
ALLE = {}
for did, d in P['diagramme'].items():
    d['id'] = did
    d['aufrufer'] = [e for x in P['diagramme'].values() for e in x['elemente'] if e.get('diagramm') == did]
    d['teilprozess'] = bool(d['aufrufer'])
    d['aufruf'] = any(e['typ'] == 'aufruf' for e in d['aufrufer'])
    for e in d['elemente']:
        e['diagramm_id'] = did
        ALLE[e['id']] = e
NUMMER = {eid: f'{i}.{k}' for i, a in enumerate(P['abschnitte'], 1) for k, eid in enumerate(a['schritte'], 1)}   # wie auf der Seite und in den Bildern
ADRESSE = P.get('adresse', '').rstrip('/') + '/'

# --- Schriften ----------------------------------------------------------------------------------
def schrift(name, kandidaten, ersatz):
    for k in kandidaten:
        p = os.path.join(os.environ.get('WINDIR', 'C:/Windows'), 'Fonts', k)
        for q in (p, '/usr/share/fonts/truetype/dejavu/' + k):
            if os.path.exists(q):
                pdfmetrics.registerFont(TTFont(name, q))
                return name
    return ersatz
F = schrift('Text', ['segoeui.ttf', 'DejaVuSans.ttf'], 'Helvetica')
FB = schrift('TextFett', ['segoeuib.ttf', 'DejaVuSans-Bold.ttf'], 'Helvetica-Bold')
FM = schrift('Mono', ['consola.ttf', 'DejaVuSansMono.ttf'], 'Courier')

INK, MUT, LINIE, AKZENT = HexColor('#18212b'), HexColor('#566270'), HexColor('#7d8996'), HexColor('#1f4e8c')
LANE = {1: '#f3f5f7', 2: '#f1f5fb', 3: '#eef7f8'}
TASK = {1: '#e3e7eb', 2: '#dce7f7', 3: '#d5eef0'}
TYPTEXT = {'start': 'Startereignis', 'ende': 'Endereignis', 'benutzer': 'Aufgabe von Hand', 'service': 'Automatische Aufgabe',
           'skript': 'Skriptaufgabe', 'manuell': 'Manuelle Aufgabe', 'teilprozess': 'Teilprozess', 'aufruf': 'Aufruf-Aktivität', 'gateway': 'Entscheid',
           'datenobjekt': 'Datei', 'datenspeicher': 'Ablage oder Datenbank'}
AUFGABEN = {'benutzer', 'service', 'skript', 'manuell', 'teilprozess', 'aufruf'}
MIT_ABLAUF = ('teilprozess', 'aufruf')
HALB = {'aufgabe': (52, 31), 'gateway': (20, 20), 'start': (16, 16), 'ende': (16, 16), 'datenobjekt': (13, 17), 'datenspeicher': (20, 18), 'verweis': (13, 13)}

def halb(e): return HALB['aufgabe' if e['typ'] in AUFGABEN else e['typ']]
def ist_daten(e): return e['typ'] in ('datenobjekt', 'datenspeicher')

def zeilen(e, mx=17):
    if e.get('zeilen'): return e['zeilen']
    out, z = [], ''
    for w in e['titel'].split(' '):
        if z and len(z + ' ' + w) > mx: out.append(z); z = w
        else: z = (z + ' ' + w) if z else w
    if z: out.append(z)
    return out

def rand(e, tx, ty):
    hw, hh = halb(e); dx, dy = tx - e['x'], ty - e['y']
    s = 1 / max(abs(dx) / hw, abs(dy) / hh)
    return [e['x'] + dx * s, e['y'] + dy * s]

def weg(f, idx):
    if f.get('punkte'): return f['punkte']
    a, b = idx[f['von']], idx[f['nach']]
    (aw, ah), (bw, bh) = halb(a), halb(b)
    if f.get('art') == 'daten': return [rand(a, b['x'], b['y']), rand(b, a['x'], a['y'])]
    sg = lambda v: (v > 0) - (v < 0)
    if a['y'] == b['y']: s = sg(b['x'] - a['x']); return [[a['x'] + s * aw, a['y']], [b['x'] - s * bw, b['y']]]
    if a['x'] == b['x']: s = sg(b['y'] - a['y']); return [[a['x'], a['y'] + s * ah], [b['x'], b['y'] - s * bh]]
    sx, sy = sg(b['x'] - a['x']), sg(b['y'] - a['y'])
    return [[a['x'] + sx * aw, a['y']], [b['x'], a['y']], [b['x'], b['y'] - sy * bh]]

# --- Diagramm zeichnen ------------------------------------------------------------------------
class Diagramm(Flowable):
    """Zeichnet ein Diagramm aus prozess.js in die verfügbare Fläche.

    Für die Bilder der Arbeit (bilder_erstellen.py) gibt es zusätzlich die Angaben x0, rand, randy
    (Ausschnitt), ohne_pool und nummern (für die Übersicht) und den Typ «verweis»."""
    def __init__(self, d, breite, hoehe):
        super().__init__()
        self.d, self.width, self.height = d, breite, hoehe

    def draw(self):
        d, c = self.d, self.canv
        y0, y1 = d['lanes'][0]['y0'] - d.get('randy', 20), d['lanes'][-1]['y1'] + d.get('randy', 20)
        x0, nummern = d.get('x0', 0), d.get('nummern', NUMMER)
        s = min(self.width / (d['breite'] - x0), self.height / (y1 - y0))
        ox = (self.width - (d['breite'] - x0) * s) / 2 - x0 * s
        X = lambda x: ox + x * s
        Y = lambda y: self.height - (y - y0) * s
        idx = {e['id']: e for e in d['elemente']}
        lanes = {l['id']: (l, i) for i, l in enumerate(d['lanes'])}

        def txt(x, y, t, size, font=F, col=INK, anker='middle'):
            c.setFillColor(col); c.setFont(font, size * s)
            {'start': c.drawString, 'middle': c.drawCentredString, 'end': c.drawRightString}[anker](X(x), Y(y), t)

        def kopf(x, ya, yb, breite, name, zusatz=None, linie=True):   # ISO/IEC 19510: Linie beim Pool, keine bei der Bahn (10.8)
            c.setFillColor(white); c.setStrokeColor(MUT); c.setLineWidth(.8)
            if linie: c.rect(X(x), Y(yb), breite * s, (yb - ya) * s, fill=1)
            for dx, t, f, col, gr in ((17 if zusatz else 18, name, FB, INK, 11.5), (30, zusatz, F, MUT, 10)):
                if not t: continue
                c.saveState(); c.translate(X(x + dx), Y((ya + yb) / 2)); c.rotate(90)
                c.setFillColor(col); c.setFont(f, gr * s); c.drawCentredString(0, 0, t); c.restoreState()

        # Pool und Bahnen
        x1 = d['breite'] - d.get('rand', 40)
        if d.get('teilprozess'):   # aufgeklappter Teilprozess: kein Pool, nur der Rahmen der Aktivität
            l = d['lanes'][0]
            c.setFillColor(HexColor(LANE[l.get('farbe', 2)])); c.setStrokeColor(INK); c.setLineWidth((3.6 if d.get('aufruf') else 1.6) * s)
            c.roundRect(X(40), Y(d['lanes'][-1]['y1']), (x1 - 40) * s, (d['lanes'][-1]['y1'] - l['y0']) * s, 14 * s, fill=1)
            txt(56, l['y0'] + 24, d['titel'], 13, FB, anker='start')
        for i, l in ([] if d.get('teilprozess') else enumerate(d['lanes'])):
            fb = l.get('farbe', i + 1)
            c.setFillColor(HexColor(LANE[fb])); c.setStrokeColor(MUT); c.setLineWidth(.8)
            c.rect(X(68), Y(l['y1']), (x1 - 68) * s, (l['y1'] - l['y0']) * s, fill=1)
            kopf(68, l['y0'], l['y1'], 36, l['name'], l.get('werkzeug'), linie=False)
        if not d.get('teilprozess') and not d.get('ohne_pool'):   # ein Pool pro Prozess
            for q in d['lanes'] if any(l.get('pool') for l in d['lanes']) else [dict(pool=d['titel'], y0=d['lanes'][0]['y0'], y1=d['lanes'][-1]['y1'])]:
                kopf(40, q['y0'], q['y1'], 28, q['pool'])

        # Flüsse
        for f in d['fluesse']:
            p = weg(f, idx); daten = f.get('art') == 'daten'
            c.setStrokeColor(LINIE if daten else INK); c.setLineWidth((1.1 if daten else 1.3) * s)
            c.setDash([1.5 * s, 3 * s] if daten else [])
            pa = c.beginPath(); pa.moveTo(X(p[0][0]), Y(p[0][1]))
            for q in p[1:]: pa.lineTo(X(q[0]), Y(q[1]))
            c.drawPath(pa); c.setDash([])
            (ax, ay), (bx, by) = p[-2], p[-1]
            w = math.atan2(-(by - ay), bx - ax)
            sp = [(X(bx) - 9 * s * math.cos(w + k), Y(by) - 9 * s * math.sin(w + k)) for k in (.42, -.42)]
            pa = c.beginPath(); pa.moveTo(*sp[0]); pa.lineTo(X(bx), Y(by)); pa.lineTo(*sp[1])
            if not daten: pa.close(); c.setFillColor(INK)
            c.drawPath(pa, fill=0 if daten else 1)
            if f.get('label'):
                lx, ly, la = f.get('labelBei') or [(p[0][0] + p[1][0]) / 2 + 6, (p[0][1] + p[1][1]) / 2 - 6, 'start']
                txt(lx, ly, f['label'], 10.5, anker=la)

        # Elemente
        for e in d['elemente']:
            x, y = e['x'], e['y']
            l, i = lanes.get(e.get('lane'), ({}, 1))
            fb = l.get('farbe', i + 1)
            c.setStrokeColor(INK); c.setLineWidth(1.4 * s); c.setFillColor(white)
            if e['typ'] in AUFGABEN:
                c.setFillColor(HexColor(TASK[fb]))
                c.setLineWidth((3.6 if e['typ'] == 'aufruf' else 1.4) * s)
                c.roundRect(X(x - 52), Y(y + 31), 104 * s, 62 * s, 8 * s, fill=1)
                self.icon(e['typ'], X(x - 40), Y(y - 19), s)
                z = zeilen(e)
                for k, t in enumerate(z): txt(x, y + 4 - (len(z) - 1) * 6.5 + k * 13, t, 11)
                if e['typ'] in MIT_ABLAUF:
                    c.setLineWidth(s); c.rect(X(x - 6), Y(y + 29), 12 * s, 12 * s)
                    c.line(X(x - 3.5), Y(y + 23), X(x + 3.5), Y(y + 23)); c.line(X(x), Y(y + 19.5), X(x), Y(y + 26.5))
            elif e['typ'] == 'gateway':
                pa = c.beginPath(); pa.moveTo(X(x), Y(y - 20)); pa.lineTo(X(x + 20), Y(y)); pa.lineTo(X(x), Y(y + 20)); pa.lineTo(X(x - 20), Y(y)); pa.close()
                c.drawPath(pa, fill=1); c.setLineWidth(2.6 * s)
                c.line(X(x - 6), Y(y - 6), X(x + 6), Y(y + 6)); c.line(X(x - 6), Y(y + 6), X(x + 6), Y(y - 6))
            elif e['typ'] in ('start', 'ende'):
                c.setLineWidth((3.6 if e['typ'] == 'ende' else 1.4) * s); c.circle(X(x), Y(y), 16 * s, fill=1)
            elif e['typ'] == 'verweis':   # Fortsetzung in einem anderen Bild: Link-Zwischenereignis, Pfeil voll = weiter mit, leer = von
                c.setLineWidth(s); c.circle(X(x), Y(y), 13 * s, fill=1); c.circle(X(x), Y(y), 10.4 * s)
                pa = c.beginPath()
                for k, (px, py) in enumerate([(-6, -2.2), (.5, -2.2), (.5, -5.2), (6.5, 0), (.5, 5.2), (.5, 2.2), (-6, 2.2)]):
                    (pa.lineTo if k else pa.moveTo)(X(x + px), Y(y + py))
                pa.close(); wirft = any(f['nach'] == e['id'] for f in d['fluesse'])
                c.setFillColor(INK if wirft else white); c.drawPath(pa, fill=1)
            elif e['typ'] == 'datenobjekt':
                pa = c.beginPath(); pa.moveTo(X(x - 13), Y(y - 17)); pa.lineTo(X(x + 5), Y(y - 17)); pa.lineTo(X(x + 13), Y(y - 9))
                pa.lineTo(X(x + 13), Y(y + 17)); pa.lineTo(X(x - 13), Y(y + 17)); pa.close(); c.drawPath(pa, fill=1)
                c.setLineWidth(s); c.line(X(x + 5), Y(y - 17), X(x + 5), Y(y - 9)); c.line(X(x + 5), Y(y - 9), X(x + 13), Y(y - 9))
                if e.get('sammlung'):   # BPMN: mehrere Dateien
                    c.setLineWidth(1.4 * s)
                    for k in (-4, 0, 4): c.line(X(x + k), Y(y + 5), X(x + k), Y(y + 13))
            elif e['typ'] == 'datenspeicher':
                c.rect(X(x - 20), Y(y + 13), 40 * s, 26 * s, fill=1, stroke=0)
                c.ellipse(X(x - 20), Y(y + 18), X(x + 20), Y(y + 8), fill=1)
                c.rect(X(x - 19.3), Y(y + 13), 38.6 * s, 20 * s, fill=1, stroke=0)
                c.line(X(x - 20), Y(y - 13), X(x - 20), Y(y + 13)); c.line(X(x + 20), Y(y - 13), X(x + 20), Y(y + 13))
                c.setLineWidth(s)
                for k in (5, 10):
                    pa = c.beginPath(); pa.arc(X(x - 20), Y(y - 18 + k), X(x + 20), Y(y - 8 + k), 180, 180); c.drawPath(pa)
                c.setLineWidth(1.4 * s); c.ellipse(X(x - 20), Y(y - 18), X(x + 20), Y(y - 8), fill=1)
            if e['typ'] not in AUFGABEN and not e.get('ohneBeschriftung'):
                b = e.get('beschriftung') or {'x': x, 'y': y + halb(e)[1] + 15, 'anker': 'middle'}
                for k, t in enumerate(e.get('zeilen') or [e['titel']]):
                    txt(b['x'], b['y'] + k * 13, t, 10, FB if e['typ'] == 'gateway' else F, MUT if k and ist_daten(e) else INK, b['anker'])
            if e['id'] in nummern:   # Nummer des Schrittes wie im Rundgang und in der Beschreibung
                hw, hh = halb(e); t = str(nummern[e['id']]); b = 8 if len(t) < 3 else 5 + 2.6 * len(t)
                c.setFillColor(AKZENT); c.roundRect(X(x + hw - b), Y(y - hh + 8), 2 * b * s, 16 * s, 8 * s, fill=1, stroke=0)
                c.setFillColor(white); c.setFont(FB, 9 * s); c.drawCentredString(X(x + hw), Y(y - hh) - 3.2 * s, t)

    def icon(self, typ, x, y, s):
        c = self.canv; c.setStrokeColor(INK); c.setLineWidth(.9 * s)
        if typ == 'benutzer':
            c.circle(x, y + 3 * s, 2.8 * s)
            pa = c.beginPath(); pa.moveTo(x - 5 * s, y - 6 * s); pa.curveTo(x - 5 * s, y + s, x + 5 * s, y + s, x + 5 * s, y - 6 * s); pa.close(); c.drawPath(pa)
        elif typ == 'service':
            c.setLineWidth(2.2 * s)
            for k in range(8):
                a = k * math.pi / 4; c.line(x + 4 * s * math.cos(a), y + 4 * s * math.sin(a), x + 6.4 * s * math.cos(a), y + 6.4 * s * math.sin(a))
            c.setLineWidth(.9 * s); c.setFillColor(white); c.circle(x, y, 4.4 * s, fill=1); c.circle(x, y, 1.7 * s)
        elif typ == 'skript':
            c.roundRect(x - 4.5 * s, y - 6 * s, 9 * s, 12 * s, 1.5 * s)
            for k in (-3, 0, 3): c.line(x - 2.5 * s, y + k * s, x + 2.5 * s, y + k * s)
        elif typ == 'manuell':
            c.roundRect(x - 5 * s, y - 5 * s, 10 * s, 9 * s, 3 * s)

class Legende(Flowable):
    """Legende der BPMN-Symbole, bricht bei Bedarf auf eine zweite Zeile um."""
    def __init__(self, breite):
        super().__init__()
        self.width = breite
        n = 2 + len(P['diagramme']) - 1
        self.eintraege = [('start', 'Start'), ('ende', 'Ende'), ('benutzer', 'Aufgabe von Hand'), ('service', 'automatische Aufgabe'),
                          ('skript', 'Skript'), ('teilprozess', 'Teilprozess (eigene Seite)'), ('aufruf', 'Aufruf eines Ablaufs (eigene Seite)'), ('gateway', 'Entscheid oder Zusammenführung'),
                          ('datenobjekt', 'Datei'), ('sammlung', 'mehrere Dateien'), ('datenspeicher', 'Ablage oder Datenbank'), ('ablauf', 'Ablauf'),
                          ('daten', 'Daten lesen oder schreiben'), ('nummer', f'Schritt, beschrieben ab Seite {n}')]
        benutzt = {e['typ'] for e in ALLE.values()}   # nur Symbole, die vorkommen
        self.eintraege = [z for z in self.eintraege if z[0] in benutzt or z[0] not in TYPTEXT]
        self.zeilen = self.umbrechen()
        self.height = 24 * len(self.zeilen)

    def umbrechen(self):
        zeilen, z, x = [], [], 62
        for typ, t in self.eintraege:
            w = 42 + pdfmetrics.stringWidth(t, F, 9.5) + 14
            if x + w > self.width and z: zeilen.append(z); z, x = [], 62
            z.append((x, typ, t)); x += w
        return zeilen + [z]

    def draw(self):
        c = self.canv
        c.setFont(FB, 10); c.setFillColor(INK); c.drawString(0, self.height - 15, 'Legende')
        for r, zeile in enumerate(self.zeilen):
            y = self.height - 12 - r * 24
            for x, typ, t in zeile:
                self.symbol(c, typ, x + 18, y)
                c.setFillColor(INK); c.setFont(F, 9.5); c.drawString(x + 40, y - 3.4, t)

    @staticmethod
    def symbol(c, typ, x, y):
        c.saveState(); c.setStrokeColor(INK); c.setLineWidth(1.1); c.setFillColor(white)
        if typ in AUFGABEN:
            c.setLineWidth(2.6 if typ == 'aufruf' else 1.1)
            c.setFillColor(HexColor(TASK[2])); c.roundRect(x - 16, y - 9, 32, 18, 4, fill=1)
            Diagramm.icon(type('L', (), {'canv': c})(), typ, x - 9, y + 2, .75)
            if typ in MIT_ABLAUF:
                c.setLineWidth(.8); c.rect(x - 4, y - 8, 8, 8); c.line(x - 2.5, y - 4, x + 2.5, y - 4); c.line(x, y - 6.5, x, y - 1.5)
        elif typ == 'gateway':
            pa = c.beginPath(); pa.moveTo(x, y + 9); pa.lineTo(x + 9, y); pa.lineTo(x, y - 9); pa.lineTo(x - 9, y); pa.close(); c.drawPath(pa, fill=1)
            c.setLineWidth(1.6); c.line(x - 3, y - 3, x + 3, y + 3); c.line(x - 3, y + 3, x + 3, y - 3)
        elif typ in ('start', 'ende'):
            c.setLineWidth(2.6 if typ == 'ende' else 1.1); c.circle(x, y, 8, fill=1)
        elif typ in ('datenobjekt', 'sammlung'):
            pa = c.beginPath(); pa.moveTo(x - 7, y + 9); pa.lineTo(x + 3, y + 9); pa.lineTo(x + 7, y + 5); pa.lineTo(x + 7, y - 9); pa.lineTo(x - 7, y - 9); pa.close(); c.drawPath(pa, fill=1)
            if typ == 'sammlung':
                for k in (-3, 0, 3): c.line(x + k, y - 7, x + k, y - 2)
        elif typ == 'datenspeicher':
            c.rect(x - 10, y - 7, 20, 14, fill=1, stroke=0); c.line(x - 10, y - 7, x - 10, y + 7); c.line(x + 10, y - 7, x + 10, y + 7)
            c.ellipse(x - 10, y + 4, x + 10, y + 10, fill=1)
            pa = c.beginPath(); pa.arc(x - 10, y - 10, x + 10, y - 4, 180, 180); c.drawPath(pa)
        elif typ in ('ablauf', 'daten'):
            c.setStrokeColor(LINIE if typ == 'daten' else INK); c.setDash([1.5, 3] if typ == 'daten' else [])
            c.line(x - 16, y, x + 15, y); c.setDash([])
            pa = c.beginPath(); pa.moveTo(x + 9, y + 4); pa.lineTo(x + 16, y); pa.lineTo(x + 9, y - 4)
            if typ == 'ablauf': pa.close(); c.setFillColor(INK)
            c.drawPath(pa, fill=typ == 'ablauf')
        elif typ == 'nummer':
            c.setFillColor(AKZENT); c.roundRect(x - 12, y - 7, 24, 14, 7, fill=1, stroke=0); c.setFillColor(white); c.setFont(FB, 8); c.drawCentredString(x, y - 2.8, '5.3')
        c.restoreState()

# --- Dokument -----------------------------------------------------------------------------------
SEITE = landscape(A3)
RAND = 34
ST = {
    'titel': ParagraphStyle('t', fontName=FB, fontSize=24, leading=28, textColor=INK),
    'unter': ParagraphStyle('u', fontName=F, fontSize=12, leading=16, textColor=MUT),
    'h': ParagraphStyle('h', fontName=FB, fontSize=13, leading=17, textColor=INK, spaceBefore=12, spaceAfter=2),
    'abschnitt': ParagraphStyle('a', fontName=FB, fontSize=16, leading=20, textColor=AKZENT, spaceBefore=18, spaceAfter=0),
    'meta': ParagraphStyle('m', fontName=F, fontSize=9, leading=12, textColor=MUT, spaceAfter=4),
    'z': ParagraphStyle('z', fontName=FB, fontSize=8.5, leading=11, textColor=MUT, spaceBefore=5, spaceAfter=1),
    'p': ParagraphStyle('p', fontName=F, fontSize=10, leading=14, textColor=INK, alignment=TA_LEFT),
    'li': ParagraphStyle('li', fontName=F, fontSize=10, leading=14, textColor=INK, leftIndent=14, bulletIndent=2),
    'wichtig': ParagraphStyle('w', fontName=F, fontSize=10, leading=14, textColor=HexColor('#8a5700'), leftIndent=14, bulletIndent=2),
    'mono': ParagraphStyle('mo', fontName=FM, fontSize=8.5, leading=11, textColor=INK),
}

def fuss(c, doc):
    c.saveState(); c.setFont(F, 8.5); c.setFillColor(MUT)
    c.drawString(RAND, 18, f"{P['titel']} · Stand {P['stand']} · {ADRESSE}")
    c.drawRightString(SEITE[0] - RAND, 18, f'Seite {doc.page}'); c.restoreState()

def link(datei):
    return datei if datei.startswith('http') else ADRESSE + datei

def schritt(e, titel=None):
    n = NUMMER.get(e['id'])
    teile = [Paragraph(escape(titel), ST['abschnitt'])] if titel else []
    teile += [Paragraph(f"{n}&nbsp;&nbsp;{escape(e['titel'])}" if n else escape(e['titel']), ST['h'])]
    lane = next((l for l in P['diagramme'][e['diagramm_id']]['lanes'] if l['id'] == e.get('lane')), None)
    meta = TYPTEXT[e['typ']] + (f" · {lane['name']} ({lane.get('werkzeug', '')})" if lane else '')
    teile.append(Paragraph(escape(meta) + f' · <link href="{ADRESSE}#{e["id"]}" color="#1f4e8c">online</link>', ST['meta']))
    if e.get('text'): teile.append(Paragraph(escape(e['text']), ST['p']))
    if e['typ'] in MIT_ABLAUF and e.get('diagramm'):
        teile.append(Paragraph('Der Ablauf im Innern steht auf einer eigenen Seite: ' + escape(P['diagramme'][e['diagramm']]['titel']) + '.', ST['p']))
    if e.get('anleitung'):
        teile.append(Paragraph('So gehst du vor', ST['z']))
        teile += [Paragraph(escape(t), ST['li'], bulletText=f'{i}.') for i, t in enumerate(e['anleitung'], 1)]
    if e.get('offen'):
        teile.append(Paragraph('Noch offen', ST['z']))
        teile += [Paragraph(escape(t), ST['wichtig'], bulletText='?') for t in e['offen']]
    if e.get('hinweise'):
        teile.append(Paragraph('Wichtig', ST['z']))
        teile += [Paragraph(escape(t), ST['wichtig'], bulletText='!') for t in e['hinweise']]
    if e.get('werkzeuge'):
        teile += [Paragraph('Werkzeuge', ST['z']), Paragraph(escape(', '.join(e['werkzeuge'])), ST['p'])]
    if e.get('baum'):
        teile += [Paragraph('Ordnerstruktur', ST['z']), Preformatted(e['baum'], ST['mono'])]
    if e.get('dateien'):
        teile.append(Paragraph('Dateien', ST['z']))
        teile += [Paragraph(f'<font name="{FM}">{escape(k)}</font>&nbsp;&nbsp;{escape(t)}', ST['li']) for k, t in e['dateien']]
    if e.get('unterlagen'):
        teile.append(Paragraph('Unterlagen', ST['z']))
        teile += [Paragraph(f'<link href="{escape(link(u["datei"]))}" color="#1f4e8c">{escape(u["titel"])}</link>', ST['li'], bulletText='›') for u in e['unterlagen']]
    if e.get('siehe'):
        teile.append(Paragraph('Siehe auch: ' + ', '.join(f"{NUMMER.get(i, '')} {escape(ALLE[i]['titel'])}".strip() for i in e['siehe']), ST['meta']))
    return KeepTogether(teile)

def main():
    bw, bh = SEITE[0] - 2 * RAND, SEITE[1] - 2 * RAND - 20
    doc = BaseDocTemplate(ZIEL, pagesize=SEITE, title=P['titel'] + ' – BPMN-Prozessmodell', author='LCA Workflow',
                          leftMargin=RAND, rightMargin=RAND, topMargin=RAND, bottomMargin=RAND + 16)
    spalte = (bw - 2 * 24) / 3
    doc.addPageTemplates([
        PageTemplate('bild', [Frame(RAND, RAND + 16, bw, bh + 4, id='b', showBoundary=0)], onPage=fuss),
        PageTemplate('text', [Frame(RAND + i * (spalte + 24), RAND + 16, spalte, bh + 4, id=f't{i}') for i in range(3)], onPage=fuss),
    ])
    kopf_h = 92
    teile = [Paragraph(escape(P['titel']), ST['titel']), Spacer(1, 4),
             Paragraph(escape(P['untertitel']) + f' · BPMN 2.0 (ISO/IEC 19510) · Stand {escape(P["stand"])}', ST['unter']), Spacer(1, 6),
             Paragraph(escape(' '.join(P.get('einstieg', [])[:1])) + ' Die Nummern führen zur Beschreibung der Schritte ab Seite '
                       + str(2 + len(P['diagramme']) - 1) + '.', ST['p']), Spacer(1, 8),
             Diagramm(P['diagramme']['haupt'], bw, bh - kopf_h - 50), Spacer(1, 8), Legende(bw)]
    for did, d in P['diagramme'].items():
        if did == 'haupt': continue
        eltern = next((e for e in ALLE.values() if e.get('diagramm') == did), None)
        art = 'Aufgerufener Prozess: ' if d['aufruf'] else 'Teilprozess: ' if eltern else 'Eigene Prozesse: ' if any(l.get('pool') for l in d['lanes']) else 'Eigener Prozess: '
        teile += [PageBreak(), Paragraph(art + escape(d['titel']), ST['titel']), Spacer(1, 4),
                  Paragraph(escape(d.get('beschreibung') or (eltern['text'] if eltern else '')), ST['unter']), Spacer(1, 10),
                  Diagramm(d, bw, bh * .55), Spacer(1, 14)]
        teile += [schritt(e) for e in d['elemente'] if e['typ'] in AUFGABEN and e['id'] not in NUMMER]   # die übrigen stehen in der Schrittliste
    teile += [NextPageTemplate('text'), PageBreak(), Paragraph('Die Schritte im Einzelnen', ST['titel']), Spacer(1, 4),
              Paragraph('Nummeriert nach Abschnitt und Schritt, gleich wie im Diagramm, auf der Online-Seite und in den Bildern der Arbeit.', ST['unter'])]
    rundgang, beginn, letzter = P.get('rundgang', []), {}, 0   # Abschnittstitel vor dem ersten Eintrag jedes Abschnitts
    for k, eid in enumerate(rundgang):
        if eid in NUMMER or ALLE[eid]['typ'] == 'start':       # ein Startereignis gehört zum folgenden Schritt
            nr = int(next(NUMMER[x] for x in rundgang[k:] if x in NUMMER).split('.')[0])
            if nr != letzter: beginn[eid] = f"{nr}  {P['abschnitte'][nr - 1]['titel']}"
            letzter = nr
    teile += [schritt(ALLE[i], beginn.get(i)) for i in rundgang]
    if P.get('unterlagen'):
        teile += [Paragraph('Weitere Unterlagen', ST['h'])]
        teile += [Paragraph(f'<link href="{escape(link(u["datei"]))}" color="#1f4e8c">{escape(u["titel"])}</link>', ST['li'], bulletText='›')
                  for u in P['unterlagen'] if not u['datei'].endswith('.pdf')]
    doc.build(teile)
    print('geschrieben:', os.path.relpath(ZIEL, WURZEL))

if __name__ == '__main__':
    main()
