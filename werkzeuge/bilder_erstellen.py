"""
Erzeugt aus daten/prozess.js nummerierte Teilbilder des Prozesses für die Bachelorarbeit.

    python werkzeuge/bilder_erstellen.py
Voraussetzungen: Node.js und  pip install reportlab pypdfium2 pillow python-docx

Ergebnis in dokumente/prozessbilder/:
  00-uebersicht.png … 10-….png   Bilder in 400 dpi, höchstens 16 cm breit, überall gleiche Schriftgrösse
  prozess-schritt-fuer-schritt.docx   jedes Bild mit Beschriftung in einer eigenen Tabelle, dazu die Schritte

Einteilung, Nummern, Titel, Typen und Beschreibungen kommen aus prozess.js. Hier stehen nur Lage und Einleitungen:
  'id': (x, y)  oder  'id': (x, y, Beschriftung-x, Beschriftung-y, Anker)
  'v…': (x, y, Abschnitt, Text …)  Verweis auf einen anderen Abschnitt (Link-Ereignis)
Die Nummern sind dieselben wie auf der Seite und im PDF («abschnitte» in prozess.js).
"""
import io, os

import pypdfium2 as pdfium
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from reportlab.pdfgen.canvas import Canvas

import pdf_erstellen as pdf

ORDNER = os.path.join(pdf.WURZEL, 'dokumente', 'prozessbilder')
MASS = 16 / 2.54 * 72 / 590      # Punkte je Zeichnungseinheit: 590 Einheiten = 16 cm
DPI = 400
IM, AUTOR, PL = ('Informationsmanagement', 2), ('Autor:in', 1), ('Projektleitung', 3)

ABSCHNITTE = [
    dict(nr='1', datei='grundlagen-pflegen', breite=520,
         einleitung='Zwei eigene Prozesse, unabhängig vom einzelnen Projekt. Die Materialdatenbank wird nachgeführt, sobald neue Umweltkennwerte vorliegen, die Bauteilliste, sobald ein Bauteil fehlt oder sich ändert.',
         bahnen=[(IM, 100, 285), (IM, 301, 480)], pools=['Materialdatenbank pflegen', 'Bauteilliste pflegen'],
         lage={'gp-start': (162, 165), 'gp-pflegen': (290, 165), 'gp-ende': (435, 165), 'gp-db': (290, 257, 316, 261, 'start'),
               'gp-start-bauteile': (162, 350), 'gp-bauteile': (290, 350), 'gp-ende-bauteile': (435, 350), 'gp-liste': (290, 442, 316, 446, 'start')},
         zeilen={'gp-start': ['Neue KBOB-Version', 'oder EPD'], 'gp-ende': ['Materialdatenbank', 'aktuell']},
         fluesse=[('gp-start', 'gp-pflegen'), ('gp-pflegen', 'gp-ende'), ('~gp-pflegen', 'gp-db'),
                  ('gp-start-bauteile', 'gp-bauteile'), ('gp-bauteile', 'gp-ende-bauteile'), ('~gp-bauteile', 'gp-liste')]),
    dict(nr='2', datei='projekt-vorbereiten', breite=640,
         einleitung='Eigener Prozess, einmal pro Projekt. Danach läuft der LCA Workflow für jeden Modellstand.',
         bahnen=[(IM, 60, 350)],
         lage={'pv-start': (150, 205), 'pv-ordner': (270, 205), 'pv-pbi': (430, 205), 'pv-ende': (565, 205), 'pv-sp': (270, 302, 296, 306, 'start'),
               'pv-vorlagen': (430, 105, 450, 109, 'start'), 'pv-pbix': (430, 302, 450, 306, 'start')},
         fluesse=[('pv-start', 'pv-ordner'), ('pv-ordner', 'pv-pbi'), ('pv-pbi', 'pv-ende'), ('~pv-ordner', 'pv-sp'), ('~pv-vorlagen', 'pv-pbi'), ('~pv-pbi', 'pv-pbix')]),
    dict(nr='3', datei='modell-erstellen-und-exportieren', breite=656,
         einleitung='Hier beginnt der Ablauf, der für jede Variante und jeden Modellstand einmal durchläuft.',
         bahnen=[(AUTOR, 30, 200), (IM, 200, 350)],
         lage={'start': (145, 130), 'modell': (250, 130), 'zusammen-modell': (365, 130), 'export': (475, 130), 'v5': (365, 62, '5', 'zu 3.2: Modell korrigiert', 384, 66, 'start'),
               'materialdatenbank': (270, 240, 296, 236, 'start'), 'bauteilliste': (225, 310, 251, 306, 'start'), 'sharepoint-ifc': (440, 250), 'modell-ifc': (520, 250), 'v4': (610, 250, '4', 'zu 4.1')},
         fluesse=[('start', 'modell'), ('modell', 'zusammen-modell'), ('v5', 'zusammen-modell'), ('zusammen-modell', 'export'), ('export', 'v4'),
                  ('~materialdatenbank', 'modell', [[270, 222], [270, 161]]), ('~bauteilliste', 'modell', [[225, 292], [225, 161]]), ('~export', 'sharepoint-ifc'), ('~export', 'modell-ifc')]),
    dict(nr='4', datei='ifc-pruefen-und-daten-ausgeben', breite=656,
         einleitung='Die IFC-Datei wird in Excel geöffnet, gegen die Informationsanforderungen geprüft und als Tabelle ausgegeben. Mängel aus der Prüfung werden als Topics erfasst und als BCF-Datei gespeichert.',
         bahnen=[(IM, 30, 308)],
         lage={'v3': (135, 160, '3', 'zu 4.1'), 'vorlage': (230, 160), 'viewer': (360, 160), 'ids': (490, 160), 'v5': (605, 160, '5', 'zu 5.1'),
               'excel-vorlage': (230, 250), 'modell-ifc': (360, 65, 380, 69, 'start'), 'ids-datei': (490, 65, 510, 69, 'start'), 'ids-bericht': (490, 250), 'bcf-datei': (600, 250)},
         fluesse=[('v3', 'vorlage'), ('vorlage', 'viewer'), ('viewer', 'ids'), ('ids', 'v5'), ('~excel-vorlage', 'vorlage'), ('~modell-ifc', 'viewer'),
                  ('~ids-datei', 'ids'), ('~ids', 'ids-bericht'), ('~ids', 'bcf-datei', [[528, 191], [584, 236]])]),
    dict(nr='5', datei='daten-einlesen-und-qualitaet-kontrollieren', breite=656,
         einleitung='Der Export wird eingelesen und kontrolliert. Mängel werden als weitere BCF-Datei gespeichert und gehen zusammen mit jener aus der IDS-Prüfung an die Autor:in zurück, das korrigierte Modell durchläuft Abschnitt 3 erneut.',
         bahnen=[(AUTOR, 40, 170), (IM, 170, 480)],
         lage={'v4': (135, 335, '4', 'zu 5.1'), 'abfuellen': (230, 335), 'kontrolle': (360, 335), 'qualitaet': (470, 335, 470, 371, 'middle'), 'v6': (605, 335, '6', 'zu 6.1'),
               'workbook': (230, 421), 'bcf': (470, 230), 'bcf-datei': (600, 230), 'v7': (290, 230, '7', 'zu 5.4: Modell falsch'), 'zusammen-bcf': (385, 230), 'anpassen': (470, 105),
               'v3': (335, 105, '3', 'zu 3.2: Modell korrigiert')},
         fluesse=[('v4', 'abfuellen'), ('abfuellen', 'kontrolle'), ('kontrolle', 'qualitaet'), ('qualitaet', 'v6', 'ja', (514, 328)), ('qualitaet', 'zusammen-bcf', 'nein', (476, 301), [[470, 315], [470, 288], [385, 288], [385, 250]]), ('zusammen-bcf', 'bcf'),
                  ('v7', 'zusammen-bcf'), ('bcf', 'anpassen'), ('anpassen', 'v3'), ('~abfuellen', 'workbook'), ('~bcf', 'bcf-datei'), ('~bcf-datei', 'anpassen', [[600, 213], [600, 105], [522, 105]])]),
    dict(nr='6', datei='eingaben-uebernehmen-und-anreichern', breite=656,
         einleitung='Fehlende Angaben werden in Excel ergänzt. Eingaben aus einer bisherigen Mappe lassen sich übernehmen, wenn sie weiter gelten sollen.',
         bahnen=[(IM, 40, 330)],
         lage={'v5': (130, 175, '5', 'zu 6.1'), 'frueher': (200, 175, 200, 128, 'middle'), 'uebernehmen': (285, 275), 'zusammen-uebernahme': (370, 175), 'zusammen-werte': (435, 175),
               'werte': (530, 175), 'v7': (620, 175, '7', 'zu 7.1', 650, 207, 'end'), 'v7b': (435, 80, '7', 'zu 6.3: Eingabe falsch', 454, 84, 'start'), 'v9': (435, 270, '9', 'zu 6.3: nicht freigegeben'), 'aenderungen': (545, 270)},
         fluesse=[('v5', 'frueher'), ('frueher', 'zusammen-uebernahme', 'nein', (240, 168)), ('frueher', 'uebernehmen', 'ja', (206, 215), [[200, 195], [200, 275], [233, 275]]),
                  ('uebernehmen', 'zusammen-uebernahme'), ('zusammen-uebernahme', 'zusammen-werte'), ('v7b', 'zusammen-werte'), ('v9', 'zusammen-werte'),
                  ('zusammen-werte', 'werte'), ('werte', 'v7'), ('~werte', 'aenderungen', [[545, 206], [545, 253]])]),
    dict(nr='7', datei='berechnen-und-ergebnisse-pruefen', breite=656,
         einleitung='Das Office-Skript rechnet die Ökobilanz. Das Ergebnis wird geprüft und, wenn nötig, angepasst.',
         bahnen=[(IM, 30, 300)],
         lage={'v6': (135, 160, '6', 'zu 7.1'), 'skript': (228, 160), 'ergebnisse': (353, 160), 'anpassung': (485, 160, 472, 196, 'end'), 'v9': (605, 160, '9', 'zu 9.1'),
               'v6b': (485, 70, '6', 'zu 6.3: Eingabe falsch', 504, 74, 'start'), 'v5': (485, 255, '5', 'zu 5.4: Modell falsch', 504, 259, 'start')},
         fluesse=[('v6', 'skript'), ('skript', 'ergebnisse'), ('ergebnisse', 'anpassung'), ('anpassung', 'v9', 'ja', (525, 153)), ('anpassung', 'v6b', 'Eingabe falsch', (491, 118)),
                  ('anpassung', 'v5', 'Modell falsch', (491, 215))]),
    dict(nr='8', datei='office-skript-im-detail', breite=628, teilprozess=True,
         einleitung='Eigener Prozess, den die Schritte 5.1 und 7.1 aufrufen. Das Skript läuft automatisch ab, die Eingaben kommen aus der Mappe, die Ergebnisse stehen danach als Tabellen in derselben Mappe.',
         bahnen=[(IM, 20, 350)],
         lage={'skript-start': (74, 190), 'lesen': (165, 190), 'rechnen': (285, 190), 'schreiben': (405, 190), 'stand': (525, 190), 'skript-ende': (604, 190, 601, 239, 'middle'),
               'in-roh': (85, 98, 85, 73, 'middle'), 'in-annahmen': (155, 98, 155, 73, 'middle'), 'in-kbob': (223, 98, 223, 73, 'middle'), 'in-eingaben': (289, 98, 289, 73, 'middle'),
               't-materialliste': (290, 295), 't-bauteilkatalog': (368, 295), 't-bauteile': (445, 295), 't-masterliste': (515, 295), 't-projektdaten': (585, 295)},
         zeilen={'skript-start': ['Skript', 'gestartet'], 'skript-ende': ['Tabellen', 'aktuell']},
         fluesse=[('skript-start', 'lesen'), ('lesen', 'rechnen'), ('rechnen', 'schreiben'), ('schreiben', 'stand'), ('stand', 'skript-ende')]
                 + [('~' + a, 'lesen') for a in ('in-roh', 'in-annahmen', 'in-kbob', 'in-eingaben')]
                 + [('~schreiben', a) for a in ('t-materialliste', 't-bauteilkatalog', 't-bauteile', 't-masterliste', 't-projektdaten')]),
    dict(nr='9', datei='freigeben-und-veroeffentlichen', breite=656,
         einleitung='Die Projektleitung prüft den Stand nach dem Vier-Augen-Prinzip. Erst freigegebene Stände werden veröffentlicht.',
         bahnen=[(IM, 20, 190), (PL, 190, 370)],
         lage={'v7': (135, 130, '7', 'zu 9.1'), 'ablegen': (235, 130), 'sp-geteilt': (360, 125), 'veroeffentlichen': (510, 130), 'sp-veroeff': (510, 55, 538, 52, 'start'), 'v10': (620, 130, '10', 'zu 10.1', 650, 162, 'end'),
               'freigabe': (235, 255), 'freigegeben': (360, 255, 360, 218, 'middle'), 'v6': (360, 332, '6', 'zu 6.3: nicht freigegeben', 379, 336, 'start')},
         fluesse=[('v7', 'ablegen'), ('ablegen', 'freigabe'), ('freigabe', 'freigegeben'), ('freigegeben', 'veroeffentlichen', 'ja', (400, 248)), ('freigegeben', 'v6', 'nein', (366, 297)),
                  ('veroeffentlichen', 'v10'), ('~ablegen', 'sp-geteilt'), ('~veroeffentlichen', 'sp-veroeff')]),
    dict(nr='10', datei='varianten-vergleichen', breite=520,
         einleitung='Power BI liest alle veröffentlichten Mappen und stellt Varianten und Stände einander gegenüber.',
         bahnen=[(IM, 20, 190), (PL, 190, 300)],
         lage={'v9': (135, 135, '9', 'zu 10.1'), 'laden': (245, 135), 'sp-veroeff': (245, 55, 273, 52, 'start'), 'projekt-pbix': (380, 135), 'vergleich': (245, 243), 'ende': (380, 235)},
         fluesse=[('v9', 'laden'), ('laden', 'vergleich'), ('vergleich', 'ende', [[297, 235], [364, 235]]), ('~sp-veroeff', 'laden'), ('~projekt-pbix', 'laden')]),
]

assert len(ABSCHNITTE) == len(pdf.P['abschnitte']), 'ABSCHNITTE und «abschnitte» in prozess.js haben nicht gleich viele Einträge'
for a, q in zip(ABSCHNITTE, pdf.P['abschnitte']):
    a.update(titel=q['titel'], schritte=q['schritte'])
    fehlt = [e for e in a['schritte'] if e not in a['lage']]
    assert not fehlt, f"Abschnitt {a['nr']}: Lage fehlt für {fehlt}"

# Link-Ereignisse (ISO/IEC 19510, 10.5.4): zu jedem Namen genau ein Ziel (leerer Pfeil) und mindestens eine Quelle (voller Pfeil)
QUELLEN, ZIELE = [], []
for a in ABSCHNITTE:
    for eid, l in a['lage'].items():
        if eid not in pdf.ALLE: (QUELLEN if any(f[1] == eid for f in a['fluesse']) else ZIELE).append(l[3])
assert len(set(ZIELE)) == len(ZIELE) and set(ZIELE) == set(QUELLEN), f'Link-Ereignisse ohne Gegenstück: {set(ZIELE) ^ set(QUELLEN)}'

UEBERSICHT = dict(nr='0', datei='uebersicht', titel='Übersicht der Abschnitte', breite=656,
    bahnen=[(('Vorbereitung', 1), 20, 120), (('Je Modellstand', 2), 120, 490)],
    lage={'1': (185, 70), '2': (330, 70), '3': (185, 230), '4': (315, 230), '5': (445, 230), '6': (575, 230), '7': (575, 350), '9': (445, 350), '10': (315, 350), '8': (575, 440)},
    zeilen={'1': ['Grundlagen', 'pflegen'], '2': ['Projekt', 'vorbereiten'], '3': ['Modell erstellen', 'und exportieren'], '4': ['IFC prüfen,', 'Daten ausgeben'], '5': ['Daten einlesen', 'und kontrollieren'],
            '6': ['Eingaben', 'übernehmen,', 'anreichern'], '7': ['Berechnen,', 'Ergebnisse', 'prüfen'], '8': ['Office-Skript', 'im Detail'], '9': ['Freigeben und', 'veröffentlichen'], '10': ['Varianten', 'vergleichen']},
    fluesse=[('3', '4'), ('4', '5'), ('5', '6'), ('6', '7', None, None, [[595, 261], [595, 319]]), ('7', '9'), ('9', '10'), ('~7', '8'),
             ('5', '3', 'Mängel im Modell', (315, 153, 'middle'), [[445, 199], [445, 160], [185, 160], [185, 199]]),
             ('7', '6', 'Anpassung', (549, 304, 'end'), [[555, 319], [555, 261]]),
             ('7', '5', 'Modellfehler', (555, 174, 'middle'), [[627, 350], [642, 350], [642, 180], [465, 180], [465, 199]]),
             ('9', '6', 'nicht freigegeben', (439, 292, 'end'), [[445, 319], [445, 280], [535, 280], [535, 261]])])


def diagramm(a):
    """Macht aus einem Abschnitt ein Diagramm im Format von prozess.js."""
    elemente, zeilen = [], a.get('zeilen', {})
    for eid, l in a['lage'].items():
        if a['nr'] == '0':
            e = dict(id=eid, typ='abschnitt', titel=eid)
        elif eid in pdf.ALLE:
            e = {k: v for k, v in pdf.ALLE[eid].items() if k != 'beschriftung'}
            if len(l) > 2: e['beschriftung'] = dict(x=l[2], y=l[3], anker=l[4])
        else:
            e = dict(id=eid, typ='verweis', ziel=l[2], titel=l[3])
            if len(l) > 4: e['beschriftung'] = dict(x=l[4], y=l[5], anker=l[6])
        if eid in zeilen: e['zeilen'] = zeilen[eid]
        e['x'], e['y'] = l[:2]
        e['lane'] = next((str(i) for i, b in enumerate(a['bahnen']) if b[1] <= l[1] < b[2]), '0')
        elemente.append(e)
    idx, fluesse = {e['id']: e for e in elemente}, []
    for von, nach, *rest in a['fluesse']:
        f = dict(von=von.lstrip('~'), nach=nach)
        if von[0] == '~': f['art'] = 'daten'
        for t in rest:
            if isinstance(t, str): f['label'] = t
            elif isinstance(t, tuple): f['labelBei'] = list(t) + ['start'] * (3 - len(t))
            elif t: f['punkte'] = t
        assert f['von'] in idx and nach in idx, (a['nr'], von, nach)
        fluesse.append(f)
    nummern = {eid: eid for eid in a['lage']} if a['nr'] == '0' else pdf.NUMMER
    tp = a.get('teilprozess', False)
    return dict(titel=a['titel'], breite=a['breite'], rand=2, randy=8, x0=38 if tp or a.get('pools') else 66, ohne_pool=not a.get('pools'), teilprozess=tp, aufruf=tp, elemente=elemente, fluesse=fluesse, nummern=nummern,
                lanes=[dict(id=str(i), name=b[0][0], y0=b[1], y1=b[2], farbe=b[0][1], pool=a['pools'][i] if a.get('pools') else None) for i, b in enumerate(a['bahnen'])])


def bild(a):
    d = diagramm(a)
    b, h = (d['breite'] - d['x0']) * MASS, (d['lanes'][-1]['y1'] - d['lanes'][0]['y0'] + 16) * MASS
    puffer = io.BytesIO(); c = Canvas(puffer, pagesize=(b, h)); pdf.Diagramm(d, b, h).drawOn(c, 0, 0); c.save()
    pfad = os.path.join(ORDNER, f"{int(a['nr']):02d}-{a['datei']}.png")
    pdfium.PdfDocument(puffer.getvalue())[0].render(scale=DPI / 72).to_pil().convert('RGB').quantize(256).save(pfad, dpi=(DPI, DPI), optimize=True)
    return pfad, b


def feld(absatz, code, text):
    for typ, t in (('begin', None), (None, code), ('separate', None), ('text', text), ('end', None)):
        r = absatz.add_run()
        if typ is None:
            i = OxmlElement('w:instrText'); i.set(qn('xml:space'), 'preserve'); i.text = t; r._r.append(i)
        elif typ == 'text': r.text = t
        else:
            f = OxmlElement('w:fldChar'); f.set(qn('w:fldCharType'), typ); r._r.append(f)


def word(bilder):
    doc = Document(); s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7); s.left_margin = s.right_margin = Cm(2.5); s.top_margin = s.bottom_margin = Cm(2.5)
    for n, gr in (('Normal', 10.5), ('Heading 1', 14), ('Caption', 9)):
        st = doc.styles[n]; st.font.name = 'Calibri'; st.font.size = Pt(gr); st.font.color.rgb = RGBColor(0x18, 0x21, 0x2B)
        rf = st.element.get_or_add_rPr().get_or_add_rFonts()
        for k in list(rf.attrib):
            if 'Theme' in k: del rf.attrib[k]
        for k in ('w:ascii', 'w:hAnsi', 'w:cs'): rf.set(qn(k), 'Calibri')
    lang = OxmlElement('w:lang'); lang.set(qn('w:val'), 'de-CH'); doc.styles['Normal'].element.get_or_add_rPr().append(lang)
    doc.core_properties.title = 'LCA Workflow Schritt für Schritt'; doc.core_properties.author = ''
    for n, (a, (pfad, b)) in enumerate(bilder, 1):
        doc.add_heading(a['titel'] if a['nr'] == '0' else f"{a['nr']}  {a['titel']}", 1)
        doc.add_paragraph(a['einleitung']).paragraph_format.keep_with_next = True
        # Jedes Bild steht mit seiner Beschriftung in einer eigenen Tabelle ohne Rahmen: So bleiben beide zusammen und die Nummern in der richtigen Reihenfolge
        bt = doc.add_table(rows=2, cols=1); bt.autofit = False; bt.alignment = WD_TABLE_ALIGNMENT.CENTER
        raender = OxmlElement('w:tblCellMar')
        for seite in ('left', 'right'):
            m = OxmlElement('w:' + seite); m.set(qn('w:w'), '0'); m.set(qn('w:type'), 'dxa'); raender.append(m)
        look = bt._tbl.tblPr.find(qn('w:tblLook'))
        if look is not None: look.addprevious(raender)
        else: bt._tbl.tblPr.append(raender)
        for reihe in bt.rows: reihe.cells[0].width = Cm(16); reihe._tr.get_or_add_trPr().append(OxmlElement('w:cantSplit'))
        p = bt.cell(0, 0).paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.keep_with_next = True; p.paragraph_format.space_after = Pt(4)
        p.add_run().add_picture(pfad, width=Pt(b))
        doc.inline_shapes[-1]._inline.docPr.set('descr', ('' if a['nr'] == '0' else 'BPMN-Diagramm: ') + a['titel'])
        p = bt.cell(1, 0).paragraphs[0]; p.style = doc.styles['Caption']; p.paragraph_format.keep_with_next = a['nr'] != '0'; p.add_run('Abbildung '); feld(p, ' SEQ Abbildung \\* ARABIC ', str(n))
        p.add_run(f": LCA Workflow, {a['titel']}" if a['nr'] == '0' else f": LCA Workflow, Abschnitt {a['nr']}: {a['titel']}")
        ab = doc.add_paragraph(); ab.paragraph_format.space_after = Pt(0); ab.paragraph_format.line_spacing = Pt(4); ab.paragraph_format.keep_with_next = a['nr'] != '0'   # trennt die beiden Tabellen, sonst fügt Word sie zusammen
        if a['nr'] == '0': continue
        t = doc.add_table(rows=1, cols=3); t.style = 'Table Grid'; t.autofit = False
        zeilen = [('Nr.', 'Schritt', 'Beschreibung')] + [(pdf.NUMMER[e], pdf.ALLE[e]['titel'], pdf.ALLE[e]['text']) for e in a['schritte']]
        for i, z in enumerate(zeilen):
            r = t.rows[0] if i == 0 else t.add_row()
            pr = r._tr.get_or_add_trPr(); pr.append(OxmlElement('w:cantSplit'))
            if i == 0: pr.append(OxmlElement('w:tblHeader'))
            for zelle, text, w in zip(r.cells, z, (1.3, 4.2, 10.5)):
                zelle.width = Cm(w); q = zelle.paragraphs[0]; q.paragraph_format.space_after = Pt(2); q.paragraph_format.space_before = Pt(2); q.paragraph_format.keep_with_next = i < len(zeilen) - 1
                lauf = q.add_run(text); lauf.font.size = Pt(9.5); lauf.bold = i == 0 or zelle is r.cells[0]
        doc.add_paragraph()
    pfad = os.path.join(ORDNER, 'prozess-schritt-fuer-schritt.docx'); doc.save(pfad); return pfad


def main():
    os.makedirs(ORDNER, exist_ok=True)
    pdf.AUFGABEN.add('abschnitt')
    UEBERSICHT['einleitung'] = ('Der Ablauf ist in zehn Abschnitte gegliedert. Die Abschnitte 1 und 2 bereiten vor, die Abschnitte 3 bis 10 laufen für jeden Modellstand. '
                                'Abschnitt 8 zeigt das Office-Skript aus den Schritten 5.1 und 7.1 im Detail. Diese Übersicht ist vereinfacht, die folgenden Bilder sind BPMN 2.0 nach ISO/IEC 19510. Doppelkreise mit Pfeil (Link-Ereignisse) verbinden die Bilder: Der volle Pfeil springt zum leeren Pfeil mit demselben Namen, «zu 4.1» also zum Schritt 4.1.')
    gezeigt = {e for a in ABSCHNITTE for e in a['lage']}
    fehlt = [e for e in pdf.ALLE if e not in gezeigt]
    if fehlt: print('Nicht in den Bildern (in ABSCHNITTE ergänzen):', ', '.join(fehlt))
    bilder = [(a, bild(a)) for a in [UEBERSICHT] + ABSCHNITTE]
    for a, (pfad, b) in bilder: print(f"{os.path.basename(pfad):56} {b / 72 * 2.54:4.1f} cm  {os.path.getsize(pfad) // 1024} KB")
    print('geschrieben:', os.path.relpath(word(bilder), pdf.WURZEL))


if __name__ == '__main__':
    main()
