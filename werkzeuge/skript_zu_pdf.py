"""
Druckt ein Office-Skript aus office-skripte/ als PDF (A4 hoch, schwarz-weiss lesbar).

    python werkzeuge/skript_zu_pdf.py
    -> dokumente/office-skript-aktualisieren.pdf  (aus office-skripte/Aktualisieren.ts)

Inhalt: Titel mit Stand, Verzeichnis der Abschnitte und Funktionen mit Seitenzahlen, danach der
ganze Code mit Zeilennummern wie im Code-Editor. Voraussetzung: pip install reportlab
"""
import datetime, os, re, sys

from reportlab.lib.colors import HexColor
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

WURZEL = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..')
QUELLE = sys.argv[1] if len(sys.argv) > 1 else os.path.join(WURZEL, 'office-skripte', 'Aktualisieren.ts')
NAME = os.path.splitext(os.path.basename(QUELLE))[0]
ZIEL = os.path.join(WURZEL, 'dokumente', f'office-skript-{NAME.lower()}.pdf')


def schrift(name, kandidaten, ersatz):
    for k in kandidaten:
        for q in (os.path.join(os.environ.get('WINDIR', 'C:/Windows'), 'Fonts', k), '/usr/share/fonts/truetype/dejavu/' + k):
            if os.path.exists(q):
                pdfmetrics.registerFont(TTFont(name, q)); return name
    return ersatz


F = schrift('Text', ['segoeui.ttf', 'DejaVuSans.ttf'], 'Helvetica')
FB = schrift('TextFett', ['segoeuib.ttf', 'DejaVuSans-Bold.ttf'], 'Helvetica-Bold')
FM = schrift('Mono', ['consola.ttf', 'DejaVuSansMono.ttf'], 'Courier')
FMB = schrift('MonoFett', ['consolab.ttf', 'DejaVuSansMono-Bold.ttf'], 'Courier-Bold')

B, H = A4
LINKS, RECHTS, OBEN, UNTEN = 62, 34, 50, 44     # links Platz zum Lochen
GR, ZH = 7.2, 8.9                               # Schriftgrösse und Zeilenhöhe des Codes
NR = 26                                         # Breite der Zeilennummern
SCHWARZ, GRAU, HELL, BLAU = HexColor('#111111'), HexColor('#5A5A5A'), HexColor('#BBBBBB'), HexColor('#1F4E8C')
ZB = pdfmetrics.stringWidth('0', FM, GR)
MAX = int((B - LINKS - RECHTS - NR) / ZB)       # Zeichen je Druckzeile
JE_SEITE = int((H - OBEN - UNTEN) / ZH)

WORT = ('function const let return if else for while of in new throw interface type extends as is continue break '
        'true false null undefined string number boolean typeof').split()
TOKEN = re.compile(r"""(?P<k>//.*|/\*.*?(?:\*/|$))|(?P<s>"(?:\\.|[^"\\])*"|'(?:\\.|[^'\\])*'|`(?:\\.|[^`\\])*`)|(?P<w>[A-Za-z_$][\w$]*)|(?P<r>.)""")

zeilen = open(QUELLE, encoding='utf8').read().replace('\t', '  ').splitlines()


def zerlegen(zeile, im_block):
    """Zeile in (Text, Schrift, Farbe) zerlegen; im_block = mitten in einem /* */-Kommentar."""
    teile = []
    if im_block:
        ende = zeile.find('*/')
        if ende < 0: return [(zeile, FM, GRAU)], True
        teile.append((zeile[:ende + 2], FM, GRAU)); zeile = zeile[ende + 2:]
    offen = False
    for m in TOKEN.finditer(zeile):
        t = m.group()
        if m.lastgroup == 'k':
            teile.append((t, FM, GRAU)); offen = t.startswith('/*') and not t.endswith('*/')
        elif m.lastgroup == 's': teile.append((t, FM, BLAU))
        elif m.lastgroup == 'w' and t in WORT: teile.append((t, FMB, SCHWARZ))
        else: teile.append((t, FM, SCHWARZ))
    return teile, offen


def umbrechen(teile):
    """Zu lange Zeilen am Rand umbrechen; die Fortsetzung wird eingerückt."""
    reihen, reihe, n = [], [], 0
    for t, f, c in teile:
        while n + len(t) > MAX:
            platz = MAX - n
            if platz > 0 and (len(t) > MAX - 8 or f == FM and len(t) > 30):
                schnitt = t.rfind(' ', 0, platz) + 1 or platz
                reihe.append((t[:schnitt], f, c)); t = t[schnitt:]
            reihen.append(reihe); reihe, n = [(' ' * 8, FM, SCHWARZ)], 8
        reihe.append((t, f, c)); n += len(t)
    return reihen + [reihe]


# 1. Code in Druckzeilen und Seiten einteilen, dabei Abschnitte und Funktionen merken
druck, im_block = [], False
for i, z in enumerate(zeilen):
    teile, im_block = zerlegen(z, im_block)
    druck.append(umbrechen(teile))


def block_ab(i):
    """Zeilen, die mit Zeile i beginnen und zusammenbleiben sollen (Titel, Kommentar und Funktionskopf)."""
    if re.match(r'// [=-]{20}', zeilen[i]) and i + 2 < len(zeilen) and re.match(r'// \d', zeilen[i + 1]): return 12
    if zeilen[i].startswith('/**'):
        j = i
        while j < len(zeilen) - 1 and '*/' not in zeilen[j]: j += 1
        return min(j - i + 5, 25)
    if re.match(r'(function|interface|const|type) ', zeilen[i]): return 4
    return 1


seiten, seite, belegt, verzeichnis = [], [], 0, []
for i, reihen in enumerate(druck):
    if belegt and belegt + max(len(reihen), block_ab(i)) > JE_SEITE and i + block_ab(i) <= len(zeilen):
        seiten.append(seite); seite, belegt = [], 0
    if belegt + len(reihen) > JE_SEITE:
        seiten.append(seite); seite, belegt = [], 0
    if not seite and zeilen[i].strip() == '': continue
    seite.append((i + 1, reihen)); belegt += len(reihen)
    m = re.match(r'// (\d+(?:\.\d+\w?)?) (.+)', zeilen[i])
    if m and i and re.match(r'// [=-]{20}', zeilen[i - 1]):
        verzeichnis.append((0 if '.' not in m[1] else 1, f'{m[1]}  {m[2]}', i + 1, len(seiten)))
    m = re.match(r'function (\w+)', zeilen[i])
    if m: verzeichnis.append((2, m[1], i + 1, len(seiten)))
if seite: seiten.append(seite)

# 2. Verzeichnis: zwei Spalten auf der ersten Seite (bei Bedarf weitere)
VZ, V_OBEN, V_WEITER = 12.2, 158, OBEN + 10
kap1, kap2 = int((H - V_OBEN - UNTEN) / VZ), int((H - V_WEITER - UNTEN) / VZ)
vseiten, rest = [], verzeichnis[:]
while rest:
    kap = kap2 if vseiten else kap1
    vseiten.append((rest[:kap], rest[kap:2 * kap])); rest = rest[2 * kap:]
VORNE, TOTAL = len(vseiten), len(vseiten) + len(seiten)

stand = datetime.date.today().strftime('%d.%m.%Y')
c = canvas.Canvas(ZIEL, pagesize=A4, invariant=1)
c.setTitle(f'Office-Skript «{NAME}»'); c.setSubject('Ökobilanz-Mappe, LCA Workflow')


def fuss(nr):
    c.setStrokeColor(HELL); c.setLineWidth(.5); c.line(LINKS, UNTEN - 12, B - RECHTS, UNTEN - 12)
    c.setFont(F, 7.5); c.setFillColor(GRAU)
    c.drawString(LINKS, UNTEN - 24, f'Office-Skript «{NAME}» · LCA Workflow · Stand {stand}')
    c.drawRightString(B - RECHTS, UNTEN - 24, f'Seite {nr} von {TOTAL}')


for v, spalten in enumerate(vseiten):
    if v == 0:
        c.setFillColor(SCHWARZ); c.setFont(FB, 20); c.drawString(LINKS, H - 66, f'Office-Skript «{NAME}»')
        c.setFont(F, 9.5); c.setFillColor(GRAU)
        c.drawString(LINKS, H - 84, f'Ökobilanz-Mappe, LCA Workflow · Stand {stand} · {len(zeilen)} Zeilen TypeScript')
        c.drawString(LINKS, H - 98, f'Quelle: office-skripte/{os.path.basename(QUELLE)}. Die Zeilennummern entsprechen dem Code-Editor in Excel.')
        c.setFont(FB, 12); c.setFillColor(SCHWARZ); c.drawString(LINKS, H - 132, 'Inhalt')
    breite = (B - LINKS - RECHTS - 24) / 2
    for s, eintraege in enumerate(spalten):
        x = LINKS + s * (breite + 24); y = H - (V_WEITER if v else V_OBEN)
        for ebene, text, zeile, sn in eintraege:
            f, g = (FB, 9) if ebene == 0 else (FB, 8) if ebene == 1 else (FM, 7.6)
            c.setFont(f, g); c.setFillColor(SCHWARZ if ebene < 2 else GRAU)
            xt = x + (0, 8, 18)[ebene]; rechts = str(sn + 1 + VORNE)
            while pdfmetrics.stringWidth(text, f, g) > x + breite - xt - 24: text = text[:-2] + '…'
            c.drawString(xt, y, text); c.setFont(F, 8); c.drawRightString(x + breite, y, rechts)
            c.linkAbsolute('', f'z{zeile}', (x, y - 3, x + breite, y + 9)); y -= VZ
    fuss(v + 1); c.showPage()

for n, seite in enumerate(seiten):
    y = H - OBEN
    for nr, reihen in seite:
        for text_ebene in [e for e in verzeichnis if e[2] == nr]:
            c.bookmarkHorizontal(f'z{nr}', 0, y + 20)
            c.addOutlineEntry(text_ebene[1], f'z{nr}', 0 if text_ebene[0] == 0 else 1)
        c.setFont(FM, GR - 1); c.setFillColor(GRAU); c.drawRightString(LINKS + NR - 8, y, str(nr))
        for reihe in reihen:
            t = c.beginText(LINKS + NR, y)
            for text, f, farbe in reihe:
                t.setFont(f, GR); t.setFillColor(farbe); t.textOut(text)
            c.drawText(t); y -= ZH
    c.setStrokeColor(HELL); c.setLineWidth(.4); c.line(LINKS + NR - 4, H - OBEN + 8, LINKS + NR - 4, y + ZH - 3)
    fuss(n + 1 + VORNE); c.showPage()
c.save()
print('geschrieben: ' + os.path.relpath(ZIEL, WURZEL), f'({TOTAL} Seiten)')
