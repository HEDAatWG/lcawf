"""
Wandelt eine Markdown-Datei aus dokumente/ in ein PDF (A4) um.

    python werkzeuge/md_zu_pdf.py dokumente/office-skripte.md
    -> dokumente/office-skripte.pdf

Unterstützt: Überschriften (#, ##, ###), Absätze, Listen (- und 1.), Codeblöcke (```), Tabellen (| |),
`Code`, **fett** und Links <https://…>. Voraussetzung: pip install reportlab
"""
import os, re, sys
from xml.sax.saxutils import escape

from reportlab.lib.colors import HexColor
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (KeepTogether, ListFlowable, ListItem, Paragraph, Preformatted,
                                SimpleDocTemplate, Spacer, Table, TableStyle)

def schrift(name, kandidaten, ersatz):
    for k in kandidaten:
        for q in (os.path.join(os.environ.get('WINDIR', 'C:/Windows'), 'Fonts', k), '/usr/share/fonts/truetype/dejavu/' + k):
            if os.path.exists(q):
                pdfmetrics.registerFont(TTFont(name, q)); return name
    return ersatz
F = schrift('Text', ['segoeui.ttf', 'DejaVuSans.ttf'], 'Helvetica')
FB = schrift('TextFett', ['segoeuib.ttf', 'DejaVuSans-Bold.ttf'], 'Helvetica-Bold')
FM = schrift('Mono', ['consola.ttf', 'DejaVuSansMono.ttf'], 'Courier')
INK, MUT, LINIE, AKZENT, CODEBG = HexColor('#18212b'), HexColor('#566270'), HexColor('#d3d9df'), HexColor('#1f4e8c'), HexColor('#f3f5f7')

ST = {
    'h1': ParagraphStyle('h1', fontName=FB, fontSize=22, leading=27, textColor=INK, spaceAfter=6),
    'h2': ParagraphStyle('h2', fontName=FB, fontSize=14.5, leading=19, textColor=INK, spaceBefore=14, spaceAfter=4),
    'h3': ParagraphStyle('h3', fontName=FB, fontSize=11.5, leading=15, textColor=INK, spaceBefore=9, spaceAfter=2),
    'p': ParagraphStyle('p', fontName=F, fontSize=10, leading=14.5, textColor=INK, spaceAfter=5),
    'lead': ParagraphStyle('lead', fontName=F, fontSize=11.5, leading=16, textColor=MUT, spaceAfter=8),
    'zelle': ParagraphStyle('z', fontName=F, fontSize=9, leading=12, textColor=INK),
    'kopf': ParagraphStyle('k', fontName=FB, fontSize=9, leading=12, textColor=MUT),
    'code': ParagraphStyle('c', fontName=FM, fontSize=8.6, leading=11.5, textColor=INK, backColor=CODEBG,
                           borderPadding=(6, 8, 6, 8), spaceBefore=4, spaceAfter=8, leftIndent=8, rightIndent=8),
}

def inline(t):
    """Markdown im Fliesstext: `Code`, **fett**, <Link>."""
    t = escape(t)
    t = re.sub(r'&lt;(https?://[^&]+)&gt;', lambda m: f'<link href="{m.group(1)}" color="#1f4e8c">{m.group(1)}</link>', t)
    t = re.sub(r'`([^`]+)`', lambda m: f'<font name="{FM}" size="8.8">{m.group(1)}</font>', t)
    t = re.sub(r'\*\*([^*]+)\*\*', r'<b>\1</b>', t)
    return t.replace('<b>', f'<font name="{FB}">').replace('</b>', '</font>')

def tabelle(zeilen, breite):
    daten = [[c.strip() for c in z.strip().strip('|').split('|')] for z in zeilen if not re.match(r'^\|\s*:?-', z)]
    n = len(daten[0])
    zellen = [[Paragraph(inline(c), ST['kopf' if i == 0 else 'zelle']) for c in z] for i, z in enumerate(daten)]
    laengen = [max(len(z[k]) for z in daten) + 4 for k in range(n)]
    breiten = [breite * l / sum(laengen) for l in laengen]
    t = Table(zellen, colWidths=breiten, repeatRows=1)
    t.setStyle(TableStyle([('LINEBELOW', (0, 0), (-1, -1), .5, LINIE), ('VALIGN', (0, 0), (-1, -1), 'TOP'),
                           ('TOPPADDING', (0, 0), (-1, -1), 4), ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
                           ('LEFTPADDING', (0, 0), (-1, -1), 4)]))
    return t

def umwandeln(quelle, ziel):
    zeilen = open(quelle, encoding='utf-8').read().splitlines()
    breite = A4[0] - 36 * mm
    teile, i, erster_absatz = [], 0, True
    while i < len(zeilen):
        z = zeilen[i]
        if z.startswith('```'):
            code = []
            i += 1
            while i < len(zeilen) and not zeilen[i].startswith('```'): code.append(zeilen[i]); i += 1
            teile.append(Preformatted('\n'.join(code), ST['code'])); i += 1; continue
        if z.startswith('|'):
            block = []
            while i < len(zeilen) and zeilen[i].startswith('|'): block.append(zeilen[i]); i += 1
            teile += [tabelle(block, breite), Spacer(1, 8)]; continue
        m = re.match(r'^(\s*)([-*]|\d+\.)\s+(.*)', z)
        if m:
            nummeriert = m.group(2)[0].isdigit(); punkte = []
            while i < len(zeilen) and (mm_ := re.match(r'^(\s*)([-*]|\d+\.)\s+(.*)', zeilen[i])):
                punkte.append(ListItem(Paragraph(inline(mm_.group(3)), ST['p']), leftIndent=14)); i += 1
            teile.append(ListFlowable(punkte, bulletType='1' if nummeriert else 'bullet', start='1' if nummeriert else '•',
                                      bulletFontName=F, bulletFontSize=9, leftIndent=14)); continue
        if z.startswith('#'):
            n = len(z) - len(z.lstrip('#'))
            p = Paragraph(inline(z[n:].strip()), ST['h%d' % min(n, 3)])
            p.ist_titel = n > 1   # wird unten mit dem folgenden Block zusammengehalten
            teile.append(p)
            i += 1; continue
        if not z.strip(): i += 1; continue
        absatz = [z.strip()]
        i += 1
        while i < len(zeilen) and zeilen[i].strip() and not re.match(r'^(#|```|\||\s*([-*]|\d+\.)\s)', zeilen[i]):
            absatz.append(zeilen[i].strip()); i += 1
        teile.append(Paragraph(inline(' '.join(absatz)), ST['lead' if erster_absatz else 'p']))
        erster_absatz = False

    # Überschrift nie allein am Seitenende: mit dem folgenden Block (auch Unterüberschriften) zusammenhalten
    gruppiert, k = [], 0
    while k < len(teile):
        gruppe = [teile[k]]
        while getattr(gruppe[-1], 'ist_titel', False) and k + 1 < len(teile):
            k += 1; gruppe.append(teile[k])
        gruppiert.append(KeepTogether(gruppe) if len(gruppe) > 1 else gruppe[0]); k += 1
    teile = gruppiert

    titel = next((l.lstrip('# ').strip() for l in zeilen if l.startswith('# ')), os.path.basename(quelle))
    def fuss(c, doc):
        c.saveState(); c.setFont(F, 8); c.setFillColor(MUT)
        c.drawString(18 * mm, 10 * mm, titel); c.drawRightString(A4[0] - 18 * mm, 10 * mm, f'Seite {doc.page}'); c.restoreState()
    doc = SimpleDocTemplate(ziel, pagesize=A4, leftMargin=18 * mm, rightMargin=18 * mm, topMargin=18 * mm, bottomMargin=18 * mm,
                            title=titel, author='LCA Workflow')
    doc.build(teile, onFirstPage=fuss, onLaterPages=fuss)
    print('geschrieben:', ziel)

if __name__ == '__main__':
    q = sys.argv[1] if len(sys.argv) > 1 else 'dokumente/office-skripte.md'
    umwandeln(q, os.path.splitext(q)[0] + '.pdf')
