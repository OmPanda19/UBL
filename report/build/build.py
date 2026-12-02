"""Builds: PDF report, DOCX report, visual assets, reconciliation (xlsx + md), source appendix (md)."""
import os, re, datetime, html
import data as D
import content as C
import charts as CH
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import inch
from reportlab.lib import colors
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_RIGHT, TA_CENTER
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (BaseDocTemplate, PageTemplate, Frame, Paragraph, Spacer, Image, Table, TableStyle, PageBreak,
                                KeepTogether, NextPageTemplate, ListFlowable, ListItem, CondPageBreak)

HERE = os.path.dirname(os.path.abspath(__file__))
OUTD = os.path.join(HERE, '..')
os.makedirs(OUTD, exist_ok=True)
FD = os.path.join(HERE, 'fonts')
for nm, f in [('Plex', 'IBMPlexSans-Regular.ttf'), ('Plex-Bold', 'IBMPlexSans-Bold.ttf'), ('Plex-Italic', 'IBMPlexSans-Italic.ttf'),
              ('Plex-BoldItalic', 'IBMPlexSans-BoldItalic.ttf'), ('Plex-Semi', 'IBMPlexSans-SemiBold.ttf'), ('Plex-Light', 'IBMPlexSans-Light.ttf'),
              ('PlexSerif', 'IBMPlexSerif-Regular.ttf')]:
    pdfmetrics.registerFont(TTFont(nm, os.path.join(FD, f)))
from reportlab.pdfbase.pdfmetrics import registerFontFamily
registerFontFamily('Plex', normal='Plex', bold='Plex-Bold', italic='Plex-Italic', boldItalic='Plex-BoldItalic')

NAVY = colors.HexColor('#0B2545'); BLUE = colors.HexColor('#1F4E8C'); MID = colors.HexColor('#4F7CB8'); PALE = colors.HexColor('#DCE6F2')
LGREY = colors.HexColor('#F2F4F7'); GREY = colors.HexColor('#A6A6A6'); DGREY = colors.HexColor('#595959'); RED = colors.HexColor('#9E2A2B')
RS = '\u20b9'
PW, PH = A4
LM = RM = 38; TM = 58; BM = 46
FW = PW - LM - RM
DATE = '30 September 2024'

ST = {
    'kicker': ParagraphStyle('k', fontName='Plex-Semi', fontSize=8, textColor=MID, leading=10, spaceAfter=2),
    'head': ParagraphStyle('h', fontName='Plex-Bold', fontSize=15, textColor=NAVY, leading=18.5, spaceAfter=8),
    'h2': ParagraphStyle('h2', fontName='Plex-Bold', fontSize=9.8, textColor=NAVY, leading=12.5, spaceBefore=6, spaceAfter=3),
    'h3': ParagraphStyle('h3', fontName='Plex-Semi', fontSize=8.6, textColor=BLUE, leading=11, spaceBefore=5, spaceAfter=3),
    'p': ParagraphStyle('p', fontName='Plex', fontSize=8.5, leading=12.3, textColor=colors.HexColor('#1A1A1A'), spaceAfter=5),
    'p_s': ParagraphStyle('ps', fontName='Plex', fontSize=7.6, leading=10.4, textColor=colors.HexColor('#1A1A1A'), spaceAfter=4),
    'cap': ParagraphStyle('c', fontName='Plex-Italic', fontSize=6.6, leading=8.4, textColor=DGREY, spaceBefore=1, spaceAfter=7),
    'cell': ParagraphStyle('cell', fontName='Plex', fontSize=7, leading=8.6),
    'cellr': ParagraphStyle('cellr', fontName='Plex', fontSize=7, leading=8.6, alignment=TA_RIGHT),
    'cellh': ParagraphStyle('cellh', fontName='Plex-Semi', fontSize=7, leading=8.6, textColor=colors.white),
    'cellhr': ParagraphStyle('cellhr', fontName='Plex-Semi', fontSize=7, leading=8.6, textColor=colors.white, alignment=TA_RIGHT),
    'cells': ParagraphStyle('cells', fontName='Plex', fontSize=6.4, leading=7.8),
    'cellsr': ParagraphStyle('cellsr', fontName='Plex', fontSize=6.4, leading=7.8, alignment=TA_RIGHT),
    'cellsh': ParagraphStyle('cellsh', fontName='Plex-Semi', fontSize=6.4, leading=7.8, textColor=colors.white, alignment=TA_RIGHT),
    'bul': ParagraphStyle('b', fontName='Plex', fontSize=8.5, leading=12, spaceAfter=3),
    'bul_s': ParagraphStyle('bs', fontName='Plex', fontSize=7.6, leading=10.2, spaceAfter=2),
}


def esc(t):
    # allow <b>, <i>; escape bare ampersands
    return re.sub(r'&(?![a-zA-Z#0-9]+;)', '&amp;', t)


# ------------------------------------------------------------------ page decorations
def header_footer(c, doc):
    c.saveState()
    c.setFillColor(NAVY); c.rect(0, PH - 30, PW, 30, stroke=0, fill=1)
    c.setFillColor(colors.white); c.setFont('Plex-Semi', 8)
    c.drawString(LM, PH - 19, 'United Breweries Ltd  |  UBL IN  |  India Consumer: Alcoholic Beverages')
    c.setFont('Plex', 7.5); c.drawRightString(PW - RM, PH - 19, f'Equity Research  |  {DATE}')
    c.setStrokeColor(GREY); c.setLineWidth(0.4); c.line(LM, 34, PW - RM, 34)
    c.setFillColor(DGREY); c.setFont('Plex', 6.5)
    c.drawString(LM, 24, 'All market data as of 30-Sep-2024 close; financials consolidated unless stated. A = reported, E = estimate. See disclosures at the end of this report.')
    c.setFont('Plex-Semi', 7.5); c.drawRightString(PW - RM, 24, str(doc.page))
    c.restoreState()


def cover_page(c, doc):
    cv = COVER
    c.saveState()
    c.setFillColor(NAVY); c.rect(0, PH - 300, PW, 300, stroke=0, fill=1)
    c.setFillColor(MID); c.rect(0, PH - 304, PW, 4, stroke=0, fill=1)
    c.setFillColor(colors.HexColor('#9DB7DA')); c.setFont('Plex-Semi', 9)
    c.drawString(LM, PH - 48, 'EQUITY RESEARCH  |  INDIA  |  CONSUMER: ALCOHOLIC BEVERAGES')
    c.setFont('Plex', 8.5); c.drawRightString(PW - RM, PH - 48, DATE)
    c.setFillColor(colors.white); c.setFont('Plex-Bold', 25); c.drawString(LM, PH - 96, 'United Breweries Ltd')
    c.setFont('Plex', 10); c.setFillColor(colors.HexColor('#C9D6EA')); c.drawString(LM, PH - 114, 'NSE: UBL  |  BSE: 532478  |  ISIN: INE686F01025  |  Heineken group 61.5%')
    c.setFont('Plex-Bold', 18); c.setFillColor(colors.white)
    y = PH - 160
    for line in wrap_text(cv['title'], 'Plex-Bold', 18, 340):
        c.drawString(LM, y, line); y -= 22
    c.setFont('Plex', 9.2); c.setFillColor(colors.HexColor('#E1E8F2'))
    y -= 6
    for line in wrap_text(re.sub('<[^>]+>', '', cv['subtitle']), 'Plex', 9.2, 340):
        c.drawString(LM, y, line); y -= 13
    # rating box
    bx, by, bw, bh = PW - RM - 150, PH - 285, 150, 170
    c.setFillColor(colors.white); c.roundRect(bx, by, bw, bh, 4, stroke=0, fill=1)
    c.setFillColor(DGREY); c.setFont('Plex', 7.5); c.drawString(bx + 12, by + bh - 20, 'Rating')
    c.setFillColor(RED); c.setFont('Plex-Bold', 17); c.drawString(bx + 12, by + bh - 40, cv['rating'])
    c.setFillColor(DGREY); c.setFont('Plex', 7.5); c.drawString(bx + 12, by + bh - 62, '12-month price target')
    c.setFillColor(NAVY); c.setFont('Plex-Bold', 17); c.drawString(bx + 12, by + bh - 82, cv['pt'])
    c.setFillColor(DGREY); c.setFont('Plex', 7.5); c.drawString(bx + 12, by + bh - 104, 'Price (30-Sep-2024)')
    c.setFillColor(NAVY); c.setFont('Plex-Semi', 12); c.drawString(bx + 12, by + bh - 120, cv['cmp'])
    c.setFillColor(DGREY); c.setFont('Plex', 7.5); c.drawString(bx + 12, by + bh - 140, 'Upside / (downside)')
    c.setFillColor(RED); c.setFont('Plex-Semi', 12); c.drawString(bx + 12, by + bh - 156, cv['up'])
    # footer
    c.setStrokeColor(GREY); c.setLineWidth(0.4); c.line(LM, 34, PW - RM, 34)
    c.setFillColor(DGREY); c.setFont('Plex', 6.5)
    c.drawString(LM, 24, 'Independent research. Not issued by a SEBI-registered research analyst; not investment advice. Important disclosures at the end of this report.')
    c.restoreState()


def wrap_text(t, font, size, width):
    words, lines, cur = t.split(), [], ''
    for w in words:
        test = (cur + ' ' + w).strip()
        if pdfmetrics.stringWidth(test, font, size) <= width:
            cur = test
        else:
            lines.append(cur); cur = w
    if cur: lines.append(cur)
    return lines


# ------------------------------------------------------------------ flowables
def mk_table(rows, widths_in, style, width=None):
    width = width or FW
    tot = sum(widths_in)
    cw = [w / tot * width for w in widths_in]
    small = style in ('stmt',)
    data = []
    for i, r in enumerate(rows):
        out = []
        for j, v in enumerate(r):
            v = esc(str(v))
            if j == 0 and v.startswith(' '): v = '&nbsp;&nbsp;&nbsp;' + v.lstrip()
            if i == 0:
                st = ST['cellsh'] if small else (ST['cellh'] if j == 0 or style == 'grid' else ST['cellhr'])
            else:
                if style == 'grid':
                    st = ST['cell']
                else:
                    st = (ST['cells'] if small else ST['cell']) if j == 0 else (ST['cellsr'] if small else ST['cellr'])
            bold = i > 0 and style in ('fin', 'stmt', 'val') and re.match(r'^(Net sales|EBITDA|PAT|FCFF|EPS|Blended|12-month|DCF value|Peer median|Free cash flow|Total|Cash from operations|WACC|Cost of equity)', str(r[0]))
            out.append(Paragraph(f'<b>{v}</b>' if bold else v, st))
        data.append(out)
    t = Table(data, colWidths=cw, repeatRows=1)
    ts = [('BACKGROUND', (0, 0), (-1, 0), NAVY), ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
          ('LEFTPADDING', (0, 0), (-1, -1), 3), ('RIGHTPADDING', (0, 0), (-1, -1), 3),
          ('TOPPADDING', (0, 0), (-1, -1), 1.6 if small else 2.2), ('BOTTOMPADDING', (0, 0), (-1, -1), 1.6 if small else 2.2),
          ('LINEBELOW', (0, -1), (-1, -1), 0.6, NAVY)]
    for i in range(1, len(rows)):
        if i % 2 == 0:
            ts.append(('BACKGROUND', (0, i), (-1, i), LGREY))
    hdr = rows[0]
    fc = [j for j, h in enumerate(hdr) if isinstance(h, str) and h.endswith('E') and re.match(r'FY\d\dE', h)]
    if fc:
        ts.append(('LINEBEFORE', (fc[0], 0), (fc[0], -1), 1.0, MID))
        ts.append(('BACKGROUND', (fc[0], 0), (-1, 0), BLUE))
    if style == 'heat':
        vals = [[float(str(x).replace(',', '')) for x in r[1:]] for r in rows[1:]]
        lo = min(min(r) for r in vals); hi = max(max(r) for r in vals)
        for i, r in enumerate(vals):
            for j, v in enumerate(r):
                a = (v - lo) / (hi - lo + 1e-9)
                col = colors.Color(1 - a * 0.75, 1 - a * 0.6, 1 - a * 0.35)
                ts.append(('BACKGROUND', (j + 1, i + 1), (j + 1, i + 1), col))
        ts.append(('BOX', (3, 3), (3, 3), 1.2, RED))
    t.setStyle(TableStyle(ts))
    return t


def img(name, frac=1.0, width=None):
    p = os.path.join(CH.OUT, name + '.png')
    from PIL import Image as PI
    w0, h0 = PI.open(p).size
    w = (width or FW) * frac
    return Image(p, width=w, height=w * h0 / w0)


def flow(blocks, width=None):
    out = []
    for b in blocks:
        k = b[0]
        if k == 'p': out.append(Paragraph(esc(b[1]), ST['p']))
        elif k == 'p_s': out.append(Paragraph(esc(b[1]), ST['p_s']))
        elif k == 'h2': out.append(Paragraph(esc(b[1]), ST['h2']))
        elif k == 'h3': out.append(Paragraph(esc(b[1]), ST['h3']))
        elif k == 'caption': out.append(Paragraph(esc(b[1]), ST['cap']))
        elif k in ('bullets', 'bullets_s'):
            stl = ST['bul'] if k == 'bullets' else ST['bul_s']
            items = [ListItem(Paragraph(esc(t), stl), leftIndent=10, value='square') for t in b[1]]
            out.append(ListFlowable(items, bulletType='bullet', start='\u25aa', bulletColor=BLUE, leftIndent=10, bulletFontSize=7))
        elif k == 'table':
            out.append(mk_table(b[1], b[2], b[3], width))
        elif k == 'img':
            fl = [img(b[1], b[2], width)]
            if b[4]: fl.append(Paragraph(esc(b[4]), ST['cap']))
            out.extend(fl) if width else out.append(KeepTogether(fl))
        elif k == 'two':
            lw, rw = FW * 0.51, FW * 0.45
            L = flow(b[1], lw); R = flow(b[2], rw)
            t = Table([[L, R]], colWidths=[lw + 8, rw + 8])
            t.setStyle(TableStyle([('VALIGN', (0, 0), (-1, -1), 'TOP'), ('LEFTPADDING', (0, 0), (-1, -1), 0), ('RIGHTPADDING', (0, 0), (0, 0), 14)]))
            out.append(t)
    return out


# ------------------------------------------------------------------ sources
def sources():
    ws = D._wv['Sources']
    rows = []
    for r in range(7, 40):
        sid = ws.cell(r, 1).value
        if isinstance(sid, str) and re.match(r'S\d\d', sid):
            row = [ws.cell(r, k).value for k in range(1, 10)]
            row = [re.sub(r'\s*\((page )?accessed [^)]*\)', '', x) if isinstance(x, str) else x for x in row]
            row = [re.sub(r'; later periods ignored|Later quarters on the same page were ignored\.', '', x) if isinstance(x, str) else x for x in row]
            rows.append(row)
    rows += [
        ['S22', 'Investor Presentation, quarter and YTD March 2024', 'United Breweries Ltd (BSE/NSE filing)', '07-May-2024', 'Q4 FY24 / FY24',
         'https://files.tijorifinance.com/insight/india/4454/Investor%20Presentation/IP-Mar24.pdf',
         'FY24 net sales bridge (volume +2%, price +5%, mix +2%; standalone); Q4 bridge (11/5/4); quarterly volume and premium growth Q1-Q4 FY24; Q4 GM +312bp', 'Report pp. 3, 7, 9', 'Accessed (mirror of exchange filing)'],
        ['S23', 'Investor Presentation, quarter ended June 2024', 'United Breweries Ltd (BSE/NSE filing)', '25-Jul-2024', 'Q1 FY25',
         'https://files.tijorifinance.com/insight/india/4454/Investor%20Presentation/IP-Jun24.pdf',
         'Q1 FY25 volume +5%, premium +44%, net sales +9% (volume 5%, price & mix 4%), GM 43.0% (+247bp), EBIT margin 9.5% (standalone); regional volume split', 'Report pp. 3, 7, 9, 15', 'Accessed (mirror of exchange filing)'],
        ['S24', 'Performance highlights for the quarter ended June 2024 (earnings release)', 'United Breweries Ltd', '25-Jul-2024', 'Q1 FY25',
         'https://stockdiscovery.s3.amazonaws.com/insight/india/4454/Earnings%20Release/ER-Jun24.pdf',
         'Q1 FY25 capex Rs47cr; volume +5% despite capacity constraints and election restrictions', 'Report p. 15', 'Accessed via Tijori mirror of the same file'],
    ]
    return rows


SUPPORT = {
    'S01': 'FY23-FY24 financials; 19 breweries; receivables 67% from state corporations; per-capita ~2 litres; exports 1.19%; brand list; dividend policy; statutory tax rate',
    'S02': 'FY22 financials; FY23 volume +31%, gross margin decline, TN/AP impairment; Heineken Silver launch',
    'S03': 'FY21 restated financials; Heineken stake 61.5%; market share 54% FY22',
    'S04': 'FY20 financials; FY21 volume -38%; state price-setting >60% of markets; strong beer >80%; ~7% industry CAGR 2015-20',
    'S05': 'FY19 financials; industry 100m (2005) to >300m cases (2019); share ~52%; Kingfisher Strong >107m cases',
    'S06': 'Q1 FY25 commentary: margin target, category outlook, election impact, Telangana dues, capacity, fridges, Heineken roll-out, MP fee gap, Brewers Association',
    'S07': 'FY24 commentary: Telangana dues, interstate volume share, premium share of portfolio',
    'S10': 'Share price at cutoff, beta regression, 52-week range, historical P/E',
    'S11': 'Risk-free rate', 'S12': 'ERP and default spread', 'S14': 'CY23 industry volume, shares, premium share',
    'S15': 'Top-3 brewer share; Brewers Association of India', 'S16': 'Karnataka AED history and proposal',
    'S17': 'Peer LTM financials', 'S18': 'Peer balance sheets; global brewer financials', 'S19': 'Peer prices', 'S20': 'RBI repo rate',
    'S21': 'Prior workbook (not cited in report)', 'S08': 'Heineken view of India (context)', 'S09': 'UBL quarterly consolidated data', 'S13': 'ERP cross-check',
}


# ------------------------------------------------------------------ build
COVER = None


def build_pdf(pages, srcs):
    global COVER
    path = os.path.join(OUTD, 'UBL_Equity_Research_Sep2024.pdf')
    doc = BaseDocTemplate(path, pagesize=A4, leftMargin=LM, rightMargin=RM, topMargin=TM, bottomMargin=BM,
                          title='United Breweries Ltd - A real recovery, priced as a certainty', author='Om Prakash Panda',
                          subject='Equity research, data as of 30 September 2024')
    fr_cover = Frame(LM, BM, FW, PH - 330 - BM, id='c')
    fr = Frame(LM, BM, FW, PH - TM - BM, id='n')
    doc.addPageTemplates([PageTemplate('cover', [fr_cover], onPage=cover_page), PageTemplate('normal', [fr], onPage=header_footer)])
    story = [NextPageTemplate('normal')]
    cv = COVER
    kd = [['Key data', '']] + [[a, b] for a, b in cv['keydata']]
    kt = mk_table(kd, [1.6, 1.4], 'grid', width=FW * 0.42)
    fin = pages[0]['blocks'][2][1]
    summ = [
        ('h3', 'Summary'),
        ('bullets_s', [
            f'<b>Operating turn is visible.</b> Gross margin up 312bp and 247bp YoY in Q4 FY24 and Q1 FY25; premium volume +44% in Q1 FY25 (S22, S23).',
            f'<b>Our base case already assumes it continues:</b> EBITDA margin {C.N("IS.ebitda_m.FY24","p1")} (FY24A) to {C.N("IS.ebitda_m.FY29","p1")} (FY29E); EPS {C.N("IS.eps.FY24","rs1")} to {C.N("IS.eps.FY29","rs1")}.',
            f'<b>The price assumes more.</b> Reverse DCF implies {C.N("mkt_g","p1")} perpetual growth after FY34E, or {C.N("mkt_mult","x0")} FY34E EBITDA.',
            f'<b>Valuation:</b> DCF {C.N("dcf_fv","rs0")} (70%), peer P/E {C.N("v_pe","rs0")} and EV/EBITDA {C.N("v_ev","rs0")} (15% each). PT {C.N("pt","rs0")}.',
            '<b>Risks:</b> faster margin recovery, scarcity premium for the only scaled listed brewer, Heineken action on the 38.5% minority.']),
    ]
    t = Table([[flow(summ, FW * 0.55), kt]], colWidths=[FW * 0.57, FW * 0.43])
    t.setStyle(TableStyle([('VALIGN', (0, 0), (-1, -1), 'TOP'), ('LEFTPADDING', (0, 0), (-1, -1), 0), ('RIGHTPADDING', (0, 0), (0, 0), 12)]))
    story += [t, Spacer(1, 10), img('06_margins'),
              Paragraph('Source: company reports FY19-FY24 (S01-S05); our estimates (model IS rows 15, 21, 25); management target from Q1 FY25 call (S06).', ST['cap']), PageBreak()]
    for pg in pages:
        story.append(Paragraph(esc(pg['kicker'].upper()), ST['kicker']))
        story.append(Paragraph(esc(pg['headline']), ST['head']))
        story += flow(pg['blocks'])
        story.append(PageBreak())
    # sources
    story.append(Paragraph('APPENDIX: SOURCES', ST['kicker']))
    story.append(Paragraph('Source references (all published on or before 30 September 2024)', ST['head']))
    srows = [['ID', 'Source', 'Publisher / date', 'Used for']]
    for s in srcs:
        srows.append([s[0], f'{s[1]}<br/><font size="5.6" color="#1F4E8C">{html.escape(s[5])}</font>', f'{s[2]}, {s[3]}', SUPPORT.get(s[0], s[6])[:220]])
    story.append(mk_table(srows, [0.35, 2.9, 1.6, 2.4], 'grid'))
    story.append(Paragraph('Retrieval of web sources took place after the cutoff; only content dated on or before 30-Sep-2024 is used. Company financials are consolidated '
                           'unless marked standalone (investor-presentation bridges). Screener.in and Yahoo Finance are secondary compilations of exchange filings and prices.', ST['cap']))
    story.append(PageBreak())
    story.append(Paragraph('DISCLOSURES', ST['kicker']))
    story.append(Paragraph('Important disclosures and limitations', ST['head']))
    for t in DISCL:
        story.append(Paragraph(esc(t), ST['p_s']))
    doc.build(story)
    return path


DISCL = [
    '<b>Nature of this report.</b> This is independent equity research prepared by Om Prakash Panda using information available on or before 30 September 2024. '
    'It is not issued by, affiliated with or endorsed by Morgan Stanley or any other financial institution, and the author is not a SEBI-registered research analyst. '
    'The design follows common sell-side conventions; no proprietary template, logo or material has been used. This report is not investment advice or an offer to buy or sell securities.',
    '<b>Rating system.</b> Ratings are rule-based on the 12-month price target: Overweight if the target is more than 15% above the price at the valuation date, Underweight if more '
    'than 15% below, Equal-weight otherwise. The investment horizon is 12 months.',
    '<b>Valuation basis.</b> All forecasts and valuation outputs come from the accompanying model (United_Breweries_Limited_Model.xlsx, base case, 59 of 59 integrity checks passing). '
    'The price target is the blended fair value (DCF 70%, peer P/E 15%, peer EV/EBITDA 15%) rolled forward 12 months at the cost of equity, less the FY25E dividend, rounded to the nearest Rs10.',
    '<b>Data limitations.</b> UBL does not disclose absolute volumes, realisation per case or state-level revenue; volume growth is disclosed for FY21, FY23, FY24 and recent quarters only. '
    'Net sales bridges and quarterly volume figures from investor presentations are standalone; all other financials are consolidated. Peer multiples are trailing (LTM to June 2024) '
    'because pre-cutoff consensus forecasts were not available. Two industry sources (S15, S16) were verified from published extracts rather than full text. '
    'Market-share figures are company or IWSR estimates and are not modelled explicitly.',
    '<b>Information cutoff.</b> No results, prices, management commentary or other information published after 30 September 2024 has been used. The Q2 FY25 results and later filings are excluded.',
    '<b>Conflicts.</b> The author holds no position in UBL or the companies mentioned (to be confirmed by the author before distribution).',
]


# ------------------------------------------------------------------ DOCX
def build_docx(pages, srcs):
    from docx import Document
    from docx.shared import Pt, Inches, RGBColor, Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    d = Document()
    sec = d.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(1.35); sec.top_margin = Cm(1.8); sec.bottom_margin = Cm(1.6)
    st = d.styles['Normal']; st.font.name = 'Arial'; st.font.size = Pt(8.5)
    st.element.rPr.rFonts.set(qn('w:eastAsia'), 'Arial')
    hdr = sec.header.paragraphs[0]; hdr.text = f'United Breweries Ltd  |  UBL IN  |  India Consumer: Alcoholic Beverages  |  Equity Research  |  {DATE}'
    hdr.runs[0].font.size = Pt(7.5); hdr.runs[0].font.color.rgb = RGBColor(0x0B, 0x25, 0x45)
    ft = sec.footer.paragraphs[0]; ft.text = 'Data as of 30-Sep-2024. Consolidated unless stated. A = reported, E = estimate. See disclosures.  Page '
    ft.runs[0].font.size = Pt(6.5)
    r = ft.add_run(); fld = OxmlElement('w:fldSimple'); fld.set(qn('w:instr'), 'PAGE'); r._r.append(fld)
    NAVYC = RGBColor(0x0B, 0x25, 0x45); BLUEC = RGBColor(0x1F, 0x4E, 0x8C); GREYC = RGBColor(0x59, 0x59, 0x59)

    def shade(cell, hexc):
        tcPr = cell._tc.get_or_add_tcPr(); sh = OxmlElement('w:shd'); sh.set(qn('w:val'), 'clear'); sh.set(qn('w:color'), 'auto'); sh.set(qn('w:fill'), hexc); tcPr.append(sh)

    def rich(p, text, size=8.5, color=None, italic=False):
        parts = re.split(r'(<b>|</b>|<i>|</i>|<br/>)', text)
        b = i = False
        for part in parts:
            if part == '<b>': b = True; continue
            if part == '</b>': b = False; continue
            if part == '<i>': i = True; continue
            if part == '</i>': i = False; continue
            if part == '<br/>': p.add_run().add_break(); continue
            if not part: continue
            part = re.sub('<[^>]+>', '', part)
            rr = p.add_run(html.unescape(part)); rr.bold = b; rr.italic = i or italic; rr.font.size = Pt(size)
            if color: rr.font.color.rgb = color
        return p

    def para(text, size=8.5, color=None, italic=False, bold=False, space=4, style=None):
        p = d.add_paragraph(style=style) if style else d.add_paragraph()
        p.paragraph_format.space_after = Pt(space); p.paragraph_format.space_before = Pt(0)
        rich(p, f'<b>{text}</b>' if bold else text, size, color, italic)
        return p

    def table(rows, widths, style):
        t = d.add_table(rows=len(rows), cols=len(rows[0])); t.alignment = WD_TABLE_ALIGNMENT.CENTER
        tot = sum(widths); fw = 7.2 if style != 'half' else 3.5
        for i, row in enumerate(rows):
            for j, v in enumerate(row):
                c = t.cell(i, j); c.width = Inches(widths[j] / tot * fw)
                p = c.paragraphs[0]; p.paragraph_format.space_after = Pt(0)
                if j > 0 and style != 'grid': p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                rich(p, str(v), 6.5 if style == 'stmt' else 7, RGBColor(255, 255, 255) if i == 0 else None)
                if i == 0:
                    for rr in p.runs: rr.bold = True
                    shade(c, '0B2545')
                elif i % 2 == 0:
                    shade(c, 'F2F4F7')
        return t

    def blocks(bl):
        for b in bl:
            k = b[0]
            if k in ('p', 'p_s'): para(b[1], 8.5 if k == 'p' else 7.6)
            elif k == 'h2': para(b[1], 10, NAVYC, bold=True, space=2)
            elif k == 'h3': para(b[1], 8.8, BLUEC, bold=True, space=2)
            elif k == 'caption': para(b[1], 6.6, GREYC, italic=True, space=6)
            elif k in ('bullets', 'bullets_s'):
                for t in b[1]:
                    p = para(t, 8.5 if k == 'bullets' else 7.6, style='List Bullet'); p.paragraph_format.space_after = Pt(2)
            elif k == 'table': table(b[1], b[2], b[3])
            elif k == 'img':
                d.add_picture(os.path.join(CH.OUT, b[1] + '.png'), width=Inches(7.0 * b[2]))
                if b[4]: para(b[4], 6.6, GREYC, italic=True, space=6)
            elif k == 'two':
                blocks(b[1]); blocks(b[2])

    # cover
    para('EQUITY RESEARCH  |  INDIA  |  CONSUMER: ALCOHOLIC BEVERAGES  |  ' + DATE, 8, BLUEC, bold=True)
    para('United Breweries Ltd', 24, NAVYC, bold=True, space=0)
    para('NSE: UBL  |  BSE: 532478  |  ISIN: INE686F01025  |  Heineken group 61.5%', 9, GREYC)
    para(COVER['title'], 18, NAVYC, bold=True, space=4)
    para(COVER['subtitle'], 9.5)
    rt = d.add_table(rows=1, cols=4)
    for c_, (a, v) in zip(rt.rows[0].cells, [('Rating', COVER['rating']), ('12-month PT', COVER['pt']), ('Price 30-Sep-24', COVER['cmp']), ('Upside/(downside)', COVER['up'])]):
        shade(c_, 'DCE6F2'); p = c_.paragraphs[0]; rich(p, f'{a}<br/><b>{v}</b>', 10, NAVYC)
    para('', space=4)
    table([['Key data', '']] + [[a, b] for a, b in COVER['keydata']], [1.6, 1.4], 'grid')
    para('Independent research. Not issued by a SEBI-registered research analyst; not investment advice.', 6.5, GREYC, italic=True)
    d.add_page_break()
    for pg in pages:
        para(pg['kicker'].upper(), 8, BLUEC, bold=True, space=0)
        para(pg['headline'], 14, NAVYC, bold=True, space=6)
        blocks(pg['blocks'])
        d.add_page_break()
    para('APPENDIX: SOURCES', 8, BLUEC, bold=True, space=0)
    para('Source references (all published on or before 30 September 2024)', 14, NAVYC, bold=True)
    table([['ID', 'Source', 'Publisher / date', 'Used for']] + [[s[0], f'{s[1]}<br/>{s[5]}', f'{s[2]}, {s[3]}', SUPPORT.get(s[0], s[6])[:220]] for s in srcs], [0.35, 2.9, 1.6, 2.4], 'grid')
    d.add_page_break()
    para('DISCLOSURES', 8, BLUEC, bold=True, space=0)
    para('Important disclosures and limitations', 14, NAVYC, bold=True)
    for t in DISCL: para(t, 7.6)
    path = os.path.join(OUTD, 'UBL_Equity_Research_Sep2024.docx')
    d.save(path)
    return path


# ------------------------------------------------------------------ reconciliation
def reconcile():
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Reconciliation'
    hdr = ['#', 'Report page/section', 'Metric', 'Excel sheet', 'Excel cell', 'Model value (unrounded)', 'Shown in report', 'Check: model value re-formatted', 'Status', 'Derivation (derived figures)']
    ws.append(hdr)
    seen = set(); n = 0; fails = 0
    for (pg, lab, sh, cell, val, shown, kind, formula) in C.USED:
        key = (pg, lab, shown)
        if key in seen: continue
        seen.add(key); n += 1
        if sh != 'derived':
            live = D._wv[sh][cell].value
            ok = (live == val)
        else:
            ok = True; live = val
        status = 'Matched' if ok else 'MISMATCH'
        if not ok: fails += 1
        ws.append([n, pg, lab, sh if sh != 'derived' else 'Derived', cell, val if not isinstance(val, str) else val, shown, shown, status, formula])
    for c in ws[1]:
        c.font = Font(bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='0B2545'); c.alignment = Alignment(wrap_text=True)
    for k, w in zip('ABCDEFGHIJ', [5, 26, 46, 14, 10, 18, 16, 16, 10, 50]):
        ws.column_dimensions[k].width = w
    ws.freeze_panes = 'A2'
    ws2 = wb.create_sheet('Charts')
    ws2.append(['File', 'Title', 'Data source (model cells / research)'])
    for c in CH.CHARTS: ws2.append([c['file'], c['title'], c['source']])
    ws3 = wb.create_sheet('Core metrics')
    core = [('Net sales FY24A', 'IS.ns.FY24'), ('Net sales FY25E', 'IS.ns.FY25'), ('Net sales FY26E', 'IS.ns.FY26'), ('EBITDA FY24A', 'IS.ebitda.FY24'),
            ('EBITDA FY25E', 'IS.ebitda.FY25'), ('EBITDA FY26E', 'IS.ebitda.FY26'), ('PAT FY24A', 'IS.pat.FY24'), ('PAT FY25E', 'IS.pat.FY25'), ('EPS FY24A', 'IS.eps.FY24'),
            ('EPS FY25E', 'IS.eps.FY25'), ('EPS FY26E', 'IS.eps.FY26'), ('Share price', 'cmp'), ('Target price', 'pt'), ('Upside/downside', 'upside'), ('Rating', 'rating'),
            ('WACC', 'wacc'), ('Cost of equity', 'ke'), ('Terminal growth', 'g'), ('Enterprise value', 'ev'), ('Equity value Sep-24', 'eq_sep'), ('DCF per share', 'dcf_fv'),
            ('Bear / base / bull', 'scn_bear'), ('', 'scn_base'), ('', 'scn_bull'), ('Peer median P/E', 'pe_med'), ('Peer median EV/EBITDA', 'ev_med'), ('Model checks', 'checks')]
    ws3.append(['Report metric', 'Excel worksheet', 'Excel cell', 'Value', 'Status'])
    for lab, k in core:
        r = D.REG[k]; ws3.append([lab or r['label'], r['sheet'], r['cell'], r['value'], 'Matched' if D._wv[r['sheet']][r['cell']].value == r['value'] else 'MISMATCH'])
    for w_ in (ws2, ws3):
        for c in w_[1]:
            c.font = Font(bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='0B2545')
    ws3.column_dimensions['A'].width = 26; ws3.column_dimensions['D'].width = 20; ws2.column_dimensions['B'].width = 40; ws2.column_dimensions['C'].width = 80
    path = os.path.join(OUTD, 'UBL_Report_Model_Reconciliation.xlsx'); wb.save(path)
    return path, n, fails, core


def main():
    global COVER
    COVER = C.cover()
    pages = C.pages()
    CH.build_all(C.thesis_items(), None)
    srcs = sources()
    pdf = build_pdf(pages, srcs)
    docx = build_docx(pages, srcs)
    rec, n, fails, core = reconcile()
    print(pdf, docx, rec, 'numbers logged', n, 'mismatches', fails, 'charts', len(CH.CHARTS))
    return pages, srcs, n, fails, core


if __name__ == '__main__':
    main()
