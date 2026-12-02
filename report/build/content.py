"""Report content. Every model-derived number is inserted through N()/DV(), which logs the source cell for the reconciliation report."""
import data as D

RS = '\u20b9'
USED = []          # (page, key or label, sheet, cell, raw value, shown text, kind, formula)
PAGE = ['']


def _f(v, fmt):
    if v is None: return '–'
    if isinstance(v, str) and fmt != 's': return v
    if fmt in ('p0', 'p1', 'p2') and v < 0: return '(' + _f(-v, fmt) + ')'
    if fmt == 'cr' and v < 0: return f'({RS}{-v:,.0f}cr)'
    if fmt == 'rs0' and v < 0: return f'({RS}{-v:,.0f})'
    if fmt == 'srs0': return ('+' if v >= 0 else '\u2013') + f'{RS}{abs(v):,.0f}'
    if fmt == 'sbp': return ('+' if v >= 0 else '\u2013') + f'{abs(v) * 1e4:,.0f}bp'
    if fmt == 'neg' and abs(v) < 0.5: return '\u2013'
    if fmt == 'rs0': return f'{RS}{v:,.0f}'
    if fmt == 'rs1': return f'{RS}{v:,.1f}'
    if fmt == 'rs2': return f'{RS}{v:,.2f}'
    if fmt == 'cr': return f'{RS}{v:,.0f}cr'
    if fmt == 'n0': return f'{v:,.0f}'
    if fmt == 'n1': return f'{v:,.1f}'
    if fmt == 'n2': return f'{v:,.2f}'
    if fmt == 'p0': return f'{v:.0%}'
    if fmt == 'p1': return f'{v:.1%}'
    if fmt == 'p2': return f'{v:.2%}'
    if fmt == 'sp0': return f'{v:+.0%}'
    if fmt == 'sp1': return f'{v:+.1%}'
    if fmt == 'x0': return f'{v:,.0f}x'
    if fmt == 'x1': return f'{v:,.1f}x'
    if fmt == 'bp': return f'{v * 1e4:,.0f}bp'
    if fmt == 'd0': return f'{v:.0f} days'
    if fmt == 'neg': return f'({abs(v):,.0f})' if v < 0 else f'{v:,.0f}'
    return str(v)


def N(key, fmt='n0'):
    r = D.REG[key]
    s = _f(r['value'], fmt)
    USED.append((PAGE[0], r['label'], r['sheet'], r['cell'], r['value'], s, 'model cell', ''))
    return s


def DV(label, value, fmt, formula):
    s = _f(value, fmt)
    USED.append((PAGE[0], label, 'derived', '', value, s, 'derived from model cells', formula))
    return s


S, IS, BS, CF, WC, CX, HA, RC = D.S, D.IS, D.BS, D.CF, D.WC, D.CX, D.HA, D.RC
def V(k):
    return D.REG[k]['value']


# derived quantities (all from model cells)
gm_drop = IS['gm']['FY19'] - IS['gm']['FY24']
gm_rec = IS['gm']['FY30'] - IS['gm']['FY24']
eps_cagr_27 = (IS['eps']['FY27'] / IS['eps']['FY24']) ** (1 / 3) - 1
eps_cagr_29 = (IS['eps']['FY29'] / IS['eps']['FY24']) ** (1 / 5) - 1
ns_cagr_29 = (IS['ns']['FY29'] / IS['ns']['FY24']) ** (1 / 5) - 1
rec_up = BS['rec']['FY24'] - BS['rec']['FY23']
ebitda_drop = IS['ebitda']['FY24'] / IS['ebitda']['FY19'] - 1
fcf_2y = CF['fcf']['FY23'] + CF['fcf']['FY24']
cfo_2y = CF['cfo']['FY23'] + CF['cfo']['FY24']
pat_2y = IS['pat']['FY23'] + IS['pat']['FY24']
div_2y = -(CF['div']['FY23'] + CF['div']['FY24'])
cash_fall = BS['cash']['FY24'] + BS['bank']['FY24'] - BS['cash']['FY22'] - BS['bank']['FY22']
g3, g4, g5, g1 = D.G3['vals'], D.G4['vals'], D.G5['vals'], D.G1['vals']
base = S['dcf_fv']
rec5 = 5 / 365 * IS['gross']['FY26']


def page(name):
    PAGE[0] = name


# =============================================================================================== COVER
def cover():
    page('Cover')
    return dict(
        title='A real recovery, priced as a certainty',
        subtitle=(f'Margins have turned and premium volumes are compounding, but at {N("cmp", "rs0")} the shares discount '
                  f'{N("mkt_g", "p1")} growth in perpetuity. Our base-case DCF is {N("dcf_fv", "rs0")} and even the bull case '
                  f'({N("scn_bull", "rs0")}) sits {DV("Bull DCF discount to CMP", -S["scn_bull_up"], "p0", "-Scenarios!D36")} below the price. Initiating at Underweight.'),
        rating=N('rating', 's'), pt=N('pt', 'rs0'), cmp=N('cmp', 'rs2'), up=N('upside', 'sp0'),
        keydata=[
            ('Price (30-Sep-24 close)', N('cmp', 'rs2')), ('12-month price target', N('pt', 'rs0')), ('Upside / (downside)', N('upside', 'sp1')),
            ('Market cap', N('mcap', 'cr')), ('52-week closing range', f'{RS}' + S['range52'].replace(' - ', ' - \u20b9')),
            ('Shares outstanding', N('shares', 'n1') + 'mn'), ('Net cash (31-Mar-24)', N('BS.netcash.FY24', 'cr')),
            ('Promoter (Heineken group)', '61.5%'), ('P/E FY25E / FY26E', f'{N("pe_fy25", "x0")} / {N("pe_fy26", "x0")}'),
            ('EV/EBITDA FY25E / FY26E', f'{N("eveb_fy25", "x0")} / {N("eveb_fy26", "x0")}'), ('Investment horizon', '12 months'),
            ('Tickers', 'NSE: UBL | BSE: 532478'), ('ISIN', 'INE686F01025'),
        ],
    )


# =============================================================================================== PAGES
def pages():
    P = []
    # ------------------------------------------------------------------ 2 Investment summary
    page('Investment summary')
    snap_years = ['FY22', 'FY23', 'FY24', 'FY25', 'FY26', 'FY27']
    snap = [['Year to March (' + RS + 'cr)'] + [D.lab(y) for y in snap_years]]
    for lab, k, fmt in [('Net sales', 'IS.ns', 'n0'), ('  growth', 'IS.ns_g', 'p1'), ('EBITDA', 'IS.ebitda', 'n0'), ('  margin', 'IS.ebitda_m', 'p1'),
                        ('PAT (attributable)', 'IS.pat', 'n0'), ('EPS (' + RS + ')', 'IS.eps', 'n1'), ('  growth', 'IS.eps_g', 'p0'),
                        ('DPS (' + RS + ')', 'IS.dps', 'n1'), ('ROCE (pre-tax)', 'HA.roce', 'p1'), ('Free cash flow', 'CF.fcf', 'neg')]:
        snap.append([lab] + [N(f'{k}.{y}', fmt) for y in snap_years])
    snap.append(['P/E at CMP (x)'] + [N(k, 'x0') for k in ['Summary_pe22', 'Summary_pe23', 'pe_fy24', 'pe_fy25', 'pe_fy26', 'pe_fy27']] if False else
                ['P/E at CMP (x)'] + [DV(f'P/E {D.lab(y)} at CMP', S['cmp'] / IS['eps'][y], 'x0', f'Summary!B8 / IS EPS {D.lab(y)}') for y in snap_years])
    val = [['Method', RS + '/share', 'Weight', 'vs CMP'],
           ['DCF (FCFF, WACC ' + N('wacc', 'p1') + ', g ' + N('g', 'p1') + ')', N('v_dcf', 'n0'), N('w_dcf', 'p0'), DV('DCF vs CMP', S['v_dcf'] / S['cmp'] - 1, 'sp0', 'Summary!E17')],
           ['P/E, peer median ' + N('pe_med', 'x1') + ' LTM', N('v_pe', 'n0'), N('w_pe', 'p0'), DV('P/E vs CMP', S['v_pe'] / S['cmp'] - 1, 'sp0', 'Summary!E18')],
           ['EV/EBITDA, peer median ' + N('ev_med', 'x1') + ' LTM', N('v_ev', 'n0'), N('w_ev', 'p0'), DV('EV/EBITDA vs CMP', S['v_ev'] / S['cmp'] - 1, 'sp0', 'Summary!E19')],
           ['Blended fair value (30-Sep-24)', N('blend', 'n0'), '100%', N('blend_up', 'sp0')],
           ['12-month PT (rolled at Ke, less FY25E DPS)', N('pt', 'n0'), '', N('upside', 'sp0')]]
    P.append(dict(name='Investment summary', kicker='Investment summary',
        headline='The margin cycle has turned; the valuation already assumes it runs for a decade',
        blocks=[
            ('two', [
                ('p', f'<b>Underweight, PT {N("pt", "rs0")} ({N("upside", "sp0")}).</b> UBL is past its margin trough. Gross margin improved '
                      f'year on year in Q4 FY24 (+312bp) and Q1 FY25 (+247bp), premium volume grew 21% and 44% in those quarters, and Q1 FY25 '
                      f'consolidated EBITDA rose {N("q1_ebitda_yoy", "p0")} on {N("q1_ns_yoy", "p1")} sales growth (S22-S24). We build that recovery into our base case: '
                      f'EBITDA margin from {N("IS.ebitda_m.FY24", "p1")} in FY24A to {N("IS.ebitda_m.FY29", "p1")} in FY29E and EPS from '
                      f'{N("IS.eps.FY24", "rs1")} to {N("IS.eps.FY29", "rs1")}, a {DV("EPS CAGR FY24-29E", eps_cagr_29, "p0", "(IS!N40/IS!I40)^(1/5)-1")} CAGR.'),
                ('p', f'The problem is the starting multiple. At {N("cmp", "rs0")} the stock trades on {N("pe_fy25", "x0")} FY25E and '
                      f'{N("pe_fy26", "x0")} FY26E earnings. Our reverse DCF shows the price requires {N("mkt_g", "p1")} growth after FY34E, '
                      f'only {DV("Gap WACC less implied g", S["wacc"] - S["mkt_g"], "bp", "WACC!D42 - DCF!D78")} below the cost of capital, '
                      f'or a {N("mkt_mult", "x0")} exit EV/EBITDA against {N("glob_ev_med", "x1")} for listed global brewers.'),
                ('h3', 'Four arguments'),
                ('bullets', [
                    f'<b>Recovery, not re-rating.</b> Base-case EPS compounds at {DV("EPS CAGR FY24-27E", eps_cagr_27, "p0", "(IS!L40/IS!I40)^(1/3)-1")} to FY27E; '
                    f'the shares still trade on {N("pe_fy27", "x0")} FY27E earnings.',
                    f'<b>A regulated margin ceiling.</b> Excise equals {N("RC.excise_ns.FY24", "n2")}x net sales and states set retail prices in over 60% of markets. '
                    f'We recover about a third of the {DV("Gross margin decline FY19-24", gm_drop, "bp", "IS!D15-IS!I15")} gross-margin loss since FY19.',
                    f'<b>Weak cash conversion.</b> Free cash flow was negative in FY23 and FY24 (a combined outflow of {DV("FCF FY23+FY24 outflow", -fcf_2y, "cr", "-(CF!H30+CF!I30)")}) as Telangana dues built; '
                    f'receivable days reached {N("WC.rec_days.FY24", "n0")}.',
                    f'<b>Multiples offer no floor.</b> UBL trades at a {N("prem_pe", "p0")} P/E premium to Indian alcobev peers while earning the lowest EBITDA margin in the group.',
                ]),
            ], [
                ('table', val, [2.05, 0.6, 0.5, 0.55], 'val'),
                ('caption', 'Source: model Summary!B17-E21. CMP = NSE close 30-Sep-2024.'),
                ('h3', 'Catalysts'),
                ('bullets_s', ['Q2 FY25 results (Jul-Sep 2024 quarter): gross margin and premium mix after the season',
                               'Telangana collections; receivable days back below 40',
                               'State excise budgets (Karnataka strong-beer levy proposed Sep-24)',
                               'Heineken brand roll-out in Karnataka and four more states in 9-12 months']),
                ('h3', 'Risks to Underweight'),
                ('bullets_s', ['Faster margin recovery: management targets 10-11% EBIT margin in 2-3 years',
                               'Scarcity premium for the only scaled listed beer company in India',
                               'Parent Heineken (61.5%) action on the minority',
                               'Excise rationalisation in a large state']),
            ]),
            ('h3', 'Financial snapshot (consolidated)'),
            ('table', snap, [1.55] + [0.75] * 6, 'fin'),
            ('caption', 'A = reported, E = our estimates. Source: UBL annual reports FY22-FY24 (S01-S03); model IS, Hist_Analysis, CF sheets.'),
        ]))

    # ------------------------------------------------------------------ 3 Thesis
    page('Investment thesis')
    P.append(dict(name='Investment thesis', kicker='Investment thesis',
        headline=f'We like the operating turn; we do not like paying {N("pe_fy26", "x0")} FY26E earnings for it',
        blocks=[
            ('img', '13_thesis', 1.0, None, 'Source: model (Summary, DCF, IS, CF, Comps); see reconciliation report.'),
            ('h2', '1. The recovery is real, and our forecasts already include it'),
            ('p', f'Two disclosures changed the debate in 2024. First, gross margin stopped falling: after declining from {N("IS.gm.FY19", "p1")} in FY19 to '
                  f'{N("IS.gm.FY24", "p1")} in FY24, it rose 312bp year on year in Q4 FY24 and 247bp in Q1 FY25 (S22, S23). Management attributes this to barley and malt '
                  f'deflation, better bottle return rates and revenue management (S06). Second, premium volume (Kingfisher Ultra, Ultra Max, Heineken Silver) '
                  f'accelerated from +10% in Q2 FY24 to +44% in Q1 FY25 (S22, S23).'),
            ('p', f'Our base case extrapolates both trends without assuming a return to pre-COVID economics. Gross margin rebuilds '
                  f'{DV("Gross margin recovery FY24-30E", gm_rec, "bp", "IS!O15-IS!I15")} to {N("IS.gm.FY30", "p1")} by FY30E, EBIT margin reaches '
                  f'{N("IS.ebit_m.FY28", "p1")} in FY28E (management\'s 10-11% target, roughly a year late) and EPS grows from {N("IS.eps.FY24", "rs1")} to '
                  f'{N("IS.eps.FY27", "rs1")} by FY27E. <b>Implication:</b> our Underweight is not a call that the recovery fails. It is a call on price.'),
            ('h2', '2. The share price discounts a decade of near-perfect execution'),
            ('p', f'Holding our explicit forecasts, the market value of {N("mcap", "cr")} needs a terminal value of {N("mkt_tv", "cr")} in FY34E, or '
                  f'{N("mkt_mult", "x0")} FY34E EBITDA. Expressed as perpetual growth with a 20% return on new capital, that is {N("mkt_g", "p1")} a year after FY34E. '
                  f'India\'s 4% inflation target plus 2-3% real growth gives roughly 6-7% for a structurally under-penetrated category; we use '
                  f'{N("g", "p1")}. The shares only reach our numbers if UBL grows like a high-growth consumer company forever and earns well above its '
                  f'{N("ke", "p1")} cost of equity on new investment.'),
            ('h2', '3. Regulation caps the margin, whatever the brand mix'),
            ('p', f'Every rupee of FY24 net sales carried {RS}{N("RC.excise_ns.FY24", "n2")} of excise. States set the retail price in over 60% of markets and '
                  f'control wholesale in many (S04, S05). Duty increases therefore compress affordability first and UBL\'s pricing headroom second: Karnataka '
                  f'raised additional excise duty on beer from 175% to 185% in July 2023 and to 195% in February 2024 (S16). The CEO has said he does not expect '
                  f'a return to pre-COVID margins (S06). Our base-case EBITDA margin peaks at {N("IS.ebitda_m.FY31", "p1")}, below the '
                  f'{N("IS.ebitda_m.FY19", "p1")} UBL earned in FY19.'),
            ('h2', '4. Earnings growth has not converted into cash'),
            ('p', f'Over FY23-FY24 UBL reported {DV("PAT FY23+FY24", pat_2y, "cr", "IS!H35+IS!I35")} of attributable profit but '
                  f'{DV("FCF FY23+FY24 (thesis)", fcf_2y, "cr", "CF!H30+CF!I30")} of free cash flow, and paid {DV("Dividends paid FY23+FY24", div_2y, "cr", "-(CF!H22+CF!I22)")} '
                  f'of dividends from a cash pile that fell by {DV("Fall in cash & bank FY22-24", -cash_fall, "cr", "(BS!G17+BS!G18)-(BS!I17+BS!I18)")}. '
                  f'Receivables rose {DV("Increase in receivables FY24", rec_up, "cr", "BS!I16-BS!H16")} in FY24 alone, largely Telangana state-corporation dues '
                  f'(~{RS}700-900cr, S06, S07). Capacity expansion lifts capex to {N("CX.capex_pct.FY26", "p1")} of sales in FY26E from '
                  f'{N("CX.capex_pct.FY24", "p1")} in FY24A, so free cash flow stays below profit: FCF/PAT averages '
                  f'{DV("Average FCF/PAT FY25-29E", sum(CF["fcf"][y] / IS["pat"][y] for y in ["FY25","FY26","FY27","FY28","FY29"]) / 5, "p0", "AVERAGE(CF!J30:N30 / IS!J35:N35)")} in FY25-29E.'),
        ]))

    # ------------------------------------------------------------------ 4 Company overview
    page('Company overview')
    P.append(dict(name='Company overview', kicker='Company overview',
        headline='Half of India\'s beer, sold through a chain the states control',
        blocks=[
            ('img', '01_business_model', 1.0, None, 'Source: UBL Annual Report FY24 (S01: 19 operational breweries, receivables 67% from state corporations); S04/S05 (state pricing); model IS!I8-I24.'),
            ('p', f'UBL brews, markets and sells beer in India and is majority-owned by Heineken, which lifted its stake from 46.5% to 61.5% in June 2021 (S03). '
                  f'Its volume share has been around 50% for several years: 52% in FY20 (S05), 54% in FY22 (S03) and ~48-49% after the 2024 election quarter (S06). '
                  f'It operates 19 breweries and uses contract brewers in states where it lacks capacity (S01). Exports are about 1% of turnover.'),
            ('p', f'The FY24 rupee split shows why the stock is hard to analyse on headline revenue. Of {N("IS.gross.FY24", "cr")} gross revenue, '
                  f'{DV("Excise share of gross revenue FY24", IS["excise"]["FY24"] / IS["gross"]["FY24"], "p0", "IS!I9/IS!I8")} is excise collected for '
                  f'state governments. Net sales of {N("IS.ns.FY24", "cr")} are the economic revenue, and on that base the company kept an EBIT margin of '
                  f'{N("IS.ebit_m.FY24", "p1")}. Because receivables are invoiced inclusive of duty, every day of delay by a state corporation ties up '
                  f'more than twice the net-sales value.'),
            ('img', '02_brand_architecture', 1.0, None, 'Source: S01 (brand list), S05 (FY20 case volumes), S02/S06 (Heineken Silver, Ultra). Tiering is our classification.'),
            ('p', 'Kingfisher is the franchise: Kingfisher Strong alone sold over 107m cases in FY20, about a third of the national market (S05). The premium '
                  'portfolio is the growth engine but small. Management describes Heineken as "very small" in total sales, and premium was a single-digit share '
                  'of UBL volume in FY24 (S06, S07). That matters for the margin bridge: mix can add 1-2 points of realisation a year, not reprice the portfolio.'),
        ]))

    # ------------------------------------------------------------------ 5-6 Industry
    page('Industry analysis')
    P.append(dict(name='Industry I', kicker='Industry analysis',
        headline='A large, under-penetrated market that has grown more slowly than the narrative suggests',
        blocks=[
            ('img', '04_industry', 1.0, None, 'Source: UBL AR FY20 (S05); IWSR data via Economic Times, 22-Jul-2024 (S14); Outlook Business, 30-May-2024 (S15).'),
            ('p', f'India sold 345m cases of beer in calendar 2023 (IWSR, S14) against "over 300m" in 2019 (S05). That is at most {N("ind_cagr", "p1")} a year '
                  f'through a period that included two lockdown years, and it sits well below the ~7% CAGR UBL cited for 2015-20 (S04). The CEO himself '
                  'described pre-COVID category growth as "low single digit" (S06). Per-capita consumption is 2-3 litres (S01, S14) against roughly 30 litres globally (S05), '
                  'so the long-run opportunity is real; the near-term constraint is affordability and regulation, not demand.'),
            ('p', 'Three groups (UBL, AB InBev, Carlsberg) control about 85% of beer sales (S15), but the two largest lost about 400bp of combined share '
                  'in 2023 (71.9% to 67.8%) to regional value brands such as British Empire, Godfather and Khajuraho while they focused on premium (S14). '
                  'Premium is still under 15% of industry volume, and strong beer above 80% (S04, S14). The structure favours scale in brewing and distribution, '
                  'but the mainstream segment, where UBL earns most of its profit, is where price competition is increasing.'),
            ('img', '03_value_chain', 1.0, None, 'Source: S01, S04, S14, S15, S16; model Rev_Cost!I18.'),
            ('p', f'Seasonality is pronounced. The April-June quarter accounted for {N("q1_share", "p0")} of FY24 net sales, and an election in that quarter '
                  '(dry days, production-shift restrictions, no inter-state transfers) cost UBL an estimated 3-4 points of volume growth in Q1 FY25 (S06).'),
        ]))
    page('Industry analysis II')
    P.append(dict(name='Industry II', kicker='Industry analysis',
        headline='Excise, price controls and inter-state barriers decide who earns the margin',
        blocks=[
            ('img', '04b_excise', 1.0, None, 'Source: model Rev_Cost row 16 and IS row 15 (consolidated, from S01-S05).'),
            ('p', f'Beer is taxed at state level, in layers: excise and additional excise at production, fees on label registration and transport, and in many '
                  f'states a retail price fixed by the government (S01, S04). For UBL the combined effect is visible in the model: excise rose from '
                  f'{N("RC.excise_ns.FY19", "n2")}x net sales in FY19 to {N("RC.excise_ns.FY24", "n2")}x in FY24, while gross margin fell. When duty rises and the '
                  f'consumer price is capped or politically sensitive, brewers absorb part of the increase or lose volume.'),
            ('table', [['Lever', 'Mechanism', 'Effect on UBL earnings', 'Evidence (pre-cutoff)'],
                       ['Excise / AED', 'Duty on production, ad valorem or per litre', 'Lower volume; delayed price approvals', 'Karnataka AED 175%->185% (Jul-23), 195% (Feb-24) (S16)'],
                       ['Retail price fixation', 'State approves MRP and trade margins', 'Pass-through of input inflation lags', '>60% of markets state-priced (S04, S05)'],
                       ['State wholesale monopolies', 'Corporation buys from brewer, pays later', 'Working capital and credit risk', '67% of receivables from state corporations (S01); Telangana ~Rs900cr (S06)'],
                       ['Inter-state permits', 'Transfers between states need approval', 'Capacity cannot be pooled nationally', '~15% of volume moved interstate (S07); election restrictions (S06)'],
                       ['Local-brewer preferences', 'Franchise fees for national brands', 'Price disadvantage vs local players', 'MP: Rs30-40 price advantage for local brands cited (S06)'],
                       ['Route-to-market changes', 'Policy switch between state and private distribution', 'Sudden volume shocks', 'TN/AP model change, Rs33cr impairment FY23 (S02)']],
             [1.25, 1.65, 1.6, 2.5], 'grid'),
            ('caption', 'Source: as cited. Rs figures as reported by the company.'),
            ('p', 'The same regulation also creates barriers that protect UBL: a new entrant needs breweries in several large states, label approvals state '
                  'by state and working capital to fund state-corporation payment cycles. Scale is therefore a defensive advantage, but it does not give UBL '
                  'pricing power. Management has formed the Brewers Association of India with AB InBev and Carlsberg (May 2024) to lobby on beer taxation '
                  'relative to spirits (S06, S15). We treat any rationalisation as upside, not as a base-case assumption.'),
        ]))

    # ------------------------------------------------------------------ 7-8 Financial performance
    page('Financial performance')
    P.append(dict(name='Financial I', kicker='Financial performance',
        headline='Five years of flat earnings power: volume recovered, margin did not',
        blocks=[
            ('img', '07_dashboard', 1.0, None, 'Source: UBL consolidated financial statements FY19-FY24 (S01-S05); model IS, CF, Hist_Analysis, WC.'),
            ('p', f'Net sales grew from {N("IS.ns.FY19", "cr")} in FY19 to {N("IS.ns.FY24", "cr")} in FY24, a {N("ubl_ns_cagr", "p1")} CAGR, while EBITDA fell '
                  f'{DV("EBITDA change FY19-24", -ebitda_drop, "p0", "1-IS!I20/IS!D20")} to {N("IS.ebitda.FY24", "cr")}. Two shocks explain most of it. FY21 lost 38% '
                  f'of volume to lockdowns (S04). FY23 recovered volume (+31%) but met record barley and glass inflation; gross margin fell '
                  f'{DV("Gross margin decline FY22-23", IS["gm"]["FY22"] - IS["gm"]["FY23"], "bp", "IS!G15-IS!H15")} to {N("IS.gm.FY23", "p1")} as bottle return rates collapsed and UBL bought new glass at higher prices (S02).'),
            ('img', '05_revenue_decomposition', 1.0, None, 'Source: UBL investor presentations 7-May-2024 and 25-Jul-2024 (S22, S23; standalone); model IS row 11, Rev_Cost row 8 (consolidated).'),
            ('p', f'FY24 is the first year with a clean bridge: net sales +8% from 2% volume, 5% price and 2% mix (S22). Realisation, not volume, drove growth, which '
                  f'is the pattern we forecast. In Q1 FY25 the split reversed toward volume (+5%) with 4% price and mix (S23). UBL does not publish absolute volumes '
                  f'or FY20/FY22 volume growth, so those years are shown without a split.'),
        ]))
    page('Financial performance II')
    cost = [['% of net sales', 'FY19A', 'FY22A', 'FY23A', 'FY24A', 'FY19-24 change']]
    for lab, k in [('COGS', 'gm'), ('Employee costs', 'emp_pct'), ('Other expenses', 'oth_pct'), ('EBITDA margin', 'ebitda_m')]:
        if k == 'gm':
            vals = [1 - IS['gm'][y] for y in ['FY19', 'FY22', 'FY23', 'FY24']]
            row = [lab] + [DV(f'COGS % NS {y}A', v, 'p1', f'1-IS gross margin {y}') for v, y in zip(vals, ['FY19', 'FY22', 'FY23', 'FY24'])]
            row.append(DV('COGS % change FY19-24', vals[-1] - vals[0], 'sbp', '(1-IS!I15)-(1-IS!D15)'))
        else:
            row = [lab] + [N(f'IS.{k}.{y}', 'p1') for y in ['FY19', 'FY22', 'FY23', 'FY24']]
            row.append(DV(f'{lab} change FY19-24', IS[k]['FY24'] - IS[k]['FY19'], 'sbp', f'IS {k} FY24-FY19'))
        cost.append(row)
    for lab, k in [('  of which sales promotion', 'c_ap'), ('  of which freight', 'c_freight'), ('  of which distribution', 'c_dist'), ('  of which rates & taxes', 'c_rates')]:
        cost.append([lab] + [N(f'RC.{k}.{y}', 'p1') for y in ['FY19', 'FY22', 'FY23', 'FY24']] + [DV(f'{lab.strip()} change FY19-24', RC[k]['FY24'] - RC[k]['FY19'], 'sbp', f'Rev_Cost {k} FY24-FY19')])
    P.append(dict(name='Financial II', kicker='Financial performance',
        headline=f'Opex savings offset only {DV("Share of COGS increase offset by opex", ((IS["emp_pct"]["FY19"] + IS["oth_pct"]["FY19"]) - (IS["emp_pct"]["FY24"] + IS["oth_pct"]["FY24"])) / (IS["gm"]["FY19"] - IS["gm"]["FY24"]), "p0", "((IS!D17+IS!D19)-(IS!I17+IS!I19))/(IS!D15-IS!I15)")} of the gross-margin loss; working capital absorbed the cash',
        blocks=[
            ('img', '06_margins', 1.0, None, 'Source: model IS rows 15, 21, 25 (FY19A-FY24A reported, FY25E-FY34E estimates); management target S06 (26-Jul-2024).'),
            ('table', cost, [2.0, 0.8, 0.8, 0.8, 0.8, 1.1], 'fin'),
            ('caption', 'Source: consolidated notes to accounts (S01-S05); model IS and Rev_Cost sheets.'),
            ('p', f'The cost table shows where the savings came from. Other expenses fell from {N("IS.oth_pct.FY19", "p1")} to {N("IS.oth_pct.FY24", "p1")} of '
                  f'net sales, mostly distribution and sales promotion, but employee costs rose and the net saving covered only a small part of a COGS increase of over 1,000bp. Some of that saving is reversing: the CEO '
                  'plans to triple cold-fridge placements and step up trade marketing and brand investment (S06). We therefore hold other expenses flat in FY25E.'),
            ('p', f'Cash is the weaker part of the record. Operating cash flow was {N("CF.cfo.FY23", "cr")} in FY23 and {N("CF.cfo.FY24", "cr")} in FY24 against '
                  f'EBITDA of {N("IS.ebitda.FY23", "cr")} and {N("IS.ebitda.FY24", "cr")}: inventory built in FY23 and receivable days rose from '
                  f'{N("WC.rec_days.FY23", "n0")} to {N("WC.rec_days.FY24", "n0")} in FY24. Pre-tax ROCE recovered to {N("HA.roce.FY24", "p1")} in FY24 but remains '
                  f'below the {N("HA.roce.FY20", "p1")} of FY20. The balance sheet is not a constraint: net cash was {N("BS.netcash.FY24", "cr")} at March 2024 with '
                  f'{N("BS.borr.FY24", "cr")} of short-term borrowing.'),
        ]))

    # ------------------------------------------------------------------ 9 Forecast
    page('Forecasts and assumptions')
    def drow(lab, k, fmt, years=('FY24', 'FY25', 'FY26', 'FY27', 'FY29', 'FY34'), src='IS'):
        return [lab] + [N(f'{src}.{k}.{y}', fmt) for y in years]
    fc = [['Base case', 'FY24A', 'FY25E', 'FY26E', 'FY27E', 'FY29E', 'FY34E'],
          drow('Volume growth', 'vol_g', 'p1', src='RC'), drow('Realisation growth', 'real_g', 'p1', src='RC'),
          drow('Net sales growth', 'ns_g', 'p1'), drow('Gross margin', 'gm', 'p1'), drow('Employee costs % NS', 'emp_pct', 'p1'),
          drow('Other expenses % NS', 'oth_pct', 'p1'), drow('EBITDA margin', 'ebitda_m', 'p1'), drow('Capex % NS', 'capex_pct', 'p1', src='CX'),
          drow('Receivable days', 'rec_days', 'n0', src='WC'), drow('Effective tax rate', 'etr', 'p1'), drow('EPS (' + RS + ')', 'eps', 'n1')]
    P.append(dict(name='Forecasts', kicker='Forecasts and key assumptions',
        headline=f'Base case: double-digit sales growth and {DV("EBITDA margin gain FY24-29E", IS["ebitda_m"]["FY29"] - IS["ebitda_m"]["FY24"], "bp", "IS!N21-IS!I21")} of EBITDA-margin recovery by FY29E',
        blocks=[
            ('img', '08_forecast', 1.0, None, 'Source: model IS rows 10, 20, 40.'),
            ('table', fc, [1.8] + [0.72] * 6, 'fin'),
            ('caption', 'Source: model Drivers, Rev_Cost, IS, Capex_DA, WC. Realisation = (1 + net sales growth) / (1 + volume growth) - 1.'),
            ('bullets', [
                f'<b>Volume {N("RC.vol_g.FY25", "p1")} in FY25E, {N("RC.vol_g.FY26", "p1")} in FY26-27E.</b> Between the ~3.6% industry trend (S05, S14) and management\'s '
                f'high-single-digit category outlook (S06). FY25E is held back by the election-hit Q1 (+5%); capacity additions in ~10 states support FY26-27E.',
                f'<b>Realisation {N("RC.real_g.FY25", "p1")}-{N("RC.real_g.FY26", "p1")}.</b> Pricing near the RBI 4% target plus modest premium mix. FY24 delivered 5% price and 2% mix (S22), '
                'but approvals were delayed by elections and duty hikes absorb headroom.',
                f'<b>Gross margin to {N("IS.gm.FY30", "p1")} by FY30E.</b> Barley deflation and better bottle returns (S06) drive recovery; price caps and more cans keep it '
                f'{DV("Gross margin gap FY30E vs FY19A", IS["gm"]["FY19"] - IS["gm"]["FY30"], "bp", "IS!D15-IS!O15")} below FY19.',
                f'<b>Opex leverage from FY26E.</b> Employee costs fall from {N("IS.emp_pct.FY25", "p1")} to {N("IS.emp_pct.FY31", "p1")} and other expenses from '
                f'{N("IS.oth_pct.FY25", "p1")} to {N("IS.oth_pct.FY31", "p1")} of net sales by FY31E.',
                f'<b>Capex {N("CX.capex_pct.FY26", "p1")} of sales at peak (FY26-27E)</b>, fading to {N("CX.capex_pct.FY34", "p1")}; D&A at {N("CX.da_rate.FY25", "p1")} of opening PP&E (FY22-24 average).',
                f'<b>Receivable days {N("WC.rec_days.FY24", "n0")} to {N("WC.rec_days.FY28", "n0")} by FY28E</b> as Telangana dues are cleared; tax at the statutory '
                f'{N("tax_stat", "p2")}; dividend payout 65% (S01).',
            ]),
        ]))

    # ------------------------------------------------------------------ 10 Peers
    page('Competitive positioning')
    pt = [['LTM to Jun-24', 'Sales (' + RS + 'cr)', 'EBITDA margin', 'PAT margin', 'ROE', 'P/E (x)', 'EV/EBITDA (x)', 'EV/Sales (x)']]
    for p in D.PEERS:
        r = [p['name'].replace(' (Diageo India)', ''), _f(p['sales'], 'n0'), _f(p['m'], 'p1'), _f(p['pat'] / p['sales'], 'p1'), _f(p['roe'], 'p1'),
             _f(p['pe'], 'x0'), _f(p['eveb'], 'x0'), _f(p['evs'], 'x1')]
        for k in ['sales', 'm', 'roe', 'pe', 'eveb', 'evs']:
            pass
        pt.append(r)
    for p in D.PEERS:
        rw = [x for x in D.REG if x.startswith('COMPS.') and D.REG[x]['value'] == p['name']][0].split('.')[1]
        for k, fmt in [('sales', 'n0'), ('m', 'p1'), ('roe', 'p1'), ('pe', 'x0'), ('eveb', 'x0'), ('evs', 'x1')]:
            N(f'COMPS.{rw}.{k}', fmt)
    pt.append(['Peer median (ex-UBL)', '', '', '', '', N('pe_med', 'x0'), N('ev_med', 'x0'), N('evs_med', 'x1')])
    gl = [['Global brewers (CY23)', 'EV/EBITDA', 'EV/Sales', 'P/E', 'EBITDA margin']] + [
        [g['name'], _f(g['eveb'], 'x1'), _f(g['evs'], 'x1'), (_f(g['pe'], 'x0') if isinstance(g['pe'], float) else 'n.m.'), _f(g['m'], 'p0')] for g in D.GLOBAL]
    P.append(dict(name='Peers', kicker='Competitive positioning',
        headline='The lowest-margin business in the peer set carries the highest multiple',
        blocks=[
            ('img', '09_peers', 1.0, None, 'Source: model Comps rows 7-13 (Screener.in quarterly data, Yahoo Finance balance sheets and prices, 30-Sep-2024; S17-S19).'),
            ('table', pt, [1.85, 0.8, 0.8, 0.75, 0.6, 0.6, 0.75, 0.7], 'fin'),
            ('caption', 'LTM = Q2 FY24 to Q1 FY25. ROE = LTM PAT / 31-Mar-24 book equity. Som Distilleries is the only other listed brewer; the rest are spirits companies.'),
            ('p', f'There is no clean listed peer. AB InBev and Carlsberg, UBL\'s two main competitors, operate in India through unlisted subsidiaries. We benchmark against '
                  'four Indian alcoholic-beverage companies that face the same state excise and route-to-market regime, and exclude Globus Spirits (mainly bulk alcohol) '
                  'and Piccadilly Agro (sugar). Spirits companies earn higher EBITDA margins than UBL and have different growth profiles, so the comparison is indicative '
                  'rather than precise.'),
            ('p', f'On that basis UBL looks expensive on every measure. Its LTM EBITDA margin of {N("COMPS.7.m", "p1")} is the lowest of the five; its ROE of '
                  f'{N("COMPS.7.roe", "p1")} is also the lowest; yet its P/E of {N("ubl_pe", "x0")} and EV/EBITDA of {N("ubl_ev", "x0")} are '
                  f'{N("prem_pe", "p0")} and {N("prem_ev", "p0")} above the peer medians. Its own history offers little support: the median year-end trailing P/E over '
                  f'FY19-FY24 was {N("ubl_pe_med", "x0")}, already high, and the current {N("ubl_pe_ltm", "x0")} is above it. Global brewers trade on 9-11x EBITDA.'),
            ('table', gl, [2.0, 0.9, 0.9, 0.7, 1.0], 'fin'),
            ('caption', 'Source: model Comps rows 25-28. Reported CY2023 figures; Carlsberg P/E not meaningful (Russia impairment). Reference only.'),
        ]))

    # ------------------------------------------------------------------ 11-12 Valuation
    page('Valuation')
    wacc = [['Cost of capital', 'Value', 'Basis'],
            ['Risk-free rate (10y G-sec, Sep-24 avg)', N('rf', 'p2'), 'OECD/FRED (S11)'],
            ['Less: sovereign default spread', DV('Default spread (negative)', -S['def_spread'], 'p2', '-WACC!D23'), 'Damodaran Jul-24, Baa3 (S12)'],
            ['Default-free INR rate', N('rf_adj', 'p2'), ''],
            ['Beta: raw / Blume-adjusted', f'{N("beta_raw", "n2")} / {N("beta", "n2")}', f'{N("nobs", "n0")} monthly returns vs Nifty 50, R\u00b2 {N("r2", "n2")}'],
            ['Equity risk premium (India total)', N('erp', 'p2'), 'Damodaran Jul-24 (S12)'],
            ['Cost of equity', N('ke', 'p2'), 'Default-free Rf + beta x ERP'],
            ['Pre-tax / post-tax cost of debt', f'{N("kd_pre", "p2")} / {N("kd_post", "p2")}', 'G-sec + 100bp; tax 25.17%'],
            ['Weight of debt (market values)', N('wd', 'p2'), f'Debt incl. leases {N("debt_wacc", "cr")}'],
            ['WACC', N('wacc', 'p2'), 'Net cash company: WACC = Ke']]
    dcf_years = ['FY25', 'FY26', 'FY27', 'FY28', 'FY29', 'FY34']
    dt = [[RS + 'cr'] + [D.lab(y) for y in dcf_years]]
    for lab, k in [('EBIT', 'ebit'), ('NOPAT', 'nopat'), ('+ D&A', 'da'), ('- Capex', 'capex'), ('- Increase in NWC', 'dnwc'), ('FCFF', 'fcff'), ('PV of FCFF', 'pv')]:
        dt.append([lab] + [N(f'DCF.{k}.{y}', 'neg') for y in dcf_years])
    P.append(dict(name='Valuation I', kicker='Valuation',
        headline=f'DCF fair value of {N("dcf_fv", "rs0")}: the terminal value already assumes a 20% return on new capital',
        blocks=[
            ('two', [('table', wacc, [1.9, 0.75, 1.35], 'grid')], [
                ('p', f'We discount FCFF at {N("wacc", "p1")}. The G-sec yield already contains India\'s sovereign default premium, and the total ERP adds country risk again, '
                      f'so we subtract the default spread from the bond yield (Damodaran\'s local-currency approach). A second consistent method, G-sec plus beta '
                      f'times the mature-market ERP, gives {N("ke_alt", "p1")}. Using the unadjusted G-sec with the full ERP gives {N("ke_unadj", "p1")}, which we treat '
                      f'as an upper bound; a WACC of {_f(D.G1["rows"][4], "p2")} would cut our DCF value to {N("SENS.9.4.F", "rs0")} (Sensitivity grid 1).'),
            ]),
            ('table', dt, [1.6] + [0.85] * 6, 'fin'),
            ('caption', 'Source: model DCF rows 13-25. Mid-year discounting to 31-Mar-2024. FY30E-FY33E are in the model (DCF sheet).'),
            ('p', f'Terminal value uses the value-driver formula: FY35E NOPAT of {N("nopat_n1", "cr")} times (1 - g/RONIC), with g of {N("g", "p1")} and RONIC of '
                  f'{N("ronic", "p0")}, so {N("reinv_n1", "p0")} of NOPAT is reinvested. That gives {N("tv", "cr")} at March 2034, equal to {N("tv_mult", "x1")} FY34E '
                  f'EBITDA, close to the {N("glob_ev_med", "x1")} CY23 median of listed global brewers. Terminal value is {N("tv_share", "p0")} of enterprise value.'),
            ('img', '10_dcf_bridge', 1.0, None, 'Source: model DCF!D42-D58.'),
        ]))
    page('Valuation II')
    P.append(dict(name='Valuation II', kicker='Valuation',
        headline=f'Price target {N("pt", "rs0")}: every method points below the share price',
        blocks=[
            ('p', f'<b>EV to equity.</b> Enterprise value of {N("ev", "cr")} at 31-Mar-2024 plus cash and bank balances ({DV("Cash+bank Mar-24", S["b_cash"] + S["b_bank"], "cr", "DCF!D45+DCF!D46")}) '
                  f'and investments, less borrowings, leases and NCI (net {N("bridge", "cr")}), gives equity of {N("eq_mar", "cr")}. We roll this forward six months at the cost '
                  f'of equity and deduct the {RS}10 FY24 dividend paid in August 2024 ({DV("FY24 dividend paid (abs)", -S["div_aug"], "cr", "-DCF!D56")}), reaching {N("eq_sep", "cr")} or {N("dcf_fv", "rs0")} per share '
                  f'on {N("shares", "n1")}mn shares. That implies {N("dcf_pe26", "x0")} FY26E P/E and {N("dcf_ev26", "x0")} FY26E EV/EBITDA, still a premium to global brewers.'),
            ('p', f'<b>Relative value.</b> Applying the peer median {N("pe_med", "x1")} P/E to LTM EPS of {N("ltm_eps", "rs1")} gives {N("v_pe", "rs0")}; the median '
                  f'{N("ev_med", "x1")} EV/EBITDA on LTM EBITDA of {N("ltm_ebitda", "cr")} gives {N("v_ev", "rs0")}. We use trailing multiples because we did not have '
                  'pre-cutoff consensus forecasts for the peers.'),
            ('p', f'<b>Weighting.</b> DCF {N("w_dcf", "p0")}, P/E {N("w_pe", "p0")}, EV/EBITDA {N("w_ev", "p0")}. The DCF carries most weight because UBL\'s trailing earnings sit at '
                  f'a margin trough and the peers are spirits companies. The blended fair value is {N("blend", "rs0")} at 30-Sep-2024; rolled forward a year at '
                  f'{N("ke", "p1")} less the FY25E dividend it gives {N("pt_raw", "rs0")}, rounded to a <b>12-month price target of {N("pt", "rs0")}</b> ({N("upside", "sp0")}). '
                  'Our rating rule is Overweight above +15% and Underweight below -15% to the target.'),
            ('img', '10b_pt_bridge', 1.0, None, 'Source: model Summary!B17-B21, IS!J43.'),
            ('img', '12_scenarios', 1.0, None, 'Source: model Scenarios!B35:D36; Summary!B26:C31; Sensitivity sheet.'),
            ('p', f'<b>Reverse DCF.</b> Our forecasts produce {N("sum_pv", "cr")} of PV from FY25-34E. The market\'s {N("mkt_ev", "cr")} enterprise value therefore needs a '
                  f'FY34E terminal value of {N("mkt_tv", "cr")}, which is {N("mkt_mult", "x0")} FY34E EBITDA or {N("mkt_g", "p1")} perpetual growth at our '
                  f'{N("ronic", "p0")} RONIC. Using a 40-45x exit multiple in the sensitivity grid is the only way to approach the share price '
                  f'({DV("Exit multiple 45x value", D._wv["Sensitivity"]["H56"].value, "rs0", "Sensitivity!H56")} at 45x).'),
        ]))

    # ------------------------------------------------------------------ 13 Scenarios & sensitivity
    page('Scenarios and sensitivity')
    sc_t = [['', 'Bear', 'Base', 'Bull'],
            ['Volume growth, avg FY25-29E'] + [D.REG[f'SCN.{n}.vol'] and _f(D.SCN[f'{n}.vol'], 'p1') for n in ['bear', 'base', 'bull']],
            ['Realisation growth, avg FY25-29E'] + [_f(D.SCN[f'{n}.real'], 'p1') for n in ['bear', 'base', 'bull']],
            ['Net sales CAGR FY24-29E'] + [_f(D.SCN[f'{n}.ns_cagr'], 'p1') for n in ['bear', 'base', 'bull']],
            ['Gross margin FY29E'] + [_f(D.SCN[f'{n}.gm29'], 'p1') for n in ['bear', 'base', 'bull']],
            ['EBITDA margin FY29E'] + [_f(D.SCN[f'{n}.ebitdam29'], 'p1') for n in ['bear', 'base', 'bull']],
            ['EBIT margin FY27E'] + [_f(D.SCN[f'{n}.ebitm27'], 'p1') for n in ['bear', 'base', 'bull']],
            ['Capex % NS, avg FY25-29E'] + [_f(D.SCN[f'{n}.capex'], 'p1') for n in ['bear', 'base', 'bull']],
            ['Receivable days FY27E'] + [_f(D.SCN[f'{n}.recd27'], 'n0') for n in ['bear', 'base', 'bull']],
            ['Terminal growth / RONIC'] + [f'{_f(D.SCN[f"{n}.g"], "p0")} / {_f(D.SCN[f"{n}.ronic"], "p0")}' for n in ['bear', 'base', 'bull']],
            ['DCF value (' + RS + '/share)', N('scn_bear', 'n0'), N('scn_base', 'n0'), N('scn_bull', 'n0')],
            ['vs CMP', N('scn_bear_up', 'sp0'), N('scn_base_up', 'sp0'), N('scn_bull_up', 'sp0')]]
    for n in ['bear', 'base', 'bull']:
        for k, fmt in [('vol', 'p1'), ('real', 'p1'), ('ns_cagr', 'p1'), ('gm29', 'p1'), ('ebitdam29', 'p1'), ('ebitm27', 'p1'), ('capex', 'p1'), ('recd27', 'n0'), ('g', 'p0'), ('ronic', 'p0')]:
            N(f'SCN.{n}.{k}', fmt)
    def grid_tab(G, rfmt, cfmt, rl, cl):
        t = [[f'{rl} \\ {cl}'] + [_f(c, cfmt) for c in G['cols']]]
        for r, row in zip(G['rows'], G['vals']):
            t.append([_f(r, rfmt)] + [_f(v, 'n0') for v in row])
        for k in range(5):
            for c in 'DEFGH':
                N(f'SENS.{G["r0"]}.{k}.{c}', 'n0')
        return t
    P.append(dict(name='Scenarios', kicker='Scenario and sensitivity analysis',
        headline=f'The bull case needs management\'s margin target on time and 8% volume growth; it is still {DV("Bull discount (headline)", -S["scn_bull_up"], "p0", "-Scenarios!D36")} below the price',
        blocks=[
            ('two', [('table', sc_t, [1.85, 0.6, 0.6, 0.6], 'fin'), ('caption', 'Source: model Scenarios!B14:D36.')],
                    [('img', '11_heatmap', 1.0, None, 'Source: model Sensitivity!D9:H13.')]),
            ('p', f'<b>Bear ({N("scn_bear", "rs0")}).</b> Further duty increases without price approvals, continued share loss in value beer, gross margin stuck near 43% '
                  f'and Telangana dues unpaid (receivable days held at 46). EBIT margin stays at 6-7%. This is close to what FY20-FY24 actually delivered.'),
            ('p', f'<b>Base ({N("scn_base", "rs0")}).</b> Input-cost relief and premium mix lift gross margin to 46%; volume grows 5.5-7% as capacity is added; management\'s '
                  'EBIT-margin target is met about a year late.'),
            ('p', f'<b>Bull ({N("scn_bull", "rs0")}).</b> High-single-digit volume growth, gross margin back to the FY22 level of 48.5%, EBIT margin {N("SCN.bull.ebitm27", "p1")} in FY27E '
                  f'(on target), {N("SCN.bull.ebitm29", "p1")} by FY29E, plus faster cash collection.'),
            ('two', [('h3', f'Net sales growth vs EBITDA margin ({RS}/share)'), ('table', grid_tab(D.G3, 'p1', 'p1', 'NS growth FY26E', 'EBITDA mgn FY26E'), [1.4] + [0.55] * 5, 'heat'),
                     ('caption', 'Shift applied every forecast year. Source: Sensitivity!D27:H31.')],
                    [('h3', f'Volume vs realisation growth ({RS}/share)'), ('table', grid_tab(D.G4, 'p1', 'p1', 'Volume FY26E', 'Realisation FY26E'), [1.4] + [0.55] * 5, 'heat'),
                     ('caption', 'Shift applied every forecast year. Source: Sensitivity!D36:H40.')]),
            ('p', f'Among operating drivers, margin matters most: 100bp of EBITDA margin in every year is worth about {DV("Value of +100bp EBITDA margin", g3[2][3] - base, "rs0", "Sensitivity!G29-DCF!D59")} '
                  f'per share, 1pp of annual volume growth about {DV("Value of +1pp volume", g4[3][2] - base, "rs0", "Sensitivity!F39-DCF!D59")}, and a 1pp lower WACC '
                  f'{DV("Value of -1pp WACC", g1[0][2] - base, "rs0", "Sensitivity!F9-DCF!D59")}. Closing the {DV("Gap CMP less DCF", S["cmp"] - base, "rs0", "Summary!B8-DCF!D59")} gap to the '
                  f'share price through margin alone would need, on a linear extrapolation of the grid, about '
                  f'{DV("Extra EBITDA margin needed to reach CMP", (S["cmp"] - base) / ((g3[2][3] - base) / 0.01), "bp", "(Summary!B8-DCF!D59)/((Sensitivity!G29-DCF!D59)/1%)")} '
                  'of additional EBITDA margin in every forecast year.'),
        ]))

    # ------------------------------------------------------------------ 14 Risks
    page('Risks')
    rk = [['Risk', 'Mechanism', 'Earnings / valuation effect', 'Evidence'],
          ['Upside: faster margin recovery', 'Barley deflation, bottle returns and pricing deliver the 10-11% EBIT target by FY26-27E',
           f'Bull case {N("scn_bull", "rs0")}; +100bp EBITDA margin {DV("Risk: +100bp margin", g3[2][3] - base, "srs0", "Sensitivity!G29-DCF!D59")}/share', 'Q4 FY24 / Q1 FY25 GM +312bp / +247bp (S22, S23)'],
          ['Upside: scarcity or parent action', 'Only scaled listed beer company; Heineken owns 61.5%', 'Multiple can stay above fundamentals; any minority offer would be at a premium', 'S03; Comps (UBL vs peers)'],
          ['Downside: excise increases', 'Higher duty raises shelf price; states cap MRP or delay approvals', f'Lower volume; -1pp volume p.a. {DV("Risk: -1pp volume", g4[1][2] - base, "srs0", "Sensitivity!F37-DCF!D59")}/share', 'Karnataka AED 175%->195% (S16); West Bengal beer hike (S06)'],
          ['Downside: input-cost relapse', 'Barley, glass, soda ash or aluminium inflation; low bottle returns', f'-100bp EBITDA margin {DV("Risk: -100bp margin", g3[2][1] - base, "srs0", "Sensitivity!E29-DCF!D59")}/share', f'FY23 GM {DV("GM change FY22-23 (risk)", IS["gm"]["FY23"] - IS["gm"]["FY22"], "sbp", "IS!H15-IS!G15")} (S02)'],
          ['Downside: receivables', 'State corporations delay payment (Telangana)', f'Each 5 days of receivables ~{DV("Cash in 5 receivable days FY26E", rec5, "cr", "5/365 x IS!K8")} of cash', '~Rs900cr overdue, industry >Rs5,000cr (S06)'],
          ['Downside: share loss', 'Regional value brands, local-brewer fee advantages', 'Lower volume growth, adverse mix in mainstream', 'UB+ABI share 71.9%->67.8% in CY23 (S14); MP fee gap (S06)'],
          ['Downside: capacity and permits', 'Election restrictions, shift approvals, inter-state permits', 'Lost season volume; Q1 FY25 cost 3-4pts of growth', 'S06'],
          ['Downside: capex without volume', 'Capacity in ~10 states, fridges x3', f'+0.5pp capex/sales {DV("Risk: +0.5pp capex", g5[3][2] - base, "srs0", "Sensitivity!F48-DCF!D59")}/share', 'S06']]
    P.append(dict(name='Risks', kicker='Risks',
        headline='Regulation and input costs drive the downside; scarcity value is the main risk to our rating',
        blocks=[
            ('table', rk, [1.5, 2.0, 1.85, 1.65], 'grid'),
            ('caption', f'Valuation effects are changes to the {RS}{base:,.0f} base DCF from the model sensitivity grids (Sensitivity sheet).'),
            ('p', 'The most important risk to an Underweight on UBL is not operational. The stock has traded at more than 100x trailing earnings at every March year-end since FY21 '
                  f'(median {N("ubl_pe_med", "x0")} FY19-FY24). Plausible explanations are its scarcity as the only scaled listed brewer and the option that Heineken '
                  'eventually bids for the remaining 38.5%. We cannot forecast either, and either can keep the share price above fundamental value for a long time. Our target is a 12-month view of '
                  'value, not a prediction that the multiple compresses in that period.'),
            ('p', 'On the operating side, risks to our base case are skewed to the downside. The regulatory changes visible before the cutoff raised duty (Karnataka, West Bengal), '
                  'input-cost relief is already in our gross-margin path, and the base case assumes management\'s margin target is reached in FY28E. '
                  'Earnings upside comes mainly from a faster margin recovery.'),
            ('img', '14_tornado', 1.0, None, 'Source: model Sensitivity grids 1-5 (one driver changed at a time).'),
        ]))

    # ------------------------------------------------------------------ 15 Catalysts and monitoring
    page('Catalysts and monitoring')
    mon = [['Indicator', 'Latest (pre-cutoff)', 'Base case', 'Signal for bull case', 'Signal for bear case'],
           ['Volume growth', 'Q1 FY25 +5% (S23)', f'FY25E {N("RC.vol_g.FY25", "p1")}, FY26E {N("RC.vol_g.FY26", "p1")}', '>8% for two quarters', '<4% outside election periods'],
           ['Realisation (price + mix)', 'Q1 FY25 +4% (S23)', f'{N("RC.real_g.FY26", "p1")} p.a.', '>5% with stable volume', '<2.5%'],
           ['Premium volume growth', 'Q1 FY25 +44% (S23)', 'Mix +1-2pts/yr (implicit)', '>30% sustained', '<10%'],
           ['Gross margin', 'Q1 FY25 43.0% (standalone, S23)', f'FY25E {N("IS.gm.FY25", "p1")}', '>45% in a non-summer quarter', '<42%'],
           ['EBITDA margin (consol.)', f'LTM {N("ltm_margin", "p1")}', f'FY25E {N("IS.ebitda_m.FY25", "p1")}', 'FY25 >10.5%', 'FY25 <9%'],
           ['Input costs', 'Barley deflation; modest glass/can inflation (S06)', 'Gradual relief', 'Bottle return rates at pre-COVID', 'Glass or barley inflation >10%'],
           ['State policy', 'Karnataka levy proposal (S16)', 'No change', 'Duty cut / rationalisation', 'Further AED or fixed-price freeze'],
           ['Market share', '~48-49% after Q1 FY25 (S06)', 'Stable', 'Back above 50%', 'Below 47%'],
           ['Receivable days', f'FY24A {N("WC.rec_days.FY24", "n0")}', f'FY26E {N("WC.rec_days.FY26", "n0")}', '<36 by FY26', 'No Telangana settlement'],
           ['Capex', 'Q1 FY25 Rs47cr (S24)', f'FY26E {N("CX.capex.FY26", "cr")}', 'Capex with visible capacity adds', 'Capex >5% of sales without volume'],
           ['Free cash flow', f'FY24A {N("CF.fcf.FY24", "cr")}', f'FY25E {N("CF.fcf.FY25", "cr")}', f'>{RS}500cr in FY25', 'Negative again in FY25']]
    P.append(dict(name='Catalysts', kicker='Catalysts and monitoring framework',
        headline='What would make us change our mind: margin above 45% outside summer and cash collection',
        blocks=[
            ('img', '08b_quarterly', 1.0, None, 'Source: UBL investor presentations (S22, S23; volume, standalone); Screener.in quarterly data (S09) and model Hist_Data rows 117-125 (consolidated).'),
            ('table', mon, [1.35, 1.45, 1.2, 1.35, 1.35], 'grid'),
            ('caption', 'Thresholds are our judgement. "Latest" uses information published on or before 30-Sep-2024.'),
        ]))

    # ------------------------------------------------------------------ Appendix: statements
    page('Appendix - financial statements')
    ys = ['FY19', 'FY20', 'FY21', 'FY22', 'FY23', 'FY24', 'FY25', 'FY26', 'FY27', 'FY28', 'FY29']
    def tab(rows_spec):
        t = [[RS + 'cr'] + [D.lab(y) for y in ys]]
        for lab, key, fmt in rows_spec:
            t.append([lab] + [N(f'{key}.{y}', fmt) for y in ys])
        return t
    ist = tab([('Gross revenue', 'IS.gross', 'n0'), ('Excise duty', 'IS.excise', 'n0'), ('Net sales', 'IS.ns', 'n0'), ('Growth', 'IS.ns_g', 'p1'), ('COGS', 'IS.cogs', 'n0'),
               ('Gross profit', 'IS.gp', 'n0'), ('Gross margin', 'IS.gm', 'p1'), ('Employee costs', 'IS.emp', 'n0'), ('Other expenses', 'IS.oth', 'n0'),
               ('EBITDA', 'IS.ebitda', 'n0'), ('EBITDA margin', 'IS.ebitda_m', 'p1'), ('D&A', 'IS.da', 'n0'), ('EBIT', 'IS.ebit', 'n0'), ('Other income', 'IS.oi', 'n0'),
               ('Finance costs', 'IS.fin', 'n1'), ('Exceptional items', 'IS.exc', 'neg'), ('PBT', 'IS.pbt', 'n0'), ('Tax', 'IS.tax', 'n0'), ('Effective tax rate', 'IS.etr', 'p1'),
               ('PAT attributable', 'IS.pat', 'n0'), ('EPS (' + RS + ')', 'IS.eps', 'n2'), ('DPS (' + RS + ')', 'IS.dps', 'n1')])
    bst = tab([('PP&E incl. ROU', 'BS.ppe', 'n0'), ('CWIP', 'BS.cwip', 'n0'), ('Other non-current assets', 'BS.onca', 'n0'), ('Total non-current assets', 'BS.nca', 'n0'),
               ('Inventories', 'BS.inv', 'n0'), ('Trade receivables', 'BS.rec', 'n0'), ('Cash & equivalents', 'BS.cash', 'n0'), ('Other bank balances', 'BS.bank', 'n0'),
               ('Other current assets', 'BS.oca', 'n0'), ('Total assets', 'BS.ta', 'n0'), ('Shareholders\' equity', 'BS.eqp', 'n0'), ('NCI', 'BS.nci', 'n1'),
               ('Borrowings', 'BS.borr', 'n0'), ('Lease liabilities', 'BS.lease', 'n1'), ('Trade payables', 'BS.pay', 'n0'), ('Other current liabilities', 'BS.ocl', 'n0'),
               ('Total equity & liabilities', 'BS.tel', 'n0'), ('Net cash / (debt)', 'BS.netcash', 'neg')])
    cft = tab([('Profit before tax', 'CF.pbt', 'n0'), ('D&A', 'CF.da', 'n0'), ('Change in working capital', 'CF.wc', 'neg'), ('Taxes paid', 'CF.tax', 'neg'),
               ('Cash from operations', 'CF.cfo', 'neg'), ('Capex', 'CF.capex', 'neg'), ('Cash from investing', 'CF.cfi', 'neg'), ('Dividends paid', 'CF.div', 'neg'),
               ('Borrowings drawn/(repaid)', 'CF.borr', 'neg'), ('Cash from financing', 'CF.cff', 'neg'), ('Net change in cash', 'CF.net', 'neg'), ('Closing cash', 'CF.close', 'n0'),
               ('Free cash flow', 'CF.fcf', 'neg'), ('ROE', 'HA.roe', 'p1'), ('ROCE (pre-tax)', 'HA.roce', 'p1'), ('Receivable days', 'WC.rec_days', 'n0'), ('Capex / net sales', 'CX.capex_pct', 'p1')])
    cw = [1.55] + [0.52] * 11
    P.append(dict(name='Appendix I', kicker='Appendix: financial statements', headline='Income statement (consolidated)',
                  blocks=[('table', ist, cw, 'stmt'), ('caption', 'FY19A-FY24A reported (consolidated, restated comparatives where available); FY25E-FY29E our estimates. Source: model IS sheet; Hist_Data (S01-S05). FY21 and FY23 include exceptional items.'),
                          ('h3', 'Cash flow and returns'), ('table', cft, cw, 'stmt'),
                          ('caption', 'Historical cash flow condensed from reported statements; FY24 interest paid printed as +Rs6cr in the annual report and kept as printed. Source: model CF, Hist_Analysis, WC, Capex_DA.')]))
    page('Appendix - balance sheet')
    assum = [['Assumption', 'Value', 'Source / basis'],
             ['Valuation date / price', f'30-Sep-2024 / {N("cmp", "rs2")}', 'NSE close (S10)'], ['Shares outstanding', N('shares', 'n2') + 'mn', 'S01 SOCE'],
             ['WACC / cost of equity', f'{N("wacc", "p2")} / {N("ke", "p2")}', 'WACC sheet'], ['Terminal growth / RONIC', f'{N("g", "p1")} / {N("ronic", "p0")}', 'Drivers'],
             ['Explicit forecast', 'FY25E-FY34E, mid-year', 'DCF sheet'], ['Valuation weights', '70% DCF / 15% P/E / 15% EV/EBITDA', 'Drivers'],
             ['Rating thresholds', '+/-15% to 12-month PT', 'Drivers'], ['Model integrity', f'{N("checks", "s")} ({N("checks_n", "s")})', 'Checks sheet']]
    P.append(dict(name='Appendix II', kicker='Appendix: financial statements', headline='Balance sheet (consolidated, condensed) and key model assumptions',
                  blocks=[('table', bst, cw, 'stmt'), ('caption', 'Current maturities of long-term debt (FY19-FY20) reclassified from other financial liabilities to borrowings. Source: model BS sheet.'),
                          ('h3', 'Key valuation inputs'), ('table', assum, [2.0, 2.1, 2.0], 'grid'),
                          ('h3', 'Glossary'),
                          ('p_s', 'Net sales: revenue from operations less excise duty. EBITDA: net sales less COGS, employee and other expenses; excludes other income. '
                                  'Realisation: net sales growth not explained by volume (price, brand mix and state mix). AED: additional excise duty. RONIC: return on new invested '
                                  'capital in the terminal period. FCFF: NOPAT + D&A - capex - increase in net working capital. LTM: four quarters to June 2024. A/E: actual/estimate.')]))
    return P


def thesis_items():
    page('Investment thesis')
    return [
        (N('IS.ebitda_m.FY29', 'p1'), 'EBITDA margin FY29E', f'from {N("IS.ebitda_m.FY24", "p1")} in FY24A'),
        (N('mkt_g', 'p1'), 'Growth the price implies after FY34E', f'vs WACC {N("wacc", "p1")}'),
        (N('RC.excise_ns.FY24', 'n2') + 'x', 'Excise per rupee of net sales', 'FY24A; state-set prices'),
        (DV('FCF FY23+FY24 (graphic)', fcf_2y, 'cr', 'CF!H30+CF!I30'), 'Free cash flow FY23-24A', 'receivables +' + DV('Receivables increase (graphic)', rec_up, 'cr', 'BS!I16-BS!H16')),
    ]


def risk_rows():
    page('Catalysts and monitoring')
    return [
        ('Volume growth', f'+/-1pp p.a. = {DV("RR vol+", g4[3][2]-base, "rs0", "Sens F39-D59")} / {DV("RR vol-", g4[1][2]-base, "rs0", "Sens F37-D59")}', 'Upside if >8% for 2 quarters', 'Quarterly volume; capacity adds'),
        ('Realisation', f'+/-1pp p.a. = {DV("RR real+", g4[2][3]-base, "rs0", "Sens G38-D59")} / {DV("RR real-", g4[2][1]-base, "rs0", "Sens E38-D59")}', 'Downside if duty hikes block pricing', 'State price approvals'),
        ('EBITDA margin', f'+/-100bp = {DV("RR m+", g3[2][3]-base, "rs0", "Sens G29-D59")} / {DV("RR m-", g3[2][1]-base, "rs0", "Sens E29-D59")}', 'Upside: input deflation', 'Gross margin >45% ex-summer'),
        ('WACC', f'-1pp / +1pp = {DV("RR w-", g1[0][2]-base, "rs0", "Sens F9-D59")} / {DV("RR w+", g1[3][2]-base, "rs0", "Sens F12-D59")}', 'Neutral', 'G-sec yield, RBI policy'),
        ('Capex intensity', f'+0.5pp = {DV("RR capex", g5[3][2]-base, "rs0", "Sens F48-D59")}', 'Downside if capex runs ahead of volume', 'Capex >5% of sales'),
        ('Receivables', f'5 days = {DV("RR rec", rec5, "cr", "5/365 x IS!K8")} cash', 'Downside: Telangana', 'Receivable days <40'),
        ('Excise / regulation', 'Via volume and realisation', 'Downside: further AED hikes', 'State budgets (Feb-Mar)'),
    ]
