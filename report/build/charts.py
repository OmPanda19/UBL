"""All report visuals. Data come from data.py (model cells) or from documented pre-cutoff disclosures (source IDs noted)."""
import os, csv
os.environ.setdefault('MPLCONFIGDIR', '/tmp/mpl')
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib import font_manager as fm
from matplotlib.patches import FancyBboxPatch, Rectangle
import numpy as np
import data as D

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, '..', 'assets')
os.makedirs(OUT, exist_ok=True)
FD = os.path.join(HERE, 'fonts')
for f in os.listdir(FD):
    fm.fontManager.addfont(os.path.join(FD, f))
plt.rcParams.update({
    'font.family': 'IBM Plex Sans', 'font.size': 8, 'axes.titlesize': 9, 'axes.titleweight': 'bold',
    'axes.edgecolor': '#7F7F7F', 'axes.linewidth': 0.6, 'axes.spines.top': False, 'axes.spines.right': False,
    'xtick.color': '#404040', 'ytick.color': '#404040', 'xtick.major.width': 0.5, 'ytick.major.width': 0.5,
    'axes.titlelocation': 'left', 'axes.titlepad': 8, 'legend.frameon': False, 'legend.fontsize': 7.5,
    'svg.fonttype': 'none',
})
NAVY, BLUE, MID, LIGHT, PALE, GREY, DGREY, RED, GOLD = '#0B2545', '#1F4E8C', '#4F7CB8', '#9DB7DA', '#DCE6F2', '#A6A6A6', '#595959', '#9E2A2B', '#B08D57'
H, F = D.HIST, D.FCST
YL = [D.lab(y) for y in D.YEARS]
RS = '\u20b9'
CHARTS = []


def save(fig, name, title, source, rows=None, header=None):
    fig.savefig(os.path.join(OUT, name + '.png'), dpi=250, bbox_inches='tight', facecolor='white')
    fig.savefig(os.path.join(OUT, name + '.svg'), bbox_inches='tight', facecolor='white')
    plt.close(fig)
    if rows:
        with open(os.path.join(OUT, name + '.csv'), 'w', newline='') as fh:
            w = csv.writer(fh); w.writerow(header); w.writerows(rows)
    CHARTS.append(dict(file=name, title=title, source=source))
    return os.path.join(OUT, name + '.png')


def fshade(ax, x0, x1):
    ax.axvspan(x0, x1, color='#F2F4F7', zorder=0, lw=0)
    ax.text(x0 + 0.1, ax.get_ylim()[1], 'Forecast', va='top', ha='left', fontsize=7, color=DGREY, style='italic')


def ylab(ax, t):
    ax.set_ylabel(t, fontsize=7.5, color=DGREY)


# 1 ---------------------------------------------------------------- business model / where the rupee goes
def business_model():
    fig = plt.figure(figsize=(7.2, 3.7))
    ax = fig.add_axes([0, 0.36, 1, 0.64]); ax.axis('off'); ax.set_xlim(0, 100); ax.set_ylim(0, 40)
    steps = [('Inputs', 'Barley/malt, rice,\nreturnable glass, cans'), ('Brewing', '19 operational breweries\n+ contract brewers'),
             ('Excise & permits', 'State duty, label approval,\ninter-state transport permits'),
             ('Route to market', 'State corporations or\nlicensed distributors'), ('Retail', 'Licensed shops, on-trade;\nstate-set price in\n>60% of markets')]
    w, gap = 17.6, 2.5
    for i, (h, t) in enumerate(steps):
        x = 1 + i * (w + gap)
        col = NAVY if i in (2, 3) else BLUE
        ax.add_patch(FancyBboxPatch((x, 14), w, 20, boxstyle='round,pad=0.2,rounding_size=1.2', fc=col, ec='none'))
        ax.text(x + w / 2, 29.5, h, ha='center', va='center', color='white', fontsize=8.5, fontweight='bold')
        ax.text(x + w / 2, 21, t, ha='center', va='center', color='white', fontsize=6.6, linespacing=1.3)
        if i < 4:
            ax.annotate('', xy=(x + w + gap - 0.3, 24), xytext=(x + w + 0.3, 24), arrowprops=dict(arrowstyle='-|>', color=GREY, lw=1))
    ax.text(1, 8.5, 'Shaded navy: steps controlled or priced by state governments. 67% of UBL trade receivables were due from state corporations at 31-Mar-24.',
            fontsize=6.8, color=DGREY)
    ax.text(1, 37.5, 'From barley to bar: state governments sit in the middle of the chain', fontsize=9, fontweight='bold', color=NAVY)
    # rupee bar
    ax2 = fig.add_axes([0.02, 0.05, 0.96, 0.27])
    g = D.IS['gross']['FY24']
    parts = [('Excise duty', D.IS['excise']['FY24'], NAVY), ('COGS', D.IS['cogs']['FY24'], BLUE), ('Employee', D.IS['emp']['FY24'], MID),
             ('Other opex', D.IS['oth']['FY24'], LIGHT), ('D&A', D.IS['da']['FY24'], GREY), ('EBIT', D.IS['ebit']['FY24'], GOLD)]
    left = 0
    for nm, v, c in parts:
        ax2.barh(0, v / g, left=left, color=c, height=0.55)
        pct = v / g
        if pct > 0.08:
            ax2.text(left + pct / 2, 0, f'{nm}\n{pct:.0%}', ha='center', va='center', fontsize=6.6, color='white' if c in (NAVY, BLUE, MID) else NAVY)
        else:
            k = [p[0] for p in parts].index(nm)
            ax2.annotate(f'{nm} {pct:.1%}', xy=(left + pct / 2, -0.28), xytext=(left + pct / 2 - 0.05 * (4 - k) + 0.02, -0.75 - 0.0 * k),
                         ha='center', va='top', fontsize=6.2, color=DGREY, arrowprops=dict(arrowstyle='-', color=GREY, lw=0.5))
        left += pct
    ax2.set_xlim(0, 1); ax2.set_ylim(-1.05, 0.4); ax2.axis('off')
    ax2.set_title(f'Where each rupee of FY24A gross revenue went (gross revenue {RS}{g:,.0f} cr, consolidated)', fontsize=8.5, color=NAVY, pad=14)
    rows = [(nm, round(v, 1), round(v / g, 4)) for nm, v, c in parts]
    return save(fig, '01_business_model', 'UBL business model and FY24 revenue split', 'S01 (breweries, receivables), S04/S05 (state pricing); model IS!I8-I24', rows, ['item', 'Rs cr', 'share of gross revenue'])


# 2 ---------------------------------------------------------------- brand architecture
def brands():
    fig, ax = plt.subplots(figsize=(7.2, 3.0)); ax.axis('off'); ax.set_xlim(0, 100); ax.set_ylim(0, 44)
    tiers = [('International premium', 'Heineken Original  |  Heineken Silver  |  Amstel Bier  |  Heineken 0.0', 'Heineken licence; Silver launched Sep-22; local brewing in Karnataka approved Jun-24', NAVY, 68),
             ('Domestic premium', 'Kingfisher Ultra  |  Ultra Max  |  Ultra Witbier', 'Lead growth driver: premium volume +44% in Q1FY25, Ultra/Ultra Max >50% in season', BLUE, 80),
             ('Mainstream', 'Kingfisher Strong  |  Kingfisher Premium  |  Queenfisher', 'Kingfisher Strong >107m cases and Premium >35m cases in FY20', MID, 92),
             ('Value / regional', 'Bullet Super Strong  |  London Pilsner  |  Kalyani Black Label  |  UB Export  |  Zingaro  |  Cannon 10000', 'Segment under pressure from regional brands in 2023', LIGHT, 100)]
    for i, (t, b, n, c, w) in enumerate(tiers):
        y = 33 - i * 10.2; x = (100 - w) / 2
        ax.add_patch(Rectangle((x, y), w, 8.6, fc=c, ec='white'))
        tc = 'white' if c != LIGHT else NAVY
        ax.text(50, y + 5.7, t.upper(), ha='center', va='center', fontsize=7.4, fontweight='bold', color=tc)
        ax.text(50, y + 2.5, b, ha='center', va='center', fontsize=6.6, color=tc)
    for i, (t, b, n, c, w) in enumerate(tiers):
        pass
    ax.text(0, 43.2, 'Brand architecture: one mainstream mega-brand, premium growth from Ultra and Heineken', fontsize=9, fontweight='bold', color=NAVY)
    notes = '  '.join([])
    return save(fig, '02_brand_architecture', 'Brand architecture', 'S01 (brand list), S05 (FY20 case volumes), S02/S06 (Heineken Silver, Ultra growth); tiering is analyst classification')


# 3 ---------------------------------------------------------------- value chain + regulatory levers
def value_chain():
    fig, ax = plt.subplots(figsize=(7.2, 2.6)); ax.axis('off'); ax.set_xlim(0, 100); ax.set_ylim(0, 30)
    nodes = [('Farmers', 'Barley, rice'), ('Maltsters / glass,\ncan suppliers', 'Inputs ~57% of NS'), ('Brewers', 'UBL, AB InBev,\nCarlsberg ~85%'),
             ('Wholesale', 'State corporation or\nlicensed distributor'), ('Retail', 'Licensed outlets,\non-trade'), ('Consumer', '~2-3 litres/capita')]
    w = 14.2
    for i, (h, s) in enumerate(nodes):
        x = 1 + i * 16.5
        c = NAVY if i == 2 else ('#E6EBF2' if i not in (3, 4) else PALE)
        ax.add_patch(FancyBboxPatch((x, 13), w, 12, boxstyle='round,pad=0.2,rounding_size=1', fc=c, ec=BLUE if i in (3, 4) else 'none', lw=0.8))
        tc = 'white' if i == 2 else NAVY
        ax.text(x + w / 2, 21.5, h, ha='center', va='center', fontsize=7.4, fontweight='bold', color=tc)
        ax.text(x + w / 2, 16, s, ha='center', va='center', fontsize=6.3, color=tc)
        if i < 5:
            ax.annotate('', xy=(x + 16.4, 19), xytext=(x + w + 0.3, 19), arrowprops=dict(arrowstyle='-|>', color=GREY, lw=0.9))
    levers = [(34.0, 'Excise duty + AED (e.g. Karnataka 175%->195%)'), (50.5, 'Label registration, inter-state\npermits, production shifts'),
              (67.0, 'Retail price fixation / margins'), (83.5, 'Outlet licences, dry days')]
    for x, t in levers:
        ax.annotate(t, xy=(x, 12.6), xytext=(x, 5), ha='center', fontsize=6.0, color=RED, arrowprops=dict(arrowstyle='-', color=RED, lw=0.6))
    ax.text(1, 28.6, 'Industry value chain: the state sets tax, price and route to market downstream of the brewer', fontsize=9, fontweight='bold', color=NAVY)
    ax.text(1, 0.8, 'Red: state-level levers. Input share = FY24A COGS / net sales (model). Brewer share: S15. Per capita: S01 (~2 l), S14 (~3 l).', fontsize=6, color=DGREY)
    return save(fig, '03_value_chain', 'Industry value chain', 'S01, S04, S14, S15, S16; model Rev_Cost!I18')


# 4 ---------------------------------------------------------------- industry growth
def industry():
    fig, (a, b) = plt.subplots(1, 2, figsize=(7.2, 2.8), gridspec_kw=dict(width_ratios=[1, 1.25]))
    yrs, vol = ['2005', '2019', 'CY2023'], [100, 300, 345]
    a.bar(yrs, vol, color=[LIGHT, MID, NAVY], width=0.55)
    for x, v in zip(yrs, vol):
        a.text(x, v + 8, f'{v}', ha='center', fontsize=7.5)
    a.text(0.5, 330, '+8.1% p.a.', ha='center', fontsize=7, color=DGREY)
    a.text(1.5, 360, f'+{D.S["ind_cagr"]:.1%} p.a.', ha='center', fontsize=7, color=DGREY)
    a.set_ylim(0, 400); ylab(a, 'Million cases'); a.set_title('Indian beer volume (million cases)')
    a.text(-0.4, -75, '2019 shown as ">300m" by UBL; CAGR therefore an upper bound.', fontsize=6, color=DGREY)
    # share
    cats = ['UB + AB InBev\nshare CY22', 'UB + AB InBev\nshare CY23', 'Premium share\nof volume CY23', 'Top-3 brewers\nshare 2024']
    vals = [71.9, 67.8, 15, 85]
    cols = [MID, NAVY, GOLD, BLUE]
    b.barh(cats[::-1], vals[::-1], color=cols[::-1], height=0.55)
    for i, v in enumerate(vals[::-1]):
        b.text(v + 1, i, ('<' if v == 15 else '~' if v == 85 else '') + f'{v:g}%', va='center', fontsize=7.5)
    b.set_xlim(0, 100); b.set_title('Concentrated, but leaders losing value-segment share')
    b.tick_params(axis='y', labelsize=7)
    fig.tight_layout()
    rows = list(zip(yrs, vol)) + list(zip([c.replace('\n', ' ') for c in cats], vals))
    return save(fig, '04_industry', 'Industry volume and structure', 'S05 (2005, 2019), S14 (IWSR CY2023 volume, shares, premium), S15 (top-3 share)', rows, ['item', 'value'])


# 5 ---------------------------------------------------------------- revenue decomposition
def revenue_decomp():
    fig, (a, b) = plt.subplots(1, 2, figsize=(7.2, 2.9), gridspec_kw=dict(width_ratios=[1, 1.3]))
    # disclosed bridges (standalone, company decks)
    per = ['FY24A', 'Q4FY24', 'Q1FY25']
    vol, price, mix = [2, 11, 5], [5, 5, 4], [2, 4, 0]
    x = np.arange(3)
    a.bar(x, vol, color=NAVY, width=0.55, label='Volume')
    a.bar(x, price, bottom=vol, color=MID, width=0.55, label='Price (Q1FY25: price & mix)')
    a.bar(x, mix, bottom=np.add(vol, price), color=LIGHT, width=0.55, label='Mix')
    rep_tot = [8, 21, 9]   # company-reported net sales growth (components rounded)
    for i in range(3):
        tot = vol[i] + price[i] + mix[i]
        a.text(i, tot + 0.4, f'+{rep_tot[i]}%', ha='center', fontsize=7.5, fontweight='bold')
    a.set_xticks(x, per); a.set_ylim(0, 24); ylab(a, 'Net sales growth contribution, pp')
    a.set_title('Company-disclosed net sales bridge'); a.legend(loc='upper center', bbox_to_anchor=(0.5, -0.12), ncol=2, fontsize=6)
    # model history + forecast
    ys = ['FY21', 'FY22', 'FY23', 'FY24', 'FY25', 'FY26', 'FY27', 'FY28', 'FY29']
    xs = np.arange(len(ys))
    for i, y in enumerate(ys):
        ns = D.IS['ns_g'][y]; v = D.RC['vol_g'][y]
        if isinstance(v, (int, float)):
            r = ns - v
            if v >= 0:
                b.bar(i, v, color=NAVY, width=0.6)
                b.bar(i, r, bottom=v if r >= 0 else 0, color=MID, width=0.6)
            else:
                b.bar(i, v, color=NAVY, width=0.6); b.bar(i, r, color=MID, width=0.6)
        else:
            b.bar(i, ns, color='white', edgecolor=GREY, hatch='///', width=0.6)
        b.text(i, ns + 0.02 if ns >= 0 else ns - 0.07, f'{ns:.0%}' if ns >= 0 else f'({-ns:.0%})', ha='center', fontsize=6.5)
    b.axhline(0, color=GREY, lw=0.5)
    b.set_xticks(xs, [D.lab(y) for y in ys], fontsize=6.5)
    b.yaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1.0, decimals=0))
    b.set_ylim(-0.5, 0.48)
    b.set_title('Net sales growth: volume vs realisation (consolidated)')
    b.axvspan(3.5, 8.5, color='#F2F4F7', zorder=0)
    b.text(3.6, 0.45, 'Forecast', fontsize=6.5, color=DGREY, style='italic')
    from matplotlib.patches import Patch
    b.legend(handles=[Patch(fc=NAVY, label='Volume'), Patch(fc=MID, label='Realisation + interaction'), Patch(fc='white', ec=GREY, hatch='///', label='Volume not disclosed')], loc='lower right', fontsize=6)
    fig.tight_layout()
    rows = [(p, v, pr, m) for p, v, pr, m in zip(per, vol, price, mix)] + [(D.lab(y), D.IS['ns_g'][y], D.RC['vol_g'][y], '') for y in ys]
    return save(fig, '05_revenue_decomposition', 'Revenue growth decomposition', 'S22/S23 investor presentations (standalone bridges); model IS row 11, Rev_Cost row 8', rows, ['period', 'volume/NS growth', 'price/vol growth', 'mix'])


# 6 ---------------------------------------------------------------- margins
def margins():
    fig, ax = plt.subplots(figsize=(7.2, 2.9))
    x = np.arange(16)
    for k, lab, c, ls in [('gm', 'Gross margin', NAVY, '-'), ('ebitda_m', 'EBITDA margin', MID, '-'), ('ebit_m', 'EBIT margin', GOLD, '-')]:
        v = [D.IS[k][y] for y in D.YEARS]
        ax.plot(x[:6], v[:6], color=c, lw=1.8, marker='o', ms=3, label=lab)
        ax.plot(x[5:], v[5:], color=c, lw=1.6, ls='--')
        ax.text(15.2, v[-1] + (0.012 if k == 'ebitda_m' else (-0.012 if k == 'ebit_m' else 0)), f'{v[-1]:.1%}', va='center', fontsize=7, color=c)
        ax.text(5, v[5] + (0.018 if k != 'ebit_m' else -0.035), f'{v[5]:.1%}', ha='center', fontsize=6.8, color=c)
        ax.text(0.15, v[0] + (0.02 if k != 'ebit_m' else -0.035), f'{v[0]:.1%}', ha='left', fontsize=6.8, color=c)
    ax.add_patch(Rectangle((6.6, 0.10), 2.0, 0.01, color=RED, alpha=0.35, lw=0))
    ax.annotate('Management target: 10-11% EBIT margin\nin 2-3 years (26-Jul-24)', xy=(7.6, 0.112), xytext=(8.6, 0.25), fontsize=6.3, color=RED,
                arrowprops=dict(arrowstyle='-', color=RED, lw=0.6))
    ax.set_xticks(x, YL, fontsize=6.5); ax.set_xlim(-0.5, 16.2); ax.set_ylim(0, 0.62)
    ax.yaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1.0, decimals=0)); ylab(ax, '% of net sales')
    ax.set_title(f'Gross margin fell {(D.IS["gm"]["FY19"]-D.IS["gm"]["FY24"])*1e4:,.0f}bp in five years; base case recovers about a third of it')
    fshade(ax, 5.5, 15.6); ax.legend(loc='upper right', ncol=3)
    rows = [(D.lab(y), D.IS['gm'][y], D.IS['ebitda_m'][y], D.IS['ebit_m'][y]) for y in D.YEARS]
    return save(fig, '06_margins', 'Margin development FY19A-FY34E', 'Model IS rows 15, 21, 25; target S06', rows, ['year', 'gross margin', 'EBITDA margin', 'EBIT margin'])


# 7 ---------------------------------------------------------------- historical dashboard
def dashboard():
    fig, axs = plt.subplots(2, 3, figsize=(7.2, 4.0))
    x = np.arange(6); xl = [D.lab(y) for y in H]
    def bars(ax, vals, title, fmt='{:,.0f}', col=NAVY, neg=RED):
        cs = [col if v >= 0 else neg for v in vals]
        ax.bar(x, vals, color=cs, width=0.6)
        for i, v in enumerate(vals):
            rng = max(vals) - min(min(vals), 0)
            ax.text(i, v + rng * 0.03 if v >= 0 else v - rng * 0.03, fmt.format(v) if v >= 0 else '(' + fmt.format(-v) + ')', ha='center', fontsize=6, va='bottom' if v >= 0 else 'top')
        lo = min(min(vals), 0); ax.set_ylim(lo * 1.35 if lo < 0 else 0, max(vals) * 1.15)
        ax.set_xticks(x, xl, fontsize=6); ax.set_title(title, fontsize=7.8); ax.tick_params(axis='y', labelsize=6)
        ax.axhline(0, color=GREY, lw=0.5)
    bars(axs[0, 0], [D.IS['ns'][y] for y in H], f'Net sales ({RS} cr)')
    bars(axs[0, 1], [D.IS['ebitda'][y] for y in H], f'EBITDA ({RS} cr)', col=BLUE)
    bars(axs[0, 2], [D.IS['eps'][y] for y in H], f'EPS ({RS})', fmt='{:.1f}', col=MID)
    bars(axs[1, 0], [D.CF['cfo'][y] for y in H], f'Operating cash flow ({RS} cr)', col=BLUE)
    bars(axs[1, 1], [D.CF['fcf'][y] for y in H], f'Free cash flow ({RS} cr)', col=NAVY)
    ax = axs[1, 2]
    ax.plot(x[1:], [D.HA['roce'][y] for y in H[1:]], color=NAVY, marker='o', ms=3, label='ROCE (pre-tax)')
    ax.plot(x[1:], [D.HA['roe'][y] for y in H[1:]], color=GOLD, marker='o', ms=3, label='ROE')
    ax.plot(x[1:], [D.WC['rec_days'][y] / 100 for y in H[1:]], color=MID, ls=':', marker='s', ms=2.5, label='Receivable days /100')
    ax.set_xticks(x, xl, fontsize=6); ax.yaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1.0, decimals=0))
    ax.set_title('Returns and receivables', fontsize=7.8); ax.legend(fontsize=5.5, loc='upper right'); ax.tick_params(axis='y', labelsize=6); ax.set_ylim(0, 0.55)
    fig.suptitle('FY19A-FY24A: flat earnings power, falling cash conversion', x=0.01, ha='left', fontsize=9, fontweight='bold', color=NAVY)
    fig.tight_layout()
    rows = [(D.lab(y), D.IS['ns'][y], D.IS['ebitda'][y], D.IS['eps'][y], D.CF['cfo'][y], D.CF['fcf'][y], D.HA['roce'][y], D.HA['roe'][y], D.WC['rec_days'][y]) for y in H]
    return save(fig, '07_dashboard', 'Historical financial dashboard', 'Model IS, CF, Hist_Analysis, WC (consolidated)', rows, ['year', 'net sales', 'EBITDA', 'EPS', 'CFO', 'FCF', 'ROCE', 'ROE', 'receivable days'])


# 8 ---------------------------------------------------------------- forecast
def forecast():
    fig, ax = plt.subplots(figsize=(7.2, 2.8))
    ys = D.YEARS[3:11]; x = np.arange(len(ys))
    ns = [D.IS['ns'][y] for y in ys]; eb = [D.IS['ebitda'][y] for y in ys]
    ax.bar(x - 0.2, ns, width=0.38, color=[LIGHT if y in H else NAVY for y in ys], label=f'Net sales ({RS} cr, lhs)')
    ax.bar(x + 0.2, eb, width=0.38, color=[GREY if y in H else GOLD for y in ys], label=f'EBITDA ({RS} cr, lhs)')
    for i, (a, b) in enumerate(zip(ns, eb)):
        ax.text(i - 0.2, a + 150, f'{a:,.0f}', ha='center', fontsize=5.8, rotation=90, va='bottom')
        ax.text(i + 0.2, b + 150, f'{b:,.0f}', ha='center', fontsize=5.8, rotation=90, va='bottom')
    ax.set_ylim(0, 25000); ylab(ax, f'{RS} cr')
    a2 = ax.twinx(); a2.spines['right'].set_visible(True)
    eps = [D.IS['eps'][y] for y in ys]
    a2.plot(x, eps, color=RED, marker='o', ms=3.5, lw=1.5, label=f'EPS ({RS}, rhs)')
    for i, v in enumerate(eps):
        a2.text(i, v + 2.2, f'{v:.1f}', ha='center', fontsize=6.5, color=RED)
    a2.set_ylim(-45, 52); a2.set_yticks([0, 10, 20, 30, 40, 50]); a2.tick_params(labelsize=6.5)
    ax.set_xticks(x, [D.lab(y) for y in ys]); ax.axvspan(2.5, 7.6, color='#F2F4F7', zorder=0)
    ax.set_title(f'Base case: net sales +{(D.IS["ns"]["FY29"]/D.IS["ns"]["FY24"])**0.2-1:.1%} p.a. FY24-29E; EPS x{D.IS["eps"]["FY29"]/D.IS["eps"]["FY24"]:.1f} on margin recovery')
    h1, l1 = ax.get_legend_handles_labels(); h2, l2 = a2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc='upper left', ncol=3)
    rows = [(D.lab(y), D.IS['ns'][y], D.IS['ebitda'][y], D.IS['eps'][y]) for y in ys]
    return save(fig, '08_forecast', 'Revenue and earnings forecast', 'Model IS rows 10, 20, 40', rows, ['year', 'net sales', 'EBITDA', 'EPS'])


# 8b --------------------------------------------------------------- quarterly momentum
def quarterly():
    fig, (a, b) = plt.subplots(1, 2, figsize=(7.2, 2.5))
    q = ['Q1FY24', 'Q2FY24', 'Q3FY24', 'Q4FY24', 'Q1FY25']
    vol = [-12, 7, 8, 11, 5]; prem = [-21, 10, 14, 21, 44]
    x = np.arange(5)
    a.bar(x - 0.2, vol, 0.38, color=NAVY, label='Total volume'); a.bar(x + 0.2, prem, 0.38, color=GOLD, label='Premium volume')
    for i in range(5):
        a.text(i - 0.2, vol[i] + (1 if vol[i] >= 0 else -4), f'{vol[i]:+d}%', ha='center', fontsize=6)
        a.text(i + 0.2, prem[i] + (1 if prem[i] >= 0 else -4), f'{prem[i]:+d}%', ha='center', fontsize=6)
    a.axhline(0, color=GREY, lw=0.5); a.set_xticks(x, q, fontsize=6.5); a.set_title('Volume growth YoY (standalone)'); a.legend(fontsize=6, loc='upper left'); a.set_ylim(-28, 55)
    qs = ['Q1FY24*', 'Q2FY24', 'Q3FY24', 'Q4FY24', 'Q1FY25']
    vv = D._wv['Hist_Data']
    nsv = [vv['I117'].value, vv['D117'].value, vv['E117'].value, vv['F117'].value, vv['G117'].value]
    mg = [vv['I125'].value, vv['D125'].value, vv['E125'].value, vv['F125'].value, vv['G125'].value]
    b.bar(x, nsv, color=[LIGHT, LIGHT, LIGHT, LIGHT, NAVY], width=0.55)
    for i, v in enumerate(nsv):
        b.text(i, v + 30, f'{v:,.0f}', ha='center', fontsize=6.3)
    b.set_ylim(0, 4200); b.set_xticks(x, qs, fontsize=6.5); b.set_title(f'Net sales ({RS} cr) and EBITDA margin (consol.)')
    b2 = b.twinx(); b2.spines['right'].set_visible(True); b2.plot(x, mg, color=RED, marker='o', ms=3)
    for i, v in enumerate(mg):
        b2.text(i, v + 0.006, f'{v:.1%}', ha='center', fontsize=6.3, color=RED)
    b2.set_ylim(-0.12, 0.15); b2.set_yticks([0, 0.05, 0.10, 0.15]); b2.yaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1.0, decimals=0)); b2.tick_params(labelsize=6)
    fig.tight_layout()
    fig.text(0.01, -0.03, '*Q1FY24 derived as FY24A less Q2-Q4FY24. Q1 is the seasonal peak; margins are not comparable across quarters.', fontsize=6, color=DGREY)
    rows = list(zip(q, vol, prem, nsv, mg))
    return save(fig, '08b_quarterly', 'Quarterly momentum', 'S22/S23 decks (volume, standalone); S09 / model Hist_Data rows 117, 125', rows, ['quarter', 'volume %', 'premium volume %', 'net sales', 'EBITDA margin'])


# 9 ---------------------------------------------------------------- peers
def peers():
    P = D.PEERS
    names = ['UBL', 'United Spirits', 'Radico Khaitan', 'Som Distilleries', 'Tilaknagar']
    fig, axs = plt.subplots(1, 4, figsize=(7.2, 2.5), sharey=True)
    mets = [('m', 'LTM EBITDA margin', True), ('roe', 'ROE (LTM PAT / Mar-24 equity)', True), ('pe', 'P/E LTM (x)', False), ('eveb', 'EV/EBITDA LTM (x)', False)]
    y = np.arange(5)[::-1]
    for ax, (k, t, pct) in zip(axs, mets):
        v = [p[k] for p in P]
        ax.barh(y, v, color=[RED if i == 0 else MID for i in range(5)], height=0.6)
        for yy, vv in zip(y, v):
            ax.text(vv, yy, (f' {vv:.0%}' if pct else f' {vv:.0f}x'), va='center', fontsize=6.3)
        med = {'pe': D.S['pe_med'], 'eveb': D.S['ev_med']}.get(k)
        if med:
            ax.axvline(med, color=NAVY, lw=0.8, ls='--'); ax.text(med, 4.55, f'median {med:.0f}x', fontsize=5.8, color=NAVY, ha='center')
        ax.set_title(t, fontsize=7.2); ax.tick_params(labelsize=6); ax.set_xlim(0, max(v) * 1.35)
        if pct: ax.xaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1.0, decimals=0))
    axs[0].set_yticks(y, names, fontsize=6.8)
    fig.suptitle('UBL earns the lowest margin in the peer set but trades at the highest multiples', x=0.01, ha='left', fontsize=9, fontweight='bold', color=NAVY)
    fig.tight_layout()
    rows = [(n, p['m'], p['roe'], p['pe'], p['eveb']) for n, p in zip(names, P)]
    return save(fig, '09_peers', 'Peer benchmarking', 'Model Comps rows 7, 9-13 (S17-S19)', rows, ['company', 'EBITDA margin', 'ROE', 'P/E', 'EV/EBITDA'])


# 10 --------------------------------------------------------------- DCF bridge
def waterfall(ax, steps, fmt='{:,.0f}', total_idx=()):
    run = 0
    for i, (lab, v, kind) in enumerate(steps):
        if kind == 'total':
            ax.bar(i, v, color=NAVY, width=0.6); run = v; top = v
        else:
            bottom = run if v >= 0 else run + v
            ax.bar(i, abs(v), bottom=bottom, color=MID if v >= 0 else RED, width=0.6); run += v; top = max(run, run - v)
        ax.text(i, top * 1.01 + 50, fmt.format(v), ha='center', fontsize=6.6)
    ax.set_xticks(range(len(steps)), [s[0] for s in steps], fontsize=6.4)


def _wf(ax, steps, top_pad):
    run = 0
    for i, (lab, v, kind) in enumerate(steps):
        if kind == 'total':
            ax.bar(i, v, color=NAVY, width=0.58); run = v; top = v
        else:
            bottom = run if v >= 0 else run + v
            ax.bar(i, abs(v), bottom=bottom, color=MID if v >= 0 else RED, width=0.58)
            if i + 1 < len(steps):
                pass
            run += v; top = max(run, run - v)
        ax.text(i, top + top_pad, f'{v:,.0f}' if v >= 0 else f'({-v:,.0f})', ha='center', fontsize=7)
    ax.set_xticks(range(len(steps)), [s[0] for s in steps], fontsize=6.8)


def dcf_bridge():
    S = D.S
    fig, a = plt.subplots(figsize=(7.2, 2.5))
    st = [('PV of FCFF\nFY25-34E', S['sum_pv'], 'step'), ('PV of terminal\nvalue', S['pv_tv'], 'step'), ('Enterprise\nvalue (Mar-24)', S['ev'], 'total'),
          ('Net cash, inv.\nless NCI', S['bridge'], 'step'), ('Equity value\nMar-24', S['eq_mar'], 'total'), ('Roll-forward\nat Ke to Sep-24', S['eq_roll'] - S['eq_mar'], 'step'),
          ('FY24 dividend\npaid Aug-24', S['div_aug'], 'step'), ('Equity value\nSep-24', S['eq_sep'], 'total')]
    _wf(a, st, 300); a.set_ylim(0, 21500); ylab(a, f'{RS} cr')
    a.set_title(f'DCF bridge: equity value {RS}{S["eq_sep"]:,.0f}cr = {RS}{S["dcf_fv"]:,.0f} per share on {S["shares"]:.1f}mn shares; terminal value {S["tv_share"]:.0%} of EV')
    rows = [(s[0].replace('\n', ' '), s[1]) for s in st]
    return save(fig, '10_dcf_bridge', 'DCF valuation bridge', 'Model DCF!D42-D58', rows, ['step', 'Rs cr'])


def pt_bridge():
    S = D.S
    fig, b = plt.subplots(figsize=(7.2, 2.4))
    st2 = [('DCF x 70%', S['c_dcf'], 'step'), ('P/E x 15%', S['c_pe'], 'step'), ('EV/EBITDA x 15%', S['c_ev'], 'step'), ('Blended FV\n30-Sep-24', S['blend'], 'total'),
           ('12m cost of\nequity', S['pt_raw'] - S['blend'] + D.IS['dps']['FY25'], 'step'), ('Less FY25E\nDPS', -D.IS['dps']['FY25'], 'step'), ('12-month PT\n(unrounded)', S['pt_raw'], 'total')]
    _wf(b, st2, 30)
    b.axhline(S['cmp'], color=RED, lw=0.8, ls='--'); b.text(6.4, S['cmp'] + 40, f'Share price {RS}{S["cmp"]:,.0f}', ha='right', fontsize=6.8, color=RED)
    b.set_ylim(0, 2500); ylab(b, f'{RS} per share')
    b.set_title(f'Price target bridge: blended fair value {RS}{S["blend"]:,.0f}, 12-month PT {RS}{S["pt"]:,.0f} (rounded)')
    rows = [(s[0].replace('\n', ' '), s[1]) for s in st2]
    return save(fig, '10b_pt_bridge', 'Price target bridge', 'Model Summary!B17-B21, IS!J43', rows, ['step', 'Rs per share'])


def excise_chart():
    fig, ax = plt.subplots(figsize=(7.2, 2.3))
    x = np.arange(6); xl = [D.lab(y) for y in H]
    ex = [D.RC['excise_ns'][y] for y in H]; gm = [D.IS['gm'][y] for y in H]
    ax.bar(x, ex, color=NAVY, width=0.55, label='Excise duty per rupee of net sales (x, lhs)')
    for i, v in enumerate(ex):
        ax.text(i, v + 0.02, f'{v:.2f}x', ha='center', fontsize=6.8)
    ax.set_ylim(0, 1.7); ax.set_xticks(x, xl)
    a2 = ax.twinx(); a2.spines['right'].set_visible(True)
    a2.plot(x, gm, color=GOLD, marker='o', ms=3.5, lw=1.6, label='Gross margin (rhs)')
    for i, v in enumerate(gm):
        a2.text(i, v + 0.012, f'{v:.1%}', ha='center', fontsize=6.6, color=GOLD)
    a2.set_ylim(0.2, 0.6); a2.yaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1.0, decimals=0)); a2.tick_params(labelsize=6.5)
    h1, l1 = ax.get_legend_handles_labels(); h2, l2 = a2.get_legend_handles_labels(); ax.legend(h1 + h2, l1 + l2, loc='upper left', ncol=2)
    ax.set_title('Duty burden rose while gross margin fell: excise per rupee of net sales vs gross margin (FY19A-FY24A)')
    rows = [(l, e, g) for l, e, g in zip(xl, ex, gm)]
    return save(fig, '04b_excise', 'Excise burden vs gross margin', 'Model Rev_Cost row 16, IS row 15', rows, ['year', 'excise / net sales', 'gross margin'])


def tornado():
    base = D.S['dcf_fv']; g1, g2, g3, g4, g5 = D.G1['vals'], D.G2['vals'], D.G3['vals'], D.G4['vals'], D.G5['vals']
    items = [('EBITDA margin +/-100bp every year', g3[2][1], g3[2][3]), ('WACC +1pp / -1pp', g1[3][2], g1[0][2]),
             ('Terminal growth -1pp / +1pp', g1[2][0], g1[2][4]), ('Volume growth -1pp / +1pp p.a.', g4[1][2], g4[3][2]),
             ('Realisation growth -1pp / +1pp p.a.', g4[2][1], g4[2][3]), ('Terminal RONIC 15% / 25%', g2[2][0], g2[2][3]),
             ('Capex/sales +0.5pp / -0.5pp', g5[3][2], g5[1][2])]
    items.sort(key=lambda t: t[2] - t[1])
    fig, ax = plt.subplots(figsize=(7.2, 2.6))
    y = np.arange(len(items))
    for yy, (n, lo, hi) in zip(y, items):
        ax.barh(yy, lo - base, left=base, color=RED, height=0.55); ax.barh(yy, hi - base, left=base, color=MID, height=0.55)
        ax.text(lo - 8, yy, f'{lo:,.0f}', ha='right', va='center', fontsize=6.6); ax.text(hi + 8, yy, f'{hi:,.0f}', va='center', fontsize=6.6)
    ax.axvline(base, color=NAVY, lw=1); ax.text(base + 6, -0.75, f'Base {RS}{base:,.0f}', ha='center', fontsize=6.8, color=NAVY)
    ax.set_yticks(y, [t[0] for t in items], fontsize=6.8); ax.set_xlim(380, 1000)
    ax.set_xlabel(f'DCF value, {RS} per share (share price {RS}{D.S["cmp"]:,.0f} is off the scale)', fontsize=7)
    ax.set_title('What moves the valuation: one-at-a-time sensitivities around the base-case DCF')
    rows = [(n, lo, hi) for n, lo, hi in items]
    return save(fig, '14_tornado', 'Valuation sensitivity tornado (risk framework)', 'Model Sensitivity grids 1-5', rows, ['driver', 'downside value', 'upside value'])


# 11 --------------------------------------------------------------- heatmap
def heatmap():
    G = D.G1
    fig, ax = plt.subplots(figsize=(4.2, 2.6))
    v = np.array(G['vals'])
    im = ax.imshow(v, cmap=matplotlib.colors.LinearSegmentedColormap.from_list('n', ['#FFFFFF', '#9DB7DA', '#0B2545']), aspect='auto')
    for i in range(5):
        for j in range(5):
            ax.text(j, i, f'{v[i, j]:,.0f}', ha='center', va='center', fontsize=7.5, color='white' if v[i, j] > 850 else NAVY,
                    fontweight='bold' if (i, j) == (2, 2) else 'normal')
    ax.add_patch(Rectangle((1.5, 1.5), 1, 1, fill=False, ec=RED, lw=1.4))
    ax.set_xticks(range(5), [f'{c:.1%}' for c in G['cols']]); ax.set_yticks(range(5), [f'{r:.2%}' for r in G['rows']])
    ax.set_xlabel('Terminal growth', fontsize=7.5); ax.set_ylabel('WACC', fontsize=7.5)
    ax.spines[:].set_visible(False); ax.tick_params(length=0)
    ax.set_title(f'DCF value ({RS}/share): WACC vs terminal growth', fontsize=8.5)
    fig.text(0.02, -0.08, f'Every cell is below the {RS}{D.S["cmp"]:,.0f} share price. Red box = base case.', fontsize=6.3, color=DGREY)
    rows = [[f'{r:.4f}'] + [round(x, 1) for x in row] for r, row in zip(G['rows'], G['vals'])]
    return save(fig, '11_heatmap', 'WACC vs terminal growth sensitivity', 'Model Sensitivity!D9:H13', rows, ['WACC'] + [f'g={c:.3f}' for c in G['cols']])


# 12 --------------------------------------------------------------- scenarios + football field
def scenarios():
    S = D.S
    fig, (a, b) = plt.subplots(1, 2, figsize=(7.2, 2.9), gridspec_kw=dict(width_ratios=[0.8, 1.3]))
    nm = ['Bear', 'Base', 'Bull']; vals = [S['scn_bear'], S['scn_base'], S['scn_bull']]
    a.bar(nm, vals, color=[GREY, NAVY, MID], width=0.55)
    for i, v in enumerate(vals):
        a.text(i, v + 40, f'{RS}{v:,.0f}\n({v / S["cmp"] - 1:+.0%})', ha='center', fontsize=7)
    a.axhline(S['cmp'], color=RED, ls='--', lw=0.8); a.text(2.4, S['cmp'] + 40, f'CMP {RS}{S["cmp"]:,.0f}', ha='right', fontsize=6.5, color=RED)
    a.set_ylim(0, 2500); a.set_title('DCF value by scenario'); ylab(a, f'{RS} per share')
    ff = [('DCF bear-bull', S['ff_scn_lo'], S['ff_scn_hi']), ('DCF WACC/g grid', S['ff_wg_lo'], S['ff_wg_hi']), ('DCF growth/margin grid', S['ff_gm_lo'], S['ff_gm_hi']),
          ('P/E peer range (LTM)', S['ff_pe_lo'], S['ff_pe_hi']), ('EV/EBITDA peer range (LTM)', S['ff_ev_lo'], S['ff_ev_hi']), ('52-week trading range', S['ff_52_lo'], S['ff_52_hi'])]
    y = np.arange(len(ff))[::-1]
    for yy, (n, lo, hi) in zip(y, ff):
        b.barh(yy, hi - lo, left=lo, color=GREY if '52' in n else MID, height=0.5)
        b.text(lo - 30, yy, f'{lo:,.0f}', ha='right', va='center', fontsize=6.3); b.text(hi + 30, yy, f'{hi:,.0f}', va='center', fontsize=6.3)
    b.axvline(S['cmp'], color=RED, ls='--', lw=0.8); b.axvline(S['pt_raw'], color=NAVY, lw=1)
    b.text(S['cmp'], 5.55, 'CMP', color=RED, fontsize=6.5, ha='center'); b.text(S['pt_raw'], 5.55, 'PT', color=NAVY, fontsize=6.5, ha='center')
    b.set_yticks(y, [f[0] for f in ff], fontsize=6.6); b.set_xlim(0, 2600); b.set_title(f'Valuation range ({RS}/share)')
    fig.tight_layout()
    rows = [(n, v) for n, v in zip(nm, vals)] + [(n, lo, hi) for n, lo, hi in ff]
    return save(fig, '12_scenarios', 'Scenario values and football field', 'Model Scenarios!B35:D35; Summary!B26:C31', rows, ['item', 'low/value', 'high'])


# 13 --------------------------------------------------------------- thesis graphic
def thesis_graphic(items):
    fig, axs = plt.subplots(1, 4, figsize=(7.2, 1.75))
    for ax, (num, head, sub) in zip(axs, items):
        ax.axis('off'); ax.set_xlim(0, 1); ax.set_ylim(0, 1)
        ax.add_patch(FancyBboxPatch((0.02, 0.02), 0.96, 0.96, boxstyle='round,pad=0,rounding_size=0.05', fc=PALE, ec='none'))
        ax.add_patch(Rectangle((0.02, 0.9), 0.96, 0.08, fc=NAVY, ec='none'))
        ax.text(0.5, 0.62, num, ha='center', va='center', fontsize=16, fontweight='bold', color=NAVY)
        ax.text(0.5, 0.36, head, ha='center', va='center', fontsize=7.2, fontweight='bold', color=NAVY, wrap=True)
        ax.text(0.5, 0.14, sub, ha='center', va='center', fontsize=6.0, color=DGREY)
    fig.subplots_adjust(wspace=0.08, left=0.01, right=0.99, top=0.98, bottom=0.02)
    return save(fig, '13_thesis', 'Investment thesis summary', 'Model (see reconciliation)')


# 14 --------------------------------------------------------------- risk/catalyst framework
def risk_framework(rows):
    fig, ax = plt.subplots(figsize=(7.2, 2.9)); ax.axis('off'); ax.set_xlim(0, 100); ax.set_ylim(0, len(rows) + 1.4)
    heads = [('Driver', 2), ('Model sensitivity (base)', 30), ('Direction vs our base case', 58), ('What to watch (indicator, threshold)', 74)]
    n = len(rows)
    for t, x in heads:
        ax.text(x, n + 0.8, t, fontsize=7, fontweight='bold', color='white', va='center')
    ax.add_patch(Rectangle((0, n + 0.35), 100, 0.9, fc=NAVY, ec='none'))
    for t, x in heads:
        ax.text(x, n + 0.8, t, fontsize=7, fontweight='bold', color='white', va='center')
    for i, (d, s, dirn, w) in enumerate(rows):
        yy = n - i - 0.2
        if i % 2 == 0:
            ax.add_patch(Rectangle((0, yy - 0.45), 100, 0.9, fc='#F2F4F7', ec='none'))
        col = RED if dirn.startswith('Downside') else (MID if dirn.startswith('Upside') else DGREY)
        ax.text(2, yy, d, fontsize=6.6, va='center', fontweight='bold', color=NAVY)
        ax.text(30, yy, s, fontsize=6.4, va='center')
        ax.text(58, yy, dirn, fontsize=6.4, va='center', color=col)
        ax.text(74, yy, w, fontsize=6.2, va='center')
    return save(fig, '14_risk_framework', 'Risk and catalyst framework', 'Model Sensitivity sheet; S06, S14, S16')


def build_all(thesis_items, risk_rows):
    business_model(); brands(); value_chain(); industry(); revenue_decomp(); margins(); dashboard(); forecast(); quarterly()
    peers(); dcf_bridge(); pt_bridge(); excise_chart(); tornado(); heatmap(); scenarios(); thesis_graphic(thesis_items)
    return CHARTS
