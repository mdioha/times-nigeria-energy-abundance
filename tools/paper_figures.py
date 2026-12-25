#!/usr/bin/env python3
"""Figures of the abundance paper and its supplementary material, drawn from results/TIMES-Nigeria_Abundance_Results.xlsx,
demand/TIMES-Nigeria_Abundance_Benchmarks.xlsx and data/owid_2024_selected.csv.

    python paper_figures.py [<output folder>]          (default: figures/)

Figure 2 of the paper (the reference energy system) is the drawing of the model documentation, figures/fig1_res.png,
and is not made here.
"""
import os, sys
import numpy as np, pandas as pd, openpyxl
import matplotlib
import matplotlib.font_manager
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.patches import Patch
from matplotlib.lines import Line2D

HERE = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.dirname(HERE)
RES = os.path.join(ROOT, 'results', 'TIMES-Nigeria_Abundance_Results.xlsx')
BEN = os.path.join(ROOT, 'demand', 'TIMES-Nigeria_Abundance_Benchmarks.xlsx')
OWID = os.path.join(ROOT, 'data', 'owid_2024_selected.csv')
YEARS = [2025, 2030, 2035, 2040, 2045, 2050, 2055, 2060, 2065, 2070]
CASES = ['Reference', 'Approaching abundance', 'Full abundance', 'Gas-led', 'Net zero 2060']
CCOL = dict(zip(CASES, ['#6B6B6B', '#17A589', '#1F4E79', '#D35400', '#7D3C98']))
CMARK = dict(zip(CASES, ['o', 's', 'D', '^', 'v']))
W = 6.3                                                                 # figure width, inches (page text width)
FONT = 'Arial' if any(f.name == 'Arial' for f in matplotlib.font_manager.fontManager.ttflist) else 'Liberation Sans'   # Liberation Sans: Arial's metrics
plt.rcParams.update({'font.family': FONT, 'font.size': 8, 'axes.titlesize': 9, 'axes.labelsize': 9, 'xtick.labelsize': 8,
                     'ytick.labelsize': 8, 'legend.fontsize': 8, 'legend.frameon': False, 'axes.spines.top': False, 'axes.spines.right': False,
                     'savefig.dpi': 400, 'savefig.bbox': 'standard', 'hatch.linewidth': 0.6})


def load():
    """Tables of the results workbook: {sheet: {(case, item): [10 values]}}; the case comes from each block's header row."""
    wb = openpyxl.load_workbook(RES, read_only=True, data_only=True); T = {}
    for ws in wb.worksheets:
        d, case = {}, None
        for r in ws.iter_rows(values_only=True):
            if not r or r[0] is None: case = None; continue
            if r[0] in CASES and len(r) > 3 and str(r[2]) == '2025': case = r[0]; continue
            if case and isinstance(r[0], str) and len(r) >= 12 and all(isinstance(x, (int, float)) for x in r[2:12]):
                d[(case, r[0])] = [float(x) for x in r[2:12]]
        T[ws.title] = d
    cost = {}
    for r in wb['Costs'].iter_rows(min_row=5, values_only=True):
        if r and r[0] in CASES: cost[r[0]] = float(r[3])
    return T, cost


def bench():
    wb = openpyxl.load_workbook(BEN, read_only=True, data_only=True)
    f = lambda x: float(x) if x not in (None, '') else 0.0
    B = [dict(tier=str(r[0]), country=r[1], year=int(r[2]), modern_pe=f(r[4]), industry=f(r[7]), transport=f(r[8]), households=f(r[9]),
              services=f(r[10]), agriculture=f(r[11]), nonenergy=f(r[12])) for r in wb['Per_Person'].iter_rows(values_only=True)
         if r and str(r[0]) in ('40', '100', 'Nigeria today')]
    med = {r[0]: (float(r[1]), float(r[2])) for r in wb['Benchmarks'].iter_rows(values_only=True) if r and isinstance(r[1], (int, float)) and isinstance(r[2], (int, float))}
    tgt = {r[0]: dict(ref2050=float(r[1]), ref2070=float(r[5])) for r in wb['Nigeria_Targets'].iter_rows(values_only=True)
           if r and r[0] in ('Industry', 'Transport', 'Households (modern)', 'Services (modern)', 'Agriculture (modern)', 'Non-energy use')}
    pop = [r for r in wb['Nigeria_Targets'].iter_rows(values_only=True) if r and r[0] == 'Population'][0][1:11]
    if 'Industry' not in med or not tgt or None in pop:
        sys.exit('demand/TIMES-Nigeria_Abundance_Benchmarks.xlsx has no calculated values: open it in Excel, let it recalculate, save it and run this again.')
    return B, med, tgt, [float(x) for x in pop]


def gas_ceiling():
    for r in openpyxl.load_workbook(os.path.join(ROOT, 'supply', 'Supply_Analysis.xlsx'), read_only=True, data_only=True)['Model Inputs'].iter_rows(values_only=True):
        if r and r[0] == 'GAS_CAP': return max(float(x) for x in r[2:12]) / 1000
    raise KeyError('GAS_CAP')


def letter(ax, s, dx=-0.15, dy=1.03):
    ax.text(dx, dy, s, transform=ax.transAxes, fontsize=10, fontweight='bold', va='bottom', ha='left')


def stack(ax, x, layers, cols, hatches=None, width=0.7, horizontal=False):
    base = np.zeros(len(x))
    for i, (v, c) in enumerate(zip(layers, cols)):
        v = np.array(v, float); h = hatches[i] if hatches else None
        (ax.barh if horizontal else ax.bar)(x, v, width, **({'left': base} if horizontal else {'bottom': base}), color=c, hatch=h,
                                            edgecolor='white' if not h else '#444444', linewidth=0.4)
        base += v
    return base


def lab2(c): return c.replace('Approaching abundance', 'Approaching\nabundance').replace('Full abundance', 'Full\nabundance')


def main(out):
    os.makedirs(out, exist_ok=True)
    T, COST = load(); B, MED, TGT, POPB = bench()
    K = T['Key_Indicators']; POP = K[('Reference', 'Population')]
    MPP = {c: [K[(c, 'Modern primary energy')][i] / POP[i] for i in range(10)] for c in CASES}
    save = lambda fig, name: (fig.savefig(os.path.join(out, name)), plt.close(fig), print('wrote', name))
    SEC = ['industry', 'transport', 'households', 'services', 'agriculture', 'nonenergy']
    SLAB = ['Industry', 'Transport', 'Households', 'Services', 'Agriculture', 'Non-energy use']
    SCOL = ['#1F4E79', '#D35400', '#17A589', '#8E44AD', '#7FA86B', '#9A9A9A']
    ysel = [2025, 2040, 2050, 2060, 2070]; yi = [YEARS.index(y) for y in ysel]

    # Figure 1: benchmark countries
    order = [b for b in B if b['tier'] == 'Nigeria today'] + [b for b in B if b['tier'] == '40'] + [b for b in B if b['tier'] == '100']
    fig, ax = plt.subplots(figsize=(W, 3.6)); y = np.arange(len(order))[::-1]
    tot = stack(ax, y, [[b[s] for b in order] for s in SEC], SCOL, horizontal=True)
    ax.set_yticks(y); ax.set_yticklabels([f'{b["country"]} {b["year"]}' for b in order]); ax.set_xlabel('Modern final energy and non-energy use per person (GJ)')
    for yy, t in zip(y, tot): ax.text(t + 1, yy, f'{t:.0f}', va='center', fontsize=8)
    ax.axhline(8.5, color='#888888', lw=0.6, ls=':'); ax.axhline(3.5, color='#888888', lw=0.6, ls=':')
    ax.text(99, 6.0, 'Benchmark years near\n40 GJ of modern\nprimary energy\nper person', fontsize=8, ha='right', va='center', color='#444444')
    ax.text(99, 1.5, 'Benchmark years\nnear 100 GJ', fontsize=8, ha='right', va='center', color='#444444')
    ax.set_xlim(0, 100); ax.legend([Patch(color=c) for c in SCOL], SLAB, ncol=3, loc='lower center', bbox_to_anchor=(0.42, 1.0), handlelength=1.2, columnspacing=1.2)
    fig.subplots_adjust(left=0.215, right=0.985, top=0.86, bottom=0.13); save(fig, 'fig1_benchmarks.png')

    # Figure 3: reference scenario against the benchmarks, by sector
    keys = ['Industry', 'Transport', 'Households (modern)', 'Services (modern)', 'Agriculture (modern)', 'Non-energy use']
    r50 = [TGT[k]['ref2050'] / POPB[5] for k in keys]; r70 = [TGT[k]['ref2070'] / POPB[9] for k in keys]
    fig, ax = plt.subplots(figsize=(W, 3.0)); x = np.arange(len(keys)); w = 0.2
    ax.bar(x - 1.5 * w, r50, w, color='#BDBDBD', label='Nigeria, reference scenario, 2050')
    ax.bar(x - 0.5 * w, [MED[k][0] for k in keys], w, color='#17A589', label='40 GJ benchmark (target for 2050)')
    ax.bar(x + 0.5 * w, r70, w, color='#6B6B6B', hatch='//', edgecolor='white', linewidth=0.3, label='Nigeria, reference scenario, 2070')
    ax.bar(x + 1.5 * w, [MED[k][1] for k in keys], w, color='#1F4E79', hatch='..', edgecolor='white', linewidth=0.3, label='100 GJ benchmark (target for 2070)')
    ax.set_xticks(x); ax.set_xticklabels(SLAB); ax.set_ylabel('Modern final energy\nper person (GJ)'); ax.legend(loc='upper right'); ax.margins(x=0.02)
    fig.subplots_adjust(left=0.12, right=0.99, top=0.97, bottom=0.1); save(fig, 'fig2_targets.png')

    # Figure 4: modern primary energy per person
    fig, ax = plt.subplots(figsize=(W, 3.6))
    for c in CASES: ax.plot(YEARS, MPP[c], color=CCOL[c], marker=CMARK[c], ms=4, lw=1.6 if c != 'Reference' else 1.3)
    for t, s, xx, dy in ((10, 'Tier 1 (10 GJ)', 2056, -6.5), (40, 'Tier 2 (40 GJ)', 2025.3, 1.5), (100, 'Tier 3 (100 GJ)', 2025.3, 1.5)):
        ax.axhline(t, color='#888888', lw=0.7, ls='--', zorder=0); ax.text(xx, t + dy, s, fontsize=8, color='#555555')
    ends = sorted(CASES, key=lambda c: MPP[c][-1]); pos = []
    for c in ends:                                                     # end labels at least 5 GJ apart
        v = MPP[c][-1]; v = max(v, pos[-1] + 5.5) if pos else v; pos.append(v)
        ax.text(2071, v, c, color=CCOL[c], fontsize=8, va='center')
    ymax = max(115, max(MPP[c][-1] for c in CASES) * 1.08)
    ax.set_xlim(2024, 2071); ax.set_ylim(0, ymax); ax.set_xticks(YEARS); ax.set_ylabel('Modern primary energy per person (GJ)')
    fig.subplots_adjust(left=0.1, right=0.76, top=0.97, bottom=0.09); save(fig, 'fig3_energy_per_person.png')

    def panels(table, groups, div, ylabel, name, ymax):
        fig, axs = plt.subplots(2, 3, figsize=(W, 4.6), sharey=True); axs = axs.ravel(); x = np.arange(len(ysel))
        for ax, c in zip(axs, CASES):
            layers = [[sum(table.get((c, s), [0] * 10)[i] for s in g[1]) / div for i in yi] for g in groups]
            tot = stack(ax, x, layers, [g[2] for g in groups], [g[3] for g in groups])
            for xx, t in zip(x, tot): ax.text(xx, t + ymax * 0.012, f'{t:,.0f}' if t >= 10 else f'{t:.1f}', ha='center', fontsize=7)
            ax.set_xticks(x); ax.set_xticklabels(ysel); ax.set_title(c, color=CCOL[c], fontsize=9); ax.set_ylim(0, ymax)
        axs[0].set_ylabel(ylabel); axs[3].set_ylabel(ylabel); axs[5].axis('off')
        axs[5].legend([Patch(facecolor=g[2], hatch=g[3], edgecolor='#444444' if g[3] else g[2], linewidth=0.4) for g in groups][::-1], [g[0] for g in groups][::-1], loc='center', handlelength=1.4)
        fig.subplots_adjust(left=0.09, right=0.99, top=0.94, bottom=0.06, wspace=0.08, hspace=0.3); save(fig, name)

    def top(table, groups, div):
        return max(sum(sum(table.get((c, s), [0] * 10)[i] for s in g[1]) for g in groups) / div for c in CASES for i in yi)

    def nice(v):
        for step in (1, 2, 5, 10, 20, 50, 100, 200, 500, 1000):
            if v / step <= 12: return step * np.ceil(v * 1.1 / step)
        return v * 1.1
    # Figure 5: primary energy by source
    PE = T['Primary_Energy']
    PSRC = [('Oil', ['Oil'], '#6E4B3A', None), ('Natural gas', ['Gas'], '#5DADE2', None), ('Coal', ['Coal'], '#2B2B2B', None),
            ('Biomass, traditional', ['Biomass, traditional'], '#C9D8B6', '//'), ('Biomass, modern', ['Biomass, modern'], '#5E8C4A', None),
            ('Hydro', ['Hydro'], '#1F4E79', None), ('Solar PV', ['Solar PV'], '#F2C230', None), ('Solar thermal', ['Solar thermal (CSP)', 'Solar water heating'], '#E67E22', '..'),
            ('Wind', ['Wind'], '#9E9AC8', None), ('Nuclear', ['Nuclear'], '#8E44AD', None)]
    PSRC = [g for g in PSRC if top(PE, [g], 1000) > 0.005]
    panels(PE, PSRC, 1000.0, 'Primary energy (EJ)', 'fig4_primary_energy.png', nice(top(PE, PSRC, 1000)))
    # Figure 7: electricity generation by source
    G = T['Generation']
    GSRC = [('Gas, grid', ['Gas, grid'], '#5DADE2', None), ('Gas, captive', ['Gas, captive'], '#AED6F1', '//'), ('Gasoline and diesel generators', ['Gensets'], '#7B7B7B', None),
            ('Coal', ['Coal'], '#2B2B2B', None), ('Hydro', ['Hydro'], '#1F4E79', None), ('Solar PV, utility', ['Solar PV, utility'], '#F2C230', None),
            ('Solar PV, off-grid', ['Solar PV, off-grid'], '#F9E79F', '..'), ('Solar thermal (CSP)', ['Solar thermal (CSP)'], '#E67E22', None), ('Wind', ['Wind'], '#9E9AC8', None),
            ('Nuclear', ['Nuclear'], '#8E44AD', None), ('Biomass', ['Biomass'], '#A9C77E', None), ('Biomass with capture', ['Biomass with capture (BECCS)'], '#5E8C4A', None),
            ('Hydrogen', ['Hydrogen'], '#17A589', '..')]
    GSRC = [g for g in GSRC if top(G, [g], 1) > 0.5]
    panels(G, GSRC, 1.0, 'Electricity generated (TWh)', 'fig5_generation.png', nice(top(G, GSRC, 1)))

    # Figure 6: final energy per person by sector against the benchmarks
    FS = T['Final_Energy_Sector']
    SECS = [('Industry', 'Industry', '#1F4E79'), ('Transport', 'Transport', '#D35400'), ('Households', 'Households (modern)', '#17A589'),
            ('Services', 'Services (modern)', '#8E44AD'), ('Agriculture', 'Agriculture (modern)', '#7FA86B'), ('Non-energy', 'Non-energy use', '#9A9A9A')]
    rows = []
    for yv, bl in ((2050, [(0, '40 GJ benchmark')]), (2070, [(0, '40 GJ benchmark'), (1, '100 GJ benchmark')])):
        i = YEARS.index(yv)
        rows += [(yv, c, [FS[(c, s[0])][i] / POP[i] for s in SECS], False) for c in CASES] + [(yv, lab, [MED[s[1]][k] for s in SECS], True) for k, lab in bl]
    ypos, yv = [], 0
    for k, r in enumerate(rows):
        if k > 0 and r[0] != rows[k - 1][0]: yv -= 1.2
        ypos.append(yv); yv -= 1
    fig, ax = plt.subplots(figsize=(W, 4.6)); xmax = max(sum(r[2]) for r in rows) * 1.12
    for yy, r in zip(ypos, rows):
        left = 0
        for v, s in zip(r[2], SECS):
            ax.barh(yy, v, 0.72, left=left, color=s[2], hatch='//' if r[3] else None, edgecolor='white', linewidth=0.4); left += v
        ax.text(left + 0.6, yy, f'{left:.0f}', va='center', fontsize=7.5)
    ax.set_yticks(ypos); ax.set_yticklabels([r[1] for r in rows], fontsize=8)
    for yv_ in (2050, 2070):
        idx = [k for k, r in enumerate(rows) if r[0] == yv_][0]
        ax.text(-0.02, ypos[idx] + 0.75, str(yv_), fontweight='bold', fontsize=9, ha='right', transform=ax.get_yaxis_transform())
    ax.set_xlim(0, xmax); ax.set_ylim(min(ypos) - 0.6, 1.1); ax.set_xlabel('Modern final energy and non-energy use per person (GJ)')
    ax.legend([Patch(color=s[2]) for s in SECS] + [Patch(facecolor='#BBBBBB', hatch='//', edgecolor='white')], [s[0].replace('Non-energy', 'Non-energy use') for s in SECS] + ['Benchmark median'],
              ncol=4, loc='lower center', bbox_to_anchor=(0.42, 1.0), handlelength=1.2, columnspacing=1.0)
    fig.subplots_adjust(left=0.235, right=0.985, top=0.88, bottom=0.1); save(fig, 'fig5_sectors.png')

    # Figure 9: final energy by carrier
    F = T['Final_Energy_Fuel']
    FSRC = [('Oil products', ['Gasoline', 'Diesel', 'Jet fuel', 'Kerosene', 'Fuel oil', 'LPG'], '#6E4B3A', None), ('Natural gas', ['Natural gas'], '#5DADE2', None),
            ('Coal', ['Coal'], '#2B2B2B', None), ('Modern biomass, biogas and biofuels', ['Biomass, modern', 'Biofuels', 'Biogas'], '#5E8C4A', None),
            ('Electricity', ['Electricity'], '#F2C230', None), ('Hydrogen', ['Hydrogen'], '#17A589', '..'),
            ('Non-energy use (feedstock, bitumen)', ['Natural gas (feedstock)', 'Oil (non-energy)'], '#BDBDBD', '//')]
    rows = [(c, yv) for yv in (2050, 2070) for c in CASES]
    fig, ax = plt.subplots(figsize=(W, 3.9)); ypos = np.array([10.4, 9.4, 8.4, 7.4, 6.4, 4.4, 3.4, 2.4, 1.4, 0.4])
    layers = [[sum(F.get((c, s), [0] * 10)[YEARS.index(yv)] for s in g[1]) / 1000 for c, yv in rows] for g in FSRC]
    tot = stack(ax, ypos, layers, [g[2] for g in FSRC], [g[3] for g in FSRC], horizontal=True, width=0.72)
    for yy, t, e in zip(ypos, tot, layers[4]): ax.text(t + 0.2, yy, f'{t:.1f} EJ, electricity {100 * e / t:.0f}%', va='center', fontsize=7.5)
    ax.set_yticks(ypos); ax.set_yticklabels([c for c, yv in rows])
    ax.text(-0.02, 11.25, '2050', fontweight='bold', fontsize=9, ha='right', transform=ax.get_yaxis_transform()); ax.text(-0.02, 5.25, '2070', fontweight='bold', fontsize=9, ha='right', transform=ax.get_yaxis_transform())
    ax.set_xlim(0, np.ceil(max(tot) * 1.42)); ax.set_ylim(-0.2, 11.6); ax.set_xlabel('Final energy (EJ)')
    ax.legend([Patch(facecolor=g[2], hatch=g[3], edgecolor='#444444' if g[3] else g[2], linewidth=0.4) for g in FSRC], [g[0] for g in FSRC], ncol=3, loc='lower center',
              bbox_to_anchor=(0.4, 1.0), handlelength=1.3, columnspacing=1.0)
    fig.subplots_adjust(left=0.22, right=0.98, top=0.86, bottom=0.12); save(fig, 'fig6_final_energy.png')

    # Figure 11: emissions by gas
    E = T['Emissions']
    fig, axs = plt.subplots(1, 3, figsize=(W, 3.1))
    for ax, (lab, ttl, div) in zip(axs, (('CO2, gross (Mt)', 'CO$_2$ (Mt)', 1), ('CH4 (kt)', 'CH$_4$ (Mt)', 1000), ('N2O (kt)', 'N$_2$O (kt)', 1))):
        for c in CASES: ax.plot(YEARS, np.array(E[(c, lab)]) / div, color=CCOL[c], marker=CMARK[c], ms=3, lw=1.3)
        ax.set_title(ttl, fontsize=9); ax.set_xticks([2030, 2050, 2070]); ax.set_ylim(0, None)
    fig.legend([Line2D([], [], color=CCOL[c], marker=CMARK[c], ms=4, lw=1.3) for c in CASES], CASES, loc='lower center', ncol=5, columnspacing=1.2, handlelength=1.6)
    fig.subplots_adjust(left=0.075, right=0.99, top=0.91, bottom=0.2, wspace=0.25); save(fig, 'fig7_emissions.png')

    # Figure 10: trade
    O = T['Oil_Gas']
    fig, axs = plt.subplots(1, 3, figsize=(W, 3.0), gridspec_kw={'width_ratios': [1, 1, 1.05]})
    for ax, (lab, ttl) in zip(axs[:2], (('LNG exports (gas input)', 'Gas exports'), ('Refined product exports', 'Oil product exports'))):
        for c in CASES: ax.plot(YEARS, np.array(O[(c, lab)]) / 1000, color=CCOL[c], marker=CMARK[c], ms=3, lw=1.3)
        ax.set_title(ttl, fontsize=9, loc='left'); ax.set_xticks([2030, 2050, 2070]); ax.set_ylim(0, None); ax.set_ylabel('EJ a year')
    ax = axs[2]
    net = [sum(O[(c, 'Crude exports')][i] + O[(c, 'Refined product exports')][i] + O[(c, 'LNG exports (gas input)')][i] - O[(c, 'Refined product imports')][i] for i in range(10)) * 5 / 1000 for c in CASES]
    yy = np.arange(len(CASES))[::-1]; ax.barh(yy, net, 0.65, color=[CCOL[c] for c in CASES])
    for y_, v in zip(yy, net): ax.text(v + max(net) * 0.015, y_, f'{v:.0f}', va='center', fontsize=8)
    ax.set_yticks(yy); ax.set_yticklabels([lab2(c) for c in CASES], fontsize=7.5); ax.set_xlim(0, max(net) * 1.25)
    ax.set_title('Net exports', fontsize=9, loc='left'); ax.set_xlabel('EJ, 2025\u20132070')
    for a, l, dx in zip(axs, 'abc', (-0.3, -0.3, -0.62)): letter(a, l, dx=dx)
    fig.legend([Line2D([], [], color=CCOL[c], marker=CMARK[c], ms=4, lw=1.3) for c in CASES], CASES, loc='lower center', ncol=5, columnspacing=1.2, handlelength=1.6)
    fig.subplots_adjust(left=0.08, right=0.985, top=0.88, bottom=0.25, wspace=0.62); save(fig, 'fig8_trade.png')

    # Figure 12: cost against energy and cumulative CO2
    fig, axs = plt.subplots(1, 2, figsize=(W, 3.0))
    cost = {c: COST[c] / 1000 for c in CASES}; cum = {c: sum(K[(c, 'CO2, gross')]) * 5 / 1000 for c in CASES}
    for c in CASES:
        axs[0].scatter(cost[c], MPP[c][-1], s=40, color=CCOL[c], marker=CMARK[c], zorder=3); axs[1].scatter(cost[c], cum[c], s=40, color=CCOL[c], marker=CMARK[c], zorder=3)
    def labels(ax, yval):                                              # names to the right of the points; the two dearest abundance cases to the left
        left = sorted(CASES, key=lambda c: -cost[c])[:1] + [c for c in CASES if c == 'Gas-led']
        for c in CASES:
            right = c not in left
            ax.annotate(lab2(c), (cost[c], yval[c]), xytext=(9 if right else -9, 0), textcoords='offset points', fontsize=7.5, color=CCOL[c],
                        ha='left' if right else 'right', va='center', bbox=dict(boxstyle='square,pad=0.1', fc='white', ec='none'), zorder=4)
    labels(axs[0], {c: MPP[c][-1] for c in CASES}); labels(axs[1], cum)
    lo, hi = min(cost.values()), max(cost.values()); pad = (hi - lo) * 0.25
    for a, t in ((axs[0], 'Modern primary energy per person, 2070 (GJ)'), (axs[1], 'Cumulative CO$_2$, 2025\u20132070 (Gt)')):
        a.set_xlabel('Discounted system cost ($ billion)'); a.set_title(t, fontsize=9, loc='left'); a.set_xlim(lo - pad, hi + pad)
    axs[0].set_ylim(0, max(115, max(MPP[c][-1] for c in CASES) * 1.1)); axs[1].set_ylim(0, max(cum.values()) * 1.15)
    for t in (40, 100): axs[0].axhline(t, color='#888888', lw=0.6, ls='--', zorder=0)
    letter(axs[0], 'a', dx=-0.14, dy=1.06); letter(axs[1], 'b', dx=-0.14, dy=1.06)
    fig.subplots_adjust(left=0.08, right=0.98, top=0.88, bottom=0.16, wspace=0.3); save(fig, 'fig10_tradeoffs.png')

    # Figure 13: international comparison
    ow = pd.read_csv(OWID).dropna(subset=['gj'])
    dat = sorted([(r.label, r.gj, r.t_co2, '#5A5A5A' if r.label in ('World average', 'Africa') else '#9A9A9A') for r in ow.itertuples()], key=lambda r: -r[1])
    nig = [('Nigeria, 2025', MPP['Reference'][0], K[('Reference', 'CO2, gross')][0] / POP[0], '#000000')]
    scen = sorted([(c + ', 2070', MPP[c][-1], K[(c, 'CO2, gross')][-1] / POP[-1], CCOL[c]) for c in CASES], key=lambda r: -r[1])
    rows = dat + [None] + nig + scen; labels_ = [r[0] if r else '' for r in rows]
    fig, axs = plt.subplots(1, 2, figsize=(W, 4.4), sharey=True); y = np.arange(len(rows))[::-1]
    for t in (40, 100): axs[0].axvline(t, color='#555555', lw=0.6, ls='--', zorder=0)
    for ax, k, xl, fmt, xmax in ((axs[0], 1, 'Modern primary energy per person (GJ)', '{:.0f}', 340), (axs[1], 2, 'Energy CO$_2$ per person (t)', '{:.1f}', 16.5)):
        for yy, r in zip(y, rows):
            if not r: continue
            ax.barh(yy, r[k], 0.7, color=r[3], zorder=2)
            ax.text(r[k] + xmax * 0.012, yy, ('{:.2f}' if k == 2 and r[k] < 0.095 else fmt).format(r[k]), va='center', fontsize=7, zorder=3, bbox=dict(boxstyle='square,pad=0.1', fc='white', ec='none'))
        ax.set_xlabel(xl); ax.set_xlim(0, xmax)
    axs[0].text(40, y[0] + 0.8, '40', fontsize=7, ha='center', color='#555555'); axs[0].text(100, y[0] + 0.8, '100 GJ', fontsize=7, ha='center', color='#555555')
    axs[0].set_yticks(y); axs[0].set_yticklabels(labels_); axs[0].set_ylim(-0.7, len(rows) + 0.3)
    for ax in axs: ax.axhline(y[len(dat)], color='#BBBBBB', lw=0.6, ls=':')
    letter(axs[0], 'a', dx=-0.6, dy=1.0); letter(axs[1], 'b', dx=-0.06, dy=1.0)
    fig.subplots_adjust(left=0.27, right=0.985, top=0.95, bottom=0.11, wspace=0.08); save(fig, 'fig12_global.png')

    # Figure S1: final against primary energy per person
    fig, ax = plt.subplots(figsize=(W, 3.8))
    for r in (0.4, 0.6, 0.8):
        xx = np.array([0, 84 / r if r > 0.7 else 120]); ax.plot(xx, r * xx, color='#BBBBBB', lw=0.6, ls=':', zorder=0)
        xl = min(118, 84 / r); ax.text(xl - 1, r * xl + 0.6, f'{r:.1f}', fontsize=7, color='#6B6B6B', ha='right', va='bottom')
    bm = {'40': ('P', '#6B6B6B'), '100': ('X', '#3A3A3A'), 'Nigeria today': ('*', '#000000')}
    for b in B:
        m, col = bm[b['tier']]; ax.scatter(b['modern_pe'], sum(b[s] for s in SEC), s=34 if m != '*' else 60, marker=m, color=col, zorder=2, linewidths=0)
    for c in CASES:
        p = [MPP[c][i] for i in (5, 9)]; f = [K[(c, 'Modern delivered final energy, including non-energy use')][i] / POP[i] for i in (5, 9)]
        ax.plot(p, f, color=CCOL[c], lw=0.9, zorder=3)
        ax.scatter(p[0], f[0], s=30, marker=CMARK[c], facecolor='white', edgecolor=CCOL[c], linewidths=1.1, zorder=4); ax.scatter(p[1], f[1], s=34, marker=CMARK[c], color=CCOL[c], zorder=4)
    ax.set_xlim(0, 120); ax.set_ylim(0, 85); ax.set_xlabel('Modern primary energy per person (GJ)'); ax.set_ylabel('Modern final energy and\nnon-energy use per person (GJ)')
    h = [Line2D([], [], color=CCOL[c], marker=CMARK[c], ms=5, lw=0.9) for c in CASES] + [Line2D([], [], ls='', marker='o', ms=5, mfc='white', mec='#444444'),
         Line2D([], [], ls='', marker='o', ms=5, color='#444444'), Line2D([], [], ls='', marker='P', ms=6, color='#6B6B6B'), Line2D([], [], ls='', marker='X', ms=6, color='#3A3A3A'),
         Line2D([], [], ls='', marker='*', ms=8, color='#000000')]
    ax.legend(h, CASES + ['Scenario in 2050 (open)', 'Scenario in 2070 (filled)', 'Benchmark countries, 40 GJ', 'Benchmark countries, 100 GJ', 'Nigeria, 2023'],
              loc='center left', bbox_to_anchor=(1.01, 0.5), handlelength=1.6)
    ax.text(2, 82, 'Dotted lines show the ratio of final to primary energy', fontsize=7, color='#6B6B6B', va='top')
    fig.subplots_adjust(left=0.11, right=0.64, top=0.97, bottom=0.12); save(fig, 'figS2_final_primary.png')

    # Figure S2: installed capacity
    C = T['Capacity']
    CSRC = [g for g in GSRC if g[0] != 'Biomass'] + [('Batteries', ['Batteries'], '#C0C0C0', 'xx')]
    CSRC = [g for g in CSRC if top(C, [g], 1) > 0.05]
    panels(C, CSRC, 1.0, 'Installed capacity (GW)', 'figS3_capacity.png', nice(top(C, CSRC, 1)))

    # Figure S3: gas production against the ceiling and the 2P reserves
    cap = gas_ceiling()
    fig, axs = plt.subplots(1, 2, figsize=(W, 3.1), gridspec_kw={'width_ratios': [1.25, 1]})
    ax = axs[0]; gmax = max(max(O[(c, 'Gas production, total')]) for c in CASES) / 1000
    for c in CASES: ax.plot(YEARS, np.array(O[(c, 'Gas production, total')]) / 1000, color=CCOL[c], marker=CMARK[c], ms=3, lw=1.3)
    ax.axhline(cap, color='#888888', lw=0.6, ls='--', zorder=0)
    ax.annotate(f'Production ceiling set\nfrom 2P reserves\n({cap:.2f} EJ a year)', xy=(2028, cap + 0.1), xytext=(2026, gmax * 0.42), fontsize=7.5, color='#555555',
                arrowprops=dict(arrowstyle='-', color='#888888', lw=0.6))
    ax.set_ylabel('Gas production (EJ a year)'); ax.set_xticks([2030, 2050, 2070]); ax.set_ylim(0, gmax * 1.12)
    ax.legend([Line2D([], [], color=CCOL[c], marker=CMARK[c], ms=3, lw=1.3) for c in CASES], CASES, loc='upper left', fontsize=7, handlelength=1.4)
    ax = axs[1]
    cum = [sum(O[(c, 'Gas production, total')]) * 5 / 1000 for c in CASES]
    yy = np.arange(len(CASES))[::-1]; ax.barh(yy, cum, 0.65, color=[CCOL[c] for c in CASES]); xmax = max(cum + [227]) * 1.2
    for y_, v in zip(yy, cum): ax.text(max(v, 227) + xmax * 0.02, y_, f'{v:.0f}', va='center', fontsize=8)
    ax.axvline(227, color='#333333', lw=0.9, ls='--'); ax.text(227 + xmax * 0.02, 4.55, '2P reserves (227 EJ)', fontsize=7.5, color='#333333', va='bottom')
    ax.set_yticks(yy); ax.set_yticklabels([lab2(c) for c in CASES]); ax.set_xlabel('Gas produced, 2025\u20132070 (EJ)'); ax.set_xlim(0, xmax); ax.set_ylim(-0.6, 5.1)
    letter(axs[0], 'a', dx=-0.17); letter(axs[1], 'b', dx=-0.42)
    fig.subplots_adjust(left=0.085, right=0.985, top=0.9, bottom=0.15, wspace=0.5); save(fig, 'figS4_gas.png')

    # Figure S4: steel and hydrogen by route
    S = T['Steel_Hydrogen']; ab = CASES[1:]
    fig, axs = plt.subplots(1, 2, figsize=(W, 3.1)); pos = np.arange(len(ab))
    for ax, groups, ylab, div in ((axs[0], [('Blast furnace and oxygen converter (Mt)', 'Blast furnace (coal)', '#2B2B2B', None), ('Gas direct reduction (Mt)', 'Gas direct reduction', '#5DADE2', None),
                                            ('Hydrogen direct reduction (Mt)', 'Hydrogen direct reduction', '#17A589', '..')], 'Primary steel (Mt a year)', 1.0),
                                  (axs[1], [('Gas reforming with capture (PJ)', 'Gas reforming with carbon capture', '#5DADE2', None), ('Electrolysis (PJ)', 'Electrolysis', '#F2C230', '//')],
                                   'Hydrogen produced (EJ a year)', 1000.0)):
        tops = []
        for yr, off in ((2050, -0.2), (2070, 0.2)):
            tot = stack(ax, pos + off, [[S.get((c, g[0]), [0] * 10)[YEARS.index(yr)] / div for c in ab] for g in groups], [g[2] for g in groups], [g[3] for g in groups], width=0.36)
            tops += list(tot)
            for xx, t in zip(pos + off, tot): ax.text(xx, t, f' {yr}', ha='center', va='bottom', fontsize=7, rotation=90)
        ax.set_xticks(pos); ax.set_xticklabels([lab2(c).replace('Net zero 2060', 'Net zero\n2060') for c in ab], fontsize=7.5); ax.set_ylabel(ylab)
        ax.set_ylim(0, max(tops) * 1.6 if max(tops) > 0 else 1)
        ax.legend([Patch(facecolor=g[2], hatch=g[3], edgecolor='#444444' if g[3] else g[2], linewidth=0.4) for g in groups][::-1], [g[1] for g in groups][::-1], fontsize=7.5, loc='upper left', handlelength=1.3)
    letter(axs[0], 'a', dx=-0.2); letter(axs[1], 'b', dx=-0.2)
    fig.subplots_adjust(left=0.09, right=0.99, top=0.91, bottom=0.14, wspace=0.3); save(fig, 'figS5_steel_hydrogen.png')


if __name__ == '__main__':
    main(sys.argv[1] if len(sys.argv) > 1 else os.path.join(ROOT, 'figures'))
