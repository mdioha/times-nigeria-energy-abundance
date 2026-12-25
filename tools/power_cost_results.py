#!/usr/bin/env python3
"""Power-cost sensitivity: the five cases of the abundance paper solved again with the power-technology costs and
performance of Dioha, Edomah and Odarno (2026), compared with the main cases.

    python power_cost_results.py [<output workbook>]

Reads runs/<case>/<case>_data.dd and results/<case>/solution.db3 for the five main cases and the five sensitivity
cases (tn2_pc_*, built by make_runs.py with model/SuppXLS/Scen_SENS_PowerCosts.xlsx, which
power_cost_sensitivity.py writes), with the definitions of reference_results.py, and writes
results/TIMES-Nigeria_Power_Cost_Sensitivity.xlsx, Figure 8 of the paper (figures/fig_pc_generation.png) and
Figures S5 and S6 of the supplementary material (figures/figS_pc_capacity.png, figS_pc_cost_co2.png).
"""
import os, sys
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL

HERE = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)
from tn_results import YEARS, POP                                  # noqa: E402
from abundance_results import CASES, NAME, case_tables            # noqa: E402

PC = {c: c.replace('tn2_abn_', 'tn2_pc_').replace('tn2_ref', 'tn2_pc_ref') for c in CASES}
GEN = [('Solar PV', ('Solar PV, utility', 'Solar PV, off-grid')), ('Solar thermal (CSP)', ('Solar thermal (CSP)',)),
       ('Nuclear', ('Nuclear',)), ('Gas', ('Gas, grid', 'Gas, captive')), ('Hydro', ('Hydro',)), ('Wind', ('Wind',))]
CAP = GEN + [('Batteries', ('Batteries',))]


def rows_for(g):
    """The indicators compared, for one solved case: (label, unit, value, number format)."""
    T, M = g['T'], g['M']; gen, cap, em = T['gen'], T['cap'], T['em']
    pick = lambda t, ks, y: float(sum(t.loc[k][y] for k in ks if k in t.index))
    out = [('System cost', 'billion $, discounted to 2025', g['SYSCOST'] / 1000, '#,##0.0'),
           ('Modern primary energy per person, 2050', 'GJ', M['mod'][2050] / POP[2050], '0.0'),
           ('Modern primary energy per person, 2070', 'GJ', M['mod'][2070] / POP[2070], '0.0'),
           ('Electricity generation, 2070', 'TWh', float(gen[2070].sum()), '#,##0')]
    out += [(f'  {k}', 'TWh', pick(gen, ks, 2070), '#,##0') for k, ks in GEN]
    out += [('Other generation, 2070', 'TWh', float(gen[2070].sum()) - sum(pick(gen, ks, 2070) for _, ks in GEN), '#,##0')]
    out += [('Generating capacity, excluding batteries, 2070', 'GW', float(cap.drop('Batteries', errors='ignore')[2070].sum()), '#,##0.0')]
    out += [(f'  {k}', 'GW', pick(cap, ks, 2070), '#,##0.0') for k, ks in CAP]
    out += [('Nuclear capacity limit, 2070', 'GW', float(sum(l[4] for l in g['LIM'] if l[1] == 'Nuclear' and l[2] == 2070)), '#,##0.0'),
            ('Modern final energy, including non-energy use, 2070', 'PJ', float(T['fes'][2070].sum()), '#,##0')]
    out += [('CO2, gross, 2050', 'Mt', float(em.loc['CO2, gross (Mt)'][2050]), '#,##0.0'),
            ('CO2, gross, 2070', 'Mt', float(em.loc['CO2, gross (Mt)'][2070]), '#,##0.0'),
            ('CO2, gross, cumulative 2025-2070', 'Gt', float(em.loc['CO2, gross (Mt)'].sum()) * 5 / 1000, '#,##0.00'),
            ('CH4, 2070', 'kt', float(em.loc['CH4 (kt)'][2070]), '#,##0'),
            ('N2O, 2070', 'kt', float(em.loc['N2O (kt)'][2070]), '#,##0.0'),
            ('Cumulative gas production 2025-2070', 'EJ', float((T['sup'].loc['Gas production, total'] * 5).sum() / 1000), '#,##0.0')]
    return out


PROC = [('Combined-cycle gas', 'EGASCCG01'), ('Gas with carbon capture', 'EGASCCS01'), ('Coal', 'ECOAHRD01'), ('Nuclear', 'ENUCLWR01'),
        ('Large hydro', 'EHYDLRG01'), ('Utility-scale solar PV', 'ESOLUPV01'), ('Off-grid solar PV', 'EOFFSOL01'),
        ('Concentrated solar power', 'ESOLCSP01'), ('Onshore wind', 'EWINONS01'), ('Grid battery, 4 hours', 'EBATGRD01'),
        ('Transmission', 'ETRANSM01'), ('Distribution', 'EDISTRB01')]


def dd_inputs(case):
    """{(process, parameter): {year: value}} of the new-plant inputs of Table S8, read from runs/<case>/<case>_data.dd."""
    import re
    want = {'NCAP_COST', 'NCAP_FOM', 'NCAP_AFA', 'ACT_EFF', 'STG_EFF'}; procs = {p for _, p in PROC}; d = {}; cur = None
    for s in open(os.path.join(ROOT, 'runs', case, f'{case}_data.dd')).read().splitlines():
        m = re.match(r"^(\w+) ' '/", s) or re.match(r"^PARAMETER\s+(\w+)", s)
        if m: cur = m.group(1); continue
        if cur in want:
            ks = re.findall(r"'([^']*)'", s)
            if len(ks) > 2 and ks[2] in procs and (cur != 'ACT_EFF' or len(ks) < 4 or ks[3] in ('ACT', ks[2] + '_NRGI')):
                d.setdefault((ks[2], cur), {})[int(ks[1])] = float(s.rsplit(None, 1)[-1])
    return d


def write(out, R):
    wb = Workbook(); F = lambda **k: Font(name='Arial', **{'size': 10, **k})
    thin = Side(style='thin', color='000000'); LINE = Border(top=thin, bottom=thin)
    ws = wb.active; ws.title = 'README'
    L = [('TIMES-Nigeria: power-cost sensitivity of the cases of the abundance paper', dict(bold=True, size=14)), ('', {}),
         ('Each of the five cases (tn2_ref, tn2_abn_t3, tn2_abn_lc, tn2_abn_gas, tn2_abn_nz60) is solved again with the costs and performance of new power plants, batteries and the grid taken from Dioha, M.O., Edomah, N., Odarno, L., 2026. Technology options and optimal pathways to a net-zero electricity system in Nigeria. Progress in Energy 8, 014001 (Tables 1 and 2). The sensitivity cases are tn2_pc_ref, tn2_pc_t3, tn2_pc_lc, tn2_pc_gas and tn2_pc_nz60.', {}),
         ('What is changed (model/SuppXLS/Scen_SENS_PowerCosts.xlsx, written by tools/power_cost_sensitivity.py), for new plants only, with costs as published (no change of dollar year): capital cost (interpolated linearly between the published 2020, 2050 and 2070 values), fixed operation and maintenance cost, technical life, efficiency and the capacity factor, applied as an annual availability limit. The grid-integration cost added to the capital cost of solar PV (5%) and wind (11%), and the transmission and distribution capital cost, operating cost, life and efficiency are also those of that study.', {}),
         ('What is not changed: the existing plants; variable operating costs (not given); the first year a technology can be built; fuel prices; the cost of transporting and storing CO2; the capacity limits. The study gives no capacity factors for solar PV and wind, so their availability by timeslice stays as in the main cases.', {}),
         ('System cost: the solver objective (TIMES-OS with HiGHS) less the discounted accounting offset, shown in billion $ discounted to 2025. The main cases are in dollars of 2024 and the costs of the study are taken as published, so the sensitivity mixes the dollar years of the two sources.', {}),
         ('Definitions as in TIMES-Nigeria_Abundance_Results.xlsx (tools/abundance_results.py). Cumulative values sum the ten five-year periods represented by the milestone years 2025-2070.', {}),
         ('', {}), ('Sheets: Comparison (main case, sensitivity and change for each indicator); Inputs (Table S8).', {})]
    for i, (t, k) in enumerate(L, 1):
        x = ws.cell(i, 1, t); x.font = F(**k); x.alignment = Alignment(wrap_text=True, vertical='top')
    ws.column_dimensions['A'].width = 150

    ws = wb.create_sheet('Comparison'); ws.cell(1, 1, 'Main cases and power-cost sensitivity cases').font = F(bold=True, size=12)
    ws.cell(2, 1, 'Change = sensitivity minus main case (a formula); relative change = change / main case.').font = F(italic=True)
    r = 4
    for c in CASES:
        a, b = rows_for(R[c]), rows_for(R[PC[c]])
        for j, h in enumerate([NAME[c], 'Unit', 'Main case', 'Sensitivity', 'Change', 'Relative change'], 1):
            x = ws.cell(r, j, h); x.font = F(bold=True); x.border = LINE
        r += 1
        for (lab, unit, va, fmt), (_, _, vb, _) in zip(a, b):
            ws.cell(r, 1, lab).font = F(); ws.cell(r, 2, unit).font = F()
            for j, v in ((3, va), (4, vb)):
                x = ws.cell(r, j, round(v, 4)); x.font = F(); x.number_format = fmt
            x = ws.cell(r, 5, f'=D{r}-C{r}'); x.font = F(); x.number_format = fmt
            x = ws.cell(r, 6, f'=IF(ABS(C{r})<0.0001,"",E{r}/C{r})'); x.font = F(); x.number_format = '0.0%'
            r += 1
        r += 1
    ws.column_dimensions['A'].width = 50; ws.column_dimensions['B'].width = 30
    for j in range(3, 7): ws.column_dimensions[CL(j)].width = 14
    ws = wb.create_sheet('Inputs'); ws.cell(1, 1, 'Inputs for new power plants and the grid (Table S8 of the supplementary material)').font = F(bold=True, size=12)
    ws.cell(2, 1, 'Read from the run files of the Approaching abundance case (runs/tn2_abn_t3) and its sensitivity case (runs/tn2_pc_t3); the other cases have the same values. Capital cost $/kW (sensitivity: as published, solar PV and wind with grid integration); fixed cost $/kW a year; availability: annual ceiling (NCAP_AFA); efficiency: ACT_EFF, or round trip (STG_EFF) for the battery; for transmission and distribution, values of 2023 (main) and of each period (sensitivity).').font = F(italic=True)
    ws.cell(2, 1).alignment = Alignment(wrap_text=True); ws.row_dimensions[2].height = 45
    heads = ['Technology', 'Process', 'Case', 'Capital cost 2030', 'Capital cost 2070', 'Fixed cost', 'Annual availability', 'Efficiency 2030', 'Efficiency 2070']
    for j, h in enumerate(heads, 1):
        x = ws.cell(4, j, h); x.font = F(bold=True); x.border = LINE
    r = 5
    for case, lab in (('tn2_abn_t3', 'Main'), ('tn2_pc_t3', 'Sensitivity')):
        d = dd_inputs(case)
        def at(p, k, y):
            v = d.get((p, k))
            if not v: return None
            ys = [t for t in v if t <= y]
            return v[max(ys)] if ys else v[min(v)]
        for name, p in PROC:
            eff = 'STG_EFF' if p == 'EBATGRD01' else 'ACT_EFF'
            vals = [name, p, lab, at(p, 'NCAP_COST', 2030), at(p, 'NCAP_COST', 2070), at(p, 'NCAP_FOM', 2030), at(p, 'NCAP_AFA', 2030), at(p, eff, 2030), at(p, eff, 2070)]
            for j, v in enumerate(vals, 1):
                x = ws.cell(r, j, round(v, 4) if isinstance(v, float) else v); x.font = F()
                if isinstance(v, float): x.number_format = '#,##0.0' if j <= 6 else '0.0%'
            r += 1
    ws.column_dimensions['A'].width = 28
    for j in range(2, 10): ws.column_dimensions[CL(j)].width = 16
    from us_spelling import normalize; normalize(wb, money=True)
    wb.properties.creator = 'Michael O. Dioha'
    wb.save(out)


def load_cases():
    return {c: case_tables(c) for c in list(CASES) + list(PC.values())}


def figures(R, out=os.path.join(ROOT, 'figures')):
    """Figure 8 of the paper (2070 generation by source) and Figures S5 and S6 of the supplementary material (2070
    capacity by source; system cost and cumulative CO2), in each main case and its power-cost sensitivity case. Style
    and colors as in paper_figures.py."""
    import numpy as np
    import paper_figures as pf                     # sets the plot style; its main() is not run
    plt, Patch = pf.plt, pf.Patch
    os.makedirs(out, exist_ok=True)
    names = [NAME[c] for c in CASES]
    save = lambda fig, name: (fig.savefig(os.path.join(out, name)), plt.close(fig), print('wrote', name))
    GSRC = [('Gas, grid', ['Gas, grid'], '#5DADE2', None), ('Gas, captive', ['Gas, captive'], '#AED6F1', '//'),
            ('Coal', ['Coal'], '#2B2B2B', None), ('Hydro', ['Hydro'], '#1F4E79', None), ('Solar PV, utility', ['Solar PV, utility'], '#F2C230', None),
            ('Solar PV, off-grid', ['Solar PV, off-grid'], '#F9E79F', '..'), ('Solar thermal (CSP)', ['Solar thermal (CSP)'], '#E67E22', None),
            ('Wind', ['Wind'], '#9E9AC8', None), ('Nuclear', ['Nuclear'], '#8E44AD', None), ('Biomass', ['Biomass'], '#A9C77E', None),
            ('Biomass with capture', ['Biomass with capture (BECCS)'], '#5E8C4A', None), ('Hydrogen', ['Hydrogen'], '#17A589', '..')]

    def mix(key, groups, fname, ylabel):
        x = []; cols = []
        for i in range(len(CASES)): x += [2.6 * i, 2.6 * i + 0.95]
        cases = [k for c in CASES for k in (c, PC[c])]
        val = lambda k, g: float(sum(R[k]['T'][key].loc[s][2070] for s in g[1] if s in R[k]['T'][key].index))
        groups = [g for g in groups if max(val(k, g) for k in cases) > 0.5]
        fig, ax = plt.subplots(figsize=(pf.W, 3.6))
        tot = pf.stack(ax, np.array(x), [[val(k, g) for k in cases] for g in groups], [g[2] for g in groups], [g[3] for g in groups], width=0.82)
        ymax = max(tot) * 1.1
        for xx, t in zip(x, tot): ax.text(xx, t + ymax * 0.012, f'{t:,.0f}', ha='center', fontsize=7)
        ax.set_xticks(x); ax.set_xticklabels(['Main', 'Sens.'] * len(CASES), fontsize=7)
        for i, n in enumerate(names):
            ax.text(2.6 * i + 0.475, -0.1, pf.lab2(n), transform=ax.get_xaxis_transform(), ha='center', va='top', fontsize=8, color=pf.CCOL[n], linespacing=1.0)
        ax.set_ylim(0, ymax); ax.set_xlim(-0.7, 2.6 * (len(CASES) - 1) + 1.65); ax.set_ylabel(ylabel)
        ax.legend([Patch(facecolor=g[2], hatch=g[3], edgecolor='#444444' if g[3] else g[2], linewidth=0.4) for g in groups][::-1], [g[0] for g in groups][::-1],
                  loc='center left', bbox_to_anchor=(1.0, 0.5), handlelength=1.4)
        fig.subplots_adjust(left=0.1, right=0.77, top=0.97, bottom=0.2); save(fig, fname)
    mix('gen', GSRC, 'fig_pc_generation.png', 'Electricity generated in 2070 (TWh)')
    mix('cap', [g for g in GSRC if g[0] != 'Biomass'] + [('Batteries', ['Batteries'], '#C0C0C0', 'xx')], 'figS_pc_capacity.png', 'Installed capacity in 2070 (GW)')

    fig, axs = plt.subplots(1, 2, figsize=(pf.W, 3.0))
    for ax, (lab, fn, fmt), let in zip(axs, (('System cost (billion $, discounted to 2025)', lambda g: g['SYSCOST'] / 1000, '{:,.0f}'),
                                             ('Cumulative CO$_2$, 2025\u20132070 (Gt)', lambda g: float(g['T']['em'].loc['CO2, gross (Mt)'].sum()) * 5 / 1000, '{:.1f}')), 'ab'):
        y = np.arange(len(CASES))[::-1]
        a = [fn(R[c]) for c in CASES]; b = [fn(R[PC[c]]) for c in CASES]
        ax.barh(y + 0.19, a, 0.36, color=[pf.CCOL[n] for n in names], edgecolor='white', linewidth=0.4)
        ax.barh(y - 0.19, b, 0.36, color='white', edgecolor=[pf.CCOL[n] for n in names], hatch='////', linewidth=0.8)
        xmax = max(a + b) * 1.22
        for yy, v in zip(y + 0.19, a): ax.text(v + xmax * 0.01, yy, fmt.format(v), va='center', fontsize=7)
        for yy, v in zip(y - 0.19, b): ax.text(v + xmax * 0.01, yy, fmt.format(v), va='center', fontsize=7)
        ax.set_xlim(0, xmax); ax.set_xlabel(lab); ax.set_yticks(y); ax.set_yticklabels([pf.lab2(n) for n in names] if let == 'a' else [])
        pf.letter(ax, let, dx=-0.3 if let == 'a' else -0.08)
    fig.legend([Patch(facecolor='#6B6B6B', edgecolor='white'), Patch(facecolor='white', edgecolor='#6B6B6B', hatch='////')],
               ['Main scenario', 'Sensitivity case (power costs of Dioha et al., 2026)'], loc='lower center', ncol=2, bbox_to_anchor=(0.55, 0.0))
    fig.subplots_adjust(left=0.16, right=0.98, top=0.92, bottom=0.27, wspace=0.08); save(fig, 'figS_pc_cost_co2.png')


if __name__ == '__main__':
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(ROOT, 'results', 'TIMES-Nigeria_Power_Cost_Sensitivity.xlsx')
    R = {c: case_tables(c) for c in list(CASES) + list(PC.values())}
    write(out, R)
    figures(R)
    for c in CASES:
        for k in (c, PC[c]):
            print(f"{k:13s} " + '; '.join(f"{lab.strip()} {v:,.2f}" for lab, _, v, _ in rows_for(R[k])))
    print('wrote', out)
