#!/usr/bin/env python3
"""Result tables of the five cases of the abundance paper, written to results/TIMES-Nigeria_Abundance_Results.xlsx.

    python abundance_results.py [<output workbook>]

Each case is read with the code of reference_results.py (the same flows, definitions and accounting as the reference
scenario's result workbook), so the reference scenario's figures here are those of TIMES-Nigeria_reference_results.xlsx.
"""
import os, re, sqlite3, sys
import numpy as np, pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL

HERE = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)
from tn_results import YEARS, POP                       # noqa: E402

CASES = ['tn2_ref', 'tn2_abn_t3', 'tn2_abn_lc', 'tn2_abn_gas', 'tn2_abn_nz60']
NAME = {'tn2_ref': 'Reference', 'tn2_abn_t3': 'Approaching abundance', 'tn2_abn_lc': 'Full abundance', 'tn2_abn_gas': 'Gas-led', 'tn2_abn_nz60': 'Net zero 2060'}
_SRC = open(os.path.join(HERE, 'reference_results.py'), encoding='utf-8').read()


def case_tables(case):
    """The namespace of reference_results.py run for one case (its tables T, metrics M, costs and checks)."""
    assert "CASE = 'tn2_ref'" in _SRC
    g = {'__name__': 'case_tables', '__file__': os.path.join(HERE, 'reference_results.py')}
    exec(compile(_SRC.replace("CASE = 'tn2_ref'", f"CASE = '{case}'"), 'reference_results.py', 'exec'), g)
    f = g['R']['fl']; piv = g['piv']; pa = g['pa']
    # steel by route and hydrogen by route
    g['STEEL'] = pd.DataFrame({r: piv(f[(f.p == p) & (f.c == 'I16') & (f.dir == 'OUT')]) for r, p in
                               (('Blast furnace and oxygen converter', 'I16BFB01'), ('Gas direct reduction', 'I16DRG01'), ('Hydrogen direct reduction', 'I16DRH01'))}).T
    g['H2'] = pd.DataFrame({r: piv(f[(f.p == p) & (f.c == 'HYDGEN') & (f.dir == 'OUT')]) for r, p in
                            (('Electrolysis', 'HYDELZ01'), ('Gas reforming with capture', 'HYDSMR01'))}).T
    g['DAC'] = pa('DACHT01') + pa('DACLT01')
    # net CO2, CH4 and N2O against the net-zero cap (COM_BNDNET on TOTGHG), where the case has one
    con = sqlite3.connect(g['DB'])
    cap = {int(k[1]): (0.0 if str(v).upper() == 'EPS' else float(v)) for k, v in g['dd_param']("COM_BNDNET ' '/") if k[2] == 'TOTGHG'} if "COM_BNDNET ' '/" in g['DD'] else {}
    lev = {int(y): x for y, x in con.execute("select d1, level from VAR_COMNET where d2='TOTGHG'").fetchall()}
    g['NZCAP'] = all(lev.get(y, 0) <= v + 1e-3 for y, v in cap.items()) if cap else None
    # new power capacity built in each period (VAR_NCAP, GW), by the groups of Table S5 of the supplementary material
    nc = pd.read_sql("select d1 y, d2 p, level x from VAR_NCAP", con)
    nc = nc[nc.p.str.startswith('E')].copy(); nc['g'] = [g['capgroup'](p) for p in nc.p]
    nc = nc[nc.g.notna() & ~nc.g.fillna('Other').str.startswith('Other')].copy(); nc['y'] = nc.y.astype(int)
    grp = lambda s: ('Batteries' if s == 'Batteries' else 'Solar PV' if s.startswith('Solar PV') else 'Gas' if s.startswith('Gas')
                     else 'Concentrated solar power' if 'CSP' in s else 'Hydro' if s == 'Hydro' else 'Other generation')
    nc['k'] = nc.g.map(grp)
    t = nc.groupby(['k', 'y']).x.sum().unstack().reindex(columns=YEARS, fill_value=0.0).fillna(0.0)
    t = t.reindex([k for k in ('Solar PV', 'Concentrated solar power', 'Gas', 'Hydro', 'Other generation', 'Batteries') if k in t.index])
    t.loc['Generating capacity, excluding batteries'] = t.drop(index='Batteries', errors='ignore').sum()
    g['NCAP'] = t
    return g


def write(out, R):
    wb = Workbook(); F = lambda **k: Font(name='Arial', **{'size': 10, **k})
    thin = Side(style='thin', color='000000'); LINE = Border(top=thin, bottom=thin)
    YC = {y: 3 + i for i, y in enumerate(YEARS)}

    def header(ws, r, a, b):
        for cc, v in [(1, a), (2, b)] + [(c_, str(y)) for y, c_ in YC.items()]:
            x = ws.cell(r, cc, v); x.font = F(bold=True); x.border = LINE

    def blocks(name, title, key, fmt='#,##0', total=True, note=''):
        ws = wb.create_sheet(name); ws.cell(1, 1, title).font = F(bold=True, size=12); ws.cell(2, 1, note).font = F(italic=True)
        r = 4
        for c in CASES:
            t = key(R[c]) if callable(key) else R[c]['T'][key]
            header(ws, r, NAME[c], ''); r += 1; r0 = r
            for item, row in t.iterrows():
                ws.cell(r, 1, item).font = F()
                for y, cc in YC.items():
                    x = ws.cell(r, cc, round(float(row[y]), 3)); x.font = F(); x.number_format = fmt
                r += 1
            if total:
                ws.cell(r, 1, 'Total').font = F(bold=True)
                for cc in range(1, 3 + len(YEARS)): ws.cell(r, cc).border = Border(top=thin)
                for y, cc in YC.items():
                    x = ws.cell(r, cc, f'=SUM({CL(cc)}{r0}:{CL(cc)}{r - 1})'); x.font = F(bold=True); x.number_format = fmt
                r += 1
            r += 1
        ws.column_dimensions['A'].width = 62; ws.column_dimensions['B'].width = 2
        for cc in YC.values(): ws.column_dimensions[CL(cc)].width = 10
        return ws

    ref = R['tn2_ref']
    ws = wb.active; ws.title = 'README'
    L = [('TIMES-Nigeria: results of the cases of the abundance paper', dict(bold=True, size=14)), ('', {}),
         ('Cases: Reference (tn2_ref, current policies); Approaching abundance (tn2_abn_t3: service demands derived from the 40 GJ benchmarks, reached by 2070); Full abundance (tn2_abn_lc: service demands derived from the 40 GJ benchmarks by 2050 and the 100 GJ benchmarks by 2070); Gas-led (tn2_abn_gas: as Full abundance, with gas at least 60% of electricity generated from 2030 and gas beyond the production ceiling set from 2P reserves allowed at an assumed cost); Net zero 2060 (tn2_abn_nz60: as Full abundance, with energy-system CO2, CH4 and N2O capped together net of removals, from levels derived from NDC 3.0 in 2030 and 2035 to zero from 2060). Cumulative values sum the ten five-year periods represented by the milestone years 2025-2070.', {}),
         ('Built by tools/abundance_results.py from runs/<case>/<case>_data.dd and results/<case>/solution.db3, with the definitions of tools/reference_results.py, so the reference figures here are those of the reference scenario (Dioha, 2026, TIMES-Nigeria model documentation, https://doi.org/10.5281/zenodo.25461659).', {}),
         ('System cost: the solver objective (TIMES-OS with HiGHS) less the discounted accounting offset (process ZZOFFSET01, a fixed $60 billion a year that keeps yearly running costs positive and changes no decision); million $ of 2024, discounted to 2025 at 10% a year.', {}),
         ('', {}), ('Units and definitions', dict(bold=True)),
         ('Energy in PJ unless stated; electricity in TWh; capacity in GW; CO2 in Mt; CH4 and N2O in kt. The three gases are reported separately.', {}),
         ('Primary energy, physical energy content (UN International Recommendations for Energy Statistics): production and imports less exports of fuels; electricity as generated for hydro, wind and solar PV; heat for nuclear and solar thermal (CSP), taken as electricity / 0.33; heat delivered by solar water heaters.', {}),
         ('Modern primary energy: primary energy less the wood (including wood made into charcoal) and crop residues used in households, services and agriculture (traditional biomass).', {}),
         ('Final energy excludes traditional biomass in households, services and agriculture, and electricity demand not served (2025-2035). Non-energy covers bitumen, lubricants, chemical feedstock and fertilizer feedstock gas.', {}),
         ('Population: demand/Industry_Analysis.xlsx, sheet Base Macro Data (UN World Population Prospects 2024).', {}),
         ('', {}), ('Sheets: Key_Indicators, Costs, Primary_Energy, Final_Energy_Sector, Final_Energy_Fuel, Generation, Capacity, Power_Limits, Emissions, CO2_Storage, Oil_Gas, Steel_Hydrogen, Checks.', {})]
    for i, (t, k) in enumerate(L, 1):
        x = ws.cell(i, 1, t); x.font = F(**k); x.alignment = Alignment(wrap_text=True, vertical='top')
    ws.column_dimensions['A'].width = 150

    ws = wb.create_sheet('Key_Indicators'); ws.cell(1, 1, 'Key indicators by case').font = F(bold=True, size=12)
    ws.cell(2, 1, 'Per-person rows are formulas (PJ / million people = GJ per person).').font = F(italic=True)
    r = 4
    for c in CASES:
        g = R[c]; T = g['T']; M = g['M']
        header(ws, r, NAME[c], 'Unit'); r += 1; rows = {}

        def put(label, unit, vals=None, formula=None, fmt='#,##0'):
            nonlocal r
            ws.cell(r, 1, label).font = F(); ws.cell(r, 2, unit).font = F()
            for y, cc in YC.items():
                x = ws.cell(r, cc, formula(cc) if formula else round(float(vals[y]), 3)); x.font = F(); x.number_format = fmt
            rows[label] = r; r += 1
        put('Population', 'million', POP, fmt='#,##0.0')
        put('Primary energy, including traditional biomass', 'PJ', M['tpes'])
        put('Modern primary energy', 'PJ', M['mod'])
        pr = rows['Population']
        put('Modern primary energy per person', 'GJ', formula=lambda cc: f"={CL(cc)}{rows['Modern primary energy']}/{CL(cc)}{pr}", fmt='0.0')
        put('Modern delivered final energy, including non-energy use', 'PJ', T['fes'].sum())
        put('Modern delivered final energy per person, including non-energy use', 'GJ', formula=lambda cc: f"={CL(cc)}{rows['Modern delivered final energy, including non-energy use']}/{CL(cc)}{pr}", fmt='0.0')
        put('Electricity generation', 'TWh', T['gen'].sum())
        put('Electricity generation per person', 'kWh', formula=lambda cc: f"={CL(cc)}{rows['Electricity generation']}/{CL(cc)}{pr}*1000")
        put('Final electricity use', 'TWh', T['fef'].loc['Electricity'] / 3.6, fmt='#,##0.0')
        put('Final electricity use per person', 'kWh', formula=lambda cc: f"={CL(cc)}{rows['Final electricity use']}/{CL(cc)}{pr}*1000")
        put('Electricity share of final energy', '%', 100 * T['fef'].loc['Electricity'] / T['fes'].sum(), fmt='0.0')
        put('Installed generating capacity, excluding batteries', 'GW', T['cap'].drop('Batteries', errors='ignore').sum(), fmt='#,##0.0')
        put('CO2, gross', 'Mt', T['em'].loc['CO2, gross (Mt)'], fmt='#,##0.0')
        put('CO2 per person, gross', 't', formula=lambda cc: f"={CL(cc)}{rows['CO2, gross']}/{CL(cc)}{pr}", fmt='0.00')
        put('CH4', 'kt', T['em'].loc['CH4 (kt)'])
        put('N2O', 'kt', T['em'].loc['N2O (kt)'], fmt='0.0')
        put('CO2 removed from the air, DAC and BECCS', 'Mt', T['em'].loc['CO2 removed from the air, DAC and BECCS (Mt)'], fmt='#,##0.0')
        put('Natural gas production', 'PJ', T['sup'].loc['Gas production, total'])
        put('Crude oil production', 'PJ', T['sup'].loc['Crude production, total'])
        put('Crude oil exports', 'PJ', T['sup'].loc['Crude exports'])
        put('Primary steel', 'Mt', T['sup'].loc['Primary steel (Mt)'], fmt='#,##0.0')
        r += 1
    ws.column_dimensions['A'].width = 56; ws.column_dimensions['B'].width = 8
    for cc in YC.values(): ws.column_dimensions[CL(cc)].width = 10

    ws = wb.create_sheet('Costs'); ws.cell(1, 1, 'System cost by case').font = F(bold=True, size=12)
    ws.cell(2, 1, 'Million $ of 2024, discounted to 2025 at 10% a year, 2025-2070. Change: against the reference scenario.').font = F(italic=True)
    hd = ['Case', 'Objective', 'Accounting offset', 'System cost', 'Change against the reference']
    for j, h in enumerate(hd, 1):
        x = ws.cell(4, j, h); x.font = F(bold=True); x.border = LINE
    for i, c in enumerate(CASES, 5):
        g = R[c]
        for j, v in enumerate([NAME[c], round(g['OBJ'], 2), round(g['OFFSET_PV'], 2), round(g['SYSCOST'], 2), f'=D{i}/$D$5-1'], 1):
            x = ws.cell(i, j, v); x.font = F(); x.number_format = '0.0%' if j == 5 else '#,##0'
    for j, w in enumerate([26, 14, 18, 14, 26], 1): ws.column_dimensions[CL(j)].width = w

    blocks('Primary_Energy', 'Primary energy by source, PJ', 'pe', note='Physical energy content. Oil, gas, coal: production + imports - exports. Nuclear and CSP: electricity / 0.33. Hydro, wind, solar PV: electricity. Solar water heating: heat delivered.')
    blocks('Final_Energy_Sector', 'Modern delivered final energy by sector, including non-energy use, PJ', 'fes', note='Excludes traditional biomass in households, services and agriculture, and electricity demand not served.')
    blocks('Final_Energy_Fuel', 'Modern delivered final energy by fuel, including non-energy use, PJ', 'fef', note='Excludes traditional biomass in households, services and agriculture, and electricity demand not served.')
    blocks('Generation', 'Electricity generation by source, TWh', 'gen', note='Grid, captive and off-grid generation; batteries excluded.')
    blocks('Capacity', 'Installed capacity, GW', 'cap', fmt='#,##0.0', note='Existing stock plus new build within its technical life. The total includes batteries (GW of output).')

    ws = wb.create_sheet('Power_Limits'); ws.cell(1, 1, 'Installed capacity against the capacity ceiling, GW').font = F(bold=True, size=12)
    ws.cell(2, 1, 'Ceilings: CAP_BND UP in each run file. "At ceiling" = capacity at least 99% of the ceiling.').font = F(italic=True)
    hd = ['Case', 'Technology', 'Group'] + [f'{y} {k}' for y in (2030, 2050, 2070) for k in ('capacity', 'ceiling', 'at ceiling')]
    for j, h in enumerate(hd, 1):
        x = ws.cell(4, j, h); x.font = F(bold=True); x.border = LINE; x.alignment = Alignment(wrap_text=True)
    r = 5
    for c in CASES:
        lim = pd.DataFrame(R[c]['LIM'], columns=['p', 'group', 'y', 'cap', 'ub'])
        for p, gq in lim.groupby('p'):
            ws.cell(r, 1, NAME[c]).font = F(); ws.cell(r, 2, p).font = F(); ws.cell(r, 3, gq.group.iloc[0]).font = F()
            for k, y in enumerate((2030, 2050, 2070)):
                q = gq[gq.y == y]
                if len(q):
                    col = 4 + 3 * k
                    ws.cell(r, col, float(q.cap.iloc[0])).number_format = '#,##0.0'; ws.cell(r, col + 1, float(q.ub.iloc[0])).number_format = '#,##0.0'
                    ws.cell(r, col + 2, f'=IF({CL(col)}{r}>=0.99*{CL(col + 1)}{r},"yes","")')
                    for jj in range(3): ws.cell(r, col + jj).font = F()
            r += 1
    for j, w in enumerate([22, 13, 22] + [10] * 9, 1): ws.column_dimensions[CL(j)].width = w

    blocks('Emissions', 'Emissions by gas, units in row label', 'em', fmt='#,##0.0', total=False, note='CO2 is gross; removals from the air shown separately.')
    blocks('New_Capacity', 'New power capacity built in each five-year period, by the milestone year that represents it, GW', lambda g: g['NCAP'], fmt='#,##0.0', total=False,
           note='VAR_NCAP summed by group, unrounded. Solar PV is utility and off-grid; gas is grid and captive. Table S5 of the supplementary material rounds these values once.')
    ws = wb.create_sheet('Net_Zero_Cap'); ws.cell(1, 1, 'Net zero 2060: emissions against the cap').font = F(bold=True, size=12)
    ws.cell(2, 1, 'Net emissions weight CH4 by 28 and N2O by 265 (IPCC AR5, 100 years) and subtract removals by direct air capture and BECCS; shown only to check the cap. Each gas is reported separately elsewhere.').font = F(italic=True)
    em = R['tn2_abn_nz60']['T']['em']; header(ws, 4, 'Net zero 2060', 'Unit'); rr = {}
    for i, (lab, unit, src, k) in enumerate([('CO2, gross', 'Mt', 'CO2, gross (Mt)', 1), ('CH4', 'kt', 'CH4 (kt)', 1), ('N2O', 'kt', 'N2O (kt)', 1),
                                              ('CO2 removed from the air, DAC and BECCS', 'Mt', 'CO2 removed from the air, DAC and BECCS (Mt)', 1)]):
        r = 5 + i; rr[lab] = r; ws.cell(r, 1, lab).font = F(); ws.cell(r, 2, unit).font = F()
        for y, cc in YC.items():
            x = ws.cell(r, cc, round(float(em.loc[src][y]), 4)); x.font = F(); x.number_format = '#,##0.00'
    r = 9; ws.cell(r, 1, 'Net emissions under the cap').font = F(bold=True); ws.cell(r, 2, 'Mt CO2e').font = F()
    for y, cc in YC.items():
        L = CL(cc); x = ws.cell(r, cc, f"={L}5+28*{L}6/1000+265*{L}7/1000-{L}8"); x.font = F(bold=True); x.number_format = '#,##0.0'
    ws.column_dimensions['A'].width = 44; ws.column_dimensions['B'].width = 9
    for cc in YC.values(): ws.column_dimensions[CL(cc)].width = 10
    blocks('CO2_Storage', 'Carbon dioxide stored underground, by source, Mt', 'co2s', fmt='#,##0.0')
    blocks('Oil_Gas', 'Fuel supply and trade, PJ', 'sup', total=False,
           note='Gas steps 0-2 and crude steps 1-2 lie within the production ceilings set from the 2P reserves; step 3 of each is further development beyond those ceilings. LNG exports: gas fed to liquefaction.')
    blocks('Steel_Hydrogen', 'Primary steel by route (Mt) and hydrogen by route (PJ)', lambda g: pd.concat([g['STEEL'].rename(index=lambda k: k + ' (Mt)'), g['H2'].rename(index=lambda k: k + ' (PJ)')]),
           fmt='#,##0.0', total=False)

    ws = wb.create_sheet('Checks'); ws.cell(1, 1, 'Checks on the solved cases').font = F(bold=True, size=12)
    x = ws.cell(3, 1, 'Check'); x.font = F(bold=True); x.border = LINE
    for j, c in enumerate(CASES, 2):
        x = ws.cell(3, j, NAME[c]); x.font = F(bold=True); x.border = LINE; ws.column_dimensions[CL(j)].width = 24

    def gas_share(g):
        gg = g['T']['gen']; gas = gg.loc[[i for i in ('Gas, grid', 'Gas, captive') if i in gg.index]].sum()
        return float((gas / gg.sum())[[y for y in YEARS if y >= 2030]].min())
    rows = [('Objective (million $ of 2024, discounted)', lambda g: round(g['OBJ'], 2)),
            ('System cost (million $ of 2024, discounted)', lambda g: round(g['SYSCOST'], 2)),
            ('Primary energy: sum of sources minus total (PJ, should be 0)', lambda g: round(g['GAP'], 3)),
            ('Modern primary energy per person, 2050 / 2070 (GJ)', lambda g: f"{g['M']['mod'][2050] / POP[2050]:.1f} / {g['M']['mod'][2070] / POP[2070]:.1f}"),
            ('Surplus electricity not used, 2070 (TWh)', lambda g: round(g['SURPLUS'][2070], 1)),
            ('LPG imports 2040-2070, sum of the milestone years (PJ, should be 0)', lambda g: round(float(sum(g['T']['sup'].loc['LPG imports'][y] for y in range(2040, 2071, 5))), 4)),
            ('Refined product imports, LPG included, 2040-2070, sum of the milestone years (PJ, should be 0)', lambda g: round(float(sum(g['T']['sup'].loc['Refined product imports'][y] for y in range(2040, 2071, 5))), 4)),
            ('Lowest gas share of generation, 2030-2070 (gas-led: at least 0.60)', lambda g: round(gas_share(g), 3)),
            ('Highest captive-gas share of generation', lambda g: round(float((g['T']['gen'].loc['Gas, captive'] / g['T']['gen'].sum()).max()), 3) if 'Gas, captive' in g['T']['gen'].index else 0.0),
            ('Cumulative gas production 2025-2070 (EJ; 2P reserves 227 EJ)', lambda g: round((g['T']['sup'].loc['Gas production, total'] * 5).sum() / 1000, 1)),
            ('Cumulative crude production 2025-2070 (EJ; 2P reserves 226.5 EJ)', lambda g: round((g['T']['sup'].loc['Crude production, total'] * 5).sum() / 1000, 1)),
            ('Gas from further projects beyond the production ceiling, cumulative (EJ)', lambda g: round((g['T']['sup'].loc[g['GASLAB']['MINGASNAT3']] * 5).sum() / 1000, 1)),
            ('Crude from further developments beyond the production ceiling, cumulative (EJ)', lambda g: round((g['T']['sup'].loc[g['CRDLAB']['MINOILCRD3']] * 5).sum() / 1000, 1)),
            ('Crude exports at least the reference scenario\'s (smallest margin, PJ)', lambda g: round(float((g['T']['sup'].loc['Crude exports'] - ref['T']['sup'].loc['Crude exports'])[[y for y in YEARS if y > 2025]].min()), 2)),
            ('Highest yearly removal from the air, DAC and BECCS (Mt; net-zero ceiling 60)', lambda g: round(float(g['T']['em'].loc['CO2 removed from the air, DAC and BECCS (Mt)'].max()), 1)),
            ('Net CO2, CH4 and N2O within the net-zero cap in every year', lambda g: '' if g['NZCAP'] is None else ('yes' if g['NZCAP'] else 'no')),
            ('Highest yearly CO2 stored underground (Mt)', lambda g: round(float(g['T']['co2s'].sum().max()), 1)),
            ('Power groups at their ceiling in 2070', lambda g: ', '.join(sorted({l[1] for l in g['LIM'] if l[2] == 2070 and l[3] >= 0.99 * l[4]})) or 'none')]
    for i, (lab, fn) in enumerate(rows, 4):
        ws.cell(i, 1, lab).font = F()
        for j, c in enumerate(CASES, 2):
            v = fn(R[c]); x = ws.cell(i, j, v); x.font = F(); x.alignment = Alignment(wrap_text=True, horizontal='left')
            if isinstance(v, float): x.number_format = '#,##0.00' if abs(v) < 10 else '#,##0'
    ws.column_dimensions['A'].width = 70
    from us_spelling import normalize; normalize(wb, money=True)
    wb.properties.creator = 'Michael O. Dioha'
    wb.save(out)


if __name__ == '__main__':
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(ROOT, 'results', 'TIMES-Nigeria_Abundance_Results.xlsx')
    R = {c: case_tables(c) for c in CASES}
    write(out, R)
    for c in CASES:
        g = R[c]
        print(f"{c:13s} objective {g['OBJ']:,.2f} system cost {g['SYSCOST']:,.2f} ({g['SYSCOST'] / R['tn2_ref']['SYSCOST'] - 1:+.1%}) modern GJ/person 2050/2070 "
              f"{g['M']['mod'][2050] / POP[2050]:.1f} {g['M']['mod'][2070] / POP[2070]:.1f}")
    print('wrote', out)
