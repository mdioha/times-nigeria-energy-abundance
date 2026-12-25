"""Writes the reference-scenario inputs of demand/TIMES-Nigeria_Abundance_Benchmarks.xlsx from the solved reference
scenario (results/tn2_ref/solution.db3 and runs/tn2_ref), and, with --diagnostic, the electricity of the two
diagnostic cases (results/tn2_abn_lcd and results/tn2_abn_nzd).

    python abundance_benchmarks.py              reference inputs (source S5)
    python abundance_benchmarks.py --diagnostic electricity generated in the two diagnostic cases (source S11)

Only the blue input cells marked [S5] or [S11] are written; every target, multiplier and factor in the workbook is a
formula of them. Open the workbook in Excel (or recalculate it) and save it before building the abundance cases.

Definitions (the same as in the result tables, tn_results.metrics):
- modern final energy of a sector: fuel and electricity entering its end-use devices, without firewood, charcoal and
  crop residues in households, services and agriculture (traditional biomass); fertilizer feedstock gas (I03),
  bitumen and lubricants (I15) are non-energy use;
- industry by branch: the final energy of each grouped industry demand (I01 ... I14) is shared among the rows of the
  industry analysis in the group in proportion to their service demand, after the efficiency gains of demand_side.py;
- electricity by demand: electricity entering the devices of each demand (industry by row, as above);
- exports: what enters each export process.
"""
import os, sys
import numpy as np, pandas as pd
from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)
from tn_results import reader, devmap, metrics, YEARS, POP     # noqa: E402

BOOK = os.path.join(ROOT, 'demand', 'TIMES-Nigeria_Abundance_Benchmarks.xlsx')
COLS = 'EFGHIJKLMN'                                             # 2025 ... 2070
# grouped industry demands I01 ... I14: rows of Industry_Analysis.xlsx, sheet Services (as demand_side.py)
GROUPS = [[1], [3], [4], [6, 24], [18], [8], [10], [16, 20], [12, 14, 22, 26, 28], [30, 32], [2, 5, 7, 19, 25], [9],
          [11, 13, 15, 17, 21, 23, 27, 29], [31, 33]]
# UN industry branches (UN energy balance codes) and their rows of the industry analysis
BRANCH = {'B27_1211': [6, 7], 'B28_1213': [3, 5, 16, 17, 20, 21], 'B29_1214a': [24, 25], 'B30_1214b': [1, 2, 18, 19], 'B31_1214c': [26, 27],
          'B32_1214d': [22, 23], 'B33_1214e': [30, 31], 'B34_1214f': [8, 9], 'B35_1214g': [14, 15], 'B36_1214h': [12, 13],
          'B37_1214j': [10, 11], 'B38_1214i': [32, 33], 'B39_1214o': [28, 29]}


def _rate(s):                     # yearly efficiency gain of an industry service, as demand_side.improve
    s = s.lower()
    if 'feedstock' in s or 'process fuel (gas)' in s: return 0.002
    if 'electric' in s or 'equipment' in s or 'pumping and treat' in s: return 0.004
    return 0.003


def reference_inputs(case='tn2_ref'):
    R = reader(case); DM = devmap(); M = metrics(R, DM); f = R['fl']
    ws = load_workbook(os.path.join(ROOT, 'demand', 'Industry_Analysis.xlsx'), data_only=True, read_only=True)['Services']
    srv = [r for r in ws.iter_rows(min_row=4, values_only=True) if r[0] and isinstance(r[3], (int, float))]
    assert len(srv) == 33, len(srv)
    dem = {i: np.array([srv[i - 1][3 + k] * (1 - _rate(srv[i - 1][1])) ** (y - 2025) for k, y in enumerate(YEARS)]) for i in range(1, 34)}
    ind = f[(f.dir == 'IN') & f.p.str.match(r'^I\d\d')]
    g = ind.assign(grp=ind.p.str[:3]).groupby(['grp', 'y']).x.sum().unstack().reindex(columns=YEARS).fillna(0)
    rowfe = {}
    for k, idx in enumerate(GROUPS):
        gd = sum(dem[i] for i in idx); gf = g.loc[f'I{k + 1:02d}'].values if f'I{k + 1:02d}' in g.index else np.zeros(10)
        for i in idx: rowfe[i] = dem[i] * gf / gd
    out = {}
    out['branch'] = {b: sum(rowfe[i] for i in idx) for b, idx in BRANCH.items()}
    out['fert'] = rowfe[3] + rowfe[5]; out['ochem'] = rowfe[16] + rowfe[17] + rowfe[20] + rowfe[21]
    out['steel_heat'] = dem[6] * g.loc['I04'].values / (dem[6] + dem[24])
    out['steel_elc'] = dem[7] * g.loc['I11'].values / sum(dem[i] for i in (2, 5, 7, 19, 25))
    fem = M['fem']
    out['sector'] = {s: fem.loc[s].values for s in ('Industry', 'Transport', 'Households', 'Services', 'Agriculture', 'Non-energy')}
    dv = f[(f.dir == 'IN') & f.p.isin(DM) & ~f.c.isin(['RLEU', 'RLER', 'BIOWOO', 'BIOAGR'])].copy(); dv['dem'] = dv.p.map(DM)
    cook = dv[dv.dem.isin(['RCKU', 'RCKR'])].groupby('y').x.sum().reindex(YEARS).fillna(0).values
    out['cook'] = cook; out['hh_other'] = fem.loc['Households'].values - cook
    out['I03'] = g.loc['I03'].values; out['I15'] = g.loc['I15'].values
    # electricity by demand; lighting electricity (RLEU, RLER carriers) counted under the electric lighting service
    el = f[(f.dir == 'IN') & f.p.isin(DM) & f.c.isin(['DELC', 'DELH'])].copy(); el['dem'] = el.p.map(DM).replace({'RLTU': 'RLEU', 'RLTR': 'RLER'})
    ecode = el.groupby(['dem', 'y']).x.sum().unstack().reindex(columns=YEARS).fillna(0)
    elec = {}
    for k, idx in enumerate(GROUPS):
        gname = f'I{k + 1:02d}'
        if gname not in ecode.index: continue
        tot = sum(rowfe[i] for i in idx)
        for i in idx: elec[('row', i)] = ecode.loc[gname].values * rowfe[i] / np.where(tot > 0, tot, 1)
    for d in ecode.index:
        if not d.startswith('I'): elec[('demand', d)] = ecode.loc[d].values
    out['elec'] = elec
    out['gen_twh'] = (M['gen'].sum() / 3.6).values
    ex = f[(f.dir == 'IN') & f.p.str.startswith('EXP')].groupby(['p', 'y']).x.sum().unstack().reindex(columns=YEARS).fillna(0)
    out['exports'] = {p: ex.loc[p].values for p in ex.index}
    out['mod_pp_2025'] = M['mod'][2025] / POP[2025]
    return out


def _put(ws, row, vals, nd=3):
    for i, c in enumerate(COLS):
        ws[f'{c}{row}'] = float(round(float(vals[i]), nd))


def write_reference(wb, d):
    nt = wb['Nigeria_Targets']
    assert nt['A13'].value == 'Industry' and nt['A18'].value == 'Non-energy use'
    for r, s in zip(range(13, 19), ('Industry', 'Transport', 'Households', 'Services', 'Agriculture', 'Non-energy')):
        nt[f'B{r}'] = int(round(d['sector'][s][5])); nt[f'F{r}'] = int(round(d['sector'][s][9]))
    nt['B8'] = round(float(d['mod_pp_2025']), 1)
    ib = wb['Industry_Branches']
    for r, b in zip(range(10, 23), BRANCH):
        assert ib[f'B{r}'].value == b, (r, ib[f'B{r}'].value, b)
        _put(ib, r, d['branch'][b], 2)
    assert ib['A83'].value.startswith('Fertilizer') or ib['A83'].value.startswith('Fertiliser'), ib['A83'].value
    _put(ib, 83, d['fert']); _put(ib, 84, d['ochem'])
    st = wb['Steel']
    assert 'reheating fuel' in st['A22'].value and 'steel electricity' in st['A23'].value
    _put(st, 22, d['steel_heat']); _put(st, 23, d['steel_elc'])
    os_ = wb['Other_Sectors']
    for r, s in ((7, 'Transport'), (16, 'Households'), (27, 'Services'), (36, 'Agriculture'), (45, 'Non-energy')):
        assert os_[f'A{r}'].value.startswith('Reference scenario, modern final energy'), r
        _put(os_, r, d['sector'][s])
    _put(os_, 21, d['cook']); _put(os_, 22, d['hh_other']); _put(os_, 50, d['I03']); _put(os_, 51, d['I15'])
    es = wb['Electricity_Scale']
    keys = {}
    for r in range(5, 200):
        k = es[f'A{r}'].value
        if k not in ('row', 'demand'): break
        keys[(k, int(es[f'B{r}'].value) if k == 'row' else es[f'B{r}'].value)] = r
    missing = [k for k, v in d['elec'].items() if k not in keys and max(v) > 1e-6]
    assert not missing, ('electricity of demands without a row in Electricity_Scale', missing)
    for k, r in keys.items(): _put(es, r, d['elec'].get(k, np.zeros(10)), 4)
    assert es['A84'].value.startswith('Reference scenario: electricity generated')
    _put(es, 84, d['gen_twh'], 2)
    xr = wb['Exports_Reference']
    rows = {xr[f'A{r}'].value: r for r in range(5, 20) if xr[f'A{r}'].value}
    extra = [p for p, v in d['exports'].items() if p not in rows and max(v) > 1e-6]
    assert not extra, ('exports without a row in Exports_Reference', extra)
    for p, r in rows.items(): _put(xr, r, d['exports'].get(p, np.zeros(10)))


def write_diagnostic(wb):
    """Electricity generated in the two diagnostic cases (sheet Electricity_Scale, rows 85 and 88)."""
    es = wb['Electricity_Scale']
    for case, row, label in (('tn2_abn_nzd', 85, 'Net-zero abundance, diagnostic case'), ('tn2_abn_lcd', 88, 'Full abundance, diagnostic case')):
        assert es[f'A{row}'].value.startswith(label), es[f'A{row}'].value
        M = metrics(reader(case), devmap())
        _put(es, row, (M['gen'].sum() / 3.6).values, 2)


if __name__ == '__main__':
    wb = load_workbook(BOOK)
    if '--diagnostic' in sys.argv:
        write_diagnostic(wb)
    else:
        write_reference(wb, reference_inputs())
    wb.save(BOOK)
    print('wrote', BOOK, '- recalculate it before building the abundance cases')
