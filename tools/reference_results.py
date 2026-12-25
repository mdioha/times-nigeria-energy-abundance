#!/usr/bin/env python3
"""Result tables of the TIMES-Nigeria reference scenario (tn2_ref), written to an Excel workbook.

    python reference_results.py [<output workbook>]

Reads runs/tn2_ref/tn2_ref_data.dd and results/tn2_ref/solution.db3 (as written by TIMES-OS) from the model folder
above this one. Default output: results/TIMES-Nigeria_reference_results.xlsx.
"""
import os, re, sqlite3, sys
import numpy as np, pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from tn_results import RUNS, RES, ROOT, YEARS, POP, reader, devmap, metrics, gengroup
import openpyxl

CASE = 'tn2_ref'
GORDER = ['Gas, grid', 'Gas, captive', 'Gensets', 'Coal', 'Hydro', 'Solar PV, utility', 'Solar PV, off-grid', 'Solar thermal (CSP)', 'Wind', 'Nuclear',
          'Biomass', 'Biomass with capture (BECCS)', 'Hydrogen']
FUEL = {'BIOJET': 'Biofuels', 'BIOETH': 'Biofuels', 'BIODSL': 'Biofuels', 'BIOMSW': 'Biomass, modern', 'BIOWOO': 'Biomass, modern',
        'BIOAGR': 'Biomass, modern', 'BIOGAS': 'Biogas', 'COAHRD': 'Coal', 'DELC': 'Electricity', 'DELH': 'Electricity', 'GASCOM': 'Natural gas',
        'GASFDS': 'Natural gas (feedstock)', 'HYDGEN': 'Hydrogen', 'OILDSL': 'Diesel', 'OILGEN': 'Gasoline', 'OILHFO': 'Fuel oil',
        'OILJET': 'Jet fuel', 'OILKER': 'Kerosene', 'OILLPG': 'LPG', 'OILNEU': 'Oil (non-energy)'}
piv = lambda q: q.groupby('y').x.sum().reindex(YEARS).fillna(0)
DD = open(os.path.join(RUNS, CASE, f'{CASE}_data.dd')).read().splitlines()
DB = os.path.join(RES, CASE, 'solution.db3')


def dd_param(head):
    i = DD.index(head) + 1; out = []
    while i < len(DD) and not re.match(r'^\s*/;?\s*$', DD[i]):
        s = DD[i].strip()
        if s: out.append((re.findall(r"'([^']*)'", s), s.rsplit(None, 1)[-1]))
        i += 1
    return out


def dd_coef(pat):
    for line in DD:
        if re.search(pat, line): return float(line.split()[-1])
    return 0.0


def capacity():
    """Installed capacity: residual stock (interpolated) plus new build within its technical life, GW."""
    resid = {}
    for p_, v in dd_param("PRC_RESID ' '/"): resid.setdefault(p_[2], {})[int(p_[1])] = float(v)
    life = {p_[2]: float(v) for p_, v in dd_param("NCAP_TLIFE ' '/")}
    nc = pd.DataFrame(sqlite3.connect(DB).execute('select d1,d2,level from VAR_NCAP').fetchall(), columns=['v', 'p', 'x']); nc['v'] = nc.v.astype(int)
    rows = []
    for p, pts in resid.items():
        ys = sorted(pts)
        for y in YEARS:
            rows.append((p, y, pts[ys[0]] if y < ys[0] else (0.0 if y > ys[-1] else float(np.interp(y, ys, [pts[k] for k in ys])))))
    for r_ in nc.itertuples():
        for y in YEARS:
            if r_.v <= y < r_.v + life.get(r_.p, 30): rows.append((r_.p, y, r_.x))
    return pd.DataFrame(rows, columns=['p', 'y', 'gw']).groupby(['p', 'y']).gw.sum().unstack().reindex(columns=YEARS).fillna(0)


def src(p):
    if p.startswith('MINCOA'): return 'Coal'
    if p.startswith(('MINOIL', 'IMPOIL', 'EXPOIL')): return 'Oil'
    if p.startswith(('MINGAS', 'MINLPG', 'EXPGAS')): return 'Gas'
    if p.startswith(('MINBIO', 'IMPBIO')): return 'Biomass'
    return 'Other: ' + p


# ---------------------------------------------------------------- tables
R = reader(CASE); DM = devmap(); M = metrics(R, DM); f = R['fl']; CAP = capacity()
SUP = {r[0]: r[2] for r in openpyxl.load_workbook(os.path.join(ROOT, 'supply', 'Supply_Analysis.xlsx'), data_only=True, read_only=True)['Model Inputs'].iter_rows(values_only=True) if r and r[0]}
PWR = {r[0]: r[2] for r in openpyxl.load_workbook(os.path.join(ROOT, 'supply', 'Power_Analysis.xlsx'), data_only=True, read_only=True)['Model Inputs'].iter_rows(values_only=True) if r and r[0]}
capgroup = lambda p: 'Batteries' if p.startswith('EBAT') else gengroup(p)
T = {}
sup = f[(f.dir == 'OUT') & f.p.str.match(r'^(MIN|IMP)') & ~f.c.isin(['TOTCDR', 'NUCURN'])].copy(); sup['s'] = sup.p.map(src)
exp_ = f[(f.dir == 'IN') & f.p.str.startswith('EXP')].copy(); exp_['s'] = exp_.p.map(src)
pe = sup.groupby(['s', 'y']).x.sum().unstack().reindex(columns=YEARS).fillna(0).sub(exp_.groupby(['s', 'y']).x.sum().unstack().reindex(columns=YEARS).fillna(0), fill_value=0)
pe.loc['Biomass, traditional'] = M['trad']; pe.loc['Biomass'] = pe.loc['Biomass'] - M['trad']; pe = pe.rename(index={'Biomass': 'Biomass, modern'})
for k, pat in (('Hydro', '^EHYD'), ('Solar PV', '^E(SOLUPV|OFFSOL|OFFSOB)'), ('Wind', '^EWIN')): pe.loc[k] = piv(f[(f.dir == 'OUT') & f.p.str.match(pat)])
pe.loc['Solar thermal (CSP)'] = piv(f[(f.dir == 'OUT') & f.p.str.startswith('ESOLCSP')]) / 0.33
pe.loc['Nuclear'] = piv(f[(f.dir == 'OUT') & f.p.str.startswith('ENUC')]) / 0.33
pe.loc['Solar water heating'] = piv(f[(f.dir == 'OUT') & f.p.str.match(r'^RWH[RU]SOL')])
PE_ORDER = ['Oil', 'Gas', 'Coal', 'Biomass, modern', 'Biomass, traditional', 'Hydro', 'Solar PV', 'Solar thermal (CSP)', 'Solar water heating', 'Wind', 'Nuclear']
T['pe'] = pe.loc[PE_ORDER]
g = M['gen'].groupby(gengroup).sum() / 3.6; T['gen'] = g.loc[[i for i in GORDER if i in g.index]]
cp = CAP[[p.startswith('E') and not capgroup(p).startswith('Other') for p in CAP.index]].groupby(capgroup).sum()
T['cap'] = cp.loc[[i for i in GORDER + ['Batteries'] if i in cp.index]]
# Electricity demand not served (DELCUNS00 for businesses, DELHUNS00 for households) while generators retire, 2025-2035. It is
# reported apart and left out of final energy. The business shortfall is shared among the sectors that use
# business electricity in proportion to their use.
UNS_C = piv(f[(f.p == 'DELCUNS00') & (f.dir == 'OUT')]); UNS_H = piv(f[(f.p == 'DELHUNS00') & (f.dir == 'OUT')])
_dv = f[(f.dir == 'IN') & (f.c == 'DELC') & f.p.isin(DM)].copy()
_dv['sec'] = _dv.p.map(DM).str[0].map({'I': 'Industry', 'T': 'Transport', 'C': 'Services', 'A': 'Agriculture'})
_sh = _dv.groupby(['sec', 'y']).x.sum().unstack().reindex(columns=YEARS).fillna(0)
_sh = _sh / _sh.sum()
fes = M['fem'].loc[['Industry', 'Transport', 'Households', 'Services', 'Agriculture', 'Non-energy']].copy()
for sec in _sh.index: fes.loc[sec] -= _sh.loc[sec] * UNS_C
fes.loc['Households'] -= UNS_H
T['fes'] = fes
fef = M['fec'].groupby(lambda k: FUEL.get(k, k)).sum()
fef.loc['Electricity'] -= UNS_C + UNS_H
T['fef'] = fef
ELC_DEM = M['fec'].loc[['DELC', 'DELH']].sum()
T['elc'] = pd.DataFrame({'Electricity demand at the point of use': ELC_DEM, 'Electricity delivered': ELC_DEM - UNS_C - UNS_H,
                         'Demand not served, businesses': UNS_C, 'Demand not served, households': UNS_H}).T
net = M['net']
T['em'] = pd.DataFrame({'CO2, gross (Mt)': net.loc['TOTCO2'] / 1000, 'CH4 (kt)': net.loc['TOTCH4'], 'N2O (kt)': net.loc['TOTN2O'],
                        'CO2 removed from the air, DAC and BECCS (Mt)': (net.loc['TOTCDR'] if 'TOTCDR' in net.index else 0) / 1000,
                        'Memo: CO2 from flaring avoided by flare gas capture (Mt)': piv(f[(f.p == 'MINGASFLR1') & (f.dir == 'OUT')]) * SUP['FLR_CO2'] / 1000}).T.fillna(0)
sp = {}
GASLAB = {'MINGASNAT0': 'Gas, exports under contract (MINGASNAT0)', 'MINGASNAT1': 'Gas, current domestic supply (MINGASNAT1)',
          'MINGASNAT2': 'Gas, planned new projects (MINGASNAT2)', 'MINGASNAT3': 'Gas, further projects beyond the planned production ceiling (MINGASNAT3)',
          'MINGASFLR1': 'Gas, flare gas captured (MINGASFLR1)'}
CRDLAB = {'MINOILCRD1': 'Crude, fields producing today (MINOILCRD1)', 'MINOILCRD2': 'Crude, new developments (MINOILCRD2)',
          'MINOILCRD3': 'Crude, further developments beyond the production ceiling (MINOILCRD3)'}
for k, lab in GASLAB.items(): sp[lab] = piv(f[(f.p == k) & (f.dir == 'OUT')])
sp['Gas production, total'] = sum(sp[k] for k in GASLAB.values())
sp['Gas handled (gas sold and the LPG stripped from it)'] = piv(f[f.p.isin(['GASPRC00', 'GASPRC01']) & (f.dir == 'OUT')])
LPG_R = SUP['LPG_R']; LPG_R2 = SUP['LPG_R2']
sp['LNG exports (gas input)'] = piv(f[(f.p == 'EXPGASLNG1') & (f.dir == 'IN')])
sp['LPG stripped from gas sold'] = piv(f[(f.p == 'LPGEXT01') & (f.dir == 'OUT')])
sp['LPG stripped by new gas-liquids units'] = piv(f[(f.p == 'LPGEXT02') & (f.dir == 'OUT')])
sp['LPG from flare gas capture'] = piv(f[(f.p == 'MINGASFLR1') & (f.c == 'OILLPG')])
sp['Lean gas from flare gas capture'] = piv(f[(f.p == 'MINGASFLR1') & (f.c == 'GASNAT')])
sp['LPG from refineries'] = piv(f[f.p.str.startswith('REF') & (f.c == 'OILLPG') & (f.dir == 'OUT')])
sp['LPG imports'] = piv(f[(f.p == 'IMPOILLPG1') & (f.dir == 'OUT')])
for k, lab in CRDLAB.items(): sp[lab] = piv(f[(f.p == k) & (f.dir == 'OUT')])
sp['Crude production, total'] = sum(sp[k] for k in CRDLAB.values())
sp['Crude refined'] = piv(f[f.p.str.startswith('REF') & (f.c == 'OILCRD') & (f.dir == 'IN')])
sp['Crude exports'] = piv(f[(f.p == 'EXPOILCRD1') & (f.dir == 'IN')])
sp['Refined product exports'] = piv(f[f.p.str.match(r'^EXPOIL(?!CRD)') & (f.dir == 'IN')])
sp['Refined product imports'] = piv(f[f.p.str.startswith('IMPOIL') & (f.dir == 'OUT')])
sp['Coal production'] = piv(f[f.p.str.startswith('MINCOA') & (f.dir == 'OUT')])
sp['Hydrogen production'] = piv(f[f.p.isin(['HYDELZ01', 'HYDSMR01']) & (f.c == 'HYDGEN')])
sp['Primary steel (Mt)'] = piv(f[f.p.isin(['I16BFB01', 'I16DRG01', 'I16DRH01']) & (f.c == 'I16')])
T['sup'] = pd.DataFrame(sp).T
con = sqlite3.connect(DB)
act = pd.DataFrame(con.execute('select d1,d3,sum(level) from VAR_ACT group by d1,d3').fetchall(), columns=['y', 'p', 'x']); act['y'] = act.y.astype(int)
pa = lambda p: act[act.p == p].groupby('y').x.sum().reindex(YEARS).fillna(0)
bec = piv(f[(f.p == 'EBIOCCS01') & (f.c == 'ELCGEN')]) * dd_coef(r"'EBIOCCS01'\.'ACT'\.'TOTCDR'")
stor = {'Gas power with capture': piv(f[(f.p == 'EGASCCS01') & (f.c == 'ELCGEN')]) * dd_coef(r"'EGASCCS01'\.'ACT'\.'TOTCO2S'"),
        'Hydrogen from gas with capture': piv(f[(f.p == 'HYDSMR01') & (f.c == 'HYDGEN')]) * dd_coef(r"'HYDSMR01'\.'ACT'\.'TOTCO2S'"),
        'BECCS': bec, 'Direct air capture, high temperature': pa('DACHT01') * dd_coef(r"'DACHT01'\.'ACT'\.'TOTCO2S'"), 'Direct air capture, low temperature': pa('DACLT01')}
T['co2s'] = pd.DataFrame({k + ' (Mt stored)': v / 1000 for k, v in stor.items()}).T
cols = [r[1] for r in con.execute("pragma table_info(EQG_COMBAL)")]
d = pd.DataFrame(con.execute("select * from EQG_COMBAL").fetchall(), columns=cols); dc = [x for x in cols if x.startswith('d')]
d = d[d[dc[2]].isin(['ELCGEN', 'ELCOFF', 'ELCOFH'])]; d['y'] = d[dc[1]].astype(int)
SURPLUS = d.groupby('y')['level'].sum().reindex(YEARS).fillna(0) / 3.6
# capacity ceilings (CAP_BND UP) of power plants and batteries
ub, head = {}, None
for s in DD:
    if re.match(r"^[A-Z_]+\s+' '/", s): head = s.split()[0]
    if head == 'CAP_BND' and re.search(r"'E\w+'\.'UP'", s):
        k = re.findall(r"'([^']*)'", s); ub.setdefault(k[2], {})[int(k[1])] = float(s.rsplit(None, 1)[-1])
LIM = [(p, capgroup(p), y, round(CAP.loc[p, y] if p in CAP.index else 0, 2), yv[y]) for p, yv in sorted(ub.items()) for y in (2030, 2040, 2050, 2060, 2070) if y in yv and 0.5 < yv[y] < 999]
OBJ = R['obj']
GAP = float((pe.sum() - M['tpes']).abs().max())
# Accounting offset (ZZOFFSET01: a fixed $60 billion a year that keeps yearly running costs positive; it changes no decision).
# Its discounted value is taken out of the objective to report the system cost.
def _param_years(name):
    i = DD.index(f"{name} ' '/") + 1; out = {}
    while not re.match(r'^\s*/;?\s*$', DD[i]):
        for a, b in re.findall(r"'(\d{4})' (\d{4})", DD[i]): out[int(a)] = int(b)
        i += 1
    return out
BY, EY = _param_years('B'), _param_years('E')
DRATE = float(re.findall(r"MUSD24' ([0-9.]+)", DD[DD.index("G_DRATE ' '/") + 1])[0])
OFFSET_COST = {int(y): float(v) for y, v in re.findall(r"'NGA'\.'(\d{4})'\.'ZZOFFSET01'\.'ZZOFFS'\.'ANNUAL'\.'NGA'\.'IMP'\.'MUSD24' ([0-9.]+)", '\n'.join(DD))}
_oa = pa('ZZOFFSET01')
assert len(OFFSET_COST) == 10 and all(abs(_oa[t] - 1) < 1e-9 for t in YEARS), (OFFSET_COST, _oa.tolist())
OFFSET_PV = sum(OFFSET_COST[t] * _oa[t] / (1 + DRATE) ** (y - 2025) for t in YEARS for y in range(BY[t], EY[t] + 1))
SYSCOST = OBJ - OFFSET_PV
OBJPARTS = {k: v for k, v in con.execute("select d1, level from VAR_OBJ").fetchall()}
# 2025 calibration: observed quantity, model value
_pj_bscf = SUP['GAS1_VOL'] / 780.62
gridgen = piv(f[(f.dir == 'OUT') & (f.c == 'ELCGEN') & f.p.str.match(r'^E(?!BAT)')])
gasuse = lambda y, pats: f[(f.y == y) & (f.dir == 'IN') & (f.c == 'GASNAT') & f.p.str.match(pats)].x.sum()
_ch4 = lambda p: float(re.search(rf"'{p}'\.'ACT'\.'TOTCH4'\.'ANNUAL' ([0-9.eE+-]+)", '\n'.join(DD)).group(1))
UPCH4 = sum(pa(p) * _ch4(p) for p in ('OILPRC00', 'OILPRC01', 'GASPRC00', 'GASPRC01'))
CAL = [  # indicator, unit, observed, source, model, tolerance, note
    ('Grid generation', 'TWh', PWR['GEN_2025_PJ'] / 3.6, 'NERC (Power_Analysis.xlsx)', gridgen[2025] / 3.6, 0.05, ''),
    ('Gasoline used, all uses', 'PJ', 50e6 * 365 * 32.8e-9, 'NMDPRA 2025 benchmark, 50 million litres a day', piv(f[(f.c == 'OILGEN') & (f.dir == 'IN')])[2025], 0.05, 'Generators take the gasoline left after transport, industry and agriculture'),
    ('Diesel used, all uses', 'PJ', 16e6 * 365 * 36.0e-9, 'NMDPRA, 16 million litres a day', piv(f[(f.c == 'OILDSL') & (f.dir == 'IN')])[2025], 0.05, ''),
    ('Crude oil and condensate produced', 'PJ', 1.64e6 * 365 * 6.12e-6, 'NUPRC, 1.64 million barrels a day', sp['Crude production, total'][2025], 0.05, ''),
    ('Crude refined in Nigeria', 'thousand bbl/day', 360.0, 'Energy Institute (2026)', sp['Crude refined'][2025] / (365 * 6.12e-6) / 1000, 0.05, ''),
    ('Gas exported', 'PJ', 942.74 * _pj_bscf, 'NUPRC 2025 gas data', sp['LNG exports (gas input)'][2025], 0.05, ''),
    ('Gas supplied to the domestic market', 'PJ', 780.62 * _pj_bscf, 'NUPRC 2025 gas data', gasuse(2025, r'^(?!EXP|LPGEXT)'), 0.10,
     "NUPRC's domestic sales include gas to processing plants, gas-to-liquids and pipeline fuel that the model does not represent as demands"),
    ('Gas used in the domestic market, NMDPRA', 'PJ', 1.646 * 365 * _pj_bscf, 'NMDPRA, November 2025: power 0.645, commercial 0.581, gas-based industries 0.420 bscf a day', gasuse(2025, r'^(?!EXP|LPGEXT)'), 0.10,
     'One month, annualized'),
    ('  of which power stations', 'PJ', 0.645 * 365 * _pj_bscf, 'NMDPRA, November 2025', gasuse(2025, r'^EGAS'), 0.10, 'One month, annualized'),
    ('LPG used', 'PJ', SUP['LPG_USE_2025'], 'NMDPRA 2025 monthly data', sp['LPG stripped from gas sold'][2025] + sp['LPG from flare gas capture'][2025] + sp['LPG from refineries'][2025] + sp['LPG imports'][2025], 0.05, '2025 LPG shares of the demand analyses scaled to this'),
    ('LPG imported', 'PJ', SUP['LPG_USE_2025'] - SUP['LPG_LOCAL_2025'], 'NMDPRA 2025 monthly data', sp['LPG imports'][2025], 0.05, ''),
    ('Methane from oil and gas operations', 'kt', 1794.0, 'CATF and Carbon Limits (2026)', UPCH4[2025], 0.10, "Gas not represented as demand carries no methane in the model"),
]
# user constraints: binding years
_v = pd.DataFrame(con.execute('select d0, d2, marginal from VAR_UCRT').fetchall(), columns=['uc', 'y', 'm'])
_e = pd.DataFrame(con.execute('select d2, d1, marginal from EQE_UCRT').fetchall(), columns=['uc', 'y', 'm'])
_u = pd.concat([_v, _e]); _u['y'] = _u.y.astype(int)
BIND = {uc: sorted(set(g[g.m.abs() > 1e-6].y)) for uc, g in _u.groupby('uc')}

# ---------------------------------------------------------------- workbook
def write(out):
    wb = Workbook(); F = lambda **k: Font(name='Arial', **{'size': 10, **k})
    thin = Side(style='thin', color='000000'); LINE = Border(top=thin, bottom=thin)
    YC = {y: 3 + i for i, y in enumerate(YEARS)}

    def header(ws, r, a, b):
        for cc, v in [(1, a), (2, b)] + [(c_, str(y)) for y, c_ in YC.items()]:
            x = ws.cell(r, cc, v); x.font = F(bold=True); x.border = LINE

    def widths(ws, b=44):
        ws.column_dimensions['A'].width = 34; ws.column_dimensions['B'].width = b
        for cc in YC.values(): ws.column_dimensions[CL(cc)].width = 10

    def sheet(name, title, t, fmt='#,##0', total=True, note='', after=None):
        ws = wb.create_sheet(name); ws.cell(1, 1, title).font = F(bold=True, size=12); ws.cell(2, 1, note).font = F(italic=True)
        header(ws, 4, 'Item', 'Unit'); r = 5; r0 = r
        unit = title.rsplit(', ', 1)[-1]
        for item, row in t.iterrows():
            ws.cell(r, 1, item).font = F(); ws.cell(r, 2, unit if total else '').font = F()
            for y, cc in YC.items():
                x = ws.cell(r, cc, round(float(row[y]), 3)); x.font = F(); x.number_format = fmt
            r += 1
        if total:
            ws.cell(r, 1, 'Total').font = F(bold=True); ws.cell(r, 2, unit).font = F(bold=True)
            for cc in range(1, 3 + len(YEARS)): ws.cell(r, cc).border = Border(top=thin)
            for y, cc in YC.items():
                x = ws.cell(r, cc, f'=SUM({CL(cc)}{r0}:{CL(cc)}{r - 1})'); x.font = F(bold=True); x.number_format = fmt
            r += 1
        if after: r = after(ws, r)
        widths(ws, 16); ws.freeze_panes = 'C5'
        return ws

    ws = wb.active; ws.title = 'README'
    L = [('TIMES-Nigeria: results of the reference scenario (tn2_ref)', dict(bold=True, size=14)), ('', {}),
         (f'System cost: {SYSCOST:,.2f} million $ of 2024, discounted to 2025 at 10% a year: the solver objective ({OBJ:,.2f}, TIMES-OS with HiGHS) less the discounted accounting offset ({OFFSET_PV:,.2f}).', {}),
         ('The accounting offset (process ZZOFFSET01) adds the same fixed amount, $60 billion a year, to every year so that yearly running costs, net of export income, stay positive; it changes no decision of the model.', {}),
         ('Built by tools/reference_results.py from runs/tn2_ref/tn2_ref_data.dd and results/tn2_ref/solution.db3. The model documentation (Dioha, 2026, https://doi.org/10.5281/zenodo.25461659) describes the scenario.', {}),
         ('', {}), ('Units and definitions', dict(bold=True)),
         ('Energy in PJ unless stated; electricity in TWh; capacity in GW (existing stock plus new build within its technical life); CO2 in Mt; CH4 and N2O in kt. The three gases are reported separately.', {}),
         ('Primary energy, physical energy content (UN International Recommendations for Energy Statistics): production and imports less exports of fuels; electricity as generated for hydro, wind and solar PV; heat for nuclear and solar thermal (CSP), taken as electricity ÷ 0.33; heat delivered by solar water heaters.', {}),
         ('Modern primary energy: primary energy less the wood (including wood made into charcoal) and crop residues used in households, services and agriculture (traditional biomass).', {}),
         ('Final energy excludes traditional biomass in households, services and agriculture, and electricity demand that is not served (2025-2035, while generators retire; sheet Electricity). Non-energy covers bitumen, lubricants, chemical feedstock and other non-energy use.', {}),
         ('Gas: steps 0-2 lie within the field deliverability ceiling set from 2P reserves; step 3 is gas from further projects beyond that ceiling. Cumulative production is compared with 2P reserves on sheet Checks. Flare gas captured (from 2030, at most the volume of the projects permitted in December 2025) counts as gas production: its LPG and lean gas are supplied to the market, and the CO2 of the flaring avoided is taken off the flaring CO2 of crude handling.', {}),
         ('Population: demand/Industry_Analysis.xlsx, sheet Base Macro Data (UN World Population Prospects).', {}),
         (f'Grid electricity produced but not used (surplus in the electricity balance): {SURPLUS[2070]:.0f} TWh in 2070, {100 * SURPLUS[2070] / T["gen"][2070].sum():.0f}% of generation. Generation figures include it.', {}),
         ('', {}), ('Sheets: Key_Indicators, Primary_Energy, Final_Energy_Sector, Final_Energy_Fuel, Electricity, Generation, Capacity, Power_Limits, Emissions, CO2_Storage, Oil_Gas, Calibration_2025, Constraints, Checks.', {})]
    for i, (t, k) in enumerate(L, 1):
        x = ws.cell(i, 1, t); x.font = F(**k); x.alignment = Alignment(wrap_text=True, vertical='top')
    ws.column_dimensions['A'].width = 150

    ws = wb.create_sheet('Key_Indicators'); ws.cell(1, 1, 'Key indicators, reference scenario').font = F(bold=True, size=12)
    ws.cell(2, 1, 'Per-person rows are formulas (PJ ÷ million people = GJ per person).').font = F(italic=True)
    header(ws, 4, 'Indicator', 'Unit'); rows = {}; r = [5]

    def put(label, unit, vals=None, formula=None, fmt='#,##0'):
        rr = r[0]; ws.cell(rr, 1, label).font = F(); ws.cell(rr, 2, unit).font = F()
        for y, cc in YC.items():
            x = ws.cell(rr, cc, formula(cc) if formula else round(float(vals[y]), 3)); x.font = F(); x.number_format = fmt
        rows[label] = rr; r[0] += 1
    put('Population', 'million', POP, fmt='#,##0.0')
    put('Primary energy, including traditional biomass', 'PJ', M['tpes'])
    put('Modern primary energy', 'PJ', M['mod'])
    pr = rows['Population']
    put('Primary energy per person, including traditional biomass', 'GJ', formula=lambda cc: f"={CL(cc)}{rows['Primary energy, including traditional biomass']}/{CL(cc)}{pr}", fmt='0.0')
    put('Modern primary energy per person', 'GJ', formula=lambda cc: f"={CL(cc)}{rows['Modern primary energy']}/{CL(cc)}{pr}", fmt='0.0')
    put('Final energy, modern (delivered)', 'PJ', T['fes'].sum())
    put('Electricity demand not served', 'PJ', UNS_C + UNS_H, fmt='#,##0.0')
    put('Electricity generation', 'TWh', T['gen'].sum())
    put('Electricity generation per person', 'kWh', formula=lambda cc: f"={CL(cc)}{rows['Electricity generation']}/{CL(cc)}{pr}*1000")
    put('Installed generating capacity, excluding batteries', 'GW', T['cap'].drop('Batteries', errors='ignore').sum(), fmt='#,##0.0')
    put('CO2, gross', 'Mt', T['em'].loc['CO2, gross (Mt)'], fmt='#,##0.0')
    put('CH4', 'kt', T['em'].loc['CH4 (kt)'])
    put('N2O', 'kt', T['em'].loc['N2O (kt)'], fmt='0.0')
    put('Natural gas production', 'PJ', T['sup'].loc['Gas production, total'])
    put('  of which flare gas captured', 'PJ', T['sup'].loc[GASLAB['MINGASFLR1']])
    put('Crude oil production', 'PJ', T['sup'].loc['Crude production, total'])
    widths(ws, 10); ws.column_dimensions['A'].width = 56; ws.freeze_panes = 'C5'

    sheet('Primary_Energy', 'Primary energy by source, PJ', T['pe'],
          note='Physical energy content. Oil, gas, coal: production + imports − exports. Nuclear and CSP: electricity ÷ 0.33. Hydro, wind, solar PV: electricity. Solar water heating: heat delivered.')
    sheet('Final_Energy_Sector', 'Final energy by sector, PJ', T['fes'], note='Excludes traditional biomass in households, services and agriculture.')
    sheet('Final_Energy_Fuel', 'Final energy by fuel, PJ', T['fef'], note='Excludes traditional biomass in households, services and agriculture, and electricity demand not served.')
    sheet('Electricity', 'Electricity at the point of use, PJ', T['elc'], fmt='#,##0.0', total=False,
          note='Demand not served: allowed while gasoline and diesel generators retire, falling in a straight line from its 2025 level to zero in 2040 (documentation Section 7.2).')

    def surplus_row(ws, r):
        ws.cell(r, 1, 'of which surplus, not used').font = F(italic=True); ws.cell(r, 2, 'TWh').font = F(italic=True)
        for y, cc in YC.items():
            x = ws.cell(r, cc, round(float(SURPLUS[y]), 3)); x.font = F(italic=True); x.number_format = '#,##0'
        return r + 1
    sheet('Generation', 'Electricity generation by source, TWh', T['gen'], note='Grid, captive and off-grid generation; batteries excluded.', after=surplus_row)
    sheet('Capacity', 'Installed capacity, GW', T['cap'], fmt='#,##0.0', note='Existing stock plus new build within its technical life. The total includes batteries (GW of output).')

    ws = wb.create_sheet('Power_Limits'); ws.cell(1, 1, 'Installed capacity against the capacity ceiling, GW').font = F(bold=True, size=12)
    ws.cell(2, 1, 'Ceilings: CAP_BND UP in the run file (Dioha, Edomah and Odarno, 2026, limits; documentation Section 7.4). "At ceiling" = capacity at least 99% of the ceiling.').font = F(italic=True)
    hd = ['Technology', 'Group'] + [f'{y} {k}' for y in (2030, 2040, 2050, 2060, 2070) for k in ('capacity', 'ceiling', 'at ceiling')]
    for j, h in enumerate(hd, 1):
        x = ws.cell(4, j, h); x.font = F(bold=True); x.border = LINE; x.alignment = Alignment(wrap_text=True)
    r = 5
    lim = pd.DataFrame(LIM, columns=['p', 'group', 'y', 'cap', 'ub'])
    for p, gq in lim.groupby('p'):
        ws.cell(r, 1, p).font = F(); ws.cell(r, 2, gq.group.iloc[0]).font = F()
        for k, y in enumerate((2030, 2040, 2050, 2060, 2070)):
            q = gq[gq.y == y]
            if len(q):
                col = 3 + 3 * k
                ws.cell(r, col, float(q.cap.iloc[0])).number_format = '#,##0.0'; ws.cell(r, col + 1, float(q.ub.iloc[0])).number_format = '#,##0.0'
                ws.cell(r, col + 2, f'=IF({CL(col)}{r}>=0.99*{CL(col + 1)}{r},"yes","")')
                for jj in range(3): ws.cell(r, col + jj).font = F()
        r += 1
    ws.column_dimensions['A'].width = 13; ws.column_dimensions['B'].width = 20
    for j in range(3, len(hd) + 1): ws.column_dimensions[CL(j)].width = 10
    ws.freeze_panes = 'C5'

    sheet('Emissions', 'Emissions by gas, units in row label', T['em'], fmt='#,##0.0', total=False, note='CO2 is gross; removals from the air shown separately.')
    sheet('CO2_Storage', 'Carbon dioxide stored underground, by source, Mt', T['co2s'], fmt='#,##0.0')
    sheet('Oil_Gas', 'Fuel supply and trade, PJ', T['sup'], total=False,
          note='Gas steps 0-2 and crude steps 1-2 lie within the production ceilings (Supply_Analysis.xlsx); step 3 of each is further development beyond the ceiling, not beyond 2P reserves (sheet Checks). LNG exports: gas fed to liquefaction. Flare gas captured is split into LPG and lean gas. Primary steel in Mt.')

    ws = wb.create_sheet('Calibration_2025'); ws.cell(1, 1, 'Base-year calibration: 2025 observed against the model').font = F(bold=True, size=12)
    ws.cell(2, 1, 'Deviation = model / observed - 1. Within tolerance: |deviation| at most the tolerance.').font = F(italic=True)
    hd = ['Indicator', 'Unit', 'Observed', 'Source', 'Model', 'Deviation', 'Tolerance', 'Within tolerance', 'Note']
    for j, h in enumerate(hd, 1):
        x = ws.cell(4, j, h); x.font = F(bold=True); x.border = LINE
    for i, (ind, unit, obs, src_, mod, tol, note) in enumerate(CAL, 5):
        for j, v in enumerate([ind, unit, round(obs, 2), src_, round(float(mod), 2), f'=E{i}/C{i}-1', tol, f'=IF(ABS(F{i})<=G{i},"yes","no")', note], 1):
            x = ws.cell(i, j, v); x.font = F()
            if j in (3, 5): x.number_format = '#,##0.0'
            if j in (6, 7): x.number_format = '0.0%'
    for j, w in enumerate([40, 16, 11, 52, 11, 10, 10, 10, 70], 1): ws.column_dimensions[CL(j)].width = w

    ws = wb.create_sheet('Constraints'); ws.cell(1, 1, 'User constraints of the reference scenario and the years in which they bind').font = F(bold=True, size=12)
    ws.cell(2, 1, 'Binding: the constraint has a nonzero shadow price in that year. Values are in the run file and the documentation (Sections 5-8).').font = F(italic=True)
    UCD = [('UC_GASSHARE', 'Gas (grid and captive) at most a share of all electricity generated', 'Scen_BAU_Bounds'),
           ('UC_GRIDGASSHARE', 'Grid gas at most a share of all electricity generated', 'Scen_BAU_Bounds'),
           ('UC_CAPTSHARE', 'Captive gas at most a share of all electricity generated', 'Scen_BAU_Bounds'),
           ('UC_HYDSHARE', 'Hydro at most a share of all electricity generated', 'Scen_BAU_Bounds'),
           ('UC_PETROLSETS', 'Petrol generators at least a share of all electricity generated', 'Scen_BAU_Bounds'),
           ('UC_DIESELSETS', 'Diesel generators at least a share of all electricity generated', 'Scen_BAU_Bounds'),
           ('UC_REPLSHARE', 'Generators plus off-grid solar at least a share of all electricity generated', 'Scen_BAU_Bounds'),
           ('UC_OFFSOLAR', 'Off-grid solar at most a share of electricity delivered', 'Scen_BAU_Bounds'),
           ('UC_GRIDSHARE', 'Grid at least half of electricity delivered', 'Scen_PWR_Demand'),
           ('UC_GASCAP', 'New combined-cycle and captive gas capacity within the combined-cycle ceiling', 'Scen_PWR_Demand'),
           ('UC_BIOCAP', 'New biomass plants with and without capture within the biomass ceiling', 'Scen_PWR_Demand'),
           ('UC_DACGROW', 'Direct air capture within its build-up path', 'Scen_PWR_Demand'),
           ('UC_LPGREC', 'LPG stripped by existing gas plants at most the 2025 recovery rate times gas handled', 'Scen_SUP_Limits'),
           ('UC_LPGDEEP', 'LPG stripped by new gas-liquids units at most the extra recovery rate times gas handled', 'Scen_SUP_Limits'),
           ('UC_CRUDEXP', 'Crude and product exports at most the crude within the production ceiling', 'Scen_SUP_Limits'),
           ('UC_FLRGAS', 'Flare gas captured at most the gas flared on crude handling', 'Scen_SUP_Limits')]
    for j, h in enumerate(['Constraint', 'Rule', 'File', 'Binding in'], 1):
        x = ws.cell(4, j, h); x.font = F(bold=True); x.border = LINE
    for i, (uc, d_, fl_) in enumerate(UCD, 5):
        for j, v in enumerate([uc, d_, fl_, ', '.join(str(y) for y in BIND.get(uc, [])) or 'none'], 1): ws.cell(i, j, v).font = F()
    for j, w in enumerate([18, 80, 18, 60], 1): ws.column_dimensions[CL(j)].width = w

    ws = wb.create_sheet('Checks'); ws.cell(1, 1, 'Checks on the solved reference scenario').font = F(bold=True, size=12)
    s_ = T['sup']; g = T['gen']
    lpg_ok = float((T['sup'].loc['LPG stripped from gas sold'] - round(LPG_R, 6) * T['sup'].loc['Gas handled (gas sold and the LPG stripped from it)']).max())
    lpg2_ok = float((T['sup'].loc['LPG stripped by new gas-liquids units'] - round(LPG_R2 - LPG_R, 6) * T['sup'].loc['Gas handled (gas sold and the LPG stripped from it)']).max())
    imp_late = float(sum(float(T['sup'].loc['LPG imports'][y]) for y in range(2040, 2071, 5)))
    flr_ok = float((T['sup'].loc[GASLAB['MINGASFLR1']] - SUP['FLR_GAS'] * pa('OILPRC00')).max())
    chk = [('Objective (million $ of 2024, discounted)', round(OBJ, 2)),
           ('Accounting offset, discounted (million $ of 2024)', round(OFFSET_PV, 2)),
           ('System cost: objective less the offset (million $ of 2024)', round(SYSCOST, 2)),
           ('LPG stripped less recovery rate x gas handled, largest (PJ, at most 0)', round(lpg_ok, 4)),
           ('LPG from new gas-liquids units less extra recovery rate x gas handled, largest (PJ, at most 0)', round(lpg2_ok, 4)),
           ('LPG imports 2040-2070, sum of the milestone years (PJ, should be 0)', round(imp_late, 4)),
           ('Flare gas captured less gas flared on crude handling, largest (PJ, at most 0)', round(flr_ok, 4)),
           ('Electricity demand not served, 2025 / 2030 / 2035 (PJ)', ' / '.join(f'{(UNS_C + UNS_H)[y]:.1f}' for y in (2025, 2030, 2035))),
           ('Primary energy: sum of sources minus total (PJ, should be 0)', round(GAP, 3)),
           ('Surplus electricity not used, 2070 (TWh)', round(SURPLUS[2070], 1)),
           ('Highest captive-gas share of generation', round(float((g.loc['Gas, captive'] / g.sum()).max()), 3)),
           ('Cumulative gas production 2025-2070 (EJ; 2P reserves 227 EJ)', round((s_.loc['Gas production, total'] * 5).sum() / 1000, 1)),
           ('Cumulative crude production 2025-2070 (EJ; 2P reserves 226.5 EJ)', round((s_.loc['Crude production, total'] * 5).sum() / 1000, 1)),
           ('Gas from further projects beyond the planned ceiling, cumulative (EJ)', round((s_.loc[GASLAB['MINGASNAT3']] * 5).sum() / 1000, 1)),
           ('Crude from further developments beyond the ceiling, cumulative (EJ)', round((s_.loc[CRDLAB['MINOILCRD3']] * 5).sum() / 1000, 1)),
           ('Flare gas captured, cumulative (EJ; part of gas production above)', round((s_.loc[GASLAB['MINGASFLR1']] * 5).sum() / 1000, 1)),
           ('Power groups at their ceiling in 2070', ', '.join(sorted(set(lim.query('y==2070 and cap>=0.99*ub').group))))]
    for j, h in enumerate(('Check', 'Value'), 1):
        x = ws.cell(3, j, h); x.font = F(bold=True); x.border = LINE
    for i, (k, v) in enumerate(chk, 4):
        ws.cell(i, 1, k).font = F(); x = ws.cell(i, 2, v); x.font = F(); x.alignment = Alignment(wrap_text=True, horizontal='left')
        if isinstance(v, float): x.number_format = '#,##0.00' if abs(v) < 10 else '#,##0'
    ws.column_dimensions['A'].width = 62; ws.column_dimensions['B'].width = 60
    from us_spelling import normalize; normalize(wb, money=True); wb.properties.creator = "Michael O. Dioha"   # American spelling of labels and notes
    wb.save(out)


if __name__ == '__main__':
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(ROOT, 'results', 'TIMES-Nigeria_reference_results.xlsx')
    write(out)
    print('objective', round(OBJ, 2), 'offset', round(OFFSET_PV, 2), 'system cost', round(SYSCOST, 2), '| primary energy 2025/2070 PJ', round(M['tpes'][2025]), round(M['tpes'][2070]),
          '| modern GJ/person 2050/2070', round(M['mod'][2050] / POP[2050], 1), round(M['mod'][2070] / POP[2070], 1), '| wrote', out)
