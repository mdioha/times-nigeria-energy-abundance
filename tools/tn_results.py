"""Read TIMES-OS results of TIMES-Nigeria (results/<case>/solution.db3) into flows and summary metrics.

Flows: VAR_FLO where TIMES-OS reports it; otherwise rebuilt from VAR_ACT and the run file: the output of a
single-output process is its activity, and the outputs of a process with several are activity x their fixed output
shares (FLO_SHAR FX); inputs are activity / ACT_EFF, split by the fixed input shares (FLO_SHAR) where a process has
several inputs.
"""
import re, sqlite3, collections, sys
import numpy as np, pandas as pd

import os
HERE = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.dirname(HERE)
RUNS = os.path.join(ROOT, 'runs'); RES = os.path.join(ROOT, 'results')
YEARS = [2025, 2030, 2035, 2040, 2045, 2050, 2055, 2060, 2065, 2070]
# Population, million: demand/Industry_Analysis.xlsx, sheet Base Macro Data (UN World Population Prospects)
def _population():
    import openpyxl
    ws = openpyxl.load_workbook(os.path.join(ROOT, 'demand', 'Industry_Analysis.xlsx'), data_only=True, read_only=True)['Base Macro Data']
    rows = list(ws.iter_rows(values_only=True))
    head = next(r for r in rows if r and r[0] == 'Driver'); pop = next(r for r in rows if r and r[0] == 'Population')
    return pd.Series([float(pop[head.index(y)]) for y in YEARS], index=YEARS)
POP = _population()
HEADS = {'TOP': 'SET TOP', 'ACT_EFF': "ACT_EFF ' '/", 'FLO_SHAR': "FLO_SHAR ' '/"}


def parse_dd(case):
    L_ = open(f'{RUNS}/{case}/{case}_data.dd').read().splitlines()
    out = {}
    for k, h in HEADS.items():
        i = L_.index(h) + 1
        if L_[i].strip() == '/': i += 1
        rows = []
        while i < len(L_) and not re.match(r'^\s*/;?\s*$', L_[i]):
            s = L_[i].strip()
            if s: rows.append((re.findall(r"'([^']*)'", s), None if s.endswith("'") else s.rsplit(None, 1)[-1]))
            i += 1
        out[k] = rows
    return out


def reader(case):
    dd = parse_dd(case)
    top = collections.defaultdict(lambda: {'IN': [], 'OUT': []})
    for parts, _ in dd['TOP']: top[parts[1]][parts[3]].append(parts[2])
    eff, shar, sharfx = {}, {}, {}
    for parts, v in dd['ACT_EFF']: eff.setdefault(parts[2], {})[(parts[3], int(parts[1]))] = float(v)
    for parts, v in dd['FLO_SHAR']:
        shar.setdefault(parts[2], {})[(parts[3], int(parts[1]))] = float(v)
        if parts[-1] == 'FX': sharfx.setdefault(parts[2], {})[(parts[3], int(parts[1]))] = float(v)
    c = sqlite3.connect(f'{RES}/{case}/solution.db3')
    act = pd.DataFrame(c.execute('select d1,d3,sum(level) from VAR_ACT group by d1,d3').fetchall(), columns=['y', 'p', 'act']); act['y'] = act.y.astype(int)
    vflo = pd.DataFrame(c.execute('select d1,d3,d4,sum(level) from VAR_FLO group by d1,d3,d4').fetchall(), columns=['y', 'p', 'c', 'x']); vflo['y'] = vflo.y.astype(int)
    net = pd.DataFrame(c.execute('select d1,d2,level from VAR_COMNET').fetchall(), columns=['y', 'c', 'x']); net['y'] = net.y.astype(int)
    obj = c.execute('select level from OBJZ').fetchone()[0]

    def pick(d, key, y):
        ks = [k for k in d if k[0] == key]
        if not ks: return None
        ys = [k[1] for k in ks if k[1] <= y]
        return d[(key, max(ys) if ys else min(k[1] for k in ks))]
    have = set(zip(vflo.p, vflo.c)); rows = []
    for y, p, a in act.itertuples(index=False):
        ins, outs = top[p]['IN'], top[p]['OUT']
        if len(outs) == 1 and (p, outs[0]) not in have: rows.append((y, p, outs[0], 'OUT', a))
        elif len(outs) > 1 and not any((p, co) in have for co in outs):      # several outputs in fixed shares (flare gas capture: LPG and lean gas)
            for co in outs:
                s = pick(sharfx.get(p, {}), co, y)
                if s is not None: rows.append((y, p, co, 'OUT', a * s))
        if not ins or any((p, ci) in have for ci in ins): continue
        e = pick(eff.get(p, {}), 'ACT', y) or pick(eff.get(p, {}), f'{p}_NRGI', y) or (pick(eff.get(p, {}), ins[0], y) if len(ins) == 1 else None) or 1.0
        if len(ins) == 1: rows.append((y, p, ins[0], 'IN', a / e))
        else:
            for ci in ins:
                s = pick(shar.get(p, {}), ci, y)
                if s is not None: rows.append((y, p, ci, 'IN', a / e * s))
    for y, p, ci, x in vflo.itertuples(index=False):
        rows.append((y, p, ci, 'IN' if ci in top[p]['IN'] else 'OUT', x))
    fl = pd.DataFrame(rows, columns=['y', 'p', 'c', 'dir', 'x']); fl['y'] = fl.y.astype(int)
    return dict(fl=fl, net=net, obj=obj, top=top)


def devmap():
    sys.path.insert(0, HERE); import demand_side
    import openpyxl     # bitumen and lubricants (I15) exist only when built with their 2025 volumes, as build_workbooks.py does
    mi = {r[0]: r[2] for r in openpyxl.load_workbook(os.path.join(ROOT, 'supply', 'Supply_Analysis.xlsx'), data_only=True, read_only=True)['Model Inputs'].iter_rows(values_only=True) if r and r[0]}
    DS = demand_side.build(os.path.join(ROOT, 'demand'), (mi['NEU_BITUMEN_PJ'], mi['NEU_LUBES_PJ']), lpg2025=mi['LPG_USE_2025'])
    m = {d[0]: d[3] for d in DS['DEV_OLD'] + DS['DEV_NEW']}
    m.update({'I16BFB01': 'I16', 'I16DRG01': 'I16', 'I16DRH01': 'I16'})
    return m


def metrics(d, dm):
    f = d['fl']; Y = YEARS
    piv = lambda q: q.groupby('y').x.sum().reindex(Y).fillna(0)
    sup = f[(f.dir == 'OUT') & f.p.str.match(r'^(MIN|IMP)') & ~f.c.isin(['TOTCDR', 'NUCURN'])]     # uranium: nuclear is counted by its electricity
    exp_ = f[(f.dir == 'IN') & f.p.str.startswith('EXP')]
    # physical energy content (UN IRES): electricity is primary for hydro, wind and solar PV; heat for nuclear and solar thermal (CSP), taken as electricity / 0.33
    elo = f[(f.dir == 'OUT') & f.p.str.match(r'^E(HYD|SOLUPV|WIN|OFFSOL|OFFSOB)')]
    nuc = f[(f.dir == 'OUT') & f.p.str.match(r'^E(NUC|SOLCSP)')]
    swh = f[(f.dir == 'OUT') & f.p.str.match(r'^RWH[RU]SOL')]      # solar water heaters: heat is the primary form (UN IRES), counted 1:1
    tpes = piv(sup) - piv(exp_) + piv(elo) + piv(nuc) / 0.33 + piv(swh)
    dv = f[(f.dir == 'IN') & f.p.isin(dm) & ~f.c.isin(['RLEU', 'RLER'])].copy()
    dv['dem'] = dv.p.map(dm)
    dv['sec'] = np.where(dv.dem.isin(['I03', 'I15', 'I17']), 'Non-energy', dv.dem.str[0].map({'I': 'Industry', 'T': 'Transport', 'R': 'Households', 'C': 'Services', 'A': 'Agriculture'}))
    trad = dv.c.isin(['BIOWOO', 'BIOAGR']) & dv.sec.isin(['Households', 'Services', 'Agriculture'])
    fem = dv[~trad].groupby(['sec', 'y']).x.sum().unstack().reindex(columns=Y).fillna(0)
    fec = dv[~trad].groupby(['c', 'y']).x.sum().unstack().reindex(columns=Y).fillna(0)
    woo_all = piv(dv[dv.c == 'BIOWOO']); woo_tr = piv(dv[trad & (dv.c == 'BIOWOO')]); harv = piv(sup[sup.c == 'BIOFOR'])
    trad_p = harv * (woo_tr / woo_all.replace(0, np.nan)).fillna(0) + piv(dv[trad & (dv.c == 'BIOAGR')])
    gen = f[(f.dir == 'OUT') & f.c.isin(['ELCGEN', 'ELCOFF', 'ELCOFH']) & f.p.str.match(r'^E(?!BAT)')]
    net = d['net'].pivot_table(index='c', columns='y', values='x').reindex(columns=Y)
    return dict(tpes=tpes, mod=tpes - trad_p, trad=trad_p, fem=fem, fec=fec,
                gen=gen.groupby(['p', 'y']).x.sum().unstack().reindex(columns=Y).fillna(0), net=net)


def gengroup(p):
    for pre, g in (('EGAS', 'Gas, grid'), ('EOFFGAS', 'Gas, captive'), ('ECOA', 'Coal'), ('EHYD', 'Hydro'), ('ESOLUPV', 'Solar PV, utility'), ('ESOLCSP', 'Solar thermal (CSP)'),
                   ('EOFFSO', 'Solar PV, off-grid'), ('EWIN', 'Wind'), ('EOFFGEN', 'Gensets'), ('EOFFDSL', 'Gensets'), ('ENUC', 'Nuclear'), ('EBIOCCS', 'Biomass with capture (BECCS)'), ('EBIO', 'Biomass'), ('EH2', 'Hydrogen')):
        if p.startswith(pre): return g
    return 'Other: ' + p
