#!/usr/bin/env python3
"""Write model/SuppXLS/Scen_SENS_PowerCosts.xlsx: the power technology assumptions of Dioha, Edomah and Odarno (2026),
Prog. Energy 8 014001, Tables 1 and 2, for the sensitivity cases tn2_pc_* (make_runs.py).

Applied as published (no dollar-year conversion) to new plants only: investment cost (2020, 2050, 2070, interpolated
linearly for the model years), fixed O&M, technical lifetime, thermal efficiency and average capacity factor (as the
annual availability limit); grid integration costs of 5% (utility PV) and 11% (onshore wind) of investment cost
(Table 1, note c); battery storage; transmission and distribution capital cost, variable cost, life and efficiency
(Table 2). Not taken from that study: variable O&M (it gives none), fuel prices, CO2 transport and storage, the 100%
capture rate of its stylized CCS plant, and start years (the model's first periods for new plants already match).

    python power_cost_sensitivity.py [<model folder>]
"""
import os, sys
import openpyxl
from openpyxl.styles import Font

HERE = os.path.dirname(os.path.abspath(__file__))
YEARS = list(range(2025, 2075, 5))

def path3(v20, v50, v70):
    out = {}
    for y in YEARS:
        out[y] = v20 + (v50 - v20) * (y - 2020) / 30 if y <= 2050 else v50 + (v70 - v50) * (y - 2050) / 20
    return out

# Table 1: investment cost 2020, 2050, 2070 ($/kW); fixed O&M ($/kW-yr); capacity factor; lifetime; thermal efficiency
T1 = {  # paper technology: (capex 2020, 2050, 2070, FOM, CF or None, life, efficiency or None, grid integration share)
    'CCGT':            (1221, 1072, 1022, 16.0, 0.60, 35, 0.47, 0),
    'SCGT':            (799, 694, 694, 12.0, 0.60, 35, 0.32, 0),
    'CCGT + CCS':      (2845, 2000, 1900, 28.9, 0.60, 35, 0.47, 0),
    'Coal':            (2500, 2500, 2500, 34.0, 0.70, 50, 0.34, 0),
    'Large hydro':     (3000, 3000, 3000, 21.9, 0.38, 50, None, 0),
    'Small hydro':     (3319, 3279, 3252, 25.8, 0.60, 45, None, 0),
    'Solar PV, utility': (1378, 723, 642, 11.0, None, 25, None, 0.05),
    'Concentrated solar power': (5797, 4294, 3660, 178.0, 0.45, 25, None, 0),
    'Solar PV, off-grid': (4320, 2091, 2091, 86.0, 0.34, 25, None, 0),
    'Wind, onshore':   (1730, 1126, 723, 60.0, None, 25, None, 0.11),
    'Nuclear':         (6137, 6137, 6137, 91.3, 0.85, 60, 0.33, 0),
    'Biomass':         (2534, 2291, 2129, 64.0, 0.50, 30, 0.31, 0),
    'Oil':             (750, 750, 750, 23.0, 0.30, 8, 0.16, 0),
}
MAP = {  # paper technology -> TIMES-Nigeria new-plant processes
    'CCGT': ['EGASCCG01'], 'SCGT': ['EGASOCG01'], 'CCGT + CCS': ['EGASCCS01'], 'Coal': ['ECOAHRD01'],
    'Large hydro': ['EHYDLRG01'], 'Small hydro': ['EHYDSML01'], 'Solar PV, utility': ['ESOLUPV01'],
    'Concentrated solar power': ['ESOLCSP01'], 'Solar PV, off-grid': ['EOFFSOL01', 'EOFFSOB01'],
    'Wind, onshore': ['EWINONS01'], 'Nuclear': ['ENUCLWR01'], 'Biomass': ['EBIOSTM01'],
    'Oil': ['EOFFGEN01', 'EOFFDSL01'],
}
BATTERY = ('EBATGRD01', (1287, 307, 273), 26.0, 15, 0.85)          # Table 1: battery storage, 4 h (grid battery)
TD = {  # Table 2: capital cost ($/kW), variable cost ($/GJ = MUSD/PJ), life, efficiency 2020, 2050, 2070
    'ETRANSM01': (365, 0.0001, 50, (0.90, 0.95, 0.95)),
    'EDISTRB01': (2502, 0.0001, 70, (0.91, 0.94, 0.94)),
}

def rows():
    out = []   # (attribute, year, value, process, note)
    for tech, (c20, c50, c70, fom, cf, life, eff, gi) in T1.items():
        cap = path3(c20, c50, c70)
        for p in MAP[tech]:
            for y in YEARS: out.append(('INVCOST', y, round(cap[y] * (1 + gi), 3), p))
            out.append(('FIXOM', 2023, fom, p))
            out.append(('LIFE', 2023, life, p))
            if cf is not None: out.append(('AFA', 2023, cf, p))
            if eff is not None: out.append(('EFF', 2023, eff, p))
    p, (c20, c50, c70), fom, life, rte = BATTERY
    cap = path3(c20, c50, c70)
    for y in YEARS: out.append(('INVCOST', y, round(cap[y], 3), p))
    out += [('FIXOM', 2023, fom, p), ('LIFE', 2023, life, p), ('S_EFF', 2023, rte, p)]
    for p, (capx, var, life, (e20, e50, e70)) in TD.items():
        out += [('INVCOST', 2023, capx, p), ('VAROM', 2023, var, p), ('LIFE', 2023, life, p)]
        e = path3(e20, e50, e70)
        for y in YEARS: out.append(('EFF', y, round(e[y], 5), p))
    return out

def main(model=os.path.join(os.path.dirname(HERE), 'model')):
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'PowerCosts'
    ws['B1'] = ('Power technology assumptions of Dioha, Edomah and Odarno (2026), Prog. Energy 8 014001, Tables 1 and 2, '
                'as published, for new plants: investment cost (MUSD/GW = $/kW, interpolated between 2020, 2050 and 2070; '
                'utility PV +5% and onshore wind +11% for grid integration), fixed O&M, life, thermal efficiency, average '
                'capacity factor as annual availability, battery storage, transmission and distribution. Sensitivity cases only.')
    ws['B2'] = '~TFM_INS'
    hdr = ['TimeSlice', 'LimType', 'Attribute', 'Year', 'Other_Indexes', 'NGA', 'Pset_PN', 'Cset_CN']
    for j, h in enumerate(hdr): ws.cell(3, 2 + j, h)
    for i, (a, y, v, p) in enumerate(rows()):
        r = 4 + i
        ws.cell(r, 4, a); ws.cell(r, 5, y); ws.cell(r, 7, v); ws.cell(r, 8, p)
    for row in ws.iter_rows():
        for c in row: c.font = Font(name='Arial', size=10)
    wb.properties.creator = 'Michael O. Dioha'
    out = os.path.join(model, 'SuppXLS', 'Scen_SENS_PowerCosts.xlsx'); wb.save(out); print('wrote', out, len(rows()), 'rows')

if __name__ == '__main__':
    main(*sys.argv[1:2])
