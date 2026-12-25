"""Scenario workbooks of the abundance cases of TIMES-Nigeria (paper: Lifting all of Africa to universal energy
abundance: Modeling the case of Nigeria). Writes model/SuppXLS/Scen_ABN_*.xlsx and Scen_ABT_*.xlsx from the base model
data (build_workbooks.py) and demand/TIMES-Nigeria_Abundance_Benchmarks.xlsx (sheet Model_Inputs).

    python abundance_cases.py ..\\model

Two demand paths (sheet Model_Inputs): Central (the 40 GJ tier by 2050 and the 100 GJ tier by 2070) and Tier3
(Approaching abundance: the 40 GJ tier by 2070). Files:
  Scen_ABN_Demands, Scen_ABT_Demands   service demands of each path; ceilings on new devices and limits on lighting
                                       routes resized to them (the reference scenario's shares of each demand)
  Scen_ABN_Clean, Scen_ABT_Clean       electric, hydrogen, biogas and other clean devices may spread on a ramp to the
                                       whole market (reference ceiling + (1 - ceiling) x ramp)
  Scen_ABN_Power, Scen_ABT_Power       capacity and build limits times the factor of sheet Electricity_Scale
  Scen_ABN_Power_LC                    the same, with the full-abundance factor (the larger of the central factor and
                                       the generation of the full-abundance diagnostic case, with headroom)
  Scen_ABN_Power_Free                  limits lifted (FREE times the reference limits; hydro and biomass at their
                                       resource potentials), for the two diagnostic cases
  Scen_ABN_Facts                       committed and announced projects; crude oil exports at least the reference's
  Scen_ABN_GasCap, Scen_ABN_OilCap     no gas, no crude beyond the production ceilings set from the 2P reserves
  Scen_ABN_Captive                     captive gas at most its reference share of electricity generated
  Scen_ABN_GasLed                      gas at least 60% of electricity generated; gas plant limits lifted
  Scen_ABN_NZ60                        net zero by 2060: CO2, CH4 and N2O capped together net of removals (cap path as
                                       below), removals from the air at most 60 Mt CO2 a year, renewables and nuclear at
                                       least a rising share of grid generation, early retirement allowed, and power limits
                                       scaled to the net-zero electricity
  Scen_ABN_NZD                         the diagnostic case behind the net-zero power factor: as Scen_ABN_NZ60 with the
                                       power limits lifted, no floor on renewables and nuclear, and direct air capture
                                       a hundred times dearer
The full-abundance diagnostic case (tn2_abn_lcd) is the Full abundance case with Scen_ABN_Power_Free in place of
Scen_ABN_Power_LC.
"""
import os, sys
from openpyxl import Workbook, load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import build_workbooks as bw                                       # noqa: E402  (base model data)
import demand_side                                                  # noqa: E402

YEARS, SUP, PWR, DS = bw.YEARS, bw.SUP, bw.PWR, bw.DS
table, book, save, INS, _uc_header = bw.table, bw.book, bw.save, bw.INS, bw._uc_header
ABN_BOOK = os.path.join(bw._DFOLDER, "TIMES-Nigeria_Abundance_Benchmarks.xlsx")


def _rows(case=None, kind=None):
    wb = load_workbook(ABN_BOOK, data_only=True, read_only=True)
    out = [r for r in wb["Model_Inputs"].iter_rows(min_row=5, values_only=True) if r[0] and (case is None or r[0] == case) and (kind is None or r[1] == kind)]
    for r in out:
        assert all(isinstance(x, (int, float)) for x in r[4:14]), (r[:3], "recalculate TIMES-Nigeria_Abundance_Benchmarks.xlsx")
    return out


def _abn_inputs(case):
    mult, extra = {}, {}
    for r in _rows(case):
        v = [float(x) for x in r[4:14]]
        if r[1] == "row": mult[("I", int(r[2]))] = v; assert min(v) >= 1 - 1e-9, r[:3]
        elif r[1] == "demand": mult[str(r[2])] = v; assert min(v) >= 1 - 1e-9, r[:3]
        elif r[1] == "level": extra[str(r[2])] = v
    assert mult and extra, case
    return mult, extra


def _abn_table(kind, case):
    return {str(r[2]): [float(x) for x in r[4:14]] for r in _rows(case, kind)}


ABN_SCALE = {case: _abn_table("scale", case)["ELC"] for case in ("Central", "Tier3", "LC", "NZ60")}   # factor on the power limits
FREE = 20.0                                                          # diagnostic cases: power limits this many times the reference limits
ABN_SCALE["Free"] = [1.0] + [FREE] * (len(YEARS) - 1)
ABN_EXPORTS = _abn_table("export", "All")                         # reference exports, PJ (sheet Exports_Reference)
_NEU = (SUP["NEU_BITUMEN_PJ"], SUP["NEU_LUBES_PJ"])
DS_ABN = {case: demand_side.build(bw._DFOLDER, _NEU, *_abn_inputs(case), lpg2025=SUP["LPG_USE_2025"]) for case in ("Central", "Tier3")}

# Net zero by 2060 [A]. Cap on energy-system CO2, CH4 and N2O (CO2-eq, net of removals): Nigeria's NDC 3.0 for the
# energy sector in 2030 and 2035 (emissions cut by 168.2 and 184.9 Mt from 573.5 Mt in 2018; energy is 32.6% of the 2018
# total and delivers 22% and 26.3% of the cuts), then a straight line to zero in 2060.
E2018 = 573.5e3 * 0.326
NDC = {2030: E2018 - 168.2e3 * 0.22, 2035: E2018 - 184.9e3 * 0.263}
NZ_CAP = {y: (NDC[y] if y in NDC else max(0.0, NDC[2035] * (2060 - y) / 25.0)) for y in YEARS if y >= 2030}
NZ_CLEAN = ("DELC", "DELH", "HYDGEN", "BIOGAS", "BIOJET", None)    # clean devices: electricity, hydrogen, biogas, biojet, solar water heaters and efficient tiers
NZ_CDR_LIMIT = 60000.0                                               # kt CO2 a year removed from the air, all routes
NZ_REN_SHARE = {2025: 0.0, 2030: 0.30, 2035: 0.35, 2040: 0.45, 2045: 0.55, 2050: 0.60, 2055: 0.65, 2060: 0.70, 2065: 0.70, 2070: 0.70}   # 30% by 2030: the national 30:30:30 target
NZ_RAMP = {2030: 0.0, 2035: 0.15, 2040: 0.35, 2045: 0.55, 2050: 0.75, 2055: 0.90, 2060: 1.0, 2065: 1.0, 2070: 1.0}
NZ_BUILD = {"ESOLUPV01": 3, "EOFFSOL01": 2, "EOFFSOB01": 2, "EBATGRD01": 3, "EBATOFF01": 2, "EBATOFH01": 2, "ENUCLWR01": 2, "EGASCCS01": 2}
NZ_RETIRE = ["EGASOCG00", "EGASSTM00", "EGASCCG00", "EGASOCG01", "EGASCCG01", "EOFFGAS00", "EOFFGAS01", "EOFFGEN00", "EOFFDSL00", "EOFFDSL01", "REFOIL00", "REFOIL01"]
DAC_DEAR = 100.0                                                     # diagnostic case: direct air capture this many times dearer
GAS_LED = 0.60                                                       # gas-led case: least share of electricity generated from gas

GENS_ALL = [(p[0], p[2]) for p in bw.EXISTING if p[3] in ("ELCGEN", "ELCOFF", "ELCOFH")] + [(p[0], p[2]) for p in bw.NEW if p[3] in ("ELCGEN", "ELCOFF", "ELCOFH")]
UC_ACT_HEAD = ["UC_N", "Pset_PN", "LimType"] + [f"UC_ACT~{y}" for y in YEARS] + ["UC_ACT~0", "UC_RHSRT~2025", "UC_RHSRT~0", "UC_Desc"]
UC_CAP_HEAD = ["UC_N", "Pset_PN", "LimType", "UC_CAP~2025", "UC_CAP~0"] + [f"UC_RHSRT~{y}" for y in YEARS] + ["UC_RHSRT~0", "UC_Desc"]


def _new_limit_scaled(key, existing, share, f):
    """The limit on all capacity of a technology times the abundance factor, less the existing plants standing, GW."""
    out = [v * k for v, k in zip(PWR["LIM_" + key], f)]
    for n in existing:
        out = [a - b for a, b in zip(out, bw._standing(n))]
    return [round(max(0.0, v) * share, 2) for v in out]


_LIMIT_KEYS = {"EGASCCG01": ("CCGT", ["EGASCCG00"], 1.0), "EGASOCG01": ("SCGT", ["EGASOCG00"], 1.0), "EGASCCS01": ("CCS", [], 1.0), "ECOAHRD01": ("COAL", [], 1.0),
               "EHYDLRG01": ("LHYD", ["EHYDLRG00"], 1.0), "EHYDSML01": ("SHYD", [], 1.0), "ESOLUPV01": ("PVU", [], 1.0), "ESOLCSP01": ("CSP", [], 1.0),
               "EWINONS01": ("WIND", [], 1.0), "ENUCLWR01": ("NUC", [], 1.0), "EBIOSTM01": ("BIO", [], 1.0),
               "EOFFSOL01": ("PVO", ["EOFFSOL00"], 0.5 * PWR["PVO_SCALE"]), "EOFFSOB01": ("PVO", ["EOFFSOL00"], 0.5 * PWR["PVO_SCALE"])}
assert set(_LIMIT_KEYS) == set(bw.CAP_LIMIT), "the abundance limits must cover every limited technology"
_RESOURCE_BOUND = ("LHYD", "SHYD", "BIO")      # resource potentials: not scaled with demand


def _abn_limits(f):
    lim = {p: _new_limit_scaled(*k[:3], [1.0] * 10 if k[0] in _RESOURCE_BOUND else f) for p, k in _LIMIT_KEYS.items()}
    for p, k in bw.PROJECT_TECH.items():              # committed and announced projects take precedence, as in the reference scenario
        lim[p] = [max(a, round(c + 0.001, 3)) if c > 0 else a for a, c in zip(lim[p], PWR["PRJC_" + k])]
    return lim


def _power_sheets(s, case, build=True):
    """Limits, Build and GasCapacity sheets for the power limits of one path (factor ABN_SCALE[case])."""
    f = ABN_SCALE[case]; lim = _abn_limits(f)
    table(s["Limits"], 2, 2, "~TFM_INS", INS, [(None, "UP", "CAP_BND", y, None, max(v[i], 0.001), p, None) for p, v in lim.items() for i, y in enumerate(YEARS) if i > 0],
          f"Most new capacity by technology, GW: the limits of Dioha et al. (2026, Table S1) times the abundance factor ({case} path, TIMES-Nigeria_Abundance_Benchmarks.xlsx, "
          "Electricity_Scale), less existing plants; hydro and biomass stay at their resource potentials; projects take precedence.")
    if build:
        table(s["Build"], 2, 2, "~TFM_INS", INS, [(None, "UP", "NCAP_BND", y, None, round(v * f[YEARS.index(y)], 2), p, None) for p, vs in bw.BUILD_LIMIT.items() for v, y in zip(vs, (2030, 2035, 2040, 2045))],
              "Most that can be built in a period, GW: the reference build limits times the abundance factor.")
    ws = s["GasCapacity"]; _uc_header(ws)
    joint = [round(max(a - b, 0.001), 3) for a, b in zip(lim["EGASCCG01"], bw._standing("EOFFGAS00"))]
    table(ws, 5, 2, "~UC_T", UC_CAP_HEAD,
          [("UC_GASCAP", "EGASCCG01", "UP", 1, 5, *joint, 5, "New grid combined-cycle and captive gas capacity within the gas ceiling"), ("UC_GASCAP", "EOFFGAS01", "UP", 1, 5)],
          "The joint gas ceiling of Scen_PWR_Demand.xlsx, with the scaled combined-cycle limit.")


def _clean_rows(A, ramp):
    PA, SC = A["PES"], A["SHARE_CAP"]; rows = []
    for d in A["DEV_NEW"]:
        if d[0] in SC and d[2] in NZ_CLEAN:
            for i, y in enumerate(YEARS[1:]):
                bau = SC[d[0]][i]
                rows.append((None, "UP", "CAP_BND", y, None, round((bau + (1 - bau) * ramp[y]) * PA[d[3]][i + 1], 2), d[0], None))
    rows += [(None, "UP", "CAP_BND", y, None, round(ramp[y] * PA["I16"][i + 1] + 0.001, 3), "I16DRH01", None) for i, y in enumerate(YEARS[1:])]
    return rows


def demands(out):
    for case, fname in (("Central", "Scen_ABN_Demands"), ("Tier3", "Scen_ABT_Demands")):
        A = DS_ABN[case]; PA = A["PES"]
        changed = [d for d in A["DEMANDS"] + A["CARRIERS"] if any(abs(a - b) > 1e-6 for a, b in zip(PA[d[0]], DS["PES"][d[0]]))]
        names = {d[0] for d in changed}
        wb, s = book(["Demand", "Ceilings", "Limits"])
        table(s["Demand"], 2, 2, "~TFM_INS", INS, [(None, None, "COM_PROJ", y, None, PA[d[0]][i], None, d[0]) for d in changed if d in A["DEMANDS"] for i, y in enumerate(YEARS)],
              f"Abundance service demands ({case} path): the reference demands times the multipliers in TIMES-Nigeria_Abundance_Benchmarks.xlsx (sheet Model_Inputs).")
        rows = []
        for d in A["DEV_NEW"]:
            if d[3] in names and d[0] in A["SHARE_CAP"]:
                for i, y in enumerate(YEARS[1:]):
                    sh = A["SHARE_CAP"][d[0]][i]
                    rows.append((None, "UP", "CAP_BND", y, None, round(sh * PA[d[3]][i + 1], 2) if sh else 0, d[0], None))
        table(s["Ceilings"], 2, 2, "~TFM_INS", INS, rows, "Ceilings on new devices: the reference scenario's shares of each demand, applied to the abundance demand.")
        lim = [("ANNUAL", "UP", "ACT_BND", y, None, v[i], p, None) for p, v in A["ACT_UP"].items() if v != DS["ACT_UP"].get(p) for i, y in enumerate(YEARS)]
        table(s["Limits"], 2, 2, "~TFM_INS", INS, lim, "Lighting routes: the most each may supply, resized to the abundance demand.")
        save(wb, out, f"SuppXLS/{fname}.xlsx")
        print(f"abundance {case}: demands changed {len([d for d in changed if d in A['DEMANDS']])}, ceilings {len(rows)}, limits {len(lim)}")


def power(out):
    for case, fname in (("Central", "Scen_ABN_Power"), ("LC", "Scen_ABN_Power_LC"), ("Tier3", "Scen_ABT_Power"), ("Free", "Scen_ABN_Power_Free")):
        wb, s = book(["Limits", "Build", "GasCapacity"])
        _power_sheets(s, case)
        save(wb, out, f"SuppXLS/{fname}.xlsx")
    wb, s = book(["Projects", "Exports"])
    table(s["Projects"], 2, 2, "~TFM_INS", INS, [(None, "LO", "NCAP_BND", y, None, v or "EPS", p, None) for p, f in bw.PROJECT_FLOOR.items() for i, (y, v) in enumerate(zip(YEARS, f)) if any(f[:i + 1]) and any(f[i:])],
          "Least new capacity built in each period, GW: projects under construction or committed (as in Scen_BAU_Bounds.xlsx). EPS = none in that period.")
    table(s["Exports"], 2, 2, "~TFM_INS", INS, [("ANNUAL", "LO", "ACT_BND", y, None, round(v[i], 2), p, None) for p, v in ABN_EXPORTS.items() if p == "EXPOILCRD1" for i, y in enumerate(YEARS) if i > 0 and v[i] > 0.01],
          "Crude oil exports at least those of the reference scenario, PJ (TIMES-Nigeria_Abundance_Benchmarks.xlsx, Exports_Reference). Refined products are not held: refinery yields are joint products.")
    save(wb, out, "SuppXLS/Scen_ABN_Facts.xlsx")


def rules(out):
    wb, s = book(["Closed"])
    table(s["Closed"], 2, 2, "~TFM_INS", INS, [("ANNUAL", "UP", "ACT_BND", y, None, "EPS", "MINGASNAT3", None) for y in YEARS[1:]],
          "No gas from further projects beyond the production ceiling set from the 2P reserves (EPS = none).")
    save(wb, out, "SuppXLS/Scen_ABN_GasCap.xlsx")
    wb, s = book(["Closed"])
    table(s["Closed"], 2, 2, "~TFM_INS", INS, [("ANNUAL", "UP", "ACT_BND", y, None, "EPS", "MINOILCRD3", None) for y in YEARS[1:]],
          "No crude oil from further developments beyond the production ceiling set from the 2P reserves (EPS = none).")
    save(wb, out, "SuppXLS/Scen_ABN_OilCap.xlsx")
    wb, s = book(["CaptiveShare"]); ws = s["CaptiveShare"]; _uc_header(ws)
    shares = [round(v, 4) for v in PWR["CAPTIVE_SHARE"]]
    rows = [("UC_CAPTSHARE", p, "LO", *[(round(g - 1, 4) if inp == "GASCOM" else g) or "EPS" for g in shares], 5,
             "EPS" if i == 0 else None, 5 if i == 0 else None, "Captive gas at most a share of all electricity generated" if i == 0 else None) for i, (p, inp) in enumerate(GENS_ALL)]
    table(ws, 5, 2, "~UC_T", UC_ACT_HEAD, rows, "share x all generation - captive gas generation >= 0 (as in Scen_BAU_Bounds.xlsx).")
    save(wb, out, "SuppXLS/Scen_ABN_Captive.xlsx")
    for case, fname in (("Central", "Scen_ABN_Clean"), ("Tier3", "Scen_ABT_Clean")):
        wb, s = book(["Ceilings"])
        table(s["Ceilings"], 2, 2, "~TFM_INS", INS, _clean_rows(DS_ABN[case], NZ_RAMP), f"Clean devices may spread on a ramp to the whole market, on the abundance demands ({case} path).")
        save(wb, out, f"SuppXLS/{fname}.xlsx")
    wb, s = book(["GasLed", "GasLimits"])
    ws = s["GasLed"]; _uc_header(ws)
    g = {y: (0.0 if y == 2025 else GAS_LED) for y in YEARS}
    rows = [("UC_GASLED", p, "LO", *[(round(1 - g[y], 4) if inp in ("GASNAT", "GASCOM") else -g[y]) or "EPS" for y in YEARS], 5,
             "EPS" if i == 0 else None, 5 if i == 0 else None, "Gas at least 60% of all electricity generated" if i == 0 else None) for i, (p, inp) in enumerate(GENS_ALL)]
    table(ws, 5, 2, "~UC_T", UC_ACT_HEAD, rows, "(1 - 0.6) x gas generation - 0.6 x other generation >= 0, from 2030 (grid and off-grid).")
    ws2 = s["GasLimits"]
    table(ws2, 2, 2, "~TFM_INS", INS, [(None, "UP", "CAP_BND", y, None, 1000, p, None) for p in ("EGASCCG01", "EGASOCG01") for y in YEARS[1:]], "Gas plant limits lifted (1000 GW stands for none).")
    ws2.cell(row=30, column=2, value="~UC_Sets: R_E: AllRegions"); ws2.cell(row=31, column=2, value="~UC_Sets: T_E: ")
    table(ws2, 33, 2, "~UC_T", UC_CAP_HEAD, [("UC_GASCAP", "EGASCCG01", "UP", 1, 5, *[1000] * 10, 5, "Joint gas ceiling lifted"), ("UC_GASCAP", "EOFFGAS01", "UP", 1, 5)],
          "The joint gas ceiling lifted (1000 GW).")
    save(wb, out, "SuppXLS/Scen_ABN_GasLed.xlsx")


def net_zero(out, diagnostic=False):
    A = DS_ABN["Central"]
    case = "Free" if diagnostic else "NZ60"; f = ABN_SCALE[case]
    sheets = ["Cap", "Ceilings", "Build", "Retire", "Removal", "RemovalCap", "OffGridSolar", "Limits", "GasCapacity"] + (["DAC"] if diagnostic else ["RenShare"])
    wb, s = book(sheets)
    _power_sheets({"Limits": s["Limits"], "GasCapacity": s["GasCapacity"]}, case, build=False)
    table(s["Cap"], 2, 2, "~TFM_INS", INS, [(None, "UP", "COM_BNDNET", y, None, round(v, 1) if v else "EPS", None, "TOTGHG") for y, v in NZ_CAP.items()],
          "Cap on energy-system CO2, CH4 and N2O together (CO2-eq, GWP of IPCC AR5) net of removals, kt: NDC 3.0 for energy in 2030 and 2035, then a straight line to zero in 2060.")
    table(s["Ceilings"], 2, 2, "~TFM_INS", INS, _clean_rows(A, NZ_RAMP), "Clean devices may spread on a ramp to the whole market, on the abundance demands; hydrogen steel opens on the same ramp.")
    rows = [(None, "UP", "NCAP_BND", y, None, round(bw.BUILD_LIMIT[p][k] * fac * f[YEARS.index(y)], 1), p, None) for p, fac in NZ_BUILD.items() if p in bw.BUILD_LIMIT for k, y in ((1, 2035), (2, 2040), (3, 2045))]
    table(s["Build"], 2, 2, "~TFM_INS", INS, rows, "Build limits per period, GW: reference limit x net-zero factor x abundance factor.")
    rows = [(None, "UP", "RCAP_BND", 2030, None, 1000, p, None) for p in NZ_RETIRE] + [(None, "UP", "RCAP_BND", 0, None, 5, p, None) for p in NZ_RETIRE]
    table(s["Retire"], 2, 2, "~TFM_INS", INS, rows, "Early retirement allowed for these processes.")
    bw.offgrid_solar_rule(s["OffGridSolar"], PWR["OFFSOL_SHARE_NZ"])
    ws = s["RemovalCap"]; _uc_header(ws)
    table(ws, 5, 2, "~UC_T", ["UC_N", "Pset_PN", "LimType", "UC_ACT~2025", "UC_ACT~0", "UC_RHSRT~2030", "UC_RHSRT~0", "UC_Desc"],
          [("UC_REMOVAL", "DACHT01", "UP", 1, 5, NZ_CDR_LIMIT, 5, "All removals from the air within the net-zero ceiling"), ("UC_REMOVAL", "DACLT01", "UP", 1, 5, None, None, None),
           ("UC_REMOVAL", "EBIOCCS01", "UP", round(bw.BECCS_CDR, 3), 5, None, None, None)],
          "kt removed: DAC activity is in kt; BECCS removes this many kt per PJ of electricity.")
    table(s["Removal"], 2, 2, "~TFM_INS", INS, [("ANNUAL", "UP", "ACT_BND", y, None, round(max(0.001, NZ_RAMP[y] * SUP["BLEND_NZ"] * DS["USE2025"][c]), 3), p, None) for p, c in (("MINBIOETH1", "OILGEN"), ("MINBIODSL1", "OILDSL")) for y in YEARS[1:]],
          "Biofuel supply ceilings on the net-zero ramp, PJ (the cap on removals is on the RemovalCap sheet).")
    if diagnostic:
        rows = [(None, None, "VAROM", y, None, round(v * DAC_DEAR, 4), name, None) for name, _d, _i, _e, vom, _b, _s in bw.DAC for y, v in zip(YEARS, vom)]
        table(s["DAC"], 2, 2, "~TFM_INS", INS, rows, f"Direct air capture {DAC_DEAR:.0f} times dearer, $ million (2024) per kt (diagnostic case only).")
    else:
        ws = s["RenShare"]; _uc_header(ws)
        gen = [p[0] for p in bw.EXISTING if p[3] == "ELCGEN"] + [p[0] for p in bw.NEW if p[3] == "ELCGEN"]
        ren = lambda p: p[:4] in ("EHYD", "ESOL", "EWIN", "EBIO", "ENUC")      # nuclear counts as clean
        rows = [("UC_RENSHARE", p, "LO", *[round((1 - NZ_REN_SHARE[y]) if ren(p) else -NZ_REN_SHARE[y], 4) or "EPS" for y in YEARS], 5,
                 "EPS" if i == 0 else None, 5 if i == 0 else None, "Renewables and nuclear at least a rising share of grid generation" if i == 0 else None) for i, p in enumerate(gen)]
        table(ws, 5, 2, "~UC_T", UC_ACT_HEAD, rows, "(1 - share) x clean generation - share x other generation >= 0.")
    save(wb, out, "SuppXLS/Scen_ABN_NZD.xlsx" if diagnostic else "SuppXLS/Scen_ABN_NZ60.xlsx")


if __name__ == "__main__":
    out = sys.argv[1]
    demands(out); power(out); rules(out); net_zero(out); net_zero(out, diagnostic=True)
    print("abundance factors 2070: Central", round(ABN_SCALE["Central"][-1], 2), "Tier3", round(ABN_SCALE["Tier3"][-1], 2), "NZ60", round(ABN_SCALE["NZ60"][-1], 2), "LC", round(ABN_SCALE["LC"][-1], 2))
