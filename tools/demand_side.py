"""Demand side of TIMES-Nigeria, built from the bottom-up analysis workbooks (service demands generated outside
TIMES). Reads the Services sheets of the household and transport analyses and of the industry, commerce and
agriculture analyses, and returns the demands, the devices that exist in 2025, the devices the model may buy and the
ceilings on how fast new device types may spread (the technology share paths of the analyses).

[ASSUMED] throughout unless said otherwise: device costs, lifetimes, the fuel shares of heat in industry, commerce and
agriculture, and the efficiencies of those devices. Household and transport shares, efficiencies and intensities are
the analyses' own.
"""
import os, re
from openpyxl import load_workbook

YEARS = [2025, 2030, 2035, 2040, 2045, 2050, 2055, 2060, 2065, 2070]
M = 1.003          # margin on existing stock so that the 2025 balance always closes

def ext(v):        # 8 values (2025-2060) -> 10: 2065 and 2070 continue the 2055-2060 change (not below zero)
    v = [float(x or 0) for x in v[:8]]; s = v[-1] - v[-2]
    return v + [max(0.0, v[-1] + s), max(0.0, v[-1] + 2 * s)]
def hold(v):       # shares: 2065 and 2070 keep the 2060 value
    v = [float(x or 0) for x in v[:8]]
    return v + [v[-1], v[-1]]

def services(path, c0=3, n=8):
    ws = load_workbook(path, data_only=True)["Services"]
    out = []
    for r in ws.iter_rows(min_row=4, values_only=True):
        if r[0] and r[1] and isinstance(r[c0], (int, float)):
            out.append((str(r[0]).strip(), str(r[1]).strip(), str(r[2] or ""), [float(x or 0) for x in r[c0:c0 + n]]))
    return out

def build(folder, neu=None, mult=None, extra=None, lpg2025=None):
    """As _build. lpg2025: LPG used in Nigeria in 2025, PJ (NMDPRA, Supply_Analysis.xlsx, LPG sheet). The analyses give about
    twice that (fuel stacking: households and businesses that report LPG also burn wood and charcoal). The analyses' 2025 LPG shares are scaled down so that 2025 LPG use matches the regulator, and the share
    taken from LPG goes to wood and charcoal [ASSUMED]. The gap between
    the analyses and the regulator closes gradually, by 2040 (PHASE below), not in one step in 2030."""
    r = _build(folder, neu, mult, extra, 1.0)
    if not lpg2025:
        return r
    k = lpg2025 / r["USE2025"]["OILLPG"]
    r = _build(folder, neu, mult, extra, k)
    assert abs(r["USE2025"]["OILLPG"] / lpg2025 - 1) < 1e-6, (r["USE2025"]["OILLPG"], lpg2025)
    r["LPG_K"] = k
    return r

def _build(folder, neu=None, mult=None, extra=None, KL=1.0):
    """mult: optional multipliers (ten values each) that another scenario may put on the demands: keyed (prefix, analysis
    row) for single rows of the industry analysis, or by demand code for a whole demand. extra: projections of demands
    that are zero in the reference scenario (I16, I17). None = the reference scenario."""
    ROWMULT = mult or {}
    # projections of demands that are zero in the reference scenario; none in 2025, when no plant to meet them
    # can exist yet, and amounts below 0.001 (rounding in the workbook) count as none
    EXTRA = {k: [0.0] + [x if x >= 0.001 else 0.0 for x in v[1:]] for k, v in (extra or {}).items()}
    C, ACT, U25 = [], {}, {}                         # intermediate carriers, yearly output limits of devices, 2025 output of limited devices
    PHASE = [max(0.0, (2040 - y) / 15.0) for y in YEARS]   # share of the 2025 LPG calibration still applied: 1 in 2025, 0 from 2040 [ASSUMED]
    NOLPGIMP = [1.0 if y >= 2040 else 0.0 for y in YEARS]  # LPG imports end in 2040: from then on, electric
    def plus_lpg(sh, lpg):                                 # and biogas devices may also take the share the analyses give to LPG
        return [sh[i] + lpg[i] * NOLPGIMP[i] for i in range(10)]
    SHIN = {}                                        # devices with two fuels: name -> (second fuel, share of the first fuel in fuel input by year)
    def calib(shs, frm, to):                         # LPG calibration: move (1 - KL) x PHASE of the LPG share to wood and charcoal, every year
        for i in range(10):
            d = shs[frm][i] * (1 - KL) * PHASE[i]; shs[frm][i] -= d; shs[to][i] += d
    D, OLD, NEW, CAP, PES = [], [], [], {}, {}       # demands, existing devices, new devices, share ceilings, projections
    def scaled(code, vals):                          # other scenarios: a multiplier on a whole demand or carrier
        f = ROWMULT.get(code)
        return [v * m for v, m in zip(vals, f)] if f else vals
    def demand(code, desc, unit, vals, level="ANNUAL"):
        D.append((code, desc, unit, level)); PES[code] = [round(x, 4) for x in scaled(code, vals)]
    def carrier(code, desc, unit, vals, level="ANNUAL"):     # an intermediate service that devices make and another device delivers
        C.append((code, desc, unit, level)); PES[code] = [round(x, 4) for x in scaled(code, vals)]
    def limited(dem, tag, desc, fuel, eff, out):     # a device with no cost whose yearly output may not exceed "out" (ten values)
        OLD.append((f"{dem}{tag}00", desc, fuel, dem, None, None, eff))
        ACT[f"{dem}{tag}00"] = [round(max(x * M, 0.0001), 4) for x in out]; U25[f"{dem}{tag}00"] = out[0]
    def old(dem, tag, desc, fuel, share, eff, gone=2045):
        if share > 1e-6: OLD.append((f"{dem}{tag}00", desc, fuel, dem, PES[dem][0] * share * M, gone, eff))
    def free(dem, tag, desc, fuel, eff):            # a device with no capacity limit and no cost (single-option services)
        OLD.append((f"{dem}{tag}00", desc, fuel, dem, None, None, eff))
    def new(dem, tag, desc, fuel, eff, inv, life, start=2028, cap=None):
        NEW.append((f"{dem}{tag}01", desc, fuel, dem, start, eff, inv if isinstance(inv, list) else [inv] * 10, life))
        if cap is not None: CAP[f"{dem}{tag}01"] = [round(x, 4) for x in cap[1:]]
    ELEC_CEIL = [0, .05, .10, .20, .30, .40, .50, .60, .65, .70]      # electric heat in industry (as before)
    HYD = 2038

    # ------------------------------------------------------------------ households (household demand analysis)
    hh = services(os.path.join(folder, "Household_Analysis_Revised_1.xlsx"))
    BR = ["Urban-Electrified", "Urban-NonElec", "Rural-Electrified", "Rural-NonElec"]
    def one(b, start, avoid=("final", "tech share", "efficien")):
        h = [r for r in hh if r[0] == b and r[1].lower().startswith(start) and not any(a in r[1].lower() for a in avoid)]
        assert len(h) == 1, (b, start, [x[1] for x in h]); return h[0][3]
    def many(b, start): return [r for r in hh if r[0] == b and r[1].lower().startswith(start)]
    H = {b: one(b, "activity: households") for b in BR}
    # Household weights: the original household analysis, Household_Analysis_Revised_1.xlsx, Activity sheet
    # (urbanization 63.8% of population in 2025 from the base macro data, its households and access paths).
    # the rebase to the General Household Survey's 27.9% urban share
    # (Household_Analysis_Revised_2.xlsx, December 15, 2026) is undone.
    # 2065 and 2070: the analysis runs to 2060; beyond it the urban share of
    # population is held at its 2060 value (91.7%), population follows the base macro data (Industry_Analysis.xlsx,
    # Base Macro Data), household size keeps falling at its 2055-2060 rate, and each group keeps its 2060 share of its class.
    # Household demands are extended per household (the 2055-2060 change per household continues) times these households.
    act = load_workbook(os.path.join(folder, "Household_Analysis_Revised_1.xlsx"), data_only=True)["Activity"]
    URB = {int(r[0]): float(r[1]) / 100 for r in act.iter_rows(min_row=5, values_only=True) if isinstance(r[0], (int, float)) and isinstance(r[1], (int, float))}
    mac = load_workbook(os.path.join(folder, "Industry_Analysis.xlsx"), data_only=True)["Base Macro Data"]
    POP = [float(x) for x in [r for r in mac.iter_rows(values_only=True) if r[0] == "Population"][0][3:13]]   # 2025-2070, million
    HX = {}
    for bs, sh in ((["Urban-Electrified", "Urban-NonElec"], [URB[2055], URB[2060]]), (["Rural-Electrified", "Rural-NonElec"], [1 - URB[2055], 1 - URB[2060]])):
        c55, c60 = sum(H[b][6] for b in bs), sum(H[b][7] for b in bs)
        s55, s60 = POP[6] * sh[0] / c55, POP[7] * sh[1] / c60            # people per household
        cls = [POP[8] * sh[1] / (s60 * s60 / s55), POP[9] * sh[1] / (s60 * (s60 / s55) ** 2)]
        for b in bs: HX[b] = list(H[b][:8]) + [H[b][7] / c60 * cls[0], H[b][7] / c60 * cls[1]]
    def exth(vals, bs):
        """household demand: 2025-2060 as given; 2065 and 2070 = per-household value (2055-2060 change continued) x households HX."""
        hc = [sum(H[b][j] for b in bs) for j in range(8)]
        per = ext([vals[j] / hc[j] if hc[j] else 0.0 for j in range(8)])
        return [float(vals[j]) for j in range(8)] + [per[i] * sum(HX[b][i] for b in bs) for i in (8, 9)]
    tot = lambda parts: ext([sum(p[j] for p in parts) for j in range(8)])
    # Households are kept in the analysis's four groups: urban and rural,
    # with and without electricity. Each group has its own demands, technology shares and ceilings, so rural biomass
    # cooking and the move of households onto electricity stay visible in the results.
    GRP = [("UE", "Urban-Electrified", "urban households with electricity", True), ("UN", "Urban-NonElec", "urban households without electricity", False),
           ("RE", "Rural-Electrified", "rural households with electricity", True), ("RN", "Rural-NonElec", "rural households without electricity", False)]
    wck = {b: [H[b][j] * one(b, "cooking: useful energy")[j] for j in range(8)] for b in BR}
    wwh = {b: [H[b][j] * one(b, "water heating: penetra")[j] * 0.01 * one(b, "water heating: useful")[j] for j in range(8)] for b in BR}
    def group_share(b, start, k): return hold([x / 100.0 for x in many(b, start)[k][3]])
    def net0(sh, code, gone=2045):
        """ceiling for new devices = the analysis's share path less what the 2025 devices of that type still supply."""
        left = [max(0.0, (gone - y) / (gone - 2025.0)) for y in YEARS]
        return [max(0.0, sh[i] - sh[0] * M * left[i] * PES[code][0] / PES[code][i]) if PES[code][i] > 0 else 0.0 for i in range(10)]
    ck_eff = [r[3] for r in hh if r[1].lower().startswith("cooking device efficie")]
    wh_eff = [r[3] for r in hh if r[1].lower().startswith("wh device efficie")]
    CK = [("BIO", "wood and charcoal stove", "BIOWOO", 5, 5), ("KER", "kerosene stove", "OILKER", 15, 10), ("LPG", "LPG stove", "OILLPG", 30, 10), ("ELC", "electric cooker", "DELC", 40, 10), ("BGS", "biogas stove", "BIOGAS", 60, 15)]
    WH = [("ELS", "electric storage water heater", "DELC", 60), ("ELR", "electric ring boiler", "DELC", 10), ("ELK", "electric kettle", "DELC", 15), ("LPG", "LPG stove-top", "OILLPG", 30),
          ("KER", "kerosene stove-top", "OILKER", 15), ("BIO", "biomass stove-top", "BIOWOO", 5), ("SOL", "solar water heater", None, 150), ("BGS", "biogas stove-top", "BIOGAS", 60)]
    # Household demands are by urban and rural class. Within a class the
    # analysis's households with and without electricity are added, and technology shares are their demand-weighted average.
    CLS = [("U", "urban households", ["Urban-Electrified", "Urban-NonElec"]), ("R", "rural households", ["Rural-Electrified", "Rural-NonElec"])]
    def class_share(bs, w, start, k):
        sh, ww = {b: group_share(b, start, k) for b in bs}, {b: hold(w[b]) for b in bs}
        return [sum(ww[b][i] * sh[b][i] for b in bs) / max(1e-12, sum(ww[b][i] for b in bs)) for i in range(10)]
    for g, gd, bs in CLS:
        c = "RCK" + g
        demand(c, "Cooking, " + gd, "PJ", exth([sum(wck[b][j] for b in bs) for j in range(8)], bs))
        shs = {t[0]: class_share(bs, wck, "cooking tech share", k) for k, t in enumerate(CK)}; calib(shs, "LPG", "BIO")
        for k, (tag, desc, fuel, inv, life) in enumerate(CK):
            sh, eff = shs[tag], ck_eff[k]
            old(c, tag, f"Existing {desc}, {gd}", fuel, sh[0], eff[0] / 100)
            new(c, tag, f"New {desc}, {gd}", fuel, eff[3] / 100, inv, life, cap=net0(plus_lpg(sh, shs["LPG"]) if tag in ("ELC", "BGS") else sh, c) if tag in ("BIO", "KER", "ELC", "BGS") else None)   # LPG is the residual; kerosene follows the analysis's falling share (December 15, 2026); from 2040 electric and biogas stoves may take LPG's share
        c = "RWH" + g
        demand(c, "Water heating, " + gd, "PJ", exth([sum(wwh[b][j] for b in bs) for j in range(8)], bs))
        shs = {t[0]: class_share(bs, wwh, "wh tech share", k) for k, t in enumerate(WH)}; calib(shs, "LPG", "BIO")
        for k, (tag, desc, fuel, inv) in enumerate(WH):
            sh, eff = shs[tag], wh_eff[k]
            old(c, tag, f"Existing {desc}, {gd}", fuel, sh[0], eff[0] / 100)
            new(c, tag, f"New {desc}, {gd}", fuel, eff[3] / 100, inv, 10, cap=net0(plus_lpg(sh, shs["LPG"]) if tag in ("ELS", "ELR", "ELK", "BGS") else sh, c) if tag != "LPG" else None)   # LPG is the residual; kerosene follows the analysis's falling share; from 2040 electric and biogas heaters may take LPG's share
    # national electric-cooking path (all households), reused for commerce further down
    _tc = exth([sum(wck[b][j] for b in BR) for j in range(8)], BR)
    _se = hold([sum(wck[b][j] * many(b, "cooking tech share")[3][3][j] / 100.0 for b in BR) / sum(wck[b][j] for b in BR) for j in range(8)])
    NAT_CK_EL = [round(max(0.0, _se[i] - _se[0] * M * max(0.0, (2045 - YEARS[i]) / 20.0) * _tc[0] / _tc[i]), 4) for i in range(1, 10)]
    # Appliance tiers follow the analysis's own "Technology Tiers" sheet: stock shares of Existing / Efficient /
    # Advanced units by year (urban path for urban households; rural path lagged behind it - the used-appliance
    # cascade). These are the team's pessimistic baseline: better units enter only as old ones are replaced, with no
    # enforcement assumed. The model may not exceed these shares (ceilings); it starts 2025 on the 2025 mix.
    xl = load_workbook(os.path.join(folder, "Household_Analysis_Revised_1.xlsx"), data_only=True)
    tw = xl["Technology Tiers"]
    def trow(rn, key):
        r = [c.value for c in tw[rn]]; r = [x for x in r if x is not None][:10]
        assert key in str(r[0]).lower(), (rn, key, r[0]); return float(r[1]), [float(x) / 100 for x in r[2:10]]
    # The analysis's "other appliances" bundle is split into fans, television and electronics, and other appliances
    #. Shares of the bundle in 2025 from the Bottom-Up Intensities
    # sheet: desired kWh x ownership x availability of each appliance, over the bundle.
    # [ASSUMED] the 2025 shares hold in later years, and each part follows the bundle's efficiency tiers.
    CLASS = {"fan": ("fan",), "tv": ("television", "phone charging", "radio", "standby"), "rest": ("iron", "water pump", "washing machine", "microwave")}
    PART, sec = {}, None
    for r in xl["Bottom-Up Intensities"].iter_rows(values_only=True):
        v = [x for x in r if x is not None]
        if not v: continue
        t = str(v[0]); nums = [x for x in v[1:] if isinstance(x, (int, float))]
        if t.startswith("URBAN-ELECTRIFIED appliances"): sec = "Urban-Electrified"; PART[sec] = {k: 0.0 for k in CLASS}
        elif t.startswith("RURAL-ELECTRIFIED appliances"): sec = "Rural-Electrified"; PART[sec] = {k: 0.0 for k in CLASS}
        elif sec and "other-appliances bundle" in t:
            tot = sum(PART[sec].values()); assert abs(tot / float(nums[0]) - 1) < 0.01, (sec, tot, nums[0])
            PART[sec] = {k: x / tot for k, x in PART[sec].items()}; sec = None
        elif sec:
            k = next((k for k, keys in CLASS.items() if any(t.lower().startswith(x) for x in keys)), None)
            if k: PART[sec][k] += nums[4] * nums[5] * nums[6] if len(nums) >= 7 else nums[0] * nums[1] * nums[2]
    # Appliance demands by class: the households with electricity of each class, on that class's tier path (the rural
    # path lags the urban one).
    APP = [("RAC", "Air conditioning", ["air conditioning: pene", "air conditioning: inte"], 0.01, (7, 52), "inv", [0, 20, 40], None),
           ("RRF", "Refrigeration", ["refrigeration: penetra", "refrigeration: intensi"], 0.01, (15, 58), "idx", [0, 45, 90], None),
           ("RLT", "Electric lighting", ["lighting: intensity"], 1.0, (23, 64), "inv", [0, 5, 10], None),
           ("RFN", "Fans", ["other electric: intens"], 1.0, (40, 78), "idx", [0, 40, 80], ("fan",)),
           ("RTV", "Television and electronics", ["other electric: intens"], 1.0, (40, 78), "idx", [0, 40, 80], ("tv",)),
           ("ROE", "Other appliances (iron, water pump, washing machine and others)", ["other electric: intens"], 1.0, (40, 78), "idx", [0, 40, 80], ("rest",))]
    TIER = [("EXS", "existing-type units"), ("EFF", "efficient units"), ("ADV", "advanced units")]
    for base, bdesc, labels, sc, rows2, kind, invs, part in APP:
        for n, (g, gd, bs) in enumerate(CLS):
            b, code, desc = bs[0], base + g, f"{bdesc}, {gd}"
            comp = []
            for j in range(8):
                y = H[b][j] * sc * 0.0036
                for l in labels: y *= one(b, l)[j]
                if part: y *= sum(PART[b][p] for p in part)
                comp.append(y)
            if base == "RLT":       # lamps on electricity make "electric lighting service"; the lighting demand itself is set below
                code, desc = "RLE" + g, f"Electric lighting, {gd}"
                carrier(code, f"Electric lighting service, {gd}", "PJ", exth(comp, [b]), "DAYNITE")
            else:
                demand(code, desc, "PJ", exth(comp, [b]), "DAYNITE")
            par, path = [], []
            for k in range(3):
                p, sh = trow(rows2[n] + k, ("existing", "efficient", "advanced")[k])
                par.append(p); path.append(hold(sh))
            use = [1 / p for p in par] if kind == "inv" else par            # electricity per unit of service, relative
            f0 = sum(path[k][0] * use[k] for k in range(3))                 # 2025 fleet average
            for k, (tag, tdesc) in enumerate(TIER):
                eff = f0 / use[k]
                if tag == "EXS":
                    free(code, tag, f"{desc}: {tdesc}", "DELC", eff)
                else:
                    old(code, tag, f"{desc}: {tdesc} in use in 2025", "DELC", path[k][0], eff, gone=2040)
                    left = [1.0, 2 / 3, 1 / 3] + [0.0] * 7                   # share of the 2025 units still in use
                    cap = [max(0.0, path[k][i] - path[k][0] * M * left[i] * PES[code][0] / PES[code][i]) if PES[code][i] > 0 else 0.0 for i in range(10)]
                    new(code, tag, f"{desc}: new {tdesc}", "DELC", eff, invs[k], 12, cap=cap)
    # Lighting is one service for each class. Households without electricity
    # are counted at the lighting service of a household with electricity in that class in 2025 [ASSUMED convention].
    # Three routes supply it, each limited to its part: electric lamps (households with electricity), kerosene lamps
    # (their share of households without electricity, gone by 2040) and battery lamps, candles and solar lanterns,
    # which use no fuel that the model tracks.
    for g, gd, bs in CLS:
        b, nb, ecode = bs[0], bs[1], "RLE" + g
        E, Hn = PES[ecode], HX[nb]
        s_hh = E[0] / H[b][0]                                   # PJ of lighting service per million households, 2025
        N = [Hn[i] * s_hh for i in range(10)]
        ks = group_share(nb, "lighting tech share: kerosene", 0)
        ki = [r for r in hh if r[0] == nb and r[1].lower().startswith("lighting: kerosene lamp final")][0][3][0]   # GJ of kerosene a household = PJ a million households
        code = "RLT" + g
        demand(code, "Lighting, " + gd, "PJ", [E[i] + N[i] for i in range(10)], "DAYNITE")
        limited(code, "ELC", f"Lighting, {gd}: electric lamps", ecode, 1.0, E)
        limited(code, "KER", f"Lighting, {gd}: kerosene lamps", "OILKER", s_hh / ki, [N[i] * ks[i] for i in range(10)])
        limited(code, "OTH", f"Lighting, {gd}: battery lamps, candles and solar lanterns", None, 1.0, [N[i] * (1 - ks[i]) for i in range(10)])

    # ------------------------------------------------------------------ transport (transport demand analysis)
    tr = services(os.path.join(folder, "Transport_Analysis_R2.xlsx"))
    T = [("TCAR", "Private cars", "Passenger\\Road\\Private Cars", "Bpkm", 900), ("TTAX", "Taxis and ride-hail", "Passenger\\Road\\Taxis and Ride-hail", "Bpkm", 300), ("TMIN", "Minibuses", "Passenger\\Road\\Minibuses", "Bpkm", 60),
         ("TBUS", "Large buses and BRT", "Passenger\\Road\\Large Buses and BRT", "Bpkm", 40), ("TMOT", "Motorcycles", "Passenger\\Road\\Motorcycles", "Bpkm", 150), ("TTRI", "Tricycles", "Passenger\\Road\\Tricycles", "Bpkm", 100),
         ("TRLP", "Rail passenger", "Passenger\\Rail", "Bpkm", 200), ("TAVD", "Domestic aviation", "Passenger\\Domestic Aviation", "Bpkm", 400), ("TWTP", "Water passenger", "Passenger\\Water", "Bpkm", 150),
         ("TLCV", "Light commercial vehicles", "Freight\\Road\\Light Commercial Vehicles", "Btkm", 1500), ("TMDT", "Medium trucks", "Freight\\Road\\Medium Trucks", "Btkm", 400), ("THVT", "Heavy trucks", "Freight\\Road\\Heavy Trucks", "Btkm", 150),
         ("TRLF", "Rail freight", "Freight\\Rail", "Btkm", 100), ("TWTF", "Water freight", "Freight\\Water", "Btkm", 60)]
    names = sorted({r[0] for r in tr})
    def fuel_of(n):
        n = n.lower()
        if "electric" in n: return "ELC", "DELC", [1.35, 1.35, 1.25, 1.15, 1.05, 1.0, 1.0, 1.0, 1.0, 1.0]
        if "cng" in n or "lng" in n: return "CNG", "GASCOM", [1.08] * 10
        if "hybrid" in n: return "HYB", "OILGEN", [1.15] * 10
        if "jet" in n or "aviation" in n: return ("SAF", "BIOJET", [1.0] * 10) if "sustain" in n else ("JET", "OILJET", [1.0] * 10)
        if "diesel" in n: return "DSL", "OILDSL", [1.0] * 10
        return "GSL", "OILGEN", [1.0] * 10
    for code, desc, branch, unit, cost in T:
        b = [n for n in names if n == branch] or [n for n in names if n.startswith(branch[:-3])]
        assert len(b) == 1, (branch, b); b = b[0]
        act = [r for r in tr if r[0] == b and r[1].lower().startswith("activity")][0][3]
        demand(code, desc, unit, ext(act))
        shares = [r for r in tr if r[0] == b and r[1].lower().startswith("tech share:")]
        ints = [r for r in tr if r[0] == b and r[1].lower().startswith("final intensity:")]
        seen = set()
        for r in shares:
            tname = r[1].split(":", 1)[1].strip(); key = re.sub(r"\(.*", "", tname).strip().lower()
            hit = [i for i in ints if i[1].split(":", 1)[1].strip().lower().startswith(key[:14])]
            assert hit, (b, tname)
            tag, fuel, mult = fuel_of(tname)
            if tag in seen: continue
            seen.add(tag)
            inten, sh = hold(hit[0][3]), hold(r[3])
            # Bi-fuel (CNG and gasoline) and dual-fuel (gas and diesel pilot) vehicles burn two fuels:
            # the analysis's gas-mode share (of distance for light vehicles, of energy for trucks) and the intensity of each mode
            # give the gas share of fuel input by year; the existing vehicles' efficiency is the 2025 average of the two modes.
            gm = [x for x in tr if x[0] == b and x[1].lower().startswith("gas-mode share") and key[:14] in x[1].lower()]
            two = [i for i in hit if "gasoline mode" in i[1].lower() or "diesel-pilot" in i[1].lower()]
            eff0 = 1 / inten[0]
            if tag == "CNG" and gm and two:
                d, i2 = [x / 100 for x in hold(gm[0][3])], hold(two[0][3])
                sE = [round(d[i] * inten[i] / (d[i] * inten[i] + (1 - d[i]) * i2[i]), 5) for i in range(10)]
                eff0 = 1 / (d[0] * inten[0] + (1 - d[0]) * i2[0])
                fuel2 = "OILDSL" if "diesel" in two[0][1].lower() else "OILGEN"
                SHIN[f"{code}{tag}00"] = SHIN[f"{code}{tag}01"] = (fuel2, sE)
            old(code, tag, f"{desc}: existing {tname.split('(')[0].strip().lower()}", fuel, sh[0] / 100, eff0, gone=2040)
            # ceiling on NEW vehicles = the analysis's share path less what the vehicles of 2025 still supply (they retire in a
            # straight line by 2040); until December 20, 2026 the whole path was given to new vehicles
            left = [max(0.0, (2040 - y) / 15.0) for y in YEARS]
            capn = [max(0.0, sh[i] / 100 - sh[0] / 100 * M * left[i] * PES[code][0] / PES[code][i]) if PES[code][i] > 0 else 0.0 for i in range(10)]
            new(code, tag, f"{desc}: new {tname.split('(')[0].strip().lower()}", fuel, 1 / inten[3], [round(cost * m, 1) for m in mult], 15,
                cap=capn if ("residual" not in tname.lower() and min(sh) < 99.9) else None)

    # ------------------------------------------------------------------ industry, commerce, agriculture (own analyses)
    HEAT = [("BIO", "biomass boiler or kiln", "BIOWOO", 0.60, 0.35, 30), ("GAS", "gas boiler or furnace", "GASCOM", 0.80, 0.40, 20), ("DSL", "diesel boiler", "OILDSL", 0.75, 0.15, 20), ("HFO", "fuel oil boiler", "OILHFO", 0.75, 0.10, 20)]
    KILN = [("GAS", "gas-fired kiln", "GASCOM", 1.0, 0.60, 20), ("COA", "coal-fired kiln", "COAHRD", 1.0, 0.30, 30), ("HFO", "fuel oil-fired kiln", "OILHFO", 1.0, 0.10, 20)]
    COOK = [("WOO", "wood and charcoal stove", "BIOWOO", 0.15, 0.50 + 0.45 * (1 - KL), 5), ("LPG", "LPG stove or burner", "OILLPG", 0.55, 0.45 * KL, 30), ("ELC", "electric cooker or heater", "DELC", 0.75, 0.05, 40)]   # 2025 shares [ASSUMED]; LPG scaled by the 2025 calibration (KL), the rest to wood
    ck_el = [0] + NAT_CK_EL      # household electric cooking share path, reused for commerce
    # Business-as-usual efficiency improvement [ASSUMED], a year, applied to the 2025 intensity of each service. Sized
    # to match the fleet multipliers of the household and transport analyses (0.73 to 0.90 by 2060): slow stock
    # turnover, no enforcement of standards.
    def improve(prefix, s):
        if s in ("lighting", "street lighting"): return 0.009            # as household lighting (0.73 by 2060)
        if s.startswith("space cooling"): return 0.005                    # as household air conditioning (0.84)
        if "feedstock" in s or "process fuel (gas)" in s: return 0.002    # urea plants are new; little to gain
        if "cooking" in s and not s.startswith("process heat"): return 0.0   # stove choice is in the model
        if "water heating" in s or "brooding" in s or "drying heat" in s: return 0.0
        if "electric" in s or "equipment" in s or "pumping and treat" in s: return 0.004   # motors, equipment (0.87)
        return 0.003                                                      # process heat, kilns, machinery fuel (0.90)
    def net(path, s0, code, gone=2045):
        """ceiling for NEW devices = the share path less what the 2025 devices of that type still supply."""
        left = [max(0.0, (gone - y) / (gone - 2025.0)) for y in YEARS]
        return [max(0.0, path[i] - s0 * M * left[i] * PES[code][0] / PES[code][i]) if PES[code][i] else 0.0 for i in range(10)]
    # Fuel shares of heat move slowly from today's mix [ASSUMED paths, share of each service, 2025 ... 2070].
    HEAT_PATH = {"GAS": [.40, .43, .46, .49, .52, .55, .58, .60, .60, .60], "BIO": [.35, .33, .30, .27, .24, .21, .18, .15, .15, .15], "HFO": [.10] * 10,
                 "COA": [0, .02, .04, .05, .06, .07, .08, .10, .10, .10], "ELC": [0, .01, .02, .03, .04, .06, .08, .10, .10, .10]}
    WOO_PATH = [.50, .45, .40, .30, .25, .20, .12, .05, .05, .05]      # traditional wood stoves outside households
    WOO_PATH_K = [w + 0.45 * (1 - KL) * PHASE[i] for i, w in enumerate(WOO_PATH)]   # with the LPG share moved to wood, phased out by 2040
    KILN_PATH = {"GAS": [.60, .62, .64, .66, .67, .68, .69, .70, .70, .70], "COA": [.30, .31, .32, .33, .34, .35, .35, .35, .35, .35]}
    # The analyses keep every branch and service; the model groups them into fewer demands
    # (industry 14, commerce 12, agriculture 6). Rows in a group use the same kind of device, so the
    # grouping changes no fuel use: each group's demand is the sum of its rows, after the efficiency improvement above.
    GROUPS = {
        "I": [("Cement: kiln heat", [1]), ("Fertiliser: process gas", [3]), ("Fertiliser: feedstock gas (not burnt)", [4]),
              ("Steel and other metals: high-temperature heat", [6, 24]), ("Glass, ceramics and bricks: high-temperature heat", [18]),
              ("Food, beverage and tobacco: process heat", [8]), ("Textiles: process heat", [10]), ("Chemicals, plastics and rubber: process heat", [16, 20]),
              ("Other manufacturing: process heat", [12, 14, 22, 26, 28]), ("Mining and construction: machinery (diesel)", [30, 32]),
              ("Heavy industry (cement, fertiliser, metals, glass): electricity", [2, 5, 7, 19, 25]), ("Food, beverage and tobacco: electricity", [9]),
              ("Other manufacturing: electricity", [11, 13, 15, 17, 21, 23, 27, 29]), ("Mining and construction: electricity", [31, 33])],
        "C": [("Trade and hospitality: lighting", [1, 5]), ("Offices and public services: lighting", [13, 16, 19, 22, 25, 29, 34]),
              ("Trade and hospitality: space cooling", [2, 6]), ("Offices and public services: space cooling", [14, 17, 20, 23, 26, 30, 35]),
              ("Trade and hospitality: refrigeration and equipment", [3, 7]), ("Offices and public services: equipment", [15, 18, 21, 24, 27, 31, 36]),
              ("Telecommunications and data centres: electricity", [10, 11, 12]), ("Hotels, restaurants and food vendors: cooking", [4, 8]),
              ("Schools and hospitals: cooking", [28, 32]), ("Hotels and hospitals: water heating", [9, 33]),
              ("Street lighting", [37]), ("Water supply: pumping and treatment", [38])],
        "A": [("Tractors and tillage (diesel)", [1, 2]), ("Irrigation pumps (diesel and petrol)", [3]), ("Crop processing and forestry engines (diesel and petrol)", [5, 12]),
              ("Fishing boats (petrol and diesel)", [10]), ("Crop drying and livestock brooding: heat", [6, 8]), ("Farms, irrigation and fisheries: electricity", [4, 7, 9, 11])]}
    def kind_of(s):
        if "electric" in s or s in ("lighting", "space cooling and ventilation", "refrigeration, ict and other equipment", "street lighting", "water pumping and treatment"): return "elec"
        if "feedstock" in s or "process fuel (gas)" in s: return "gas"
        if "diesel" in s or "petrol" in s: return "fuel"
        if "kiln heat" in s: return "kiln"
        if not s.startswith("process heat") and ("cooking" in s or "water heating" in s or "brooding" in s or "drying heat" in s): return "cook"
        return "heat"
    for prefix, fname, sector in (("I", "Industry_Analysis.xlsx", "Industry"), ("C", "Commercial_Analysis.xlsx", "Commerce"), ("A", "Agriculture_Analysis.xlsx", "Agriculture")):
        rows = services(os.path.join(folder, fname), n=10)
        used = sorted(i for _, idx in GROUPS[prefix] for i in idx)
        assert used == list(range(1, len(rows) + 1)), (prefix, "every analysis row must be in exactly one group", used)
        for g, (gname, idx) in enumerate(GROUPS[prefix], 1):
            kinds = {kind_of(rows[i - 1][1].lower()) for i in idx}
            assert len(kinds) == 1, (gname, kinds)
            vals = [0.0] * 10
            for i in idx:
                rate = improve(prefix, rows[i - 1][1].lower())
                f = ROWMULT.get((prefix, i), [1.0] * 10)
                vals = [t + v * (1 - rate) ** (y - 2025) * m for t, v, y, m in zip(vals, rows[i - 1][3], YEARS, f)]
            code, s, branch = f"{prefix}{g:02d}", rows[idx[0] - 1][1].lower(), gname.split(":")[0].split(" (")[0]
            desc = f"{sector}: {gname}"[:120]
            elec = "electric" in s or s in ("lighting", "space cooling and ventilation", "refrigeration, ict and other equipment", "street lighting", "water pumping and treatment")
            if elec:
                demand(code, desc, "PJ", vals, "DAYNITE"); free(code, "ELC", desc if "electricity" in desc.lower() else desc + " (electricity)", "DELC", 1.0)
            elif "feedstock" in s or "process fuel (gas)" in s:
                demand(code, desc, "PJ", vals); free(code, "GAS", desc, "GASCOM", 1.0)
                new(code, "HYD", f"{branch}: hydrogen in place of gas"[:110], "HYDGEN", 1.0, 20, 25, start=HYD, cap=[0] * 10)   # [ASSUMED]; not in business as usual
            elif "diesel" in s or "petrol" in s:
                demand(code, desc, "PJ", vals); free(code, "DSL", desc, "OILDSL", 1.0)
                # [ASSUMED] clean machinery, not in business as usual: an electric drive does the work of 2.8 units of
                # diesel (85% against 30% efficiency), a hydrogen fuel cell that of 1.6 (50%).
                new(code, "ELC", f"{branch}: electric machinery"[:110], "DELC", 2.8, 60, 15, cap=[0] * 10)
                new(code, "HYD", f"{branch}: hydrogen machinery"[:110], "HYDGEN", 1.6, 80, 15, start=HYD, cap=[0] * 10)
            elif "kiln heat" in s:
                demand(code, desc, "PJ", vals)
                for tag, d2, fuel, eff, sh, inv in KILN:
                    old(code, tag, f"Cement: existing {d2}", fuel, sh, eff)
                    new(code, tag, f"Cement: new {d2}", fuel, eff, inv, 25, cap=net(KILN_PATH[tag], sh, code) if tag in KILN_PATH else None)   # fuel oil is the residual
                new(code, "MSW", "Cement: kiln firing waste", "BIOMSW", 0.95, 30, 25, cap=[0, .03, .05, .10, .13, .15, .18, .20, .20, .20])   # [ASSUMED] ceiling on alternative fuels
                new(code, "HYD", "Cement: hydrogen-fired kiln", "HYDGEN", 1.0, 40, 25, start=HYD, cap=[0] * 10)   # not in business as usual
            elif not s.startswith("process heat") and ("cooking" in s or "water heating" in s or "brooding" in s or "drying heat" in s):
                demand(code, desc, "PJ", vals)
                for tag, d2, fuel, eff, sh, inv in COOK:
                    old(code, tag, f"{branch}: existing {d2}"[:110], fuel, sh, eff)
                    new(code, tag, f"{branch}: new {d2}"[:110], fuel, eff, inv, 10, cap=[1.0 if YEARS[i] >= 2040 else ck_el[i] for i in range(10)] if tag == "ELC" else net(WOO_PATH_K, sh, code) if tag == "WOO" else None)   # LPG is the residual; from 2040 electric cookers may take its share
                new(code, "WOI", f"{branch}: improved wood stove"[:110], "BIOWOO", 0.30, 20, 5, cap=[0, .05, .10, .15, .18, .20, .22, .25, .25, .25])
            else:                                    # process, high-temperature and reheating heat
                demand(code, desc, "PJ", vals)
                for tag, d2, fuel, eff, sh, inv in HEAT:
                    old(code, tag, f"{branch}: existing {d2}"[:110], fuel, sh, eff)
                    new(code, tag, f"{branch}: new {d2}"[:110], fuel, eff, inv, 25, cap=net(HEAT_PATH[tag], sh, code) if tag in HEAT_PATH else None)   # diesel is the residual
                new(code, "COA", f"{branch}: new coal boiler or furnace"[:110], "COAHRD", 0.70, 40, 25, cap=HEAT_PATH["COA"])
                new(code, "ELC", f"{branch}: electric boiler or furnace"[:110], "DELC", 0.95, 60, 25, cap=HEAT_PATH["ELC"])
                new(code, "HYD", f"{branch}: hydrogen boiler or furnace"[:110], "HYDGEN", 0.85, 30, 25, start=HYD, cap=[0] * 10)   # not in business as usual
    # Primary steel from iron ore (Mt): no ore-based steel is made in the reference case (re-rolling and scrap furnaces
    # only); other scenarios may set it. The routes that make it (blast furnace, gas and hydrogen direct reduction) are in
    # VT_NGA_STL_V01.xlsx, with their data in Steel_Routes.xlsx.
    demand("I16", "Industry: Primary steel from iron ore", "Mt", EXTRA.get("I16", [0.0] * 10))
    # Chemical feedstock (not burnt), PJ: non-energy use beyond fertilizer feedstock, bitumen and
    # lubricants (petrochemicals). Zero in the reference case; met by gas or oil products delivered as feedstock, whose
    # carbon is not counted as burnt (GASFDS00 and REFNEU00 take it back).
    demand("I17", "Industry: Chemical feedstock (not burnt)", "PJ", EXTRA.get("I17", [0.0] * 10))
    free("I17", "GAS", "Chemical feedstock: natural gas (not burnt)", "GASFDS", 1.0)
    free("I17", "OIL", "Chemical feedstock: oil products (not burnt)", "OILNEU", 1.0)
    # Non-energy oil products (bitumen for roads, lubricants): a demand of their own, from Supply_Analysis.xlsx.
    # [ASSUMED] bitumen follows construction activity and lubricants follow all industrial activity.
    if neu:
        ind = services(os.path.join(folder, "Industry_Analysis.xlsx"), n=10)
        con = [r[3] for r in ind if r[0].lower().startswith("construction") and "machinery" in r[1].lower()][0]
        tot_i = [sum(r[3][i] for r in ind) for i in range(10)]
        vals = [neu[0] * con[i] / con[0] + neu[1] * tot_i[i] / tot_i[0] for i in range(10)]
        demand("I15", "Industry: Non-energy oil products (bitumen and lubricants)", "PJ", vals)
        free("I15", "NEU", "Non-energy oil products: bitumen and lubricants (not burnt)", "OILNEU", 1.0)
    # Households draw electricity from their own carrier, DELH, so that off-grid
    # supply to households (small gasoline sets, home solar, batteries) is kept apart from business supply (diesel sets and
    # gas-fired captive plants). Household devices are the ones whose names start with R.
    OLD = [(n, d, "DELH" if f == "DELC" and n[0] == "R" else f, *rest) for (n, d, f, *rest) in OLD]
    NEW = [(n, d, "DELH" if f == "DELC" and n[0] == "R" else f, *rest) for (n, d, f, *rest) in NEW]
    # ------------------------------------------------------------------ 2025 fuel and electricity use implied by the devices
    use = {}
    for name, _d, fuel, dem, o25, _g, eff in OLD:
        q = (U25[name] if name in U25 else o25 / M if o25 is not None else PES[dem][0] - sum(x[4] / M for x in OLD if x[3] == dem and x[4] is not None)) / eff
        if name in SHIN:
            f2, sE = SHIN[name]; use[f2] = use.get(f2, 0.0) + q * (1 - sE[0]); q *= sE[0]
        if fuel: use[fuel] = use.get(fuel, 0.0) + q
    use = {k: v for k, v in use.items() if not k.startswith("RLE")}
    return dict(DEMANDS=D, DEV_OLD=OLD, DEV_NEW=NEW, SHARE_CAP=CAP, PES=PES, USE2025=use, CARRIERS=C, ACT_UP=ACT, SHARE_IN=SHIN)

if __name__ == "__main__":
    import sys
    r = build(sys.argv[1])
    print(len(r["DEMANDS"]), "demands,", len(r["DEV_OLD"]), "existing devices,", len(r["DEV_NEW"]), "new devices,", len(r["SHARE_CAP"]), "ceilings")
    print({k: round(v, 1) for k, v in sorted(r["USE2025"].items())})
    names = [d[0] for d in r["DEV_OLD"]] + [d[0] for d in r["DEV_NEW"]]
    print("duplicate names:", sorted({n for n in names if names.count(n) > 1})[:10], "longest", max(len(n) for n in names))
