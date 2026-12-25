#!/usr/bin/env python3
"""Writes the TIMES-Nigeria model folder (Veda-format Excel workbooks) of the reference scenario.

    python build_workbooks.py <output folder>

Every number the model uses is in the DATA section below, with where it comes from:
  [NERC]   Nigerian Electricity Regulatory Commission, Fourth Quarter 2025 report (plant table, generation, losses)
           and the 2025 quarterly generation totals
  [NMDPRA] domestic base price of gas for the power sector from 1 April 2025
  [IRENA]  Renewable Power Generation Costs in 2024 (global weighted average installed costs, 2024 USD)
  [IPCC]   2006 IPCC Guidelines, Volume 2, default emission factors for stationary combustion
  [OLD]    carried over from the 2020-2070 ANSWER electricity model; money values x 1.30 (2015 USD -> 2024 USD, approximate)
  [LIT]    plant literature: Wikipedia "List of power stations in Nigeria" (plant types); Eke et al., Nigerian Journal
           of Technology (Egbin efficiency 29.53-34.06%); Fadare and Ilori 2022, UNIOSUN Journal of Engineering and
           Environmental Sciences (Nigerian open-cycle plants 25-39%, combined-cycle 30-54% thermal efficiency)
  [A2EI]   Access to Energy Institute / Dalberg 2019, "Putting an end to Nigeria's generator crisis": 22 million small
           petrol generators, 42 GW
  [NBS]    National Bureau of Statistics, Premium Motor Spirit (Petrol) Price Watch, 2025 monthly averages
  [NMDPRA-S] NMDPRA monthly fact sheets 2025 (press reports): petrol about 50 million litres a day, diesel about 16
  [NERC-C] NERC quarterly report, as reported 9 January 2026: licensed captive (off-grid) capacity above 6,500 MW,
           largely gas-fired
  [IFC]    Oseni 2016 and IFC 2019, as cited in the ESONE Nigeria study: backup generator capacity 15-20 GW
  [AFC]    Africa Finance Corporation, State of Africa's Infrastructure 2025: over 1 GW of solar added in 2024
  [ETP]    Nigeria Energy Transition Plan (energytransition.gov.ng): about 0.8 GW a year of new solar before 2030,
           rising to about 7 GW a year by 2050
  [ASSUMED] a working assumption made for this stage, to be replaced by a sourced value
Units: energy PJ, capacity GW, money million 2024 US dollars (MUSD24), emissions kt.
"""
import json, os, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

HERE = os.path.dirname(os.path.abspath(__file__))
HOURLY = json.load(open(os.path.join(HERE, "hourly.json")))        # [OLD] hourly shapes: demand, solar, wind
OLD = json.load(open(os.path.join(HERE, "oldtabs.json")))          # [OLD] cost paths 2025..2070
YEARS = [2025, 2030, 2035, 2040, 2045, 2050, 2055, 2060, 2065, 2070]

def _analysis(name):
    """The 'Model Inputs' sheet of a bottom-up analysis workbook: key -> value, or the ten values for 2025..2070."""
    from openpyxl import load_workbook
    folder = next(p for p in (os.path.join(HERE, "..", "supply"), os.path.join(HERE, "supply_in")) if os.path.exists(os.path.join(p, name)))
    out = {}
    for r in load_workbook(os.path.join(folder, name), data_only=True)["Model Inputs"].iter_rows(min_row=2, values_only=True):
        if r[0]:
            v = [x for x in r[2:12] if x is not None]
            assert v, f"{name}: {r[0]} has no value - open the workbook in Excel, let it recalculate, and save it"
            out[r[0]] = v[0] if len(v) == 1 else v
    return out
# Supply and conversion side: bottom-up analysis workbooks (December 11, 2026). Sources and
# assumptions are in the workbooks; this script only reads their 'Model Inputs' sheets.
SUP, PWR = _analysis("Supply_Analysis.xlsx"), _analysis("Power_Analysis.xlsx")
REG, CUR, INFL = "NGA", "MUSD24", 1.30
CAP2ACT = 31.536                                                    # PJ per GW-year

# ------------------------------------------------------------------------------------------------ DATA
COMMODITIES = [  # set, name, description, unit, timeslice level, electricity type
    ("NRG", "GASNAT", "Natural gas", "PJ", "ANNUAL", ""),
    ("NRG", "OILGEN", "Petrol", "PJ", "ANNUAL", ""),
    ("NRG", "OILDSL", "Diesel", "PJ", "ANNUAL", ""),
    ("NRG", "GASCOM", "Natural gas delivered to industry, captive plants and vehicles", "PJ", "ANNUAL", ""),
    ("NRG", "COAHRD", "Hard coal", "PJ", "ANNUAL", ""),
    ("NRG", "BIOAGR", "Agricultural residues", "PJ", "ANNUAL", ""),
    ("NRG", "BIOGAS", "Biogas from crop residues", "PJ", "ANNUAL", ""),
    ("NRG", "NUCURN", "Nuclear fuel", "PJ", "ANNUAL", ""),
    ("NRG", "ELCGEN", "Electricity at the power station (sent out)", "PJ", "DAYNITE", "ELC"),
    ("NRG", "ELCTRA", "Electricity after transmission", "PJ", "DAYNITE", "ELC"),
    ("NRG", "ELCDIS", "Grid electricity delivered to consumers", "PJ", "DAYNITE", "ELC"),
    # Off-grid electricity is split between households and businesses: small gasoline
    # sets serve households and can only be replaced by solar, batteries or the grid; diesel sets and gas-fired captive plants serve businesses.
    ("NRG", "ELCOFF", "Off-grid electricity for businesses", "PJ", "DAYNITE", "ELC"),
    ("NRG", "ELCOFH", "Off-grid electricity for households", "PJ", "DAYNITE", "ELC"),
    ("NRG", "ELCUSE", "Grid electricity at the meter", "PJ", "DAYNITE", "ELC"),
    ("NRG", "DELC", "Electricity at the point of use, businesses", "PJ", "DAYNITE", ""),
    ("NRG", "DELH", "Electricity at the point of use, households", "PJ", "DAYNITE", ""),
    ("ENV", "TOTCO2", "Carbon dioxide, energy system", "kt", "ANNUAL", ""),
    ("ENV", "TOTCH4", "Methane, energy system", "kt", "ANNUAL", ""),
    ("ENV", "TOTN2O", "Nitrous oxide, energy system", "kt", "ANNUAL", ""),
    ("ENV", "TOTCO2S", "Carbon dioxide captured and stored", "kt", "ANNUAL", ""),
    ("ENV", "TOTGHG", "Greenhouse gases, energy system (CO2-equivalent, net of removals)", "kt", "ANNUAL", ""),
]

def path(name, tab="ANCAP_COST"):
    """[OLD] values 2025..2070 of the old model, in 2024 USD."""
    return [float(v) * INFL for v in OLD[tab][name]]

def scaled(start, name):
    """A cost path that starts at `start` in 2025 and falls as the old model's path for `name` does."""
    p = [float(v) for v in OLD["ANCAP_COST"][name]]
    return [start * v / p[0] for v in p]

# Gasoline: mean of the NBS national average retail prices for Mar, Apr, May, Jun, Jul, Sep, Oct, Nov 2025 (naira per
# liter), at 1,533 naira per US dollar (mid-2025 official rate, press), 32.8 MJ per liter ([ASSUMED] energy content).
PETROL = (1261.65 + 1239.33 + 1027.76 + 1037.66 + 1024.99 + 970.59 + 1052.31 + 1061.35) / 8 / 1533 / 32.8 * 1000

# Diesel: mean of the NBS national average retail prices for Apr, May, Jun, Jul, Sep, Oct, Nov 2025, same exchange
# rate, 36.0 MJ per liter ([ASSUMED] energy content).
DIESEL = (1722.45 + 1758.26 + 1813.81 + 1789.45 + 1277.81 + 1398.57 + 1409.61) / 7 / 1533 / 36.0 * 1000

SUPPLY = [  # set, name, description, output, cost path 2025..2070 ($ million (2024)/PJ)
    # Gasoline and diesel are traded at border values (Supply_Analysis.xlsx, Exports sheet): an import costs the export value plus shipping.
    # Until December 15, 2026 imports were priced at the pump price while exports earned the border value, a gap of about $34 a barrel
    # that made import substitution look far more profitable than it is. Users still pay the pump price: see DISTRIBUTION below.
    ("IMP", "IMPOILGEN1", "Petrol imports (at the border)", "OILGEB", SUP["I_OILGEN"]),
    ("IMP", "IMPOILDSL1", "Diesel imports (at the border)", "OILDSB", SUP["I_OILDSL"]),
    ("MIN", "MINCOAHRD1", "Domestic coal supply", "COAHRD", path("EXTCOA", "AACT_COST")),        # [OLD]
    ("MIN", "MINBIOAGR1", "Agricultural residue supply", "BIOAGR", path("EXTAGR", "AACT_COST")), # [OLD]
    ("IMP", "IMPNUCURN1", "Nuclear fuel supply", "NUCURN", path("EXTNUC", "AACT_COST")),         # [OLD]
]

# Existing plants in 2025. Installed capacity and availability: [NERC] Q4 2025 plant table (28 plants, 13,625 MW).
# Types of the thermal plants [LIT]: NERC counts 2 steam, 19 open-cycle and 2 combined-cycle plants. Wikipedia's list
# gives Egbin as a gas-fired steam turbine and Sapele as gas-fired steam plus simple cycle (NERC's "Sapele Steam_1");
# Okpai, Afam VI (NERC's "Afam_2"), Olorunsogo II and Alaoji as combined cycle. That is four, against NERC's count of
# two; all four are treated as combined cycle here ([ASSUMED]).
#   steam = Egbin_1 (1,320) + Sapele Steam_1 (720)
#   combined cycle = Okpai_1 (480) + Afam_2 (650) + Olorunsogo_2 (750) + Alaoji_1 (500); open cycle = the rest.
# Availability = average available MW in Q4 2025 / installed MW [NERC]: steam 651.85/2,040; combined cycle
# 476.78/2,380; open cycle 2,044.55/6,527.
# Efficiencies [LIT]: steam 0.318 = middle of 29.53-34.06% (Egbin); open cycle 0.32 = middle of 25-39%;
# combined cycle 0.42 = middle of 30-54%.
# Self-generation in 2025 is sized from [NBS-P], the NBS Power Sector Data Preview (December 2021, as reported in the
# press): of the electricity consumed in Nigeria the grid supplies 51.2% and generators 48.6% - gasoline 22.6%, diesel
# 16.6%, gas 9.4%. Taking the grid's 51.2% to be the grid electricity delivered in 2025 (GRID_TOP_2025 below, from the
# NERC plant data), each generator share x that total gives its output in PJ. [ASSUMED]: that the 2021 shares hold in 2025.
# Capacities: gasoline 42 GW [A2EI]; diesel 17.5 GW = middle of the 15-20 GW of backup generators in [IFC] ([ASSUMED] to be
# the diesel sets); gas-fired captive plants 6.5 GW [NERC-C]. Efficiencies: gasoline 0.16 [OLD]; diesel 0.33, gas 0.35
# [ASSUMED]. The availability of each existing type is its 2025 output divided by its capacity, i.e. the observed use.
NBS_SHARE = {"grid": 0.512, "EOFFGEN00": 0.226, "EOFFDSL00": 0.166, "EOFFGAS00": 0.094}
GRID_AF = {"EGASSTM00": PWR["PAF_STM"], "EGASOCG00": PWR["PAF_OCG"], "EGASCCG00": PWR["PAF_CCG"]}       # available MW / installed MW, 2025 [NERC]
GRID_TOP_2025 = PWR["GEN_2025_PJ"] * (1 - PWR["TLF"]) * PWR["DIST_EFF"]      # PJ the grid delivered in 2025 [NERC generation less losses]
CONSUMED_2025 = GRID_TOP_2025 / NBS_SHARE["grid"]                                          # PJ, grid + generators
SELFGEN = {k: v * CONSUMED_2025 for k, v in NBS_SHARE.items() if k != "grid"}             # PJ of electricity by generator type
_AF = lambda name, gw: SELFGEN[name] / (gw * CAP2ACT)
GENSET_END = 2040            # gasoline and diesel generators are fully retired by this year
EXISTING = [  # name, description, input, output, stock GW, year stock reaches zero, efficiency, annual availability, FOM, life
    ("EHYDLRG00", "Existing hydro (Kainji, Jebba, Shiroro, Zungeru, Dadin Kowa)", None, "ELCGEN", PWR["CAP_HYD"], None, 1.0, None, 21.9 * INFL, 80),     # output per GW by season: see the Availability sheet
    ("EGASSTM00", "Existing gas-fired steam plants", "GASNAT", "ELCGEN", PWR["CAP_STM"], 2045, PWR["EFF_STM"], None, 16 * INFL, 40),
    ("EGASOCG00", "Existing open-cycle gas turbines", "GASNAT", "ELCGEN", PWR["CAP_OCG"], 2050, PWR["EFF_OCG"], None, 12 * INFL, 35),
    ("EGASCCG00", "Existing combined-cycle gas turbines", "GASNAT", "ELCGEN", PWR["CAP_CCG"], 2050, PWR["EFF_CCG"], None, 16 * INFL, 35),
    ("EOFFGEN00", "Existing small petrol generators", "OILGEN", "ELCOFH", 42.0, GENSET_END, 0.16, _AF("EOFFGEN00", 42.0), 23 * INFL, 10),
    ("EOFFDSL00", "Existing diesel generators", "OILDSL", "ELCOFF", 17.5, GENSET_END, 0.33, _AF("EOFFDSL00", 17.5), 20 * INFL, 20),
    ("EOFFGAS00", "Existing gas-fired captive plants", "GASCOM", "ELCOFF", 6.5, 2050, 0.35, _AF("EOFFGAS00", 6.5), 16 * INFL, 30),
    # Demand not served: in 2025 the old model's demand (540 PJ) less what the grid, the generators above and off-grid
    # solar supply. At no cost, so that 2025 reproduces observed supply. Its capacity falls in a straight line to zero
    # in 2040, so the amount that may go unserved is 2/3 of the 2025 amount in 2030, 1/3 in 2035 and nothing from 2040
    #. The availability is set after DEMAND is defined (see UNSERVED
    # below); 0.1% margin so that the 2025 balance always closes.
    ("DELCUNS00", "Business demand not served (phased out by 2040)", None, "DELC", 30.0, 2040, 1.0, "UNSERVED", 0, 5),
    ("DELHUNS00", "Household demand not served (phased out by 2040)", None, "DELH", 30.0, 2040, 1.0, "UNSERVEDH", 0, 5),
    ("EOFFSOL00", "Existing off-grid solar", None, "ELCOFH", 1.2, 2045, 1.0, None, 14.3, 20),      # [ASSUMED] home systems
]

NEW = [  # name, description, input, output, start, eff, annual availability, investment path, FOM, VOM, life, max total GW
    ("EGASCCG01", "New combined-cycle gas turbine", "GASNAT", "ELCGEN", 2028, 0.47, 0.85, path("PPCCCGT"), 16 * INFL, 0, 35, None),
    ("EGASOCG01", "New open-cycle gas turbine", "GASNAT", "ELCGEN", 2028, 0.32, 0.85, path("PPCSCGT"), 12 * INFL, 0, 35, None),
    ("EGASCCS01", "New combined-cycle gas turbine with carbon capture", "GASNAT", "ELCGEN", int(PWR["ST_CCS"]) - 2, 0.47, 0.85, path("PPCCCGTCCS"), 28.89 * INFL, 0, 35, None),
    ("ECOAHRD01", "New coal power plant", "COAHRD", "ELCGEN", 2028, 0.34, 0.70, path("PPCOAL"), 34 * INFL, 0, 50, None),
    ("ENUCLWR01", "New nuclear power plant", "NUCURN", "ELCGEN", int(PWR["ST_NUC"]) - 2, 0.33, 0.85, path("PPRNUCL"), 91.28 * INFL, 0, 60, None),
    ("EHYDLRG01", "New large hydro", None, "ELCGEN", 2028, 1.0, 0.52, path("PPCLHYD"), 21.9 * INFL, 0, 50, 12.5 - 2.678),
    ("EHYDSML01", "New small hydro", None, "ELCGEN", 2028, 1.0, 0.60, path("PPRSHYD"), 25.8 * INFL, 0, 45, 3.5),
    ("ESOLUPV01", "New utility-scale solar PV", None, "ELCGEN", 2028, 1.0, None, scaled(691.0, "PPRSOLPV"), 11 * INFL, 0, 25, None),    # [IRENA] 691 $/kW
    ("EWINONS01", "New onshore wind", None, "ELCGEN", 2028, 1.0, None, scaled(1041.0, "PPRWNDD"), 60 * INFL, 0, 25, 8.2),              # [IRENA] 1,041 $/kW
    ("ESOLCSP01", "New concentrated solar power", None, "ELCGEN", int(PWR["ST_CSP"]) - 2, 1.0, 0.452, path("PPRCSPP"), 178 * INFL, 0, 25, 10.0),
    ("EBIOSTM01", "New biomass power plant", "BIOAGR", "ELCGEN", 2028, 0.31, 0.50, path("PPRBIO"), 64 * INFL, 0, 30, 15.0),
    ("EOFFGEN01", "New small petrol generator", "OILGEN", "ELCOFH", 2028, 0.16, 0.50, [750 * INFL] * 10, 23 * INFL, 0, 8, None),
    ("EH2NGT01", "Hydrogen-fired gas turbine", "HYDGEN", "ELCGEN", 2038, 0.40, 0.85, [v * 1.1 for v in path("PPCSCGT")], 12 * INFL, 0, 35, None),   # [ASSUMED]
    ("EOFFDSL01", "New diesel generator", "OILDSL", "ELCOFF", 2028, 0.33, 0.50, [600 * INFL] * 10, 20 * INFL, 0, 20, None),             # [ASSUMED] cost
    ("EOFFGAS01", "New gas-fired captive plant", "GASCOM", "ELCOFF", 2028, 0.38, 0.60, [900 * INFL] * 10, 16 * INFL, 0, 30, None),     # [ASSUMED] cost
    ("EOFFSOL01", "New off-grid solar for households (home systems, rooftop, mini-grids)", None, "ELCOFH", 2028, 1.0, None, scaled(2 * 691.0, "PPRSOLPV"), 14.3, 0, 20, None),  # [ASSUMED] twice the utility cost
    ("EOFFSOB01", "New off-grid solar for businesses (rooftop and captive)", None, "ELCOFF", 2028, 1.0, None, scaled(2 * 691.0, "PPRSOLPV"), 14.3, 0, 20, None),             # [ASSUMED] same cost
]
# Costs, efficiencies and operating costs of new grid plants come from Power_Analysis.xlsx (EIA / Sargent & Lundy 2024
# for thermal and nuclear, IRENA 2025 for renewables), where given; the values typed above remain for the rest.
NEW = [(n, d, i, o, st, PWR.get("EFF_" + n, eff), None if n == "EHYDLRG01" else afa,
        [1.1 * v for v in PWR["INV_EGASOCG01"]] if n == "EH2NGT01" else PWR.get("INV_" + n, inv), PWR.get("FOM_" + n, fom), PWR.get("VOM_" + n, vom), life, cap)
       for (n, d, i, o, st, eff, afa, inv, fom, vom, life, cap) in NEW]
# BECCS (added December 18, 2026): the model's biomass plant with 90% post-combustion capture. Efficiency, investment and
# variable cost change by the ratios between NETL's co-fired plants with and without capture (Supply_Analysis.xlsx,
# Removal and Hydrogen sheet, Buchheit et al. 2021); the captured biomass CO2 counts as removed from the air (IPCC
# 100 kt CO2 per PJ of residues), and its transport and storage is charged. From the first year for capture.
TS_COST = SUP["TS_COST"]       # CO2 transport and storage, $ million (2024)/kt (Supply_Analysis.xlsx, Removal and Hydrogen: Smith et al. 2021, Africa tier)
_b = next(x for x in NEW if x[0] == "EBIOSTM01")
BECCS_EFF = _b[5] * SUP["BEC_EFFR"]
BECCS_CDR = SUP["BEC_CAPT"] * SUP["BIO_CO2"] / BECCS_EFF          # kt CO2 removed and stored per PJ of electricity
NEW.append(("EBIOCCS01", "New biomass power plant with carbon capture (BECCS)", "BIOAGR", "ELCGEN", int(PWR["ST_CCS"]) - 2, BECCS_EFF, _b[6],
            [v * SUP["BEC_INVR"] for v in _b[7]], _b[8] * SUP["BEC_INVR"], (_b[9] or 0) * SUP["BEC_VOMR"] + BECCS_CDR * TS_COST, _b[10], None))
SOLAR = ["EOFFSOL00", "ESOLUPV01", "EOFFSOL01", "EOFFSOB01"]      # take the hourly solar profile
WIND = ["EWINONS01"]                                 # take the hourly wind profile
# Most that can be built in a 5-year period, GW (the last value holds for all later periods). [ASSUMED], starting
# from what has been observed or planned: off-grid solar from [AFC] (over 1 GW in 2024 -> 2 GW a year to 2030, then
# rising); utility solar from [ETP] (0.8 GW a year before 2030, 7 GW a year by 2050); captive gas from [NERC-C]
# (about 1 GW of new captive licences in the quarter reported); off-grid batteries half the off-grid solar.
# Most that can be built in a period, GW (periods of 2030, 2035, 2040, 2045 and after), for plants the paper below does not cover [ASSUMED].
BUILD_LIMIT = {
    "EBATOFF01": (2.5, 5, 7.5, 10), "EBATOFH01": (2.5, 5, 7.5, 10),
    "EBATGRD01": (10, 20, 30, 40),
}
# Most installed capacity by technology, GW, 2025 to 2070: Dioha, Edomah and Odarno (2026), Prog. Energy 8 014001, Supplementary Table S1
# (Power_Analysis.xlsx, Capacity Limits sheet). The paper's limits are on all capacity of a
# technology; the limit on new plants is the paper's value less the existing plants still standing in that year.
def _standing(name):          # existing capacity by model year: constant, or falling in a straight line to zero in its last year
    e = next(x for x in EXISTING_RAW if x[0] == name)
    return [e[4] if e[5] is None else e[4] * max(0.0, (e[5] - y) / (e[5] - 2025)) for y in YEARS]
def _new_limit(key, existing=(), share=1.0):
    out = [v for v in PWR["LIM_" + key]]
    for n in existing:
        out = [a - b for a, b in zip(out, _standing(n))]
    return [round(max(0.0, v) * share, 2) for v in out]
CCS_CAPTURE = 0.95                                   # [P3] Sargent & Lundy (2024): the costed plant captures 95% (was 0.90 [ASSUMED])

STORAGE = [  # name, description, commodity, start, round-trip efficiency, hours of storage, investment path ($ million (2024)/GW), FOM, life
    ("EBATGRD01", "Grid battery, 4 hours", "ELCGEN", 2028, 0.85, 4, scaled(4 * 192.0, "BAT4"), 25.96 * INFL, 15),     # [IRENA] 192 $/kWh
    ("EBATOFF01", "Off-grid battery for businesses, 4 hours", "ELCOFF", 2028, 0.85, 4, scaled(4 * 300.0, "BAT4"), 25.96 * INFL, 12),  # [ASSUMED] 300 $/kWh
    ("EBATOFH01", "Off-grid battery for households, 4 hours", "ELCOFH", 2028, 0.85, 4, scaled(4 * 300.0, "BAT4"), 25.96 * INFL, 12),
]

STORAGE = [p[:6] + (PWR["INV_EBATGRD01"],) + p[7:] if p[0] == "EBATGRD01" else p for p in STORAGE]

# Networks. The existing network and its expansion are separate processes: the converter (as Veda does) forbids new
# capacity on any process that has an existing stock, which in the first runs stopped the grid from ever growing.
GRID = [  # name, description, input, output, efficiency, existing GW (None = can be built), investment ($ million (2024)/GW), life
    ("ETRANSM00", "Existing transmission network", "ELCGEN", "ELCTRA", 1 - PWR["TLF"], 6.0, None, 50),   # [NERC] loss factor 7.27%; stock [ASSUMED]
    ("EDISTRB00", "Existing distribution network", "ELCTRA", "ELCDIS", PWR["DIST_EFF"], 5.5, None, 70),        # [OLD] efficiency; stock [ASSUMED]
    ("ETRANSM01", "New transmission capacity", "ELCGEN", "ELCTRA", 1 - PWR["TLF"], None, 365 * INFL, 50),   # [OLD] cost
    ("EDISTRB01", "New distribution capacity", "ELCTRA", "ELCDIS", PWR["DIST_EFF"], None, 2502 * INFL, 70),       # [OLD] cost
]
# The grid has to grow: electricity delivered by the grid is at least the
# 2025 level growing GRID_GROWTH a year [ASSUMED 6%: GDP growth of 5% plus one point of catch-up].
# Revised the same day: no fixed growth rate; the grid should not stagnate and should supply roughly half of the
# electricity used by 2070. The floor is GRID_SHARE of the electricity use expected in each year (USE_EXPECTED, PJ,
# from the previous solve of this case; update it if demand changes much).
GRID_SHARE = 0.50
USE_EXPECTED = [216, 305, 410, 534, 700, 913, 1180, 1525, 1880, 2328]
# The grid floor sits on DELGRID00, through which all grid electricity passes before it reaches businesses or households.
DEMAND_DEVICES = [("DELGRID00", "Grid electricity delivered to all users", "ELCDIS", "ELCUSE"),
                  ("DELCGRD00", "Use of grid electricity, businesses", "ELCUSE", "DELC"), ("DELCOFF00", "Use of off-grid electricity, businesses", "ELCOFF", "DELC"),
                  ("DELHGRD00", "Use of grid electricity, households", "ELCUSE", "DELH"), ("DELHOFF00", "Use of off-grid electricity, households", "ELCOFH", "DELH")]
# The sets retire only by 2040, so they do not vanish in 2030. Existing sets retire in a straight line to zero in 2040;
# [ASSUMED] while they stand they produce at least the share below of what the remaining sets can.
GENSET_USE_FLOOR = 0.95   # was 0.5; raised the same day: generation displaced by the ceilings on captive gas and hydro goes to the generators until they retire
# Least utility solar on the grid, GW, 2030 to 2070.
# [ASSUMED] size: 0.8 GW a year from 2028, the pace the Energy Transition Plan gives for the 2020s, held to 2070.
SOLAR_FLOOR_GW = [round(2.0 + 0.8 * (y - 2030), 1) for y in YEARS[1:]]
PETROL_IMPORT_END = 2030     # no imports of any petroleum product from this year
NO_IMPORT = [None if y < PETROL_IMPORT_END else "EPS" for y in YEARS]      # yearly ceiling on a product import; EPS is zero (was 0.001 until December 21, 2026)
HYDROCARBON_IMPORT_END = 2040   # no LPG imports from this year either: no hydrocarbon is imported from 2040, oil and gas are only exported
NO_LPG_IMPORT = [None if y < HYDROCARBON_IMPORT_END else "EPS" for y in YEARS]

EMISSION_FACTORS = {  # [IPCC] kt per PJ of fuel burnt: CO2, CH4, N2O
    "GASNAT": (56.1, 0.001, 0.0001),
    "OILGEN": (69.3, 0.003, 0.0006),                 # motor gasoline
    "OILDSL": (74.1, 0.003, 0.0006),                 # gas/diesel oil
    # GASCOM has no factor of its own: all of it passes through GASDST00, which takes GASNAT, so it is counted there.
    "OILKER": (71.9, 0.003, 0.0006),                 # household kerosene [IPCC other kerosene]
    "OILJET": (71.5, 0.0005, 0.002),                 # jet fuel [IPCC jet kerosene, aviation defaults]
    "OILLPG": (63.1, 0.001, 0.0001),
    "OILHFO": (77.4, 0.003, 0.0006),
    "BIOMSW": (SUP["MSW_CO2"], 0.030, 0.004),        # municipal waste: fossil share of the carbon only [IPCC, Supply_Analysis.xlsx]
    "BIOWOO": (0.0, 0.300, 0.004),                   # fuelwood in households (CO2 counted as zero, biogenic) [IPCC residential default]
    "COAHRD": (94.6, 0.001, 0.0015),
    "BIOAGR": (0.0, 0.030, 0.004),                   # CO2 from biomass counted as zero (biogenic)
    "BIOGAS": (0.0, 0.005, 0.0001),                  # biogas burnt in stoves (CO2 biogenic) [IPCC 2006, Vol. 2, ch. 2, Table 2.5, other biomass gas]
}
GWP = {"TOTCO2": 1, "TOTCH4": 28, "TOTN2O": 265}    # 100-year global warming potentials, IPCC Fifth Assessment Report
# Gas balances are equalities: without this, gas produced and handled (with its methane) could be left unused, which
# would let the model strip LPG from gas it then threw away.
#
GAS_FX = {"GASRSV", "GASRAW", "GASNAT", "GASCOM", "GASFDS"}

# Demand. The old model's demand series [OLD] is used in every year, 2025 included. It is the full demand for electricity
# services, so the part the grid cannot deliver is met off-grid (existing gensets and off-grid solar, then whatever is
# cheapest). The grid figures below are kept only to report the grid / off-grid split of 2025.
OLD_DEMAND = dict(zip(YEARS, [float(v) for v in ["540.24", "724.28", "971.35", "1256.42", "1552.53", "1872.66", "2192.79", "2512.92", "2833.05", "3153.18"]]))
GRID_GEN_2025 = PWR["GEN_2025_PJ"]                                          # [NERC] grid generation 2025, PJ
DELIVERED_2025 = GRID_GEN_2025 * (1 - PWR["TLF"]) * PWR["DIST_EFF"]                  # after network losses
# The demand side comes from the bottom-up analysis workbooks (see demand_side.py): service demands generated outside
# TIMES, the devices that exist in 2025 and the ones the model may buy.
import demand_side
_DFOLDER = next(p for p in (os.path.join(HERE, "..", "demand"), os.path.join(HERE, "demand_in")) if os.path.exists(os.path.join(p, "Household_Analysis_Revised_1.xlsx")))
DS = demand_side.build(_DFOLDER, (SUP["NEU_BITUMEN_PJ"], SUP["NEU_LUBES_PJ"]), lpg2025=SUP["LPG_USE_2025"])   # 2025 LPG use calibrated to NMDPRA (December 20, 2026)
# Primary steel routes: Steel_Routes.xlsx in the demand folder, sheet Steel, rows 13-15 (Vogl et al. 2018; Rosner et al. 2023).
STEEL_BOOK = os.path.join(_DFOLDER, "Steel_Routes.xlsx")
def _steel_routes():
    """Primary steel routes: sheet Steel, rows 13-15."""
    from openpyxl import load_workbook as _lw
    wb = _lw(STEEL_BOOK, data_only=True, read_only=True)
    st = [r for r in wb["Steel"].iter_rows(min_row=13, max_row=15, values_only=True)]
    routes = [dict(desc=r[0], fuel=r[1], gj=float(r[2]), elc=float(r[3]), inv=float(r[6]), fom=float(r[7]), life=int(r[8]), afa=float(r[9])) for r in st]
    assert [r["fuel"] for r in routes] == ["COAHRD", "GASCOM", "HYDGEN"], routes
    return routes
STEEL_ROUTES = _steel_routes()
# Fuel sold in 2025 [NMDPRA-S], PJ: gasoline 50 million liters a day, diesel 16.
SOLD = {"OILGEN": 50e6 * 365 * 32.8e-9, "OILDSL": 16e6 * 365 * 36.0e-9, "OILKER": 2.6e6 * 365 * 34.7e-9, "OILLPG": 5000 * 365 * 46.0e-6}
# the bottom-up estimates stand, and generators take what is left of fuel
# sales after transport, industry and agriculture. Gasoline and diesel generator output in 2025 is therefore the fuel
# left x efficiency (not below a tenth of the NBS-share estimate); gas-fired captive output stays on the NBS share.
SELFGEN["EOFFGEN00"] = max(0.1 * SELFGEN["EOFFGEN00"], (SOLD["OILGEN"] - DS["USE2025"].get("OILGEN", 0)) * 0.16)
SELFGEN["EOFFDSL00"] = max(0.1 * SELFGEN["EOFFDSL00"], (SOLD["OILDSL"] - DS["USE2025"].get("OILDSL", 0)) * 0.33)
EXISTING = [(e[:7] + (_AF(e[0], e[4]),) + e[8:]) if e[0] in ("EOFFGEN00", "EOFFDSL00") else e for e in EXISTING]
DEMAND_2025 = DS["USE2025"]["DELC"] + DS["USE2025"]["DELH"]                      # electricity at the point of use in 2025, all sectors
HH_SHARE_2025 = DS["USE2025"]["DELH"] / DEMAND_2025
OFFSOL_2025 = 1.2 * CAP2ACT * sum(HOURLY["pv"].values()) / len(HOURLY["pv"])
# Unserved demand = bottom-up electricity use less what the grid, the generators and off-grid solar can supply.
GRID_FLOOR = [round(GRID_SHARE * u, 1) for u in USE_EXPECTED[1:]]
UNSERVED_2025 = max(0.0, DEMAND_2025 - GRID_TOP_2025 - sum(SELFGEN.values()) - OFFSOL_2025)
# Demand not served is shared between households and businesses in proportion to their 2025 electricity use [ASSUMED].
EXISTING_RAW = EXISTING
CAP_LIMIT = {   # new plant: most capacity by model year, GW
    "EGASCCG01": _new_limit("CCGT", ["EGASCCG00"]), "EGASOCG01": _new_limit("SCGT", ["EGASOCG00"]), "EGASCCS01": _new_limit("CCS"), "ECOAHRD01": _new_limit("COAL"),
    "EHYDLRG01": _new_limit("LHYD", ["EHYDLRG00"]), "EHYDSML01": _new_limit("SHYD"), "ESOLUPV01": _new_limit("PVU"), "ESOLCSP01": _new_limit("CSP"),
    "EWINONS01": _new_limit("WIND"), "ENUCLWR01": _new_limit("NUC"), "EBIOSTM01": _new_limit("BIO"),
    # off-grid solar: the paper's single limit, less existing systems, shared equally between households and businesses [ASSUMED]
    "EOFFSOL01": _new_limit("PVO", ["EOFFSOL00"], 0.5 * PWR["PVO_SCALE"]), "EOFFSOB01": _new_limit("PVO", ["EOFFSOL00"], 0.5 * PWR["PVO_SCALE"]),   # scaled with the off-grid share
}
# Projects (Power_Analysis.xlsx, Projects sheet): those under construction or committed are built; the rest are not forced. All
# and take precedence, so where the projects in total exceed a limit above, the project total becomes the limit.
PROJECT_TECH = {"EGASCCG01": "CCGT", "EHYDLRG01": "LHYD", "EWINONS01": "WIND", "ECOAHRD01": "COAL", "EOFFSOL01": "PVO"}
PROJECT_FLOOR = {p: [round(v, 3) for v in PWR["PRJ_" + k]] for p, k in PROJECT_TECH.items()}        # least new capacity in each period, GW
for _p, _k in PROJECT_TECH.items():
    CAP_LIMIT[_p] = [max(a, round(c + 0.001, 3)) if c > 0 else a for a, c in zip(CAP_LIMIT[_p], PWR["PRJC_" + _k])]
assert all(f + 0.0005 >= c for f, c in zip(SOLAR_FLOOR_GW, PWR["PRJC_PVU"][1:])), "utility solar projects exceed the solar floor: raise the floor"
# Captive gas plants come under the paper's gas ceiling: new grid combined-cycle plants and new captive gas plants together
# may not exceed the combined-cycle limit for new plants, less the existing captive plants still standing.
GAS_JOINT_LIMIT = [round(max(a - b, 0.001), 3) for a, b in zip(CAP_LIMIT["EGASCCG01"], _standing("EOFFGAS00"))]
GENSET_FLOOR = {n: [round(GENSET_USE_FLOOR * SELFGEN[n] * max(0.0, (GENSET_END - y) / (GENSET_END - 2025)), 2) for y in YEARS] for n in ("EOFFGEN00", "EOFFDSL00")}
GAS_SHARE = [round(v, 4) for v in PWR["GAS_SHARE"]]      # most of all electricity generated that gas may supply, by model year
EXISTING = [tuple((max(UNSERVED_2025 * (1 - HH_SHARE_2025), 0.01) * 1.001 / (30.0 * CAP2ACT)) if v == "UNSERVED" else (max(UNSERVED_2025 * HH_SHARE_2025, 0.01) * 1.001 / (30.0 * CAP2ACT)) if v == "UNSERVEDH" else v for v in e) for e in EXISTING]

def estimate_2025():
    """The 2025 balance the data above imply, by hand (PJ of electricity, PJ of fuel, kt CO2-equivalent)."""
    ex = {e[0]: e for e in EXISTING}
    gridgas = sum(ex[n][4] * CAP2ACT * GRID_AF[n] / ex[n][6] for n in ex if ex[n][2] == "GASNAT")
    fuel = {"GASNAT": gridgas, "GASCOM": SELFGEN["EOFFGAS00"] / 0.35, "OILGEN": SELFGEN["EOFFGEN00"] / 0.16, "OILDSL": SELFGEN["EOFFDSL00"] / 0.33}
    ghg = sum(q * sum(EMISSION_FACTORS["GASNAT" if f == "GASCOM" else f][k] * g for k, g in enumerate(GWP.values())) for f, q in fuel.items())
    return dict(grid=GRID_TOP_2025, consumed=CONSUMED_2025, solar=OFFSOL_2025, selfgen=SELFGEN, unserved=UNSERVED_2025, fuel=fuel, ghg=ghg)
EST2025 = estimate_2025()

# Peak reserve (Power_Analysis.xlsx, Peak Reserve sheet): in the evening peak hour of the wet season (highest demand,
# lowest hydro output) firm capacity on the grid must exceed the load by the margin, from RSV_YEAR.
PEAK_TS = ["W2H20"]        # the timeslice with the highest demand in the load shape (the converter takes one peak slice)
PEAK_CREDIT = [("EHYDLRG00,EHYDLRG01,EHYDSML01", PWR["PK_0"]), ("EGASSTM00", PWR["PK_1"]), ("EGASOCG00", PWR["PK_2"]), ("EGASCCG00", PWR["PK_3"]),
               ("EGASCCG01,EGASOCG01,EGASCCS01,ECOAHRD01,ENUCLWR01,EH2NGT01", PWR["PK_4"]), ("EBIOSTM01,EBIOCCS01", PWR["PK_5"]), ("ESOLCSP01", PWR["PK_6"]),
               ("ESOLUPV01", PWR["PK_7"]), ("EWINONS01", PWR["PK_8"]), ("EBATGRD01", PWR["PK_9"])]
DISCOUNT, HURDLE = 0.10, 0.12        # [OLD] system discount rate; [IRENA] cost of capital assumed for Africa


# ------------------------------------------------------------------------------------------------ writing
BOLD, TAG = Font(bold=True), PatternFill("solid", fgColor="DDEBF7")

def table(ws, row, col, tag, header, rows, note=None):
    """A Veda table: the tag, the header row, the data rows. -> the next free row."""
    if note:
        ws.cell(row, col, note).font = Font(italic=True, color="555555")
        row += 1
    c = ws.cell(row, col, tag); c.font = BOLD; c.fill = TAG
    for j, h in enumerate(header):
        ws.cell(row + 1, col + j, h).font = BOLD
    for i, r in enumerate(rows):
        for j, v in enumerate(r):
            if v is not None and v != "":
                ws.cell(row + 2 + i, col + j, round(v, 12) if isinstance(v, float) else v)
    return row + 3 + len(rows)

def book(sheets):
    wb = Workbook(); wb.remove(wb.active)
    return wb, {s: wb.create_sheet(s) for s in sheets}

def save(wb, out, name):
    p = os.path.join(out, name); os.makedirs(os.path.dirname(p), exist_ok=True)
    from us_spelling import normalize; normalize(wb); wb.properties.creator = "Michael O. Dioha"   # American spelling of labels and notes
    for ws in wb:
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = min(46, max(10, max(len(str(c.value)) for c in col if c.value is not None) + 2)) if any(c.value is not None for c in col) else 10
    wb.save(p); print("wrote", name)

PROC = ["Sets", "TechName", "TechDesc", "Tact", "Tcap", "Tslvl", "PrimaryCG", "Vintage"]
INS = ["TimeSlice", "LimType", "Attribute", "Year", "Other_Indexes", REG, "Pset_PN", "Cset_CN"]


def syssettings(out):
    wb, s = book(["Regions", "TimeSlices", "TimePeriods", "Defaults", "Constants", "YearFractions"])
    table(s["Regions"], 2, 2, "~BookRegions_Map", ["BookName", "Region"], [(REG, REG)], "One region: Nigeria.")
    hours = [f"H{h:02d}" for h in range(1, 25)]
    rows = [((["D", "W"][i] if i < 2 else None), (["1", "2", "3"][i] if i < 3 else None), hours[i]) for i in range(24)]
    table(s["TimeSlices"], 2, 2, "~TimeSlices", ["Season", "Weekly", "DayNite"], rows,
          "Seasons D (dry) and W (wet); representative days 1-3; hours H01-H24. A timeslice is named season+day+hour, e.g. D1H01.")
    r = table(s["TimePeriods"], 2, 2, "~StartYear", [2023], [], "First year of the horizon. Ten 5-year periods give the milestone years 2025, 2030, ... 2070.")
    r = table(s["TimePeriods"], r, 2, "~ActivePDef", ["P5x10"], [])
    table(s["TimePeriods"], r, 2, "~TimePeriods", ["P5x10"], [(5,)] * 10)
    r = table(s["Defaults"], 2, 2, "~Currencies", ["Currency"], [(CUR,)], "Million US dollars of 2024.")
    table(s["Defaults"], r, 2, "~DefUnits", ["Option", "PWR"], [("Process_ActUnit", "PJ"), ("Process_CapUnit", "GW"), ("Commodity_Unit", "PJ")])
    table(s["Constants"], 2, 2, "~TFM_INS", ["TimeSlice", "LimType", "Attribute", "Year", "AllRegions"],
          [(None, None, "G_DYEAR", None, 2025), (None, None, "Discount", 2025, DISCOUNT)], "Discounting: base year of discounting and the system discount rate.")
    table(s["YearFractions"], 2, 2, "~TFM_INS", ["TimeSlice", "LimType", "Attribute", "Year", "AllRegions"],
          [(t, None, "YRFR", None, HOURLY["yrfr"][t]) for t in HOURLY["slices"]], "Share of the year in each timeslice (all equal: 1/144).")
    save(wb, out, "SysSettings.xlsx")


def base(out):
    wb, s = book(["Commodities", "Supply", "Plants", "Grid", "Emissions"])
    table(s["Commodities"], 2, 2, "~FI_Comm", ["Csets", "CommName", "CommDesc", "Unit", "LimType", "CTSLvl", "PeakTS", "Ctype"],
          [(c[0], c[1], c[2], c[3], "FX" if c[1] in GAS_FX else None, c[4], ",".join(PEAK_TS) if c[1] == "ELCGEN" and PWR["RSV"] else None, c[5]) for c in COMMODITIES], "Every commodity of the power sector. Gas balances are equalities (FX): gas produced cannot be thrown away unseen.")
    r = table(s["Supply"], 2, 2, "~FI_Process", PROC, [(p[0], p[1], p[2], "PJ", "PJa", "ANNUAL", None, None) for p in SUPPLY], "Fuel supply processes.")
    table(s["Supply"], r, 2, "~FI_T", ["TechName", "Comm-OUT"] + [f"COST~{y}" for y in YEARS] + ["ACT_BND~UP~0"] + [f"ACT_BND~UP~{y}" for y in YEARS],
          [(p[1], p[3], *p[4], *([5] + COAL_LIMIT if p[1] == "MINCOAHRD1" else [5] + RESIDUE_LIMIT if p[1] == "MINBIOAGR1" else [5] + NO_IMPORT if p[1] in ("IMPOILGEN1", "IMPOILDSL1") else [None] * 11)) for p in SUPPLY],
          "Fuel cost at the plant gate, MUSD24 per PJ (equal to USD per GJ).")
    r = table(s["Plants"], 2, 2, "~FI_Process", PROC, [("PRE" if p[3] in ("DELC", "DELH") else "ELE", p[0], p[1], "PJ", "GW", "DAYNITE", None, None) for p in EXISTING], "Plants that exist in 2025.")
    rows = []
    for name, _d, inp, outc, stock, gone, eff, afa, fom, life in EXISTING:
        rows.append((name, inp, outc, stock, 0 if gone else stock, eff, afa, fom, life, CAP2ACT))
    hdr = ["TechName", "Comm-IN", "Comm-OUT", "STOCK", "STOCK~RET", "EFF", "AFA", "FIXOM", "LIFE", "CAP2ACT"]
    # the retirement column is written per plant, since the year differs
    ws = s["Plants"]; r0 = r
    ws.cell(r0, 2, "Existing capacity (GW) and the year it has all retired (linear in between); efficiency; annual availability; fixed cost MUSD24/GW.").font = Font(italic=True, color="555555")
    c = ws.cell(r0 + 1, 2, "~FI_T"); c.font = BOLD; c.fill = TAG
    cols = ["TechName", "Comm-IN", "Comm-OUT", "STOCK~2025", "STOCK~2030", "STOCK~2035", "STOCK~2040", "STOCK~2045", "STOCK~2050", "STOCK~2070", "EFF", "AFA", "FIXOM", "LIFE", "CAP2ACT", "NCAP_BND~UP~0", "NCAP_BND~UP~2025"]
    for j, h in enumerate(cols): ws.cell(r0 + 2, 2 + j, h).font = BOLD
    for i, (name, _d, inp, outc, stock, gone, eff, afa, fom, life) in enumerate(EXISTING):
        st = {2025: stock, 2030: None, 2035: None, 2040: None, 2045: None, 2050: None, 2070: stock if gone is None else 0}
        if gone: st[gone] = 0
        if name in ("EOFFGEN00", "EOFFDSL00"): st[2030] = st[2035] = stock      # generator sets stay until 2035, gone in 2040
        vals = [name, inp, outc, st[2025], st[2030], st[2035], st[2040], st[2045], st[2050], st[2070], eff, afa, round(fom, 4), life, CAP2ACT, 5, 0]
        for j, v in enumerate(vals):
            if v is not None: ws.cell(r0 + 3 + i, 2 + j, v)
    r = table(s["Grid"], 2, 2, "~FI_Process", PROC,
              [("DISTR", g[0], g[1], "PJ", "GW", "DAYNITE", None, None) for g in GRID] + [("PRE", d[0], d[1], "PJ", "GW", "DAYNITE", None, None) for d in DEMAND_DEVICES],
              "Networks and the two ways demand is met (grid, off-grid).")
    rows = [(g[0], g[2], g[3], g[5], g[5], g[4], 1.0, round(g[6], 4) if g[6] else None, g[7], CAP2ACT, HURDLE if g[6] else None) for g in GRID]   # new networks at the hurdle rate
    rows = [r_ + (None,) * 10 for r_ in rows]
    rows += [(d[0], d[2], d[3], None, None, 1.0, None, None, None, CAP2ACT, None) + (None,) * 10 for d in DEMAND_DEVICES]
    table(s["Grid"], r, 2, "~FI_T", ["TechName", "Comm-IN", "Comm-OUT", "STOCK~2025", "STOCK~2070", "EFF", "AFA", "INVCOST", "LIFE", "CAP2ACT", "DISCRATE", "ACT_BND~LO~0"] + [f"ACT_BND~LO~{y}" for y in YEARS[1:]], rows,
          "Network efficiency (1 - losses), existing capacity GW, cost of expansion MUSD24/GW.")
    # 2025 calibration: grid deliveries in 2025 may not exceed what NERC recorded (plus 1%). Plant availability alone
    # allowed 11% more, which let the grid displace generators in 2025 and left gasoline use 14% below recorded sales.
    table(s["Grid"], r, 30, "~FI_T", ["TechName", "ACT_BND~UP~2025"], [("DELGRID00", round(GRID_TOP_2025 * 1.01, 1))], "Most grid electricity delivered in 2025, PJ: NERC generation less network losses, plus 1%.")
    fuels = list(EMISSION_FACTORS)
    r = table(s["Emissions"], 2, 2, "~COMEMI", ["CommName"] + fuels,
              [(g, *[EMISSION_FACTORS[f][k] for f in fuels]) for k, g in enumerate(["TOTCO2", "TOTCH4", "TOTN2O"])],
              "Emission factors, kt per PJ of fuel burnt (2006 IPCC Guidelines defaults).")
    table(s["Emissions"], r, 2, "~COMAGG", ["CommName"] + list(GWP) + ["TOTCDR"], [("TOTGHG", *GWP.values(), -1)],
          "CO2-equivalent total: each gas times its 100-year global warming potential (IPCC AR5).")
    save(wb, out, f"VT_{REG}_PWR_V01.xlsx")


def subres(out):
    wb, s = book(["NewPlants", "Storage"])
    r = table(s["NewPlants"], 2, 2, "~FI_Process", PROC, [("ELE", p[0], p[1], "PJ", "GW", "DAYNITE", None, None) for p in NEW], "Plants the model may build.")
    BL = ["NCAP_BND~UP~0", "NCAP_BND~UP~2030", "NCAP_BND~UP~2035", "NCAP_BND~UP~2040", "NCAP_BND~UP~2045"]
    bl = lambda n: (5, *BUILD_LIMIT[n]) if n in BUILD_LIMIT else (None,) * 5
    hdr = ["TechName", "Comm-IN", "Comm-OUT", "START", "EFF", "AFA", "FIXOM", "VAROM", "LIFE", "CAP2ACT", "DISCRATE", "CAP_BND~UP~0"] + [f"CAP_BND~UP~{y}" for y in YEARS[1:]] + [f"ENV_ACT~TOTCO2", "ENV_ACT~TOTCO2S", "ENV_ACT~TOTCDR"] + BL + [f"INVCOST~{y}" for y in YEARS]
    rows = []
    for name, _d, inp, outc, start, eff, afa, inv, fom, vom, life, cap in NEW:
        ccs = name == "EGASCCS01"
        cut = CCS_CAPTURE * EMISSION_FACTORS["GASNAT"][0] / eff if ccs else None
        bec = name == "EBIOCCS01"
        if ccs: vom = (vom or 0) + cut * TS_COST           # transport and storage of the captured CO2
        stored = cut if ccs else (round(BECCS_CDR, 3) if bec else None)
        rows.append((name, inp, outc, start, eff, afa, round(fom, 4), round(vom, 4) if vom else None, life, CAP2ACT, HURDLE, *((5, *[max(v, 0.001) for v in CAP_LIMIT[name][1:]]) if name in CAP_LIMIT else (None,) * 10), -cut if ccs else None, stored, stored if bec else None, *bl(name), *[round(v, 3) for v in inv]))
    table(s["NewPlants"], r, 2, "~FI_T", hdr, rows,
          "First year available; efficiency; availability; costs MUSD24/GW; hurdle rate; most installed capacity GW by year (CAP_BND: Dioha et al 2026, Table S1, less existing plants; 0.001 stands for none); most that can be built in a period, GW (NCAP_BND; option 5 = the last value holds afterwards); investment cost path.")
    table(s["NewPlants"], r, 45, "~FI_T", ["TechName", "CAP_BND~LO~0"] + [f"CAP_BND~LO~{y}" for y in YEARS[1:]], [("ESOLUPV01", 5, *SOLAR_FLOOR_GW)],
          "Least utility solar on the grid, GW.")
    table(s["NewPlants"], r, 60, "~FI_T", ["TechName", "ACT_BND~UP~0", f"ACT_BND~UP~{GENSET_END}"], [("EOFFGEN01", 5, 0.001), ("EOFFDSL01", 5, 0.001)],
          f"Petrol and diesel generators produce nothing from {GENSET_END}; 0.001 stands for none.")
    r = table(s["Storage"], 2, 2, "~FI_Process", PROC, [("STG", p[0], p[1], "PJ", "GW", "DAYNITE", p[2], None) for p in STORAGE], "Batteries.")
    hdr = ["TechName", "Comm-IN", "Comm-OUT", "START", "S_EFF", "FIXOM", "LIFE", "CAP2ACT", "DISCRATE"] + BL + [f"INVCOST~{y}" for y in YEARS]
    table(s["Storage"], r, 2, "~FI_T", hdr, [(p[0], p[2], p[2], p[3], p[4], round(p[7], 4), p[8], CAP2ACT, HURDLE, *bl(p[0]), *[round(v, 3) for v in p[6]]) for p in STORAGE],
          "Round-trip efficiency; cost per GW of power for the stated hours of storage.")
    save(wb, out, "SubRES_TMPL/SubRES_PWR_NewTechs.xlsx")


def offgrid_solar_rule(ws, share, row=5):
    # Off-grid solar PV meets no more than a share of national electricity demand (Dioha et al 2026, Table S1, footnote b).
    ws.cell(row=2, column=2, value="~UC_Sets: R_E: AllRegions"); ws.cell(row=3, column=2, value="~UC_Sets: T_E: ")
    table(ws, row, 2, "~UC_T", ["UC_N", "Pset_PN", "LimType", "UC_ACT~2025", "UC_ACT~0", "UC_RHSRT~2025", "UC_RHSRT~0", "UC_Desc"],
          [("UC_OFFSOLAR", "DELGRID00", "LO", share, 5, "EPS", 5, "Off-grid solar at most a share of electricity delivered"),
           *[("UC_OFFSOLAR", p_, "LO", share, 5, None, None, None) for p_ in ("DELCOFF00", "DELHOFF00", "DELCUNS00", "DELHUNS00")],
           *[("UC_OFFSOLAR", p_, "LO", -1, 5, None, None, None) for p_ in ("EOFFSOL00", "EOFFSOL01", "EOFFSOB01")]],
          f"share x electricity delivered - off-grid solar output >= 0, every year; share = {share:.0%}.")


def scenarios(out):
    wb, s = book(["OffGridSolar", "Projects", "GasShare", "GridGasShare", "CaptiveShare", "HydroShare", "Gensets", "DieselSets", "GensetReplace"])
    offgrid_solar_rule(s["OffGridSolar"], PWR["OFFSOL_SHARE"])
    table(s["Projects"], 2, 2, "~TFM_INS", INS, [(None, "LO", "NCAP_BND", y, None, v or "EPS", p, None) for p, f in PROJECT_FLOOR.items() for i, (y, v) in enumerate(zip(YEARS, f)) if any(f[:i + 1]) and any(f[i:])],
          "Least new capacity built in each period, GW: projects under construction or committed (Power_Analysis.xlsx, Projects sheet). EPS = none in that period.")
    # Gas supplies no more than a share of all electricity generated, grid and off-grid.
    gens = [(p[0], p[2]) for p in EXISTING if p[3] in ("ELCGEN", "ELCOFF", "ELCOFH")] + [(p[0], p[2]) for p in NEW if p[3] in ("ELCGEN", "ELCOFF", "ELCOFH")]
    for sheet, uc, shares, member, desc in (
            ("GasShare", "UC_GASSHARE", GAS_SHARE, lambda p, inp: inp in ("GASNAT", "GASCOM"), "Gas at most a share of all electricity generated"),
            ("GridGasShare", "UC_GRIDGASSHARE", [round(v, 4) for v in PWR["GRIDGAS_SHARE"]], lambda p, inp: inp == "GASNAT", "Grid gas at most a share of all electricity generated"),
            ("CaptiveShare", "UC_CAPTSHARE", [round(v, 4) for v in PWR["CAPTIVE_SHARE"]], lambda p, inp: inp == "GASCOM", "Captive gas at most a share of all electricity generated"),
            ("HydroShare", "UC_HYDSHARE", [round(v, 4) for v in PWR["HYDRO_SHARE"]], lambda p, inp: p.startswith("EHYD"), "Hydro at most a share of all electricity generated")):
        ws = s[sheet]
        ws.cell(row=2, column=2, value="~UC_Sets: R_E: AllRegions"); ws.cell(row=3, column=2, value="~UC_Sets: T_E: ")
        rows = [(uc, p, "LO", *[(round(g - 1, 4) if member(p, inp) else g) or "EPS" for g in shares], 5,
                 "EPS" if i == 0 else None, 5 if i == 0 else None, desc if i == 0 else None) for i, (p, inp) in enumerate(gens)]
        table(ws, 5, 2, "~UC_T", ["UC_N", "Pset_PN", "LimType"] + [f"UC_ACT~{y}" for y in YEARS] + ["UC_ACT~0", "UC_RHSRT~2025", "UC_RHSRT~0", "UC_Desc"], rows,
              "share x all generation (grid and off-grid) - generation of the group >= 0, by year (a share of 100% means no ceiling in that year).")
    gens_ = [(p[0], p[2]) for p in EXISTING if p[3] in ("ELCGEN", "ELCOFF", "ELCOFH")] + [(p[0], p[2]) for p in NEW if p[3] in ("ELCGEN", "ELCOFF", "ELCOFH")]
    for sheet, uc, key, member, desc in (
            ("Gensets", "UC_PETROLSETS", "GENSETP_SHARE", lambda p, inp: inp == "OILGEN", "Petrol generators at least a share of all electricity generated"),
            ("DieselSets", "UC_DIESELSETS", "GENSETD_SHARE", lambda p, inp: inp == "OILDSL", "Diesel generators at least a share of all electricity generated"),
            ("GensetReplace", "UC_REPLSHARE", "REPLACE_SHARE", lambda p, inp: inp in ("OILGEN", "OILDSL") or p.startswith("EOFFSO"), "Generators plus off-grid solar at least a share of all electricity generated")):
        ws = s[sheet]
        ws.cell(row=2, column=2, value="~UC_Sets: R_E: AllRegions"); ws.cell(row=3, column=2, value="~UC_Sets: T_E: ")
        gs = [round(v, 4) for v in PWR[key]]
        rows = [(uc, p, "LO", *[(round(1 - g, 4) if member(p, inp) else -g) or "EPS" for g in gs], 5,
                 "EPS" if i == 0 else None, 5 if i == 0 else None, desc if i == 0 else None) for i, (p, inp) in enumerate(gens_)]
        table(ws, 5, 2, "~UC_T", ["UC_N", "Pset_PN", "LimType"] + [f"UC_ACT~{y}" for y in YEARS] + ["UC_ACT~0", "UC_RHSRT~2025", "UC_RHSRT~0", "UC_Desc"], rows,
              f"output of the group - share x all generation >= 0 by year (a share of 0 means no floor). The generators retire by {GENSET_END} and off-grid solar replaces them.")
    save(wb, out, "SuppXLS/Scen_BAU_Bounds.xlsx")
    wb, s = book(["Demand", "LoadShape", "GridShare", "GasCapacity", "Biomass", "DACGrowth"])
    # Biomass power with and without capture share the paper's biomass ceiling (December 18, 2026; hydro and biomass are held at Dioha et al.'s limits in every case).
    ws = s["Biomass"]; _uc_header(ws)
    table(ws, 5, 2, "~UC_T", ["UC_N", "Pset_PN", "LimType", "UC_CAP~2025", "UC_CAP~0"] + [f"UC_RHSRT~{y}" for y in YEARS] + ["UC_RHSRT~0", "UC_Desc"],
          [("UC_BIOCAP", "EBIOSTM01", "UP", 1, 5, *[max(v, 0.001) for v in _new_limit("BIO")], 5, "New biomass plants with and without capture within the biomass ceiling"), ("UC_BIOCAP", "EBIOCCS01", "UP", 1, 5)],
          "New biomass plants + new BECCS plants <= the paper's biomass ceiling, GW (Dioha et al 2026, Table S1).")
    # Direct air capture grows from a first plant at most 20% a year (Realmonte et al. 2019; Supply_Analysis.xlsx, Removal and Hydrogen).
    ws = s["DACGrowth"]; _uc_header(ws)
    table(ws, 5, 2, "~UC_T", ["UC_N", "Pset_PN", "LimType", "UC_ACT~2025", "UC_ACT~0"] + [f"UC_RHSRT~{y}" for y in YEARS] + ["UC_RHSRT~0", "UC_Desc"],
          [("UC_DACGROW", "DACHT01", "UP", 1, 5, *[round(v, 1) or "EPS" for v in SUP["DAC_CAP"]], 5, "Direct air capture within its build-up path"), ("UC_DACGROW", "DACLT01", "UP", 1, 5)],
          "CO2 removed by both DAC routes <= 1 Mt in the first year (2035), growing at most 20% a year, kt.")
    ws = s["GasCapacity"]
    ws.cell(row=2, column=2, value="~UC_Sets: R_E: AllRegions"); ws.cell(row=3, column=2, value="~UC_Sets: T_E: ")
    table(ws, 5, 2, "~UC_T", ["UC_N", "Pset_PN", "LimType", "UC_CAP~2025", "UC_CAP~0"] + [f"UC_RHSRT~{y}" for y in YEARS] + ["UC_RHSRT~0", "UC_Desc"],
          [("UC_GASCAP", "EGASCCG01", "UP", 1, 5, *GAS_JOINT_LIMIT, 5, "New grid combined-cycle and captive gas capacity within the gas ceiling"), ("UC_GASCAP", "EOFFGAS01", "UP", 1, 5)],
          "New grid combined-cycle plants + new captive gas plants <= the paper's combined-cycle ceiling for new plants less existing captive plants, GW (Dioha et al 2026, Table S1).")
    # The grid supplies at least GRID_SHARE of all electricity delivered, in every year and every case.
    # Until December 15, 2026 the reference case used a fixed floor in PJ taken from an earlier solve; a share follows demand when demand changes.
    ws = s["GridShare"]
    ws.cell(row=2, column=2, value="~UC_Sets: R_E: AllRegions"); ws.cell(row=3, column=2, value="~UC_Sets: T_E: ")
    g = GRID_SHARE
    table(ws, 5, 2, "~UC_T", ["UC_N", "Pset_PN", "LimType", "UC_ACT~2025", "UC_ACT~0", "UC_RHSRT~2025", "UC_RHSRT~0", "UC_Desc"],
          [("UC_GRIDSHARE", "DELGRID00", "LO", round(1 - g, 4), 5, "EPS", 5, "Grid deliveries at least half of electricity delivered"),
           *[("UC_GRIDSHARE", p_, "LO", -g, 5, None, None, None) for p_ in ("DELCOFF00", "DELHOFF00", "DELCUNS00", "DELHUNS00")]],
          "(1 - share) x grid - share x off-grid - share x not served >= 0, every year.")
    table(s["Demand"], 2, 2, "~TFM_INS", INS, [(None, None, "COM_PROJ", y, None, DS["PES"][d[0]][i], None, d[0]) for d in DS["DEMANDS"] if d[3] == "DAYNITE" for i, y in enumerate(YEARS)],
          "Electricity service demands, PJ, from the bottom-up analyses (household appliances; electricity in industry, commerce and agriculture).")
    table(s["LoadShape"], 2, 2, "~TFM_INS", INS, [(t, None, "COM_FR", 2025, None, HOURLY["demfr"][t], None, d[0]) for d in DS["DEMANDS"] if d[3] == "DAYNITE" for t in HOURLY["slices"]],
          "Share of annual demand in each timeslice (carried over from the old model).")
    save(wb, out, "SuppXLS/Scen_PWR_Demand.xlsx")

    wb, s = book(["Solar", "Wind", "Storage", "Availability", "Reserve"])
    for sheet, procs, key in (("Solar", SOLAR, "pv"), ("Wind", WIND, "wind")):
        table(s[sheet], 2, 2, "~TFM_INS", INS, [(t, "UP", "NCAP_AF", 2025, None, HOURLY[key][t], ",".join(procs), None) for t in HOURLY["slices"]],
              "Maximum output per GW in each timeslice, as a share of capacity (carried over from the old model).")
    rows = []
    for p in STORAGE:
        rows.append(("DAYNITE", None, "NCAP_AFC", 2025, "ACT", p[5] / 24, p[0], None))
        rows.append(("DAYNITE", None, "NCAP_AFC", 2025, None, 1, p[0], p[2]))
    table(s["Storage"], 2, 2, "~TFM_INS", INS, rows, "Battery size: hours of storage / 24 as the stored-energy limit; full power on the electricity flow.")
    # Existing grid plants: the share of capacity that can run in any hour (NERC availability, 2025). Hydro: output per GW
    # in the dry (D) and wet (W) season, from NERC hydro generation by quarter.
    rows = [(t, "UP", "NCAP_AF", 2025, None, round(v, 4), p, None) for p, v in GRID_AF.items() for t in HOURLY["slices"]]
    rows += [(t, "UP", "NCAP_AF", 2025, None, round(PWR["HYD_DRY"] if t.startswith("D") else PWR["HYD_WET"], 4), "EHYDLRG00,EHYDLRG01", None) for t in HOURLY["slices"]]
    table(s["Availability"], 2, 2, "~TFM_INS", INS, rows, "Most that each GW can produce in each timeslice, as a share of capacity (Power_Analysis.xlsx).")
    if PWR["RSV"]:
        rows = [(None, None, "COM_PKRSV", y, None, PWR["RSV"] if y >= PWR["RSV_YEAR"] else "EPS", None, "ELCGEN") for y in YEARS if y <= PWR["RSV_YEAR"]]
        rows += [(t, None, "NCAP_PKCNT", 2025, None, round(v, 4) if v else "EPS", p, None) for p, v in PEAK_CREDIT for t in PEAK_TS]
        table(s["Reserve"], 2, 2, "~TFM_INS", INS, rows, "Peak reserve margin on grid electricity and the share of each plant's capacity counted as firm at the peak (Power_Analysis.xlsx).")
    save(wb, out, "SuppXLS/Scen_PWR_Profiles.xlsx")

    # Physical limits on supply. LPG stripped from gas: at most LPG_R per PJ of gas handled (Supply_Analysis.xlsx,
    # LPG sheet: NLNG's 500,000 t in 2025, its 29.01% share of national LPG production and the refinery's 16.26%, over gas sold plus LPG).
    wb, s = book(["LPGRecovery"])
    ws = s["LPGRecovery"]; _uc_header(ws)
    table(ws, 5, 2, "~UC_T", ["UC_N", "Pset_PN", "LimType", "UC_ACT~2025", "UC_ACT~0", "UC_RHSRT~2025", "UC_RHSRT~0", "UC_Desc"],
          [("UC_LPGREC", "GASPRC00", "LO", round(LPG_R, 6), 5, "EPS", 5, "LPG stripped from gas at most the 2025 recovery rate"),
           ("UC_LPGREC", "GASPRC01", "LO", round(LPG_R, 6), 5, None, None, None),
           ("UC_LPGREC", "LPGEXT01", "LO", -1, 5, None, None, None),
           ("UC_LPGDEEP", "GASPRC00", "LO", round(LPG_R2 - LPG_R, 6), 5, "EPS", 5, "LPG stripped by new gas-liquids units at most the extra recovery rate"),
           ("UC_LPGDEEP", "GASPRC01", "LO", round(LPG_R2 - LPG_R, 6), 5, None, None, None),
           ("UC_LPGDEEP", LPG2["name"], "LO", -1, 5, None, None, None)],
          f"recovery rate x gas handled - LPG stripped >= 0, every year; existing plants: recovery rate = {LPG_R:.4f}; new gas-liquids units: the rest of {LPG_R2:.4f}, {LPG_R2 - LPG_R:.4f} (Supply_Analysis.xlsx, LPG sheet).")
    # Exports come from crude within the production ceiling: crude
    # from further developments (MINOILCRD3) serves home demand only. Crude exports plus the crude in exported products (products / refinery
    # efficiency) may not exceed crude from fields producing today and new developments. Without it, the model could build
    # refineries for crude beyond the ceiling only to export products and keep their 1% of LPG.
    ws = wb.create_sheet("CrudeExports"); _uc_header(ws)
    xp = [p[1] for p in SUPPLY2 if p[0] == "EXP" and p[1].startswith("EXPOIL") and p[1] != "EXPOILCRD1"]
    table(ws, 5, 2, "~UC_T", ["UC_N", "Pset_PN", "LimType", "UC_ACT~2025", "UC_ACT~0", "UC_RHSRT~2025", "UC_RHSRT~0", "UC_Desc"],
          [("UC_CRUDEXP", "MINOILCRD1", "LO", 1, 5, "EPS", 5, "Exports at most the crude within the production ceiling"),
           ("UC_CRUDEXP", "MINOILCRD2", "LO", 1, 5, None, None, None), ("UC_CRUDEXP", "EXPOILCRD1", "LO", -1, 5, None, None, None),
           *[("UC_CRUDEXP", p_, "LO", round(-1 / SUP["REF_EFF"], 6), 5, None, None, None) for p_ in xp]],
          "crude within the ceiling - crude exports - product exports / refinery efficiency >= 0, every year.")
    # Flare gas captured at most the gas flared on the standard crude-handling route (December 21, 2026).
    ws = wb.create_sheet("FlareGas"); _uc_header(ws)
    table(ws, 5, 2, "~UC_T", ["UC_N", "Pset_PN", "LimType", "UC_ACT~2025", "UC_ACT~0", "UC_RHSRT~2025", "UC_RHSRT~0", "UC_Desc"],
          [("UC_FLRGAS", "OILPRC00", "LO", round(FLARE["gas"], 6), 5, "EPS", 5, "Flare gas captured at most the gas flared"),
           ("UC_FLRGAS", FLARE["name"], "LO", -1, 5, None, None, None)],
          f"gas flared per PJ of crude x crude handled with flaring - flare gas captured >= 0, every year; {FLARE['gas']:.4f} PJ per PJ (Supply_Analysis.xlsx, Upstream Emissions sheet).")
    save(wb, out, "SuppXLS/Scen_SUP_Limits.xlsx")



# ================================================================================================ STAGES 3-5
# The rest of the energy system: fuel supply and refining (stage 3), the demand sectors (stage 4) and the scenario
# caps (stage 5). Numbers without a published source are marked [ASSUMED].
PES = json.load(open(os.path.join(HERE, "pesdemand.json")))   # [OLD] demands of the economy-wide ANSWER model (PES5NEW3),
                                                              # 2025..2050, continued to 2070 at the 2045-2050 increment
PES = DS["PES"]
BBL = 6.12                                                    # GJ per barrel of crude [ASSUMED]
# Upstream emissions. Flaring [ASSUMED, recalled from World Bank flaring data]: about 6.5 billion m3 a year
# = 247 PJ x 56.1 = 13,860 kt CO2, spread over 1.5 million barrels a day of crude. Methane: NDC 3.0 puts a 60% cut in
# oil and gas fugitive emissions at 27.3 Mt CO2-eq, so the total is 45.5 Mt = 1,625 kt CH4; [ASSUMED] half on crude
# (3,351 PJ a year) and half on gas (2,900 PJ a year, recalled).
CRUDE_PJ = 1.5e6 * 365 * BBL * 1e-6
FLARE_CO2 = SUP["FLARE_CO2"]            # Supply_Analysis.xlsx: World Bank flare intensity per barrel
CH4_CRUDE, CH4_GAS = SUP["CH4_CRUDE"], SUP["CH4_GAS"]      # Supply_Analysis.xlsx: 1,794 kt CH4 (CATF / IEA)

FUELS2 = [("NRG", "BIOJET", "Sustainable aviation fuel"), ("NRG", "OILRAW", "Crude oil at the wellhead"), ("NRG", "GASRAW", "Gas at the wellhead"), ("NRG", "HYDGEN", "Hydrogen"), ("NRG", "OILCRD", "Crude oil"), ("NRG", "OILKER", "Household kerosene"), ("NRG", "OILJET", "Jet fuel"), ("NRG", "BIOCHA", "Charcoal"), ("NRG", "OILNEU", "Bitumen and lubricants (not burnt)"), ("NRG", "BIOMSW", "Municipal waste used as fuel"), ("NRG", "BIOETH", "Fuel ethanol"), ("NRG", "BIODSL", "Biodiesel"), ("NRG", "OILLPG", "LPG"),
          ("NRG", "OILHFO", "Fuel oil"), ("NRG", "BIOWOO", "Firewood and charcoal delivered to users"), ("NRG", "BIOFOR", "Wood at the forest edge"), ("ENV", "TOTCDR", "Carbon dioxide removed from the air (direct air capture, BECCS)"), ("NRG", "ZZOFFS", "Accounting offset (no physical meaning)"), ("NRG", "GASRSV", "Gas in the reservoir"), ("NRG", "GASFDS", "Gas used as fertiliser feedstock (not burnt)"), ("NRG", "OILGEB", "Petrol at the refinery gate or border"), ("NRG", "OILDSB", "Diesel at the refinery gate or border")]
# Coal production ceiling (cap coal at a reasonable production level; use
# up to 50% of the proven reserve). Proven reserve 379 million short tons = 344 Mt [Worldometer, EIA-based], so at
# most 172 Mt over 2025-2070. Production was about 1.3 Mt in 2024 [EIA via TheGlobalEconomy]. [ASSUMED] shape of
# the path, Mt a year: rising to 4 Mt by 2045 and held; cumulative (each value x 5 years) = 169 Mt. 22 GJ a metric ton
# [ASSUMED], sub-bituminous. No coal imports.
assert SUP["COAL_CUM_MT"] <= SUP["COAL_ALLOWED_MT"], "coal path uses more than the allowed share of the reserve"
COAL_LIMIT = [round(v, 1) for v in SUP["COAL_LIMIT"]]      # Supply_Analysis.xlsx, Coal sheet
# Agricultural residues and biogas feedstock: one estimate puts Nigeria's biogas potential from organic waste at
# 25.53 billion m3 a year [Ngumah et al. 2013], about 560 PJ at 22 MJ/m3 [ASSUMED]. [ASSUMED] at most half of that
# can be collected and used, reached by 2060.
RESIDUE_LIMIT = [round(v, 1) for v in SUP["RESIDUE_LIMIT"]]      # Supply_Analysis.xlsx: economic potential of crop residues (Ukoba et al. 2024), 330 PJ/yr, collection building up [ASSUMED shape] (was a path to 275, [ASSUMED])
WOOD_2025 = None   # set below from the devices (2025 fuelwood use)
OFFSET_MUSD = 60000.0   # $ million (2024) a year; above the largest possible yearly export income (all crude and contracted gas sold: about 51,000)
BORDER = {"OILGEN": "OILGEB", "OILDSL": "OILDSB"}      # gasoline and diesel at the refinery gate or the border, before distribution
# Distribution and retail of gasoline and diesel: the 2025 pump price [NBS] less the 2025 import cost, held constant [ASSUMED].
DISTRIBUTION = [("OILDSTG00", "Petrol distribution and retail", "OILGEB", "OILGEN", PETROL - SUP["I_OILGEN"][0]), ("OILDSTD00", "Diesel distribution and retail", "OILDSB", "OILDSL", DIESEL - SUP["I_OILDSL"][0])]
SUPPLY2 = [  # set, name, description, output, cost $ million (2024)/PJ, most a year PJ (None = no limit; a list gives it by year). Values: Supply_Analysis.xlsx
    # Crude (Supply_Analysis.xlsx, Exports sheet): fields producing today decline every year; new developments cost more and fill the rest of the ceiling.
    ("MIN", "MINOILCRD1", "Crude oil and condensate from fields producing today", "OILRAW", SUP["CRUDE_PROD_COST"], [round(v, 1) for v in SUP["CRUDE_OLD_LIMIT"]]),
    ("MIN", "MINOILCRD2", "Crude oil and condensate from new developments", "OILRAW", SUP["CRUDE_NEW_COST"], [round(max(v, 0.001), 3) for v in SUP["CRUDE_NEW_LIMIT"]]),
    # No crude oil imports. With product imports also closed from
    # 2030, home demand late in the horizon needs more crude than the 1.8 million barrels a day ceiling allows (gasoline is at most 45.8% of
    # refinery output), so a further step is needed for the model to solve. [ASSUMED] cost: the market value of crude plus $2 a barrel, so
    # that it is used only when home refining needs it and never produced for export (anything cheaper than the export value, with no
    # volume limit, would be exported without end). It stands for projects and reserves not yet on the books; check its use after each run.
    ("MIN", "MINOILCRD3", "Crude oil from further developments and additions to reserves", "OILRAW", SUP["CRUDE_IMP_COST"], None),
    # Exports: the "output" column holds the commodity sold, the "cost" its value.
    ("EXP", "EXPOILCRD1", "Crude oil exports", "OILCRD", SUP["CRUDE_COST"], None),
    ("EXP", "EXPOILGEN1", "Petrol exports", "OILGEB", SUP["X_OILGEN"], None), ("EXP", "EXPOILDSL1", "Diesel exports", "OILDSB", SUP["X_OILDSL"], None),
    ("EXP", "EXPOILJET1", "Jet fuel exports", "OILJET", SUP["X_OILJET"], None), ("EXP", "EXPOILKER1", "Kerosene exports", "OILKER", SUP["X_OILJET"], None),
    ("EXP", "EXPOILHFO1", "Fuel oil and other product exports", "OILHFO", SUP["X_OILHFO"], None),
    # Gas: every source feeds one field ceiling (GASFLD00, Supply_Analysis.xlsx, Gas sheet), so exports and home use compete for the same gas.
    ("MIN", "MINGASNAT0", "Gas produced for export", "GASRSV", SUP["GASX_COST"], [round(v, 1) for v in SUP["GASX_VOL"]]),
    ("EXP", "EXPGASLNG1", "Gas exports (LNG and pipeline)", "GASNAT", SUP["GAS3_COST"], [round(v, 1) for v in SUP["GASX_VOL"]]),
    ("MIN", "MINGASNAT1", "Gas, step 1: current domestic supply at the regulated power price", "GASRSV", SUP["GAS1_COST"], SUP["GAS1_VOL"]),
    ("MIN", "MINGASNAT2", "Gas, step 2: planned new gas projects", "GASRSV", SUP["GAS2_COST"], SUP["GAS2_VOL"]),
    # all gas used in Nigeria is produced in Nigeria, and gas projects and reserves can be added.
    ("MIN", "MINGASNAT3", "Gas, step 3: further projects and additions to reserves", "GASRAW", SUP["GAS4_COST"], None),
    ("MIN", "MINBIOWOO1", "Wood harvest", "BIOFOR", SUP["WOOD_COST"], "WOOD"),
    # LPG from gas: the two supply steps that made LPG without using gas (MINLPGGAS1, MINLPGGAS2) are replaced
    # by LPGEXT01 on the Refining sheet, which takes gas, and by flare gas capture (MINGASFLR1): see LPG below.
    ("MIN", "MINBIOJET1", "Sustainable aviation fuel supply", "BIOJET", 35.0, None),                             # [ASSUMED] cost; counted as zero CO2
    ("IMP", "IMPOILKER1", "Household kerosene imports", "OILKER", SUP["I_OILJET"], NO_IMPORT),      # border value plus shipping (was a flat 25 [ASSUMED])
    ("IMP", "IMPOILJET1", "Jet fuel imports", "OILJET", SUP["I_OILJET"], NO_IMPORT),                                             # [ASSUMED]                                # [ASSUMED]
    ("IMP", "IMPOILLPG1", "LPG imports", "OILLPG", [SUP["LPG_IMP_COST"] + d for d in SUP["CRUDE_DELTA"]], NO_LPG_IMPORT),      # open until 2035, none from 2040
    ("IMP", "IMPOILHFO1", "Fuel oil imports", "OILHFO", SUP["I_OILHFO"], NO_IMPORT),                # border value plus shipping (was a flat 12 [ASSUMED])
    # Accounting offset. TIMES keeps the total of yearly running costs (fuel purchases less export income) at zero or above. With exports the
    # true total is negative, and the solver then under-weights every fuel price about twenty-fold (seen in the first export run, December 15, 2026).
    # This item adds the same fixed amount to every year so the total stays positive. It changes no decision; subtract it when reporting costs.
    ("MIN", "ZZOFFSET01", "Accounting offset (a fixed yearly amount, no physical meaning)", "ZZOFFS", OFFSET_MUSD, [1.0] * 10),
    ("IMP", "IMPOILNEU1", "Bitumen and lubricant imports", "OILNEU", SUP["NEU_COST"], NO_IMPORT),
    ("MIN", "MINBIOMSW1", "Municipal waste collected for fuel", "BIOMSW", SUP["MSW_COST"], SUP["MSW_LIMIT"]),
    ("MIN", "MINBIOETH1", "Fuel ethanol supply", "BIOETH", SUP["ETH_COST"], "BLEND:OILGEN"),
    ("MIN", "MINBIODSL1", "Biodiesel supply", "BIODSL", SUP["BDL_COST"], "BLEND:OILDSL"),                                             # [ASSUMED]
]
# Wellhead to market, with or without abatement. The standard route carries today's flaring and methane; the abated
# route (from 2028) has no routine flaring and 60% less methane (the NDC 3.0 measures), at an extra cost [ASSUMED].
FIELD = [  # name, description, input, output, extra cost $ million (2024)/PJ, CO2 kt/PJ, CH4 kt/PJ, start
    ("OILPRC00", "Crude handling, current flaring and leaks", "OILRAW", "OILCRD", 0.0, FLARE_CO2, CH4_CRUDE, None),
    ("OILPRC01", "Crude handling, no routine flaring, leaks repaired", "OILRAW", "OILCRD", SUP["FLARE_ABATE_COST"], 0.0, CH4_CRUDE * SUP["CH4_CUT"], 2028),
    ("GASPRC00", "Gas handling, current leaks", "GASRAW", "GASNAT", 0.0, 0.0, CH4_GAS, None),
    ("GASPRC01", "Gas handling, leaks repaired", "GASRAW", "GASNAT", SUP["CH4_ABATE_COST"], 0.0, CH4_GAS * SUP["CH4_CUT"], 2028),
]
# LPG from gas. LPGEXT01 strips LPG from the gas the model handles: at
# most LPG_R per PJ of gas handled (UC_LPGREC in Scen_SUP_Limits.xlsx), at today's recovery rate; in 2025 at most the local supply that
# NMDPRA recorded less the refinery's LPG. flare gas is captured for LPG and lean gas (MINGASFLR1,
# below) and LPG imports stay open for the rest until 2035 (none from 2040, below). (A gas-cycling route, LPGCYC01, served the version with imports closed and is removed.)
LPG_R = SUP["LPG_R"]
LPG_GAS_2025 = None      # set below, after the refinery's 2025 output
LPG = [  # name, description, input, VAROM $ million (2024)/PJ, CH4 kt/PJ, start
    ("LPGEXT01", "LPG stripped from gas sold (gas processing plants)", "GASNAT", SUP["LPG_MARGIN"], None, None),
]
# Deeper LPG recovery. New
# gas-liquids units strip the LPG that existing plants leave in the gas: at most LPG_R2 - LPG_R per PJ of gas handled (UC_LPGDEEP), so
# that all LPG from gas is at most LPG_R2, the yield of a simulated Niger Delta plant on associated gas, scaled to the propane and butanes of gas-field gas
# and weighted by the 2001-2018 mix. Investment from the ANOH gas plant ($650 million, 2021, for 300 MMscfd), carried by LPG alone.
LPG_R2 = SUP["LPG_R2"]
# Biogas digesters (December 21, 2026): biogas stoves burn biogas made from crop residues in digesters, not the residues themselves
# (Supply_Analysis.xlsx, Removal and Hydrogen sheet: methane yields of Nigerian residues, residue heating value, household digester cost).
DIGESTER = dict(name="BIODIG01", desc="Biogas digesters (crop residues)", eff=SUP["DIG_EFF"], inv=SUP["DIG_INV"], life=int(SUP["DIG_LIFE"]))
LPG2 = dict(name="LPGEXT02", desc="LPG stripped from gas sold (new gas-liquids units)", inv=SUP["LPG2_INV"], fom=SUP["LPG2_FOM"], life=int(SUP["LPG2_LIFE"]), start=2040)   # from 2040, when LPG imports end
# Flare gas capture. The Nigerian Gas Flare
# Commercialization Program permitted projects in December 2025 to capture 250 to 300 mmscfd of flared gas, yielding about 170,000 t of LPG
# a year, for up to $2 billion [ThisDay, December 13, 2025]. Activity = PJ of flare gas captured, split into LPG and lean gas (to the gas market);
# the CO2 of the flaring avoided is taken back from that counted on crude handling. At most the NGFCP volume from 2030, and never more than
# the gas flared on crude handling (UC_FLRGAS).
FLARE = dict(name="MINGASFLR1", desc="Flare gas capture: LPG and lean gas (gas flare commercialisation projects)", lpg=SUP["FLR_LPG_SH"], cap=SUP["FLR_CAP_PJ"],
             inv=SUP["FLR_INV"], fom=SUP["FLR_FOM"], life=int(SUP["FLR_LIFE"]), co2=SUP["FLR_CO2"], gas=SUP["FLR_GAS"], start=2028)
# Hydrogen [ASSUMED throughout]: electrolysis from grid electricity (can run in the hours it chooses, at most half the
# year) and gas reforming with 90% capture; used in industry, trucks and a gas turbine. From 2038 ([ETP] names
# hydrogen for storage from 2040).
# Costs and efficiencies replaced December 18, 2026 (Supply_Analysis.xlsx, Removal and Hydrogen sheet): IEA Global Hydrogen Review
# 2026 and 2024 assumption annexes. Still [ASSUMED]: start years, the electrolyser's availability (half the year) and life (20 years).
HYDROGEN = [  # name, description, input, level, start, efficiency (one value or by year), availability, investment path $ million (2024) per PJ a year, life, CO2 captured kt per PJ of hydrogen, fixed cost path, variable cost
    ("HYDELZ01", "Electrolyser", "ELCGEN", "DAYNITE", 2038, [round(v, 4) for v in SUP["ELZ_EFF"]], 0.50, [round(v, 2) for v in SUP["ELZ_INV"]], 20, None, [round(v, 3) for v in SUP["ELZ_FOM"]], None),
    ("HYDSMR01", "Gas reforming with carbon capture", "GASNAT", "ANNUAL", 2038, SUP["SMR_EFF"], SUP["SMR_AF"], [round(SUP["SMR_INV"], 2)] * 10, 25, SUP["SMR_CO2S"], [round(SUP["SMR_FOM"], 3)] * 10, round(SUP["SMR_VOM"], 4)),
]
REFINERY = dict(name="REFOIL00", cap=SUP["REF_CAP"] / SUP["REF_EFF"], eff=SUP["REF_EFF"], vom=SUP["REF_VOM"],       # Supply_Analysis.xlsx, Refining sheet
                yields={c: SUP["REF_S_" + c] for c in ("OILGEN", "OILDSL", "OILJET", "OILKER", "OILLPG", "OILHFO")})
REFINERY2 = {c: SUP["REF2_S_" + c] for c in ("OILDSL", "OILKER", "OILHFO")}      # modular (and any operating state) refineries
GAS_MARGIN = SUP["GAS_MARGIN"]                                   # [ASSUMED] commercial price less power price, $/MMBtu
# Direct air capture (December 18, 2026; replaces a removal backstop at $300 a metric ton with no energy use, both [ASSUMED]).
# Two routes as in TIAM-Grantham (Realmonte et al. 2019; Supply_Analysis.xlsx, Removal and Hydrogen sheet): high-temperature
# liquid solvent heated by gas (its gas CO2 95% captured) and low-temperature solid sorbent with heat from a heat pump.
# Activity in kt of CO2 removed from the air; cost per metric ton = cost before energy (falling 6% a year to a floor) + transport and storage.
DAC = [  # name, description, inputs {commodity: share of energy in}, kt removed per PJ in, cost path $ million (2024)/kt, CO2 taken back kt/kt, CO2 stored kt/kt
    ("DACHT01", "Direct air capture, high temperature (liquid solvent, gas-heated)", {"DELC": SUP["DAC1_SHEL"], "GASCOM": 1 - SUP["DAC1_SHEL"]}, SUP["DAC1_EFF"], SUP["DAC1_VOM"], SUP["DAC1_CAPT"], SUP["DAC1_STORED"]),
    ("DACLT01", "Direct air capture, low temperature (solid sorbent, heat pump)", {"DELC": 1.0}, SUP["DAC2_EFF"], SUP["DAC2_VOM"], 0.0, 1.0),
]

DEMANDS, DEV_OLD, DEV_NEW = DS["DEMANDS"], DS["DEV_OLD"], DS["DEV_NEW"]
# Gas used as fertilizer feedstock is not burnt: it goes through its own carrier, GASFDS, and the CO2 that the gas
# factor counted upstream is taken back. The CO2 released in making ammonia is an industrial-process emission (IPCC), outside the energy system.
DEV_OLD = [(n, d, "GASFDS" if f == "GASCOM" and "feedstock" in d.lower() else f, *rest) for (n, d, f, *rest) in DEV_OLD]
DEV_NEW = [(n, d, "GASFDS" if f == "GASCOM" and "feedstock" in d.lower() else f, *rest) for (n, d, f, *rest) in DEV_NEW]
# 2025 calibration: crude refined in Nigeria in 2025 (Supply_Analysis.xlsx, Refining sheet), less the modular refineries, as products out of the Dangote refinery.
REF_2025_OUT = (SUP["REF_2025_BPD"] * 365 * 6.12e-6 - SUP["REF2_CAP"] * SUP["REF_AF"] / SUP["REF2_EFF"]) * SUP["REF_EFF"]
REFMOD_2025 = SUP["REF2_CAP"] * SUP["REF_AF"]     # modular refineries' output in 2025, as in the calibration above (they did not run in the solve of December 19, 2026)
LPG_GAS_2025 = SUP["LPG_LOCAL_2025"] - REF_2025_OUT * SUP["REF_S_OILLPG"]       # LPG from gas plants supplied in Nigeria, 2025: local supply less the refinery's LPG
WOOD_2025 = DS["USE2025"]["BIOWOO"] / SUP["WOOD_CHAIN_EFF"][0]     # wood harvested in 2025 = delivered firewood and charcoal / delivery efficiency
# Fuelwood supply limit [ASSUMED]: no more than today's harvest in any year (forests are already being lost).
# Up to 30% above today's harvest from 2030 [ASSUMED].
WOOD_LIMIT = {2025: WOOD_2025 * 1.01, 2030: WOOD_2025 * SUP["WOOD_ROOM"], 2035: WOOD_2025 * SUP["WOOD_ROOM"]}
# Ceilings on how fast new device types may spread = the technology share paths of the bottom-up analyses,
# as a share of each demand in 2030 ... 2070.
SHARE_CAP = DS["SHARE_CAP"]


def system(out):
    A1 = ["TechName", "Comm-IN", "Comm-OUT"]
    wb, s = book(["Commodities", "Supply", "Refining"])
    table(s["Commodities"], 2, 2, "~FI_Comm", ["Csets", "CommName", "CommDesc", "Unit", "LimType", "CTSLvl", "PeakTS", "Ctype"],
          [(c[0], c[1], c[2], "kt" if c[0] == "ENV" else "PJ", "FX" if c[1] in GAS_FX else None, "ANNUAL", None, None) for c in FUELS2], "Fuels and the removal commodity added for the whole energy system.")
    r = table(s["Supply"], 2, 2, "~FI_Process", PROC, [(p[0], p[1], p[2], "PJ", "PJa", "ANNUAL", None, None) for p in SUPPLY2], "Fuel supply.")
    blend = lambda p: [round(max(SUP["BLEND_REF"] * DS["USE2025"][p[5].split(":")[1]], 0.001), 3)] * 10      # most that may be blended, PJ a year (0.001 stands for none)
    lim = lambda p: blend(p) if isinstance(p[5], str) and p[5].startswith("BLEND") else ([round(WOOD_LIMIT[y], 1) for y in (2025, 2030, 2035)] + [None] * 7 if p[5] == "WOOD" else p[5] if isinstance(p[5], list) else [round(p[5], 1) if p[5] else None] + [None] * 9)
    cost = lambda p: [round(v, 4) for v in (p[4] if isinstance(p[4], list) else [p[4]] * 10)]      # given for every model year
    table(s["Supply"], r, 2, "~FI_T", ["TechName", "Comm-IN", "Comm-OUT"] + [f"COST~{y}" for y in YEARS] + ["ACT_BND~UP~0"] + [f"ACT_BND~UP~{y}" for y in YEARS],
          [(p[1], p[3] if p[0] == "EXP" else None, None if p[0] == "EXP" else p[3], *cost(p), 5 if p[5] else None, *lim(p)) for p in SUPPLY2],
          "Cost MUSD24/PJ (for exports: the value received); most that can be supplied or exported in a year, PJ (the last value holds afterwards).")
    # Fixed levels: the accounting offset, and gas exports held at contracted volumes [ASSUMED: LNG and pipeline contracts are met in every year]
    table(s["Supply"], r, 30, "~FI_T", ["TechName", "ACT_BND~LO~0"] + [f"ACT_BND~LO~{y}" for y in YEARS],
          [("ZZOFFSET01", 5, *([1.0] * 10)), ("EXPGASLNG1", 5, *[min(round(v, 3), round(u, 1)) for v, u in zip(SUP["GASX_FLOOR"], SUP["GASX_VOL"])])],
          "Least in each year: the accounting offset (always 1) and gas exports under contract, PJ (0.001 stands for none).")
    table(s["Supply"], r, 45, "~FI_T", ["TechName", "ACT_BND~UP~0"] + [f"ACT_BND~UP~{y}" for y in YEARS],
          [("GASFLD00", 5, *[round(v, 1) for v in SUP["GAS_CAP"]]), (FLARE["name"], 5, None, *[round(FLARE["cap"], 1)] * 9)],
          "Most gas the fields can deliver in a year, all uses, PJ (Supply_Analysis.xlsx, Gas sheet). Most flare gas captured in a year from 2030: the volume of the projects permitted in December 2025 (Upstream Emissions sheet).")
    table(s["Supply"], r, 60, "~FI_T", ["TechName", "ACT_BND~UP~2025"], [("REFOIL00", round(REF_2025_OUT, 1)), ("LPGEXT01", round(LPG_GAS_2025, 2))],
          "Most the Dangote refinery produced in 2025, PJ of products: it was still ramping up (reached nameplate in February 2026). Most LPG from gas plants in 2025: NMDPRA local supply less the refinery's LPG.")
    table(s["Supply"], r, 75, "~FI_T", ["TechName", "ACT_BND~LO~2025"], [("REFMOD00", round(REFMOD_2025 * 0.999, 2))],
          "Least output of the modular refineries in 2025, PJ of products: their share of the 360,000 barrels a day refined in 2025 (calibration, 20 December 2026).")
    R = REFINERY
    r = table(s["Refining"], 2, 2, "~FI_Process", PROC,
              [("PRE", R["name"], "Dangote refinery", "PJ", "PJa", "ANNUAL", None, None), ("PRE", "REFMOD00", "Modular refineries", "PJ", "PJa", "ANNUAL", None, None),
               ("PRE", "BLDETH00", "Ethanol blended into petrol", "PJ", "PJa", "ANNUAL", None, None), ("PRE", "BLDBDL00", "Biodiesel blended into diesel", "PJ", "PJa", "ANNUAL", None, None),
               ("PRE", "WOODKLN00", "Charcoal kilns (earth mound)", "PJ", "PJa", "ANNUAL", None, None), ("PRE", "WOODDLV00", "Firewood and charcoal delivery to users", "PJ", "PJa", "ANNUAL", None, None), ("PRE", "REFOIL01", "New refinery", "PJ", "PJa", "ANNUAL", None, None), ("PRE", "GASDST00", "Gas delivery to industry, captive plants and vehicles", "PJ", "PJa", "ANNUAL", None, None), ("PRE", "GASFLD00", "Gas fields: deliverability ceiling", "PJ", "PJa", "ANNUAL", None, None), ("PRE", "REFNEU00", "Bitumen and lubricants from refinery fuel oil and other products", "PJ", "PJa", "ANNUAL", None, None), ("PRE", "GASFDS00", "Gas delivered as fertiliser feedstock (not burnt)", "PJ", "PJa", "ANNUAL", None, None), *[("PRE", d[0], d[1], "PJ", "PJa", "ANNUAL", None, None) for d in DISTRIBUTION],
               *[("PRE", d[0], d[1], "kt", "kta", "ANNUAL", "TOTCDR", None) for d in DAC]]
              + [("PRE", f[0], f[1], "PJ", "PJa", "ANNUAL", None, None) for f in FIELD] + [("PRE", h[0], h[1], "PJ", "PJa", h[3], None, None) for h in HYDROGEN]
              + [("PRE", l[0], l[1], "PJ", "PJa", "ANNUAL", None, None) for l in LPG] + [("PRE", LPG2["name"], LPG2["desc"], "PJ", "PJa", "ANNUAL", None, None), ("PRE", DIGESTER["name"], DIGESTER["desc"], "PJ", "PJa", "ANNUAL", None, None)] + [("MIN", FLARE["name"], FLARE["desc"], "PJ", "PJa", "ANNUAL", None, None)],
              "Field handling (with and without abatement), refining, gas delivery, hydrogen and the removal backstop.")
    H = A1 + ["NCAP_BND~UP~0", "NCAP_BND~UP~2025", "Share-O~FX", "Share-O~UP", *[f"Share-O~FX~{y}" for y in YEARS[1:]], *[f"Share-O~UP~{y}" for y in YEARS[1:]]] + [f"Share-I~FX~{y}" for y in YEARS] + [ "STOCK~2025", "STOCK~2070", "EFF"] + [f"EFF~{y}" for y in YEARS[1:]] + ["VAROM", "CAP2ACT", "START", "ENV_ACT~TOTCO2", "ENV_ACT~TOTCH4", "ENV_ACT~TOTN2O", "ENV_ACT~TOTCO2S", "AFA", "LIFE", "DISCRATE"] + [f"INVCOST~{y}" for y in YEARS] + [f"FIXOM~{y}" for y in YEARS] + [f"VAROM~{y}" for y in YEARS]
    def row(**kw):
        return tuple(kw.get(h) for h in H)
    rows = []
    for i, (c, sh) in enumerate(R["yields"].items()):
        first = {"TechName": R["name"], "Comm-IN": "OILCRD", "STOCK~2025": R["cap"] * R["eff"], "STOCK~2070": R["cap"] * R["eff"], "EFF": R["eff"], "VAROM": R["vom"], "CAP2ACT": 1, "AFA": SUP["REF_AF"], "NCAP_BND~UP~0": 5, "NCAP_BND~UP~2025": 0} if i == 0 else {}
        rows.append(row(**{**first, "Comm-OUT": BORDER.get(c, c), "Share-O~UP": round(sh, 6), **{f"Share-O~UP~{y}": round(sh, 6) for y in YEARS[1:]}}))   # given for every model year: a share limit applies only in the years it is given for
    for i, (c, sh) in enumerate(REFINERY2.items()):
        first = {"TechName": "REFMOD00", "Comm-IN": "OILCRD", "STOCK~2025": SUP["REF2_CAP"], "STOCK~2070": SUP["REF2_CAP"], "EFF": SUP["REF2_EFF"], "VAROM": R["vom"], "CAP2ACT": 1, "AFA": SUP["REF_AF"],
                 "NCAP_BND~UP~0": 5, "NCAP_BND~UP~2025": 0} if i == 0 else {}
        rows.append(row(**{**first, "Comm-OUT": BORDER.get(c, c), "Share-O~FX": round(sh, 6), **{f"Share-O~FX~{y}": round(sh, 6) for y in YEARS[1:]}}))
    we = SUP["WOOD_CHAIN_EFF"]
    # Charcoal is its own carrier: kilns turn wood into charcoal, and the delivery step mixes firewood and charcoal in
    # the shares of the household analysis (given for every year: TIMES does not carry a share forward on its own).
    # Biofuels enter as blends: a PJ of ethanol replaces a PJ of gasoline, and the CO2 that the gasoline factor will count
    # when the blend is burnt is credited here (biogenic carbon).
    rows.append(row(**{"TechName": "BLDETH00", "Comm-IN": "BIOETH", "Comm-OUT": "OILGEN", "EFF": 1.0, "CAP2ACT": 1, "ENV_ACT~TOTCO2": -EMISSION_FACTORS["OILGEN"][0]}))
    rows.append(row(**{"TechName": "BLDBDL00", "Comm-IN": "BIODSL", "Comm-OUT": "OILDSL", "EFF": 1.0, "CAP2ACT": 1, "ENV_ACT~TOTCO2": -EMISSION_FACTORS["OILDSL"][0]}))
    ws_ = SUP["WOOD_SHARE"]
    rows.append(row(**{"TechName": "WOODKLN00", "Comm-IN": "BIOFOR", "Comm-OUT": "BIOCHA", "EFF": round(SUP["KILN_EFF"], 5), "CAP2ACT": 1}))
    rows.append(row(**{"TechName": "WOODDLV00", "Comm-IN": "BIOFOR", "Comm-OUT": "BIOWOO", "EFF": 1.0, "CAP2ACT": 1, **{f"Share-I~FX~{y}": round(ws_[i], 5) for i, y in enumerate(YEARS)}}))
    rows.append(row(**{"Comm-IN": "BIOCHA", **{f"Share-I~FX~{y}": round(1 - ws_[i], 5) for i, y in enumerate(YEARS)}}))
    # New refinery [ASSUMED]: same yields and efficiency; $19 billion for 650,000 barrels a day (the reported cost
    # of the Dangote refinery) = about 14.5 $ million per PJ a year of products; 30-year life; from 2033.
    for i, (c, sh) in enumerate(R["yields"].items()):
        # Build rate (December 20, 2026): at most one refinery of the Dangote size (650,000 barrels a day) in each 5-year period [ASSUMED].
        # Without it, the solve with LPG imports closed built refineries for 3,800 PJ of crude a year by 2030 to keep their 1% of LPG.
        first = {"TechName": "REFOIL01", "Comm-IN": "OILCRD", "EFF": R["eff"], "VAROM": R["vom"], "CAP2ACT": 1, "AFA": SUP["REF_AF"], "START": int(SUP["REF_START"]), "LIFE": 30, "DISCRATE": HURDLE,
                 "NCAP_BND~UP~0": 5, "NCAP_BND~UP~2025": round(R["cap"] * R["eff"], 1),
                 **{f"INVCOST~{y}": round(SUP["REF_INV"], 2) for y in YEARS}} if i == 0 else {}
        rows.append(row(**{**first, "Comm-OUT": BORDER.get(c, c), "Share-O~UP": round(sh, 6), **{f"Share-O~UP~{y}": round(sh, 6) for y in YEARS[1:]}}))   # given for every model year: a share limit applies only in the years it is given for
    rows.append(row(**{"TechName": "GASDST00", "Comm-IN": "GASNAT", "Comm-OUT": "GASCOM", "EFF": 1.0, "VAROM": round(GAS_MARGIN, 4), "CAP2ACT": 1}))
    rows.append(row(**{"TechName": "GASFLD00", "Comm-IN": "GASRSV", "Comm-OUT": "GASRAW", "EFF": 1.0, "CAP2ACT": 1}))
    # Bitumen and lubricants were only imported; with imports closed they are made from the refineries' fuel oil and other products [ASSUMED one for one].
    # Bitumen and lubricants are not burnt: the CO2 that the fuel oil factor counts on this step's input is taken back here.
    rows.append(row(**{"TechName": "REFNEU00", "Comm-IN": "OILHFO", "Comm-OUT": "OILNEU", "EFF": 1.0, "CAP2ACT": 1, "ENV_ACT~TOTCO2": -EMISSION_FACTORS["OILHFO"][0], "ENV_ACT~TOTCH4": -EMISSION_FACTORS["OILHFO"][1]}))
    rows.append(row(**{"TechName": "GASFDS00", "Comm-IN": "GASCOM", "Comm-OUT": "GASFDS", "EFF": 1.0, "CAP2ACT": 1, "ENV_ACT~TOTCO2": -EMISSION_FACTORS["GASNAT"][0], "ENV_ACT~TOTCH4": -EMISSION_FACTORS["GASNAT"][1]}))
    for d in DISTRIBUTION:
        rows.append(row(**{"TechName": d[0], "Comm-IN": d[2], "Comm-OUT": d[3], "EFF": 1.0, "VAROM": round(d[4], 4), "CAP2ACT": 1}))
    for name, _d, ins, eff, vom, back, stored in DAC:
        for k, (c, sh) in enumerate(ins.items()):
            first = {"TechName": name, "Comm-OUT": "TOTCDR", "EFF": round(eff, 4), "CAP2ACT": 1, "START": int(SUP["DAC_START"]),
                     "ENV_ACT~TOTCO2": -round(back, 4) if back else None, "ENV_ACT~TOTCO2S": round(stored, 4),
                     **{f"VAROM~{y}": round(v, 4) for y, v in zip(YEARS, vom)}} if k == 0 else {}
            rows.append(row(**{**first, "Comm-IN": c, **({f"Share-I~FX~{y}": round(sh, 5) for y in YEARS} if len(ins) > 1 else {})}))
    for f in FIELD:
        rows.append(row(**{"TechName": f[0], "Comm-IN": f[2], "Comm-OUT": f[3], "EFF": 1.0, "VAROM": f[4] or None, "CAP2ACT": 1, "START": f[7],
                           "ENV_ACT~TOTCO2": round(f[5], 4) or None, "ENV_ACT~TOTCH4": round(f[6], 4)}))
    for name, _d, inp, vom, ch4, start in LPG:
        rows.append(row(**{"TechName": name, "Comm-IN": inp, "Comm-OUT": "OILLPG", "EFF": 1.0, "VAROM": round(vom, 4), "CAP2ACT": 1, "START": start,
                           "ENV_ACT~TOTCH4": round(ch4, 4) if ch4 else None}))
    L2 = LPG2
    rows.append(row(**{"TechName": L2["name"], "Comm-IN": "GASNAT", "Comm-OUT": "OILLPG", "EFF": 1.0, "CAP2ACT": 1, "START": L2["start"], "LIFE": L2["life"], "DISCRATE": HURDLE,
                       **{f"INVCOST~{y}": round(L2["inv"], 3) for y in YEARS}, **{f"FIXOM~{y}": round(L2["fom"], 4) for y in YEARS}}))
    D_ = DIGESTER
    # residues fed to digesters are not burnt: the combustion CH4 and N2O that the residue factors count on this step's input are taken back
    rows.append(row(**{"TechName": D_["name"], "Comm-IN": "BIOAGR", "Comm-OUT": "BIOGAS", "EFF": round(D_["eff"], 4), "CAP2ACT": 1, "LIFE": D_["life"], "DISCRATE": HURDLE,
                       "ENV_ACT~TOTCH4": -round(EMISSION_FACTORS["BIOAGR"][1] / D_["eff"], 5), "ENV_ACT~TOTN2O": -round(EMISSION_FACTORS["BIOAGR"][2] / D_["eff"], 5),
                       **{f"INVCOST~{y}": round(D_["inv"], 3) for y in YEARS}}))
    F = FLARE
    rows.append(row(**{"TechName": F["name"], "Comm-OUT": "OILLPG", "Share-O~FX": round(F["lpg"], 6), **{f"Share-O~FX~{y}": round(F["lpg"], 6) for y in YEARS[1:]},
                       "CAP2ACT": 1, "START": F["start"], "LIFE": F["life"], "DISCRATE": HURDLE, "ENV_ACT~TOTCO2": -round(F["co2"], 4),
                       **{f"INVCOST~{y}": round(F["inv"], 3) for y in YEARS}, **{f"FIXOM~{y}": round(F["fom"], 4) for y in YEARS}}))
    rows.append(row(**{"Comm-OUT": "GASNAT", "Share-O~FX": round(1 - F["lpg"], 6), **{f"Share-O~FX~{y}": round(1 - F["lpg"], 6) for y in YEARS[1:]}}))
    for h in HYDROGEN:
        effs = h[5] if isinstance(h[5], list) else None
        rows.append(row(**{"TechName": h[0], "Comm-IN": h[2], "Comm-OUT": "HYDGEN", "EFF": effs[0] if effs else h[5], **({f"EFF~{y}": e for y, e in zip(YEARS[1:], effs[1:])} if effs else {}),
                           "CAP2ACT": 1, "START": h[4], "AFA": h[6], "LIFE": h[8], "DISCRATE": HURDLE, "VAROM": h[11],
                           "ENV_ACT~TOTCO2": -round(h[9], 3) if h[9] else None, "ENV_ACT~TOTCO2S": round(h[9], 3) if h[9] else None,
                           **{f"INVCOST~{y}": v for y, v in zip(YEARS, h[7])}, **{f"FIXOM~{y}": v for y, v in zip(YEARS, h[10])}}))
    table(s["Refining"], r, 2, "~FI_T", H, rows,
          "Refinery: crude in, products out, each up to a ceiling share of output (the model chooses the slate; modular refineries have fixed shares); capacity PJ of products a year. Field handling: extra cost and emissions per PJ. Gas delivery adds the commercial margin. Hydrogen: cost per PJ a year of output. Direct air capture: activity in kt of CO2 removed; cost MUSD24 per kt, with transport and storage.")
    save(wb, out, f"VT_{REG}_SUP_V01.xlsx")

    wb, s = book(["Commodities", "Devices"])
    table(s["Commodities"], 2, 2, "~FI_Comm", ["Csets", "CommName", "CommDesc", "Unit", "LimType", "CTSLvl", "PeakTS", "Ctype"],
          [("DEM", d[0], d[1], d[2], "FX", d[3], None, None) for d in DEMANDS] + [("NRG", d[0], d[1], d[2], None, d[3], None, None) for d in DS["CARRIERS"]],
          "Energy service demands, from the bottom-up analyses, and services passed between devices. Demands are met exactly (FX, 20 December 2026): a device with no cost could otherwise burn fuel for a service nobody uses.")
    r = table(s["Devices"], 2, 2, "~FI_Process", PROC, [("DMD", d[0], d[1], dict(DEMANDS_U)[d[3]], dict(DEMANDS_U)[d[3]] + "a", dict((d[0], d[3]) for d in DEMANDS + DS["CARRIERS"])[d[3]], None, None) for d in DEV_OLD], "End-use devices that exist in 2025.")
    yrs = [2025, 2030, 2040, 2045, 2050, 2070]
    # Bi-fuel and dual-fuel vehicles: the first fuel's share of fuel input in each year (FLO_SHAR, given for
    # every year), and a second row with the second fuel (gasoline or diesel). From 2035 the gas share is 1, so the second fuel is not used.
    SHIN = DS["SHARE_IN"]
    shin = lambda n: [SHIN[n][1][i] for i in range(10)] if n in SHIN else [None] * 10
    shin2 = lambda n, k: [(None, SHIN[n][0], None, *([None] * k), *([None] * 10))] if n in SHIN else []
    rows = []
    for name, _d, inp, dem, o25, gone, eff in DEV_OLD:
        st = {y: None for y in yrs}
        if o25 is not None:
            st[2025], st[2070] = o25, 0
            st[gone] = 0
        rows.append((name, inp, dem, *[st[y] for y in yrs], round(eff, 5), 1, 5 if o25 is not None else None, 0 if o25 is not None else None, *shin(name)))
        rows += shin2(name, len(yrs) + 4)
    table(s["Devices"], r, 2, "~FI_T", A1 + [f"STOCK~{y}" for y in yrs] + ["EFF", "CAP2ACT", "NCAP_BND~UP~0", "NCAP_BND~UP~2025"] + [f"Share-I~FX~{y}" for y in YEARS], rows,
          "Capacity = output a year in the demand's unit, sized to 2025 fuel use and retired in a straight line; efficiency = output per PJ of fuel.")
    save(wb, out, f"VT_{REG}_DEM_V01.xlsx")

    wb, s = book(["NewDevices"])
    r = table(s["NewDevices"], 2, 2, "~FI_Process", PROC, [("DMD", d[0], d[1], dict(DEMANDS_U)[d[3]], dict(DEMANDS_U)[d[3]] + "a", dict((d[0], d[3]) for d in DEMANDS + DS["CARRIERS"])[d[3]], None, None) for d in DEV_NEW], "End-use devices the model may buy.")
    cap = lambda d: [float(f"{sh * PES[d[3]][i + 1]:.4g}") if sh else (0 if d[0] in SHARE_CAP else None) for i, sh in enumerate(SHARE_CAP.get(d[0], [None] * 9))]
    nrows = []
    for d in DEV_NEW:
        nrows.append((d[0], d[2], d[3], d[4], round(d[5], 5), d[7], 1, HURDLE, *d[6], *cap(d), *shin(d[0])))
        nrows += shin2(d[0], 5 + 10 + 9)
    table(s["NewDevices"], r, 2, "~FI_T", A1 + ["START", "EFF", "LIFE", "CAP2ACT", "DISCRATE"] + [f"INVCOST~{y}" for y in YEARS] + [f"CAP_BND~UP~{y}" for y in YEARS[1:]] + [f"Share-I~FX~{y}" for y in YEARS],
          nrows,
          "Efficiency = output per PJ of fuel; cost per unit of yearly output; CAP_BND = the most the device type may supply in each year (policy and speed-of-change limits).")
    save(wb, out, "SubRES_TMPL/SubRES_DEM_NewDevices.xlsx")

    wb, s = book(["Demand", "Limits"])
    table(s["Limits"], 2, 2, "~TFM_INS", INS, [("ANNUAL", "UP", "ACT_BND", y, None, v[i], p, None) for p, v in DS["ACT_UP"].items() for i, y in enumerate(YEARS)]
          + [("ANNUAL", "LO", "ACT_BND", 2025, None, float(f"{d[4] * 0.995:.4g}"), d[0], None) for d in DEV_OLD if d[0].startswith("T") and d[2] == "DELC" and d[4]],
          "Most that each lighting route may supply in a year (electric lamps: households with electricity; kerosene and other lamps: households without). "
          "Electric vehicles of 2025 run in 2025 (at least 99.5% of their 2025 output).")
    table(s["Demand"], 2, 2, "~TFM_INS", INS, [(None, None, "COM_PROJ", y, None, PES[d[0]][i], None, d[0]) for d in DEMANDS if d[3] == "ANNUAL" for i, y in enumerate(YEARS)],
          "From Demand_Model.xlsx (bottom-up demand model): 2025 levels from the old model, growth from population, 5% GDP growth and income relations estimated from public country data.")
    save(wb, out, "SuppXLS/Scen_DEM_Demands.xlsx")
DEMANDS_U = [(d[0], d[2]) for d in DEMANDS + DS["CARRIERS"]]


def steel(out):
    """VT_NGA_STL_V01.xlsx: routes that make primary steel from iron ore (demand I16, Mt). Inputs per tonne and costs from
    Steel_Routes.xlsx, sheet Steel (Vogl et al. 2018; Rosner et al. 2023). Hydrogen DRI is closed
    (CAP_BND 0) like the other hydrogen devices in the reference scenario."""
    tags = ["BFB", "DRG", "DRH"]
    wb, s = book(["Steel"])
    r = table(s["Steel"], 2, 2, "~FI_Process", PROC, [("DMD", f"I16{t}01", "Steel: " + rt["desc"].lower(), "Mt", "Mta", "ANNUAL", None, None) for t, rt in zip(tags, STEEL_ROUTES)],
              "Primary steel from iron ore: blast furnace, gas direct reduction, hydrogen direct reduction.")
    H = ["TechName", "Comm-IN", "Comm-OUT", "EFF"] + [f"Share-I~FX~{y}" for y in YEARS] + [f"INVCOST~{y}" for y in YEARS] + ["FIXOM", "LIFE", "AFA", "CAP2ACT", "START", "DISCRATE"] + [f"CAP_BND~UP~{y}" for y in YEARS[1:]]
    rows = []
    for t, rt in zip(tags, STEEL_ROUTES):
        tot = rt["gj"] + rt["elc"]                       # GJ per metric ton = PJ per Mt
        sh = rt["gj"] / tot
        cap = [0] * 9 if rt["fuel"] == "HYDGEN" else [None] * 9
        first = dict(zip(H, [f"I16{t}01", rt["fuel"], "I16", round(1 / tot, 6)] + ([round(sh, 5)] * 10 if rt["elc"] > 0 else [None] * 10) + [round(rt["inv"], 1)] * 10
                             + [round(rt["fom"], 2), rt["life"], rt["afa"], 1, 2030 if rt["fuel"] != "HYDGEN" else 2038, HURDLE] + cap))
        rows.append(tuple(first[h] for h in H))
        if rt["elc"] > 0:
            second = {"Comm-IN": "DELC", **{f"Share-I~FX~{y}": round(1 - sh, 5) for y in YEARS}}
            rows.append(tuple(second.get(h) for h in H))
    table(s["Steel"], r, 2, "~FI_T", H, rows,
          "EFF = Mt of steel per PJ of all inputs; Share-I = fixed shares of the inputs; investment and fixed O&M MUSD24 per Mt a year (= USD per tonne-year); hurdle rate as other devices.")
    save(wb, out, f"VT_{REG}_STL_V01.xlsx")


def _uc_header(ws):
    ws.cell(row=2, column=2, value="~UC_Sets: R_E: AllRegions"); ws.cell(row=3, column=2, value="~UC_Sets: T_E: ")


if __name__ == "__main__":
    out = sys.argv[1]
    syssettings(out); base(out); subres(out); scenarios(out); system(out); steel(out)
    print("demands", len(DEMANDS), "existing devices", len(DEV_OLD), "new devices", len(DEV_NEW), "electricity use 2025", round(DEMAND_2025, 1), "unserved", round(UNSERVED_2025, 1), "selfgen", {k: round(v, 1) for k, v in SELFGEN.items()})
    print("2025 by hand", {k: (round(v, 1) if not isinstance(v, dict) else {a: round(b, 1) for a, b in v.items()}) for k, v in EST2025.items()})
    print("prices", round(PETROL, 2), round(DIESEL, 2))
