#!/usr/bin/env python3
"""Writes the two bottom-up analysis workbooks behind the supply and conversion side of TIMES-Nigeria:

    Supply_Analysis.xlsx   gas, LPG, refining, upstream emissions, fuelwood and charcoal, coal
    Power_Analysis.xlsx    existing grid plants (NERC), hydro seasons, new plant costs, peak reserve

    python build_supply_analyses.py <folder with Household_Analysis_Revised_1.xlsx> <oldtabs.json> <output folder>

Every result cell is a live formula. The sheet "Model Inputs" in each workbook is what build_workbooks.py reads.
Colours: blue = input; black = formula; green = formula reading another sheet; yellow fill = assumption to replace.
"""
import json, os, re, sys
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L

Y = [2025, 2030, 2035, 2040, 2045, 2050, 2055, 2060, 2065, 2070]
F = "Arial"
BLUE, BLACK, GREEN, BOLD = Font(name=F, color="0000FF"), Font(name=F), Font(name=F, color="008000"), Font(name=F, bold=True)
HEAD, KEY = PatternFill("solid", fgColor="DDEBF7"), PatternFill("solid", fgColor="FFFF00")


class Book:
    def __init__(self, title, intro):
        self.wb = Workbook(); ws = self.wb.active; ws.title = "README"
        lines = [title, "", *intro,
                 "Colours: blue = input; black = formula; green = formula reading another sheet; yellow = assumption that most needs a sourced value.",
                 "Layout of every sheet: column A what it is, B unit, C to L the value (one cell, or one per model year 2025 to 2070), M source or note. Sources are listed in full on the References sheet.",
                 "The sheet 'Model Inputs' is read by the model build script (build_workbooks.py): change an input here, recalculate, rebuild the model."]
        for i, t in enumerate(lines):
            c = ws.cell(1 + i, 1, t); c.font = BOLD if i == 0 else BLACK; c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.column_dimensions["A"].width = 150
        self.reg, self.row, self.sheet = {}, {}, None

    def tab(self, name, heading=None):
        ws = self.wb.create_sheet(name); self.sheet = ws; self.row[name] = 1
        ws.column_dimensions["A"].width = 62; ws.column_dimensions["B"].width = 16; ws.column_dimensions["M"].width = 110
        for j in range(3, 13): ws.column_dimensions[L(j)].width = 12.5
        if heading: self.head(heading)
        return ws

    def head(self, text, years=False):
        ws = self.sheet; r = self.row[ws.title] + (1 if self.row[ws.title] > 1 else 0)
        for j in range(1, 14): ws.cell(r, j).fill = HEAD
        ws.cell(r, 1, text).font = BOLD; ws.cell(r, 2, "Unit").font = BOLD; ws.cell(r, 13, "Source / note").font = BOLD
        if years:
            for j, y in enumerate(Y): ws.cell(r, 3 + j, str(y)).font = BOLD
        else:
            ws.cell(r, 3, "Value").font = BOLD
        self.row[ws.title] = r + 1

    def _f(self, text, j):
        """{key} -> absolute address of a single value, or the same-year cell of a series; {key:0} -> a given column of a series."""
        other = [False]
        def sub(m):
            k, _, idx = m.group(1).partition(":")
            sh, r, n = self.reg[k]
            col = 3 + (int(idx) if idx else (j if n > 1 else 0))
            if sh != self.sheet.title: other[0] = True
            return (f"'{sh}'!" if sh != self.sheet.title else "") + f"${L(col)}${r}"
        return re.sub(r"\{([^}]+)\}", sub, text), other[0]

    def put(self, key, label, value, unit="", src="", assumed=False, fmt=None):
        ws = self.sheet; r = self.row[ws.title]; self.row[ws.title] = r + 1
        ws.cell(r, 1, label).font = BLACK; ws.cell(r, 2, unit).font = BLACK
        c = ws.cell(r, 13, src); c.font = BLACK
        vals = value if isinstance(value, list) else [value]
        if isinstance(value, str) and value.startswith("="):
            keys = [k for k in re.findall(r"\{([^}]+)\}", value) if k != "i" and ":" not in k]
            if "{i}" in value: vals = [value.replace("{i}", str(i)) for i in range(10)]
            elif any(self.reg[k][2] > 1 for k in keys): vals = [value] * 10      # a formula over a year series is itself a series
        if key: self.reg[key] = (ws.title, r, len(vals))
        for j, v in enumerate(vals):
            c = ws.cell(r, 3 + j)
            if isinstance(v, str) and v.startswith("="):
                c.value, other = self._f(v, j); c.font = GREEN if other else BLACK
            else:
                c.value = v; c.font = BLUE
            if assumed: c.fill = KEY
            if fmt: c.number_format = fmt
            elif isinstance(v, float) or (isinstance(v, str) and v.startswith("=")): c.number_format = "#,##0.000"
        return r

    def note(self, text):
        ws = self.sheet; r = self.row[ws.title]; self.row[ws.title] = r + 1
        c = ws.cell(r, 1, text); c.font = Font(name=F, italic=True, color="555555")

    def inputs(self, items):
        self.tab("Model Inputs"); self.head("Key read by build_workbooks.py (do not rename)", years=True)
        self.sheet.column_dimensions["A"].width = 30
        for key, src, unit, note in items:
            self.put("MI_" + key, key, "={" + src + "}", unit, note)

    def refs(self, refs):
        ws = self.wb.create_sheet("References"); ws.column_dimensions["A"].width = 8; ws.column_dimensions["B"].width = 170
        ws.cell(1, 1, "Ref").font = BOLD; ws.cell(1, 2, "Source").font = BOLD
        for i, (k, v) in enumerate(refs.items()):
            ws.cell(2 + i, 1, k).font = BLACK; c = ws.cell(2 + i, 2, v); c.font = BLACK; c.alignment = Alignment(wrap_text=True)

    def save(self, path):
        from us_spelling import normalize; normalize(self.wb, money=True); self.wb.properties.creator = "Michael O. Dioha"   # American spelling, dates and $
        self.wb.save(path)


# ====================================================================================================== supply
def supply(hh_folder, out):
    R = {
     "S1": "NUPRC, national reserves as at 1 January 2025 (ThisDay, 12 Apr 2025; Leadership): gas 210.54 trillion cubic feet (associated 101.03, non-associated 109.51); oil and condensate 37.28 billion barrels",
     "S2": "NUPRC gas production and utilisation data for 2025, as analysed by The Guardian (Nigeria), Nov 2026: 942.74 billion standard cubic feet exported and 780.62 supplied domestically in 2025; 301.60 flared in 18 months",
     "S3": "NUPRC chief executive, Oct 2025 (ThisDay 9 Oct 2025; Sweetcrude 14 Oct 2025): gas production rose from 6.91 to 7.61 billion standard cubic feet a day; about 55 tcf of reserves uncommitted",
     "S4": "Policy Center for the New South, Policy Brief 32/25 (May 2025), citing the Decade of Gas programme: twenty strategic gas projects to deliver 4.6 billion cubic feet a day",
     "S5": "NMDPRA domestic base price of gas for 2025: USD 2.13 per MMBtu to the power sector, USD 2.63 commercial (already used in the model)",
     "S6": "NMDPRA figures presented 2026 (The Guardian, 'FG to audit LPG market'): LPG supply 1 to 19 June 2026 of 95,769.26 t, of which imports 16,642.66 t, Dangote truck-outs 6,083 t, other processing plants 14,880.25 t (the rest NLNG and SEPNU by vessel). Shares of national LPG production: NLNG 29.01%, Chevron 22.93% (all exported), Dangote refinery 16.26%, Seplat 13.63%",
     "S7": "NMDPRA 2025 LPG data (Vanguard, 21 Jan 2026; Legit.ng): monthly averages of daily local supply, January to December 2025, of 3.2, 3.8, 3.4, 3.8, 3.8, 4.0, 4.5, 4.4, 3.7, 4.2, 3.3 and 3.7 thousand t (sum 45.8; imports sum 7.1); 87% of supply local, 13% imported. NMDPRA's December 2025 fact sheet gives domestic output of 3.7 thousand t a day (Channels TV), which confirms the unit",
     "S44": "Oparada P, Good news as cooking gas prices crash, NLNG halts exports amid new policy, Legit.ng, 3 August 2026 (NLNG chief executive, Facts and Figures 2026): NLNG supplied a record 500,000 t of LPG to the Nigerian market in 2025 and dedicates 100% of its LPG production to the domestic market",
     "S45": "Addeh E, Uzoho P, NUPRC issues permits to 28 firms under gas flare initiative, targets $2bn investment, ThisDay, 13 December 2025: under the Nigerian Gas Flare Commercialisation Programme (NGFCP), 49 flare sites awarded; 250 to 300 mmscfd of flared gas to be captured, about 6 million t of CO2 a year avoided, up to $2 billion of investment, about 170,000 t of LPG a year for about 1.4 million households",
     "S8": "Argus Media, 5 Aug 2025: residential LPG demand about 1.36 million t in 2024; Dangote LPG available for sale initially estimated at about 300,000 t a year",
     "S9": "Dangote refinery: 650,000 barrels a day nameplate, reached Feb 2026 (Vanguard, 12 Feb 2026); rerated to 700,000 in June 2026 (allAfrica, 5 Jun 2026); investment over USD 19 billion (Wikipedia)",
     "S10": "NMDPRA data for April 2026 (Nairametrics): Dangote at 105.21% utilisation produced 41.94 million litres of petrol, 18.01 of diesel and 24.48 of aviation fuel a day",
     "S11": "NNPC refineries: Port Harcourt 210,000, Warri 125,000, Kaduna 110,000 barrels a day, none producing at commercial scale; viability under review (Argus, 2025; Nairametrics, 30 Oct 2025)",
     "S12": "Intelpoint (2025): modular refineries Aradel, OPAC, Edo, Waltersmith and Duport Midstream, 29,500 barrels a day together",
     "S13": "World Bank, Global Gas Flaring Tracker Report 2025: Nigeria flare intensity 12.0 m3 per barrel of oil in 2024 (11.0 in 2023); 2026 report: intensity largely unchanged in 2025",
     "S14": "CATF / Carbon Limits (2026), Methane Abatement in Nigeria's Oil and Gas Sector, based on the IEA Methane Tracker Database 2025: estimated annual emissions 1,794 kt of methane",
     "S15": "Household_Analysis_Revised_1.xlsx (household demand analysis), Services sheet: wood share of biomass final energy; Bottom-Up Intensities sheet: net calorific values (IPCC 2006)",
     "S16": "Earth-mound kiln yields: 10 to 15% of dry wood mass (Kimaryo and Ngereza, parametric study of the earthen kiln, via core.ac.uk); 23.6% measured in Ethiopia (Environ. Monit. Assess. 2024); 20 to 30% possible with skilled operation (CIRAD)",
     "S17": "Coal: proven reserve 379 million short tons (EIA-based, Worldometer); production about 1.3 Mt in 2024 (EIA via TheGlobalEconomy). Design rule: at most half the proven reserve by 2070",
     "S19": "Report on the first half of 2026 (Nairametrics, 9 Oct 2026): Dangote supplied about 50 million litres of petrol a day, with some 25 million litres of diesel and up to 29 million litres of jet fuel a day",
     "S24": "NUPRC, Crude Oil and Condensate Production 2025 (Nairametrics, 12 Jan 2026): 1.64 million barrels a day on average, January to November 2025",
     "S25": "allAfrica, 20 Nov 2026 (industry report on 2025): approved projects with first oil between 2026 and 2030 have a projected peak of 743,830 barrels a day",
     "S26": "NLNG (nigerialng.com; Arise News; Reuters via Aboki, 2026): Train 7 raises capacity from 22 to 30 million tonnes a year; start-up by the end of 2027",
     "S20": "Argus Media (2024), 'Nigerian road project push could see switch to concrete': Nigeria produces little to no bitumen and imported 280,000 to 290,000 t in 2023",
     "S21": "Mordor Intelligence / Ken Research (2026): Nigeria lubricants market about 563.93 million litres in 2025; Lubes'n'Greases: Nigeria is wholly dependent on imported base oils",
     "S22": "Africa Check: Nigeria generates an estimated 32 million tonnes of solid waste a year",
     "S23": "IEA (2003), cited in J. Energy South. Afr. 23(3): municipal solid waste has 8 to 12 MJ/kg as received",
     "S18": "IPCC 2006 Guidelines, Vol. 2: emission factor of natural gas 56.1 kt CO2 per PJ",
     "S27": "NUPRC, national reserves as at 1 January 2026 (media release, 1 Apr 2026; Channels TV; Vanguard): 2P oil and condensate 37.01 billion barrels (reserves life 59 years); gas 215.19 trillion cubic feet (associated 100.21, non-associated 114.98; reserves life 85 years)",
     "S28": "IEA, World Energy Outlook 2026 (Nov 2026), Table 2.2, wholesale fossil fuel prices, Stated Policies Scenario, USD 2025: crude oil 68 (2025), 75 (2035), 70 (2050) per barrel; natural gas, European Union 11.1, 5.7, 8.9 and Japan 12.6, 6.8, 9.9 per MMBtu",
     "S29": "IEA (Sep 2025), The Implications of Oil and Gas Field Decline Rates: observed post-peak decline of conventional oil fields averages 5.6% a year worldwide (conventional gas 6.8%)",
     "S30": "KPMG Nigeria (2025), on the Upstream Petroleum Operations (Cost Efficiency Incentives) Order 2025: unit operating costs in Nigeria often USD 25 to 40 a barrel; about USD 40 per barrel of oil equivalent overall",
     "S31": "NUPRC 2025 gas data (BusinessDay, 2026): 215.09 billion standard cubic feet flared in 2025 (7.89% of production). World Bank Global Gas Flaring Tracker 2026: Nigeria flared 6.6 bcm in 2025; intensity largely unchanged from 2024",
     "S32": "Energy Institute Statistical Review 2026, as reported by Intelpoint: Nigeria's refinery throughput averaged 360,000 barrels a day in 2025 (239,000 in 2024). Ship tracking put crude deliveries to Dangote at about 410,000 barrels a day in 2025 (Billionaires.Africa, 7 Nov 2026)",
     "S33": "Realmonte G, Drouet L, Gambhir A, Glynn J, Hawkes A, Koberle AC, Tavoni M (2019), An inter-model assessment of the role of direct air capture in deep mitigation pathways, Nature Communications 10: 3277, doi:10.1038/s41467-019-10842-5 (Table 2 and Methods)",
     "S34": "Young J, McQueen N, Charalambous C, Foteinis S, Hawrot O, Ojeda M, et al. (2023), The cost of direct air capture and storage can be reduced via strategic deployment but is unlikely to fall below stated cost targets, One Earth 6: 899-917, doi:10.1016/j.oneear.2023.06.004 (Methodology: heat for solid-sorbent DAC from an air-source heat pump, COP 2)",
     "S35": "Buchheit K, Lewis E, Mahbubani K, Carlson D (2021), Technoeconomic and Life Cycle Analysis for Bio-Energy with Carbon Capture and Storage (BECCS) Baseline, US DOE National Energy Technology Laboratory, doi:10.2172/1810056 (Exhibit ES-2; 2018 dollars)",
     "S36": "Smith E, Morris J, Kheshgi H, Teletzke G, Herzog H, Paltsev S (2021), The cost of CO2 transport and storage in global integrated assessment modeling, International Journal of Greenhouse Gas Control 109: 103367, doi:10.1016/j.ijggc.2021.103367 (Table 7: Africa in tier 3, USD 25.86 a tonne, 2019 dollars)",
     "S37": "IFC and World Bank (2025), Nigerian CO2 Storage Atlas (prepared by Halliburton), March 2025: prospective storage resource of 10,700 Gt, mid case",
     "S38": "IEA (2026), Global Hydrogen Review 2026: Assumptions Annex, production pathways table (water electrolysis; natural gas reforming with CCUS), licence CC BY 4.0",
     "S39": "IEA (2024), Global Hydrogen Review 2024: Assumptions Annex, water electrolysis, Net Zero Emissions 2030: USD 960/kWe, 69% (LHV)",
     "S40": "Ukoba MO, Diemuodeke EO, Briggs TA, Ojapah MM, Okedu KE, Owebor K, et al. (2024), Multicriteria GIS-based assessment of biomass energy potentials in Nigeria, Frontiers in Bioengineering and Biotechnology 12: 1329878, doi:10.3389/fbioe.2024.1329878 (regional crop-residue potentials, summed)",
     "S41": "Jekayinfa SO, Orisaleye JI, Pecenka R (2020), An Assessment of Potential Resources for Biomass Energy in Nigeria, Resources 9(8): 92, doi:10.3390/resources9080092",
     "S42": "IPCC (2006), 2006 IPCC Guidelines for National Greenhouse Gas Inventories, Vol. 2, ch. 2, Table 2.2: other primary solid biomass, 100,000 kg CO2/TJ",
     "S43": "US Bureau of Labor Statistics, Consumer Price Index for All Urban Consumers (CPI-U), US city average, annual averages",
     "S50": "Adebayo AO, Jekayinfa SO, Linke B (2014), A comparative study of energy productions from selected crop residues through anaerobic digestion at mesophilic temperature, Tropentag 2014, Prague, 17-19 September 2014: methane yields of Nigerian maize stalk, maize cob and rice straw 222.39, 298.39 and 211.30 L CH4 per kg organic dry matter; methane 61.9%, 58.0% and 65.1% of the biogas",
     "S51": "IRENA (2023), Agricultural residue-based bioenergy: regional potential and scale-up strategies, International Renewable Energy Agency, Abu Dhabi, p. 24: lower heating value of 16 GJ per dry tonne for cellulosic biomass",
     "S52": "Hyman J, Bailis R (2018), Assessment of the Cambodian National Biodigester Program, Energy for Sustainable Development 46: 11-22, doi:10.1016/j.esd.2018.06.008 (Table 5, from NBP 2011: a 6 m3 household digester costs USD 470 and yields 1.6 to 2.4 m3 of biogas a day)",
     "S46": "Ndunagu PU, Joel OF, Akuma O, Alaike EE (2022), Production of natural gas and liquefied petroleum gas from flare gas using methanol based process, Nigerian Journal of Technological Development 19(1): 60-67, doi:10.4314/njtd.v19i1.7 (Table 1: Niger Delta associated gas, propane 5.68%, i-butane 1.56%, n-butane 1.60%; Table 2: 163.7 t/day of LPG from 60 MMscfd)",
     "S47": "Takyi B, Selegha A, Godwin UJ, Eugene KK (2020), Correlation of natural gases from the X field of the Niger Delta, Nigeria, International Journal of Geography and Geology 9(2): 93-100, doi:10.18488/journal.10.2020.92.93.100 (Table 1, 13 producing gas wells: mean propane 1.40%, i-butane 0.51%, n-butane 0.34%)",
     "S48": "PwC Nigeria (2020), Evaluating Nigeria's gas value-chain (second of a three-part gas series): associated gas was about two-thirds (66%) of gas produced in 2001-2018",
     "S49": "Brelsford R, Funding secured for Nigeria's ANOH gas processing plant, Oil and Gas Journal, 4 February 2021: 300 MMcfd wet gas plant with LPG recovery and condensate units, total cost USD 650 million including financing costs and taxes",
     "A": "Assumption; to be replaced by a sourced value",
    }
    b = Book("TIMES-Nigeria: supply analysis (gas, LPG, refining, upstream emissions, fuelwood and charcoal, coal)",
             ["Bottom-up derivation of the fuel supply side of TIMES-Nigeria, base year 2025. Each sheet builds one supply chain from published quantities to the numbers the model uses.",
              "Exports are modelled from 15 December 2026. Oil and gas supply follow reserves and field decline, and prices follow a published outlook (Price Outlook sheet)."])
    # ---------------------------------------------------------------- conversions
    b.tab("Conversions", "Unit conversions and energy contents")
    b.put("btu", "Energy in a standard cubic foot of gas", 1000, "Btu/scf", "[A] round value; Nigerian sales gas is typically 1,000 to 1,050", True)
    b.put("mmbtu", "Gigajoules in a million Btu", 1.055056, "GJ/MMBtu", "Definition")
    b.put("pj_bscf", "Energy in a billion standard cubic feet", "={btu}*{mmbtu}/1000", "PJ/bscf", "")
    b.put("m3gas", "Energy in a cubic metre of flared gas", 0.038, "GJ/m3", "[A] typical associated gas", True)
    b.put("bbl", "Energy in a barrel of crude oil", 6.12, "GJ/bbl", "[A] as in the model", True)
    b.put("lpg_ncv", "LPG", 47.3, "GJ/t", "[S15] IPCC default")
    b.put("pet_l", "Petrol", 32.8, "MJ/litre", "[A] as in the model", True)
    b.put("dsl_l", "Diesel", 36.0, "MJ/litre", "[A] as in the model", True)
    b.put("jet_l", "Kerosene and jet fuel", 34.7, "MJ/litre", "[A] as in the model", True)
    b.put("wood_ncv", "Fuelwood, air-dry", 15.6, "MJ/kg", "[S15] IPCC default")
    b.put("char_ncv", "Charcoal", 29.5, "MJ/kg", "[S15] IPCC default")
    b.put("ef_gas", "CO2 from burning gas", 56.1, "kt/PJ", "[S18]")
    # ---------------------------------------------------------------- price outlook
    b.tab("Price Outlook", "International prices: IEA World Energy Outlook 2026, Stated Policies Scenario")
    b.note("The IEA gives 2025, 2035 and 2050. Other years are straight-line between them; after 2050 the 2050 value is held [A].")
    b.head("Published prices, USD of 2025", years=True)
    def path(key, lab, v, unit):
        b.put(key, lab, [v[0], "=({%s:0}+{%s:2})/2" % (key, key), v[1], "={%s:2}+({%s:5}-{%s:2})/3" % (key, key, key), "={%s:2}+({%s:5}-{%s:2})*2/3" % (key, key, key), v[2]] + ["={%s:5}" % key] * 4, unit, "[S28]; 2055 to 2070 held at 2050 [A]")
    path("weo_oil", "Crude oil", (68, 75, 70), "USD/bbl")
    path("weo_eu", "Natural gas, European Union", (11.1, 5.7, 8.9), "USD/MMBtu")
    path("weo_jp", "Natural gas, Japan", (12.6, 6.8, 9.9), "USD/MMBtu")
    b.head("Conversion to the model's money (USD of 2024)")
    b.put("defl", "Prices of 2025 over prices of 2024", 1.027, "", "[A] US consumer price inflation of about 2.7% in 2025", True)
    b.put("regas", "Cost of receiving and regasifying imported LNG", 1.0, "USD/MMBtu", "[A]", True)
    b.head("Prices used by the model", years=True)
    b.put("crude_usd", "Value of crude oil", "={weo_oil}/{defl}", "USD/bbl", "Was a flat USD 70 before 15 December 2026")
    b.put("crude_cost", "Value of crude oil", "={crude_usd}/{bbl}", "MUSD/PJ", "")
    b.put("crude_delta", "Change in the value of crude since 2025", "={crude_cost}-{crude_cost:0}", "MUSD/PJ", "Added to every oil product import price: crude price changes pass through one for one [A]")
    b.put("lng_idx", "LNG price relative to 2025", "=({weo_eu}+{weo_jp})/({weo_eu:0}+{weo_jp:0})", "", "Average of the European and Japanese prices", fmt="0.000")
    b.put("lng_imp", "Cost of imported LNG, delivered (backstop)", "=({weo_eu}/{defl}+{regas})/{mmbtu}", "MUSD/PJ", "European price plus regasification; only used if domestic gas runs short")
    # ---------------------------------------------------------------- gas
    b.tab("Gas", "Reserves and 2025 production")
    b.put("res_tcf", "Gas reserves (2P), 1 January 2026", 215.19, "tcf", "[S27]")
    b.put("res_pj", "Proven gas reserves", "={res_tcf}*1000*{pj_bscf}", "PJ", "")
    b.put("prod_d", "Gas production, 2025", 7.61, "bscf/day", "[S3]")
    b.put("prod_pj", "Gas production, 2025", "={prod_d}*365*{pj_bscf}", "PJ/yr", "")
    b.put("exp_bscf", "Gas exported, 2025", 942.74, "bscf", "[S2]")
    b.put("dom_bscf", "Gas supplied to the domestic market, 2025", 780.62, "bscf", "[S2]")
    b.put("dom_pj", "Gas supplied to the domestic market, 2025", "={dom_bscf}*{pj_bscf}", "PJ/yr", "")
    b.put("exp_pj", "Gas exported, 2025", "={exp_bscf}*{pj_bscf}", "PJ/yr", "Exports are modeled (Exports sheet); also used in the reserve check below")
    b.head("Supply steps for the domestic market (cost at the wellhead)")
    b.put("g1_vol", "Step 1 volume: today's domestic supply", "={dom_pj}", "PJ/yr", "Existing fields and contracts supply what they supplied in 2025")
    b.put("g1_usd", "Step 1 price: regulated price to power", 2.13, "USD/MMBtu", "[S5]")
    b.put("g1_cost", "Step 1 cost", "={g1_usd}/{mmbtu}", "MUSD/PJ", "")
    b.put("g2_d", "Step 2 volume: planned new gas projects", 4.6, "bscf/day", "[S4] Decade of Gas projects")
    b.put("g2_vol", "Step 2 volume", "={g2_d}*365*{pj_bscf}", "PJ/yr", "")
    b.put("g2_usd", "Step 2 price: cost of new non-associated gas", 3.50, "USD/MMBtu", "[A]", True)
    b.put("g2_cost", "Step 2 cost", "={g2_usd}/{mmbtu}", "MUSD/PJ", "")
    b.put("g3_usd", "Value of gas sold for export (LNG and pipeline), 2025", 7.00, "USD/MMBtu", "[A]", True)
    b.put("gmargin_usd", "Commercial price less power price (delivery margin to industry)", "=2.63-{g1_usd}", "USD/MMBtu", "[S5]")
    b.put("gmargin", "Delivery margin", "={gmargin_usd}/{mmbtu}", "MUSD/PJ", "")
    b.head("Value of exported gas", years=True)
    b.put("g3_cost", "Value of gas sold for export", "={g3_usd}*{lng_idx}/{mmbtu}", "MUSD/PJ", "2025 value moved with the LNG price outlook (Price Outlook sheet)")
    b.head("Gas the fields can deliver (all uses, exports included)")
    b.put("fl_bscf", "Gas flared, 2025", 215.09, "bscf", "[S31]")
    b.put("depl", "Reserves used per unit of gas sold", "=1+{fl_bscf}/({dom_bscf}+{exp_bscf})", "", "Flared gas uses up reserves too; reinjected gas does not", fmt="0.000")
    b.put("rp_gas", "Least years of reserves that must remain at the going rate of production", 10, "years", "[A] fields cannot be emptied faster", True)
    b.head("Ceiling on gas sold in a year", years=True)
    b.put("gas_plan", "Capacity: 2025 sales plus the planned new projects", ["={dom_pj}+{exp_pj}", "={dom_pj}+{exp_pj}+{g2_vol}/2"] + ["={dom_pj}+{exp_pj}+{g2_vol}"] * 8, "PJ/yr", "[S2] [S4]; [A] half of the new projects by 2030, all by 2035, none after", True)
    r0 = b.row["Gas"]; b.reg["gas_rem"] = ("Gas", r0 + 1, 10)
    b.put("gas_cap", "Most gas that can be sold in a year", ["=MIN({gas_plan},{gas_rem}/({rp_gas}*{depl}))"] * 10, "PJ/yr", "The smaller of capacity and what reserves allow")
    b.put("gas_rem", "Reserves left at the start of the period", ["={res_pj}"] + ["={res_pj}-{depl}*5*(" + "+".join("{gas_cap:%d}" % k for k in range(j_)) + ")" for j_ in range(1, 10)], "PJ", "No additions to reserves are assumed [A]; each model year stands for five years")
    b.put("gas_rp", "Years of reserves left at that rate", "={gas_rem}/({gas_cap}*{depl})", "years", "", fmt="0.0")
    b.head("Further gas projects and additions to reserves")
    b.note("all gas used in Nigeria is produced in Nigeria (no LNG imports), and gas projects and reserves can be added.")
    b.put("g4_usd", "Cost of gas from further projects, beyond the ceiling above", 4.50, "USD/MMBtu", "[A] dearer than the planned projects (3.50): deeper, smaller or more remote fields. No volume limit", True)
    b.put("g4_cost", "Cost of gas from further projects", "={g4_usd}/{mmbtu}", "MUSD/PJ", "")
    b.note("Gas from this step lies beyond the planned annual deliverability above, not necessarily beyond 2P reserves: compare the model's cumulative gas production with the 2P reserves after each run (results workbook, sheet Checks).")
    # ---------------------------------------------------------------- LPG
    b.tab("LPG", "LPG supplied in Nigeria, 2025")
    b.put("lpg25_loc", "Local supply, average", "=45.8/12", "thousand t/day", "[S7] mean of the twelve monthly averages of daily supply (gas plants and refineries)")
    b.put("lpg25_imp", "Imports, average", "=7.1/12", "thousand t/day", "[S7]")
    b.put("lpg25_loc_pj", "Local supply, 2025", "={lpg25_loc}*365*{lpg_ncv}/1000", "PJ/yr", "")
    b.put("lpg25_imp_pj", "Imports, 2025", "={lpg25_imp}*365*{lpg_ncv}/1000", "PJ/yr", "")
    b.put("lpg25_tot_pj", "LPG used in Nigeria, 2025", "={lpg25_loc_pj}+{lpg25_imp_pj}", "PJ/yr", "The model's 2025 LPG use is calibrated to this (demand_side.py scales the analyses' 2025 LPG shares)")
    b.head("LPG recovered from gas")
    b.put("lpg_nlng", "NLNG LPG supplied in Nigeria, 2025 (all of its LPG)", 500, "thousand t", "[S44]")
    b.put("lpg_nlng_sh", "NLNG share of national LPG production", 0.2901, "", "[S6] June 2026", fmt="0.00%")
    b.put("lpg_dan_sh", "Dangote refinery share of national LPG production", 0.1626, "", "[S6] June 2026", fmt="0.00%")
    b.put("lpg_gp_kt", "LPG from gas processing, all plants, exports included", "={lpg_nlng}/{lpg_nlng_sh}*(1-{lpg_dan_sh})", "thousand t/yr", "[A] the June 2026 shares hold for 2025")
    b.put("lpg_gp_pj", "LPG from gas processing", "={lpg_gp_kt}*{lpg_ncv}/1000", "PJ/yr", "")
    b.put("lpg_r", "LPG recovered per PJ of gas processed", "={lpg_gp_pj}/({dom_pj}+{exp_pj}+{lpg_gp_pj})", "", "Ceiling on LPG stripped from the gas the model handles, every year [A: today's recovery rate holds]", fmt="0.00%")
    b.head("Costs")
    b.put("lpg_cost", "Price of LPG from gas processing", 15.0, "MUSD/PJ", "[A] below the import price (18.4)", True)
    b.put("lpg_margin", "Processing margin: that price less the gas it contains", "={lpg_cost}-{g1_cost}", "MUSD/PJ", "")
    b.put("lpg_imp_cost", "Cost of imported LPG", 18.4, "MUSD/PJ", "[A] as in the model", True)
    b.head("Deeper LPG recovery from gas (new gas-liquids units, from 2040)")
    b.put("ag_mmscfd", "Associated gas fed to a simulated Niger Delta LPG plant", 60, "MMscfd", "[S46]", fmt="0")
    b.put("ag_lpg_td", "LPG made by that plant", 163.7, "t/day", "[S46]")
    b.put("ag_lpg_mol", "Propane and butanes in Niger Delta associated gas", "=5.68+1.56+1.6", "mol %", "[S46]")
    b.put("nag_lpg_mol", "Propane and butanes in Niger Delta gas-field gas", "=1.4+0.51+0.34", "mol %", "[S47] mean of 13 wells")
    b.put("ag_share", "Associated gas in gas produced", 0.66, "", "[S48] 2001-2018", fmt="0%")
    b.put("lpg2_ag", "LPG per million scf of associated gas", "={ag_lpg_td}/{ag_mmscfd}", "t/MMscf", "")
    b.put("lpg2_nag", "LPG per million scf of gas-field gas", "={lpg2_ag}*{nag_lpg_mol}/{ag_lpg_mol}", "t/MMscf", "[A] the same share of the propane and butanes is recovered")
    b.put("lpg2_mix", "LPG per million scf of the gas mix", "={ag_share}*{lpg2_ag}+(1-{ag_share})*{lpg2_nag}", "t/MMscf", "[A] the 2001-2018 mix of associated and gas-field gas holds")
    b.put("lpg_r2", "Most LPG recovered per PJ of gas handled, with deeper recovery", "={lpg2_mix}*{lpg_ncv}/{pj_bscf}/1000", "", "Ceiling on all LPG stripped from gas (today's plants and new units), every year from 2040, when the new units start", fmt="0.00%")
    b.put("anoh_usd", "ANOH gas plant: 300 MMscfd, with LPG recovery and condensate units", 650, "MUSD (2021)", "[S49] financing costs and taxes included")
    b.put("anoh_pj", "ANOH gas plant: gas processed", "=300*365/1000*{pj_bscf}", "PJ/yr", "")
    b.put("cpi21_l", "US consumer price index (CPI-U), annual average 2021", 270.970, "index", "[S43]")
    b.put("cpi24_l", "US consumer price index (CPI-U), annual average 2024", 313.689, "index", "[S43]")
    b.put("lpg2_inv", "New gas-liquids units: investment per PJ a year of LPG", "={anoh_usd}*{cpi24_l}/{cpi21_l}/({anoh_pj}*{lpg_r2})", "MUSD per PJ/yr", "[A] the whole plant's cost is carried by the LPG it could yield at the deeper rate: an upper estimate")
    b.put("lpg2_fom", "New gas-liquids units: fixed operating cost", "=0.04*{lpg2_inv}", "MUSD per PJ/yr a year", "[A] 4% of investment a year, as for flare gas capture")
    b.put("lpg2_life", "New gas-liquids units: life", 25, "years", "[A]", True)
    b.note("No LPG is imported from 2040: LPG comes from gas processing (today's plants and new gas-liquids units), flare gas capture (Upstream Emissions sheet) and refineries; cooking and water heating may move to electricity and biogas.")
    b.head("June 2026 supply (used for the Dangote yield on the Refining sheet)")
    b.put("lpg_tot", "LPG supplied, 1 to 19 June 2026", 95769.26, "t", "[S6]")
    b.put("lpg_imp", "  of which imports", 16642.66, "t", "[S6]")
    b.put("lpg_dan", "  of which Dangote refinery", 6083, "t", "[S6]")
    b.head("Cross-checks (not used by the model)")
    b.put("", "Share of domestic supply in 2025 (regulator)", 0.87, "", "[S7]", fmt="0%")
    b.put("", "Residential LPG demand, 2024", 1.36, "Mt", "[S8]")
    b.put("", "Residential LPG demand, 2024", "=C" + str(b.row["LPG"] - 1) + "*{lpg_ncv}", "PJ", "")
    # ---------------------------------------------------------------- refining
    b.tab("Refining", "Dangote refinery: capacity and observed yields")
    b.put("dan_bpd", "Crude capacity", 650000, "bbl/day", "[S9]", fmt="#,##0")
    b.put("dan_util", "Utilisation in April 2026", 1.0521, "", "[S10]", fmt="0.00%")
    b.put("dan_crude", "Crude processed in April 2026", "={dan_bpd}*{dan_util}*{bbl}/1000", "TJ/day", "")
    b.put("dan_pet", "Petrol produced", 41.94, "Ml/day", "[S10]")
    b.put("dan_dsl", "Diesel produced", 18.01, "Ml/day", "[S10]")
    b.put("dan_jet", "Aviation fuel produced", 24.48, "Ml/day", "[S10]")
    b.put("dan_lpg", "LPG produced", "={lpg_dan}/19", "t/day", "[S6]")
    b.put("y_pet", "Petrol, share of crude energy", "={dan_pet}*{pet_l}/{dan_crude}", "", "", fmt="0.0%")
    b.put("y_dsl", "Diesel, share of crude energy", "={dan_dsl}*{dsl_l}/{dan_crude}", "", "", fmt="0.0%")
    b.put("y_jet", "Kerosene and jet, share of crude energy", "={dan_jet}*{jet_l}/{dan_crude}", "", "", fmt="0.0%")
    b.put("y_lpg", "LPG, share of crude energy", "={dan_lpg}*{lpg_ncv}/1000/{dan_crude}", "", "", fmt="0.0%")
    b.put("ref_eff", "Fuel products out per unit of crude in", 0.90, "", "[A] 10% for own use, losses and petrochemicals", True, "0%")
    b.put("y_oth", "Fuel oil, naphtha and other products (the remainder)", "={ref_eff}-{y_pet}-{y_dsl}-{y_jet}-{y_lpg}", "", "Not reported; a remainder, so it carries the uncertainty of the 90%", fmt="0.0%")
    b.head("Highest reported output of each product (the refinery shifts its slate between products)")
    b.put("mx_pet_l", "Petrol", 50.0, "Ml/day", "[S19] first half of 2026")
    b.put("mx_dsl_l", "Diesel", 25.0, "Ml/day", "[S19]")
    b.put("mx_jet_l", "Aviation fuel", 29.0, "Ml/day", "[S19]")
    b.put("mx_lpg_t", "LPG", 300000, "t/yr", "[S8] output available for sale, initial estimate", fmt="#,##0")
    b.put("dan_crude0", "Crude processed at nameplate capacity", "={dan_bpd}*{bbl}/1000", "TJ/day", "")
    b.put("m_pet", "Petrol, highest share of crude energy", "={mx_pet_l}*{pet_l}/{dan_crude0}", "", "", fmt="0.0%")
    b.put("m_dsl", "Diesel, highest share of crude energy", "={mx_dsl_l}*{dsl_l}/{dan_crude0}", "", "", fmt="0.0%")
    b.put("m_jet", "Jet fuel, highest share of crude energy", "={mx_jet_l}*{jet_l}/{dan_crude0}", "", "", fmt="0.0%")
    b.put("m_ker", "Household kerosene, highest share of crude energy", 0.05, "", "[A] no output figure found for household kerosene", True, "0.0%")
    b.put("m_lpg", "LPG, highest share of crude energy", "={mx_lpg_t}/365*{lpg_ncv}/1000/{dan_crude0}", "", "", fmt="0.0%")
    b.put("m_oth", "Fuel oil and other, highest share of crude energy", "={y_oth}", "", "The April 2026 remainder", fmt="0.0%")
    b.head("Most that each product may be of refinery output in the model (they sum to more than 1: the model chooses the slate)")
    for k, lab in (("pet", "Petrol"), ("dsl", "Diesel"), ("jet", "Jet fuel"), ("ker", "Household kerosene"), ("lpg", "LPG"), ("oth", "Fuel oil and other")):
        b.put("s_" + k, lab, "={m_" + k + "}/{ref_eff}", "", "", fmt="0.0%")
    b.put("s_sum", "Sum of the ceilings", "={s_pet}+{s_dsl}+{s_jet}+{s_ker}+{s_lpg}+{s_oth}", "", "Must be above 1", fmt="0.0%")
    b.note("Products the domestic market cannot use are exported at their export values (petrol, diesel, jet fuel, kerosene, fuel oil); none is discarded. Within these ceilings the model chooses the slate, so jet fuel and kerosene beyond home use are exported.")
    b.put("dan_cap", "Product capacity, 2025", "={dan_bpd}*365*{bbl}/1000000*{ref_eff}", "PJ/yr", "")
    b.put("ref_af", "Availability", 0.90, "", "[A]", True, "0%")
    b.put("ref25_bpd", "Crude refined in Nigeria in 2025, all refineries", 360000, "bbl/day", "[S32] the Dangote refinery reached nameplate only in February 2026 [S9]", fmt="#,##0")
    b.put("ref_vom", "Operating cost", 2.0, "MUSD/PJ", "[A]", True)
    b.put("ref_inv_usd", "Cost of a new refinery of the same size", 19000, "MUSD", "[S9]", fmt="#,##0")
    b.put("ref_inv", "Investment cost of new refining capacity", "={ref_inv_usd}/{dan_cap}", "MUSD per PJ/yr", "")
    b.put("ref_start", "First year a new refinery can operate", 2028, "", "new refineries may be built and petrol imports stop in 2030 (was 2033 [A])", False, "0")
    b.head("Other refineries")
    b.put("nnpc_bpd", "State refineries (Port Harcourt, Warri, Kaduna), nameplate", 445000, "bbl/day", "[S11]", fmt="#,##0")
    b.put("nnpc_share", "Share of state refining capacity operating in the reference case", 0.0, "", "[A] none: not producing at commercial scale and under review. Change this to bring them back.", True, "0%")
    b.put("mod_bpd", "Modular refineries", 29500, "bbl/day", "[S12]", fmt="#,##0")
    b.put("mod_eff", "Modular refineries: products per unit of crude", 0.95, "", "[A] simple topping units", True, "0%")
    b.put("oth_cap", "Product capacity of state (operating share) and modular refineries", "=({nnpc_bpd}*{nnpc_share}*{ref_eff}+{mod_bpd}*{mod_eff})*365*{bbl}/1000000", "PJ/yr", "")
    b.put("mod_dsl", "Modular output: diesel", 0.45, "", "[A]", True, "0%")
    b.put("mod_jet", "Modular output: kerosene", 0.15, "", "[A]", True, "0%")
    b.put("mod_oth", "Modular output: fuel oil and naphtha", "=1-{mod_dsl}-{mod_jet}", "", "", fmt="0%")
    b.head("Crude oil")
    b.note("The value of crude oil by year is on the Price Outlook sheet.")
    # ---------------------------------------------------------------- upstream emissions
    b.tab("Upstream Emissions", "Flaring")
    b.put("fl_int", "Gas flared per barrel of oil produced", 12.0, "m3/bbl", "[S13]")
    b.put("fl_co2", "CO2 from flaring per PJ of crude", "={fl_int}*{m3gas}*{ef_gas}/{bbl}", "kt/PJ", "Attached to every PJ of crude the model uses")
    b.head("Methane from oil and gas operations")
    b.put("ch4_tot", "Methane from oil and gas operations", 1794, "kt/yr", "[S14]", fmt="#,##0")
    b.put("ch4_oil_share", "Share attributed to oil (the rest to gas)", 0.5, "", "[A]", True, "0%")
    b.put("crude_bpd", "Crude oil and condensate production, 2025", 1640000, "bbl/day", "[S24] NUPRC; published 2025 averages range from 1.62 to 1.70 million", fmt="#,##0")
    b.put("crude_pj", "Crude oil production", "={crude_bpd}*365*{bbl}/1000000", "PJ/yr", "")
    b.put("ch4_crude", "Methane per PJ of crude", "={ch4_tot}*{ch4_oil_share}/{crude_pj}", "kt/PJ", "")
    b.put("gas_sold", "Gas sold, 2025 (domestic market and exports)", "={dom_pj}+{exp_pj}", "PJ/yr", "[S2] The model handles gas sold, not gross production")
    b.put("ch4_gas", "Methane per PJ of gas", "={ch4_tot}*(1-{ch4_oil_share})/{gas_sold}", "kt/PJ", "Per PJ of gas sold (corrected 20 December 2026: it was divided by gross production, 2,931 PJ, which put gas methane 38% too low)")
    b.put("ch4_cut", "Methane left after leak repair (abated route)", 0.4, "", "[A] a 60% cut, as in NDC 3.0", True, "0%")
    b.put("fl_abate_cost", "Extra cost of crude handling without routine flaring", 0.20, "MUSD/PJ", "[A]", True)
    b.put("ch4_abate_cost", "Extra cost of gas handling with leaks repaired", 0.10, "MUSD/PJ", "[A]", True)
    b.head("Flare gas capture: Nigerian Gas Flare Commercialisation Programme (NGFCP)")
    b.put("flr_gas", "Gas flared per PJ of crude produced", "={fl_int}*{m3gas}/{bbl}", "PJ/PJ", "The flaring rate behind the CO2 above; capture cannot exceed it", fmt="0.0000")
    b.put("ngfcp_mmscfd", "Flared gas to be captured by the 2025 permit holders", 275, "mmscfd", "[S45] midpoint of 250 to 300", fmt="0")
    b.put("ngfcp_pj", "Flared gas to be captured", "={ngfcp_mmscfd}*365/1000*{pj_bscf}", "PJ/yr", "Most flare gas captured in a year, from 2030 [A: projects operating by 2030; no later rounds]")
    b.put("fl_mmscfd", "Gas flared, 2025", "={fl_bscf}/365*1000", "mmscfd", "[S31]", fmt="0")
    b.put("ngfcp_share", "Share of 2025 flaring to be captured", "={ngfcp_mmscfd}/{fl_mmscfd}", "", "", fmt="0%")
    b.put("ngfcp_lpg_kt", "LPG from the captured gas", 170, "thousand t/yr", "[S45]", fmt="0")
    b.put("ngfcp_lpg_pj", "LPG from the captured gas", "={ngfcp_lpg_kt}*{lpg_ncv}/1000", "PJ/yr", "")
    b.put("flr_lpg_sh", "LPG per PJ of flare gas captured", "={ngfcp_lpg_pj}/{ngfcp_pj}", "", "The rest is delivered as lean gas to the gas market [A: no own use or losses]", fmt="0.00%")
    b.put("ngfcp_inv_usd", "Investment in the permitted projects", 2000, "MUSD of 2025", "[S45] up to $2 billion; [A] for capture, processing and delivery of LPG and lean gas", fmt="#,##0")
    b.put("flr_inv", "Investment per PJ a year of flare gas captured", "={ngfcp_inv_usd}/{defl}/{ngfcp_pj}", "MUSD per PJ/yr", "In the model's money (USD of 2024)")
    b.put("flr_fom", "Fixed operating cost", "=0.04*{flr_inv}", "MUSD per PJ/yr a year", "[A] 4% of investment a year", True)
    b.put("flr_life", "Life of capture plants", 20, "years", "[A]", True, "0")
    b.put("flr_co2", "CO2 not flared per PJ of gas captured", "={ef_gas}", "kt/PJ", "Taken back from the flaring CO2 counted on crude handling")
    b.put("", "Check: CO2 avoided by the permitted projects", "={ngfcp_pj}*{flr_co2}/1000", "Mt/yr", "[S45] gives about 6")
    # ---------------------------------------------------------------- biomass
    ws = load_workbook(os.path.join(hh_folder, "Household_Analysis_Revised_1.xlsx"), data_only=True)["Services"]
    wood = None
    for r in ws.iter_rows(min_row=4, values_only=True):
        if r[1] and str(r[1]).startswith("Wood share of biomass FINAL energy"): wood = [float(x) / 100 for x in r[3:11]]
    assert wood, "wood share row not found"
    wood = wood + [wood[-1], wood[-1]]
    b.tab("Fuelwood and Charcoal", "Charcoal making")
    b.put("kiln_mass", "Charcoal from a traditional earth-mound kiln, share of wood mass", 0.15, "", "[S16] top of the 10 to 15% range for traditional kilns", fmt="0%")
    b.put("kiln_eff", "Energy in charcoal per unit of energy in wood", "={kiln_mass}*{char_ncv}/{wood_ncv}", "", "", fmt="0.0%")
    b.put("wood_cost", "Cost of wood at the forest edge", 1.5, "MUSD/PJ", "[A]", True)
    b.put("wood_room", "Most that may be harvested, relative to 2025 (from 2030)", 1.3, "", "[A]", fmt="0.00")
    b.head("From forest to stove", years=True)
    b.put("wood_share", "Firewood share of the biomass delivered (the rest is charcoal)", wood, "", "[S15] household analysis; 2065 and 2070 held at 2060. [A] the same split is applied to wood used in industry and commerce", fmt="0.0%")
    b.put("wood_need", "Wood harvested per unit delivered as firewood and charcoal", "={wood_share}+(1-{wood_share})/{kiln_eff}", "PJ/PJ", "")
    b.put("wood_chain", "Delivered energy per unit of wood harvested", "=1/{wood_need}", "", "Efficiency of the delivery step in the model", fmt="0.0%")
    b.note("Not yet included: methane from the kilns.")
    # ---------------------------------------------------------------- other carriers
    b.tab("Other Carriers", "Non-energy oil products (not burnt)")
    b.put("bit_t", "Bitumen imports, 2023", 285000, "t", "[S20] 280,000 to 290,000 t; little or no domestic production", fmt="#,##0")
    b.put("bit_gj", "Energy content of bitumen", 40.2, "GJ/t", "IPCC default")
    b.put("bit_pj", "Bitumen", "={bit_t}*{bit_gj}/1000000", "PJ/yr", "Taken as the 2025 level")
    b.put("lub_l", "Lubricants consumed, 2025", 563.93, "million litres", "[S21]")
    b.put("lub_kg", "Density of lubricants", 0.88, "kg/litre", "[A] typical", True)
    b.put("lub_gj", "Energy content of lubricants", 40.2, "GJ/t", "IPCC default")
    b.put("lub_pj", "Lubricants", "={lub_l}*{lub_kg}*{lub_gj}/1000", "PJ/yr", "Base oils are imported [S21]")
    b.put("neu_cost", "Cost of imported non-energy products", 15.0, "MUSD/PJ", "[A] about USD 600 a tonne", True)
    b.head("Municipal waste as a fuel")
    b.put("msw_t", "Solid waste generated", 32, "Mt/yr", "[S22]")
    b.put("msw_gj", "Energy content as received", 8.0, "GJ/t", "[S23] bottom of the 8 to 12 range")
    b.put("msw_share", "Share that could be collected for fuel", 0.20, "", "[A]", True, "0%")
    b.put("msw_pj", "Waste available as fuel", "={msw_t}*{msw_gj}*{msw_share}", "PJ/yr", "")
    b.put("msw_cost", "Cost of collected and sorted waste", 2.0, "MUSD/PJ", "[A]", True)
    b.put("msw_fossil", "Fossil share of the carbon in waste", 0.40, "", "[A] plastics and textiles", True, "0%")
    b.put("msw_co2", "CO2 from burning waste", "=91.7*{msw_fossil}", "kt/PJ", "IPCC default for the non-biomass fraction (91.7 kt/PJ) x fossil share")
    b.head("Biofuels blended into petrol and diesel")
    b.put("eth_cost", "Cost of fuel ethanol", 25.0, "MUSD/PJ", "[A]", True)
    b.put("bdl_cost", "Cost of biodiesel", 30.0, "MUSD/PJ", "[A]", True)
    b.put("blend_ref", "Blend in the reference case", 0.0, "", "[A] the 2007 biofuels policy (10% ethanol, 20% biodiesel) has not been implemented", True, "0%")
    b.put("blend_nz", "Highest blend in the net-zero case, share of 2025 petrol and diesel use", 0.10, "", "[A]", True, "0%")
    b.note("Not included: petrochemical feedstock (it is gas-based and sits in the fertiliser feedstock demand), and waste-to-power plants.")
    # ---------------------------------------------------------------- exports
    b.tab("Exports", "Crude oil")
    b.note("Exports were added on 15 December 2026. They let surplus leave the country at its border value.")
    b.put("crude_prod_cost_usd", "Cost of a barrel from fields producing today", 25.0, "USD/bbl", "[S30] bottom of the reported range of unit operating costs", True)
    b.put("crude_prod_cost", "Cost of crude from fields producing today", "={crude_prod_cost_usd}/{bbl}", "MUSD/PJ", "")
    b.put("crude_new_usd", "Cost of a barrel from new developments", 40.0, "USD/bbl", "[S30] top of the range; [A] taken as the full cost of new projects", True)
    b.put("crude_new_cost", "Cost of crude from new developments", "={crude_new_usd}/{bbl}", "MUSD/PJ", "")
    b.put("oil_res", "Oil and condensate reserves (2P), 1 January 2026", 37.01, "billion bbl", "[S27]")
    b.put("oil_res_pj", "Oil and condensate reserves", "={oil_res}*1000*{bbl}", "PJ", "")
    b.put("oil_decline", "Yearly decline of fields producing today", 0.056, "per year", "[S29] world average for conventional oil; [A] applied to Nigeria", True, "0.0%")
    b.put("crude_plat_bpd", "Production the industry can sustain with new projects", 1800000, "bbl/day", "[A] 2025 output was 1.64 million [S24]; approved projects peak at 0.74 million [S25] against a decline of about 0.4 million by 2030", True, "#,##0")
    b.put("rp_oil", "Least years of reserves that must remain at the going rate of production", 10, "years", "[A]", True)
    b.note("Crude is exported at its market value (Price Outlook sheet). What is not refined at home is exported.")
    b.head("Crude production ceiling", years=True)
    b.put("crude_plan", "Capacity", ["={crude_pj}"] + ["={crude_plat_bpd}*365*{bbl}/1000000"] * 9, "PJ/yr", "")
    r0 = b.row["Exports"]; b.reg["oil_rem"] = ("Exports", r0 + 1, 10)
    b.put("crude_limit", "Most crude and condensate that can be produced", ["=MIN({crude_plan},{oil_rem}/{rp_oil})"] * 10, "PJ/yr", "The smaller of capacity and what reserves allow")
    b.put("oil_rem", "Reserves left at the start of the period", ["={oil_res_pj}"] + ["={oil_res_pj}-5*(" + "+".join("{crude_limit:%d}" % k for k in range(j_)) + ")" for j_ in range(1, 10)], "PJ", "No additions to reserves are assumed [A]")
    b.put("oil_rp", "Years of reserves left at that rate", "={oil_rem}/{crude_limit}", "years", "", fmt="0.0")
    b.put("crude_old", "  from fields producing today", "=MIN({crude_limit},{crude_pj}*(1-{oil_decline})^(" + "{i}*5))", "PJ/yr", "Declines every year without new projects")
    b.put("crude_new", "  from new developments (the rest)", "=MAX(0.001,{crude_limit}-{crude_old})", "PJ/yr", "0.001 stands for none")
    b.put("crude_imp_cost", "Cost of imported crude", "=({crude_usd}+2)/{bbl}", "MUSD/PJ", "[A] export value plus USD 2 freight; only used if domestic need exceeds production")
    b.head("Gas exports (LNG and pipeline)")
    b.put("lng_now", "NLNG capacity today", 22, "Mt/yr", "[S26]")
    b.put("lng_new", "NLNG capacity with Train 7 (start-up end of 2027)", 30, "Mt/yr", "[S26]")
    b.put("gasx_cost", "Wellhead cost of gas produced for export", "={g1_cost}", "MUSD/PJ", "[A] same as current domestic supply", True)
    b.note("Export gas is sold at the export value on the Gas sheet and counts against the gas ceiling there, so exports and home use compete for the same gas.")
    b.head("Gas export limits", years=True)
    b.put("gasx_vol", "Most gas that can be exported", ["={exp_pj}"] + ["={exp_pj}*{lng_new}/{lng_now}"] * 9, "PJ/yr", "2025 exports [S2]; from 2030 scaled by NLNG capacity, at the same utilisation")
    b.put("gasx_floor", "Least gas that must be exported (contracts)", ["={exp_pj}"] * 5 + [0.001] * 5, "PJ/yr", "[A] the 2025 volume is under contract to 2045; after that the model chooses (0.001 stands for none)", True)
    b.head("Oil product exports: price above crude")
    b.put("hfo_gj_bbl", "Energy in a barrel of fuel oil", 6.36, "GJ/bbl", "[A] typical", True)
    PRD = (("pet", "Petrol", 12, "={pet_l}*0.158987"), ("dsl", "Diesel", 18, "={dsl_l}*0.158987"), ("jet", "Jet fuel and kerosene", 18, "={jet_l}*0.158987"), ("hfo", "Fuel oil and other", -10, "={hfo_gj_bbl}"))
    for k, lab, spread, gj in PRD:
        b.put("sp_" + k, f"{lab}: price above crude", spread, "USD/bbl", "[A] typical refining spread; to replace with market data", True)
        b.put("gj_" + k, f"{lab}: energy in a barrel", gj, "GJ/bbl", "")
    b.put("freight", "Cost of shipping a barrel of product to or from Nigeria", 4.0, "USD/bbl", "[A] an imported barrel costs this much more than an exported one earns", True)
    b.head("Oil products: value at the border", years=True)
    for k, lab, spread, gj in PRD:
        b.put("x_" + k, f"{lab}: export value", "=({crude_usd}+{sp_" + k + "})/{gj_" + k + "}", "MUSD/PJ", "")
    for k, lab, spread, gj in PRD:
        b.put("i_" + k, f"{lab}: import cost", "=({crude_usd}+{sp_" + k + "}+{freight})/{gj_" + k + "}", "MUSD/PJ", "Export value plus shipping")
    b.note("Petrol and diesel reach users through a distribution step whose cost is the 2025 pump price less the 2025 import cost, so users still pay the pump price (see build_workbooks.py).")
    b.note("Not included: electricity exports to neighbouring countries, and LPG and condensate exports.")
    # ---------------------------------------------------------------- coal
    b.tab("Coal", "Coal production path")
    b.put("coal_res", "Proven reserve", 379, "million short tons", "[S17]")
    b.put("coal_res_mt", "Proven reserve", "={coal_res}*0.907185", "Mt", "")
    b.put("coal_frac", "Share of the reserve that may be used by 2070", 0.5, "", "[A]", fmt="0%")
    b.put("coal_gj", "Energy content", 22.0, "GJ/t", "[A] sub-bituminous", True)
    b.head("Production ceiling", years=True)
    b.put("coal_mt", "Coal production ceiling", [1.3, 2, 3, 3.5, 4, 4, 4, 4, 4, 4], "Mt/yr", "[S17] 2025 level; [A] shape of the path", True)
    b.put("coal_pj", "Coal production ceiling", "={coal_mt}*{coal_gj}", "PJ/yr", "")
    b.head("Check")
    b.put("coal_cum", "Cumulative production 2025 to 2070 (each value x 5 years)", "=SUM(" + "$C${r}:$L${r}".replace("{r}", str(b.reg["coal_mt"][1])) + ")*5", "Mt", "")
    b.put("coal_ok", "Allowed", "={coal_res_mt}*{coal_frac}", "Mt", "Cumulative production must not exceed this")
    # ---------------------------------------------------------------- carbon removal, CO2 storage, hydrogen, crop residues (added December 18, 2026)
    b.tab("Removal and Hydrogen", "Direct air capture (DAC), bioenergy with carbon capture (BECCS), CO2 transport and storage, hydrogen, crop residues")
    b.note("Replaces the removal backstop (a cost of USD 300 a tonne and no energy use, both assumed). Each value below is published; derived values are formulas.")
    b.head("Common values")
    b.put("cpi19", "US consumer price index (CPI-U), annual average 2019", 255.657, "index", "[S43]")
    b.put("cpi24", "US consumer price index (CPI-U), annual average 2024", 313.689, "index", "[S43]")
    b.put("cpi_r", "Prices of 2024 over prices of 2019", "={cpi24}/{cpi19}", "", "", fmt="0.000")
    b.put("ts19", "CO2 transport and storage, Africa (tier 3: pipeline, base case 3.2 Mt/yr over 100 miles)", 25.86, "USD2019/t", "[S36] Table 7")
    b.put("ts", "CO2 transport and storage, in the model's money", "={ts19}*{cpi_r}/1000", "MUSD24/kt", "Charged on every tonne stored (gas CCS, gas reforming with capture, BECCS, DAC)")
    b.put("st_res", "Prospective CO2 storage resource in Nigeria, mid case", 10700, "Gt", "[S37]: far above any amount the model can store, so no storage ceiling is set")
    b.put("bio_co2", "CO2 in agricultural residues (other primary solid biomass)", 100, "kt/PJ", "[S42] default CO2 emission factor 100,000 kg/TJ")
    b.head("Direct air capture: two routes, as represented in TIAM-Grantham and WITCH [S33]")
    b.put("dac1_el", "High-temperature liquid solvent (DAC1): electricity", 1.8, "GJ/tCO2", "[S33] Table 2, high case")
    b.put("dac1_heat", "DAC1: heat, from natural gas burnt in the calciner", 8.1, "GJ/tCO2", "[S33] Table 2, high case; Methods: the CO2 from this gas is captured, 95%")
    b.put("dac1_gcap", "DAC1: share of the gas CO2 captured", 0.95, "", "[S33] Methods")
    b.put("dac1_c0", "DAC1: cost before energy (capital, labour, maintenance), first plants", 300, "USD/tCO2", "[S33] Table 2, high case; cost year not stated, taken as 2019 (publication) [A]")
    b.put("dac1_floor", "DAC1: lowest cost reached", 100, "USD/tCO2", "[S33] Table 2, floor")
    b.put("dac2_el", "Low-temperature solid sorbent (DAC2): electricity", 1.1, "GJ/tCO2", "[S33] Table 2, high case")
    b.put("dac2_heat", "DAC2: heat at about 100 C", 7.2, "GJ/tCO2", "[S33] Table 2, high case")
    b.put("dac2_cop", "DAC2: heat pump coefficient of performance (heat made from electricity)", 2.0, "", "[S34] air-source heat pump, 85 C temperature rise (S33 assumes waste heat, which the model does not track)")
    b.put("dac2_c0", "DAC2: cost before energy, first plants", 350, "USD/tCO2", "[S33] Table 2, high case; cost year taken as 2019 [A]")
    b.put("dac2_floor", "DAC2: lowest cost reached", 50, "USD/tCO2", "[S33] Table 2, floor")
    b.put("dac_learn", "Yearly fall in cost before energy (exogenous learning, from 2020)", 0.06, "", "[S33] TIAM-Grantham implementation", fmt="0%")
    b.put("dac_first", "First plant: capacity", 1000, "kt/yr", "[S33] reference plant size, 1 Mt a year")
    b.put("dac_start", "First year a plant can run in Nigeria", 2035, "", "First year for carbon capture in Dioha et al. (2026), Table 1 (Power_Analysis.xlsx, ST_CCS)")
    b.put("dac_grow", "Most growth of DAC capacity a year", 0.20, "", "[S33] base case, both models", fmt="0%")
    b.head("Direct air capture: values for the model", years=True)
    b.put("yr", "Model year", Y, "", "")
    b.put("dac1_in", "DAC1: energy in", "={dac1_el}+{dac1_heat}", "GJ/tCO2", "")
    b.put("dac1_eff", "DAC1: CO2 removed per PJ of energy in", "=1000/{dac1_in}", "kt/PJ", "")
    b.put("dac1_shel", "DAC1: electricity share of energy in", "={dac1_el}/{dac1_in}", "", "the rest is gas")
    b.put("dac1_capt", "DAC1: gas CO2 captured per tonne removed from the air", "={dac1_heat}/1000*{ef_gas}*{dac1_gcap}", "kt/kt", "the gas CO2 is counted where the gas is delivered; this much is taken back")
    b.put("dac1_stored", "DAC1: CO2 stored per tonne removed from the air", "=1+{dac1_capt}", "kt/kt", "")
    b.put("dac1_cost", "DAC1: cost before energy", "=MAX({dac1_floor},{dac1_c0}*(1-{dac_learn})^({yr}-2020))", "USD2019/t", "")
    b.put("dac1_vom", "DAC1: cost per tonne removed, with transport and storage", "={dac1_cost}*{cpi_r}/1000+{dac1_stored}*{ts}", "MUSD24/kt", "")
    b.put("dac2_in", "DAC2: electricity in (heat by heat pump)", "={dac2_el}+{dac2_heat}/{dac2_cop}", "GJ/tCO2", "")
    b.put("dac2_eff", "DAC2: CO2 removed per PJ of electricity", "=1000/{dac2_in}", "kt/PJ", "")
    b.put("dac2_cost", "DAC2: cost before energy", "=MAX({dac2_floor},{dac2_c0}*(1-{dac_learn})^({yr}-2020))", "USD2019/t", "")
    b.put("dac2_vom", "DAC2: cost per tonne removed, with transport and storage", "={dac2_cost}*{cpi_r}/1000+{ts}", "MUSD24/kt", "")
    b.put("dac_cap", "Most DAC removal (both routes together)", "=IF({yr}<{dac_start},0,{dac_first}*(1+{dac_grow})^({yr}-{dac_start}))", "kt/yr", "first plant, then 20% growth a year")
    b.head("BECCS: biomass power with 90% capture, as a change from the model's biomass plant (EBIOSTM01) [S35]")
    b.put("bec_eff0", "Net efficiency without capture (49% biomass, case PN3)", 38.3, "% HHV", "[S35] Exhibit ES-2")
    b.put("bec_eff1", "Net efficiency with 90% capture (case PA3)", 29.2, "% HHV", "[S35] Exhibit ES-2")
    b.put("bec_toc0", "Total overnight cost without capture (PN3)", 2837, "USD2018/kW", "[S35] Exhibit ES-2")
    b.put("bec_toc1", "Total overnight cost with capture (PA3)", 5130, "USD2018/kW", "[S35] Exhibit ES-2")
    b.put("bec_var0", "Variable cost without capture (PN3)", 7.7, "USD/MWh", "[S35] Exhibit ES-2 (levelised)")
    b.put("bec_var1", "Variable cost with capture (PA3)", 14.6, "USD/MWh", "[S35] Exhibit ES-2 (levelised)")
    b.put("bec_capt", "Share of the biomass CO2 captured", 0.90, "", "[S35]")
    b.put("bec_effr", "Efficiency with capture / without", "={bec_eff1}/{bec_eff0}", "", "applied to EBIOSTM01's efficiency")
    b.put("bec_invr", "Investment with capture / without", "={bec_toc1}/{bec_toc0}", "", "applied to EBIOSTM01's investment and fixed costs (fixed costs scaled with investment [A])")
    b.put("bec_vomr", "Variable cost with capture / without", "={bec_var1}/{bec_var0}", "", "applied to EBIOSTM01's variable cost; CO2 transport and storage added on top")
    b.head("Gas reforming with capture and electrolysis [S38], [S39]", years=True)
    b.put("kw_pja", "Capacity of 1 PJ a year of hydrogen", "=1000000/31.536", "kW", "")
    b.put("elz_capex", "Electrolyser investment, global average", [2210, 1655, "=({elz_capex:1}+{elz_capex:3})/2"] + [960] * 7, "USD/kWe",
          "[S38] 2025: middle of 1,920-2,500; 2030: middle of 1,440-1,870 (Stated Policies). From 2040: [S39] the IEA's 2030 value under net-zero deployment, reached ten years later [A]; 2035 halfway")
    b.put("elz_eff", "Electrolyser efficiency (LHV)", [0.63, 0.64, "=({elz_eff:1}+{elz_eff:3})/2"] + [0.69] * 7, "", "[S38] 2025, 2030; [S39] from 2040; 2035 halfway")
    b.put("elz_inv", "Electrolyser investment per PJ a year of hydrogen", "={elz_capex}/{elz_eff}*{kw_pja}/1000000", "MUSD per PJ/yr", "IEA dollars taken as of 2024 (cost year not stated) [A]")
    b.put("elz_fom", "Electrolyser fixed costs", "=0.03*{elz_inv}", "MUSD per PJ/yr a year", "[S38] 3% of investment a year")
    b.put("smr_inv", "Gas reforming with capture: investment per PJ a year", "=1420*{kw_pja}/1000000", "MUSD per PJ/yr", "[S38] USD 1,420/kW of hydrogen, 2025 and 2030")
    b.put("smr_fom", "Gas reforming with capture: fixed costs", "=0.04*{smr_inv}", "MUSD per PJ/yr a year", "[S38] 4% of investment a year")
    b.put("smr_eff", "Gas reforming with capture: efficiency (LHV)", 0.69, "", "[S38]")
    b.put("smr_capt", "Gas reforming with capture: share of CO2 captured", 0.95, "", "[S38]")
    b.put("smr_af", "Gas reforming with capture: availability", 0.95, "", "[S38]")
    b.put("smr_co2s", "Gas reforming with capture: CO2 stored per PJ of hydrogen", "={smr_capt}*{ef_gas}/{smr_eff}", "kt/PJ", "")
    b.put("smr_vom", "Gas reforming with capture: transport and storage of that CO2", "={smr_co2s}*{ts}", "MUSD/PJ", "")
    b.head("Crop residues for energy", years=True)
    b.put("res_tech", "Technical potential of crop residues (sum of the six regions)", 1194.74, "PJ/yr", "[S40] (crop production 2019); [S41] gives about 1,090 PJ for agricultural residues")
    b.put("res_econ", "Economic potential of crop residues (sum of the six regions)", 330.48, "PJ/yr", "[S40]: technical potential within the economic collection radius")
    b.put("res_shape", "Share of the economic potential that can be collected", [None, 0.109, 0.218, 0.364, 0.545, 0.727, 0.873, 1, 1, 1], "", "[A] build-up of collection, the shape of the earlier path", True)
    b.put("res_lim", "Crop residues available for energy", ["=10"] + ["={res_shape}*{res_econ}"] * 9, "PJ/yr", "2025: today's small use (as before)")
    b.head("Biogas from crop residues (digesters; added 21 December 2026)")
    b.put("ch4_y", "Methane yield of Nigerian maize stalk, maize cob and rice straw, mean", "=(222.39+298.39+211.3)/3", "m3 CH4 per t organic dry matter", "[S50] laboratory batch tests")
    b.put("ch4_sh", "Methane in the biogas, mean", "=(0.619+0.58+0.651)/3", "", "[S50]", fmt="0.0%")
    b.put("ch4_lhv", "Lower heating value of methane", 35.8, "MJ/m3", "Physical property (0 degrees C, 1 atm)")
    b.put("res_lhv", "Lower heating value of crop residues", 16, "GJ per dry t", "[S51]")
    b.put("dig_eff", "Digesters: biogas energy per unit of residue energy", "={ch4_y}*{ch4_lhv}/1000/{res_lhv}", "", "[A] organic dry matter taken as dry matter and laboratory yields as achieved: an upper estimate", fmt="0.0%")
    b.put("bg_lhv", "Lower heating value of the biogas", "={ch4_sh}*{ch4_lhv}", "MJ/m3", "")
    b.put("dig_usd", "Household digester of 6 m3: cost", 470, "USD (2011)", "[S52]")
    b.put("dig_m3d", "Household digester of 6 m3: biogas", "=(1.6+2.4)/2", "m3/day", "[S52] middle of 1.6 to 2.4")
    b.put("dig_gj", "Household digester of 6 m3: biogas energy", "={dig_m3d}*{bg_lhv}*365/1000", "GJ/yr", "")
    b.put("cpi11", "US consumer price index (CPI-U), annual average 2011", 224.939, "index", "[S43]")
    b.put("dig_inv", "Digesters: investment per PJ a year of biogas", "={dig_usd}/{dig_gj}*{cpi24}/{cpi11}", "MUSD per PJ/yr", "")
    b.put("dig_life", "Digesters: life", 20, "years", "[A]", True)
    # ---------------------------------------------------------------- model inputs
    b.inputs([("GAS1_VOL", "g1_vol", "PJ/yr", "Gas step 1 volume"), ("GAS1_COST", "g1_cost", "MUSD/PJ", ""), ("GAS2_VOL", "g2_vol", "PJ/yr", ""), ("GAS2_COST", "g2_cost", "MUSD/PJ", ""),
              ("GAS3_COST", "g3_cost", "MUSD/PJ", ""), ("GAS_MARGIN", "gmargin", "MUSD/PJ", ""), ("GAS_PROD_PJ", "prod_pj", "PJ/yr", ""),
              ("LPG_R", "lpg_r", "", "LPG recovered per PJ of gas processed"), ("LPG_R2", "lpg_r2", "", "most LPG recovered per PJ of gas, with deeper recovery"), ("LPG2_INV", "lpg2_inv", "MUSD per PJ/yr", ""), ("LPG2_FOM", "lpg2_fom", "MUSD per PJ/yr a year", ""), ("LPG2_LIFE", "lpg2_life", "years", ""), ("LPG_MARGIN", "lpg_margin", "MUSD/PJ", ""), ("LPG_IMP_COST", "lpg_imp_cost", "MUSD/PJ", ""), ("LPG_USE_2025", "lpg25_tot_pj", "PJ/yr", "LPG used, 2025"), ("LPG_LOCAL_2025", "lpg25_loc_pj", "PJ/yr", "local LPG supply, 2025"), ("GAS_SOLD_2025", "gas_sold", "PJ/yr", ""),
              ("REF_CAP", "dan_cap", "PJ/yr", "Dangote, products"), ("REF_EFF", "ref_eff", "", ""), ("REF_AF", "ref_af", "", ""), ("REF_VOM", "ref_vom", "MUSD/PJ", ""),
              ("REF_INV", "ref_inv", "MUSD per PJ/yr", ""), ("REF_START", "ref_start", "", ""),
              ("REF_S_OILGEN", "s_pet", "", "Ceilings on output shares"), ("REF_S_OILDSL", "s_dsl", "", ""), ("REF_S_OILJET", "s_jet", "", ""), ("REF_S_OILKER", "s_ker", "", ""), ("REF_S_OILLPG", "s_lpg", "", ""), ("REF_S_OILHFO", "s_oth", "", ""),
              ("REF2_CAP", "oth_cap", "PJ/yr", "State (operating share) and modular refineries"), ("REF_2025_BPD", "ref25_bpd", "bbl/day", "crude refined in 2025"), ("REF2_EFF", "mod_eff", "", ""),
              ("REF2_S_OILDSL", "mod_dsl", "", ""), ("REF2_S_OILKER", "mod_jet", "", ""), ("REF2_S_OILHFO", "mod_oth", "", ""),
              ("CRUDE_COST", "crude_cost", "MUSD/PJ", ""), ("FLARE_CO2", "fl_co2", "kt/PJ", ""), ("CH4_CRUDE", "ch4_crude", "kt/PJ", ""), ("CH4_GAS", "ch4_gas", "kt/PJ", ""),
              ("CH4_CUT", "ch4_cut", "", ""), ("FLARE_ABATE_COST", "fl_abate_cost", "MUSD/PJ", ""), ("FLR_GAS", "flr_gas", "PJ/PJ", "gas flared per PJ of crude"), ("FLR_CAP_PJ", "ngfcp_pj", "PJ/yr", "flare gas captured, NGFCP"),
              ("FLR_LPG_SH", "flr_lpg_sh", "", ""), ("FLR_INV", "flr_inv", "MUSD per PJ/yr", ""), ("FLR_FOM", "flr_fom", "MUSD per PJ/yr a year", ""), ("FLR_LIFE", "flr_life", "years", ""), ("FLR_CO2", "flr_co2", "kt/PJ", ""), ("CH4_ABATE_COST", "ch4_abate_cost", "MUSD/PJ", ""),
              ("WOOD_CHAIN_EFF", "wood_chain", "", "Delivered firewood and charcoal per unit of wood harvested"), ("KILN_EFF", "kiln_eff", "", "Charcoal out per unit of wood in"), ("WOOD_SHARE", "wood_share", "", "Firewood share of delivered biomass"), ("WOOD_COST", "wood_cost", "MUSD/PJ", ""), ("WOOD_ROOM", "wood_room", "", ""),
              ("NEU_BITUMEN_PJ", "bit_pj", "PJ/yr", ""), ("NEU_LUBES_PJ", "lub_pj", "PJ/yr", ""), ("NEU_COST", "neu_cost", "MUSD/PJ", ""), ("MSW_LIMIT", "msw_pj", "PJ/yr", ""), ("MSW_COST", "msw_cost", "MUSD/PJ", ""), ("MSW_CO2", "msw_co2", "kt/PJ", ""),
              ("ETH_COST", "eth_cost", "MUSD/PJ", ""), ("BDL_COST", "bdl_cost", "MUSD/PJ", ""), ("BLEND_REF", "blend_ref", "", ""), ("BLEND_NZ", "blend_nz", "", ""),
              ("CRUDE_PROD_COST", "crude_prod_cost", "MUSD/PJ", ""), ("CRUDE_IMP_COST", "crude_imp_cost", "MUSD/PJ", ""), ("CRUDE_LIMIT", "crude_limit", "PJ/yr", ""),
              ("CRUDE_OLD_LIMIT", "crude_old", "PJ/yr", "fields producing today"), ("CRUDE_NEW_LIMIT", "crude_new", "PJ/yr", "new developments"), ("CRUDE_NEW_COST", "crude_new_cost", "MUSD/PJ", ""), ("CRUDE_DELTA", "crude_delta", "MUSD/PJ", "change in crude value since 2025"),
              ("GAS_CAP", "gas_cap", "PJ/yr", "most gas that can be sold"), ("GAS4_COST", "g4_cost", "MUSD/PJ", "further gas projects"), ("GASX_FLOOR", "gasx_floor", "PJ/yr", ""), ("LNG_IMP_COST", "lng_imp", "MUSD/PJ", ""), ("OIL_RP", "oil_rp", "years", "check"), ("GAS_RP", "gas_rp", "years", "check"), ("GASX_COST", "gasx_cost", "MUSD/PJ", ""), ("GASX_VOL", "gasx_vol", "PJ/yr", ""),
              ("I_OILGEN", "i_pet", "MUSD/PJ", "import costs"), ("I_OILDSL", "i_dsl", "MUSD/PJ", ""), ("I_OILJET", "i_jet", "MUSD/PJ", ""), ("I_OILHFO", "i_hfo", "MUSD/PJ", ""),
              ("X_OILGEN", "x_pet", "MUSD/PJ", "export values"), ("X_OILDSL", "x_dsl", "MUSD/PJ", ""), ("X_OILJET", "x_jet", "MUSD/PJ", ""), ("X_OILHFO", "x_hfo", "MUSD/PJ", ""),
              ("COAL_LIMIT", "coal_pj", "PJ/yr", ""), ("COAL_CUM_MT", "coal_cum", "Mt", "check"), ("COAL_ALLOWED_MT", "coal_ok", "Mt", "check"),
              ("TS_COST", "ts", "MUSD24/kt", "CO2 transport and storage"), ("BIO_CO2", "bio_co2", "kt/PJ", "CO2 in crop residues"),
              ("DAC1_EFF", "dac1_eff", "kt/PJ", "high-temperature DAC"), ("DAC1_SHEL", "dac1_shel", "", ""), ("DAC1_CAPT", "dac1_capt", "kt/kt", ""), ("DAC1_STORED", "dac1_stored", "kt/kt", ""), ("DAC1_VOM", "dac1_vom", "MUSD24/kt", ""),
              ("DAC2_EFF", "dac2_eff", "kt/PJ", "low-temperature DAC"), ("DAC2_VOM", "dac2_vom", "MUSD24/kt", ""), ("DAC_CAP", "dac_cap", "kt/yr", "most DAC removal"), ("DAC_START", "dac_start", "", ""),
              ("BEC_EFFR", "bec_effr", "", "BECCS ratios to EBIOSTM01"), ("BEC_INVR", "bec_invr", "", ""), ("BEC_VOMR", "bec_vomr", "", ""), ("BEC_CAPT", "bec_capt", "", ""),
              ("ELZ_INV", "elz_inv", "MUSD per PJ/yr", "electrolyser"), ("ELZ_FOM", "elz_fom", "MUSD per PJ/yr a year", ""), ("ELZ_EFF", "elz_eff", "", ""),
              ("SMR_INV", "smr_inv", "MUSD per PJ/yr", "gas reforming with capture"), ("SMR_FOM", "smr_fom", "MUSD per PJ/yr a year", ""), ("SMR_EFF", "smr_eff", "", ""), ("SMR_AF", "smr_af", "", ""),
              ("SMR_CO2S", "smr_co2s", "kt/PJ", ""), ("SMR_VOM", "smr_vom", "MUSD/PJ", ""), ("RESIDUE_LIMIT", "res_lim", "PJ/yr", "crop residues available"),
              ("DIG_EFF", "dig_eff", "", "biogas per unit of residue energy"), ("DIG_INV", "dig_inv", "MUSD per PJ/yr", ""), ("DIG_LIFE", "dig_life", "years", "")])
    b.refs(R)
    b.save(os.path.join(out, "Supply_Analysis.xlsx"))


# ====================================================================================================== power
PLANTS = [  # name, type, installed MW, availability % in Q1, Q2, Q3, Q4 of 2025 (NERC)
    ("Kainji_1", "HYD", 760, 66.00, 62.32, 55.69, 75.36), ("Jebba_1", "HYD", 578, 77.36, 74.95, 83.75, 93.15), ("Shiroro_1", "HYD", 600, 55.48, 57.69, 66.33, 63.76),
    ("Zungeru_1", "HYD", 700, 49.39, 64.74, 98.03, 100.00), ("Dadin-Kowa_1", "HYD", 40, 40.90, 43.73, 85.05, 83.74),
    ("Egbin_1", "STM", 1320, 46.05, 53.73, 50.87, 47.81), ("Sapele Steam_1", "STM", 720, 5.50, 4.34, 2.66, 2.88),
    ("Okpai_1", "CCG", 480, 58.90, 52.17, 68.12, 57.72), ("Afam_2", "CCG", 650, 37.94, 34.43, 30.92, 20.88), ("Olorunsogo_2", "CCG", 750, 4.99, 6.26, 7.43, 8.53), ("Alaoji_1", "CCG", 500, 0.00, 0.00, 0.00, 0.00),
    ("Ikeja_1", "OCG", 110, 99.18, 99.34, 99.24, 100.00), ("Ihovbor_2", "OCG", 461, 96.82, 97.38, 78.16, 95.81), ("Geregu_1", "OCG", 435, 31.73, 66.36, 53.57, 51.78),
    ("Geregu_2", "OCG", 435, 52.25, 50.75, 42.34, 24.45), ("Delta_1", "OCG", 900, 54.42, 48.98, 53.49, 48.42), ("Igbafo_1", "OCG", 45, 44.95, 44.92, 44.16, 42.75),
    ("Omotosho_1", "OCG", 335, 49.57, 43.38, 36.94, 26.84), ("Olorunsogo_1", "OCG", 335, 48.30, 41.17, 33.15, 26.77), ("Odukpani_1", "OCG", 625, 55.50, 35.72, 31.74, 22.78),
    ("Sapele_2", "OCG", 500, 19.58, 21.09, 14.82, 19.98), ("Ibom power_1", "OCG", 190, 12.35, 15.19, 4.85, 2.16), ("Rivers_1", "OCG", 180, 29.37, 14.76, 9.84, 30.49),
    ("Omoku_1", "OCG", 150, 25.90, 14.32, 24.67, 22.51), ("Ihovbor_1", "OCG", 500, 10.26, 13.43, 10.27, 6.89), ("Omotosho_2", "OCG", 500, 12.17, 11.98, 13.41, 8.22),
    ("Afam_1", "OCG", 726, 10.12, 8.25, 6.36, 15.24), ("Trans Amadi_1", "OCG", 100, 4.75, 5.93, 6.62, 5.41)]
TYPES = [("HYD", "Hydro"), ("STM", "Gas-fired steam"), ("OCG", "Open-cycle gas turbine"), ("CCG", "Combined-cycle gas turbine")]
NEWTECH = [  # model name, description, source cost $/kW, dollar year, fixed O&M $/kW-yr, variable O&M $/MWh, heat rate Btu/kWh, ref, old-model cost path used for the shape
    ("EGASCCG01", "Combined-cycle gas turbine (2x2x1, H class)", 868, 2023, 12.12, 3.41, 6266, "P3", "PPCCCGT"),
    ("EGASOCG01", "Open-cycle gas turbine (H class)", 836, 2023, 6.87, 1.24, 9142, "P3", "PPCSCGT"),
    ("EGASCCS01", "Combined cycle with 95% carbon capture", 2365, 2023, 24.78, 5.05, 7239, "P3", "PPCCCGTCCS"),
    ("ECOAHRD01", "Ultra-supercritical coal", 4103, 2023, 61.60, 6.40, 8638, "P3", "PPCOAL"),
    ("ENUCLWR01", "Nuclear (2 x AP1000)", 7861, 2023, 156.20, 2.52, 10608, "P3", "PPRNUCL"),
    ("EHYDLRG01", "Large hydro", 2267, 2024, None, None, None, "P4", "PPCLHYD"),
    ("ESOLUPV01", "Utility-scale solar PV", 691, 2024, None, None, None, "P4", "PPRSOLPV"),
    ("EWINONS01", "Onshore wind", 1041, 2024, None, None, None, "P4", "PPRWNDD"),
    ("ESOLCSP01", "Concentrated solar power", 3677, 2024, None, None, None, "P4", "PPRCSPP"),
    ("EBIOSTM01", "Biomass power plant", 3242, 2024, None, None, None, "P4", "PPRBIO")]
PEAK = [  # process, share of capacity counted at the evening peak, note
    ("EHYDLRG00,EHYDLRG01,EHYDSML01", "=hyd", "Hydro: wet-season output per GW (the lower season)"),
    ("EGASSTM00", "=STM", "Existing steam plants: their 2025 availability"), ("EGASOCG00", "=OCG", "Existing open-cycle plants: their 2025 availability"),
    ("EGASCCG00", "=CCG", "Existing combined-cycle plants: their 2025 availability"),
    ("EGASCCG01,EGASOCG01,EGASCCS01,ECOAHRD01,ENUCLWR01,EH2NGT01", 0.85, "New thermal and nuclear plants: their annual availability"),
    ("EBIOSTM01", 0.50, "Biomass plants: their annual availability"), ("ESOLCSP01", 0.30, "[A] some thermal storage"),
    ("ESOLUPV01", 0.0, "The peak is at 19:00 to 21:00, after sunset"), ("EWINONS01", 0.10, "[A]"), ("EBATGRD01", 0.50, "[A] four-hour batteries")]


def power(oldtabs, out):
    R = {
     "P1": "NERC Quarterly Report, 2025 Q2 (nerc.gov.ng): plant availability factors Q1 and Q2; generation 10,304.47 and 9,830.31 GWh; hydro 3,081.88 and 2,967.28 GWh; transmission loss factor 9.00% and 8.58%; energy received by DisCos 8,169.00 and 7,824.43 GWh, billed 6,631.92 and 6,449.82 GWh",
     "P2": "NERC Quarterly Report, 2025 Q4 (nerc.gov.ng): installed capacity of the 28 grid plants (13,625 MW); availability factors Q3 and Q4; generation 9,227.57 and 9,831.58 GWh; hydro 2,992.76 and 3,766.41 GWh; transmission loss factor 7.19% and 7.27%; DisCos received 7,348.95 and 7,991.22 GWh, billed 6,158.54 and 6,614.57 GWh",
     "P3": "US EIA / Sargent & Lundy, Capital Cost and Performance Characteristics for Utility-Scale Electric Power Generating Technologies (January 2024), Table 1-2; 2023 US dollars; heat rates on a higher-heating-value basis",
     "P4": "IRENA (2025), Renewable Power Generation Costs in 2024, Table S1: global weighted-average total installed cost, 2024 US dollars; battery storage USD 192 per kWh",
     "P5": "US Bureau of Labor Statistics, CPI-U annual average: 304.702 in 2023, 313.689 in 2024",
     "P6": "Plant types: NERC counts steam, open-cycle and combined-cycle plants; Egbin and Sapele Steam are steam plants; Okpai, Afam VI (Afam_2), Olorunsogo II and Alaoji are treated as combined cycle",
     "P8": "Dioha M O, Edomah N and Odarno L 2026 Technology options and optimal pathways to a net-zero electricity system in Nigeria across different timelines, Prog. Energy 8 014001, https://doi.org/10.1088/2516-1083/ae2bd7. Supplementary Table S1: upper bounds on installed capacity (GW), 2020 to 2070, derived from the Energy Commission of Nigeria's Nigeria Energy Calculator 2050; footnote b: in the business-as-usual scenario off-grid solar PV meets no more than 20% of national electricity demand by 2070 (50% in the net-zero scenarios). Table 1: first year for new capacity",
     "P9": "Federal Ministry of Power (2025), Nigeria Integrated Resource Plan 2024 (NIRP 2024), power.gov.ng. Table 16 (p. 51): existing and committed projects - existing gas 21 plants 8,804 MW, existing hydro 4 plants 1,978 MW, committed hydro Zungeru 700 MW, committed solar PV 14 independent power producers 1,125 MW. Table 21 (p. 57): installed capacity in the plan's scenario, GW, 2025/2030/2035/2040/2045 - gas 8.8/9.1/17.0/20.5/18.5, hydro 2.7/4.8/10.4/12.1/20.6, solar PV 0.2/1.1/5.7/24.6/61.1, wind 0.9 in 2045",
     "P10": "Global Energy Monitor, Global Integrated Power Tracker, March 2026 release (globalenergymonitor.org/projects/global-integrated-power-tracker): Nigerian units of 100 MW or more not yet operating, with status (construction, proposed) and start year, read on 16 December 2026 from the listing at overwatts.com/country/ng/power_plant, which republishes the tracker",
     "P11": "Global Energy Monitor, Global Coal Plant Tracker, wiki page Enugu State power station (gem.wiki/Enugu_State_power_station): 660 MW, announced May 2026 by the Enugu State Government, planned start 2028",
     "P12": "Federal Republic of Nigeria (2025), National Energy Compact (Mission 300), Annex I Ongoing and committed projects (thedocs.worldbank.org): Nigeria Distributed Access through Renewable Energy Scale-up (World Bank P179687), 465 MW of mini-grids and stand-alone solar, closing 31 December 2028",
     "P7": "Old TIMES-Nigeria model (ANSWER database): cost paths 2025 to 2070, used here only for the shape of the decline over time",
     "A": "Assumption; to be replaced by a sourced value",
    }
    b = Book("TIMES-Nigeria: power analysis (existing grid plants, hydro seasons, new plant costs, peak reserve)",
             ["Bottom-up derivation of the grid power sector of TIMES-Nigeria, base year 2025, from the regulator's plant-level data and published technology costs.",
              "Off-grid generation (generators, captive plants, off-grid solar) is an estimate and is not rebuilt here."])
    ws = b.tab("Plants")
    hdr = ["Plant", "Type", "Installed MW", "Avail. Q1 %", "Avail. Q2 %", "Avail. Q3 %", "Avail. Q4 %", "Avail. 2025 %", "Available MW"]
    for j, h in enumerate(hdr):
        c = ws.cell(1, 1 + j, h); c.font = BOLD; c.fill = HEAD
    ws.cell(1, 13, "Source: [P1] quarters 1 and 2; [P2] installed capacity and quarters 3 and 4; [P6] plant types").font = BOLD
    for i, p in enumerate(PLANTS):
        r = 2 + i
        for j, v in enumerate(p):
            c = ws.cell(r, 1 + j, v); c.font = BLUE if j >= 1 else BLACK
        ws.cell(r, 8, f"=AVERAGE(D{r}:G{r})").font = BLACK; ws.cell(r, 9, f"=C{r}*H{r}/100").font = BLACK
        ws.cell(r, 8).number_format = "0.00"; ws.cell(r, 9).number_format = "#,##0"
    n1, n2 = 2, 1 + len(PLANTS); t = n2 + 1
    ws.cell(t, 1, "All plants").font = BOLD
    ws.cell(t, 3, f"=SUM(C{n1}:C{n2})").font = BOLD; ws.cell(t, 9, f"=SUM(I{n1}:I{n2})").font = BOLD; ws.cell(t, 8, f"=I{t}/C{t}*100").font = BOLD
    ws.cell(t, 8).number_format = "0.00"; ws.cell(t, 9).number_format = "#,##0"
    ws.column_dimensions["A"].width = 20; ws.column_dimensions["B"].width = 8
    b.tab("Fleet", "Existing grid plants by type, 2025")
    for k, lab in TYPES:
        b.put("cap_" + k, f"{lab}: installed capacity", f"=SUMIF(Plants!$B${n1}:$B${n2},\"{k}\",Plants!$C${n1}:$C${n2})/1000", "GW", "")
        ws2 = b.sheet; ws2.cell(b.row["Fleet"] - 1, 3).font = GREEN
        b.put("paf_" + k, f"{lab}: availability in 2025 (capacity-weighted)", f"=SUMIF(Plants!$B${n1}:$B${n2},\"{k}\",Plants!$I${n1}:$I${n2})/1000/" + "{cap_" + k + "}", "", "Average MW available over the four quarters / installed MW", fmt="0.0%")
        ws2.cell(b.row["Fleet"] - 1, 3).font = GREEN
    b.put("cap_all", "All grid plants", "={cap_HYD}+{cap_STM}+{cap_OCG}+{cap_CCG}", "GW", "Check: NERC reports 13.625 GW")
    b.head("Generation, losses and delivery in 2025 (quarters 1 to 4 in columns C to F)")
    b.put("gen_q", "Grid generation", [10304.47, 9830.31, 9227.57, 9831.58], "GWh", "[P1] [P2]", fmt="#,##0.00")
    b.put("hyd_q", "  of which hydro", [3081.88, 2967.28, 2992.76, 3766.41], "GWh", "[P1] [P2]", fmt="#,##0.00")
    b.put("tlf_q", "Transmission loss factor", [0.09, 0.0858, 0.0719, 0.0727], "", "[P1] [P2]", fmt="0.00%")
    b.put("rec_q", "Energy received by distribution companies", [8169.00, 7824.43, 7348.95, 7991.22], "GWh", "[P1] [P2]", fmt="#,##0.00")
    b.put("bil_q", "Energy billed by distribution companies", [6631.92, 6449.82, 6158.54, 6614.57], "GWh", "[P1] [P2]", fmt="#,##0.00")
    b.put("hrs_q", "Hours in the quarter", [2160, 2184, 2208, 2208], "h", "", fmt="0")
    g = b.reg["gen_q"][1]; h = b.reg["hyd_q"][1]; tl = b.reg["tlf_q"][1]; rc = b.reg["rec_q"][1]; bi = b.reg["bil_q"][1]; hr = b.reg["hrs_q"][1]
    b.reg["gen_q"] = ("Fleet", g, 1)      # the rows below read the four quarters by address, not as a year series
    b.head("Results")
    b.put("gen_pj", "Grid generation, 2025", f"=SUM(C{g}:F{g})*0.0036", "PJ", "")
    b.put("tlf", "Transmission loss factor, 2025 (weighted by generation)", f"=SUMPRODUCT(C{tl}:F{tl},C{g}:F{g})/SUM(C{g}:F{g})", "", "", fmt="0.00%")
    b.put("rec_pj", "Energy received by distribution companies, 2025", f"=SUM(C{rc}:F{rc})*0.0036", "PJ", "Below generation less transmission loss: the difference goes to export and directly connected customers")
    b.put("bil_pj", "Energy billed, 2025", f"=SUM(C{bi}:F{bi})*0.0036", "PJ", "")
    b.put("bil_eff", "Billed / received", "={bil_pj}/{rec_pj}", "", "The unbilled part is technical and commercial loss in distribution", fmt="0.0%")
    b.put("dist_eff", "Distribution efficiency used in the model (technical losses only)", 0.915, "", "[A] carried over from the old model. Electricity taken without billing is still used, so only technical loss is removed", True, "0.0%")
    b.put("hyd_dry", "Hydro output per GW, dry season (October to March: quarters 4 and 1)", f"=(C{h}+F{h})/(" + "{cap_HYD}" + f"*(C{hr}+F{hr}))", "", "Share of capacity. [A] the model's dry season D is October to March", fmt="0.0%")
    b.put("hyd_wet", "Hydro output per GW, wet season (April to September: quarters 2 and 3)", f"=(D{h}+E{h})/(" + "{cap_HYD}" + f"*(D{hr}+E{hr}))", "", "Reservoirs are lowest before the floods arrive, so output is lower", fmt="0.0%")
    b.put("hyd_year", "Hydro output per GW, year", f"=SUM(C{h}:F{h})/(" + "{cap_HYD}*8760)", "", "", fmt="0.0%")
    b.put("thermal_cf", "Thermal output per GW, year", f"=(SUM(C{g}:F{g})-SUM(C{h}:F{h}))/(({{cap_all}}-{{cap_HYD}})*8760)".replace("{{", "{").replace("}}", "}"), "", "Below availability: gas supply and grid limits", fmt="0.0%")
    b.head("Efficiency of existing thermal plants")
    b.put("eff_STM", "Gas-fired steam", 0.318, "", "Middle of 29.5 to 34.1% reported for Egbin (literature, as in the model)")
    b.put("eff_OCG", "Open-cycle gas turbine", 0.32, "", "Middle of 25 to 39% (literature, as in the model)")
    b.put("eff_CCG", "Combined-cycle gas turbine", 0.42, "", "Middle of 30 to 54% (literature, as in the model)")
    # ---------------------------------------------------------------- new technologies
    old = json.load(open(oldtabs))["ANCAP_COST"]
    b.tab("New Plants", "Costs of new plants")
    b.put("cpi23", "US consumer prices, 2023", 304.702, "index", "[P5]")
    b.put("cpi24", "US consumer prices, 2024", 313.689, "index", "[P5]")
    b.put("loc", "Cost in Nigeria relative to the source country", 1.0, "", "[A] no adjustment yet; plants in Nigeria may cost more", True, "0.00")
    b.put("btu_kwh", "Btu in a kWh", 3412.14, "Btu/kWh", "Definition")
    for name, desc, usd, yr, fom, vom, hrate, ref, oldk in NEWTECH:
        b.head(f"{name}: {desc}")
        b.put("usd_" + name, "Overnight cost in the source", usd, f"USD{yr}/kW", f"[{ref}]", fmt="#,##0")
        b.put("inv0_" + name, "Investment cost, 2025", "={usd_" + name + "}*" + ("{cpi24}/{cpi23}*" if yr == 2023 else "") + "{loc}", "MUSD24/GW", "", fmt="#,##0")
        if fom is not None:
            b.put("fomu_" + name, "Fixed operating cost in the source", fom, "USD2023/kW-yr", f"[{ref}]")
            b.put("fom_" + name, "Fixed operating cost", "={fomu_" + name + "}*{cpi24}/{cpi23}", "MUSD24/GW-yr", "")
            b.put("vomu_" + name, "Variable operating cost in the source", vom, "USD2023/MWh", f"[{ref}]")
            b.put("vom_" + name, "Variable operating cost", "={vomu_" + name + "}*{cpi24}/{cpi23}/3.6", "MUSD24/PJ", "")
            b.put("hr_" + name, "Heat rate", hrate, "Btu/kWh", f"[{ref}] higher heating value", fmt="#,##0")
            b.put("eff_" + name, "Efficiency", "={btu_kwh}/{hr_" + name + "}", "", "On a higher-heating-value basis (slightly conservative against fuel counted on a net basis)", fmt="0.0%")
    b.put("bat_usd", "Grid battery, installed cost", 192, "USD2024/kWh", "[P4]", fmt="#,##0")
    b.put("bat_hours", "Hours of storage", 4, "h", "", fmt="0")
    b.put("inv0_EBATGRD01", "Grid battery, investment cost, 2025", "={bat_usd}*{bat_hours}*{loc}", "MUSD24/GW", "", fmt="#,##0")
    b.head("Cost over time relative to 2025 (shape from the old model)", years=True)
    for name, desc, usd, yr, fom, vom, hrate, ref, oldk in NEWTECH + [("EBATGRD01", "Grid battery", 0, 0, None, None, None, "", "BAT4")]:
        p = [float(v) for v in old[oldk]]
        b.put("idx_" + name, desc, [round(v / p[0], 4) for v in p], "", "[P7]", True, "0.000")
    b.head("Investment cost path", years=True)
    for name, desc, *_ in NEWTECH + [("EBATGRD01", "Grid battery")]:
        b.put("inv_" + name, desc, "={inv0_" + name + "}*{idx_" + name + "}", "MUSD24/GW", "", fmt="#,##0")
    # ---------------------------------------------------------------- reserve
    b.tab("Peak Reserve", "Peak reserve requirement")
    b.put("rsv", "Firm capacity required above the evening peak load on the grid", 0.10, "", "[A] a common planning margin", True, "0%")
    b.put("rsv_year", "First year the requirement applies", 2035, "", "[A] the grid is short of capacity today, so the requirement cannot hold at once", True, "0")
    b.put("pk_hours", "Peak hours (in each of the six representative days)", "H19, H20", "", "The two hours with the highest demand in the load shape")
    b.head("Share of installed capacity counted as firm at the peak")
    for i, (procs, v, note) in enumerate(PEAK):
        val = {"=hyd": "={hyd_wet}", "=STM": "={paf_STM}", "=OCG": "={paf_OCG}", "=CCG": "={paf_CCG}"}.get(v, v)
        b.put(f"pk_{i}", procs, val, "", note, isinstance(v, float) and "[A]" in note, "0.0%")
    # ---------------------------------------------------------------- capacity limits from Dioha et al (2026)
    b.tab("Capacity Limits", "Most installed capacity by technology (Dioha, Edomah and Odarno 2026, Supplementary Table S1)")
    b.note("the reference case uses the upper bounds of this paper. The paper gives upper bounds only; lower bounds come from the Projects sheet (committed and announced projects), which take precedence where they exceed a limit here.")
    b.note("Each limit is on all installed capacity of the technology, existing plants included. In the model the limit on new plants is this value less the existing plants still standing.")
    b.head("Most installed capacity, GW [P8, Table S1]", years=True)
    S1 = (("CCGT", "Combined-cycle gas turbines", (10.1, 15.0, 19.8, 24.5, 28.4, 35.5, 42.7, 49.8, 56.9, 64.0)),
          ("SCGT", "Open-cycle gas turbines", (3.3,) * 10),
          ("CCS", "Combined-cycle gas turbines with carbon capture", (0.0, 0.0, 20.1, 40.1, 60.2, 80.2, 100.3, 120.3, 140.4, 160.4)),
          ("COAL", "Coal", (0.0, 0.8, 1.5, 2.3, 3.0, 3.8, 4.5, 5.3, 6.0, 6.8)),
          ("LHYD", "Large hydro", (3.3, 5.6, 8.0, 10.3, 12.7, 15.0, 15.0, 15.0, 15.0, 15.0)),
          ("SHYD", "Small hydro", (0.1, 1.2, 1.7, 2.1, 2.6, 3.5, 3.5, 3.5, 3.5, 3.5)),
          ("PVU", "Solar PV, utility", (0.5, 22.4, 44.3, 66.2, 88.1, 110.0, 131.9, 153.8, 175.7, 197.6)),
          ("CSP", "Concentrated solar power", (0.0, 8.0, 16.0, 24.0, 32.0, 40.0, 48.0, 56.0, 64.0, 72.0)),
          ("PVO", "Solar PV, off-grid", (1.0, 12.8, 24.6, 36.4, 48.2, 60.0, 71.8, 83.6, 95.4, 107.2)),
          ("WIND", "Onshore wind", (0.4, 3.3, 6.1, 9.0, 11.8, 14.7, 17.6, 20.4, 23.3, 26.1)),
          ("NUC", "Nuclear", (0.0, 0.0, 10.0, 20.0, 30.0, 40.0, 50.0, 60.0, 70.0, 80.0)),
          ("BIO", "Biomass", (0.4, 2.3, 4.2, 6.2, 8.1, 10.0, 11.9, 13.8, 15.8, 17.7)))
    for k, lab, v in S1:
        b.put("lim_" + k, lab, list(v), "GW", "[P8] Table S1" + ("; based on the ECN/IRENA renewable energy roadmap" if k == "CCGT" else ""))
    b.head("Off-grid solar in the business-as-usual case")
    b.put("offsol_share_paper", "Most of national electricity demand that off-grid solar PV may meet, as in the paper", 0.20, "", "[P8] Table S1, footnote b (by 2070; 50% in the net-zero scenarios)", fmt="0%")
    b.put("offsol_share", "The same, used in the reference and NDC cases", 0.28, "", "raised from the paper's 20% so that off-grid solar can take the generation given up by captive gas (cut from 20% to 12% of generation). Applied in every year", fmt="0%")
    b.put("pvo_scale", "Scale on the paper's off-grid solar capacity limits", "={offsol_share}/{offsol_share_paper}", "", "The capacity limits on off-grid solar (Table S1) are raised in the same proportion as the share", fmt="0.00")
    b.put("offsol_share_nz", "The same, net-zero scenarios", 0.50, "", "[P8] Table S1, footnote b", fmt="0%")
    b.head("First year for new capacity [P8, Table 1]")
    for k, lab, y in (("CCS", "Gas with carbon capture", 2035), ("COAL", "Coal", 2030), ("PVU", "Solar PV, utility", 2025), ("CSP", "Concentrated solar power", 2035), ("WIND", "Onshore wind", 2025), ("NUC", "Nuclear", 2035), ("BIO", "Biomass", 2025), ("BAT", "Battery storage, 4 hours", 2030)):
        b.put("st_" + k, lab, y, "", "[P8] Table 1. The model's first period for new plants is 2030, so 2025 start years take effect in 2030", fmt="0")
    b.head("What the paper's business-as-usual case built (for comparison, not used as limits)")
    b.note("Utility PV 29 GW in 2050; large hydro 12.5 GW from 2050; biomass 3.4 GW in 2050 and 15 GW in 2070; coal 3.8 GW in 2050 and 6.8 GW in 2070; nuclear 6.3 GW in 2050 and about 8 GW in 2070; combined-cycle gas 64 GW in 2070; batteries 0.7 GW in 2030 and 10.4 GW in 2070; off-grid PV 27 GW in 2050; oil generators gone by 2045 [P8, section 3.1.1 and 3.2].")
    # ---------------------------------------------------------------- committed and announced projects
    PRJ_DELAY = 0      # years added to the source's start year for projects not under construction (0 = the source's own dates)
    PRJ = [  # technology key, name, MW, status in the source, start year in the source (None = not given), reference
        ("CCGT", "Lekki Project power station", 1500, "proposed", 2026, "P10"), ("CCGT", "Kano power station", 1400, "proposed", None, "P10"),
        ("CCGT", "Abuja power station", 900, "construction", 2037, "P10"), ("CCGT", "Kaduna power station", 900, "proposed", 2034, "P10"),
        ("CCGT", "Calabar power station", 818, "proposed", 2029, "P10"), ("CCGT", "Agura power station", 720, "proposed", 2030, "P10"),
        ("CCGT", "Geregu II power station", 719, "proposed", 2027, "P10"), ("CCGT", "Delta IV 2 power station", 594, "proposed", None, "P10"),
        ("CCGT", "Alaoji power station (addition)", 572, "proposed", 2025, "P10"), ("CCGT", "Ibom power station", 500, "proposed", None, "P10"),
        ("CCGT", "Oghareki power station", 500, "proposed", 2032, "P10"), ("CCGT", "Proton Delta Sunrise power station", 500, "proposed", None, "P10"),
        ("CCGT", "Supertek power station", 500, "proposed", 2030, "P10"), ("CCGT", "Okija power station", 495, "proposed", 2026, "P10"),
        ("CCGT", "Sapele II power station", 453, "proposed", 2028, "P10"), ("CCGT", "Bresson power station", 450, "proposed", 2030, "P10"),
        ("CCGT", "Geregu I power station (addition)", 414, "proposed", 2029, "P10"), ("CCGT", "Azikel power station", 413, "proposed", 2030, "P10"),
        ("CCGT", "Egbema power station", 381, "construction", 2026, "P10"), ("CCGT", "ALSCON smelter power plant (restart project)", 360, "proposed", 2026, "P10"),
        ("CCGT", "Abuja power station (second entry)", 350, "proposed", None, "P10"), ("CCGT", "MBH power station", 300, "proposed", 2030, "P10"),
        ("CCGT", "Ihovbor power station (addition)", 254, "proposed", 2030, "P10"), ("CCGT", "Omotosho II power station (addition)", 254, "proposed", 2027, "P10"),
        ("CCGT", "Ikot Abasi power station", 250, "proposed", 2025, "P10"), ("CCGT", "Lafarge power station", 220, "proposed", 2025, "P10"),
        ("CCGT", "Hudson power station", 150, "proposed", 2030, "P10"), ("CCGT", "Delta III 2 power station", 143, "proposed", None, "P10"),
        ("CCGT", "Egbema power station (second entry)", 127, "proposed", 2030, "P10"), ("CCGT", "Gbarain gas power station (addition)", 115, "proposed", 2029, "P10"),
        ("LHYD", "Mambilla hydroelectric plant", 3000, "proposed", 2030, "P10"), ("LHYD", "Makurdi hydroelectric plant", 1600, "construction", 2032, "P10"),
        ("LHYD", "Lokoja hydroelectric plant", 750, "construction", 2033, "P10"), ("LHYD", "Oguma hydroelectric plant", 700, "proposed", None, "P10"),
        ("LHYD", "Grand Katsina Ala hydroelectric plant", 460, "proposed", None, "P10"), ("LHYD", "Onitsha hydroelectric plant", 441, "proposed", None, "P10"),
        ("LHYD", "Gurara II hydroelectric plant", 360, "proposed", None, "P10"), ("LHYD", "River Mada hydroelectric plant", 220, "proposed", None, "P10"),
        ("LHYD", "Tede hydroelectric plant", 220, "proposed", None, "P10"), ("LHYD", "Bawarku hydroelectric plant", 182, "proposed", None, "P10"),
        ("LHYD", "Mangu hydroelectric plant", 182, "construction", None, "P10"), ("LHYD", "Dasin Hausa hydroelectric plant", 138, "proposed", None, "P10"),
        ("LHYD", "Manya hydroelectric plant", 136, "proposed", None, "P10"),
        ("PVU", "Fourteen solar independent power producers (committed)", 1125, "committed", None, "P9"),
        ("PVU", "Sterling and Wilson solar farm", 960, "proposed", None, "P10"), ("PVU", "Lagos solar farm", 360, "proposed", 2027, "P10"),
        ("PVU", "Shiroro solar farm", 300, "proposed", None, "P10"), ("PVU", "Ashama solar farm", 200, "proposed", 2027, "P10"),
        ("PVU", "Tingo Foods solar farm", 110, "proposed", 2027, "P10"), ("PVU", "Kainji reservoir floating solar farm", 100, "proposed", None, "P10"),
        ("WIND", "Edo State wind farm", 175, "proposed", None, "P10"),
        ("COAL", "Enugu State power station", 660, "announced", 2028, "P11"), ("COAL", "Ugbabo power station", 600, "proposed", None, "P10"),
        ("COAL", "Resident Cement Gwana power station", 100, "proposed", None, "P10"),
        ("PVO", "Distributed Access through Renewable Energy Scale-up (mini-grids and stand-alone solar)", 465, "committed", 2028, "P12"),
    ]
    def _period(status, year):
        if status == "committed" and year is None: return 2030
        if year is None: return (2035 if status == "construction" else 2040)
        y = year + (0 if status in ("construction", "committed") else PRJ_DELAY)
        return next(m for m in Y[1:] if m >= y)
    b.tab("Projects", "Committed and announced power projects: the least the model must build")
    b.note("committed and announced projects take precedence, but nothing is forced in that is not needed. Projects under construction or committed are built; proposed and announced projects are built only when the model needs the capacity, and the limits of the Capacity Limits sheet are raised where needed to make room for them.")
    b.note("Each project is entered in the model period in which it starts: the source's start year, moved to the next model year (2030, 2035, ...). Start years already past become 2030.")
    b.note("[A] No start year in the source: 2035 if under construction, 2040 if proposed; committed projects without a year 2030. [A] Gas projects are entered as combined-cycle plants (the source does not give the cycle).")
    b.note("Existing hydro already includes Zungeru (700 MW), which [P9] lists as committed. [P10] lists no nuclear project in Nigeria, so none is forced. Projects under 100 MW are not in the listing used.")
    b.note("Hydro is the exception: no hydro project is forced, not even those under construction, so that no hydro capacity is built that would sit idle under the 18% ceiling on hydro generation.")
    b.put("prj_delay", "Years added to the start year of projects not under construction", PRJ_DELAY, "years", "0 = the source's own dates. Change PRJ_DELAY in build_supply_analyses.py and rebuild", fmt="0")
    TECHS = (("CCGT", "Gas-fired plants"), ("LHYD", "Large hydro"), ("PVU", "Utility solar PV"), ("WIND", "Onshore wind"), ("COAL", "Coal"), ("PVO", "Off-grid and mini-grid solar"))
    FORCED = ("construction", "committed")
    span = {}
    for k, lab in TECHS:
        b.head(lab + ": capacity starting in each model period, MW", years=True)
        grp = {True: [], False: []}
        for forced in (True, False):
            for t, name, mw, status, year, ref in [p for p in PRJ if p[0] == k and (p[3] in FORCED and k != "LHYD") == forced]:
                per = _period(status, year)
                grp[forced].append(b.put(None, name, [mw if yy == per else 0 for yy in Y], "MW", f"[{ref}] {status}" + ("" if forced else " (not forced)") + f"; start year in the source: {year if year else 'not given'}", fmt="#,##0"))
        span[k] = grp
    rng = lambda rows, j: f"SUM({L(3 + j)}{rows[0]}:{L(3 + j)}{rows[-1]})" if rows else "0"
    b.head("Least new capacity in each model period, GW: projects under construction or committed only", years=True)
    for k, lab in TECHS:
        b.put("prj_" + k, lab, [f"={rng(span[k][True], j)}/1000" for j in range(10)], "GW", "Sum of the projects above that are under construction or committed" + ("; shown for comparison only: the floor on utility solar (2 GW in 2030 rising 0.8 GW a year) is higher" if k == "PVU" else ""))
    b.head("All projects, proposed and announced included, GW in each model period", years=True)
    for k, lab in TECHS:
        b.put("prja_" + k, lab, [f"=({rng(span[k][True], j)}+{rng(span[k][False], j)})/1000" for j in range(10)], "GW", "Not forced: the model builds these only when the capacity is needed")
    b.head("All projects in total (running sum), GW", years=True)
    for k, lab in TECHS:
        b.put("prjc_" + k, lab, ["=" + "+".join("{prja_%s:%d}" % (k, i) for i in range(j + 1)) for j in range(10)], "GW", "Where this exceeds the Capacity Limits sheet the project total becomes the limit, so that every project can be built (projects take precedence)")
    b.head("Gas in electricity supply")
    b.note("gas supplies no more than 65% of all electricity generated in any year and no more than 60% by 2070 (grid and captive generation together). Captive gas plants at businesses come under the paper's ceiling on combined-cycle gas capacity, together with new grid plants.")
    b.head("Most of all electricity generated that gas may supply", years=True)
    b.put("gas_share", "Gas share ceiling", [0.65] * 9 + [0.60], "", "no more than 65% in any year and no more than 60% by 2070. Gas-fired capacity, grid and captive together, is also limited in every year by the Capacity Limits sheet [P8]", False, "0%")
    b.put("captive_share", "Captive gas plants at businesses: share ceiling", [0.12] * 10, "", "captive gas no more than 12% of all electricity generated in any year (11.2% in 2025; was 20%)", False, "0%")
    b.put("gridgas_share", "Grid gas plants: share ceiling", [round(0.55 - 0.15 * i / 9, 4) for i in range(10)], "", "grid gas no more than 55% of all electricity generated in 2025, falling in a straight line to 40% in 2070 (a ceiling, not a target; 49.3% in the model's 2025)", False, "0.0%")
    b.put("hydro_share", "Hydro: share ceiling", [1.0] + [0.18] * 9, "", "hydro no more than 18% in any year. [A] applied from 2030: recorded hydro output in 2025 is 24% of generation [P1, P2], so 2025 is left without a ceiling (100%)", False, "0%")
    b.put("gensetp_share", "Petrol generators (households): least share of all electricity generated", [0.0, 0.063, 0.031, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0], "", "the sets retire only by 2040; petrol and diesel sets each keep their own declining share. [A] path: the 2025 share in the model (9.4%) falling in equal steps to zero in 2040", True, "0.0%")
    b.put("gensetd_share", "Diesel generators (businesses): least share of all electricity generated", [0.0, 0.023, 0.012, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0], "", "As above; 2025 share in the model 3.5%", True, "0.0%")
    b.put("replace_share", "Petrol and diesel generators plus off-grid solar: least share of all electricity generated", [0.0, 0.159] + [0.239] * 8, "", "off-grid solar is what replaces the petrol and diesel generators, and it also takes the generation given up by captive gas (8 points: 20% to 12%) from 2035, the first year captive gas reached 20%. [A] size: the 2025 share of generators and off-grid solar (12.9% + 3.0% = 15.9%), plus 8 points from 2035; held to 2070", True, "0.0%")
    b.note("Existing generator sets stay in place until 2035 and are gone in 2040; new sets may be built until then. The ceiling on off-grid solar (20% of electricity delivered, Capacity Limits sheet) still applies and leaves room for this floor.")
    # ---------------------------------------------------------------- model inputs
    items = [("LIM_" + k, "lim_" + k, "GW", "upper bound, Dioha et al 2026") for k, _l, _v in S1] + [("OFFSOL_SHARE", "offsol_share", "", ""), ("PVO_SCALE", "pvo_scale", "", ""), ("OFFSOL_SHARE_NZ", "offsol_share_nz", "", "")]
    items += [("ST_" + k, "st_" + k, "", "first year") for k in ("CCS", "COAL", "CSP", "NUC", "BAT")]
    items += [("PRJ_" + k, "prj_" + k, "GW", "least new capacity in the period: projects under construction or committed") for k, _ in TECHS] + [("PRJC_" + k, "prjc_" + k, "GW", "projects, running sum") for k, _ in TECHS] + [("GAS_SHARE", "gas_share", "", "most of generation from gas"), ("CAPTIVE_SHARE", "captive_share", "", "most of generation from captive gas"), ("GRIDGAS_SHARE", "gridgas_share", "", "most of generation from grid gas"), ("HYDRO_SHARE", "hydro_share", "", "most of generation from hydro"), ("GENSETP_SHARE", "gensetp_share", "", "least of generation from petrol generators"), ("GENSETD_SHARE", "gensetd_share", "", "least of generation from diesel generators"), ("REPLACE_SHARE", "replace_share", "", "least of generation from generators plus off-grid solar")]
    items += [("CAP_" + k, "cap_" + k, "GW", lab) for k, lab in TYPES] + [("PAF_" + k, "paf_" + k, "", "availability 2025") for k, _ in TYPES]
    items += [("EFF_" + k, "eff_" + k, "", "") for k in ("STM", "OCG", "CCG")]
    items += [("GEN_2025_PJ", "gen_pj", "PJ", ""), ("TLF", "tlf", "", ""), ("DIST_EFF", "dist_eff", "", ""), ("RECEIVED_PJ", "rec_pj", "PJ", "check"), ("BILLED_PJ", "bil_pj", "PJ", "check"),
              ("HYD_DRY", "hyd_dry", "", ""), ("HYD_WET", "hyd_wet", "", "")]
    for name, _d, _u, _y, fom, *_ in NEWTECH:
        items.append(("INV_" + name, "inv_" + name, "MUSD24/GW", ""))
        if fom is not None: items += [("FOM_" + name, "fom_" + name, "MUSD24/GW-yr", ""), ("VOM_" + name, "vom_" + name, "MUSD24/PJ", ""), ("EFF_" + name, "eff_" + name, "", "")]
    items += [("INV_EBATGRD01", "inv_EBATGRD01", "MUSD24/GW", ""), ("RSV", "rsv", "", ""), ("RSV_YEAR", "rsv_year", "", "")]
    items += [(f"PK_{i}", f"pk_{i}", "", PEAK[i][0]) for i in range(len(PEAK))]
    b.inputs(items)
    b.refs(R)
    b.save(os.path.join(out, "Power_Analysis.xlsx"))


if __name__ == "__main__":
    hh, oldtabs, out = sys.argv[1:4]
    supply(hh, out); power(oldtabs, out)
    print("written", out)
