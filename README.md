# TIMES-Nigeria: universal energy abundance scenarios

Model input files, scenario workbooks, run files, result workbooks, figures and scripts of the paper
"Modeling pathways toward universal energy abundance in Nigeria" (Dioha, Diemuodeke and Kumar). They are
what is needed to rebuild and solve the five scenarios the paper reports, the two diagnostic cases behind its
power limits and five sensitivity cases with other power technology costs, and to read their results.

TIMES-Nigeria is a whole-energy-system model of Nigeria built with the TIMES model generator. Nigeria is one
region; the base year is 2025 and the horizon 2070, in ten 5-year periods, with 144 timeslices a year. Money
is in millions of dollars ($) of 2024, discounted at 10% a year to 2025. The reference scenario (`tn2_ref`)
is the TIMES-Nigeria reference model, unchanged (SHA-256 of `runs\tn2_ref\tn2_ref_data.dd`:
`b03d6be1787496a35ca3565764cbf5d3a7adf17914615327d50b1c588b53d2b3`). Please cite the model as:

> Dioha, M.O., 2026. TIMES-Nigeria model documentation. Zenodo. https://doi.org/10.5281/zenodo.25461659

## Scenarios

```
tn2_ref        Reference: current trends and policies
tn2_abn_t3     Approaching abundance: service demands derived from the 40 GJ benchmarks, reached by 2070
tn2_abn_lc     Full abundance: service demands derived from the 40 GJ benchmarks by 2050 and the 100 GJ
               benchmarks by 2070
tn2_abn_gas    Gas-led: as Full abundance, with gas at least 60% of electricity from 2030 and gas beyond the
               production ceiling open at an assumed cost
tn2_abn_nz60   Net zero 2060: as Full abundance, with energy-system CO2, CH4 and N2O capped together, net of
               removals, from levels derived from NDC 3.0 in 2030 and 2035 to zero from 2060
tn2_abn_lcd    Diagnostic case of Full abundance: its power capacity limits lifted
tn2_abn_nzd    Diagnostic case of Net zero 2060: power limits lifted, no floor on renewable and nuclear
               generation, direct air capture a hundred times dearer

tn2_pc_ref, tn2_pc_t3, tn2_pc_lc, tn2_pc_gas, tn2_pc_nz60
               Power-cost sensitivity: each of the five scenarios with the costs and performance of new power
               plants, batteries and the grid of Dioha, Edomah and Odarno (2026, Progress in Energy 8, 014001,
               Tables 1 and 2), as published (Supplementary Material, Section S6.6)
```

The power limits of Full abundance and Net zero 2060 follow the electricity generated in their diagnostic
cases, with 15% headroom (sheet Electricity_Scale of the benchmark workbook; Supplementary Material,
Section S4).

## Folders and files

```
figures\   The figures of the paper (PNG, 400 dpi). tools\paper_figures.py writes all of them except
           fig1_res.png (Figure 2, the reference energy system), which is a drawing taken from the model
           documentation, and the three figures of the power-cost sensitivity (fig_pc_generation.png,
           figS_pc_capacity.png and figS_pc_cost_co2.png), which tools\power_cost_results.py writes

results\
  TIMES-Nigeria_Abundance_Results.xlsx   Result tables of the five scenarios: key indicators, costs, primary
                                         and final energy, generation, capacity and power limits, emissions
                                         (CO2, CH4 and N2O separately), CO2 storage, oil and gas, steel and
                                         hydrogen, checks
  TIMES-Nigeria_Power_Cost_Sensitivity.xlsx   The five scenarios against their power-cost sensitivity cases
                                         (Supplementary Material, Tables S8 and S9)
  The solved cases are not kept in this repository. run_cases.bat writes them to results\<case>\:
  solution.db3, the full TIMES-OS solution (SQLite, about 17 MB a case), and highs.log, the solver log.

demand\   Sector demand analyses of the reference model and the abundance benchmarks
  TIMES-Nigeria_Abundance_Benchmarks.xlsx   UN energy balances of the benchmark countries, sector medians,
                                            Nigeria's targets, multipliers on service demands, primary steel,
                                            the factors on the power limits, and the inputs the abundance
                                            cases read (sheet Model_Inputs)
  Household_Analysis_Revised_1.xlsx, Transport_Analysis_R2.xlsx, Industry_Analysis.xlsx,
  Commercial_Analysis.xlsx, Agriculture_Analysis.xlsx, Steel_Routes.xlsx

supply\   Supply_Analysis.xlsx and Power_Analysis.xlsx of the reference model

data\     owid_2024_selected.csv: energy and CO2 per person in 2024 for the international comparison
          (Figure 13); data\README.txt gives its source

model\    The model in Veda format (read by xl2times)
  SysSettings.xlsx, VT_NGA_*.xlsx, SubRES_TMPL\*.xlsx, SuppXLS\Scen_PWR_*, Scen_DEM_*, Scen_SUP_*, Scen_BAU_*
      The reference model
  SuppXLS\Scen_ABN_Demands.xlsx, Scen_ABT_Demands.xlsx   Service demands of the two abundance paths
  SuppXLS\Scen_ABN_Clean.xlsx, Scen_ABT_Clean.xlsx       Clean devices free to spread on a ramp to the whole
                                                         market
  SuppXLS\Scen_ABN_Power.xlsx, Scen_ABN_Power_LC.xlsx, Scen_ABT_Power.xlsx, Scen_ABN_Power_Free.xlsx
                                                         Power capacity and build limits of each path
  SuppXLS\Scen_ABN_Facts.xlsx       Committed projects; crude oil exports at least the reference scenario's
  SuppXLS\Scen_ABN_GasCap.xlsx, Scen_ABN_OilCap.xlsx     No gas or crude beyond the production ceilings
  SuppXLS\Scen_ABN_Captive.xlsx     Captive gas at most its reference share of electricity
  SuppXLS\Scen_ABN_GasLed.xlsx      Gas at least 60% of electricity from 2030; gas plant limits lifted
  SuppXLS\Scen_ABN_NZ60.xlsx, Scen_ABN_NZD.xlsx          Net zero 2060 and its diagnostic case
  SuppXLS\Scen_SENS_PowerCosts.xlsx    Power technology costs of Dioha, Edomah and Odarno (2026), for the
                                    sensitivity cases only

runs\<case>\   TIMES run files of each case (.run and .dd), written by tools\make_runs.py

tools\    Scripts (Python 3.12)
  build_supply_analyses.py   Writes the supply analyses from their sources
  build_workbooks.py         Writes the reference model workbooks from the demand and supply analyses
  demand_side.py             Demand side, read from the demand analyses
  abundance_benchmarks.py    Writes the reference-scenario inputs of the benchmark workbook from
                             results\tn2_ref (and, with --diagnostic, the electricity of the two diagnostic
                             cases)
  abundance_cases.py         Writes the Scen_ABN_* and Scen_ABT_* workbooks from the benchmark workbook
  power_cost_sensitivity.py  Writes model\SuppXLS\Scen_SENS_PowerCosts.xlsx from Tables 1 and 2 of Dioha,
                             Edomah and Odarno (2026); its header lists what is and is not taken from that
                             study
  make_runs.py               Converts the workbooks with xl2times and writes runs\ for all twelve cases
  tn_results.py, reference_results.py   Read a solved case into energy flows, tables and metrics
  abundance_results.py       Writes results\TIMES-Nigeria_Abundance_Results.xlsx from the solved cases. Every
                             model-derived number and table of the paper is taken from this workbook
                             (Table S5: sheet New_Capacity; Table S6: Emissions, CO2_Storage and Net_Zero_Cap)
  power_cost_results.py      Writes results\TIMES-Nigeria_Power_Cost_Sensitivity.xlsx from the solved cases.
                             The results of Section S6.6 and Table S9 of the supplementary material are taken
                             from it. It also draws Figure 8 of the paper (figures\fig_pc_generation.png) and
                             Figures S5 and S6 of the supplementary material (figures\figS_pc_capacity.png,
                             figS_pc_cost_co2.png)
  paper_figures.py           Draws the other figures in figures\ from the result workbook
  owid_extract.py            Rebuilds data\owid_2024_selected.csv from the two Our World in Data files (see
                             data\README.txt)
  us_spelling.py             American spelling, dates and $ in the labels the scripts write
  hourly.json, oldtabs.json, pesdemand.json   Input data read by the scripts
  rebuild_model.bat          Rebuilds the model workbooks and run files (see below)

run_cases.bat   Solves the five scenarios with TIMES-OS, then writes the result workbook and the figures. It
                stops, with exit code 1 and without writing them, if TIMES-OS fails or if any of the five
                scenarios, whether solved in this run or before, has no solution solved to optimality
                (checked in highs.log).

MANIFEST-SHA256.txt   Checksum of every file in this repository.
```

## How to run

Software: Python 3.12 with numpy, pandas, openpyxl and matplotlib
(`py -3.12 -m pip install numpy pandas openpyxl matplotlib`); xl2times (0.3.0 was used) to convert the
workbooks; TIMES-OS (1.7.3 was used, commit `c4308a8794ed29544c9e72cdab6df63b4b5e9f04`;
https://github.com/kanors-emr/TIMES-OS) with its HiGHS solver to solve. All the software is open source.

The result workbooks and the figures can be read as they are. `py -3.12 tools\paper_figures.py` redraws the
figures of the five scenarios from the result workbook without solving anything. Everything else below needs
the solved cases, which step 1 writes.

1. **Solve.** Put the TIMES-OS folder beside this folder (`..\TIMES-OS\TIMES.py`) and run `run_cases.bat`. It
   removes the old solution of each case it solves, solves the five scenarios into `results\`, checks that
   each is optimal, then rewrites `results\TIMES-Nigeria_Abundance_Results.xlsx` and the figures. Each case
   takes 3 to 5 minutes on a laptop. `run_cases.bat tn2_abn_lcd tn2_abn_nzd` solves the two diagnostic cases.
   `run_cases.bat tn2_pc_ref tn2_pc_t3 tn2_pc_lc tn2_pc_gas tn2_pc_nz60` solves the five power-cost
   sensitivity cases (5 to 12 minutes each) and, once all five are optimal, also writes
   `results\TIMES-Nigeria_Power_Cost_Sensitivity.xlsx` and its three figures.

2. **Rebuild from the data.** The abundance cases are built in this order:

   ```
   a. tools\rebuild_model.bat                 model workbooks and run files
   b. run_cases.bat tn2_ref                   solve the reference scenario
   c. tools\rebuild_model.bat benchmarks      reference inputs of the benchmark workbook (then recalculate it
                                              in Excel)
   d. tools\rebuild_model.bat                 abundance workbooks and run files with the new inputs
   e. run_cases.bat tn2_abn_lcd tn2_abn_nzd   solve the two diagnostic cases
   f. tools\rebuild_model.bat diagnostic      their electricity into the benchmark workbook (then recalculate
                                              it)
   g. tools\rebuild_model.bat                 Full abundance and Net zero 2060 run files with the new power
                                              limits
   h. run_cases.bat                           solve the five scenarios, write the result workbook and the
                                              figures
   ```

   Steps c to g are needed only when the reference scenario or the benchmarks change.

The objective of each solved case includes an accounting offset (process ZZOFFSET01, a fixed $60 billion a
year that keeps yearly running costs positive and changes no decision). Its discounted value, $791,797.08
million, is the same in every case and is taken out to give the system cost reported in the paper (model
documentation, Section 9.5).

## Checks made on this release

- The scripts in `tools\` rebuild the abundance workbooks in `model\SuppXLS` and the run files of all twelve
  cases from the data in this repository; the rebuilt reference run files are identical to those in
  `runs\tn2_ref` (hash above).
- The five scenarios and the two diagnostic cases were solved with TIMES-OS 1.7.3 and HiGHS 1.16.0 on
  Windows 11 on December 21, 2026, to optimality:

  ```
  Case           Objective ($ million)   System cost ($ million)   Rows      Columns
  tn2_ref           1,410,587.68              618,790.59           146,592   148,024
  tn2_abn_t3        1,425,851.29              634,054.21           148,828   150,242
  tn2_abn_lc        2,023,093.19            1,231,296.11           148,828   150,242
  tn2_abn_gas       1,834,897.75            1,043,100.67           148,828   150,251
  tn2_abn_nz60      2,256,499.50            1,464,702.42           149,095   150,699
  tn2_abn_lcd       2,014,406.27            1,222,609.19           148,828   150,242
  tn2_abn_nzd       2,314,811.92            1,523,014.84           149,085   150,689
  ```

- The five power-cost sensitivity cases were solved the same way on December 24, 2026, to optimality:

  ```
  Case           Objective ($ million)   System cost ($ million)   Rows      Columns
  tn2_pc_ref        1,468,726.36              676,929.28           146,619   148,024
  tn2_pc_t3         1,435,039.64              643,242.56           148,855   150,242
  tn2_pc_lc         2,010,805.78            1,219,008.70           148,855   150,242
  tn2_pc_gas        1,845,292.05            1,053,494.97           148,855   150,251
  tn2_pc_nz60       2,224,240.54            1,432,443.46           149,109   150,673
  ```

- The sheet Checks of the result workbook confirms, for each scenario, that primary energy adds up, that no
  LPG or other refined product is imported from 2040, that the cases held within the production ceilings
  produce no gas or crude beyond them, that gas supplies at least 60% of electricity in every projected period
  of the gas-led case, that captive gas stays within 12% where that limit applies, that crude exports are
  never below the reference scenario's, and that net CO2, CH4 and N2O are within the cap in every year of the
  net-zero case.
- Every model-derived number and table of the paper and its supplementary material, and every scripted
  figure, was checked against the solved cases.
