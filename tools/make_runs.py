#!/usr/bin/env python3
"""Workbooks -> DD files (xl2times) -> one TIMES run folder per case: the reference scenario (tn2_ref), the four
abundance cases and their two diagnostic cases (abundance_cases.py), and the five power-cost sensitivity cases
(tn2_pc_*: each main case with Scen_SENS_PowerCosts.xlsx, written by power_cost_sensitivity.py).

    python make_runs.py <model folder> <runs folder> [<command that starts xl2times, e.g. "py -3.12 -m xl2times">] [<cases, comma-separated>]

A case is the base model plus the scenario workbooks listed for it. xl2times writes one merged output.dd per call,
so it is called once per case with that case's files.
"""
import os, shlex, shutil, subprocess, sys

_BASE = ["Scen_PWR_Demand", "Scen_PWR_Profiles", "Scen_DEM_Demands", "Scen_SUP_Limits"]
_ABN = _BASE + ["Scen_ABN_Demands", "Scen_ABN_Clean"]
CASES = {   # case name: scenario workbooks added to the base model (a later workbook overrides an earlier one)
    "tn2_ref": _BASE + ["Scen_BAU_Bounds"],
    # Abundance cases: the share rules of current policy (Scen_BAU_Bounds) are dropped; projects and the crude export floor are kept (Scen_ABN_Facts)
    "tn2_abn_t3": _BASE + ["Scen_ABT_Demands", "Scen_ABT_Clean", "Scen_ABT_Power", "Scen_ABN_Facts", "Scen_ABN_GasCap", "Scen_ABN_OilCap", "Scen_ABN_Captive"],
    "tn2_abn_lc": _ABN + ["Scen_ABN_Power_LC", "Scen_ABN_Facts", "Scen_ABN_GasCap", "Scen_ABN_OilCap", "Scen_ABN_Captive"],
    "tn2_abn_gas": _ABN + ["Scen_ABN_Power", "Scen_ABN_Facts", "Scen_ABN_OilCap", "Scen_ABN_GasLed"],
    "tn2_abn_nz60": _ABN + ["Scen_ABN_Power", "Scen_ABN_Facts", "Scen_ABN_GasCap", "Scen_ABN_OilCap", "Scen_ABN_Captive", "Scen_ABN_NZ60"],
    # Diagnostic cases behind the full-abundance and net-zero power factors (sheet Electricity_Scale): power limits lifted
    "tn2_abn_lcd": _ABN + ["Scen_ABN_Power_Free", "Scen_ABN_Facts", "Scen_ABN_GasCap", "Scen_ABN_OilCap", "Scen_ABN_Captive"],
    "tn2_abn_nzd": _ABN + ["Scen_ABN_Power_Free", "Scen_ABN_Facts", "Scen_ABN_GasCap", "Scen_ABN_OilCap", "Scen_ABN_Captive", "Scen_ABN_NZD"],
}
# Sensitivity cases: each main case with the power technology assumptions of Dioha, Edomah and Odarno (2026, Tables 1-2),
# written by power_cost_sensitivity.py; the last workbook overrides the earlier ones
for _c in ("tn2_ref", "tn2_abn_t3", "tn2_abn_lc", "tn2_abn_gas", "tn2_abn_nz60"):
    CASES[_c.replace("tn2_abn_", "tn2_pc_").replace("tn2_ref", "tn2_pc_ref")] = CASES[_c] + ["Scen_SENS_PowerCosts"]
EXTRA = {"tn2_abn_nz60": "$SET RETIRE YES\n", "tn2_abn_nzd": "$SET RETIRE YES\n", "tn2_pc_nz60": "$SET RETIRE YES\n"}      # early retirement in the net-zero cases only
RUN = """$TITLE TIMES-Nigeria -- {case}
* Written by make_runs.py from the Veda-format workbooks (converted with xl2times).

OPTION RESLIM=50000, ITERLIM=999999, LIMROW=0, LIMCOL=0, SOLPRINT=OFF;
option LP=cplex;
$OFFLISTING

$SET VALIDATE 'NO'
$SET REDUCE   'YES'
$   SET VDA YES
$   SET DEBUG                          'NO'
$   SET DUMPSOL                        'NO'
$   SET SOLVE_NOW                      'YES'
$   SET MODEL_NAME                     'TIMES'
$   IF DECLARED REG      $SET STARTRUN 'RESTART'
$   IF NOT DECLARED REG  $SET STARTRUN 'SCRATCH'
$SET XTQA YES
$SET VAR_UC YES
$ SET OBJ AUTO
$ SET MID_YEAR YES
$ SET OBLONG YES
$SET DAMAGE NO
$ SET STAGES NO
$SET SOLVEDA 'YES'
$SET VARCOST LIN
$ SET DSCAUTO YES
$SET DATAGDX YES
{extra}
$   ONMULTI

$BATINCLUDE {case}_ts.dd

$SET BOTIME 1960
$   BATINCLUDE initsys.mod
$   BATINCLUDE initmty.mod

$BATINCLUDE {case}_data.dd
$BATINCLUDE {case}_milestonyr.dd

$SET RUN_NAME '{case}'
$ SET VEDAVDD 'YES'

$ BATINCLUDE maindrv.mod mod
"""

def main(model, runs, x2t="xl2times", only=None):
    base = [os.path.join(model, f) for f in sorted(os.listdir(model)) if f.endswith(".xlsx")]
    base += [os.path.join(model, "SubRES_TMPL", f) for f in sorted(os.listdir(os.path.join(model, "SubRES_TMPL")))]
    for case, scens in CASES.items():
        if only and case not in only.split(","): continue
        tmp, out = os.path.join(runs, "_x2t_" + case), os.path.join(runs, case)
        files = base + [os.path.join(model, "SuppXLS", s + ".xlsx") for s in scens]
        r = subprocess.run([*shlex.split(x2t, posix=(os.name != "nt")), *files, "--dd", "--output_dir", tmp, "--regions", "NGA", "--no_cache"], capture_output=True, text=True)
        if "SUCCESS" not in r.stdout + r.stderr:
            sys.exit(f"{case}: xl2times failed\n{(r.stdout + r.stderr)[-1500:]}")
        os.makedirs(out, exist_ok=True)
        for src, dst in (("ts.dd", "_ts.dd"), ("output.dd", "_data.dd"), ("milestonyr.dd", "_milestonyr.dd")):
            shutil.copy(os.path.join(tmp, src), os.path.join(out, case + dst))
        with open(os.path.join(out, case + ".run"), "w", newline="\r\n") as f:
            f.write(RUN.format(case=case, extra=EXTRA.get(case, "")))
        shutil.rmtree(tmp)
        print("run folder:", out, sorted(os.listdir(out)))

if __name__ == "__main__":
    main(*sys.argv[1:5])
