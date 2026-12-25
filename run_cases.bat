@echo off
rem Solves the TIMES-Nigeria cases of the abundance paper with TIMES-OS, then writes the result workbook and the figures.
rem With no arguments it solves the reference scenario and the four abundance cases (approaching abundance, full abundance,
rem gas-led, net zero 2060). Give case names to solve only those, for example
rem     run_cases.bat tn2_abn_lcd tn2_abn_nzd
rem for the two diagnostic cases behind the full-abundance and net-zero power limits, or tn2_pc_ref tn2_pc_t3 tn2_pc_lc
rem tn2_pc_gas tn2_pc_nz60 for the power-cost sensitivity cases. Cases without a run folder in runs\
rem are skipped. TIMES-OS must sit beside this folder (..\TIMES-OS\TIMES.py). Results go to results\. The file stops,
rem without writing the result workbook or the figures and with exit code 1, if TIMES-OS fails or any of the five scenarios
rem has no solution solved to optimality. Set NOPAUSE=1 to run it from a script without the final pause.
setlocal enabledelayedexpansion
set RC=0
cd /d "%~dp0"
if not exist "..\TIMES-OS\TIMES.py" (
    echo TIMES-OS was not found beside this folder: %~dp0..\TIMES-OS
    set RC=1
    goto :end
)
set CASES=%*
if "%CASES%"=="" set CASES=tn2_ref tn2_abn_t3 tn2_abn_lc tn2_abn_gas tn2_abn_nz60
set FOLDERS=
set SOLVED=
for %%C in (%CASES%) do if exist "runs\%%C" (
    if exist "results\%%C" (
        for /d %%D in ("results\%%C\*.part") do rmdir /s /q "%%D"
        del /q "results\%%C\*.part" >nul 2>&1
        rem Old outputs of a case being solved are removed, so that a failed solve cannot leave them in place.
        del /q "results\%%C\solution.db3" "results\%%C\highs.log" >nul 2>&1
    )
    set FOLDERS=!FOLDERS! "%~dp0runs\%%C"
    set SOLVED=!SOLVED! %%C
)
if not defined FOLDERS (
    echo None of the cases %CASES% has a run folder in runs\.
    set RC=1
    goto :end
)
py -3.12 "..\TIMES-OS\TIMES.py" run %FOLDERS% --out "%~dp0results"
if errorlevel 1 (
    echo.
    echo TIMES-OS stopped with an error. The result workbook and the figures were not written.
    set RC=1
    goto :end
)
echo.
echo === Verdicts
if exist "results\summary.txt" type "results\summary.txt"
set FAILED=
for %%C in (%SOLVED%) do (
    if not exist "results\%%C\solution.db3" set FAILED=!FAILED! %%C
    findstr /r /c:"^Model status *: Optimal" "results\%%C\highs.log" >nul 2>&1 || set FAILED=!FAILED! %%C
)
if defined FAILED (
    echo.
    echo Not solved to optimality:%FAILED%
    echo The result workbook and the figures were not written. See results\^<case^>\highs.log.
    set RC=1
    goto :end
)
echo.
echo === Result workbook and figures
py -3.12 -c "import numpy, pandas, openpyxl, matplotlib" >nul 2>&1
if errorlevel 1 (
    echo The result workbook and the figures need numpy, pandas, openpyxl and matplotlib for Python 3.12. Install them once with:
    echo     py -3.12 -m pip install numpy pandas openpyxl matplotlib
    echo and run this file again, or run tools\abundance_results.py and tools\paper_figures.py.
    goto :end
)
rem The result workbook combines the five scenarios, so each must have a solution solved to optimality, whether
rem solved in this run or before.
set MISSING=
for %%C in (tn2_ref tn2_abn_t3 tn2_abn_lc tn2_abn_gas tn2_abn_nz60) do (
    if not exist "results\%%C\solution.db3" (
        set MISSING=!MISSING! %%C
    ) else (
        findstr /r /c:"^Model status *: Optimal" "results\%%C\highs.log" >nul 2>&1 || set MISSING=!MISSING! %%C
    )
)
if defined MISSING (
    echo No solution solved to optimality for:%MISSING%
    echo Solve all five scenarios before writing the result workbook and the figures.
    set RC=1
    goto :end
)
py -3.12 "tools\abundance_results.py" || (set "RC=1" & goto :end)
py -3.12 "tools\paper_figures.py" || set RC=1
rem The power-cost sensitivity workbook is written too when the five sensitivity cases (tn2_pc_*) all have
rem solutions solved to optimality: run_cases.bat tn2_pc_ref tn2_pc_t3 tn2_pc_lc tn2_pc_gas tn2_pc_nz60 solves them.
set PCOK=1
for %%C in (tn2_pc_ref tn2_pc_t3 tn2_pc_lc tn2_pc_gas tn2_pc_nz60) do (
    if not exist "results\%%C\solution.db3" (
        set PCOK=0
    ) else (
        findstr /r /c:"^Model status *: Optimal" "results\%%C\highs.log" >nul 2>&1 || set PCOK=0
    )
)
if "!PCOK!"=="1" py -3.12 "tools\power_cost_results.py" || set RC=1
:end
echo.
if not defined NOPAUSE pause
endlocal & exit /b %RC%
