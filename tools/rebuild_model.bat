@echo off
rem Rebuilds the TIMES-Nigeria model and the abundance cases from the analysis workbooks:
rem   1. supply\Supply_Analysis.xlsx and supply\Power_Analysis.xlsx from their sources (then recalculated in Excel)
rem   2. the Veda-format model workbooks in model\, the reference scenario's and the abundance cases'
rem   3. the TIMES run files in runs\ (xl2times)
rem With "benchmarks": writes the reference-scenario inputs of demand\TIMES-Nigeria_Abundance_Benchmarks.xlsx
rem from results\tn2_ref; with "diagnostic": the electricity of the two diagnostic cases (results\tn2_abn_lcd and
rem results\tn2_abn_nzd). Open the workbook in Excel after either, let it recalculate and save it before rebuilding.
rem Needs Python 3.12 with openpyxl, pandas, numpy and xl2times.
setlocal
cd /d "%~dp0"
if /i "%~1"=="supply" (
    py -3.12 build_supply_analyses.py ..\demand oldtabs.json ..\supply || goto :end
    echo.
    echo Open supply\Supply_Analysis.xlsx and supply\Power_Analysis.xlsx in Excel, let them recalculate, save them,
    echo and run this file again without "supply" to rebuild the model.
    goto :end
)
if /i "%~1"=="benchmarks" (
    py -3.12 abundance_benchmarks.py || goto :end
    echo Open demand\TIMES-Nigeria_Abundance_Benchmarks.xlsx in Excel, let it recalculate, save it, and run this file again.
    goto :end
)
if /i "%~1"=="diagnostic" (
    py -3.12 abundance_benchmarks.py --diagnostic || goto :end
    echo Open demand\TIMES-Nigeria_Abundance_Benchmarks.xlsx in Excel, let it recalculate, save it, and run this file again.
    goto :end
)
py -3.12 build_workbooks.py ..\model || goto :end
py -3.12 abundance_cases.py ..\model || goto :end
py -3.12 power_cost_sensitivity.py ..\model || goto :end
py -3.12 make_runs.py ..\model ..\runs "py -3.12 -m xl2times" || goto :end
echo.
echo Model workbooks and run files rebuilt. Run ..\run_cases.bat to solve.
:end
echo.
pause
endlocal
