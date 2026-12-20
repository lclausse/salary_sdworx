@ECHO OFF
REM Double-click to open the salary page in the browser.
cd /d "%~dp0"

python -c "import dash, dash_bootstrap_components, pandas, plotly, pymupdf, openpyxl" 2>nul
IF ERRORLEVEL 1 (
    ECHO Installing requirements...
    python -m pip install -r requirements.txt
)

python salary_analysis.py
IF ERRORLEVEL 1 PAUSE
