# Budget Management Assistant - Quick Start (Local)

## 1) What you received
This package contains a local, self-contained demo of the Budget Management Assistant with sample data preloaded.

Included core files:
- app.py
- db.py
- db_task_mappings.py
- db_forecast_overrides.py
- db_adjustment_reasons.py
- budget_planner.db (sample data)
- requirements.txt
- Start Budget Planner.bat

## 2) Prerequisites
- Python 3.10 or newer
- Internet access once to install Python packages
- OS: Windows/macOS/Linux

## 3) First-time setup
Open a terminal in this folder and run:

```bash
python -m venv .venv
```

Activate environment:

- Windows (PowerShell):
```powershell
.\.venv\Scripts\Activate.ps1
```

- Windows (CMD):
```cmd
.\.venv\Scripts\activate.bat
```

- macOS/Linux:
```bash
source .venv/bin/activate
```

Install dependencies:

```bash
pip install -r requirements.txt
```

## 4) Run the app
Option A (recommended, all platforms):

```bash
python -m streamlit run app.py
```

Option B (Windows only):
- Double-click Start Budget Planner.bat

Then open the URL shown in terminal (typically http://localhost:8501).

## 5) Demo data included
The sample database includes:
- 1 project
- Plan tasks with monthly values
- Actuals entries
- Forecast override + adjustment reason
- Task mapping example
- Financial risk + mitigation mappings

Use these sections to quickly validate functionality:
- 1. Dashboard
- 3. Budget Planning
- 4. Actuals
- 5. Manual Forecast Adjustment
- 6. Financial risk
- 7. Task Mappings
- 8. Export

## 6) Troubleshooting
- "python not found": install Python and reopen terminal.
- "pip not found": run python -m pip install -r requirements.txt
- Port 8501 already in use:
```bash
python -m streamlit run app.py --server.port 8502
```
- If the app does not start from BAT: activate your environment first, then run the command in Option A.

### Windows-specific fix for "Python was not found"
If you see this message when running Start Budget Planner.bat:

1. Install Python 3.10+ from: https://www.python.org/downloads/
2. In installer, enable: Add python.exe to PATH
3. Open terminal in this folder and run:

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

4. If Windows still redirects to Microsoft Store, disable App Execution Aliases:
- Settings > Apps > Advanced app settings > App execution aliases
- Turn off aliases for python.exe and python3.exe

## 7) Notes
- This package is intended for local demo/testing.
- The database is pre-seeded with sample data (no production data).
