# Budget Management Assistant – AI-Assisted PM Budget Management

Streamline your project budgeting workflow with Budget Management Assistant, a unified platform for planning costs, importing actuals, and tracking budget performance in real time.

## What It Does

**Budget Management Assistant** helps teams move from spreadsheets to a structured, data-driven budgeting process. Import both labor and non-labor costs, compare actuals against your plan, and spot variances before they become problems.

**Key capabilities:**
- 📊 **Plan & Track** – Create flexible task-based budgets with monthly allocations
- 📥 **Smart Import** – Load labor and cost data with intelligent column mapping and preview validation
- 📈 **Real-Time Analytics** – View actuals trends, cumulative spending, and variance analysis by task or project
- 💾 **One Source of Truth** – SQLite-backed persistence with shared layouts across your team
- ⚡ **Built for Speed** – Streamlit UI that's intuitive and responsive

## Tech Stack

| Component | Technology |
|-----------|-----------|
| Interface | Streamlit |
| Data Processing | Pandas, Plotly |
| Storage | SQLite |
| Language | Python 3.10 |

## Quick Start

```bash
# Set up environment
conda create -n budgetplanner python=3.10
conda activate budgetplanner
pip install streamlit pandas plotly openpyxl

# Run the app
streamlit run app.py
```

Open `http://localhost:8501` and start planning.

---

Built with **GitHub Copilot** and vibe coding for rapid, practical development. Ready for team collaboration.

## Purpose

This application supports end-to-end project cost management:
- Build and update annual/monthly budget plans by task.
- Track actual costs (manual and imported files).
- Map labour bookings to tasks.
- Freeze baselines (for business plan / current forecast checkpoints).
- Keep an audit trail of budget planning changes.
- Compare plan vs actual vs forecast.

## Current Core Features

### 1. Dashboard
- Project summary with RAG status (Red/Green based on variance).
- Budget vs Actuals vs EAC comparison (EAC calculated from section 5.1 logic):
  - **EAC calculation**: Sum of actuals for past months + plan values for future months.
  - **Exact source alignment**: sections 1.1 and 1.2 now consume the exact section 5.1 displayed total (cached from the 5.1 total row calculation).
  - **Variance calculation**: variance is shown as `EAC - Budget`; positive values indicate overbudget and negative values indicate underspend/savings.
  - Allows real-time tracking of project financial health.
- Monthly actuals trends (Labour vs Other).
- Project MCR analysis and cross-check validation.
- Section 1.5 Estimated Actuals (projection) is now aligned to the section 5.1 project-only EAC logic (excluding financial risks), including forecast overrides. **Fixed (June 8, 2026):** Section 1.5 now properly filters forecast overrides to future months only, matching the behavior of Sections 1.9/1.10. This ensures MCR 002/003 EAC values are calculated consistently across all views.
- Sections 1.4, 1.5, and 5.1 now auto-select the best populated Project MCR/Project No. plan column to avoid mis-grouping under `(blank)`.
- Section 1.4 includes an additional cumulative line for Plan incl. remaining financial risks, calculated as selected Project No. cumulative plan plus total initial financial risks reduced only by coverage mapped to the selected Project No. scope.
- Section 1.4 adds a dashed Cumulative Actual trendline that starts after the last completed actual month and projects future cumulative actuals by adding the average of all completed YTD monthly actuals.
- Section 1.4 adds a selected-scope EAC gap management summary driven by the section's `Filter Project No.` selection, including scope captions, positive/negative driver KPIs, +/-5% budget status classification, top overspending/underspending drivers, contribution percentages, actual-only/plan-only data quality notes, a total row in the detail table, and Excel export with scope/KPI/detail sheets.
- Section 1.7 adds a Financial Risks Summary with KPIs and a project-level total table:
  - Total risk amount
  - Covered risk amount
  - Uncovered risk amount
  - Coverage ratio (%)
  - Risk counts by status (fully covered / partially covered / uncovered)
  - Covered / mitigated amount by approved MCR Project helper table for BM-00110021_002, BM-00110021_003, BM-00110021_004, BM-00110021_005, and BM-00112873_001.
- Section 1.8 adds Pareto charts for Top 10 overspending and Top 10 underspending tasks, using Deviation = EAC (section 5.1 logic, excluding risks) - Plan, with Project MCR and Resource Group context.
- Section 1.11 adds **Projection (based on YTD Actuals)** for proactive spend steering:
  - Uses completed-month actuals only; the current month is ignored because it may be incomplete.
  - Includes zero-actual months in the historical average to reflect intermittent bookings.
  - Compares projected cost at completion against total plan at Task level, with MCR-level aggregate rows for `BM-00110021_004` and `BM-00110021_005` where actuals are only reliable at MCR project level.
  - Supports Recommended hybrid, Rolling average based on all completed project months, and quality-gated Linear trend methods, with calculation logic, trend signal, and confidence shown per row.
  - Trend influence is ignored when the completed-month history is sparse, flat, volatile, or has weak fit, so isolated booking spikes do not create unrealistic ramp-up projections.
  - Flags rows when projected completion deviates from planned amount by at least +/-10%.

### Known Issues and Analysis

**Section 1.5 vs Sections 1.9/1.10 Discrepancies (Investigated June 8, 2026)**

Root cause: **Key mismatch in task aggregation logic**
- Plan data has NO MCR column populated in the database
- Section 1.9/1.10 builds task keys with blank MCR from plan data: `("org", "", "task_name")`
- But actual transactions have MCRs (002, 003, 004, 005) from actuals data: `("org", "002", "task_name")`
- When calculating future months, Section 1.9 cannot find task IDs for MCR-specific keys
- Result: Section 1.9/1.10 fails to retrieve plan values for future months (only shows actuals)

**Data Situation**:
- Plan tasks: 79 (prj_mcr_number column empty)
- Actuals: 442 records with MCRs (002=137, 003=53, 004=123, 005=129)
- Task mappings: 0 entries (not currently used)

**Impact**:
- Section 1.5 correctly shows: Actuals (past) + Plan (future) + Overrides = Full EAC
- Sections 1.9/1.10 incorrectly show: Only Actuals (missing plan for future months)
- Discrepancies in displayed MCR totals between sections

**Status**: Analysis complete. See `ANALYSIS_SECTIONS_1.5_VS_1.9_DISCREPANCIES.md` for detailed investigation and recommended fix.

### 2. Project Management
- Create, update, and delete projects.
- Project metadata: name, description, start date, end date, status.

### 3. Budget Planning
- Task-based planning table with inline editing.
- Required planning metadata:
  - Task Name
  - Cost Type (Labor cost / Direct cost)
  - Resource Group
  - Employees (for labor-related planning)
- Dynamic columns:
  - Month columns generated from project date range.
  - Custom columns can be added/removed.
- Annual distribution options:
  - Enter monthly values directly.
  - Enter annual values and distribute equally across months.
- Automatic calculation support:
  - If Rate/hour and Annual hours columns are present and filled, annual cost is auto-calculated and distributed equally across months.
- Baselines:
  - Freeze snapshots such as BP26, CF02, CF05, etc.
  - Download snapshots for manual transfer to external tools (for example MCR).
- Audit logging:
  - Tracks who changed what and when.

### 4. Actuals Management
- Manual entry of actual costs.
- File import for:
  - Cost actuals
  - Labour actuals
- Import profiles (column mapping templates).
- Raw actual entry review.

### 5. Labour Mapping
- Dedicated mapping tab for employee-to-task mapping.
- Inline mapping table edit/delete workflow.
- Mapping import support.
- Auto-apply mapping to existing unmapped labour actuals.
- Unmapped labour actuals visibility section.

### 6. Forecast and Financial Risks
- Estimate to Complete (ETC) by category.
- EAC views combining plan, actuals, forecast overrides, and financial risks.
- 5.1 Estimated to complete adjustment now includes a dedicated **Financial risks** row in the pivot table totals.
- 5.1 now includes mandatory **Adjustment Reasons** for task-level forecast overrides:
  - Read-only `Adjustment Reason` column in the input and preview tables.
  - `Adjustment Reasons` panel to capture and maintain reason text (+ optional category) per adjusted task.
  - Save validation blocks plan override save when an adjusted task is missing a reason.
- 5.2 Financial risks section with two grids:
  - Risk register (one row per risk, computed status, monthly spread, remaining amount).
  - Coverage mappings (one risk to many MCR/Task mappings with covered amounts).
- Validation includes missing required fields, invalid month identified, and over-coverage checks.
- Labour Actuals by Task and Month pivot table:
  - Expandable task rows to drill down into employee-level breakdowns.
  - **Expand All / Collapse All buttons** for quick navigation through large data sets.
  - Filterable by task, project, resource group, year, and month.

## Technology Stack
- Python
- Streamlit
- SQLite
- Pandas
- Plotly
- OpenPyXL

## Repository Structure
- app.py: Streamlit UI and workflow logic
- db.py: SQLite schema, migrations, and database access helpers
- budget_planner.db: Local SQLite database
- Start Budget Planner.bat: Windows launcher

## Application Architecture

```mermaid
flowchart TB
  User[Project manager / budget owner]
  Launcher[Start Budget Planner.bat / streamlit run app.py]

  subgraph UI[Streamlit application]
    Sidebar[Navigation sidebar]
    Dashboard[1. Dashboard]
    Projects[2. Projects]
    Planning[3. Budget Planning]
    Actuals[4. Actuals]
    Forecast[5. Manual Forecast Adjustment]
    Risks[6. Financial Risk]
    Mappings[7. Task Mappings]
    Export[8. Export]
    Guide[9. Operating Guide]
  end

  subgraph Logic[Application and business logic]
    AppPy[app.py\nUI orchestration, calculations, charts]
    DbPy[db.py\nSQLite schema, migrations, data access]
    TaskMap[db_task_mappings.py\nActual-to-plan task mapping]
    Overrides[db_forecast_overrides.py\nForecast override storage]
    Reasons[db_adjustment_reasons.py\nOverride reason tracking]
  end

  subgraph Data[Local data layer]
    SQLite[(budget_planner.db\nSQLite database)]
    Tables[Projects, plan tasks/values, actuals, imports,\nforecast overrides, financial risks, mappings, cache]
  end

  subgraph Inputs[Inputs]
    PlanFiles[Budget plan files]
    ActualFiles[Labour and cost actuals]
    ManualInput[Manual entries, mappings, overrides, risks]
  end

  subgraph Outputs[Outputs]
    Charts[Plotly charts and Streamlit tables]
    Excel[Excel downloads and exports]
    Docs[README / operating guide]
  end

  User --> Launcher --> UI
  UI --> AppPy
  Dashboard --> AppPy
  Projects --> AppPy
  Planning --> AppPy
  Actuals --> AppPy
  Forecast --> AppPy
  Risks --> AppPy
  Mappings --> AppPy
  Export --> AppPy
  Guide --> AppPy

  PlanFiles --> AppPy
  ActualFiles --> AppPy
  ManualInput --> AppPy

  AppPy --> DbPy
  AppPy --> TaskMap
  AppPy --> Overrides
  AppPy --> Reasons
  DbPy --> SQLite
  TaskMap --> SQLite
  Overrides --> SQLite
  Reasons --> SQLite
  SQLite --> Tables
  Tables --> AppPy

  AppPy --> Charts
  AppPy --> Excel
  AppPy --> Docs
```

### Architecture layers
- **User interface:** `app.py` builds the Streamlit pages, navigation, editable tables, filters, charts, and export buttons.
- **Business logic:** The app combines plan data, actuals, MCR mappings, forecast overrides, adjustment reasons, and financial risks into dashboard/EAC views.
- **Persistence:** `db.py` owns the SQLite schema, migrations, and shared data-access helpers; focused helper modules store mappings, overrides, and reasons.
- **Inputs and outputs:** Users import plan/actual files, maintain manual mappings and risks, and export management-ready tables or Excel workbooks.

## Local Setup

### Prerequisites
- Python environment (Conda environment recommended)
- Packages:
  - streamlit
  - pandas
  - plotly
  - openpyxl

### Install (example)
```powershell
pip install streamlit pandas plotly openpyxl
```

### Run
```powershell
streamlit run app.py
```

Or start via:
- Start Budget Planner.bat

## Data Schema

This section documents the current SQLite schema implemented in `db.py` (`init_db()` + lightweight migrations).

### Relationship overview
- `projects` is the root table.
- Child tables with `project_id -> projects.id` (ON DELETE CASCADE):
  - `budget_items`
  - `actuals`
  - `forecasts`
  - `import_runs`
  - `plan_tasks`
  - `plan_columns`
  - `plan_baselines`
  - `plan_user_preferences`
- `plan_values.task_id -> plan_tasks.id` (ON DELETE CASCADE)
- `labour_task_mappings` has no FK, used as a lookup table during labour import/mapping.

### ER Diagram (compact)

```mermaid
erDiagram
  projects ||--o{ budget_items : project_id
  projects ||--o{ actuals : project_id
  projects ||--o{ forecasts : project_id
  projects ||--o{ import_runs : project_id
  projects ||--o{ plan_tasks : project_id
  projects ||--o{ plan_columns : project_id
  projects ||--o{ plan_baselines : project_id
  projects ||--o{ plan_user_preferences : project_id
  plan_tasks ||--o{ plan_values : task_id
```

### ER Diagram (extended, includes logical links)

```mermaid
flowchart LR
  projects[(projects)]
  budget_items[(budget_items)]
  actuals[(actuals)]
  forecasts[(forecasts)]
  import_runs[(import_runs)]
  import_profiles[(import_profiles)]
  labour_task_mappings[(labour_task_mappings)]
  plan_tasks[(plan_tasks)]
  plan_values[(plan_values)]
  plan_columns[(plan_columns)]
  plan_baselines[(plan_baselines)]
  plan_audit_log[(plan_audit_log)]
  plan_user_preferences[(plan_user_preferences)]

  %% Physical FK links
  projects --> budget_items
  projects --> actuals
  projects --> forecasts
  projects --> import_runs
  projects --> plan_tasks
  projects --> plan_columns
  projects --> plan_baselines
  projects --> plan_user_preferences
  plan_tasks --> plan_values

  %% Logical (non-FK) links used by application logic
  labour_task_mappings -. resolves employee/project/resource to task .-> actuals
  import_profiles -. stores mapping templates for import flows .-> actuals
  import_profiles -. stores mapping templates for import flows .-> plan_tasks
  plan_columns -. defines dynamic col_key domain consumed by .-> plan_values
  plan_audit_log -. records user changes on .-> plan_tasks
  plan_audit_log -. records user changes on .-> plan_values
  plan_baselines -. snapshot_json contains serialized tasks+values from .-> plan_tasks
  plan_baselines -. snapshot_json contains serialized tasks+values from .-> plan_values
```

### Tables and columns

#### 1) projects
- `id` INTEGER PRIMARY KEY AUTOINCREMENT
- `name` TEXT NOT NULL UNIQUE
- `description` TEXT
- `start_date` TEXT
- `end_date` TEXT
- `status` TEXT DEFAULT 'Active'
- `created_at` TEXT DEFAULT date('now')

#### 2) budget_items
- `id` INTEGER PRIMARY KEY AUTOINCREMENT
- `project_id` INTEGER NOT NULL (FK -> projects.id, CASCADE)
- `category` TEXT NOT NULL
- `description` TEXT
- `planned` REAL DEFAULT 0
- `month` TEXT  (YYYY-MM or NULL)

#### 3) actuals
- `id` INTEGER PRIMARY KEY AUTOINCREMENT
- `project_id` INTEGER NOT NULL (FK -> projects.id, CASCADE)
- `category` TEXT NOT NULL
- `description` TEXT
- `amount` REAL DEFAULT 0
- `date` TEXT
- `source` TEXT DEFAULT 'Manual'
- `task_name` TEXT
- `employee_name` TEXT
- `resource_group` TEXT
- `project_no` TEXT
- `import_file` TEXT

#### 4) import_runs
- `id` INTEGER PRIMARY KEY AUTOINCREMENT
- `project_id` INTEGER NOT NULL (FK -> projects.id, CASCADE)
- `import_type` TEXT NOT NULL
- `file_name` TEXT
- `row_count` INTEGER DEFAULT 0
- `imported_at` TEXT DEFAULT datetime('now')

#### 5) forecasts
- `id` INTEGER PRIMARY KEY AUTOINCREMENT
- `project_id` INTEGER NOT NULL (FK -> projects.id, CASCADE)
- `category` TEXT NOT NULL
- `etc` REAL DEFAULT 0
- `note` TEXT
- `updated_at` TEXT DEFAULT date('now')

#### 6) import_profiles
- `id` INTEGER PRIMARY KEY AUTOINCREMENT
- `profile_name` TEXT NOT NULL UNIQUE
- `profile_type` TEXT DEFAULT 'actuals'
- `settings_json` TEXT NOT NULL
- `updated_at` TEXT DEFAULT date('now')

#### 7) labour_task_mappings
- `id` INTEGER PRIMARY KEY AUTOINCREMENT
- `project_no` TEXT
- `employee_name` TEXT NOT NULL
- `resource_group` TEXT
- `task_name` TEXT NOT NULL
- `task_description` TEXT
- `is_active` INTEGER DEFAULT 1
- `updated_at` TEXT DEFAULT date('now')
- `hours` REAL DEFAULT 0
- `rate` REAL DEFAULT 0
- `total` REAL DEFAULT 0
- Unique constraint: `(project_no, employee_name, resource_group)`

#### 8) plan_tasks
- `id` INTEGER PRIMARY KEY AUTOINCREMENT
- `project_id` INTEGER NOT NULL (FK -> projects.id, CASCADE)
- `task_name` TEXT NOT NULL
- `cost_type` TEXT NOT NULL DEFAULT 'Direct cost'
- `resource_group` TEXT DEFAULT ''
- `employees` TEXT DEFAULT ''
- `sort_order` INTEGER DEFAULT 0
- `is_active` INTEGER DEFAULT 1
- `created_at` TEXT DEFAULT datetime('now')

#### 9) plan_values
- `id` INTEGER PRIMARY KEY AUTOINCREMENT
- `task_id` INTEGER NOT NULL (FK -> plan_tasks.id, CASCADE)
- `col_key` TEXT NOT NULL
- `value` REAL DEFAULT 0
- `updated_at` TEXT DEFAULT datetime('now')
- `updated_by` TEXT DEFAULT ''
- Unique constraint: `(task_id, col_key)`

#### 10) plan_columns
- `id` INTEGER PRIMARY KEY AUTOINCREMENT
- `project_id` INTEGER NOT NULL (FK -> projects.id, CASCADE)
- `col_key` TEXT NOT NULL
- `col_label` TEXT NOT NULL
- `col_type` TEXT DEFAULT 'custom'
- `sort_order` INTEGER DEFAULT 100
- Unique constraint: `(project_id, col_key)`

#### 11) plan_baselines
- `id` INTEGER PRIMARY KEY AUTOINCREMENT
- `project_id` INTEGER NOT NULL (FK -> projects.id, CASCADE)
- `baseline_name` TEXT NOT NULL
- `created_at` TEXT DEFAULT datetime('now')
- `created_by` TEXT DEFAULT ''
- `snapshot_json` TEXT NOT NULL
- Unique constraint: `(project_id, baseline_name)`

#### 12) plan_audit_log
- `id` INTEGER PRIMARY KEY AUTOINCREMENT
- `project_id` INTEGER NOT NULL
- `task_id` INTEGER
- `task_name` TEXT
- `col_key` TEXT
- `old_value` TEXT
- `new_value` TEXT
- `action` TEXT DEFAULT 'update'
- `changed_at` TEXT DEFAULT datetime('now')
- `changed_by` TEXT DEFAULT ''

#### 13) plan_user_preferences
- `id` INTEGER PRIMARY KEY AUTOINCREMENT
- `project_id` INTEGER NOT NULL (FK -> projects.id, CASCADE)
- `user_name` TEXT NOT NULL
- `pref_key` TEXT NOT NULL
- `pref_value` TEXT NOT NULL
- `updated_at` TEXT DEFAULT datetime('now')
- Unique constraint: `(project_id, user_name, pref_key)`

### Schema update rule
- The source of truth is `db.py:init_db()` plus its migration blocks.
- Whenever any table/column/constraint/migration changes in `db.py`, update this Data Schema section in the same change set.

## Operational Notes
- Baseline transfer to external planning systems is currently manual by design.
- The app performs lightweight schema migration in db.init_db() for backward compatibility.
- The database is local SQLite; back up budget_planner.db regularly.

## Maintenance Policy

This README is the living documentation for the solution.

Any business logic change or other important behavior change must include a README update in the same commit/change set.

When new functionality is implemented, update at minimum:
1. Current Core Features
2. Repository Structure (if files/folders changed)
3. Data Schema (if schema changed)
4. Operational Notes (if workflow changed)
5. Change Log

## Change Log

### 2026-05-11
- Expanded README from high-level data model list to full Data Schema documentation.
- Documented table-level relationships, keys, constraints, and columns for all current SQLite tables.
- Added explicit schema maintenance rule: update README Data Schema whenever `db.py:init_db()` or migrations change.

### 2026-04-24
- Added initial project README with architecture, setup, feature map, and maintenance policy.
- Documented Budget Planning enhancements:
  - Task-based planning with baselines and audit trail
  - Dynamic columns
  - Annual distribution support
  - Rate/Hours driven annual auto-calculation and month distribution
- Documented Actuals and labour mapping workflow updates.

## Next Documentation Updates (template)

When updating this solution, append a new entry here:

```text
### YYYY-MM-DD
- Summary of functional change
- UI changes
- Database/schema changes
- Migration or operational impacts
```
