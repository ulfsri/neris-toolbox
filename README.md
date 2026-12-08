# neris-toolbox
Scripts that help you access and use your NERIS data. 

These scripts leverage the NERIS API using the NERIS API Client (https://github.com/ulfsri/neris-api-client).

## Setup

Install [uv](https://docs.astral.sh/uv/getting-started/installation/):

```bash
# macOS / Linux
curl -LsSf https://astral.sh/uv/install.sh | sh

# Windows (PowerShell)
powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"
```

Then, from the repo root, install Python 3.14 and the pinned dependencies (`pyproject.toml` / `uv.lock`):

```bash
uv sync
```

## Running a script

Run any script from the repo root with `uv run`; the scripts prompt for everything they need:

```bash
uv run python fire-departments/python/IncidentPull.py
```

## Scripts

### `fire-departments/python/` (single department)

- `IncidentPull.py` – exports a department's incidents to Excel
- `YearlyIncidentSummary.py` – yearly incident counts by type and discipline for one department
- `AFGReport.py` – combined NFIRS + NERIS incident summary workbook for AFG grants

### `FA/` (federal agencies, entity-set auth)

- `IncidentPull.py` – exports incidents for all departments in your entity set
- `ActivityReport.py` – month-by-month incident counts per department in your entity set
- `DepartmentsAndUsers.py` – roster of departments and users in your entity set

### `SFMO/python/` (state-level)

- `IncidentPull.py` – exports incidents for all departments in a state
- `Incidents_With_IA.py` – exports incidents for one department or a state, with incident analyses
- `IncidentsPull_CountyFilter.py` – exports a state's incidents filtered to one county
- `IncidentsLite.py` – lightweight state incident export filtered by incident type
- `StateActivityReport.py` – pivot of incident and no-activity report counts by department and month
- `UsersandDepts.py` – roster of a state's departments and users
- `StationsUnits.py` – CSV of every station and apparatus unit in a state
- `casualties.py` – one row per casualty for incidents of selected fire types

### `SFMO/python/client-credentials/` (API client ID/secret instead of user login)

- `IncidenPull.py` – incident export for a department or state
- `Incidents_IncidentAnalysis.py` – the same export, plus incident analyses
- `stateactivity.py` – monthly incident count pivot for a state 
