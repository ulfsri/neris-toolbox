"""
NERIS Incident Export Tool
--------------------------
Fetches incidents from the NERIS API for either a single department or every
registered department in a state, and exports them to a formatted Excel file
with Overview, Raw Data, and (if applicable) Casualty & Rescue sheets.

Set the values in the CONFIGURATION section below to run without prompts.
Anything left blank is asked for when the script runs.

Optional environment variable:
    NERIS_SSL_VERIFY   path to a CA bundle if you're behind a TLS-inspecting
                       proxy (e.g. a corporate network)
"""

import sys
import subprocess
import os
import copy
import re
import traceback
import json
import math
from datetime import datetime, timedelta, timezone


# ═════════════════════════════════════════════════════════════
#  CONFIGURATION
#  Fill these in to run unattended. Leave any value as "" to be
#  prompted for it when the script runs.
# ═════════════════════════════════════════════════════════════

# Credentials. Reads environment variables by default; you can paste values in directly, but then don't share or commit this file.
CLIENT_ID     = os.getenv("NERIS_CLIENT_ID", "")
CLIENT_SECRET = os.getenv("NERIS_CLIENT_SECRET", "")

# Scope: fill in ONE of these.
ENTITY_ID  = ""   # single department, e.g. "FD47189720"
STATE_CODE = ""   # whole state, e.g. "TN"

# Date range. One of:
#   "All Records", "Occurred Today", "Occurred Yesterday", "Occurred Last 7 Days", "Occurred Last 30 Days", "Occurred Last 90 Days",
#   "Occurred in 2025", "Custom Date Range", "Modified Since (update existing set)"
DATE_RANGE = ""
START_DATE = ""   # "YYYY-MM-DD", only used with "Custom Date Range"
END_DATE   = ""   # "YYYY-MM-DD", only used with "Custom Date Range"

# Only used with "Modified Since (update existing set)". Pulls incidents created OR changed since this point, using the API's last_modified filter.
# Accepts any of:
#   "7d" -- relative: 7 days ago until now
#   (units: y years, M months, d days, h hours, m minutes, s seconds)
#   "2026-11-01"                 since midnight on that date (your local time)
#   "2026-11-01T08:30:00-06:00"  since an exact timestamp; each run prints one you can paste here for the next update "after(...)" / "before(...)" raw API expression, passed through as-is
MODIFIED_SINCE = ""

# Output and performance
EXPORT_DIR  = os.path.join(os.path.expanduser("~"), "Documents", "NERIS Exports")
MAX_WORKERS = 8   

# ═════════════════════════════════════════════════════════════


def ensure_dependencies():
    def pip_install(*packages):
        subprocess.run(
            [sys.executable, "-m", "pip", "install", *packages, "--quiet"],
            check=True
        )

    try:
        import pandas   # noqa
        import openpyxl # noqa
    except ImportError:
        print("Installing pandas and openpyxl...")
        pip_install("pandas", "openpyxl")
        print("✓ pandas and openpyxl installed")

    try:
        from neris_api_client import NerisApiClient  # noqa
        print("✓ Dependencies ready")
    except ImportError:
        print("Installing neris-api-client...")
        pip_install("neris-api-client")
        print("✓ neris-api-client installed")

DATE_RANGE_OPTIONS = [
    "All Records",
    "Occurred Today",
    "Occurred Yesterday",
    "Occurred Last 7 Days",
    "Occurred Last 30 Days",
    "Occurred Last 90 Days",
    "Occurred in 2025",
    "Custom Date Range",
    "Modified Since (update existing set)",
]
MODIFIED_SINCE_OPTION = "Modified Since (update existing set)"

# Pattern the NERIS API enforces for the last_modified query parameter
LAST_MODIFIED_RE = re.compile(
    r"^(before|after)\(((\d{1,3}[yMdhms])|((19|20)\d{2}-\d{2}-\d{2}"
    r"T\d{2}:\d{2}:\d{2}(\.\d+)?((\+|\-)\d{2}:\d{2})?))\)$"
)


def build_last_modified(value):
    """Turn '7d', '2026-11-01', an ISO timestamp, or a raw 'after(...)'
    expression into a valid last_modified filter. Returns None if invalid."""
    v = (value or "").strip()
    if not v:
        return None
    if v.startswith(("after(", "before(")):
        expr = v
    elif re.fullmatch(r"\d{1,3}[yMdhms]", v):
        expr = f"after({v})"
    else:
        try:
            dt = datetime.fromisoformat(v)
        except ValueError:
            return None
        if dt.tzinfo is None:
            dt = dt.astimezone()          # treat as this computer's local time
        expr = f"after({dt.replace(microsecond=0).isoformat()})"
    return expr if LAST_MODIFIED_RE.match(expr) else None


def _parse_date(value, label):
    try:
        return datetime.strptime(value.strip(), "%Y-%m-%d").date()
    except ValueError:
        sys.exit(f"✗ {label} '{value}' is not in YYYY-MM-DD format.")


def _prompt_date(label):
    while True:
        value = input(f"{label} (YYYY-MM-DD): ").strip()
        try:
            return datetime.strptime(value, "%Y-%m-%d").date()
        except ValueError:
            print("  Invalid format, use YYYY-MM-DD.")


def prompt_config():
    """Use the CONFIGURATION values, prompting only for blanks."""
    print("\n" + "=" * 60)
    print("  NERIS Incident Export Tool")
    print("=" * 60)

    # ── Credentials ──
    print("\n── Credentials ──────────────────────────────────")
    client_id     = CLIENT_ID.strip()
    client_secret = CLIENT_SECRET.strip()
    if client_id:
        print("Client ID:     (from config)")
    else:
        client_id = input("Client ID: ").strip()
    if client_secret:
        print("Client Secret: (from config)")
    else:
        print("Client Secret (note: characters will be visible):")
        client_secret = input("> ").strip()

    # ── Scope ──
    print("\n── Query Parameters ─────────────────────────────")
    entity_id  = ENTITY_ID.strip() or None
    state_code = STATE_CODE.strip().upper() or None

    if entity_id and state_code:
        sys.exit("✗ Set either ENTITY_ID or STATE_CODE in the config, not both.")
    if entity_id:
        print(f"Scope:       Single department {entity_id} (from config)")
    elif state_code:
        print(f"Scope:       Whole state {state_code} (from config)")
    else:
        print("Scope:")
        print("  1. Single department (NERIS Entity ID)")
        print("  2. Whole state (all registered departments)")
        while True:
            scope = input("Select scope [1]: ").strip() or "1"
            if scope in ("1", "2"):
                break
            print("  Invalid selection, try again.")
        if scope == "1":
            entity_id = input("NERIS Entity ID (e.g. FD26163151): ").strip()
        else:
            state_code = input("State Code (e.g. TN, VA, MI): ").strip().upper()

    # ── Date range ──
    range_type = DATE_RANGE.strip()
    if range_type:
        if range_type not in DATE_RANGE_OPTIONS:
            sys.exit(f"✗ DATE_RANGE '{range_type}' is not valid. "
                     f"Options: {', '.join(DATE_RANGE_OPTIONS)}")
        print(f"Date range:  {range_type} (from config)")
    else:
        print("\nDate Range Options:")
        for i, opt in enumerate(DATE_RANGE_OPTIONS, 1):
            print(f"  {i}. {opt}")
        while True:
            choice = input("Select option [1]: ").strip() or "1"
            if choice.isdigit() and 1 <= int(choice) <= len(DATE_RANGE_OPTIONS):
                range_type = DATE_RANGE_OPTIONS[int(choice) - 1]
                break
            print("  Invalid selection, try again.")

    last_modified = None
    if range_type == MODIFIED_SINCE_OPTION:
        if MODIFIED_SINCE.strip():
            last_modified = build_last_modified(MODIFIED_SINCE)
            if not last_modified:
                sys.exit(f"✗ MODIFIED_SINCE '{MODIFIED_SINCE}' is not valid. "
                         "Use e.g. '7d', '2026-11-01', or '2026-11-01T08:30:00-06:00'.")
        else:
            print("\nPull incidents created or changed since when?")
            print("  e.g. 7d (last 7 days), 12h, 2026-11-01, "
                  "or a timestamp from a previous run")
            while True:
                last_modified = build_last_modified(input("Modified since: "))
                if last_modified:
                    break
                print("  Not recognized, try again.")
        print(f"Filter:      last_modified = {last_modified}")

    start_date = end_date = None
    if range_type == "Custom Date Range":
        start_date = (_parse_date(START_DATE, "START_DATE") if START_DATE.strip()
                      else _prompt_date("Start date"))
        end_date   = (_parse_date(END_DATE, "END_DATE") if END_DATE.strip()
                      else _prompt_date("End date"))
        if start_date > end_date:
            sys.exit("✗ Start date is after end date.")
        print(f"Dates:       {start_date} to {end_date}")

    return (client_id, client_secret, entity_id, state_code,
            range_type, start_date, end_date, last_modified)


def calculate_date_range(range_type, start_date=None, end_date=None):
    """Return (call_create_start, call_create_end) as UTC-aware datetimes.

    Both values are passed directly to the API:
      call_create_start → API returns incidents where call_create >= this value
      call_create_end   → API returns incidents where call_create <= this value
    """
    now   = datetime.now(tz=timezone.utc)
    today = now.replace(hour=0, minute=0, second=0, microsecond=0)

    if range_type == "All Records":
        return None, None
    elif range_type == "Occurred Today":
        return today, None
    elif range_type == "Occurred Yesterday":
        yesterday = today - timedelta(days=1)
        return yesterday, yesterday.replace(hour=23, minute=59, second=59)
    elif range_type == "Occurred Last 7 Days":
        return today - timedelta(days=7), None
    elif range_type == "Occurred Last 30 Days":
        return today - timedelta(days=30), None
    elif range_type == "Occurred Last 90 Days":
        return today - timedelta(days=90), None
    elif range_type.startswith("Occurred in "):
        year = int(range_type.split()[-1])
        return (
            datetime(year, 1,  1,  0,  0,  0, tzinfo=timezone.utc),
            datetime(year, 12, 31, 23, 59, 59, tzinfo=timezone.utc),
        )
    elif range_type == "Custom Date Range" and start_date and end_date:
        start_dt = datetime.combine(start_date, datetime.min.time(), tzinfo=timezone.utc)
        end_dt   = datetime.combine(
            end_date, datetime.max.time().replace(microsecond=0), tzinfo=timezone.utc
        )
        return start_dt, end_dt

    return None, None

def authenticate(client_id, client_secret):
    from neris_api_client import NerisApiClient, Config
    from neris_api_client.config import GrantType

    print("\nConnecting to NERIS API...")
    client = NerisApiClient(
        Config(
            base_url="https://api.neris.fsri.org/v1",
            grant_type=GrantType.CLIENT_CREDENTIALS,
            client_id=client_id,
            client_secret=client_secret,
            # ssl_verify left unset: verifies certificates normally, or uses the
            # CA bundle path in NERIS_SSL_VERIFY if you're behind a proxy.
        )
    )

    try:
        client.list_incidents(page_size=1)
    except Exception as e:
        sys.exit(f"✗ Authentication failed: {e}")

    print("✓ Authentication successful!")
    return client


def get_department_incidents(client, neris_id_entity,
                              call_create_start=None, call_create_end=None,
                              max_incidents=None, page_size=100, quiet=False,
                              last_modified=None):
    """Fetch every incident for one department.

    quiet=True is used by the state workflow: no per-page output, and errors
    are raised (instead of printed) so the caller can record which
    departments failed.
    """
    all_incidents = []
    next_cursor   = None
    page_count    = 0

    def log(*args, **kwargs):
        if not quiet:
            print(*args, **kwargs)

    log(f"\nFetching incidents for: {neris_id_entity}")
    if call_create_start:
        log(f"  call_create >= {call_create_start:%Y-%m-%d %H:%M:%S}")
    if call_create_end:
        log(f"  call_create <= {call_create_end:%Y-%m-%d %H:%M:%S}")
    if last_modified:
        log(f"  last_modified = {last_modified}")
    if not call_create_start and not call_create_end and not last_modified:
        log("  No date filter — retrieving all records")

    while True:
        page_count += 1
        log(f"  Page {page_count}... ", end="", flush=True)

        kwargs = {"neris_id_entity": neris_id_entity, "page_size": page_size}
        if call_create_start: kwargs["call_create_start"] = call_create_start
        if call_create_end:   kwargs["call_create_end"]   = call_create_end
        if last_modified:     kwargs["last_modified"]     = last_modified
        if next_cursor:       kwargs["cursor"]             = next_cursor

        try:
            res = client.list_incidents(**kwargs)
            if not isinstance(res, dict):
                res = res.json()
        except Exception as e:
            if quiet:
                raise
            print(f"\n✗ Error on page {page_count}: {e}")
            traceback.print_exc()
            break

        incidents = res.get("incidents", [])
        if not incidents:
            log("empty page — done.")
            break

        all_incidents.extend(incidents)
        log(f"{len(incidents)} fetched  (running total: {len(all_incidents)})")

        if max_incidents and len(all_incidents) >= max_incidents:
            all_incidents = all_incidents[:max_incidents]
            log(f"✓ Reached max limit of {max_incidents}")
            break

        next_cursor = res.get("next_cursor")
        if not next_cursor:
            log("  No more pages.")
            break

    log(f"\n{'='*50}")
    log(f"Total incidents retrieved: {len(all_incidents)}")
    log(f"{'='*50}")
    return all_incidents


def fetch_state_entities(client, state_code, page_size=100):
    """Page through every registered entity in a state.

    Returns a dict { neris_id: name }.
    """
    all_entities = {}
    page_number  = 1

    print(f"\nFetching all registered entities for state: {state_code}")
    while True:
        print(f"  Page {page_number}... ", end="", flush=True)
        try:
            res = client.list_entities(state=state_code, page_size=page_size,
                                       page_number=page_number)
            if not isinstance(res, dict):
                res = res.json()
        except Exception as e:
            print(f"\n⚠ list_entities failed (page {page_number}): {e}")
            break

        batch = res.get("entities", [])
        if not batch:
            print("empty — done.")
            break

        for ent in batch:
            eid = ent.get("neris_id", "")
            if eid:
                all_entities[eid] = ent.get("name", "")

        print(f"retrieved {len(batch)} (total so far: {len(all_entities)})")

        total_count = res.get("total_count", 0)
        if len(all_entities) >= total_count or len(batch) < page_size:
            break
        page_number += 1

    print(f"\n{'='*50}")
    print(f"Total registered departments: {len(all_entities)}")
    print(f"{'='*50}")
    return all_entities


def get_state_incidents(client, entities, call_create_start=None,
                        call_create_end=None, max_workers=None,
                        last_modified=None):
    """Fetch incidents for every entity in parallel.

    Returns (all_incidents, failures) where failures is a list of
    (neris_id, error message) for departments whose pull failed.
    """
    from concurrent.futures import ThreadPoolExecutor, as_completed

    max_workers   = max_workers or MAX_WORKERS
    eids          = list(entities.keys())
    all_incidents = []
    dept_results  = {}
    completed     = 0

    print(f"\nFetching incidents for {len(eids)} departments "
          f"({max_workers} at a time)...")
    if call_create_start:
        print(f"  call_create >= {call_create_start:%Y-%m-%d %H:%M:%S}")
    if call_create_end:
        print(f"  call_create <= {call_create_end:%Y-%m-%d %H:%M:%S}")
    if last_modified:
        print(f"  last_modified = {last_modified}")
    if not call_create_start and not call_create_end and not last_modified:
        print("  No date filter — retrieving all records")
    print("  (progress every 25 departments)\n")

    def fetch_one(eid):
        return get_department_incidents(
            client, eid,
            call_create_start=call_create_start,
            call_create_end=call_create_end,
            last_modified=last_modified,
            quiet=True,
        )

    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        futures = {executor.submit(fetch_one, eid): eid for eid in eids}
        for future in as_completed(futures):
            eid = futures[future]
            try:
                incs = future.result()
                all_incidents.extend(incs)
                dept_results[eid] = {"count": len(incs), "error": ""}
            except Exception as e:
                dept_results[eid] = {"count": 0, "error": str(e)}
                print(f"  ⚠ {eid} ({entities.get(eid, '')}): {e}")

            completed += 1
            if completed % 25 == 0 or completed == len(eids):
                print(f"  {completed}/{len(eids)} departments | "
                      f"{len(all_incidents)} incidents so far")

    failures = sorted((eid, r["error"]) for eid, r in dept_results.items() if r["error"])
    print(f"\n{'='*50}")
    print(f"Total incidents retrieved: {len(all_incidents)}")
    if failures:
        print(f"⚠ {len(failures)} department(s) failed and are NOT in the export:")
        for eid, err in failures:
            print(f"    {eid} ({entities.get(eid, '')}): {err}")
    print(f"{'='*50}")
    return all_incidents, failures

def export_to_excel(incidents, client, department_id=None,
                    state_code=None, dept_names=None):
    """Export incidents to Excel.

    Single-department run: pass department_id (name is looked up).
    State run: pass state_code and dept_names {neris_id: name}.
    """
    import pandas as pd
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    if not incidents:
        print("⚠ No incidents to export.")
        return None

    timestamp  = datetime.now().strftime("%Y%m%d_%H%M%S")
    if state_code:
        dept_label = state_code
    elif department_id:
        dept_label = department_id.replace("FD", "")
    else:
        dept_label = "dept"
    output_dir = EXPORT_DIR
    os.makedirs(output_dir, exist_ok=True)
    filename   = os.path.join(output_dir, f"neris_incidents_{dept_label}_{timestamp}.xlsx")

    # Department name lookup: { neris_id: name }
    dept_names = dict(dept_names or {})
    if department_id and department_id not in dept_names:
        try:
            entity = client.get_entity(department_id)
            dept_names[department_id] = entity.get("name", "")
            print(f"Department: {dept_names[department_id]}")
        except Exception as e:
            print(f"  Could not fetch department name: {e}")

    def name_for(dept_id):
        return dept_names.get(dept_id, "") or dept_names.get(department_id or "", "")

    def extract_list_field(lst, key):
        if not lst or not isinstance(lst, list):
            return ""
        return "||".join(
            str(item.get(key, ""))
            for item in lst
            if isinstance(item, dict) and item.get(key)
        )

    def join_list(lst):
        if not lst or not isinstance(lst, list):
            return ""
        return "||".join(str(x) for x in lst if x)

    def get_coordinates_from_point(point_obj):
        """Extract (lat, lon) from a GeoJSON point geometry object."""
        if not point_obj or not isinstance(point_obj, dict):
            return None, None
        geometry = point_obj.get("geometry", {})
        if geometry and isinstance(geometry, dict):
            coords = geometry.get("coordinates", [])
            if coords and len(coords) >= 2:
                return coords[1], coords[0]   # GeoJSON is [lon, lat]
        return None, None

    def get_location_data(loc_dict, point_obj=None):
        """Return a flat dict of address fields from a location object."""
        if not loc_dict or not isinstance(loc_dict, dict):
            return {}
        lat, lon = get_coordinates_from_point(point_obj)
        return {
            "street_number": loc_dict.get("number", ""),
            "street_prefix": loc_dict.get("street_prefix_direction", ""),
            "street_name":   loc_dict.get("street", ""),
            "street_type":   loc_dict.get("street_postfix", ""),
            "street_suffix": loc_dict.get("street_postfix_direction", ""),
            "apartment":     loc_dict.get("unit_value", ""),
            "city":          loc_dict.get("incorporated_municipality", ""),
            "state":         loc_dict.get("state", ""),
            "zip_code":      loc_dict.get("postal_code", ""),
            "county":        loc_dict.get("county", ""),
            "latitude":      lat if lat is not None else "",
            "longitude":     lon if lon is not None else "",
            "census_tract":  "",
            "census_block":  "",
            "parcel_id":     "",
        }

    ILLEGAL_CHARS_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
    EXCEL_CELL_LIMIT = 32767

    def sanitize(val):
            # Lists / tuples: empty -> blank, simple values -> "a||b", nested -> JSON
            if isinstance(val, (list, tuple)):
                if not val:
                    return ""
                if all(not isinstance(x, (dict, list, tuple)) for x in val):
                    val = "||".join(str(x) for x in val if x not in (None, ""))
                else:
                    val = json.dumps(val, default=str)
            # Dicts: empty -> blank, otherwise JSON
            elif isinstance(val, dict):
                if not val:
                    return ""
                val = json.dumps(val, default=str)
            # NaN / None -> blank
            elif val is None or (isinstance(val, float) and math.isnan(val)):
                return ""

            if isinstance(val, str):
                val = ILLEGAL_CHARS_RE.sub("", val)
                if len(val) > EXCEL_CELL_LIMIT:
                    val = val[:EXCEL_CELL_LIMIT - 3] + "..."
            return val

    overview_rows = []
    for inc in incidents:
        base       = inc.get("base", {}) or {}
        dispatch   = inc.get("dispatch", {}) or {}
        status_obj = inc.get("incident_status", {}) or {}

        inc_types = inc.get("incident_types", []) or []
        type_list = [
            it.get("type", "")
            for it in inc_types
            if isinstance(it, dict) and it.get("type")
        ]

        overview_rows.append({
            "Incident NERIS ID":    inc.get("neris_id", ""),
            "Department/Entity ID": base.get("department_neris_id", ""),
            "Department Name":      name_for(base.get("department_neris_id", "")),
            "Incident Number":      base.get("incident_number", ""),
            "Call Date":            dispatch.get("call_create", ""),
            "Last Modified":        inc.get("last_modified", ""),
            "Incident Status":      status_obj.get("status", ""),
            "First Incident Type":  type_list[0] if len(type_list) > 0 else "",
            "Second Incident Type": type_list[1] if len(type_list) > 1 else "",
            "Third Incident Type":  type_list[2] if len(type_list) > 2 else "",
            "People Present":       base.get("people_present", ""),
            "Animals Rescued":      base.get("animals_rescued", ""),
            "Outcome Narrative":    base.get("outcome_narrative", ""),
            "Displacement Count":   base.get("displacement_count", ""),
            "Submitter Type":       inc.get("submitter_account_type", ""),
        })

    casualty_detail_rows = []
    processed = []

    for inc in copy.deepcopy(incidents):
        base     = inc.get("base", {}) or {}
        dispatch = inc.get("dispatch", {}) or {}
        dept_id  = base.get("department_neris_id", "")
        dept_name = name_for(dept_id)

        inc["department_name"]      = dept_name
        inc["department_neris_id"]  = dept_id
        inc["incident_number"]      = base.get("incident_number", "")
        inc["department_time_zone"] = (inc.get("department", {}) or {}).get("time_zone", "")

        # incident_types
        inc_types = inc.get("incident_types", []) or []
        inc["primary_incident_types"] = "||".join(
            it.get("type", "") for it in inc_types
            if isinstance(it, dict) and it.get("primary")
        )
        inc["other_incident_types"] = "||".join(
            it.get("type", "") for it in inc_types
            if isinstance(it, dict) and not it.get("primary")
        )
        inc.pop("incident_types", None)

        # special_modifiers
        inc["special_modifiers"] = extract_list_field(inc.get("special_modifiers", []), "type")

        # aids
        aids = inc.get("aids", []) or []
        inc["aid_types"]          = extract_list_field(aids, "aid_type")
        inc["aid_directions"]     = extract_list_field(aids, "aid_direction")
        inc["aid_department_ids"] = extract_list_field(aids, "department_neris_id")
        inc.pop("aids", None)

        # nonfd_aids
        inc["nonfd_aid_types"] = extract_list_field(inc.get("nonfd_aids", []), "type")
        inc.pop("nonfd_aids", None)

        # unit_responses
        units = inc.get("unit_responses", []) or []
        inc["unit_ids"]            = extract_list_field(units, "reported_unit_id")
        inc["unit_neris_ids"]      = extract_list_field(units, "unit_neris_id")
        inc["total_units"]         = len(units)
        inc["total_staffing"]      = sum(
            u.get("staffing", 0) or 0 for u in units if isinstance(u, dict)
        )
        inc["unit_response_modes"] = extract_list_field(units, "response_mode")
        inc.pop("unit_responses", None)

        # dispatch unit_responses & comments
        disp_units = dispatch.get("unit_responses", []) or []
        dispatch["disp_unit_ids"]       = extract_list_field(disp_units, "reported_unit_id")
        dispatch["disp_total_units"]    = len(disp_units)
        dispatch["disp_total_staffing"] = sum(
            u.get("staffing", 0) or 0 for u in disp_units if isinstance(u, dict)
        )
        dispatch.pop("unit_responses", None)

        comments = dispatch.get("comments", []) or []
        dispatch["comments_text"] = extract_list_field(comments, "comment")
        dispatch.pop("comments", None)

        # displacement_causes
        base["displacement_causes"] = join_list(base.get("displacement_causes", []))

        # Priority: base_geocoded → base → dispatch_geocoded → dispatch
        base_loc       = base.get("location", {}) or {}
        base_geo       = base_loc.get("geocoded_location", {}) or {}
        base_geo_point = base_geo.get("point", {}) if base_geo else {}

        disp_loc       = dispatch.get("location", {}) or {}
        disp_geo       = disp_loc.get("geocoded_location", {}) or {}
        disp_geo_point = disp_geo.get("point", {}) if disp_geo else {}

        location_source = ""
        final_location  = {}

        if base_geo and any(base_geo.values()):
            final_location  = get_location_data(base_geo, base_geo_point)
            location_source = "base_location_geocoded"
        elif base_loc and any(base_loc.values()):
            final_location  = get_location_data(base_loc)
            location_source = "base_location"
        elif disp_geo and any(disp_geo.values()):
            final_location  = get_location_data(disp_geo, disp_geo_point)
            location_source = "dispatch_location_geocoded"
        elif disp_loc and any(disp_loc.values()):
            final_location  = get_location_data(disp_loc)
            location_source = "dispatch_location"

        inc["location_source"] = location_source
        for field, value in final_location.items():
            inc[f"location_{field}"] = value

        # Remove original nested location objects to keep json_normalize clean
        base.pop("location", None)
        dispatch.pop("location", None)

        #parcel data
        parcel = inc.get('parcel', {}) or {}
        parcel_assessment = (parcel.get('summary', {}) or {}).get('assessment', {}) or {}
        inc['parcel_primary_year_built'] = parcel_assessment.get('primary_year_built', '')
        inc['parcel_primary_zoning'] = parcel_assessment.get('primary_zoning', '')
        inc['parcel_primary_use'] = parcel_assessment.get('primary_use', '')
        inc['parcel_primary_owner_occupied'] = parcel_assessment.get('primary_owner_occupied', '')
        inc['parcel_primary_assessment_land'] = parcel_assessment.get('primary_assessment_land', '')
        inc['parcel_computed_loss'] = parcel_assessment.get('computed_loss', '')
        inc.pop('parcel', None)
        
        # exposures
        exposures = inc.get("exposures", []) or []
        inc["exposure_count"]        = len(exposures)
        inc["exposure_damage_types"] = extract_list_field(exposures, "damage_type")
        inc.pop("exposures", None)

        # casualty_rescues
        casualties = inc.get("casualty_rescues", []) or []
        inc["casualty_count"]   = len(casualties)
        inc["casualty_types"]   = extract_list_field(casualties, "type")
        inc["casualty_ranks"]   = extract_list_field(casualties, "rank")
        inc["casualty_genders"] = extract_list_field(casualties, "gender")

        neris_id = inc.get("neris_id", "")
        for cas in casualties:
            if not isinstance(cas, dict):
                continue
            casualty_obj   = cas.get("casualty", {}) or {}
            injury         = casualty_obj.get("injury_or_noninjury", {}) or {}
            ff_details     = injury.get("ff_injury_details", {}) or {}
            rescue_obj     = cas.get("rescue", {}) or {}
            ffrescue       = rescue_obj.get("ffrescue_or_nonffrescue", {}) or {}
            removal        = ffrescue.get("removal_or_nonremoval", {}) or {}
            fire_removal   = removal.get("fire_removal", {}) or {}
            presence_known = rescue_obj.get("presence_known", {}) or {}
            mayday_obj     = rescue_obj.get("mayday", {}) or {}

            casualty_detail_rows.append({
                "Incident NERIS ID":    neris_id,
                "Department/Entity ID": dept_id,
                "Department Name":      dept_name,
                "Call Date":            dispatch.get("call_create", ""),
                "Type":                 cas.get("type", ""),
                "Rank":                 cas.get("rank", ""),
                "Years of Service":     cas.get("years_of_service", ""),
                "Birth Month Year":     cas.get("birth_month_year", ""),
                "Gender":               cas.get("gender", ""),
                "Race":                 cas.get("race", ""),
                "Injury Type":          injury.get("type", ""),
                "Injury Cause":         injury.get("cause", ""),
                "FF Unit NERIS ID":     ff_details.get("unit_neris_id", ""),
                "FF Reported Unit ID":  ff_details.get("reported_unit_id", ""),
                "FF Unit Continuity":   ff_details.get("unit_continuity", ""),
                "FF Incident Command":  ff_details.get("incident_command", ""),
                "FF Job Classification":ff_details.get("job_classification", ""),
                "FF Duty Type":         ff_details.get("duty_type", ""),
                "FF Action Type":       ff_details.get("action_type", ""),
                "FF Incident Stage":    ff_details.get("incident_stage", ""),
                "FF PPE Items":         join_list(ff_details.get("ppe_items", [])),
                "Rescue Type":          ffrescue.get("type", ""),
                "Rescue Actions":       join_list(ffrescue.get("actions", [])),
                "Rescue Impediments":   join_list(ffrescue.get("impediments", [])),
                "Removal Type":         removal.get("type", ""),
                "Removal Room Type":    removal.get("room_type", ""),
                "Removal Elevation Type": removal.get("elevation_type", ""),
                "Rescue Path Type":     removal.get("rescue_path_type", ""),
                "Gas Isolation":        removal.get("gas_isolation", ""),
                "Fire Removal Relative Suppression Time": fire_removal.get("relative_suppression_time", ""),
                "Presence Known Type":  presence_known.get("presence_known_type", ""),
                "Mayday":               mayday_obj.get("mayday", ""),
                "RIT Activated":        mayday_obj.get("rit_activated", ""),
                "Mayday Relative Suppression Time": mayday_obj.get("relative_suppression_time", ""),
            })

        inc.pop("casualty_rescues", None)

        # medical_details
        med = inc.get("medical_details", []) or []
        inc["med_report_ids"]             = extract_list_field(med, "patient_care_report_id")
        inc["med_evaluations"]            = extract_list_field(med, "patient_care_evaluation")
        inc["med_patient_statuses"]       = extract_list_field(med, "patient_status")
        inc["med_transport_dispositions"] = extract_list_field(med, "transport_disposition")
        inc.pop("medical_details", None)

        # electric_hazards
        elec = inc.get("electric_hazards", []) or []
        inc["electric_hazard_types"]         = extract_list_field(elec, "type")
        inc["electric_hazard_source_target"] = extract_list_field(elec, "source_or_target")
        inc.pop("electric_hazards", None)

        # powergen_hazards
        pgen = inc.get("powergen_hazards", []) or []
        inc["powergen_hazard_count"] = len(pgen)
        inc.pop("powergen_hazards", None)

        # fire_detail
        fire = inc.get("fire_detail", {}) or {}
        fire["investigation_types"]    = join_list(fire.get("investigation_types", []))
        fire["suppression_appliances"] = join_list(fire.get("suppression_appliances", []))

        # hazsit_detail chemicals
        hazsit = inc.get("hazsit_detail", {}) or {}
        chems  = hazsit.get("chemicals", []) or []
        hazsit["chemical_names"]       = extract_list_field(chems, "name")
        hazsit["chemical_dot_classes"] = extract_list_field(chems, "dot_class")
        hazsit.pop("chemicals", None)

        # alarm types
        sa_presence = (inc.get("smoke_alarm", {}) or {}).get("presence", {}) or {}
        sa_presence["alarm_types"] = join_list(sa_presence.get("alarm_types", []))

        fa_presence = (inc.get("fire_alarm", {}) or {}).get("presence", {}) or {}
        fa_presence["alarm_types"] = join_list(fa_presence.get("alarm_types", []))

        oa_presence = (inc.get("other_alarm", {}) or {}).get("presence", {}) or {}
        oa_presence["alarm_types"] = join_list(oa_presence.get("alarm_types", []))

        # fire_suppression suppression_types
        fs_presence = (inc.get("fire_suppression", {}) or {}).get("presence", {}) or {}
        supp_types  = fs_presence.get("suppression_types", []) or []
        fs_presence["suppression_types"] = (
            extract_list_field(supp_types, "type")
            if supp_types and isinstance(supp_types[0], dict)
            else join_list(supp_types)
        )

        # cooking_fire_suppression
        cfs_presence = (inc.get("cooking_fire_suppression", {}) or {}).get("presence", {}) or {}
        cfs_presence["suppression_types"] = join_list(cfs_presence.get("suppression_types", []))

        # actions_tactics
        at = inc.get("actions_tactics", {}) or {}
        an = at.get("action_noaction", {}) or {}
        an["actions"] = join_list(an.get("actions", []))

        processed.append(inc)

    df_raw = pd.json_normalize(processed, sep="_")

    exclude_cols = {
        "actions_tactics_last_modified", "actions_tactics_neris_uid",
        "base_location_geocoded_location_neris_uid", "base_location_neris_uid",
        "base_location_use_in_use_last_modified", "base_location_use_in_use_neris_uid",
        "base_location_use_neris_uid",
        "census_tract_incident_neris_id", "census_tract_last_modified", "census_tract_neris_uid",
        "cooking_fire_suppression_last_modified", "cooking_fire_suppression_neris_uid",
        "cooking_fire_suppression_presence_last_modified", "cooking_fire_suppression_presence_neris_uid",
        "csst_hazard_last_modified", "csst_hazard_neris_uid",
        "dispatch_last_modified", "dispatch_location_geocoded_location_neris_uid", "dispatch_neris_uid",
        "dispatch_tactic_timestamps_last_modified", "dispatch_tactic_timestamps_neris_uid",
        "fire_alarm_last_modified", "fire_alarm_neris_uid",
        "fire_alarm_presence_last_modified", "fire_alarm_presence_neris_uid",
        "fire_detail_last_modified", "fire_detail_neris_uid",
        "fire_suppression_last_modified", "fire_suppression_neris_uid",
        "fire_suppression_presence_last_modified", "fire_suppression_presence_neris_uid",
        "fire_suppression_presence_operation_type_effectiveness_last_modified",
        "fire_suppression_presence_operation_type_effectiveness_neris_uid",
        "fire_suppression_presence_operation_type_last_modified",
        "fire_suppression_presence_operation_type_neris_uid",
        "hazsit_detail_last_modified", "hazsit_detail_neris_uid",
        "incident_status_last_modified",
        "other_alarm_last_modified", "other_alarm_neris_uid",
        "other_alarm_presence_last_modified", "other_alarm_presence_neris_uid",
        "smoke_alarm_last_modified", "smoke_alarm_neris_uid",
        "smoke_alarm_presence_operation_alerted_failed_other_last_modified",
        "smoke_alarm_presence_operation_alerted_failed_other_neris_uid",
        "smoke_alarm_presence_operation_last_modified", "smoke_alarm_presence_operation_neris_uid",
        "tactic_timestamps_last_modified", "tactic_timestamps_neris_uid",
        "weather_last_modified", "weather_neris_uid",
        # Additional exclusions
        "department_time_zone",
        "base_neris_uid",
        "base_last_modified",
        "base_department_neris_id",
        "incident_status_created_by",
        "dispatch_location_neris_uid",
        "tactic_timestamps_command_established",
        "tactic_timestamps_completed_sizeup",
        "tactic_timestamps_suppression_complete",
        "tactic_timestamps_primary_search_begin",
        "tactic_timestamps_primary_search_complete",
        "tactic_timestamps_water_on_fire",
        "tactic_timestamps_fire_under_control",
        "tactic_timestamps_fire_knocked_down",
        "weather_incident_neris_id",
        "dispatch_tactic_timestamps_command_established",
        "dispatch_tactic_timestamps_completed_sizeup",
        "dispatch_tactic_timestamps_suppression_complete",
        "dispatch_tactic_timestamps_fire_under_control",
    }
    df_raw = df_raw.drop(columns=[c for c in exclude_cols if c in df_raw.columns])

    def reorder_columns(df):
        first_cols = [
            "department_neris_id",
            "department_name",
            "neris_id",
            "neris_uid",
            "incident_status_status",
        ]
        location_cols = [
            "location_source",
            "location_street_number",
            "location_street_prefix",
            "location_street_name",
            "location_street_type",
            "location_street_suffix",
            "location_apartment",
            "location_city",
            "location_state",
            "location_zip_code",
            "location_county",
            "location_latitude",
            "location_longitude",
            "location_census_tract",
            "location_census_block",
            "location_parcel_id",
        ]
        hazard_cols = [
            "electric_hazard_types",
            "electric_hazard_source_target",
            "powergen_hazard_count",
        ]

        existing_first    = [c for c in first_cols    if c in df.columns]
        existing_location = [c for c in location_cols if c in df.columns]
        existing_hazard   = [c for c in hazard_cols   if c in df.columns]
        pinned            = set(existing_first + existing_location + existing_hazard + ["last_modified"])
        middle_cols       = [c for c in df.columns if c not in pinned]

        final_order = existing_first + existing_location + middle_cols + existing_hazard
        if "last_modified" in df.columns:
            final_order.append("last_modified")

        return df[final_order]

    df_raw = reorder_columns(df_raw)

    def clean_df(df):
        drop = [
            col for col in df.columns
            if df[col].dropna().pipe(
                lambda s: s.empty or s.apply(
                    lambda x: x == "" or x == [] or str(x) == "[]"
                ).all()
            )
        ]
        return df.drop(columns=drop)

    df_overview   = clean_df(pd.DataFrame(overview_rows).astype(object).fillna(""))
    df_raw        = clean_df(df_raw)
    df_casualties = (
        clean_df(pd.DataFrame(casualty_detail_rows).astype(object).fillna(""))
        if casualty_detail_rows else pd.DataFrame()
    )

    print(f"  Overview:          {len(df_overview.columns)} columns")
    print(f"  Raw Data:          {len(df_raw.columns)} columns")
    print(f"  Casualty & Rescue: {len(df_casualties)} rows")

    def write_sheet(wb, df, name):
        ws      = wb.create_sheet(name)
        headers = list(df.columns)
        ws.append(headers)
        for _, row in df.iterrows():
            ws.append([sanitize(row[h]) for h in headers])

        fill  = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        font  = Font(color="FFFFFF", bold=True, size=11)
        align = Alignment(horizontal="center", vertical="center", wrap_text=True)

        for cell in ws[1]:
            cell.fill      = fill
            cell.font      = font
            cell.alignment = align

        for col_idx, header in enumerate(headers, 1):
            col_letter = get_column_letter(col_idx)
            max_len    = len(str(header))
            for row_num in range(2, min(ws.max_row + 1, 52)):
                val = ws.cell(row_num, col_idx).value
                if val:
                    max_len = max(max_len, len(str(val)))
            ws.column_dimensions[col_letter].width = min(max(max_len + 2, 12), 60)

        ws.freeze_panes = "A2"

    wb = Workbook()
    wb.remove(wb.active)
    write_sheet(wb, df_overview, "Overview")
    write_sheet(wb, df_raw,      "Raw Data")
    if not df_casualties.empty:
        write_sheet(wb, df_casualties, "Casualty & Rescue")

    try:
        wb.save(filename)
    except OSError as e:
        fallback = os.path.join(os.path.expanduser("~"), os.path.basename(filename))
        print(f"⚠ Couldn't save to {filename} ({e}); saving to {fallback} instead")
        wb.save(fallback)
        filename = fallback

    sheets = "Overview, Raw Data" + (", Casualty & Rescue" if not df_casualties.empty else "")
    print(f"\n✓ Exported: {filename}")
    print(f"  Incidents : {len(incidents)}")
    print(f"  Sheets    : {sheets}")
    return filename

def main():
    ensure_dependencies()

    (client_id, client_secret, entity_id, state_code,
     range_type, start_date, end_date, last_modified) = prompt_config()

    if not client_id or not client_secret:
        sys.exit("✗ Client ID and client secret are required.")
    if not entity_id and not state_code:
        sys.exit("✗ A NERIS Entity ID or a state code is required.")

    client = authenticate(client_id, client_secret)

    start_filter, end_filter = calculate_date_range(range_type, start_date, end_date)

    # Captured before fetching, so the next update can start from here
    # without missing anything changed while this run was in progress.
    run_started = datetime.now().astimezone().replace(microsecond=0).isoformat()

    if state_code:
        # State workflow: page through entities, then pull each NERIS ID
        entities = fetch_state_entities(client, state_code)
        if not entities:
            sys.exit(f"✗ No registered entities found for state {state_code}.")

        incidents, failures = get_state_incidents(
            client,
            entities,
            call_create_start=start_filter,
            call_create_end=end_filter,
            last_modified=last_modified,
        )
    else:
        incidents = get_department_incidents(
            client,
            entity_id,
            call_create_start=start_filter,
            call_create_end=end_filter,
            last_modified=last_modified,
        )

    if not incidents:
        print("⚠ No incidents found for the given parameters.")
    elif state_code:
        export_to_excel(incidents, client, state_code=state_code, dept_names=entities)
    else:
        export_to_excel(incidents, client, department_id=entity_id)

    print("\nTo pull only incidents created or changed after this run, next time use:")
    print(f'  DATE_RANGE     = "{MODIFIED_SINCE_OPTION}"')
    print(f'  MODIFIED_SINCE = "{run_started}"')
    if state_code and failures:
        print(f"  ⚠ {len(failures)} department(s) failed this run. Starting the next "
              "update from this timestamp would skip their earlier changes, so "
              "re-pull them separately or reuse this run's MODIFIED_SINCE.")

    print("\n" + "=" * 60)
    print("  PROCESS COMPLETE")
    print("=" * 60)


if __name__ == "__main__":
    main()
