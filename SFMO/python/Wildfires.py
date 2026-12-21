"""
NERIS Wildfire (INFORM) Export
------------------------------
Pulls every outside fire incident (any incident type under FIRE||OUTSIDE_FIRE)
for one department or every registered department in a state, joins each one
to its Incident Analysis, and writes a single Excel sheet with one row per
incident:

  - incident, location and location-use fields
  - the incident's outside fire detail (acres, cause, water supply, ...)
  - every weather field, including air quality and pollen
  - the Incident Analysis base fields and full outside fire (wildfire) module,
    with the ignition point as X/Y
"""
import sys
import os
import re
import json
import math
import traceback
from getpass import getpass
from datetime import datetime, timedelta, timezone


DEFAULT_EXPORT_DIR = os.path.join(os.path.expanduser("~"), "Documents", "NERIS Exports")
MAX_WORKERS        = 8

OUTSIDE_FIRE_TYPES = [
    "FIRE||OUTSIDE_FIRE||CONSTRUCTION_WASTE",
    "FIRE||OUTSIDE_FIRE||DUMPSTER_OUTDOOR_CONTAINER_FIRE",
    "FIRE||OUTSIDE_FIRE||OTHER_OUTSIDE_FIRE",
    "FIRE||OUTSIDE_FIRE||OUTSIDE_TANK_FIRE",
    "FIRE||OUTSIDE_FIRE||TRASH_RUBBISH_FIRE",
    "FIRE||OUTSIDE_FIRE||UTILITY_INFRASTRUCTURE_FIRE",
    "FIRE||OUTSIDE_FIRE||VEGETATION_GRASS_FIRE",
    "FIRE||OUTSIDE_FIRE||WILDFIRE_URBAN_INTERFACE",
    "FIRE||OUTSIDE_FIRE||WILDFIRE_WILDLAND",
]
OUTSIDE_FIRE_PREFIX = "FIRE||OUTSIDE_FIRE"

_THIS_YEAR = datetime.now().year
DATE_RANGE_OPTIONS = [
    "All Records",
    "Occurred Today",
    "Occurred Yesterday",
    "Occurred Last 7 Days",
    "Occurred Last 30 Days",
    "Occurred Last 90 Days",
    f"Occurred in {_THIS_YEAR}",
    f"Occurred in {_THIS_YEAR - 1}",
    "Custom Date Range",
    "Modified Since (update existing set)",
]
MODIFIED_SINCE_OPTION = "Modified Since (update existing set)"

LAST_MODIFIED_RE = re.compile(
    r"^(before|after)\(((\d{1,3}[yMdhms])|((19|20)\d{2}-\d{2}-\d{2}"
    r"T\d{2}:\d{2}:\d{2}(\.\d+)?((\+|\-)\d{2}:\d{2})?))\)$"
)

# Fields from the API models (neris-api-client 1.6.0). Fixed lists so every
# column appears in the output even when no incident reports it.
WEATHER_FIELDS = [
    "timestamp", "main", "description", "temp", "dew_point", "feels_like",
    "pressure", "humidity", "temp_min", "temp_max", "heat_index", "windchill",
    "visibility", "wind_speed", "wind_deg", "cloud_percent", "rain_accum_1h",
    "snow_vol_1h", "day_part",
    "air_quality_co", "air_quality_o3", "air_quality_no2", "air_quality_so2",
    "air_quality_pm2_5", "air_quality_pm10", "air_quality_us_epa_index",
    "air_quality_gb_defra_index",
    "pollen_hazel", "pollen_alder", "pollen_birch", "pollen_oak",
    "pollen_grass", "pollen_mugwort", "pollen_ragweed",
]

IA_OUTSIDE_FIRE_FIELDS = [
    ("incident_name",            "IA Wildfire Incident Name"),
    ("incident_start",           "IA Wildfire Start"),
    ("incident_end",             "IA Wildfire End"),
    ("acres_burned",             "IA Acres Burned"),
    ("open_burning",             "IA Open Burning"),
    ("minor_involved",           "IA Minor Involved"),
    ("violated_local_ordinance", "IA Violated Local Ordinance"),
    ("incident_complexity",      "IA Incident Complexity"),
    ("general_cause",            "IA General Cause"),
    ("cause",                    "IA Cause"),
    ("heat_sources",             "IA Heat Sources"),
    ("contributing_activities",  "IA Contributing Activities"),
    ("fuel_group",               "IA Fuel Group"),
    ("fuel_arrangement",         "IA Fuel Arrangement"),
    ("fuel_size",                "IA Fuel Size"),
    ("fuel_distribution",        "IA Fuel Distribution"),
    ("relative_position",        "IA Relative Position"),
    ("fire_aspect",              "IA Fire Aspect"),
    ("rate_of_spread",           "IA Rate of Spread"),
    ("elevation",                "IA Elevation"),
    ("flame_length",             "IA Flame Length"),
]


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
            dt = dt.astimezone()
        expr = f"after({dt.replace(microsecond=0).isoformat()})"
    return expr if LAST_MODIFIED_RE.match(expr) else None


def ask(prompt, default=None, required=True):
    suffix = f" [{default}]" if default not in (None, "") else ""
    while True:
        value = input(f"{prompt}{suffix}: ").strip()
        if value:
            return value
        if default not in (None, ""):
            return str(default)
        if not required:
            return ""
        print("  A value is required.")


def ask_choice(title, options, default=1):
    print(f"\n{title}")
    for i, opt in enumerate(options, 1):
        print(f"  {i}. {opt}")
    while True:
        choice = ask("Select option", default)
        if choice.isdigit() and 1 <= int(choice) <= len(options):
            return options[int(choice) - 1]
        print("  Invalid selection, try again.")


def ask_date(prompt):
    while True:
        value = ask(f"{prompt} (YYYY-MM-DD)")
        try:
            return datetime.strptime(value, "%Y-%m-%d").date()
        except ValueError:
            print("  Invalid format, use YYYY-MM-DD.")


def prompt_config():
    print("\n" + "=" * 60)
    print("  NERIS Wildfire (INFORM) Export")
    print("=" * 60)

    print("\n── Credentials ──────────────────────────────────")
    username = ask("NERIS Email")
    password = ""
    while not password:
        password = getpass("NERIS Password: ", echo_char="*")
        if not password:
            print("  A value is required.")

    print("\n── Query Parameters ─────────────────────────────")
    scope = ask_choice("Scope:", [
        "Single department (NERIS Entity ID)",
        "Whole state (all registered departments)",
    ])
    entity_id = state_code = None
    if scope.startswith("Single"):
        while True:
            entity_id = ask("NERIS Entity ID (e.g. FD47189720)").upper()
            if re.fullmatch(r"(FD|FM|FA|VN)\d{8}", entity_id):
                break
            print("  That doesn't look like a NERIS Entity ID (e.g. FD47189720).")
    else:
        while True:
            state_code = ask("State Code (e.g. TN, VA, MI)").upper()
            if re.fullmatch(r"[A-Z]{2}", state_code):
                break
            print("  Use the 2-letter state code.")

    range_type = ask_choice("Date Range Options:", DATE_RANGE_OPTIONS)

    start_date = end_date = None
    if range_type == "Custom Date Range":
        while True:
            start_date = ask_date("Start date")
            end_date   = ask_date("End date")
            if start_date <= end_date:
                break
            print("  Start date is after end date, try again.")

    last_modified = None
    if range_type == MODIFIED_SINCE_OPTION:
        print("\nPull incidents created or changed since when?")
        print("  e.g. 7d (last 7 days), 12h, 2M (2 months), 2026-11-01,")
        print("  or the timestamp printed at the end of a previous run")
        while True:
            last_modified = build_last_modified(ask("Modified since"))
            if last_modified:
                break
            print("  Not recognized, try again.")
        print(f"  Filter: last_modified = {last_modified}")

    print("\n── Output ───────────────────────────────────────")
    export_dir = os.path.expanduser(ask("Save exports to folder", DEFAULT_EXPORT_DIR))

    return {
        "username":      username,
        "password":      password,
        "entity_id":     entity_id,
        "state_code":    state_code,
        "range_type":    range_type,
        "start_date":    start_date,
        "end_date":      end_date,
        "last_modified": last_modified,
        "export_dir":    export_dir,
    }


def calculate_date_range(range_type, start_date=None, end_date=None):
    """Return (call_create_start, call_create_end) as UTC-aware datetimes."""
    now   = datetime.now(tz=timezone.utc)
    today = now.replace(hour=0, minute=0, second=0, microsecond=0)

    if range_type == "Occurred Today":
        return today, None
    if range_type == "Occurred Yesterday":
        yesterday = today - timedelta(days=1)
        return yesterday, yesterday.replace(hour=23, minute=59, second=59)
    if range_type == "Occurred Last 7 Days":
        return today - timedelta(days=7), None
    if range_type == "Occurred Last 30 Days":
        return today - timedelta(days=30), None
    if range_type == "Occurred Last 90 Days":
        return today - timedelta(days=90), None
    if range_type.startswith("Occurred in "):
        year = int(range_type.split()[-1])
        return (datetime(year, 1, 1, 0, 0, 0, tzinfo=timezone.utc),
                datetime(year, 12, 31, 23, 59, 59, tzinfo=timezone.utc))
    if range_type == "Custom Date Range" and start_date and end_date:
        return (datetime.combine(start_date, datetime.min.time(), tzinfo=timezone.utc),
                datetime.combine(end_date, datetime.max.time().replace(microsecond=0),
                                 tzinfo=timezone.utc))
    return None, None


def _response_json(res):
    """The NERIS client returns a dict on success, but on an HTTP error it
    prints the error and returns the raw response instead of raising. Turn
    that into a real exception so a failed request isn't mistaken for an
    empty (or last) page."""
    if isinstance(res, dict):
        return res
    status = getattr(res, "status_code", None)
    if status is not None and status >= 400:
        detail = ""
        try:
            detail = res.text[:300]
        except Exception:
            pass
        raise RuntimeError(f"HTTP {status}: {detail}")
    if hasattr(res, "json"):
        return res.json()
    raise RuntimeError(f"Unexpected API response: {str(res)[:300]}")


def short_error(e):
    """One-line error text: collapses the nginx HTML page to 'HTTP 403
    Forbidden (gateway)' instead of printing the whole page."""
    msg = str(e)
    if "<html" in msg.lower():
        code = re.search(r"HTTP (\d{3})", msg)
        return f"HTTP {code.group(1) if code else '?'} Forbidden (gateway)"
    return msg.splitlines()[0][:200] if msg else repr(e)


def authenticate(username, password):
    from neris_api_client import NerisApiClient, Config
    from neris_api_client.config import GrantType

    print("\nConnecting to NERIS API...")
    client = NerisApiClient(Config(
        base_url="https://api.neris.fsri.org/v1",
        grant_type=GrantType.PASSWORD,
        username=username,
        password=password,
    ))

    print("\n" + "=" * 60)
    print("  CHECK YOUR EMAIL/PHONE FOR THE MFA CODE")
    print("=" * 60)

    try:
        res = client.health()
        status = getattr(res, "status_code", None)
        if status is not None and status >= 400:
            raise RuntimeError(f"HTTP {status}: {getattr(res, 'text', '')[:300]}")
    except Exception as e:
        sys.exit(f"✗ Authentication failed: {short_error(e)}")

    print("✓ Authentication successful!")
    return client


def get_department_incidents(client, neris_id_entity, call_create_start=None,
                             call_create_end=None, last_modified=None,
                             page_size=100, quiet=False):
    """Every outside fire incident for one department, all pages.

    The type filter is sent to the API (UNION = any type matches). Errors
    raise, so a failed page is never treated as the end of the data."""
    all_incidents = []
    next_cursor   = None
    page          = 0

    while True:
        page += 1
        kwargs = {
            "neris_id_entity":              neris_id_entity,
            "incident_types":               OUTSIDE_FIRE_TYPES,
            "incident_types_set_operation": "UNION",
            "geo_format":                   "geojson",
            "page_size":                    page_size,
        }
        if call_create_start: kwargs["call_create_start"] = call_create_start
        if call_create_end:   kwargs["call_create_end"]   = call_create_end
        if last_modified:     kwargs["last_modified"]     = last_modified
        if next_cursor:       kwargs["cursor"]            = next_cursor

        res   = _response_json(client.list_incidents(**kwargs))
        batch = res.get("incidents", []) or []
        all_incidents.extend(batch)
        if not quiet:
            print(f"  Page {page}: {len(batch)} (running total: {len(all_incidents)})")

        next_cursor = res.get("next_cursor")
        if not batch or not next_cursor:
            break
    return all_incidents


def get_department_analyses(client, neris_id_entity, last_modified=None,
                            page_size=100):
    """Every incident analysis for one department, all pages. Asks for
    GeoJSON so the ignition point has coordinates; if the endpoint rejects
    that parameter, retries without it."""
    analyses    = []
    next_cursor = None
    geo_ok      = True

    while True:
        params = {"neris_id_entity": neris_id_entity, "page_size": page_size}
        if geo_ok:        params["geo_format"]    = "geojson"
        if last_modified: params["last_modified"] = last_modified
        if next_cursor:   params["cursor"]        = next_cursor

        try:
            res = _response_json(client._call("get", "/incident_analysis", params=params))
        except RuntimeError as e:
            if geo_ok and ("HTTP 400" in str(e) or "HTTP 422" in str(e)):
                geo_ok = False
                continue
            raise

        batch = res.get("incident_analyses", []) or []
        analyses.extend(batch)
        next_cursor = res.get("next_cursor")
        if not batch or not next_cursor:
            break
    return analyses


def fetch_state_entities(client, state_code, page_size=100):
    """{ neris_id: name } for every registered entity in a state."""
    entities    = {}
    page_number = 1

    print(f"\nFetching registered entities for state: {state_code}")
    while True:
        try:
            res = _response_json(client.list_entities(
                state=state_code, page_size=page_size, page_number=page_number))
        except Exception as e:
            print(f"⚠ list_entities failed (page {page_number}): {e}")
            break

        batch = res.get("entities", []) or []
        if not batch:
            break
        for ent in batch:
            if ent.get("neris_id"):
                entities[ent["neris_id"]] = ent.get("name", "")

        total = res.get("total_count", 0)
        if len(entities) >= total or len(batch) < page_size:
            break
        page_number += 1

    print(f"  {len(entities)} registered departments")
    return entities


def run_parallel(label, eids, fn, entities):
    """Run fn(eid) for every department, 8 at a time. Returns
    (results_by_eid, failures) where failures is [(eid, error)]."""
    from concurrent.futures import ThreadPoolExecutor, as_completed

    results, failures, done = {}, [], 0
    print(f"\n{label} for {len(eids)} department(s) ({MAX_WORKERS} at a time)...")
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
        futures = {pool.submit(fn, eid): eid for eid in eids}
        for fut in as_completed(futures):
            eid = futures[fut]
            try:
                results[eid] = fut.result()
            except Exception as e:
                failures.append((eid, short_error(e)))
                print(f"  ⚠ {eid} ({entities.get(eid, '')}): {short_error(e)}")
            done += 1
            if done % 25 == 0 or done == len(eids):
                total = sum(len(v) for v in results.values())
                print(f"  {done}/{len(eids)} departments | {total} records so far")
    return results, sorted(failures)


def join_list(val):
    if isinstance(val, list):
        return "||".join(str(x) for x in val if x not in (None, ""))
    return val


def point_xy(point):
    """(x, y) from {'geometry': {...}}, a bare GeoJSON Point, or a
    FeatureCollection's first point. Blank if there is no usable point."""
    if not isinstance(point, dict):
        return "", ""
    geom = point.get("geometry") if isinstance(point.get("geometry"), dict) else point
    if geom.get("type") == "FeatureCollection":
        feats = geom.get("features") or []
        geom  = (feats[0].get("geometry") or {}) if feats else {}
    coords = geom.get("coordinates") if geom.get("type", "Point") == "Point" else None
    if isinstance(coords, list) and len(coords) >= 2:
        return coords[0], coords[1]
    return "", ""


def has_address(loc):
    return isinstance(loc, dict) and any(
        loc.get(k) for k in ("street", "number", "incorporated_municipality", "postal_code"))


def one_line_address(loc):
    street = " ".join(str(loc.get(k)) for k in (
        "number", "street_prefix_direction", "street_prefix", "street",
        "street_postfix", "street_postfix_direction") if loc.get(k))
    unit = " ".join(str(loc.get(k)) for k in ("unit_prefix", "unit_value") if loc.get(k))
    city = loc.get("incorporated_municipality") or loc.get("postal_community") or ""
    state_zip = " ".join(str(loc.get(k)) for k in ("state", "postal_code") if loc.get(k))
    return ", ".join(p for p in (street, unit, city, state_zip) if p)


def location_columns(inc):
    """Address with the same fallback as the other exports:
    base geocoded → base → dispatch geocoded → dispatch."""
    base     = inc.get("base") or {}
    dispatch = inc.get("dispatch") or {}
    base_loc = base.get("location") or {}
    disp_loc = dispatch.get("location") or {}
    base_geo = base_loc.get("geocoded_location") or {}
    disp_geo = disp_loc.get("geocoded_location") or {}

    for source, loc in (("base_location_geocoded", base_geo), ("base_location", base_loc),
                        ("dispatch_location_geocoded", disp_geo), ("dispatch_location", disp_loc)):
        if has_address(loc):
            break
    else:
        source, loc = "", {}

    x, y = point_xy(base_geo.get("point"))
    if x == "":
        x, y = point_xy(base.get("point"))
    if x == "":
        x, y = point_xy(disp_geo.get("point"))

    common = ((loc.get("additional_attributes") or {}).get("common_name")
              or (base_loc.get("additional_attributes") or {}).get("common_name") or "")
    county = loc.get("county") or base_geo.get("county") or disp_geo.get("county") or ""

    return {
        "Address":          one_line_address(loc),
        "Common Name":      common,
        "City":             loc.get("incorporated_municipality") or loc.get("postal_community") or "",
        "County":           county,
        "State":            loc.get("state", ""),
        "ZIP":              loc.get("postal_code", ""),
        "Place Type":       loc.get("place_type") or base_loc.get("place_type") or "",
        "X (Longitude)":    x,
        "Y (Latitude)":     y,
        "Location Source":  source,
    }


def incident_row(inc, dept_name):
    base     = inc.get("base") or {}
    dispatch = inc.get("dispatch") or {}
    types    = [t for t in (inc.get("incident_types") or []) if isinstance(t, dict)]
    type_codes = [t.get("type", "") for t in types]
    use      = base.get("location_use") or {}
    in_use   = use.get("in_use") or {}
    fire     = inc.get("fire_detail") or {}
    loc_det  = fire.get("location_detail") or {}
    outside  = loc_det if loc_det.get("type") == "OUTSIDE" else {}
    weather  = inc.get("weather") or {}

    row = {
        "Incident NERIS ID":        inc.get("neris_id", ""),
        "Department NERIS ID":      base.get("department_neris_id", ""),
        "Department Name":          dept_name,
        "Incident Number":          base.get("incident_number", ""),
        "Dispatch Incident Number": dispatch.get("incident_number", ""),
        "Call Create":              dispatch.get("call_create", ""),
        "Incident Status":          (inc.get("incident_status") or {}).get("status", ""),
        "Last Modified":            inc.get("last_modified", ""),
        "Incident Type 1":          type_codes[0] if len(type_codes) > 0 else "",
        "Incident Type 2":          type_codes[1] if len(type_codes) > 1 else "",
        "Incident Type 3":          type_codes[2] if len(type_codes) > 2 else "",
        "Primary Incident Type":    "||".join(t.get("type", "") for t in types if t.get("primary")),
        "Outside Fire Type(s)":     "||".join(c for c in type_codes if c.startswith(OUTSIDE_FIRE_PREFIX)),
    }
    row.update(location_columns(inc))
    row.update({
        "Location Use Type":        use.get("use_type", ""),
        "Location Secondary Use":   use.get("secondary_use", ""),
        "Location In Use":          in_use.get("in_use", ""),
        "Location Intended":        in_use.get("intended", ""),
        "Location Vacancy Cause":   use.get("vacancy_cause", ""),
        "Location Modifiers":       join_list(use.get("location_modifiers") or []),
        "People Present":           base.get("people_present", ""),
        "Displacement Count":       base.get("displacement_count", ""),
        "Outcome Narrative":        base.get("outcome_narrative", ""),
        "Fire Location Type":       loc_det.get("type", ""),
        "Acres Burned (Incident)":  outside.get("acres_burned", ""),
        "Cause (Incident)":         outside.get("cause", ""),
        "Violated Local Ordinance (Incident)": outside.get("violated_local_ordinance", ""),
        "Water Supply":             fire.get("water_supply", ""),
        "Investigation Needed":     fire.get("investigation_needed", ""),
        "Investigation Types":      join_list(fire.get("investigation_types") or []),
        "Suppression Appliances":   join_list(fire.get("suppression_appliances") or []),
    })
    for f in WEATHER_FIELDS:
        row[f"Weather {f}"] = weather.get(f, "")
    return row


def analysis_columns(ia):
    """IA columns for one analysis (or all blank when ia is None)."""
    ia     = ia or {}
    base   = ia.get("base") or {}
    of     = ia.get("outside_fire") or {}
    x, y   = point_xy(of.get("ignition_point"))
    row = {
        "IA NERIS ID":           ia.get("neris_id", ""),
        "IA Status":             (ia.get("incident_analysis_status") or {}).get("status", ""),
        "IA Last Modified":      ia.get("last_modified", ""),
        "IA Incident Number":    base.get("incident_number", ""),
        "IA Narrative":          base.get("narrative", ""),
        "IA Medical Response":   base.get("medical_response", ""),
        "IA Transport Impacted": base.get("transport_impacted", ""),
        "IA Human Factors":      join_list(base.get("human_factors") or []),
    }
    for key, header in IA_OUTSIDE_FIRE_FIELDS:
        row[header] = join_list(of.get(key, ""))
    row["IA Ignition Point X (Longitude)"] = x
    row["IA Ignition Point Y (Latitude)"]  = y
    row["IA Has Burn Polygon"] = "Y" if of.get("polygons") else ("N" if of else "")
    return row

ILLEGAL_CHARS_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
EXCEL_CELL_LIMIT = 32767


def sanitize(val):
    if isinstance(val, (list, tuple)):
        val = join_list(list(val)) if all(not isinstance(x, (dict, list)) for x in val) \
            else json.dumps(val, default=str)
    elif isinstance(val, dict):
        val = json.dumps(val, default=str) if val else ""
    elif val is None or (isinstance(val, float) and math.isnan(val)):
        return ""
    if isinstance(val, str):
        val = ILLEGAL_CHARS_RE.sub("", val)
        if len(val) > EXCEL_CELL_LIMIT:
            val = val[:EXCEL_CELL_LIMIT - 3] + "..."
    return val


def export_wildfire(incidents, analyses, dept_names, label, output_dir):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    by_incident = {}
    by_ia_id    = {}
    for ia in analyses:
        inc_id = (ia.get("base") or {}).get("neris_id_incident")
        if inc_id:
            by_incident[inc_id] = ia
        if ia.get("neris_id"):
            by_ia_id[ia["neris_id"]] = ia

    rows, matched = [], 0
    for inc in sorted(incidents, key=lambda i: str((i.get("dispatch") or {}).get("call_create", ""))):
        dept = (inc.get("base") or {}).get("department_neris_id", "")
        ia   = by_incident.get(inc.get("neris_id")) or by_ia_id.get(inc.get("incident_analysis_neris_id"))
        matched += bool(ia)
        row = incident_row(inc, dept_names.get(dept, ""))
        row.update(analysis_columns(ia))
        rows.append(row)

    headers = list(incident_row({}, "").keys()) + list(analysis_columns(None).keys())

    wb = Workbook()
    ws = wb.active
    ws.title = "Wildfire INFORM"
    ws.append(headers)
    for r in rows:
        ws.append([sanitize(r.get(h, "")) for h in headers])

    inc_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    ia_fill  = PatternFill(start_color="BF5B04", end_color="BF5B04", fill_type="solid")
    font     = Font(color="FFFFFF", bold=True, size=11)
    align    = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for cell in ws[1]:
        cell.fill      = ia_fill if str(cell.value).startswith("IA ") else inc_fill
        cell.font      = font
        cell.alignment = align

    for col_idx, header in enumerate(headers, 1):
        width = len(str(header))
        for row_num in range(2, min(ws.max_row + 1, 52)):
            val = ws.cell(row_num, col_idx).value
            if val not in (None, ""):
                width = max(width, len(str(val)))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(width + 2, 12), 60)

    ws.freeze_panes   = "B2"
    ws.auto_filter.ref = ws.dimensions

    os.makedirs(output_dir, exist_ok=True)
    stamp    = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = os.path.join(output_dir, f"neris_wildfire_inform_{label}_{stamp}.xlsx")
    try:
        wb.save(filename)
    except OSError as e:
        fallback = os.path.join(os.path.expanduser("~"), os.path.basename(filename))
        print(f"⚠ Couldn't save to {filename} ({e}); saving to {fallback} instead")
        wb.save(fallback)
        filename = fallback

    print(f"\n✓ Exported: {filename}")
    print(f"  Incidents                 : {len(rows)}")
    print(f"  With an incident analysis : {matched}")
    print(f"  Columns                   : {len(headers)}")
    return filename


def main():
    cfg    = prompt_config()
    client = authenticate(cfg["username"], cfg["password"])

    start, end    = calculate_date_range(cfg["range_type"], cfg["start_date"], cfg["end_date"])
    last_modified = cfg["last_modified"]
    run_started   = datetime.now().astimezone().replace(microsecond=0).isoformat()

    print("\nFilters:")
    print(f"  Incident types : any of the {len(OUTSIDE_FIRE_TYPES)} FIRE||OUTSIDE_FIRE types")
    if start:         print(f"  call_create >= {start:%Y-%m-%d %H:%M:%S} UTC")
    if end:           print(f"  call_create <= {end:%Y-%m-%d %H:%M:%S} UTC")
    if last_modified: print(f"  last_modified  = {last_modified}")
    if not (start or end or last_modified):
        print("  No date filter — retrieving all records")

    failures = []
    if cfg["state_code"]:
        entities = fetch_state_entities(client, cfg["state_code"])
        if not entities:
            sys.exit(f"✗ No registered entities found for state {cfg['state_code']}.")
        results, failures = run_parallel(
            "Fetching outside fire incidents", list(entities),
            lambda eid: get_department_incidents(
                client, eid, start, end, last_modified, quiet=True),
            entities)
        incidents = [i for v in results.values() for i in v]
        label     = cfg["state_code"]
        if failures and not results and all("403" in err for _, err in failures):
            sys.exit("✗ Every department returned HTTP 403. The login worked, so this "
                     "account isn't authorized to read incidents for this state's "
                     "departments (role or entity-set attachment). Ask the NERIS team "
                     "to check the account's state access.")
    else:
        eid = cfg["entity_id"]
        entities = {}
        try:
            entities[eid] = _response_json(client.get_entity(eid)).get("name", "")
            print(f"\nDepartment: {entities[eid]}")
        except Exception as e:
            entities[eid] = ""
            print(f"  Could not fetch department name: {e}")
        print(f"\nFetching outside fire incidents for {eid}...")
        try:
            incidents = get_department_incidents(client, eid, start, end, last_modified)
        except Exception as e:
            if "403" not in str(e):
                traceback.print_exc()
            sys.exit(f"✗ Incident pull failed: {short_error(e)}")
        label = eid

    before    = len(incidents)
    incidents = [i for i in incidents if any(
        str((t or {}).get("type", "")).startswith(OUTSIDE_FIRE_PREFIX)
        for t in (i.get("incident_types") or []))]
    if len(incidents) != before:
        print(f"⚠ Removed {before - len(incidents)} non-outside-fire incident(s); "
              "the API type filter may not be applied.")
    print(f"\nOutside fire incidents: {len(incidents)}")

    if not incidents:
        print("⚠ No outside fire incidents found. No file written.")
        return


    dept_ids = sorted({(i.get("base") or {}).get("department_neris_id")
                       for i in incidents} - {None, ""})
    ia_results, ia_failures = run_parallel(
        "Fetching incident analyses", dept_ids,
        lambda d: get_department_analyses(client, d), entities)
    analyses = [a for v in ia_results.values() for a in v]
    print(f"  {len(analyses)} incident analyses retrieved")

    export_wildfire(incidents, analyses, entities, label, cfg["export_dir"])

    all_failures = failures + [(e, f"incident analyses: {m}") for e, m in ia_failures]
    if all_failures:
        print(f"\n⚠ {len(all_failures)} department pull(s) failed; that data is NOT in the export:")
        for eid, err in all_failures:
            print(f"    {eid} ({entities.get(eid, '')}): {err}")

    print("\nTo pull only incidents created or changed after this run, next time choose")
    print(f'"{MODIFIED_SINCE_OPTION}" and enter:')
    print(f"  {run_started}")

    print("\n" + "=" * 60)
    print("  PROCESS COMPLETE")
    print("=" * 60)


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nCancelled.")
