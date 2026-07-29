"""
BRS1 CPT Staffing Engine
========================
Reads staffing from Staffing Board.xlsx on SharePoint,
CPT schedule from ATROPS, chute allocations from STEM,
bay info from SSP Dock, then assigns associates to chutes
fairly and publishes to GitHub.
"""

import json, re, os, sys, time, base64
from datetime import datetime, date
from pathlib import Path

# ── CONFIG ──────────────────────────────────────────────────────────────────

# SharePoint file ID from the URL
SHAREPOINT_FILE_ID = "30B32E80-4E77-4C50-804F-CCBB20DD3DC1"

# Fallback: local path if SharePoint unavailable
LOCAL_STAFFING_PATH = r"C:\Users\santojef\Desktop\Staffing Board.xlsx"

GITHUB_REPO = "santojef/brs1-cpt-staffing"
DATA_PATH   = "data/assignments.json"
LOCAL_OUT   = Path(__file__).parent / "data" / "assignments.json"

# Token: loaded from token.txt next to this script (never commit token.txt)
TOKEN_FILE  = Path(__file__).parent / "token.txt"

# M365 token file (written by m365_auth.py helper)
M365_TOKEN_FILE = Path(__file__).parent / "data" / "m365_token.json"

# Source URLs
URL_ATROPS = "https://atrops-web-eu.amazon.com/schedules/skeds_fc_view?utf8=%E2%9C%93&warehouse_id=BRS1&default=yes&commit=submit#fc_schedules_calendar_view"
URL_STEM   = "https://stem-eu.corp.amazon.com/sortcenter/equipmentmanagement/node/BRS1/equipment"
URL_SSP    = "https://trans-logistics-eu.amazon.com/ssp/dock/hrz/ob?"

# ── AREA CLASSIFICATION ──────────────────────────────────────────────────────

def chute_area(chute_id: str) -> str:
    """Map a chute ID to its FC area name."""
    c = chute_id.upper().strip()

    if re.match(r'^F-SP-(\d+)$', c):
        n = int(re.search(r'\d+$', c).group())
        if 1 <= n <= 50: return "SP Flat"

    if re.match(r'^F-B-(\d+)$', c):
        n = int(re.search(r'\d+$', c).group())
        if 1 <= n <= 46: return "West Flat"

    if re.match(r'^F-A-(\d+)$', c):
        n = int(re.search(r'\d+$', c).group())
        if 1 <= n <= 71:  return "Inner Flat"
        if 72 <= n <= 96: return "Inner Box"

    if re.match(r'^F-C-(\d+)$', c):
        n = int(re.search(r'\d+$', c).group())
        if 1 <= n <= 26: return "South Flat"

    if re.match(r'^BOX-A-(\d+)$', c):
        n = int(re.search(r'\d+$', c).group())
        if 1 <= n <= 5: return "Inner Box"

    if re.match(r'^BOX-B-(\d+)$', c):
        n = int(re.search(r'\d+$', c).group())
        if 1 <= n <= 12:  return "West Box"
        if 13 <= n <= 25: return "South Box"

    if re.match(r'^BOX-C-(\d+)$', c):
        n = int(re.search(r'\d+$', c).group())
        if 1 <= n <= 5: return "South Flat"

    if re.match(r'^BG-B-(\d+)$', c):
        return "Bag Chutes"

    return "Other"


# ── PROXIMITY MAP ─────────────────────────────────────────────────────────────

PROXIMITY = {
    "West Box":   ["Inner Flat", "Inner Box", "South Box", "West Flat"],
    "South Box":  ["South Flat", "Inner Flat", "Inner Box", "West Box"],
    "South Flat": ["South Box", "SP Flat"],
    "SP Flat":    [],
    "Inner Flat": ["Inner Box", "South Box", "West Box"],
    "Inner Box":  ["Inner Flat", "West Box"],
    "West Flat":  ["West Box"],
    "Bag Chutes": [],
    "Other":      [],
}

MAX_PER_ASSOCIATE = 3
MAX_WATER_SPIDER  = 4


# ── SHAREPOINT STAFFING READER ────────────────────────────────────────────────

def read_staffing_sharepoint(file_id: str) -> dict:
    """
    Read Staffing Board.xlsx from SharePoint via Microsoft Graph API.
    Uses the M365 token stored in data/m365_token.json.
    Returns staffing dict keyed by area name.
    """
    token = _get_m365_token()
    if not token:
        print("      [WARN] No M365 token — cannot read SharePoint")
        return {}

    try:
        import requests as req
        headers = {"Authorization": f"Bearer {token}"}

        # Get file content as xlsx bytes via Graph API
        url = f"https://graph.microsoft.com/v1.0/me/drive/items/{file_id}/content"
        r = req.get(url, headers=headers, timeout=30)
        if r.status_code != 200:
            print(f"      [WARN] SharePoint read failed: HTTP {r.status_code}")
            return {}

        # Write to temp file and parse with openpyxl
        tmp = Path(__file__).parent / "data" / "_staffing_tmp.xlsx"
        tmp.write_bytes(r.content)
        result = _parse_staffing_xlsx(str(tmp))
        tmp.unlink(missing_ok=True)
        return result

    except Exception as e:
        print(f"      [WARN] SharePoint read error: {e}")
        return {}


def _get_m365_token() -> str:
    """Load M365 access token from file."""
    if M365_TOKEN_FILE.exists():
        try:
            data = json.loads(M365_TOKEN_FILE.read_text())
            return data.get("access_token", "")
        except Exception:
            return ""
    return ""


def _parse_staffing_xlsx(path: str) -> dict:
    """
    Parse Staffing Board.xlsx and return staffing dict.
    Layout detected from live file:
      - Area headers appear in rows as uppercase labels e.g. "INNER BOX", "WEST BOX"
      - Associate names appear in cells below/beside their area header
      - "Water Spider" row is a named row
    """
    try:
        import openpyxl
    except ImportError:
        print("      [WARN] openpyxl not installed — run: pip install openpyxl")
        return {}

    wb = openpyxl.load_workbook(path, data_only=True)

    # Find the staffing sheet (not Associates)
    sheet_name = None
    for s in wb.sheetnames:
        if "staffing" in s.lower() or "shipping" in s.lower():
            sheet_name = s
            break
    if not sheet_name:
        sheet_name = wb.sheetnames[0]

    ws = wb[sheet_name]

    # Area keyword map — what text in a cell signals we're in that area
    AREA_KEYWORDS = {
        "Inner Box":    ["inner box"],
        "West Box":     ["west box"],
        "South Box":    ["south box"],
        "Inner Flat":   ["inner flat"],
        "West Flat":    ["west flat"],
        "South Flat":   ["south flat"],
        "SP Flat":      ["sp flat", "sp-flat"],
        "Bag Chutes":   ["bag chute", "bags"],
        "Water Spider": ["water spider"],
    }

    # Words to skip — these are labels/headers, not associate names
    SKIP_WORDS = {
        "inner", "outer", "west", "south", "north", "east", "box", "flat",
        "bags", "bag", "chute", "chutes", "sp", "water", "spider", "loading",
        "sorter", "team", "shipping", "critical", "role", "area", "manager",
        "kickout", "kickouts", "loaders", "loader", "voyager", "ebt", "cr",
        "cpt", "dwells", "tso", "pg", "mi", "vr", "carts", "dopler",
        "staffing", "board", "headcount", "current", "ship", "associates",
        "marshall", "marshalls", "clerk", "clerks", "lead", "leads",
        "indoor", "sorter", "arnold", "1", "2", "3", "4", "5", "6", "7",
        "8", "9", "0", "yes", "no", "n/a", ""
    }

    staffing = {area: [] for area in AREA_KEYWORDS}

    # Read all rows, tracking which area column each cell belongs to
    # The layout uses a multi-column grid where areas are side by side
    # Strategy: scan row by row; when we see an area header, note its column
    # Then associate names in subsequent rows at those columns belong to that area

    # First pass: find area header positions (row, col) -> area
    area_col_map = {}   # col_index -> area_name (active from that row onwards)
    area_start_row = {} # area -> row where header was found

    all_rows = list(ws.iter_rows(values_only=True))

    for row_idx, row in enumerate(all_rows):
        for col_idx, cell in enumerate(row):
            val = str(cell or "").strip().lower()
            for area, keywords in AREA_KEYWORDS.items():
                if any(kw == val for kw in keywords):
                    area_col_map[col_idx] = area
                    area_start_row[area] = row_idx
                    break

    # Second pass: collect names from cells in area columns, after their header row
    for row_idx, row in enumerate(all_rows):
        for col_idx, cell in enumerate(row):
            val = str(cell or "").strip()
            if not val:
                continue

            # Check if this column belongs to an area
            area = area_col_map.get(col_idx)
            if not area:
                # Also check adjacent columns (±1) for multi-column area blocks
                area = area_col_map.get(col_idx - 1) or area_col_map.get(col_idx + 1)
            if not area:
                continue

            # Must be after the area header row
            if row_idx <= area_start_row.get(area, 0):
                continue

            # Skip if it looks like a label, number, or known keyword
            val_lower = val.lower()
            if val_lower in SKIP_WORDS:
                continue
            if re.match(r'^\d+$', val):  # pure number
                continue
            if len(val) < 2:
                continue
            # Skip if it's another area header appearing in same row
            is_area_header = any(
                any(kw in val_lower for kw in kws)
                for kws in AREA_KEYWORDS.values()
            )
            if is_area_header:
                continue

            # Looks like an associate name — add it
            entry = {"login": val.lower().replace(" ", ""), "name": val}
            if entry["login"] not in [e["login"] for e in staffing[area]]:
                staffing[area].append(entry)

    return staffing


def read_staffing_local(path: str) -> dict:
    """Fallback: read staffing from local xlsx file."""
    if os.path.exists(path):
        return _parse_staffing_xlsx(path)
    return {}


# ── ASSIGNMENT ENGINE ─────────────────────────────────────────────────────────

def assign_chutes(cpt_time: str, chutes_by_sort: list, staffing: dict) -> list:
    """
    Assign associates to chutes fairly.
    Max 3 per associate per CPT slot (Water Spider: 4).
    Respects proximity map for overflow.
    """
    assign_count = {}

    ws_list = staffing.get("Water Spider", [])
    water_spider = ws_list[0] if ws_list else None

    def cap(login):
        return MAX_WATER_SPIDER if (water_spider and login == water_spider["login"]) else MAX_PER_ASSOCIATE

    def can_assign(login):
        return assign_count.get(login, 0) < cap(login)

    def get_available(area):
        pool = list(staffing.get(area, []))
        # SP Flat can also use Water Spider
        if area == "SP Flat" and water_spider:
            if not any(e["login"] == water_spider["login"] for e in pool):
                pool.append(water_spider)
        return [a for a in pool if can_assign(a["login"])]

    def pick_next(area):
        available = get_available(area)
        if not available and area not in ("SP Flat", "Bag Chutes"):
            for nearby in PROXIMITY.get(area, []):
                available = get_available(nearby)
                if available:
                    break
        if not available:
            return None, False
        available.sort(key=lambda a: (assign_count.get(a["login"], 0), a["name"]))
        chosen = available[0]
        # Is this person from the primary area or overflow?
        overflow = chosen not in staffing.get(area, [])
        return chosen, overflow

    result = []
    for run in chutes_by_sort:
        assigned_chutes = []
        for chute_id in run.get("chutes", []):
            area = chute_area(chute_id)
            assignee, overflow = pick_next(area)
            if assignee:
                assign_count[assignee["login"]] = assign_count.get(assignee["login"], 0) + 1
                assigned_chutes.append({
                    "id":       chute_id,
                    "area":     area,
                    "login":    assignee["login"],
                    "name":     assignee["name"],
                    "overflow": overflow
                })
            else:
                assigned_chutes.append({
                    "id":       chute_id,
                    "area":     area,
                    "login":    None,
                    "name":     None,
                    "overflow": False
                })

        result.append({
            "sort_code": run.get("sort_code", ""),
            "is_cpt":    run.get("is_cpt", True),
            "bay":       run.get("bay", ""),
            "area":      _dominant_area(assigned_chutes),
            "chutes":    assigned_chutes
        })

    return result


def _dominant_area(chutes):
    counts = {}
    for c in chutes:
        a = c.get("area", "Other")
        counts[a] = counts.get(a, 0) + 1
    return max(counts, key=counts.get) if counts else "Other"


# ── BROWSER DATA FETCHER ──────────────────────────────────────────────────────

def get_browser_cookies(url):
    try:
        import browser_cookie3
    except ImportError:
        return {}
    domain = re.search(r'https?://([^/]+)', url)
    if not domain: return {}
    domain = domain.group(1)
    for loader in [browser_cookie3.firefox, browser_cookie3.chrome, browser_cookie3.edge]:
        try:
            jar = loader(domain_name=domain)
            cookies = {c.name: c.value for c in jar}
            if cookies: return cookies
        except Exception:
            continue
    return {}


def fetch_page(url, cookies=None):
    try:
        import requests
        import urllib3
        urllib3.disable_warnings()
    except ImportError:
        return None
    headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}
    try:
        r = requests.get(url, headers=headers, cookies=cookies, timeout=30, verify=False)
        return r.text if r.status_code == 200 else None
    except Exception as e:
        print(f"      [WARN] Fetch failed {url}: {e}")
        return None


# ── PAGE PARSERS (Phase 3 — stubs ready for Tampermonkey data) ───────────────

def parse_atrops(html):
    """Parse ATROPS schedule. Returns [{"time": "20:30", "sort_code": "DBS2-ND"}]"""
    if not html or "Midway" in html[:200]:
        return []
    # TODO: fill in after Tampermonkey sends data
    return []

def parse_stem(html):
    """Parse STEM allocations. Returns {"DBS2-ND": ["F-A-01", ...]}"""
    if not html or len(html) < 10000:
        return {}
    # TODO: fill in after Tampermonkey sends data
    return {}

def parse_ssp(html):
    """Parse SSP dock. Returns {"DBS2-ND": {"bay": "42", "is_cpt": True}}"""
    if not html:
        return {}
    # TODO: fill in after Tampermonkey sends data — SSP is a SPA
    return {}


# ── GITHUB PUBLISHER ─────────────────────────────────────────────────────────

def publish_github(data, token, repo, path):
    try:
        import requests
        import urllib3
        urllib3.disable_warnings()
    except ImportError:
        print("      [ERR] requests not installed")
        return False

    api = f"https://api.github.com/repos/{repo}/contents/{path}"
    headers = {"Authorization": f"token {token}", "Accept": "application/vnd.github.v3+json"}

    sha = None
    try:
        r = requests.get(api, headers=headers, timeout=15)
        if r.status_code == 200:
            sha = r.json().get("sha")
    except Exception:
        pass

    content = base64.b64encode(json.dumps(data, indent=2).encode()).decode()
    body = {"message": f"BRS1 staffing update {datetime.now().strftime('%H:%M')}", "content": content}
    if sha:
        body["sha"] = sha

    try:
        r = requests.put(api, headers=headers, json=body, timeout=20)
        if r.status_code in (200, 201):
            print(f"      [OK] Published to GitHub — {repo}/{path}")
            return True
        else:
            print(f"      [ERR] GitHub API {r.status_code}: {r.text[:200]}")
            return False
    except Exception as e:
        print(f"      [ERR] GitHub publish failed: {e}")
        return False


# ── SAMPLE DATA ───────────────────────────────────────────────────────────────

SAMPLE_CPT_DATA = [
    {"time": "20:30", "runs": [
        {"sort_code": "DBS2-ND",  "is_cpt": True,  "bay": "42", "chutes": ["F-A-01","F-A-02","F-A-03","F-A-04","F-A-05"]},
        {"sort_code": "LCY8-MIX", "is_cpt": True,  "bay": "43", "chutes": ["F-B-01","F-B-02","F-B-03"]},
    ]},
    {"time": "21:00", "runs": [
        {"sort_code": "DBI7-ND",  "is_cpt": True,  "bay": "38", "chutes": ["BOX-B-01","BOX-B-02","BOX-B-03","BOX-B-04"]},
        {"sort_code": "MAN1-XD",  "is_cpt": False, "bay": "35", "chutes": ["BOX-B-05","BOX-B-06"]},
    ]},
    {"time": "22:00", "runs": [
        {"sort_code": "BHX4-ND",  "is_cpt": True,  "bay": "44", "chutes": ["F-SP-01","F-SP-02","F-SP-03"]},
        {"sort_code": "DBS2-XD",  "is_cpt": True,  "bay": "40", "chutes": ["F-C-01","F-C-02","F-C-03","F-C-04","F-C-05"]},
    ]},
    {"time": "04:45", "runs": [
        {"sort_code": "DBS2-ND",  "is_cpt": True,  "bay": "42", "chutes": ["F-A-10","F-A-11","F-A-12","F-A-13","BOX-A-01","BOX-A-02"]},
        {"sort_code": "LCY8-MIX", "is_cpt": True,  "bay": "43", "chutes": ["BOX-B-13","BOX-B-14","BOX-B-15"]},
    ]},
]


# ── MAIN ──────────────────────────────────────────────────────────────────────

def main():
    print("=" * 60)
    print("  BRS1 CPT Staffing Engine")
    print(f"  {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}")
    print("=" * 60)

    # Load GitHub token
    token = ""
    if TOKEN_FILE.exists():
        token = TOKEN_FILE.read_text().strip()
    if not token:
        token = os.environ.get("GITHUB_TOKEN", "")
    if not token:
        print("[WARN] No GitHub token — assignments saved locally only.")

    # ── STEP 1: Read staffing ──
    print("\n[1/4] Reading Staffing Board...")
    staffing = {}
    staffing_loaded = "Not loaded"

    # Try SharePoint first
    staffing = read_staffing_sharepoint(SHAREPOINT_FILE_ID)
    if staffing and any(len(v) > 0 for v in staffing.values()):
        total = sum(len(v) for v in staffing.values())
        areas  = len([a for a, v in staffing.items() if v])
        staffing_loaded = f"SharePoint @ {datetime.now().strftime('%H:%M')}"
        print(f"      ✓ SharePoint: {total} associates across {areas} areas")
        for area, people in staffing.items():
            if people:
                names = ", ".join(p["name"] for p in people)
                print(f"        {area}: {names}")
    else:
        # Try local file fallback
        print("      SharePoint unavailable — trying local file...")
        staffing = read_staffing_local(LOCAL_STAFFING_PATH)
        if staffing and any(len(v) > 0 for v in staffing.values()):
            staffing_loaded = f"Local file @ {datetime.now().strftime('%H:%M')}"
            print(f"      ✓ Local: {sum(len(v) for v in staffing.values())} associates")
        else:
            print("      [WARN] No staffing data found — using sample data")
            from engine import SAMPLE_STAFFING
            staffing = SAMPLE_STAFFING
            staffing_loaded = "SAMPLE DATA"

    # ── STEP 2: Fetch live CPT/allocation data ──
    print("\n[2/4] Fetching live CPT data...")
    atrops_ok = stem_ok = ssp_ok = False

    cookies_atrops = get_browser_cookies(URL_ATROPS)
    html_atrops = fetch_page(URL_ATROPS, cookies_atrops)
    cpt_schedule = parse_atrops(html_atrops or "")
    if cpt_schedule:
        atrops_ok = True
        print(f"      ✓ ATROPS: {len(cpt_schedule)} CPT times")
    else:
        print("      ATROPS: not available yet (Phase 3)")

    cookies_stem = get_browser_cookies(URL_STEM)
    html_stem = fetch_page(URL_STEM, cookies_stem)
    chute_allocs = parse_stem(html_stem or "")
    if chute_allocs:
        stem_ok = True
        print(f"      ✓ STEM: {len(chute_allocs)} sort allocations")
    else:
        print("      STEM: not available yet (Phase 3)")

    cookies_ssp = get_browser_cookies(URL_SSP)
    html_ssp = fetch_page(URL_SSP, cookies_ssp)
    dock_info = parse_ssp(html_ssp or "")
    if dock_info:
        ssp_ok = True
        print(f"      ✓ SSP: {len(dock_info)} dock assignments")
    else:
        print("      SSP: not available yet (Phase 3)")

    # ── STEP 3: Build CPT assignments ──
    print("\n[3/4] Building CPT assignments...")
    use_sample = not (atrops_ok and stem_ok)
    if use_sample:
        print("      Using sample CPT data (live sources Phase 3)")
        raw_cpts = SAMPLE_CPT_DATA
    else:
        raw_cpts = []
        for entry in cpt_schedule:
            code = entry["sort_code"]
            raw_cpts.append({"time": entry["time"], "runs": [{
                "sort_code": code,
                "is_cpt":    True,
                "bay":       dock_info.get(code, {}).get("bay", ""),
                "chutes":    chute_allocs.get(code, [])
            }]})

    output_cpts = []
    total_assigned = total_shortfall = 0

    for cpt in raw_cpts:
        assigned_runs = assign_chutes(cpt["time"], cpt["runs"], staffing)
        for run in assigned_runs:
            for c in run["chutes"]:
                if c["login"]: total_assigned += 1
                else:          total_shortfall += 1
        output_cpts.append({"time": cpt["time"], "done": False, "runs": assigned_runs})

    print(f"      ✓ {total_assigned} assignments | {total_shortfall} shortfalls")

    # ── STEP 4: Save + publish ──
    print("\n[4/4] Saving and publishing...")
    now_str = datetime.now().strftime("%d/%m/%Y, %H:%M:%S")
    payload = {
        "ts":              now_str,
        "version":         "1.0",
        "shift_type":      "WEEKDAY",
        "shift_date":      date.today().isoformat(),
        "staffing_loaded": staffing_loaded,
        "atrops_loaded":   atrops_ok,
        "stem_loaded":     stem_ok,
        "ssp_loaded":      ssp_ok,
        "sample_data":     use_sample,
        "cpts":            output_cpts
    }

    LOCAL_OUT.parent.mkdir(exist_ok=True)
    LOCAL_OUT.write_text(json.dumps(payload, indent=2))
    print(f"      Saved: {LOCAL_OUT}")

    if token:
        ok = publish_github(payload, token, GITHUB_REPO, DATA_PATH)
        if ok:
            print("\n✓ DONE — TV board updates within 15 seconds")
            print(f"  https://santojef.github.io/brs1-cpt-staffing/tv.html")
        else:
            print("\n[WARN] GitHub publish failed — check token.txt")
    else:
        print("\n[WARN] No token — skipped GitHub publish.")

    print("\n" + "=" * 60)
    return payload


# Sample staffing for fallback
SAMPLE_STAFFING = {
    "Inner Flat":  [{"login":"ieuan",    "name":"Ieuan"}],
    "West Flat":   [{"login":"artur",    "name":"Artur"}],
    "Inner Box":   [{"login":"abe",      "name":"Abe"},
                    {"login":"mercella", "name":"Mercella Elizabeth"}],
    "SP Flat":     [{"login":"spflat1",  "name":"SP Associate"}],
    "South Flat":  [{"login":"gerry",    "name":"Gerry"}],
    "West Box":    [{"login":"jeff",     "name":"Jeff"},
                    {"login":"michael",  "name":"Michael George"},
                    {"login":"mustapha", "name":"Mustapha"},
                    {"login":"idriss",   "name":"Idriss"},
                    {"login":"valeriu",  "name":"Valeriu Catalin"}],
    "South Box":   [{"login":"daniela",  "name":"Daniela"},
                    {"login":"cj",       "name":"CJ"},
                    {"login":"akash",    "name":"Akash"},
                    {"login":"lukas",    "name":"Lukas"},
                    {"login":"catalin",  "name":"Catalin"}],
    "Bag Chutes":  [{"login":"josh",     "name":"Josh"}],
    "Water Spider":[{"login":"arnold",   "name":"Arnold"}],
}


if __name__ == "__main__":
    main()
