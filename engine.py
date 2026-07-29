"""
BRS1 CPT Staffing Engine
========================
Reads staffing from Book.xlsx, CPT schedule from ATROPS,
chute allocations from STEM, bay info from SSP Dock,
then assigns associates to chutes fairly and publishes to GitHub.

Area mapping, proximity rules, and assignment caps are all
baked in below. Edit AREA_MAP and PROXIMITY if the FC changes.
"""

import json, re, os, sys, time, base64
from datetime import datetime, date
from pathlib import Path

# ── CONFIG ──────────────────────────────────────────────────────────────────

BOOK_PATH = r"C:\Users\santojef\Desktop\Book.xlsx"

GITHUB_REPO  = "santojef/brs1-cpt-staffing"
DATA_PATH    = "data/assignments.json"
LOCAL_OUT    = Path(__file__).parent / "data" / "assignments.json"

# Token: loaded from token.txt next to this script (never commit token.txt)
TOKEN_FILE   = Path(__file__).parent / "token.txt"

# Source URLs
URL_ATROPS = "https://atrops-web-eu.amazon.com/schedules/skeds_fc_view?utf8=%E2%9C%93&warehouse_id=BRS1&default=yes&commit=submit#fc_schedules_calendar_view"
URL_STEM   = "https://stem-eu.corp.amazon.com/sortcenter/equipmentmanagement/node/BRS1/equipment"
URL_SSP    = "https://trans-logistics-eu.amazon.com/ssp/dock/hrz/ob?"

# ── AREA CLASSIFICATION ──────────────────────────────────────────────────────

def chute_area(chute_id: str) -> str:
    """Map a chute ID to its FC area name."""
    c = chute_id.upper().strip()

    # SP Flat: F-SP-01 to F-SP-50
    if re.match(r'^F-SP-(\d+)$', c):
        n = int(re.search(r'\d+', c.split('-')[-1]).group())
        if 1 <= n <= 50:
            return "SP Flat"

    # West Flat: F-B-01 to F-B-46
    if re.match(r'^F-B-(\d+)$', c):
        n = int(re.search(r'\d+', c.split('-')[-1]).group())
        if 1 <= n <= 46:
            return "West Flat"

    # Inner Flat: F-A-01 to F-A-71
    # Inner Box:  F-A-72 to F-A-96
    if re.match(r'^F-A-(\d+)$', c):
        n = int(re.search(r'\d+', c.split('-')[-1]).group())
        if 1 <= n <= 71:
            return "Inner Flat"
        if 72 <= n <= 96:
            return "Inner Box"

    # South Flat: F-C-01 to F-C-26
    if re.match(r'^F-C-(\d+)$', c):
        n = int(re.search(r'\d+', c.split('-')[-1]).group())
        if 1 <= n <= 26:
            return "South Flat"

    # Inner Box: BOX-A-01 to BOX-A-05
    if re.match(r'^BOX-A-(\d+)$', c):
        n = int(re.search(r'\d+', c.split('-')[-1]).group())
        if 1 <= n <= 5:
            return "Inner Box"

    # West Box: BOX-B-01 to BOX-B-12
    # South Box: BOX-B-13 to BOX-B-25
    if re.match(r'^BOX-B-(\d+)$', c):
        n = int(re.search(r'\d+', c.split('-')[-1]).group())
        if 1 <= n <= 12:
            return "West Box"
        if 13 <= n <= 25:
            return "South Box"

    # South Flat: BOX-C-01 to BOX-C-05
    if re.match(r'^BOX-C-(\d+)$', c):
        n = int(re.search(r'\d+', c.split('-')[-1]).group())
        if 1 <= n <= 5:
            return "South Flat"

    # Bag Chutes: BG-B-01 to BG-B-80
    if re.match(r'^BG-B-(\d+)$', c):
        return "Bag Chutes"

    return "Other"


# ── PROXIMITY MAP ─────────────────────────────────────────────────────────────
# Each area lists which other areas it can overflow into (in priority order).
# SP Flat can only assign to its own area (or Water Spider).
# Bag Chutes: self-contained, one associate covers all.

PROXIMITY = {
    "West Box":   ["Inner Flat", "Inner Box", "South Box", "West Flat"],
    "South Box":  ["South Flat", "Inner Flat", "Inner Box", "West Box"],
    "South Flat": ["South Box", "SP Flat"],
    "SP Flat":    [],   # same area only (Water Spider handled separately)
    "Inner Flat": ["Inner Box", "South Box", "West Box"],
    "Inner Box":  ["Inner Flat", "West Box"],
    "West Flat":  ["West Box"],
    "Bag Chutes": [],   # self-contained
    "Other":      [],
}

# Max CPT locations per associate per CPT time slot
MAX_PER_ASSOCIATE  = 3
MAX_WATER_SPIDER   = 4


# ── STAFFING READER ──────────────────────────────────────────────────────────

def read_staffing(path: str) -> dict:
    """
    Parse Book.xlsx and return a dict of:
      {
        "Inner Flat": [{"login": "jdoe", "name": "Jane"}, ...],
        "West Box":   [...],
        ...
        "Water Spider": [{"login": "asmith", "name": "Alice"}],  # all slots
      }

    Area detection is based on row headers in the spreadsheet.
    Login cells trigger the Worksheet_Change VBA which populates the name.
    We read both login (col A of each area block) and derived name.
    """
    try:
        import openpyxl
    except ImportError:
        print("[WARN] openpyxl not installed — staffing data unavailable. Run: pip install openpyxl")
        return {}

    wb = openpyxl.load_workbook(path, data_only=True)

    # Area name keywords to match in header cells
    AREA_HEADERS = {
        "Inner Box":   ["inner box", "innerbox"],
        "Inner Flat":  ["inner flat", "innerflat"],
        "West Box":    ["west box", "westbox"],
        "West Flat":   ["west flat", "westflat"],
        "South Box":   ["south box", "southbox"],
        "South Flat":  ["south flat", "southflat"],
        "SP Flat":     ["sp flat", "sp-flat", "spflat"],
        "Bag Chutes":  ["bag chute", "bags", "bagchute"],
        "Water Spider":["water spider", "waterspider"],
    }

    staffing = {area: [] for area in AREA_HEADERS}
    current_area = None

    # We'll scan the first sheet that isn't 'Associates'
    target_sheet = None
    for sh in wb.sheetnames:
        if sh.lower() != "associates":
            target_sheet = sh
            break
    if not target_sheet:
        print("[WARN] Could not find staffing sheet in Book.xlsx")
        return {}

    ws = wb[target_sheet]
    assoc_ws = wb["Associates"] if "Associates" in wb.sheetnames else None

    # Build login→firstname lookup from Associates tab
    # Col A = login, Col B = "Surname,Firstname"
    login_name = {}
    if assoc_ws:
        for row in assoc_ws.iter_rows(min_row=2, values_only=True):
            login = str(row[0] or "").strip().lower()
            full  = str(row[1] or "").strip()
            if login and full:
                # Extract first name from "Surname,Firstname"
                parts = full.split(",", 1)
                firstname = parts[1].strip() if len(parts) > 1 else full.strip()
                login_name[login] = firstname

    def cell_val(v):
        return str(v).strip() if v is not None else ""

    for row in ws.iter_rows(values_only=True):
        for cell_val_raw in row:
            val = cell_val(cell_val_raw).lower()
            for area, keywords in AREA_HEADERS.items():
                if any(kw in val for kw in keywords):
                    current_area = area
                    break

        # Look for login values in the row (skip header rows)
        if current_area:
            for cell_val_raw in row:
                v = cell_val(cell_val_raw)
                if v and len(v) >= 3 and not any(kw in v.lower() for kw in
                   ["inner","west","south","sp flat","bag","water","spider","box","flat","area","chute"]):
                    login = v.lower()
                    name  = login_name.get(login, v)
                    entry = {"login": login, "name": name}
                    if entry not in staffing[current_area]:
                        staffing[current_area].append(entry)

    # Deduplicate
    for area in staffing:
        seen = set()
        clean = []
        for e in staffing[area]:
            if e["login"] not in seen:
                seen.add(e["login"])
                clean.append(e)
        staffing[area] = clean

    return staffing


# ── ASSIGNMENT ENGINE ─────────────────────────────────────────────────────────

def assign_chutes(cpt_time: str, chutes_by_sort: list, staffing: dict) -> list:
    """
    Given a CPT time and a list of sort runs (each with chutes),
    assign associates fairly.

    chutes_by_sort: [
      {"sort_code": "DBS2-ND", "is_cpt": True, "bay": "42", "chutes": ["F-A-01","F-A-02",...]}
    ]

    Returns the same list with each chute entry as:
      {"id": "F-A-01", "area": "Inner Flat", "login": "jdoe", "name": "Jane", "overflow": False}
    """
    # Track how many locations each associate has been given this CPT time
    assign_count = {}   # login -> count
    # Water Spider: identify the first one in the Water Spider list
    ws_list = staffing.get("Water Spider", [])
    water_spider = ws_list[0] if ws_list else None

    def can_assign(login: str) -> bool:
        cap = MAX_WATER_SPIDER if (water_spider and login == water_spider["login"]) else MAX_PER_ASSOCIATE
        return assign_count.get(login, 0) < cap

    def get_available(area: str, overflow=False) -> list:
        """Return associates in area who haven't hit their cap."""
        pool = staffing.get(area, [])
        # For SP Flat overflow to water spider
        if area == "SP Flat" and water_spider and can_assign(water_spider["login"]):
            if water_spider not in pool:
                pool = pool + [water_spider]
        return [a for a in pool if can_assign(a["login"])]

    def pick_next(area: str) -> dict | None:
        """Round-robin pick: choose the associate with fewest assignments so far."""
        available = get_available(area)
        if not available:
            # Try proximity overflow (except SP Flat and Bag Chutes)
            if area not in ("SP Flat", "Bag Chutes"):
                for nearby in PROXIMITY.get(area, []):
                    available = get_available(nearby)
                    if available:
                        break
        if not available:
            return None
        # Sort by current assignment count (ascending), then by name for stability
        available.sort(key=lambda a: (assign_count.get(a["login"], 0), a["name"]))
        return available[0]

    result = []
    for run in chutes_by_sort:
        sort_code = run.get("sort_code", "")
        is_cpt    = run.get("is_cpt", True)
        bay       = run.get("bay", "")
        raw_chutes = run.get("chutes", [])

        assigned_chutes = []
        for chute_id in raw_chutes:
            area = chute_area(chute_id)
            assignee = pick_next(area)
            if assignee:
                assign_count[assignee["login"]] = assign_count.get(assignee["login"], 0) + 1
                # Determine if overflow
                overflow = assignee not in staffing.get(area, [])
                assigned_chutes.append({
                    "id":       chute_id,
                    "area":     area,
                    "login":    assignee["login"],
                    "name":     assignee["name"],
                    "overflow": overflow
                })
            else:
                # Shortfall — no one available
                assigned_chutes.append({
                    "id":       chute_id,
                    "area":     area,
                    "login":    None,
                    "name":     None,
                    "overflow": False
                })

        result.append({
            "sort_code": sort_code,
            "is_cpt":    is_cpt,
            "bay":       bay,
            "area":      _dominant_area(assigned_chutes),
            "chutes":    assigned_chutes
        })

    return result


def _dominant_area(chutes: list) -> str:
    """Return the most common area in a list of chute assignments."""
    counts = {}
    for c in chutes:
        a = c.get("area", "Other")
        counts[a] = counts.get(a, 0) + 1
    if not counts:
        return "Other"
    return max(counts, key=counts.get)


# ── DATA FETCHER (browser session) ───────────────────────────────────────────

def get_browser_cookies(url: str) -> dict:
    """
    Attempt to grab cookies from the running browser for a given URL.
    Tries Chrome, Edge, Firefox via browser_cookie3.
    Returns dict of cookies or empty dict on failure.
    """
    try:
        import browser_cookie3
    except ImportError:
        print("[WARN] browser_cookie3 not installed. Run: pip install browser_cookie3")
        return {}

    domain = re.search(r'https?://([^/]+)', url)
    if not domain:
        return {}
    domain = domain.group(1)

    for loader in [browser_cookie3.chrome, browser_cookie3.firefox, browser_cookie3.edge]:
        try:
            jar = loader(domain_name=domain)
            cookies = {c.name: c.value for c in jar}
            if cookies:
                return cookies
        except Exception:
            continue
    return {}


def fetch_page(url: str, cookies: dict = None) -> str | None:
    """Fetch a page using requests with optional cookie auth."""
    try:
        import requests
    except ImportError:
        print("[WARN] requests not installed. Run: pip install requests")
        return None

    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    }
    try:
        resp = requests.get(url, headers=headers, cookies=cookies, timeout=30, verify=False)
        if resp.status_code == 200:
            return resp.text
        print(f"[WARN] {url} returned HTTP {resp.status_code}")
        return None
    except Exception as e:
        print(f"[WARN] Failed to fetch {url}: {e}")
        return None


# ── PARSERS ───────────────────────────────────────────────────────────────────

def parse_atrops(html: str) -> list:
    """
    Parse ATROPS schedule page to extract CPT departure times and sort codes.
    Returns: [{"time": "20:30", "sort_code": "DBS2-ND"}, ...]

    NOTE: This is a best-effort parser — ATROPS page structure may need
    adjustment after testing against the live page.
    """
    if not html:
        return []
    results = []
    # Look for time patterns like "20:30" associated with sort codes
    # Adjust these patterns after inspecting the live ATROPS page HTML
    time_pattern = re.compile(r'(\d{2}:\d{2})')
    sort_pattern = re.compile(r'([A-Z]{2,6}-[A-Z0-9]{2,8}-[A-Z0-9]{2,8}(?:-[A-Z0-9]+)?)')

    # Basic extraction — will be refined once we see actual page structure
    times_found = time_pattern.findall(html)
    sorts_found = sort_pattern.findall(html)

    print(f"[ATROPS] Found {len(times_found)} times, {len(sorts_found)} sort codes in page")
    print(f"[ATROPS] Sample times: {times_found[:10]}")
    print(f"[ATROPS] Sample sorts: {sorts_found[:10]}")

    # TODO: proper pairing once we inspect real page structure
    return results


def parse_stem(html: str) -> dict:
    """
    Parse STEM equipment management page to get sort_code -> [chute_ids].
    Returns: {"DBS2-ND": ["F-A-01", "F-A-02", ...], ...}

    NOTE: Patterns need adjustment after testing against live STEM page.
    """
    if not html:
        return {}
    print(f"[STEM] Page length: {len(html)} chars")
    # TODO: proper parsing once we inspect real page structure
    return {}


def parse_ssp(html: str) -> dict:
    """
    Parse SSP Dock page to get sort_code -> bay_number and CPT flag.
    Returns: {"DBS2-ND": {"bay": "42", "is_cpt": True}, ...}

    NOTE: Patterns need adjustment after testing against live SSP page.
    """
    if not html:
        return {}
    print(f"[SSP] Page length: {len(html)} chars")
    # TODO: proper parsing once we inspect real page structure
    return {}


# ── GITHUB PUBLISHER ─────────────────────────────────────────────────────────

def publish_github(data: dict, token: str, repo: str, path: str) -> bool:
    """Push assignments.json to GitHub via API."""
    try:
        import requests
    except ImportError:
        print("[ERR] requests not installed")
        return False

    api = f"https://api.github.com/repos/{repo}/contents/{path}"
    headers = {
        "Authorization": f"token {token}",
        "Accept": "application/vnd.github.v3+json"
    }
    # Get current SHA
    sha = None
    try:
        r = requests.get(api, headers=headers, timeout=15)
        if r.status_code == 200:
            sha = r.json().get("sha")
    except Exception:
        pass

    content = base64.b64encode(json.dumps(data, indent=2).encode()).decode()
    body = {
        "message": f"BRS1 staffing update {datetime.now().strftime('%H:%M')}",
        "content": content
    }
    if sha:
        body["sha"] = sha

    try:
        r = requests.put(api, headers=headers, json=body, timeout=20)
        if r.status_code in (200, 201):
            print(f"[OK] Published to GitHub — {repo}/{path}")
            return True
        else:
            print(f"[ERR] GitHub API: {r.status_code} — {r.text[:200]}")
            return False
    except Exception as e:
        print(f"[ERR] GitHub publish failed: {e}")
        return False


# ── SAMPLE DATA MODE ─────────────────────────────────────────────────────────

SAMPLE_CPT_DATA = [
    {
        "time": "20:30",
        "runs": [
            {"sort_code": "DBS2-ND",  "is_cpt": True,  "bay": "42", "chutes": ["F-A-01","F-A-02","F-A-03","F-A-04","F-A-05"]},
            {"sort_code": "LCY8-MIX", "is_cpt": True,  "bay": "43", "chutes": ["F-B-01","F-B-02","F-B-03"]},
        ]
    },
    {
        "time": "21:00",
        "runs": [
            {"sort_code": "DBI7-ND",  "is_cpt": True,  "bay": "38", "chutes": ["BOX-B-01","BOX-B-02","BOX-B-03","BOX-B-04"]},
            {"sort_code": "MAN1-XD",  "is_cpt": False, "bay": "35", "chutes": ["BOX-B-05","BOX-B-06"]},
        ]
    },
    {
        "time": "22:00",
        "runs": [
            {"sort_code": "BHX4-ND",  "is_cpt": True,  "bay": "44", "chutes": ["F-SP-01","F-SP-02","F-SP-03"]},
            {"sort_code": "DBS2-XD",  "is_cpt": True,  "bay": "40", "chutes": ["F-C-01","F-C-02","F-C-03","F-C-04","F-C-05"]},
        ]
    },
    {
        "time": "04:45",
        "runs": [
            {"sort_code": "DBS2-ND",  "is_cpt": True,  "bay": "42", "chutes": ["F-A-10","F-A-11","F-A-12","F-A-13","BOX-A-01","BOX-A-02"]},
            {"sort_code": "LCY8-MIX", "is_cpt": True,  "bay": "43", "chutes": ["BOX-B-13","BOX-B-14","BOX-B-15"]},
        ]
    },
]

SAMPLE_STAFFING = {
    "Inner Flat":  [{"login":"jdoe",    "name":"Jane"},
                    {"login":"msmith",  "name":"Mike"}],
    "West Flat":   [{"login":"alopez",  "name":"Ana"}],
    "Inner Box":   [{"login":"tjones",  "name":"Tom"},
                    {"login":"kbrown",  "name":"Kate"}],
    "SP Flat":     [{"login":"rnewton", "name":"Rachel"}],
    "South Flat":  [{"login":"dpatel",  "name":"Dev"}],
    "West Box":    [{"login":"hlee",    "name":"Harry"},
                    {"login":"swilson", "name":"Sara"}],
    "South Box":   [{"login":"gwhite",  "name":"George"}],
    "Bag Chutes":  [{"login":"fmartins","name":"Filipe"}],
    "Water Spider":[{"login":"cwatts",  "name":"Chris"}],
}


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
        print("[WARN] No GitHub token found. Set in token.txt or GITHUB_TOKEN env var.")
        print("       Assignments will be saved locally only.")

    # ── STEP 1: Read staffing ──
    print("\n[1/4] Reading staffing board...")
    staffing = {}
    use_sample_staffing = False
    if os.path.exists(BOOK_PATH):
        staffing = read_staffing(BOOK_PATH)
        staffing_loaded = f"Book.xlsx @ {datetime.now().strftime('%H:%M')}"
        print(f"      Loaded {sum(len(v) for v in staffing.values())} associates across {len([a for a,v in staffing.items() if v])} areas")
    else:
        print(f"      [WARN] Book.xlsx not found at {BOOK_PATH} — using sample staffing data")
        staffing = SAMPLE_STAFFING
        staffing_loaded = "SAMPLE DATA"
        use_sample_staffing = True

    # ── STEP 2: Fetch live data ──
    print("\n[2/4] Fetching live CPT/allocation data...")
    cpt_schedule  = []
    chute_allocs  = {}
    dock_info     = {}
    atrops_ok = stem_ok = ssp_ok = False

    # Get browser cookies (Midway session)
    cookies_atrops = get_browser_cookies(URL_ATROPS)
    cookies_stem   = get_browser_cookies(URL_STEM)
    cookies_ssp    = get_browser_cookies(URL_SSP)

    if cookies_atrops:
        html = fetch_page(URL_ATROPS, cookies_atrops)
        if html:
            cpt_schedule = parse_atrops(html)
            atrops_ok = True
            print(f"      ATROPS: {len(cpt_schedule)} CPT times found")
        else:
            print("      ATROPS: page fetch failed")
    else:
        print("      ATROPS: no browser session — using sample data")

    if cookies_stem:
        html = fetch_page(URL_STEM, cookies_stem)
        if html:
            chute_allocs = parse_stem(html)
            stem_ok = True
            print(f"      STEM: {len(chute_allocs)} sort allocations found")
        else:
            print("      STEM: page fetch failed")
    else:
        print("      STEM: no browser session — using sample data")

    if cookies_ssp:
        html = fetch_page(URL_SSP, cookies_ssp)
        if html:
            dock_info = parse_ssp(html)
            ssp_ok = True
            print(f"      SSP: {len(dock_info)} dock assignments found")
        else:
            print("      SSP: page fetch failed")
    else:
        print("      SSP: no browser session — using sample data")

    # ── STEP 3: Build CPT run list ──
    print("\n[3/4] Building CPT assignments...")
    use_sample = not (atrops_ok and stem_ok)

    if use_sample:
        print("      Using sample CPT data (live sources not available yet)")
        raw_cpts = SAMPLE_CPT_DATA
    else:
        # Combine ATROPS times + STEM allocations + SSP bay info
        raw_cpts = []
        for entry in cpt_schedule:
            t    = entry["time"]
            code = entry["sort_code"]
            chutes_for_sort = chute_allocs.get(code, [])
            bay_info = dock_info.get(code, {})
            raw_cpts.append({
                "time": t,
                "runs": [{
                    "sort_code": code,
                    "is_cpt":    True,  # refined by SSP flag
                    "bay":       bay_info.get("bay", ""),
                    "chutes":    chutes_for_sort
                }]
            })

    # ── Run assignment engine ──
    output_cpts = []
    total_assigned = 0
    total_shortfall = 0

    for cpt in raw_cpts:
        t = cpt["time"]
        assigned_runs = assign_chutes(t, cpt["runs"], staffing)
        for run in assigned_runs:
            for c in run["chutes"]:
                if c["login"]:
                    total_assigned += 1
                else:
                    total_shortfall += 1
        output_cpts.append({
            "time": t,
            "done": False,
            "runs": assigned_runs
        })

    print(f"      {total_assigned} assignments made | {total_shortfall} shortfalls")

    # ── STEP 4: Save + publish ──
    print("\n[4/4] Saving and publishing...")
    now_str = datetime.now().strftime("%d/%m/%Y, %H:%M:%S")
    payload = {
        "ts":             now_str,
        "version":        "1.0",
        "shift_type":     "WEEKDAY",
        "shift_date":     date.today().isoformat(),
        "staffing_loaded": staffing_loaded,
        "atrops_loaded":  atrops_ok,
        "stem_loaded":    stem_ok,
        "ssp_loaded":     ssp_ok,
        "sample_data":    use_sample or use_sample_staffing,
        "cpts":           output_cpts
    }

    # Save locally
    LOCAL_OUT.parent.mkdir(exist_ok=True)
    LOCAL_OUT.write_text(json.dumps(payload, indent=2))
    print(f"      Saved locally: {LOCAL_OUT}")

    # Push to GitHub
    if token:
        ok = publish_github(payload, token, GITHUB_REPO, DATA_PATH)
        if ok:
            print("\n✓ DONE — TV board will update within 15 seconds")
        else:
            print("\n[WARN] GitHub publish failed — check your token in token.txt")
    else:
        print("\n[WARN] No token — skipped GitHub publish. Open index.html to publish manually.")

    print("\n" + "=" * 60)
    return payload


if __name__ == "__main__":
    main()
