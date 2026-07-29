"""
M365 Auth Helper
================
Gets a Microsoft Graph API token using your existing
browser session (no separate login needed).
Run this once at the start of shift after logging in.
Token is saved to data/m365_token.json for engine.py to use.
"""

import json, re, webbrowser
from pathlib import Path

TOKEN_FILE = Path(__file__).parent / "data" / "m365_token.json"
TOKEN_FILE.parent.mkdir(exist_ok=True)

def get_token_from_browser():
    """Try to extract M365 token from browser cookie store."""
    try:
        import browser_cookie3
    except ImportError:
        print("[ERR] browser_cookie3 not installed — run: pip install browser_cookie3")
        return None

    for loader in [browser_cookie3.firefox, browser_cookie3.chrome, browser_cookie3.edge]:
        try:
            jar = loader(domain_name=".sharepoint.com")
            cookies = {c.name: c.value for c in jar}
            if "FedAuth" in cookies or "rtFa" in cookies:
                print(f"  Found SharePoint auth cookies")
                return cookies
        except Exception:
            continue
    return None


def get_token_via_device_flow():
    """
    Get M365 token via device code flow (MSAL).
    Opens browser for one-time auth — subsequent runs use cached token.
    """
    try:
        import msal
    except ImportError:
        print("[INFO] msal not installed — run: pip install msal")
        return None

    CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e"  # Microsoft Graph Explorer client ID (public)
    SCOPES    = ["Files.Read", "Sites.Read.All"]
    AUTHORITY = "https://login.microsoftonline.com/common"

    app = msal.PublicClientApplication(CLIENT_ID, authority=AUTHORITY)

    # Try silent token first (cached)
    accounts = app.get_accounts()
    if accounts:
        result = app.acquire_token_silent(SCOPES, account=accounts[0])
        if result and "access_token" in result:
            TOKEN_FILE.write_text(json.dumps(result))
            print(f"  ✓ Token refreshed from cache")
            return result["access_token"]

    # Device code flow
    flow = app.initiate_device_flow(scopes=SCOPES)
    if "user_code" not in flow:
        print("[ERR] Could not initiate device flow")
        return None

    print(f"\n  Go to: {flow['verification_uri']}")
    print(f"  Enter code: {flow['user_code']}")
    print(f"  Waiting for authentication...\n")
    webbrowser.open(flow['verification_uri'])

    result = app.acquire_token_by_device_flow(flow)
    if "access_token" in result:
        TOKEN_FILE.write_text(json.dumps(result))
        print(f"  ✓ Token saved to {TOKEN_FILE}")
        return result["access_token"]
    else:
        print(f"  [ERR] Auth failed: {result.get('error_description', 'unknown')}")
        return None


if __name__ == "__main__":
    print("=" * 50)
    print("  BRS1 M365 Auth Helper")
    print("=" * 50)
    print("\nThis gets a Microsoft token to read the Staffing Board from SharePoint.")
    print("You only need to do this once — the token is cached.\n")

    token = get_token_via_device_flow()
    if token:
        print("\n✓ Authentication successful!")
        print("  You can now run engine.py and it will read the live Staffing Board.")
    else:
        print("\n[WARN] Authentication failed. The engine will use sample staffing data.")
        print("       Try re-running this script after logging in to SharePoint in your browser.")
