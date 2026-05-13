"""
Download all files from a password-protected SharePoint/OneDrive shared folder.

Usage:
    python download_sharepoint.py

Requirements:
    pip install requests beautifulsoup4
"""

import os
import re
import json
import time
import requests
from pathlib import Path
from urllib.parse import urlencode, urlparse, parse_qs, unquote
from bs4 import BeautifulSoup

SHARE_URL = "https://hahnloeser-my.sharepoint.com/personal/rscundif_hahnlaw_com/_layouts/15/onedrive.aspx?id=%2Fpersonal%2Frscundif%5Fhahnlaw%5Fcom%2FDocuments%2F%5FIMANAGE%2F217976%202026%2D05%2D12%2013%2D17%2D23&ga=1"
PASSWORD = "v6xYrk0jBosbHXhiNpbdJS2j"
DOWNLOAD_DIR = Path(r"C:\Users\NorinChea\Downloads\sharepoint_files")


def get_session():
    session = requests.Session()
    session.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120.0 Safari/537.36",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "en-US,en;q=0.5",
    })
    return session


def authenticate(session):
    print("[*] Fetching share page...")
    resp = session.get(SHARE_URL, allow_redirects=True)
    resp.raise_for_status()

    # Check if password form is present
    soup = BeautifulSoup(resp.text, "html.parser")
    password_form = soup.find("form", {"id": "passwordForm"}) or soup.find("input", {"type": "password"})

    if not password_form:
        # May already have access or the page uses a different flow
        print("[*] No password form found — attempting direct access...")
        return resp

    print("[*] Submitting password...")
    # Find the form action and hidden fields
    form = soup.find("form")
    if not form:
        raise RuntimeError("Could not find login form on page.")

    action = form.get("action") or resp.url
    if action.startswith("/"):
        parsed = urlparse(resp.url)
        action = f"{parsed.scheme}://{parsed.netloc}{action}"

    payload = {}
    for inp in form.find_all("input"):
        name = inp.get("name")
        value = inp.get("value", "")
        if name:
            payload[name] = value

    # Inject password into whichever field expects it
    for inp in form.find_all("input", {"type": "password"}):
        name = inp.get("name", "password")
        payload[name] = PASSWORD

    resp2 = session.post(action, data=payload, allow_redirects=True)
    resp2.raise_for_status()

    if "incorrect" in resp2.text.lower() or "wrong password" in resp2.text.lower():
        raise RuntimeError("Password was rejected by SharePoint.")

    print("[+] Authentication successful.")
    return resp2


def extract_graph_context(html_text):
    """Pull the SharePoint/Graph API context variables embedded in the page JS."""
    context = {}

    # Site URL
    m = re.search(r'"SiteUrl"\s*:\s*"([^"]+)"', html_text)
    if m:
        context["site_url"] = m.group(1).replace("\\u002F", "/").replace("\\/", "/")

    # List ID
    m = re.search(r'"listId"\s*:\s*"([^"]+)"', html_text, re.IGNORECASE)
    if m:
        context["list_id"] = m.group(1)

    # Drive ID / item context
    m = re.search(r'"driveId"\s*:\s*"([^"]+)"', html_text, re.IGNORECASE)
    if m:
        context["drive_id"] = m.group(1)

    return context


def build_graph_api_url(context, site_url_base):
    """Build the Graph API URL to list folder contents."""
    site_url = context.get("site_url", site_url_base)
    # Use the /_api/v2.0 endpoint that SharePoint exposes
    parsed = urlparse(site_url)
    base = f"{parsed.scheme}://{parsed.netloc}"
    # Decode the folder path from the original share URL
    qs = parse_qs(urlparse(SHARE_URL).query)
    folder_path = unquote(qs.get("id", [""])[0])
    return base, folder_path


def list_files_via_api(session, base_url, folder_path, site_relative_path=None):
    """Use SharePoint REST API to list files in the folder."""
    # SharePoint REST endpoint for folder contents
    encoded_path = requests.utils.quote(folder_path)
    api_url = f"{base_url}/_api/web/GetFolderByServerRelativeUrl('{encoded_path}')/Files"
    headers = {
        "Accept": "application/json;odata=verbose",
    }
    resp = session.get(api_url, headers=headers)
    if resp.status_code != 200:
        print(f"[!] REST API returned {resp.status_code}. Trying alternate endpoint...")
        # Fallback: list items via ListItemAllFields
        api_url2 = f"{base_url}/_api/web/GetFolderByServerRelativeUrl('{encoded_path}')/Items"
        resp = session.get(api_url2, headers=headers)

    return resp


def download_file(session, url, dest_path):
    """Stream-download a single file."""
    dest_path.parent.mkdir(parents=True, exist_ok=True)
    with session.get(url, stream=True) as r:
        r.raise_for_status()
        total = int(r.headers.get("Content-Length", 0))
        downloaded = 0
        with open(dest_path, "wb") as f:
            for chunk in r.iter_content(chunk_size=1024 * 256):
                f.write(chunk)
                downloaded += len(chunk)
        size_kb = downloaded // 1024
        print(f"    [+] {dest_path.name} ({size_kb} KB)")


def run():
    DOWNLOAD_DIR.mkdir(parents=True, exist_ok=True)
    session = get_session()

    page_resp = authenticate(session)
    html = page_resp.text

    # Attempt to pull context from page JS
    context = extract_graph_context(html)
    base_url, folder_path = build_graph_api_url(context, page_resp.url)

    print(f"[*] Base URL  : {base_url}")
    print(f"[*] Folder    : {folder_path}")
    print(f"[*] Saving to : {DOWNLOAD_DIR}")

    # List files via REST API
    api_resp = list_files_via_api(session, base_url, folder_path)

    if api_resp.status_code == 200:
        try:
            data = api_resp.json()
            files = data.get("d", {}).get("results", [])
        except json.JSONDecodeError:
            files = []

        if not files:
            print("[!] No files returned from REST API. Trying fallback download...")
            fallback_download(session, base_url, folder_path)
            return

        print(f"[+] Found {len(files)} file(s). Downloading...")
        for f in files:
            name = f.get("Name", "unknown")
            server_url = f.get("ServerRelativeUrl", "")
            download_url = f"{base_url}{server_url}"
            dest = DOWNLOAD_DIR / name
            print(f"  -> {name}")
            try:
                download_file(session, download_url, dest)
            except Exception as e:
                print(f"    [!] Failed: {e}")
    else:
        print(f"[!] API call failed ({api_resp.status_code}). Trying fallback...")
        fallback_download(session, base_url, folder_path)


def fallback_download(session, base_url, folder_path):
    """
    Fallback: use the /_layouts/15/download.aspx endpoint to grab a zip
    of the entire folder, then save it locally.
    """
    encoded_path = requests.utils.quote(folder_path)
    zip_url = (
        f"{base_url}/_layouts/15/download.aspx"
        f"?SourceUrl={encoded_path}&type=folder"
    )
    print(f"[*] Attempting folder zip download from:\n    {zip_url}")
    dest = DOWNLOAD_DIR / "sharepoint_folder.zip"
    try:
        download_file(session, zip_url, dest)
        print(f"[+] Saved zip to {dest}")
        print("[*] Unzip with: Expand-Archive -Path sharepoint_folder.zip -DestinationPath .")
    except Exception as e:
        print(f"[!] Zip download failed: {e}")
        print("\nManual steps:")
        print("  1. Open the share URL in your browser and enter the password.")
        print("  2. Select all files (Ctrl+A), then click Download.")
        print("  3. If the zip is incomplete, download files in smaller batches.")


if __name__ == "__main__":
    run()
