"""
Download all files from a password-protected SharePoint/OneDrive shared folder.

Usage:
    pip install playwright
    playwright install chromium
    python download_sharepoint.py

Files are saved to C:\\Users\\NorinChea\\Downloads\\sharepoint_files
"""

import re
import time
import asyncio
from pathlib import Path
from playwright.async_api import async_playwright, TimeoutError as PWTimeout

SHARE_URL = (
    "https://hahnloeser-my.sharepoint.com/personal/rscundif_hahnlaw_com"
    "/_layouts/15/onedrive.aspx"
    "?id=%2Fpersonal%2Frscundif%5Fhahnlaw%5Fcom%2FDocuments%2F%5FIMANAGE"
    "%2F217976%202026%2D05%2D12%2013%2D17%2D23&ga=1"
)
PASSWORD = "v6xYrk0jBosbHXhiNpbdJS2j"
DOWNLOAD_DIR = Path(r"C:\Users\NorinChea\Downloads\sharepoint_files")


async def main():
    DOWNLOAD_DIR.mkdir(parents=True, exist_ok=True)
    print(f"[*] Files will be saved to: {DOWNLOAD_DIR}")

    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=False,  # visible so you can see what's happening
            downloads_path=str(DOWNLOAD_DIR),
        )
        context = await browser.new_context(
            accept_downloads=True,
            viewport={"width": 1280, "height": 800},
        )
        page = await context.new_page()

        # ── Step 1: open the share link ──────────────────────────────────────
        print("[*] Opening share link...")
        await page.goto(SHARE_URL, wait_until="networkidle", timeout=60000)
        await page.wait_for_timeout(3000)

        # ── Step 2: handle password-protected share ──────────────────────────
        # OneDrive password form selector
        pwd_selectors = [
            'input[type="password"]',
            'input[name="password"]',
            '#password',
            '[placeholder*="assword"]',
        ]
        password_field = None
        for sel in pwd_selectors:
            try:
                el = page.locator(sel).first
                if await el.is_visible(timeout=3000):
                    password_field = el
                    break
            except Exception:
                continue

        if password_field:
            print("[*] Password form detected — submitting...")
            await password_field.fill(PASSWORD)
            # Click submit / Sign in button
            for btn_sel in ['button[type="submit"]', 'input[type="submit"]', 'button:has-text("Sign in")', 'button:has-text("Submit")']:
                try:
                    btn = page.locator(btn_sel).first
                    if await btn.is_visible(timeout=2000):
                        await btn.click()
                        break
                except Exception:
                    continue
            await page.wait_for_load_state("networkidle", timeout=30000)
            await page.wait_for_timeout(3000)
            print("[+] Password submitted.")
        else:
            print("[*] No password form found — page may already be accessible.")

        # ── Step 3: wait for file list to load ──────────────────────────────
        print("[*] Waiting for file list...")
        try:
            await page.wait_for_selector('[data-automationid="DetailsRowCell"]', timeout=20000)
        except PWTimeout:
            print("[!] Could not find file list. Taking a screenshot for debugging...")
            await page.screenshot(path=str(DOWNLOAD_DIR / "debug_screenshot.png"))
            print(f"    Screenshot saved to {DOWNLOAD_DIR / 'debug_screenshot.png'}")
            print("    Open it to see what the browser is showing.")
            await browser.close()
            return

        # ── Step 4: collect all files ────────────────────────────────────────
        print("[*] Reading file list...")
        await page.wait_for_timeout(2000)

        # Select all files: Ctrl+A on the list
        await page.keyboard.press("Control+a")
        await page.wait_for_timeout(1000)

        # Check how many items are selected
        selected = await page.locator('[aria-selected="true"]').count()
        print(f"[+] {selected} item(s) selected.")

        if selected == 0:
            print("[!] Could not select files automatically.")
            print("    The browser window is open — please manually select files and click Download.")
            print("    Press Ctrl+C here when done.")
            try:
                await asyncio.sleep(300)  # wait up to 5 min for manual action
            except asyncio.CancelledError:
                pass
            await browser.close()
            return

        # ── Step 5: click Download ───────────────────────────────────────────
        print("[*] Looking for Download button...")
        download_btn = None
        for sel in [
            'button[name="Download"]',
            'button:has-text("Download")',
            '[data-automationid="downloadCommand"]',
            '[aria-label="Download"]',
        ]:
            try:
                btn = page.locator(sel).first
                if await btn.is_visible(timeout=3000):
                    download_btn = btn
                    break
            except Exception:
                continue

        if not download_btn:
            # Try right-click context menu
            print("[*] Download button not found in toolbar — trying right-click menu...")
            first_file = page.locator('[aria-selected="true"]').first
            await first_file.click(button="right")
            await page.wait_for_timeout(1000)
            try:
                ctx_download = page.locator('button:has-text("Download"), [data-automationid="downloadCommand"]').first
                if await ctx_download.is_visible(timeout=3000):
                    download_btn = ctx_download
            except Exception:
                pass

        if not download_btn:
            print("[!] Could not find Download button. Browser is open — download manually.")
            await asyncio.sleep(300)
            await browser.close()
            return

        print("[*] Starting download...")
        async with page.expect_download(timeout=120000) as dl_info:
            await download_btn.click()

        download = await dl_info.value
        suggested = download.suggested_filename
        dest = DOWNLOAD_DIR / suggested
        await download.save_as(str(dest))
        print(f"[+] Downloaded: {dest}")

        if suggested.endswith(".zip"):
            print("\n[*] A zip file was downloaded. Unzip it with:")
            print(f'    Expand-Archive -Path "{dest}" -DestinationPath "{DOWNLOAD_DIR}"')

        await browser.close()
        print("\n[+] Done!")


if __name__ == "__main__":
    asyncio.run(main())
