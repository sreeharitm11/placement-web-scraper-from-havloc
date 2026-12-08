import json
import os
import time
from urllib.parse import urlencode
from playwright.sync_api import sync_playwright

def load_config():
    config_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "config.json")
    if os.path.exists(config_path):
        with open(config_path, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}

CONFIG = load_config()
USER_DATA_DIR = os.path.abspath(CONFIG.get("chrome_profile_dir", "chrome_profile"))
_query = urlencode({
    "sort": "jobApplyBy,desc",
    "batch": CONFIG.get("batch", "2027"),
    "branch": ",".join(CONFIG.get("branches", []))
})
TARGET_URL = f"{CONFIG.get('portal_base_url', 'https://placements.haveloc.com/jobs')}?{_query}"

def main():
    print("=" * 65)
    print("  HAVELOC 1-TIME LOGIN AUTHENTICATOR")
    print("=" * 65)
    print("[*] Opening browser window...")
    
    with sync_playwright() as p:
        context = p.chromium.launch_persistent_context(
            user_data_dir=USER_DATA_DIR,
            headless=False,
            no_viewport=True,
            args=["--start-maximized", "--disable-blink-features=AutomationControlled", "--no-sandbox"]
        )
        page = context.pages[0] if context.pages else context.new_page()
        page.goto(TARGET_URL)
        
        print("\n>>> Please complete Login / Captcha on the open browser window.")
        print(">>> Once you see your placement dashboard/jobs list, this script will save your session.\n")
        
        time.sleep(5)
        while True:
            try:
                text = page.inner_text("body").lower()
                has_jobs_ui = page.query_selector(".dropdown-chip-button, tbody tr, .job-card") is not None
                is_auth_blocked = any(k in text for k in [
                    "sign in", "session interrupted", "verify you're human", "we couldn't load your account"
                ])
                if has_jobs_ui and not is_auth_blocked and ("jobs" in page.url.lower() or "batch=" in page.url.lower()):
                    print("[SUCCESS] Logged in successfully! Session is now permanently saved.")
                    time.sleep(3)
                    break
            except Exception:
                pass
            time.sleep(1.5)
            
        context.close()

if __name__ == "__main__":
    main()
