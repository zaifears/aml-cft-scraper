from playwright.sync_api import sync_playwright
import os

EDGE_USER_DATA_DIR = os.path.abspath("./edge_automation_profile")

with sync_playwright() as p:
    print("Launching Edge with persistent profile...")
    context = p.chromium.launch_persistent_context(
        user_data_dir=EDGE_USER_DATA_DIR,
        headless=False,
        channel="msedge",
        args=["--disable-restore-session-state"],
        user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    )
    
    page = context.pages[0] if len(context.pages) > 0 else context.new_page()
    page.goto("https://ucghor.com/")
    
    print("Playwright Inspector opened. You can now record.")
    # This pauses execution and opens the Playwright Inspector
    page.pause()
    
    context.close()