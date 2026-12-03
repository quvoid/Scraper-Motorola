#!/usr/bin/env python3
import time
from camoufox.sync_api import Camoufox

print("Launching Camoufox...")
with Camoufox(headless=True) as browser:
    page = browser.new_page()
    url = "https://insurely.ca/"
    print(f"Navigating to {url}...")
    try:
        page.goto(url, timeout=35000)
        # Give Turnstile or challenges a few seconds to resolve
        time.sleep(5)
        title = page.title()
        content = page.content()
        print(f"Camoufox Page Title: {title}")
        print(f"Page Content Length: {len(content)}")
        page.screenshot(path="web/output/camoufox_insurely.png")
        print("Saved screenshot to web/output/camoufox_insurely.png")
        
        if "Attention Required" in title or "Just a moment" in title:
            print("Challenge / Block screen detected.")
            print("Snippet:", content[:500].replace("\n", " "))
        else:
            print("Camoufox bypassed successfully!")
            print("Text preview:", page.inner_text("body")[:500].replace("\n", " "))
    except Exception as e:
        print("Error navigating with Camoufox:", e)
