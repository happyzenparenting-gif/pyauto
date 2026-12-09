from playwright.sync_api import TimeoutError as PlaywrightTimeoutError, sync_playwright

#cricket score bot
#chromium browser extracts live cricket scores, saves a screenshot and exports the score data to a text file
with sync_playwright() as p:
    browser = None
    try:
        browser = p.chromium.launch(headless=False)
        page = browser.new_page()
        page.goto(
            "https://www.cricbuzz.com/cricket-match/live-scores",
            wait_until="domcontentloaded",
            timeout=60000,
        )

        score_locator = page.locator("div.cb-col.cb-col-100.cb-ltst-wgt-hdr")
        try:
            score_locator.wait_for(state="visible", timeout=10000)
            live_score_data = score_locator.inner_text(timeout=10000)
        except PlaywrightTimeoutError:
            print("Cricbuzz score section was not found; saving the visible page text instead.")
            live_score_data = page.locator("body").inner_text(timeout=15000)

        if live_score_data.strip():
            try:
                with open("live_score_data.txt", "w", encoding="utf-8") as f:
                    f.write(live_score_data)
                print("Live score data saved successfully.")
            except OSError as error:
                print(f"Error writing live_score_data.txt: {error}")
        else:
            print("No visible score data was found to save.")

        try:
            page.screenshot(path="screenshot.png")
            print("Screenshot saved successfully.")
        except Exception as error:
            print(f"Error taking screenshot: {error}")

    except Exception as error:
        print(f"Error running the cricket score bot: {error}")
    finally:
        if browser is not None:
            try:
                browser.close()
            except Exception as error:
                print(f"Error closing the browser: {error}")
