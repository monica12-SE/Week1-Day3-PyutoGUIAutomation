import pyautogui
import urllib.parse
import pyperclip
import re
import time
import urllib.request
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

pyautogui.FAILSAFE = True
pyautogui.PAUSE = 1.0


# --------------------------- Configuration ---------------------------

CITY = "Chennai"
WEATHER_URL = (
    "https://wttr.in/"
    + urllib.parse.quote(CITY)
    + "?format=3"
)
COMMENT = "Daily weather update recorded."
OUTPUT_DIR = Path.home() / "Documents" / "DailyReports"

# Give applications and web pages time to open. Increase these if your PC is slow.
APP_START_WAIT = 8
PAGE_LOAD_WAIT = 12
CLIPBOARD_WAIT = 2

pyautogui.FAILSAFE = True  # Move mouse to top-left corner to abort.
pyautogui.PAUSE = 0.4

# ------------------------------ Helpers ------------------------------

def launch_from_run(command: str, wait_seconds: int) -> None:
    """Launch an application through the Windows Run dialog."""
    pyautogui.hotkey("win", "r")
    time.sleep(1)
    pyautogui.write(command, interval=0.04)
    pyautogui.press("enter")
    time.sleep(wait_seconds)


def copy_browser_page_text() -> str:
    """Copy all visible page text from Chrome and return clipboard contents."""
    # Leave the Chrome address bar before selecting the page contents.
    pyautogui.press("f6")
    time.sleep(0.5)
    pyautogui.hotkey("ctrl", "a")
    pyautogui.hotkey("ctrl", "c")
    time.sleep(CLIPBOARD_WAIT)
    return pyperclip.paste().strip()


def fetch_weather_text() -> str:
    """Fetch the compact wttr.in response without relying on clipboard focus."""
    request = urllib.request.Request(
        WEATHER_URL,
        headers={"User-Agent": "daily-report-bot/1.0"},
    )
    with urllib.request.urlopen(request, timeout=15) as response:
        return response.read().decode("utf-8", errors="replace").strip()


def extract_weather(page_text: str) -> str:
    """Extract the compact weather line returned by wttr.in."""
    lines = [line.strip() for line in page_text.splitlines() if line.strip()]
    for line in lines:
        if CITY.lower() in line.lower() and not line.lower().startswith(("http://", "https://")):
            return re.sub(r"\s+", " ", line)
    if lines and not lines[0].lower().startswith(("http://", "https://")):
        return re.sub(r"\s+", " ", lines[0])
    raise RuntimeError("The weather page returned no readable text.")


def paste_text(text: str) -> None:
    """Paste text reliably, including punctuation and non-ASCII characters."""
    pyperclip.copy(text)
    pyautogui.hotkey("ctrl", "v")


# ------------------------------- Main --------------------------------

def main() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    run_time = datetime.now()
    date_for_filename = run_time.strftime("%Y-%m-%d")
    timestamp = run_time.strftime("%Y-%m-%d %H:%M:%S")

    excel_path = OUTPUT_DIR / f"daily_report_{date_for_filename}.xlsx"
    screenshot_path = OUTPUT_DIR / f"daily_report_{date_for_filename}.png"

    print("Step 1/5: Opening Chrome...")
    launch_from_run("chrome", APP_START_WAIT)

    print("Step 2/5: Opening the weather page...")
    pyautogui.hotkey("ctrl", "l")
    paste_text(WEATHER_URL)
    pyautogui.press("enter")
    time.sleep(PAGE_LOAD_WAIT)

    print("Step 3/5: Copying the weather information...")
    try:
        page_text = fetch_weather_text()
    except Exception:
        page_text = copy_browser_page_text()
    weather_info = extract_weather(page_text)
    print(f"Fetched information: {weather_info}")

    print("Step 4/5: Creating the Excel workbook...")
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Daily Report"
    worksheet.append(["Date & Time", "Fetched Information", "Comment"])
    worksheet.append([timestamp, weather_info, COMMENT])
    for cell in worksheet[1]:
        cell.font = Font(bold=True)
    worksheet.column_dimensions["A"].width = 22
    worksheet.column_dimensions["B"].width = 32
    worksheet.column_dimensions["C"].width = 36
    worksheet.freeze_panes = "A2"
    workbook.save(excel_path)

    print("Step 5/5: Opening the workbook and capturing the screen...")
    launch_from_run(f'"{excel_path}"', APP_START_WAIT)
    pyautogui.screenshot().save(str(screenshot_path))

    print("\nReport completed.")
    print(f"Excel file:   {excel_path}")
    print(f"Screenshot:   {screenshot_path}")


if __name__ == "__main__":
    try:
        main()
    except pyautogui.FailSafeException:
        print("\nAutomation stopped by PyAutoGUI fail-safe.")
    except Exception as exc:
        print(f"\nAutomation failed: {exc}")
        print("Check that Chrome and Excel are installed and that no dialog is blocking them.")
        raise
