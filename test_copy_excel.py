import time
import pyautogui
import pyperclip
from openpyxl import Workbook, load_workbook
from pathlib import Path

# Change these to your target X, Y spot
TARGET_X = 863
TARGET_Y = 413
EXCEL_FILE = Path("results.xlsx")

print("Starting in 3 seconds...")
time.sleep(3)

# 1. Click and double-click to select text, then copy
pyautogui.click(TARGET_X, TARGET_Y)
time.sleep(0.2)
pyautogui.doubleClick(TARGET_X, TARGET_Y)
time.sleep(0.2)
pyautogui.hotkey("ctrl", "c")
time.sleep(0.3)

copied_text = pyperclip.paste().strip()
print("Copied:", copied_text)

# 2. Save to Excel (creates file if new, or adds a new row)
if EXCEL_FILE.exists():
    wb = load_workbook(EXCEL_FILE)
    ws = wb.active
else:
    wb = Workbook()
    ws = wb.active
    ws.append(["Copied Text"])

ws.append([copied_text])
wb.save(EXCEL_FILE)
print(f"Saved to {EXCEL_FILE.resolve()}")