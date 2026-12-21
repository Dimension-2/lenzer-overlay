import time
import pyautogui
import pyperclip
from openpyxl import Workbook, load_workbook
from pathlib import Path

EXCEL_FILE = Path("results.xlsx")

def save_to_excel(row_data):
    """Data ko results.xlsx mein save karta hai"""
    if EXCEL_FILE.exists():
        wb = load_workbook(EXCEL_FILE)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.append(["Copied Data 1", "Copied Data 2", "Copied Data 3"])
    ws.append(row_data)
    wb.save(EXCEL_FILE)

def main():
    steps = []
    print("=== LENZER CUSTOM AUTOMATOR ===")
    print("Apne steps set karein (har step ke baad Enter dabayein):")
    print("1 = Click (screen par jagah set karein)")
    print("2 = Double-Click + Copy (Ctrl+C)")
    print("3 = Paste (Ctrl+V)")
    print("4 = Scroll Down")
    print("5 = Wait (1 second)")
    print("0 = Done (ab run karein)")

    while True:
        choice = input("\nStep choose karein (0-5): ").strip()
        if choice == "0":
            break
        elif choice == "1":
            print("3 second mein mouse us jagah le jayein jahan CLICK karna hai...")
            time.sleep(3)
            x, y = pyautogui.position()
            steps.append(("click", x, y))
            print(f"Saved: Click at ({x}, {y})")
        elif choice == "2":
            print("3 second mein mouse us text par le jayein jise COPY karna hai...")
            time.sleep(3)
            x, y = pyautogui.position()
            steps.append(("copy", x, y))
            print(f"Saved: Copy at ({x}, {y})")
        elif choice == "3":
            steps.append(("paste", 0, 0))
            print("Saved: Paste (Ctrl+V)")
        elif choice == "4":
            steps.append(("scroll", -300, 0))
            print("Saved: Scroll Down")
        elif choice == "5":
            steps.append(("wait", 1, 0))
            print("Saved: Wait 1 sec")
        else:
            print("Galat number, 0 se 5 ke darmiyan likhein.")

    if not steps:
        print("Koi step add nahi hua.")
        return

    loops = int(input("\nYe kaam kitni baar repeat karna hai? (e.g. 5): ").strip() or "1")
    print("\n3 second mein shuru ho raha hai... Apni target screen khol lein!")
    time.sleep(3)

    for i in range(loops):
        print(f"Running round {i+1}/{loops}...")
        copied_items = []
        for action, a, b in steps:
            if action == "click":
                pyautogui.click(a, b)
            elif action == "copy":
                pyautogui.doubleClick(a, b)
                time.sleep(0.2)
                pyautogui.hotkey("ctrl", "c")
                time.sleep(0.2)
                copied_items.append(pyperclip.paste().strip())
            elif action == "paste":
                pyautogui.hotkey("ctrl", "v")
            elif action == "scroll":
                pyautogui.scroll(a)
            elif action == "wait":
                time.sleep(a)
            time.sleep(0.3)

        if copied_items:
            save_to_excel(copied_items)
            print("Saved to Excel:", copied_items)

    print(f"\nMukammal! File check karein: {EXCEL_FILE.resolve()}")

if __name__ == "__main__":
    main()