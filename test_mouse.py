import time
import pyautogui

print("Move your mouse to any spot in 5 seconds...")
time.sleep(5)

x, y = pyautogui.position()
print(f"Mouse position: X={x}, Y={y}")