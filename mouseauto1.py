import pyautogui
pyautogui.FAILSAFE = True
pyautogui.PAUSE = 1

pyautogui.moveTo(100, 150, duration=5)
pyautogui.click(100, 150)
pyautogui.scroll(-500)