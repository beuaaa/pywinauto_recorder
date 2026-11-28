"""Temporary script (not merged): starts pywinauto_recorder.py, opens its tray menu and its Settings window."""
import subprocess
import sys
import time
import traceback
from pathlib import Path

import win32con
import win32gui
from PIL import ImageGrab
import pywinauto

out = Path(sys.argv[1])
out.mkdir(parents=True, exist_ok=True)
log = open(out / "tray_log.txt", "w", encoding="utf-8")


def say(*args):
	print(*args)
	print(*args, file=log, flush=True)


def wait_window(class_name, title, timeout):
	deadline = time.time() + timeout
	while time.time() < deadline:
		hwnd = win32gui.FindWindow(class_name, title)
		if hwnd:
			return hwnd
		time.sleep(0.2)
	return 0


pywinauto.mouse.move(coords=(5, 5))
app_output = open(out / "app_output.txt", "w", encoding="utf-8")
app = subprocess.Popen([sys.executable, "-u", "-m", "pywinauto_recorder", "--no_splash_screen"], stdout=app_output, stderr=subprocess.STDOUT)
try:
	ac_box = wait_window(None, "AC line status is off!", 4)
	say("AC message box:", ac_box)
	if ac_box:
		win32gui.PostMessage(ac_box, win32con.WM_CLOSE, 0, 0)
	width, height = ImageGrab.grab().size
	tray = wait_window("SysTrayIconPy", None, 30)
	say("tray window:", tray)
	time.sleep(2)
	pywinauto.mouse.move(coords=(width // 2, height - 200))
	desktop = pywinauto.Desktop(backend="uia")
	taskbar = desktop.window(class_name="Shell_TrayWnd")
	for button in taskbar.descendants(control_type="Button"):
		say("taskbar button:", repr(button.element_info.name))
	icon = None
	for button in taskbar.descendants(control_type="Button"):
		if button.element_info.name.startswith("Pywinauto recorder"):
			icon = button
	if icon is None:
		chevron = [b for b in taskbar.descendants(control_type="Button") if "hidden icons" in b.element_info.name.lower()]
		say("chevron:", chevron)
		chevron[0].click_input()
		time.sleep(1.5)
		ImageGrab.grab().save(out / "11a_overflow.png")
		for window in desktop.windows():
			for button in window.descendants(control_type="Button"):
				if button.element_info.name.startswith("Pywinauto recorder"):
					icon = button
	say("tray icon:", icon)
	icon.click_input(button="right")
	time.sleep(1.5)
	ImageGrab.grab().save(out / "11_tray_menu.png")
	menu_items = [item for window in desktop.windows() if window.element_info.class_name == "#32768"
	              for item in window.descendants(control_type="MenuItem")]
	say("menu items:", [item.element_info.name for item in menu_items])
	settings_item, = [item for item in menu_items if item.element_info.name.startswith("Settings")]
	settings_item.click_input()
	settings = wait_window(None, "Pywinauto Recorder settings", 15)
	say("Settings window:", settings)
	time.sleep(1.5)
	say("Settings window in the foreground:", win32gui.GetForegroundWindow() == settings)
	ImageGrab.grab().save(out / "12_settings_from_the_tray.png")
	left, top, right, bottom = win32gui.GetWindowRect(settings)
	pywinauto.mouse.move(coords=((left + right) // 2, (top + bottom) // 2))  # Info mode: nothing must be displayed
	time.sleep(2.5)
	ImageGrab.grab().save(out / "13_hover_settings_window.png")
	def click_menu_item(name):
		icon.click_input(button="right")
		time.sleep(1.5)
		items = [item for window in desktop.windows() if window.element_info.class_name == "#32768"
		         for item in window.descendants(control_type="MenuItem")]
		item, = [item for item in items if item.element_info.name.startswith(name)]
		item.click_input()

	chevron = [b for b in taskbar.descendants(control_type="Button") if "hidden icons" in b.element_info.name.lower()]
	if chevron and not icon.is_visible():
		chevron[0].click_input()
		time.sleep(1.5)
	click_menu_item("Settings")  # "Settings..." again: the same window
	time.sleep(1.5)
	say("Settings windows:", len(pywinauto.Desktop(backend="win32").windows(title="Pywinauto Recorder settings")))
	if settings:
		win32gui.PostMessage(settings, win32con.WM_CLOSE, 0, 0)
	time.sleep(1)
	if chevron and not icon.is_visible():
		chevron[0].click_input()
		time.sleep(1.5)
	click_menu_item("Quit")
	app.wait(30)
except Exception:
	say(traceback.format_exc())
finally:
	if app.poll() is None:
		say("killing the application")
		app.kill()
	app_output.close()
	output = (out / "app_output.txt").read_text(encoding="utf-8", errors="replace")
	say("exit code:", app.returncode)
	say(output[-3000:])
	log.close()
