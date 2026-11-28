"""
Temporary script (not merged): starts pywinauto_recorder.py with keyboard shortcuts changed in config.ini, opens its tray
menu and its Settings window, and presses its keyboard shortcuts.
"""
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


config_file = Path.home() / "Pywinauto recorder" / "config.ini"
config_file.parent.mkdir(parents=True, exist_ok=True)
config_file.write_text(
	"[keyboard_shortcuts]\nrecord = CTRL+ALT+K\nsmart_mode =\nelement_info = F9\ncopy_code = CTRL+SHIFT+F\n",
	encoding="utf-8")
say("config.ini:", config_file.read_text(encoding="utf-8"))

pywinauto.mouse.move(coords=(5, 5))
app_output = open(out / "app_output.txt", "w", encoding="utf-8")
app = subprocess.Popen([sys.executable, "-u", "pywinauto_recorder.py"], stdout=app_output, stderr=subprocess.STDOUT)
desktop = pywinauto.Desktop(backend="uia")


def tray_icon():
	taskbar = desktop.window(class_name="Shell_TrayWnd")
	for button in taskbar.descendants(control_type="Button"):
		if button.element_info.name.startswith("Pywinauto recorder"):
			return button
	chevron = [b for b in taskbar.descendants(control_type="Button") if "hidden icons" in b.element_info.name.lower()]
	chevron[0].click_input()
	time.sleep(1.5)
	for window in desktop.windows():
		for button in window.descendants(control_type="Button"):
			if button.element_info.name.startswith("Pywinauto recorder"):
				return button
	return None


def open_menu(screenshot):
	icon = tray_icon()
	icon.click_input(button="right")
	time.sleep(1.5)
	ImageGrab.grab().save(out / (screenshot + ".png"))
	items = [item for window in desktop.windows() if window.element_info.class_name == "#32768"
	         for item in window.descendants(control_type="MenuItem")]
	say(screenshot, "menu items:", [item.element_info.name for item in items])
	return items


def close_menu():
	pywinauto.keyboard.send_keys("{ESC}")
	time.sleep(0.8)
	pywinauto.mouse.click(coords=(5, 400))  # the desktop: the hidden window of the tray icon is not in the foreground
	time.sleep(0.8)


try:
	ac_box = wait_window(None, "AC line status is off!", 4)
	say("AC message box:", ac_box)
	if ac_box:
		win32gui.PostMessage(ac_box, win32con.WM_CLOSE, 0, 0)
	time.sleep(7)  # version check and splash screen
	ImageGrab.grab().save(out / "10_splash.png")
	width, height = ImageGrab.grab().size
	pywinauto.mouse.move(coords=(width // 2, height // 2))  # the splash screen closes when the mouse moves over it
	tray = wait_window("SysTrayIconPy", None, 30)
	say("tray window:", tray)
	time.sleep(2)
	pywinauto.mouse.move(coords=(width // 2, height - 200))
	open_menu("11_tray_menu")
	close_menu()
	say("foreground before F9:", win32gui.GetClassName(win32gui.GetForegroundWindow()))
	pywinauto.keyboard.send_keys("{F9}")  # stops displaying the element information
	time.sleep(1.5)
	open_menu("11b_tray_menu_after_F9")
	close_menu()
	items = open_menu("11c_tray_menu_for_the_settings")
	settings_item, = [item for item in items if item.element_info.name.startswith("Settings")]
	settings_item.click_input()
	settings = wait_window(None, "Pywinauto Recorder settings", 15)
	say("Settings window:", settings)
	time.sleep(1.5)
	say("Settings window in the foreground:", win32gui.GetForegroundWindow() == settings)
	ImageGrab.grab().save(out / "12_settings_from_the_tray.png")
	pywinauto.keyboard.send_keys("^%k")  # the keyboard shortcut of the recording, typed in the Settings window
	time.sleep(1.5)
	if settings:
		win32gui.PostMessage(settings, win32con.WM_CLOSE, 0, 0)
	time.sleep(1)
	open_menu("14_tray_menu_after_the_shortcut_in_the_settings_window")
	close_menu()
	pywinauto.keyboard.send_keys("^%k")  # starts the recording
	time.sleep(2)
	open_menu("15_tray_menu_after_the_shortcut")
	close_menu()
	pywinauto.keyboard.send_keys("^%k")  # stops the recording
	time.sleep(3)
	win32gui.PostMessage(tray, win32con.WM_COMMAND, 1034, 0)  # "Quit"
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
	say(output[-4000:])
	log.close()
