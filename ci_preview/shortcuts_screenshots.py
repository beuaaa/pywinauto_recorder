"""Temporary script (not merged): the tabs of the Settings window, and its keyboard shortcuts typed with the keyboard."""
import sys
import threading
import time
import traceback
import webbrowser
from pathlib import Path

import win32con
import win32gui
import win32process
from PIL import ImageGrab
import pywinauto
from pywinauto_recorder.settings import Settings
from pywinauto_recorder import settings_window as sw
from pywinauto_recorder import keyboard_shortcuts as ks

out = Path(sys.argv[1])
out.mkdir(parents=True, exist_ok=True)
log = open(out / "shortcuts_log.txt", "w", encoding="utf-8")
opened_urls = []
webbrowser.open = lambda url, *args, **kwargs: opened_urls.append(url)  # the Help button


def say(*args):
	print(*args)
	print(*args, file=log, flush=True)


def shot(name, hwnd=None, full=False, margin=12):
	try:
		if full:
			image = ImageGrab.grab(all_screens=True)
		else:
			left, top, right, bottom = win32gui.GetWindowRect(hwnd)
			image = ImageGrab.grab(bbox=(left - margin, top - margin, right + margin, bottom + margin), all_screens=True)
		image.save(out / (name + ".png"))
		say("screenshot", name, image.size)
	except Exception:
		say(traceback.format_exc())


def show(settings, on_ok=None):
	window = sw.SettingsWindow(settings, on_ok=on_ok)
	thread = threading.Thread(target=window.show, daemon=True)
	thread.start()
	deadline = time.time() + 20
	while not (window.hwnd and win32gui.IsWindowVisible(window.hwnd)) and time.time() < deadline:
		time.sleep(0.05)
	time.sleep(1)
	return window, thread


def center(hwnd):
	left, top, right, bottom = win32gui.GetWindowRect(hwnd)
	return (left + right) // 2, (top + bottom) // 2


def click(hwnd):
	pywinauto.mouse.click(coords=center(hwnd))
	time.sleep(0.4)


def hotkey(window, name):
	row, = [row for row in sw._SHORTCUT_ROWS if row.action.name == name]
	return window._item(row.hotkey_id)


def field(window, name):
	try:
		shortcut = ks.from_hotkey(win32gui.SendMessage(hotkey(window, name), sw._HKM_GETHOTKEY, 0, 0))
		return str(shortcut) if shortcut else ''
	except ValueError as error:
		return 'error: ' + str(error)


def error_window(window, timeout=10):
	if not window.hwnd:
		return 0
	thread_id = win32process.GetWindowThreadProcessId(window.hwnd)[0]
	deadline = time.time() + timeout
	while time.time() < deadline:
		found = []

		def add(hwnd, extra):
			if hwnd != window.hwnd and win32gui.GetClassName(hwnd) == "#32770" and win32gui.IsWindowVisible(hwnd):
				found.append(hwnd)
			return True

		win32gui.EnumThreadWindows(thread_id, add, None)
		if found:
			return found[0]
		time.sleep(0.1)
	return 0


def step(name, function):
	say("---", name)
	try:
		function()
	except Exception:
		say(traceback.format_exc())


say("Python", sys.version)
pywinauto.mouse.move(coords=(5, 5))
settings = Settings(relative_coordinates=False, menu_click=True)
settings.keyboard_shortcuts.update(copy_code="CTRL+SHIFT+C")
window, thread = show(settings, on_ok=lambda new_settings: say("on_ok:", new_settings))
say("foreground:", win32gui.GetForegroundWindow() == window.hwnd, "pages:", window.pages)
dialog = pywinauto.Desktop(backend="uia").window(handle=window.hwnd)


def general_tab():
	shot("k1_general", window.hwnd)


def uia_tree():
	for element in dialog.descendants():
		info = element.element_info
		if info.control_type in ("Tab", "TabItem", "Edit", "CheckBox", "Button", "Text", "Custom", "Pane"):
			say("UIA", repr(info.control_type), repr(info.name), repr(info.class_name), info.visible)


def keyboard_shortcuts_tab():
	tab_item, = [item for item in dialog.descendants(control_type="TabItem") if item.element_info.name == "Keyboard shortcuts"]
	tab_item.click_input()
	time.sleep(0.8)
	say("selected tab:", window._selected_page(), "visible pages:", [win32gui.IsWindowVisible(page) for page in window.pages])
	if window._selected_page() != 1:
		say("THE TAB IS NOT SELECTED BY A CLICK: selected with CTRL+TAB")
		pywinauto.keyboard.send_keys("^{TAB}")
		time.sleep(0.6)
	shot("k2_keyboard_shortcuts", window.hwnd)
	say("fields:", {action.name: field(window, action.name) for action in ks.ACTIONS})


def type_shortcuts():
	click(hotkey(window, "record"))
	pywinauto.keyboard.send_keys("^%k")
	time.sleep(0.4)
	say("record after CTRL+ALT+K:", field(window, "record"))
	click(hotkey(window, "smart_mode"))
	pywinauto.keyboard.send_keys("%h")
	time.sleep(0.6)
	say("smart_mode after ALT+H:", field(window, "smart_mode"), "opened urls:", opened_urls)
	click(hotkey(window, "copy_code"))
	pywinauto.keyboard.send_keys("{BACKSPACE}")
	time.sleep(0.4)
	say("copy_code after BACKSPACE:", repr(field(window, "copy_code")))
	click(hotkey(window, "element_info"))
	pywinauto.keyboard.send_keys("{F9}")
	time.sleep(0.4)
	say("element_info after F9:", field(window, "element_info"))
	shot("k3_typed", window.hwnd)
	click(hotkey(window, "copy_code"))
	pywinauto.keyboard.send_keys("^{PGUP}")
	time.sleep(0.4)
	say("copy_code after CTRL+PAGE UP:", field(window, "copy_code"), "selected tab:", window._selected_page())


def ctrl_tab():
	pywinauto.keyboard.send_keys("^{TAB}")
	time.sleep(0.6)
	say("selected tab after CTRL+TAB:", window._selected_page())
	shot("k4_ctrl_tab", window.hwnd)
	pywinauto.keyboard.send_keys("^+{TAB}")
	time.sleep(0.6)
	say("selected tab after CTRL+SHIFT+TAB:", window._selected_page())


def duplicate_error():
	click(hotkey(window, "record"))
	pywinauto.keyboard.send_keys("^%k")
	time.sleep(0.4)
	click(hotkey(window, "smart_mode"))
	pywinauto.keyboard.send_keys("^%k")
	time.sleep(0.4)
	click(window._item(win32con.IDOK))
	error = error_window(window)
	time.sleep(1)
	say("error window:", error)
	if error:
		shot("k5_duplicate_error", error)
		for element in pywinauto.Desktop(backend="uia").window(handle=error).descendants(control_type="Text"):
			say("error text:", repr(element.element_info.name))
		pywinauto.keyboard.send_keys("{ENTER}")
		time.sleep(0.8)
	say("selected tab after the error:", window._selected_page(), "window open:", thread.is_alive())


def default_and_ok():
	click(window._item(sw.IDC_SHORTCUTS_DEFAULT))
	say("fields after Default:", {action.name: field(window, action.name) for action in ks.ACTIONS})
	shot("k6_default", window.hwnd)
	click(window._item(sw.IDC_HELP))
	say("opened urls after Help:", opened_urls)
	click(window._item(win32con.IDOK))
	thread.join(10)
	say("closed by OK:", not thread.is_alive(), "result:", window.result)


for name, function in (
		("general tab", general_tab), ("UIA tree", uia_tree), ("tab Keyboard shortcuts", keyboard_shortcuts_tab),
		("UIA tree of the tab Keyboard shortcuts", uia_tree), ("typed shortcuts", type_shortcuts), ("CTRL+TAB", ctrl_tab),
		("duplicate", duplicate_error), ("default and OK", default_and_ok)):
	step(name, function)
log.close()
