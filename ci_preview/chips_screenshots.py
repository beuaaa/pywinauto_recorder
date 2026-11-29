"""
Temporary script (not merged): the code samples of the tab "General", gray when their option is not checked, and the
buttons of the tab "Colors", which display their color without its code.
"""
import ctypes
import sys
import threading
import time
import traceback
from pathlib import Path

import win32con
import win32gui
import win32process
from PIL import ImageGrab
import pywinauto
from pywinauto_recorder.settings import Settings
from pywinauto_recorder import settings_window as sw

out = Path(sys.argv[1]).absolute()
out.mkdir(parents=True, exist_ok=True)
log = open(out / "chips_log.txt", "w", encoding="utf-8")
gdi32 = ctypes.WinDLL("gdi32")
for function in (gdi32.GetTextColor, gdi32.GetBkColor):
	function.restype, function.argtypes = ctypes.c_uint32, (ctypes.c_void_p,)


def say(*args):
	print(*args)
	print(*args, file=log, flush=True)


def shot(name, hwnd=None, margin=12, box=None, zoom=1):
	try:
		if hwnd:
			left, top, right, bottom = win32gui.GetWindowRect(hwnd)
			box = (left - margin, top - margin, right + margin, bottom + margin)
		image = ImageGrab.grab(bbox=box, all_screens=True)
		if zoom != 1:
			image = image.resize((image.width * zoom, image.height * zoom))
		image.save(out / (name + ".png"))
		say("screenshot", name, image.size)
		return image
	except Exception:
		say(traceback.format_exc())


def center(hwnd):
	left, top, right, bottom = win32gui.GetWindowRect(hwnd)
	return (left + right) // 2, (top + bottom) // 2


def rgb(colorref):
	return colorref & 0xFF, (colorref >> 8) & 0xFF, (colorref >> 16) & 0xFF


def dialog_of_thread(thread_id, exclude, timeout=15):
	deadline = time.time() + timeout
	while time.time() < deadline:
		found = []

		def add(hwnd, extra):
			if hwnd != exclude and win32gui.GetClassName(hwnd) == "#32770" and win32gui.IsWindowVisible(hwnd):
				found.append(hwnd)
			return True

		win32gui.EnumThreadWindows(thread_id, add, None)
		if found:
			return found[0]
		time.sleep(0.1)
	return 0


say("Python", sys.version, "screen", ImageGrab.grab().size)
pywinauto.mouse.move(coords=(5, 5))
settings = Settings(relative_coordinates=False, menu_click=True)
settings.colors.update(unique_element=(128, 0, 255), parent_outline=(255, 255, 255))
window = sw.SettingsWindow(settings, on_ok=lambda new_settings: say("on_ok:", new_settings))
thread = threading.Thread(target=window.show, daemon=True)
thread.start()
deadline = time.time() + 20
while not (window.hwnd and win32gui.IsWindowVisible(window.hwnd)) and time.time() < deadline:
	time.sleep(0.05)
time.sleep(1.5)
thread_id = win32process.GetWindowThreadProcessId(window.hwnd)[0]
win = sw._windows_functions()


def chips(title):
	"""Logs the colors of the code samples: given by WM_CTLCOLORSTATIC, and seen on the screen."""
	image = ImageGrab.grab(all_screens=True)
	for option in sw._CODE_OPTIONS:
		code = window._item(option.code_id)
		hdc = win.CreateCompatibleDC(None)
		try:
			win32gui.SendMessage(win32gui.GetParent(code), win32con.WM_CTLCOLORSTATIC, hdc, code)
			text, background = rgb(gdi32.GetTextColor(hdc)), rgb(gdi32.GetBkColor(hdc))
		finally:
			win.DeleteDC(hdc)
		left, top, right, bottom = win32gui.GetWindowRect(code)
		seen = image.getpixel((left + 1, top + 1))[:3]
		say(title, option.name, "checked:", window._is_checked(option.check_box_id), "text:", text, "background:",
		    background, "background on the screen:", seen)


def step(name, function):
	say("---", name)
	try:
		function()
	except Exception:
		say(traceback.format_exc())


def general():
	chips("at first")
	shot("g1_general_at_first", window.hwnd)
	general_page = window.pages[0]
	left, top, right, bottom = win32gui.GetWindowRect(general_page)
	shot("g1_zoom", box=(left, top, right, top + (bottom - top) // 2 + 20), zoom=2)
	for option in sw._CODE_OPTIONS[:2]:
		pywinauto.mouse.click(coords=center(window._item(option.check_box_id)))
		time.sleep(0.4)
	pywinauto.mouse.move(coords=(5, 5))
	time.sleep(0.6)
	chips("after 2 clicks")
	shot("g2_after_2_clicks", window.hwnd)
	shot("g2_zoom", box=(left, top, right, top + (bottom - top) // 2 + 20), zoom=2)
	pywinauto.keyboard.send_keys("{SPACE}")  # the focus is on the check box of menu_click
	time.sleep(0.6)
	chips("after SPACE")
	shot("g3_after_space", window.hwnd)


def colors():
	dialog = pywinauto.Desktop(backend="uia").window(handle=window.hwnd)
	tab_item, = [item for item in dialog.descendants(control_type="TabItem") if item.element_info.name == "Colors"]
	tab_item.click_input()
	time.sleep(0.8)
	pywinauto.mouse.move(coords=(5, 5))
	time.sleep(0.5)
	shot("c1_colors", window.hwnd)
	page = window.pages[2]
	left, top, right, bottom = win32gui.GetWindowRect(page)
	shot("c1_zoom", box=(left, top, left + (right - left) * 2 // 3, bottom), zoom=2)
	for element in pywinauto.Desktop(backend="uia").window(handle=page).descendants(control_type="Button"):
		say("UIA button:", repr(element.element_info.name))
	image = ImageGrab.grab(all_screens=True)
	for row in sw._COLOR_ROWS:
		button = window._item(row.button_id)
		x, y = center(button)
		client = win32gui.GetClientRect(button)
		bitmap = win32gui.SendMessage(button, 0x00F6, sw._IMAGE_BITMAP, 0)
		say(row.color.name, "text:", repr(win32gui.GetWindowText(button)), "client:", client, "bitmap:", bool(bitmap),
		    "center on the screen:", image.getpixel((x, y))[:3], "color:", window._colors[row.color.name])
	first = window._item(sw._COLOR_ROWS[0].button_id)
	pywinauto.mouse.move(coords=center(first))
	time.sleep(1.2)
	shot("c2_hover", box=(left, top, left + (right - left) * 2 // 3, bottom), zoom=2)
	pywinauto.mouse.click(coords=center(first))
	color_dialog = dialog_of_thread(thread_id, window.hwnd)
	say("Color dialog:", color_dialog)
	if color_dialog:
		time.sleep(0.8)
		for control_id, value in ((706, 0), (707, 160), (708, 80)):
			win32gui.SendMessage(win32gui.GetDlgItem(color_dialog, control_id), win32con.WM_SETTEXT, 0, str(value))
		time.sleep(0.3)
		pywinauto.mouse.click(coords=center(win32gui.GetDlgItem(color_dialog, win32con.IDOK)))
		time.sleep(1)
	pywinauto.mouse.move(coords=(5, 5))
	pywinauto.keyboard.send_keys("{TAB}")  # the focus is on the next button, with the keyboard cues
	time.sleep(0.8)
	say("unique element after the Color dialog:", window._colors["unique_element"])
	shot("c3_new_color_and_focus", box=(left, top, left + (right - left) * 2 // 3, bottom), zoom=2)
	shot("c3_window", window.hwnd)
	pywinauto.mouse.click(coords=center(window._item(win32con.IDCANCEL)))
	thread.join(10)
	say("closed by Cancel:", not thread.is_alive())


step("general", general)
step("colors", colors)
log.close()
