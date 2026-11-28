"""Temporary script (not merged): displays the Settings window on a GitHub runner and takes screenshots."""
import sys
import threading
import time
import traceback
from pathlib import Path

import win32con
import win32gui
from PIL import ImageGrab
import pywinauto
from pywinauto_recorder.settings import Settings
from pywinauto_recorder import settings_window as sw

out = Path(sys.argv[1])
out.mkdir(parents=True, exist_ok=True)
log = open(out / "log.txt", "w", encoding="utf-8")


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


def step(name, function):
	say("---", name)
	try:
		function()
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


def center(hwnd, dx=None):
	left, top, right, bottom = win32gui.GetWindowRect(hwnd)
	return (left + dx if dx is not None else (left + right) // 2), (top + bottom) // 2


say("Python", sys.version)
say("screen", ImageGrab.grab().size)
window, thread = show(Settings(output_folder="", relative_coordinates=False, menu_click=True), on_ok=lambda s: say("on_ok", s))
say("hwnd", window.hwnd, "rect", win32gui.GetWindowRect(window.hwnd), "foreground", win32gui.GetForegroundWindow())
pywinauto.mouse.move(coords=(5, 5))
time.sleep(0.5)
shot("1_initial", window.hwnd)
shot("0_screen", full=True)


def uia_tree():
	dialog = pywinauto.Desktop(backend="uia").window(handle=window.hwnd)
	for element in dialog.descendants():
		info = element.element_info
		extra = ""
		if info.control_type in ("CheckBox", "Edit"):
			extra = " enabled=" + str(element.is_enabled()) + " focused=" + str(element.has_keyboard_focus())
			if info.control_type == "CheckBox":
				extra += " toggle_state=" + str(element.get_toggle_state())
		say("UIA", repr(info.control_type), repr(info.name), "auto_id=" + repr(getattr(info, "automation_id", getattr(info, "auto_id", ""))), extra)


step("UIA tree", uia_tree)
first_check_box = win32gui.GetDlgItem(window.hwnd, sw._CODE_OPTIONS[0].check_box_id)


def hover():
	pywinauto.mouse.move(coords=center(first_check_box, dx=14))
	time.sleep(0.8)
	shot("2_hover_first_check_box", window.hwnd)


def click_first():
	pywinauto.mouse.click(coords=center(first_check_box, dx=14))
	time.sleep(0.3)
	pywinauto.mouse.move(coords=(5, 5))
	time.sleep(0.8)
	say("checked after click:", win32gui.SendMessage(first_check_box, sw._BM_GETCHECK, 0, 0))
	shot("3_first_check_box_clicked", window.hwnd)


def keyboard_focus():
	pywinauto.keyboard.send_keys("{TAB}")  # from the first check box, clicked, to the second one
	time.sleep(0.8)
	shot("4_keyboard_focus", window.hwnd)
	pywinauto.keyboard.send_keys("{SPACE}")
	time.sleep(0.8)
	say("second check box after SPACE:", win32gui.SendMessage(
		win32gui.GetDlgItem(window.hwnd, sw._CODE_OPTIONS[1].check_box_id), sw._BM_GETCHECK, 0, 0))
	shot("5_space_toggles", window.hwnd)
	pywinauto.keyboard.send_keys("{SPACE}")
	time.sleep(0.3)


def browse():
	browse_button = win32gui.GetDlgItem(window.hwnd, sw.IDC_BROWSE)
	pywinauto.mouse.click(coords=center(browse_button))
	deadline = time.time() + 15
	folder_dialog = None
	while time.time() < deadline and not folder_dialog:
		folder_dialog = win32gui.FindWindow(None, "Output folder of the recorded scripts")
		time.sleep(0.3)
	say("folder dialog", folder_dialog)
	time.sleep(2)
	shot("6_browse", full=True)
	if folder_dialog:
		win32gui.PostMessage(folder_dialog, win32con.WM_CLOSE, 0, 0)
	time.sleep(1)


def default_and_cancel():
	pywinauto.mouse.click(coords=center(win32gui.GetDlgItem(window.hwnd, sw.IDC_DEFAULT)))
	time.sleep(0.5)
	shot("7_default", window.hwnd)
	pywinauto.mouse.click(coords=center(win32gui.GetDlgItem(window.hwnd, win32con.IDOK)))
	thread.join(10)
	say("window closed by OK:", not thread.is_alive(), "result", window.result)


step("hover", hover)
step("click", click_first)
step("keyboard", keyboard_focus)
step("browse", browse)
step("default and OK", default_and_cancel)


def failing_ok(settings):
	raise OSError("The disk is full.")


def error_message():
	window2, thread2 = show(Settings(), on_ok=failing_ok)
	pywinauto.mouse.click(coords=center(win32gui.GetDlgItem(window2.hwnd, win32con.IDOK)))
	time.sleep(1.5)
	shot("8_error", full=True)
	pywinauto.keyboard.send_keys("{ENTER}")
	time.sleep(0.5)
	window2.close()
	thread2.join(10)
	say("second window closed:", not thread2.is_alive())


step("error", error_message)
log.close()
