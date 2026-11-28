"""Temporary script (not merged): screenshots of the Settings window and of its error messages on a GitHub runner."""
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

out = Path(sys.argv[1])
out.mkdir(parents=True, exist_ok=True)
log = open(out / "error_log.txt", "w", encoding="utf-8")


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


def error_window(window, timeout=15):
	"""Returns the error message displayed by the Settings window: another dialog box of its thread."""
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


def describe(hwnd):
	"""Writes the elements of a window seen by UI Automation, and its child windows."""
	try:
		say("window", hwnd, repr(win32gui.GetWindowText(hwnd)), win32gui.GetClassName(hwnd), win32gui.GetWindowRect(hwnd))
		children = []
		win32gui.EnumChildWindows(hwnd, lambda child, extra: children.append(win32gui.GetClassName(child)) or True, None)
		say("child windows", children)
		for element in pywinauto.Desktop(backend="uia").window(handle=hwnd).descendants():
			info = element.element_info
			say("UIA", repr(info.control_type), repr(info.name))
	except Exception:
		say(traceback.format_exc())


def close_error(error):
	win32gui.PostMessage(error, 0x0466, win32con.IDOK, 0)  # TDM_CLICK_BUTTON
	deadline = time.time() + 10
	while win32gui.IsWindow(error) and win32gui.IsWindowVisible(error) and time.time() < deadline:
		time.sleep(0.1)
	say("error closed:", not (win32gui.IsWindow(error) and win32gui.IsWindowVisible(error)))


say("Python", sys.version)
say("TaskDialogIndirect:", hasattr(sw._windows_functions(), "TaskDialogIndirect"))
pywinauto.mouse.move(coords=(5, 5))


def folder_cannot_be_created():
	window, thread = show(Settings(output_folder="", relative_coordinates=False, menu_click=True))
	shot("e1_settings_window", window.hwnd)
	edit = win32gui.GetDlgItem(window.hwnd, sw.IDC_FOLDER_EDIT)
	win32gui.SendMessage(edit, win32con.WM_SETTEXT, 0, r"Q:\Recordings\Pywinauto recorder")
	ok = win32gui.GetDlgItem(window.hwnd, win32con.IDOK)
	pywinauto.mouse.click(coords=((win32gui.GetWindowRect(ok)[0] + win32gui.GetWindowRect(ok)[2]) // 2,
	                              (win32gui.GetWindowRect(ok)[1] + win32gui.GetWindowRect(ok)[3]) // 2))
	error = error_window(window)
	time.sleep(1)
	shot("e2_output_folder_cannot_be_created", error)
	shot("e3_screen", full=True)
	describe(error)
	close_error(error)
	time.sleep(0.5)
	window.close()
	thread.join(10)
	say("first window closed:", not thread.is_alive())


def settings_cannot_be_saved():
	def failing_ok(settings):
		raise OSError("[Errno 28] No space left on device: 'C:\\Users\\runneradmin\\Pywinauto recorder\\config.ini'")

	window, thread = show(Settings(), on_ok=failing_ok)
	ok = win32gui.GetDlgItem(window.hwnd, win32con.IDOK)
	win32gui.PostMessage(window.hwnd, win32con.WM_COMMAND, win32con.IDOK, ok)
	error = error_window(window)
	time.sleep(1)
	shot("e4_settings_cannot_be_saved", error)
	describe(error)
	pywinauto.keyboard.send_keys("{ENTER}")  # the OK button of the error has the focus
	time.sleep(1)
	say("error closed by Enter:", not error_window(window, timeout=1))
	window.close()
	thread.join(10)
	say("second window closed:", not thread.is_alive())


def message_box_without_task_dialogs():
	functions = sw._windows_functions()
	task_dialog_indirect = functions.TaskDialogIndirect
	del functions.TaskDialogIndirect
	try:
		window, thread = show(Settings(), on_ok=lambda settings: (_ for _ in ()).throw(OSError("The disk is full.")))
		ok = win32gui.GetDlgItem(window.hwnd, win32con.IDOK)
		win32gui.PostMessage(window.hwnd, win32con.WM_COMMAND, win32con.IDOK, ok)
		error = error_window(window)
		time.sleep(1)
		shot("e5_message_box_without_task_dialogs", error)
		pywinauto.keyboard.send_keys("{ENTER}")
		time.sleep(1)
		window.close()
		thread.join(10)
	finally:
		functions.TaskDialogIndirect = task_dialog_indirect


for step in (folder_cannot_be_created, settings_cannot_be_saved, message_box_without_task_dialogs):
	say("---", step.__name__)
	try:
		step()
	except Exception:
		say(traceback.format_exc())
log.close()
