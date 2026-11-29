"""
Temporary script (not merged): the Settings window without tab icons, the 'Open' dialog box of "Start replaying a
file", and a replay started from the tray menu of pywinauto_recorder.py.
"""
import ctypes
import subprocess
import sys
import threading
import time
import traceback
from ctypes import wintypes
from pathlib import Path

import pyperclip
import win32con
import win32gui
from PIL import ImageGrab
import pywinauto
from pywinauto_recorder.settings import Settings
from pywinauto_recorder import settings_window as sw

out = Path(sys.argv[1]).resolve()  # absolute: the replayed scripts write in it from another current folder
out.mkdir(parents=True, exist_ok=True)
log = open(out / "replay_log.txt", "w", encoding="utf-8")


def say(*args):
	print(*args)
	print(*args, file=log, flush=True)


def shot(name, hwnd=None, margin=12):
	try:
		if hwnd:
			left, top, right, bottom = win32gui.GetWindowRect(hwnd)
			image = ImageGrab.grab(bbox=(left - margin, top - margin, right + margin, bottom + margin), all_screens=True)
		else:
			image = ImageGrab.grab(all_screens=True)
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


def wait_window(class_name, title, timeout, visible=True):
	deadline = time.time() + timeout
	while time.time() < deadline:
		hwnd = win32gui.FindWindow(class_name, title)
		if hwnd and (win32gui.IsWindowVisible(hwnd) or not visible):
			return hwnd
		time.sleep(0.2)
	return 0


def descendants(hwnd):
	found = []
	win32gui.EnumChildWindows(hwnd, lambda child, extra: found.append(child) or True, None)
	return found


def set_file_name(edit, text):
	"""Types a file name in the edit box of the 'Open' dialog box of another process (EM_* messages are marshaled)."""
	win32gui.SendMessage(edit, 0x00B1, 0, -1)  # EM_SETSEL: all the text
	win32gui.SendMessage(edit, 0x00C2, 1, text)  # EM_REPLACESEL


def dialog_controls(dialog):
	"""The file name edit box and the OK button of the 'Open' dialog box."""
	edit = ok = 0
	for hwnd in descendants(dialog):
		if win32gui.GetClassName(hwnd) == "ComboBoxEx32" and win32gui.GetDlgCtrlID(hwnd) == 0x047C:
			edit = [child for child in descendants(hwnd) if win32gui.GetClassName(child) == "Edit"][0]
		if win32gui.GetClassName(hwnd) == "Button" and win32gui.GetDlgCtrlID(hwnd) == 1:
			ok = hwnd
	return edit, ok


def describe_dialog(dialog):
	say("dialog title:", repr(win32gui.GetWindowText(dialog)), "direct children:",
	    [(win32gui.GetClassName(h), win32gui.GetDlgCtrlID(h)) for h in descendants(dialog) if win32gui.GetParent(h) == dialog])
	for hwnd in descendants(dialog):
		class_name = win32gui.GetClassName(hwnd)
		if class_name in ("Button", "ComboBox", "ComboBoxEx32", "Edit", "Static") and win32gui.IsWindowVisible(hwnd):
			say("  ", class_name, hex(win32gui.GetDlgCtrlID(hwnd)), repr(win32gui.GetWindowText(hwnd)))


class GUITHREADINFO(ctypes.Structure):
	_fields_ = [("cbSize", wintypes.DWORD), ("flags", wintypes.DWORD), ("hwndActive", wintypes.HWND),
	            ("hwndFocus", wintypes.HWND), ("hwndCapture", wintypes.HWND), ("hwndMenuOwner", wintypes.HWND),
	            ("hwndMoveSize", wintypes.HWND), ("hwndCaret", wintypes.HWND), ("rcCaret", wintypes.RECT)]


def focused_control():
	info = GUITHREADINFO(cbSize=ctypes.sizeof(GUITHREADINFO))
	ctypes.windll.user32.GetGUIThreadInfo(0, ctypes.byref(info))
	hwnd = info.hwndFocus or 0
	return (win32gui.GetDlgCtrlID(hwnd), win32gui.GetWindowText(hwnd)[:30]) if hwnd else None


def show_settings():
	window = sw.SettingsWindow(Settings(relative_coordinates=True, menu_click=True))
	thread = threading.Thread(target=window.show, daemon=True)
	thread.start()
	deadline = time.time() + 20
	while not (window.hwnd and win32gui.IsWindowVisible(window.hwnd)) and time.time() < deadline:
		time.sleep(0.05)
	time.sleep(1)
	return window, thread


say("Python", sys.version, "screen", ImageGrab.grab().size)
pywinauto.mouse.move(coords=(5, 5))


def settings_window():
	window, thread = show_settings()
	shot("r1_general", window.hwnd)
	tabs = window._item(sw.IDC_TABS)
	say("TCM_GETIMAGELIST:", win32gui.SendMessage(tabs, 0x1302, 0, 0))
	say("section icons:", {icon_id: bool(win32gui.SendMessage(window._item(icon_id), 0x0171, 0, 0))
	                       for icon_id in (sw.IDC_CODE_ICON, sw.IDC_FOLDER_ICON, sw.IDC_SHORTCUTS_ICON)})
	focused = []
	first = window._item(sw._CODE_OPTIONS[0].check_box_id)
	left, top, right, bottom = win32gui.GetWindowRect(first)
	pywinauto.mouse.click(coords=(left + 20, (top + bottom) // 2))  # the focus is on the first check box
	time.sleep(0.5)
	for _ in range(9):
		focused.append(focused_control())
		pywinauto.keyboard.send_keys("{TAB}")
		time.sleep(0.3)
	say("TAB order from the first check box:", focused)
	dialog = pywinauto.Desktop(backend="uia").window(handle=window.hwnd)
	tab_item, = [item for item in dialog.descendants(control_type="TabItem")
	             if item.element_info.name == "Keyboard shortcuts"]
	tab_item.click_input()
	time.sleep(0.8)
	pywinauto.mouse.move(coords=(5, 5))
	time.sleep(0.5)
	shot("r2_keyboard_shortcuts", window.hwnd)
	window.close()
	thread.join(10)
	say("Settings window closed:", not thread.is_alive())


def open_dialog():
	results = []

	def choose():
		com_initialized = sw.initialize_com()
		try:
			results.append(sw.choose_file(initial_folder=Path.home(), title="Python file to replay", ok_label="Replay"))
		except Exception:
			results.append(traceback.format_exc())
		finally:
			if com_initialized:
				import comtypes
				comtypes.CoUninitialize()

	thread = threading.Thread(target=choose, daemon=True)
	thread.start()
	dialog = wait_window("#32770", "Python file to replay", 20)
	say("dialog of choose_file:", dialog)
	time.sleep(2)
	shot("r3_open_dialog", dialog)
	describe_dialog(dialog)
	win32gui.PostMessage(dialog, win32con.WM_COMMAND, win32con.IDCANCEL, 0)
	thread.join(10)
	say("cancelled:", results)


step("settings window", settings_window)
step("open dialog", open_dialog)

# The application: the script to replay is in the default output folder, displayed at first by the dialog box
output_folder = Path.home() / "Pywinauto recorder"
output_folder.mkdir(parents=True, exist_ok=True)
(output_folder / "config.ini").unlink(missing_ok=True)
marker = out / "replay_marker.txt"
script = output_folder / "replayed by the tray menu.py"
script.write_text(
	"import os, sys, time\n"
	"with open(r'" + str(marker) + "', 'a', encoding='utf-8') as marker:\n"
	"    marker.write('file replay in ' + os.getcwd() + ' | folder in sys.path: ' + str(sys.path.count(os.getcwd())) + "
	"'\\n')\n"
	"time.sleep(8)\n", encoding="utf-8")
clipboard_code = (
	"import os\n"
	"with open(r'" + str(marker) + "', 'a', encoding='utf-8') as marker:\n"
	"    marker.write('clipboard replay in ' + os.getcwd() + '\\n')\n")
app_output = open(out / "replay_app_output.txt", "w", encoding="utf-8")
app = subprocess.Popen(
	[sys.executable, "-u", "-X", "faulthandler", "-m", "pywinauto_recorder", "--no_splash_screen"], stdout=app_output,
	stderr=subprocess.STDOUT)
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
	tray_icon().click_input(button="right")
	time.sleep(1.5)
	shot(screenshot)
	items = [item for window in desktop.windows() if window.element_info.class_name == "#32768"
	         for item in window.descendants(control_type="MenuItem")]
	say(screenshot, "menu items:", [(item.element_info.name, item.is_enabled()) for item in items])
	return items


def close_menu():
	pywinauto.keyboard.send_keys("{ESC}")
	time.sleep(0.8)
	pywinauto.mouse.click(coords=(5, 400))  # the desktop: the area of the hidden icons is closed
	time.sleep(0.8)


def click_replay_a_file():
	items = open_menu("r4_tray_menu")
	item, = [item for item in items if item.element_info.name == "Start replaying a file"]
	item.click_input()
	dialog = wait_window("#32770", "Python file to replay", 20)
	say("dialog of the tray menu:", dialog, "foreground:", win32gui.GetForegroundWindow() == dialog)
	return dialog


try:
	ac_box = wait_window(None, "AC line status is off!", 4)
	if ac_box:
		win32gui.PostMessage(ac_box, win32con.WM_CLOSE, 0, 0)
	width, height = ImageGrab.grab().size
	tray = wait_window("SysTrayIconPy", None, 30, visible=False)
	say("tray window:", tray)
	time.sleep(2)
	pywinauto.mouse.move(coords=(width // 2, height - 200))
	dialog = click_replay_a_file()
	time.sleep(2)
	shot("r5_open_dialog_from_the_tray")
	describe_dialog(dialog)
	edit, ok = dialog_controls(dialog)
	say("file name edit box:", edit, "OK button:", ok, repr(win32gui.GetWindowText(ok)))
	set_file_name(edit, str(script))
	time.sleep(0.5)
	win32gui.PostMessage(dialog, win32con.WM_COMMAND, win32con.IDOK, ok)
	deadline = time.time() + 20
	while not marker.exists() and time.time() < deadline:
		time.sleep(0.2)
	say("marker after OK:", marker.read_text(encoding="utf-8") if marker.exists() else None)
	time.sleep(0.5)
	open_menu("r6_tray_menu_during_the_replay")
	close_menu()
	time.sleep(9)
	items = open_menu("r7_tray_menu_after_the_replay")
	pyperclip.copy(clipboard_code)  # the current folder is given back after the replay of the file
	item, = [item for item in items if item.element_info.name == "Start replaying clipboard"]
	item.click_input()
	time.sleep(3)
	say("marker after the clipboard replay:", marker.read_text(encoding="utf-8") if marker.exists() else None)
	dialog = click_replay_a_file()
	time.sleep(1.5)
	open_menu("r8_tray_menu_while_the_file_is_chosen")
	close_menu()
	win32gui.PostMessage(dialog, win32con.WM_COMMAND, win32con.IDCANCEL, 0)
	time.sleep(1.5)
	say("dialog closed by Cancel:", not win32gui.IsWindow(dialog))
	open_menu("r9_tray_menu_after_cancel")
	close_menu()
	dialog = click_replay_a_file()  # the second replay: the current folder was given back after the first one
	edit, ok = dialog_controls(dialog)
	set_file_name(edit, str(script))
	time.sleep(0.5)
	win32gui.PostMessage(dialog, win32con.WM_COMMAND, win32con.IDOK, ok)
	time.sleep(11)
	say("marker after 2 replays:", marker.read_text(encoding="utf-8") if marker.exists() else None)
	items = open_menu("r10_tray_menu_before_quit")
	item, = [item for item in items if item.element_info.name == "Quit"]
	item.click_input()
	app.wait(30)
except Exception:
	say(traceback.format_exc())
	shot("r_error")
finally:
	if app.poll() is None:
		say("killing the application")
		app.kill()
	app_output.close()
	say("exit code:", app.returncode)
	say((out / "replay_app_output.txt").read_text(encoding="utf-8", errors="replace")[-4000:])
	log.close()
