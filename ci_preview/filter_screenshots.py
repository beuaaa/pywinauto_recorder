"""
Temporary script (not merged): the tab "Window filter" of the Settings window, used with the mouse and the keyboard, then
the window filtering of config.ini in Pywinauto Recorder and in a replayed script, changed in the Settings window.
"""
import ctypes
import subprocess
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
from pywinauto_recorder.core import get_wrapper_path

out = Path(sys.argv[1]).absolute()
out.mkdir(parents=True, exist_ok=True)
log = open(out / "filter_log.txt", "w", encoding="utf-8")
desktop = pywinauto.Desktop(backend="uia")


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


def step(name, function):
	say("---", name)
	try:
		function()
	except Exception:
		say(traceback.format_exc())


def center(hwnd):
	left, top, right, bottom = win32gui.GetWindowRect(hwnd)
	return (left + right) // 2, (top + bottom) // 2


def focused_name():
	try:
		try:
			from pywinauto.uia_defines import IUIA
		except ImportError:
			from pywinauto.windows.uia_defines import IUIA
		focus = IUIA().iuia.GetFocusedElement()
		return focus.CurrentControlType, focus.CurrentName
	except Exception as error:
		return repr(error)


say("Python", sys.version, "screen", ImageGrab.grab().size)
pywinauto.mouse.move(coords=(5, 5))
test_title = "Test window of the window filter"
test_window = subprocess.Popen([sys.executable, "-c", (
	"import tkinter; root = tkinter.Tk(); root.title(%r); root.geometry('300x110+700+0'); "
	"root.after(600000, root.destroy); root.mainloop()") % test_title])
time.sleep(3)
settings = Settings(
	window_filtering_mode="ignore_windows", admit_windows=["Notepad"], ignore_windows=["Google Chrome", "Program Manager"])
window = sw.SettingsWindow(settings, on_ok=lambda new_settings: say(
	"on_ok:", new_settings.window_filtering_mode, new_settings.admit_windows, new_settings.ignore_windows))
errors = []
show_error = sw.show_error


def recorded_show_error(owner, instruction, details, *args):
	errors.append(instruction)
	threading.Timer(2.5, lambda: shot("f10_error")).start()
	threading.Timer(4.0, lambda: pywinauto.keyboard.send_keys("{ENTER}")).start()
	return show_error(owner, instruction, details, *args)


sw.show_error = recorded_show_error
thread = threading.Thread(target=window.show, daemon=True)
thread.start()
deadline = time.time() + 20
while not (window.hwnd and win32gui.IsWindowVisible(window.hwnd)) and time.time() < deadline:
	time.sleep(0.05)
time.sleep(1.5)
win = sw._windows_functions()


def item(control_id):
	return window._item(control_id)


def state(title):
	list_box = item(sw.IDC_FILTER_LIST)
	texts = []
	for index in range(win.SendMessageW(list_box, sw._LB_GETCOUNT, 0, 0)):
		buffer = ctypes.create_unicode_buffer(win.SendMessageW(list_box, 0x018A, index, 0) + 1)
		win.SendMessageW(list_box, 0x0189, index, ctypes.addressof(buffer))
		texts.append(buffer.value)
	say(title, "| mode:", window._filter_mode, "| list:", texts, "| field:",
	    repr(win32gui.GetWindowText(item(sw.IDC_FILTER_INPUT))), "| Add enabled:",
	    bool(win32gui.IsWindowEnabled(item(sw.IDC_FILTER_ADD))), "| Remove enabled:",
	    bool(win32gui.IsWindowEnabled(item(sw.IDC_FILTER_REMOVE))), "| label:",
	    repr(win32gui.GetWindowText(item(sw.IDC_FILTER_LIST_LABEL))), "| window open:", thread.is_alive())


def filter_tab():
	dialog = desktop.window(handle=window.hwnd)
	tab_item, = [tab for tab in dialog.descendants(control_type="TabItem") if tab.element_info.name == "Window filter"]
	tab_item.click_input()
	time.sleep(0.8)
	pywinauto.mouse.move(coords=(5, 5))
	time.sleep(0.5)
	state("at first")
	shot("f1_window_filter", window.hwnd)
	page = window.pages[3]
	for element in desktop.window(handle=page).descendants():
		info = element.element_info
		if info.control_type in ("RadioButton", "Button", "ComboBox", "List", "Edit"):
			say("UIA", repr(info.control_type), repr(info.name))
	# TAB order from the first radio button
	pywinauto.mouse.click(coords=center(item(sw.IDC_FILTER_IGNORE)))
	time.sleep(0.3)
	order = [focused_name()]
	for _ in range(8):
		pywinauto.keyboard.send_keys("{TAB}")
		time.sleep(0.2)
		order.append(focused_name())
	say("TAB order:", order)
	# A text typed in the field, then ENTER
	field = win32gui.FindWindowEx(item(sw.IDC_FILTER_INPUT), 0, "Edit", None)
	pywinauto.mouse.click(coords=center(field))
	time.sleep(0.3)
	pywinauto.keyboard.send_keys("Calculator", with_spaces=True)
	time.sleep(0.5)
	state("after typing Calculator")
	shot("f2_typed", window.hwnd)
	pywinauto.keyboard.send_keys("{ENTER}")
	time.sleep(0.6)
	state("after ENTER")
	shot("f3_after_enter", window.hwnd)
	# The list of the open windows
	combo_box = item(sw.IDC_FILTER_INPUT)
	left, top, right, bottom = win32gui.GetWindowRect(combo_box)
	pywinauto.mouse.click(coords=(right - 8, top + 8))  # the arrow of the field
	time.sleep(1.2)
	shot("f4_open_windows", box=(left - 20, top - 40, max(right + 300, left + 700), bottom + 330))
	index = win32gui.SendMessage(combo_box, 0x0158, 0, test_title)  # CB_FINDSTRINGEXACT, from the item 1 to 0
	count = win32gui.SendMessage(combo_box, 0x0146, 0, 0)
	say("open windows:", count, "index of the test window:", index)
	for _ in range(index + 1):
		pywinauto.keyboard.send_keys("{DOWN}")
		time.sleep(0.15)
	pywinauto.keyboard.send_keys("{ENTER}")  # ENTER chooses the window in the list of the field
	time.sleep(0.6)
	state("after choosing the test window")
	shot("f5_chosen", window.hwnd)
	pywinauto.mouse.click(coords=center(item(sw.IDC_FILTER_ADD)))
	time.sleep(0.6)
	state("after Add")
	shot("f6_added", window.hwnd)
	# A text selected in the list, then DELETE
	list_box = item(sw.IDC_FILTER_LIST)
	left, top, right, bottom = win32gui.GetWindowRect(list_box)
	pywinauto.mouse.click(coords=(left + 40, top + 8))  # the first text
	time.sleep(0.4)
	pywinauto.mouse.move(coords=(5, 5))
	state("after a click on the first text")
	shot("f7_selected", window.hwnd)
	pywinauto.keyboard.send_keys("{DELETE}")
	time.sleep(0.5)
	state("after DELETE")
	shot("f8_after_delete", window.hwnd)
	# The other mode
	pywinauto.mouse.click(coords=center(item(sw.IDC_FILTER_ADMIT)))
	time.sleep(0.5)
	pywinauto.mouse.move(coords=(5, 5))
	state("after a click on Only these windows")
	shot("f9_only_these_windows", window.hwnd)
	pywinauto.mouse.click(coords=center(item(sw.IDC_FILTER_IGNORE)))
	time.sleep(0.4)
	state("after a click on All the windows, except these ones")
	# Default, then Only these windows with an empty list: OK is refused
	pywinauto.mouse.click(coords=center(item(sw.IDC_FILTER_DEFAULT)))
	time.sleep(0.4)
	pywinauto.mouse.click(coords=center(item(sw.IDC_FILTER_ADMIT)))
	time.sleep(0.4)
	state("after Default and Only these windows")
	pywinauto.mouse.click(coords=center(item(win32con.IDOK)))
	time.sleep(6)
	say("errors:", errors, "| window open:", thread.is_alive())
	pywinauto.mouse.click(coords=center(item(sw.IDC_FILTER_IGNORE)))
	time.sleep(0.4)
	pywinauto.mouse.click(coords=center(item(win32con.IDOK)))
	thread.join(10)
	say("closed by OK:", not thread.is_alive(), window.result.window_filtering_mode if window.result else None)


step("tab Window filter", filter_tab)
sw.show_error = show_error

# The application and a replayed script, with the window filtering of config.ini
start_button = desktop.window(class_name="Shell_TrayWnd").child_window(title="Start", control_type="Button")
start_path = get_wrapper_path(
	start_button.wrapper_object() if hasattr(start_button, 'wrapper_object') else start_button.find())
taskbar_name = desktop.window(class_name="Shell_TrayWnd").element_info.name
say("path of the Start button:", repr(start_path), "| name of the taskbar:", repr(taskbar_name))
config_file = Path.home() / "Pywinauto recorder" / "config.ini"
config_file.parent.mkdir(parents=True, exist_ok=True)
config_file.write_text(
	"[window_filtering]\nmode = ignore_windows\nadmit_windows = []\nignore_windows = [%r]\n" % taskbar_name,
	encoding="utf-8")
replay_code = (
	"import sys\nfrom pywinauto_recorder.player import find\ntry:\n    element = find(sys.argv[1], timeout=3)\n"
	"    print('REPLAY: found', element.element_info.name)\nexcept Exception as error:\n"
	"    print('REPLAY: not found', type(error).__name__)\n")


def replay(title):
	result = subprocess.run(
		[sys.executable, "-c", replay_code, start_path], capture_output=True, text=True, timeout=120)
	lines = [line for line in (result.stdout + result.stderr).splitlines() if "REPLAY" in line or "Window" in line
	         or "windows" in line or "Error" in line]
	say(title, lines)


replay("replay with the taskbar ignored:")
app_output = open(out / "filter_app_output.txt", "w", encoding="utf-8")
command = ["-m", "pywinauto_recorder"] if Path("pywinauto_recorder", "app.py").is_file() else ["pywinauto_recorder.py"]
app = subprocess.Popen([sys.executable, "-u"] + command, stdout=app_output, stderr=subprocess.STDOUT)


def wait_window(class_name, title, timeout, visible=True):
	deadline = time.time() + timeout
	while time.time() < deadline:
		hwnd = win32gui.FindWindow(class_name, title)
		if hwnd and (win32gui.IsWindowVisible(hwnd) or not visible):
			return hwnd
		time.sleep(0.2)
	return 0


def tray_icon():
	taskbar = desktop.window(class_name="Shell_TrayWnd")
	for button in taskbar.descendants(control_type="Button"):
		if button.element_info.name.startswith("Pywinauto recorder"):
			return button
	chevron = [b for b in taskbar.descendants(control_type="Button") if "hidden icons" in b.element_info.name.lower()]
	chevron[0].click_input()
	time.sleep(1.5)
	for window_ in desktop.windows():
		for button in window_.descendants(control_type="Button"):
			if button.element_info.name.startswith("Pywinauto recorder"):
				return button
	return None


def open_menu():
	tray_icon().click_input(button="right")
	time.sleep(1.5)
	return [item_ for window_ in desktop.windows() if window_.element_info.class_name == "#32768"
	        for item_ in window_.descendants(control_type="MenuItem")]


def hover_and_shoot(name):
	"""Moves the mouse cursor over the Start button, and takes a screenshot of the bottom left of the screen."""
	rectangle = start_button.rectangle()
	pywinauto.mouse.move(coords=(rectangle.left + 5, rectangle.top + 5))
	time.sleep(1)
	pywinauto.mouse.move(coords=rectangle.mid_point())
	time.sleep(4)
	width, height = ImageGrab.grab().size
	shot(name, box=(max(0, rectangle.left - 120), max(0, rectangle.top - 120), min(width, rectangle.right + 120), height))
	image = ImageGrab.grab()
	say(name, "pixels at the top left of the button:",
	    [image.getpixel((rectangle.left + dx, rectangle.top + 2)) for dx in (1, 3, 8, 15)])


try:
	ac_box = wait_window(None, "AC line status is off!", 4)
	if ac_box:
		win32gui.PostMessage(ac_box, win32con.WM_CLOSE, 0, 0)
	time.sleep(7)
	width, height = ImageGrab.grab().size
	pywinauto.mouse.move(coords=(width // 2, height // 2))  # the splash screen closes
	tray = wait_window("SysTrayIconPy", None, 30, visible=False)
	say("tray window:", tray)
	time.sleep(3)
	hover_and_shoot("b1_start_button_with_the_taskbar_ignored")
	items = open_menu()
	settings_item, = [item_ for item_ in items if item_.element_info.name.startswith("Settings")]
	settings_item.click_input()
	settings_window = wait_window(None, "Pywinauto Recorder settings", 15)
	say("Settings window:", settings_window)
	time.sleep(1.5)
	dialog = desktop.window(handle=settings_window)
	tab_item, = [tab for tab in dialog.descendants(control_type="TabItem") if tab.element_info.name == "Window filter"]
	tab_item.click_input()
	time.sleep(1)
	shot("b2_window_filter_from_the_tray", settings_window)
	default_button, = [b for b in dialog.descendants(control_type="Button") if b.element_info.name == "Default"
	                   and b.is_visible()]
	default_button.click_input()
	time.sleep(0.5)
	ok_button, = [b for b in dialog.descendants(control_type="Button") if b.element_info.name == "OK"]
	ok_button.click_input()
	time.sleep(2)
	say("config.ini after OK:", config_file.read_text(encoding="utf-8"))
	pywinauto.mouse.move(coords=(width // 2, height // 2))
	time.sleep(1)
	hover_and_shoot("b3_start_button_with_all_the_windows")
	replay("replay with all the windows:")
	pywinauto.keyboard.send_keys("{ESC}")
	time.sleep(0.5)
	pywinauto.mouse.click(coords=(5, 400))  # the desktop: the area of the hidden icons is closed
	time.sleep(1)
	items = open_menu()
	quit_item, = [item_ for item_ in items if item_.element_info.name == "Quit"]
	quit_item.click_input()
	start = time.time()
	app.wait(30)
	say("the application quits in", round(time.time() - start, 1), "seconds")
except Exception:
	say(traceback.format_exc())
	shot("b_error")
finally:
	if app.poll() is None:
		say("killing the application")
		app.kill()
	test_window.kill()
	app_output.close()
	say("exit code:", app.returncode)
	say((out / "filter_app_output.txt").read_text(encoding="utf-8", errors="replace")[-3000:])
	log.close()
