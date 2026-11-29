"""
Temporary script (not merged): the tab "Colors" of the Settings window, the 'Color' dialog box, and the frames drawn by
pywinauto_recorder.py with the colors of config.ini, then with the colors changed in the Settings window.
"""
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

out = Path(sys.argv[1]).absolute()
out.mkdir(parents=True, exist_ok=True)
log = open(out / "colors_log.txt", "w", encoding="utf-8")


def say(*args):
	print(*args)
	print(*args, file=log, flush=True)


def shot(name, hwnd=None, margin=12, box=None):
	try:
		if hwnd:
			left, top, right, bottom = win32gui.GetWindowRect(hwnd)
			box = (left - margin, top - margin, right + margin, bottom + margin)
		image = ImageGrab.grab(bbox=box, all_screens=True)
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


def settings_window():
	settings = Settings()
	settings.colors.update(unique_element=(128, 0, 255))
	settings.transparencies.update(frames=25)
	window = sw.SettingsWindow(settings, on_ok=lambda new_settings: say("on_ok:", new_settings.colors, new_settings.transparencies))
	thread = threading.Thread(target=window.show, daemon=True)
	thread.start()
	deadline = time.time() + 20
	while not (window.hwnd and win32gui.IsWindowVisible(window.hwnd)) and time.time() < deadline:
		time.sleep(0.05)
	time.sleep(1)
	dialog = pywinauto.Desktop(backend="uia").window(handle=window.hwnd)
	tab_item, = [item for item in dialog.descendants(control_type="TabItem") if item.element_info.name == "Colors"]
	tab_item.click_input()
	time.sleep(0.8)
	pywinauto.mouse.move(coords=(5, 5))
	time.sleep(0.5)
	say("selected tab:", window._selected_page())
	shot("c1_colors_tab", window.hwnd)
	page = window.pages[2]
	for element in pywinauto.Desktop(backend="uia").window(handle=page).descendants():
		info = element.element_info
		if info.control_type in ("Button", "Slider", "Text"):
			say("UIA", repr(info.control_type), repr(info.name))
	thread_id = win32process.GetWindowThreadProcessId(window.hwnd)[0]
	button = window._item(sw._COLOR_ROWS[0].button_id)
	pywinauto.mouse.click(coords=center(button))
	color_dialog = dialog_of_thread(thread_id, window.hwnd)
	say("Color dialog:", color_dialog, repr(win32gui.GetWindowText(color_dialog)) if color_dialog else None)
	time.sleep(1)
	shot("c2_color_dialog", color_dialog or window.hwnd)
	if color_dialog:
		for control_id, value in ((706, 255), (707, 0), (708, 128)):
			win32gui.SendMessage(win32gui.GetDlgItem(color_dialog, control_id), win32con.WM_SETTEXT, 0, str(value))
		time.sleep(0.3)
		pywinauto.mouse.click(coords=center(win32gui.GetDlgItem(color_dialog, win32con.IDOK)))
		time.sleep(1)
	say("unique element after the Color dialog:", window._colors.get("unique_element"))
	trackbar = window._item(sw._TRANSPARENCY_ROWS[0].trackbar_id)
	pywinauto.mouse.click(coords=center(trackbar))
	time.sleep(0.3)
	pywinauto.keyboard.send_keys("{END}")
	time.sleep(0.6)
	say("frames transparency after END:", window._transparency(sw._TRANSPARENCY_ROWS[0]),
	    win32gui.GetWindowText(window._item(sw._TRANSPARENCY_ROWS[0].value_id)))
	pywinauto.mouse.move(coords=(5, 5))
	shot("c3_transparency_100", window.hwnd)
	pywinauto.keyboard.send_keys("{HOME}")
	time.sleep(0.6)
	shot("c4_transparency_0", window.hwnd)
	pywinauto.keyboard.send_keys("{PGDN}{PGDN}{RIGHT}{RIGHT}")
	time.sleep(0.6)
	say("frames transparency after 2 PAGE DOWN and 2 RIGHT:", window._transparency(sw._TRANSPARENCY_ROWS[0]))
	focused = []
	for _ in range(11):
		pywinauto.keyboard.send_keys("{TAB}")
		time.sleep(0.2)
		focus = pywinauto.uia_defines.IUIA().iuia.GetFocusedElement()
		focused.append((focus.CurrentControlType, focus.CurrentName, focus.CurrentAutomationId))
	say("TAB order:", focused)
	pywinauto.mouse.click(coords=center(window._item(sw.IDC_COLORS_DEFAULT)))
	time.sleep(0.6)
	pywinauto.mouse.move(coords=(5, 5))
	shot("c5_default", window.hwnd)
	window._set_color(sw._COLOR_ROWS[1], (255, 255, 255))
	window._invalidate_previews()
	time.sleep(0.5)
	shot("c6_white_color", window.hwnd)
	pywinauto.mouse.click(coords=center(window._item(win32con.IDOK)))
	thread.join(10)
	say("closed by OK:", not thread.is_alive(), window.result.colors if window.result else None)


step("settings window", settings_window)

# The application: custom colors in config.ini
config_file = Path.home() / "Pywinauto recorder" / "config.ini"
config_file.parent.mkdir(parents=True, exist_ok=True)
config_file.write_text(
	"[colors]\nunique_element = #8000FF\nframes_transparency = 0\nelement_outline = #FF8000\nparent_outline = #00C0C0\n"
	"information_transparency = 30\n", encoding="utf-8")
app_output = open(out / "colors_app_output.txt", "w", encoding="utf-8")
app = subprocess.Popen(
	[sys.executable, "-u", "-m", "pywinauto_recorder"], stdout=app_output, stderr=subprocess.STDOUT)
desktop = pywinauto.Desktop(backend="uia")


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
	for window in desktop.windows():
		for button in window.descendants(control_type="Button"):
			if button.element_info.name.startswith("Pywinauto recorder"):
				return button
	return None


def open_menu():
	tray_icon().click_input(button="right")
	time.sleep(1.5)
	return [item for window in desktop.windows() if window.element_info.class_name == "#32768"
	        for item in window.descendants(control_type="MenuItem")]


def hover_and_shoot(name):
	"""Moves the mouse cursor over the button Start of the taskbar, and takes a screenshot of the bottom of the screen."""
	start = desktop.window(class_name="Shell_TrayWnd").child_window(title="Start", control_type="Button")
	rectangle = start.rectangle()
	pywinauto.mouse.move(coords=(rectangle.left + 5, rectangle.top + 5))
	time.sleep(1)
	pywinauto.mouse.move(coords=rectangle.mid_point())
	time.sleep(4)
	width, height = ImageGrab.grab().size
	shot(name + "_screen")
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
	hover_and_shoot("c7_frames_with_the_colors_of_config_ini")
	items = open_menu()
	settings_item, = [item for item in items if item.element_info.name.startswith("Settings")]
	settings_item.click_input()
	settings = wait_window(None, "Pywinauto Recorder settings", 15)
	say("Settings window:", settings)
	time.sleep(1.5)
	dialog = desktop.window(handle=settings)
	tab_item, = [item for item in dialog.descendants(control_type="TabItem") if item.element_info.name == "Colors"]
	tab_item.click_input()
	time.sleep(1)
	shot("c8_colors_tab_from_the_tray", settings)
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
	hover_and_shoot("c9_frames_with_the_default_colors")
	pywinauto.keyboard.send_keys("{ESC}")
	time.sleep(0.5)
	pywinauto.mouse.click(coords=(5, 400))  # the desktop: the area of the hidden icons is closed
	time.sleep(1)
	items = open_menu()
	quit_item, = [item for item in items if item.element_info.name == "Quit"]
	quit_item.click_input()
	start = time.time()
	app.wait(30)
	say("the application quits in", round(time.time() - start, 1), "seconds")
except Exception:
	say(traceback.format_exc())
	shot("c_error")
finally:
	if app.poll() is None:
		say("killing the application")
		app.kill()
	app_output.close()
	say("exit code:", app.returncode)
	say((out / "colors_app_output.txt").read_text(encoding="utf-8", errors="replace")[-3000:])
	log.close()
