"""
Temporary script (not merged): the tree of the 'Edit bookmark' dialog box of Chrome. What Pywinauto Recorder sees under
the mouse cursor, before and after a node of the tree is collapsed and expanded again.
"""
import json
import os
import subprocess
import sys
import time
import traceback
from pathlib import Path

import win32con
import win32gui
from PIL import ImageGrab
import pywinauto
from pywinauto_recorder.core import get_wrapper_path, find_elements as core_find_elements

out = Path(sys.argv[1]).absolute()
out.mkdir(parents=True, exist_ok=True)
log = open(out / "chrome_log.txt", "w", encoding="utf-8")
desktop = pywinauto.Desktop(backend="uia")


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
	except Exception:
		say(traceback.format_exc())


def step(name, function):
	say("---", name)
	try:
		function()
	except Exception:
		say(traceback.format_exc())


# A profile of Chrome with folders in the bookmarks bar
profile = Path(os.environ.get("RUNNER_TEMP", str(out))) / "chrome-profile"
(profile / "Default").mkdir(parents=True, exist_ok=True)
ids = iter(range(10, 10000))


def folder(name, children=()):
	return {"type": "folder", "id": str(next(ids)), "name": name, "children": list(children),
	        "date_added": "13340000000000000", "date_modified": "0"}


bookmark_bar = folder("Bookmarks bar", [
	folder("Films", [folder("Action"), folder("Comedy"), folder("Drama")]),
	folder("Best", [folder("Tools"), folder("Python")]),
	folder("OktalSE", [folder("Projects")]),
	folder("Favoris"), folder("Divers"), folder("Dealabs"), folder("English"), folder("UIAutomation"),
	folder("Pywinauto"), folder("Pywinauto_recorder"), folder("Allure"), folder("CI/CD"), folder("Nuitka")])
bookmark_bar["id"] = "1"
bookmarks = {"checksum": "", "version": 1, "roots": {
	"bookmark_bar": bookmark_bar, "other": dict(folder("Other bookmarks"), id="2"),
	"synced": dict(folder("Mobile bookmarks"), id="3")}}
(profile / "Default" / "Bookmarks").write_text(json.dumps(bookmarks), encoding="utf-8")
page = out / "page.html"
page.write_text("<html><head><title>Test page</title></head><body><h1>Test page</h1></body></html>", encoding="utf-8")
chrome_path = next(
	path for path in (
		r"C:\Program Files\Google\Chrome\Application\chrome.exe",
		r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe") if os.path.isfile(path))
say("Python", sys.version, "| pywinauto", pywinauto.__version__, "| screen", ImageGrab.grab().size, "| Chrome", chrome_path)
chrome = subprocess.Popen([
	chrome_path, "--user-data-dir=" + str(profile), "--no-first-run", "--no-default-browser-check", "--disable-sync",
	"--window-position=0,0", "--window-size=1000,700", page.as_uri()])


def wait_for(function, timeout=30, interval=0.5):
	deadline = time.time() + timeout
	while time.time() < deadline:
		try:
			result = function()
			if result:
				return result
		except Exception:
			pass
		time.sleep(interval)
	return None


def browser_window():
	return next((w for w in desktop.windows() if "Test page" in w.window_text()), None)


editor = None


def open_editor():
	global editor
	window = wait_for(browser_window, 60)
	say("browser window:", window.window_text() if window else None)
	window.set_focus()
	time.sleep(2)
	pywinauto.keyboard.send_keys("^d")
	time.sleep(3)
	browser_pid = window.process_id()
	shot("c0_bookmark_added")
	# The folder of the bookmark: its list ends with "Choose another folder...", which opens the 'Edit bookmark' dialog box
	combo_box = next(c for c in window.descendants(control_type="ComboBox"))
	say("combo box:", repr(combo_box.window_text()), combo_box.rectangle())
	combo_box.click_input()
	time.sleep(1.5)
	choose = None
	for top in desktop.windows():
		try:
			elements = top.descendants()
		except Exception:
			continue
		named = [e for e in elements if e.window_text().startswith("Choose another folder")]
		if named:
			say("found in", repr(top.window_text()), top.element_info.class_name, ":",
			    [(e.window_text(), e.element_info.control_type, str(e.rectangle())) for e in named])
			choose = choose or named[0]
	shot("c0_folders")
	if choose is not None:
		choose.click_input()
	else:
		say("'Choose another folder...' is not found: DOWN and ENTER")
		pywinauto.keyboard.send_keys("{DOWN}{ENTER}")
	time.sleep(3)
	shot("c0_after_choose")

	def window_with_a_tree():
		for top in desktop.windows():
			if top.process_id() == browser_pid and top.descendants(control_type="Tree"):
				return top
		return None

	editor = wait_for(window_with_a_tree, 20)
	for top in desktop.windows():
		if top.process_id() == browser_pid:
			say("window of Chrome:", repr(top.window_text()), top.element_info.class_name, top.rectangle())
	say("editor:", editor, editor.element_info.class_name if editor else None)
	time.sleep(2)
	shot("c1_editor", editor.handle)



def uia():
	try:
		from pywinauto.uia_defines import IUIA
	except ImportError:
		from pywinauto.windows.uia_defines import IUIA
	return IUIA()


def focused_element():
	element = uia().iuia.GetFocusedElement()
	return repr(element.CurrentName) + " " + str(element.CurrentControlType)


def deepest_at(hit, x, y):
	"""The deepest descendants of hit whose rectangle contains (x, y), with their depth, from a cached subtree."""
	api = uia()
	cache = api.iuia.CreateCacheRequest()
	for property_id in (30001, 30005, 30003, 30022):  # BoundingRectangle, Name, ControlType, IsOffscreen
		cache.AddProperty(property_id)
	cache.TreeScope = 7  # TreeScope_Subtree
	root = hit.element_info.element.BuildUpdatedCache(cache)
	found = []

	def visit(element, depth):
		rect = element.CachedBoundingRectangle
		if not element.CachedIsOffscreen and rect.left <= x < rect.right and rect.top <= y < rect.bottom and depth:
			found.append((depth, element.CachedName, element.CachedControlType, (rect.left, rect.top, rect.right, rect.bottom)))
		children = element.GetCachedChildren()
		if children:  # a NULL pointer for an element without children
			for i in range(children.Length):
				visit(children.GetElement(i), depth + 1)

	visit(root, 0)
	count = [0]

	def size(element):
		count[0] += 1
		children = element.GetCachedChildren()
		if children:  # a NULL pointer for an element without children
			for i in range(children.Length):
				size(children.GetElement(i))

	size(root)
	found.sort(key=lambda item: -item[0])
	return found, count[0]

def describe(element):
	info = element.element_info
	return repr(info.name) + " " + str(info.control_type)


def probe(title):
	"""For each visible tree item: the element under the mouse cursor at its center, its path and the search."""
	say("=== " + title)
	tree = editor.descendants(control_type="Tree")[0]
	items = tree.descendants(control_type="TreeItem")
	say("tree:", describe(tree), tree.rectangle(), "|", len(items), "tree items | focus:", focused_element())
	for item in items:
		try:
			rect = item.rectangle()
			offscreen = item.element_info.element.CurrentIsOffscreen
			parent = item.parent()
			line = describe(item) + " rect=" + str(rect) + " offscreen=" + str(offscreen) + " parent=" + describe(parent)
			if offscreen or rect.width() <= 0 or rect.height() <= 0:
				say(line)
				continue
			x, y = rect.left + min(60, rect.width() // 2), (rect.top + rect.bottom) // 2
			at_point = desktop.from_point(x, y)
			path_at_point = get_wrapper_path(at_point)
			found_at_point = core_find_elements(path_at_point)
			path_of_item = get_wrapper_path(item)
			found_of_item = core_find_elements(path_of_item)
			if at_point.element_info.control_type != "TreeItem":
				deepest, size = deepest_at(at_point, x, y)
				say("    deepest under the cursor in the " + str(size) + " elements of the subtree: " + str(deepest[:3]))
			say(line + "\n    under the cursor (" + str(x) + ", " + str(y) + "): " + describe(at_point) + " rect=" +
			    str(at_point.rectangle()) + "\n    path under the cursor: " + repr(path_at_point) + " found: " +
			    str(len(found_at_point)) + "\n    path of the item: " + repr(path_of_item) + " found: " +
			    str(len(found_of_item)))
		except Exception:
			say(describe(item), traceback.format_exc())


def item_named(name):
	tree = editor.descendants(control_type="Tree")[0]
	return next(item for item in tree.descendants(control_type="TreeItem") if item.element_info.name == name)


def keyboard_collapse_and_expand():
	probe("at first")
	bar = item_named("Bookmarks bar")
	bar.click_input()
	time.sleep(0.5)
	pywinauto.keyboard.send_keys("{LEFT}")
	time.sleep(1)
	shot("c2_collapsed", editor.handle)
	probe("Bookmarks bar collapsed with LEFT")
	pywinauto.keyboard.send_keys("{RIGHT}")
	time.sleep(1)
	shot("c3_expanded_again", editor.handle)
	probe("Bookmarks bar expanded again with RIGHT")
	time.sleep(3)
	probe("3 seconds later")


def mouse_expand_films():
	films = item_named("Films")
	films.double_click_input()
	time.sleep(1)
	probe("Films expanded by a double click")
	item_named("Films").double_click_input()
	time.sleep(1)
	item_named("Films").double_click_input()
	time.sleep(1)
	shot("c4_films_expanded_again", editor.handle)
	probe("Films collapsed and expanded again by double clicks")
	name_field = next(e for e in editor.descendants(control_type="Edit") if e.window_text() == "Test page")
	name_field.click_input()
	time.sleep(1)
	shot("c5_focus_in_the_name", editor.handle)
	probe("the focus is in the field Name")


step("open the editor", open_editor)
if editor is not None:
	step("keyboard", keyboard_collapse_and_expand)
	step("mouse", mouse_expand_films)

# Pywinauto Recorder over the tree: at first, then after the node is collapsed and expanded again
app_output = open(out / "app_output.txt", "w", encoding="utf-8")
app = subprocess.Popen([sys.executable, "-u", "pywinauto_recorder.py"], stdout=app_output, stderr=subprocess.STDOUT)


def hover(name, title):
	rect = item_named(name).rectangle()
	pywinauto.mouse.move(coords=(rect.left + 30, (rect.top + rect.bottom) // 2))
	time.sleep(2.5)
	shot(title, editor.handle, margin=120)


def recorder_over_the_tree():
	ac_box = wait_for(lambda: win32gui.FindWindow(None, "AC line status is off!"), 6)
	if ac_box:
		win32gui.PostMessage(ac_box, win32con.WM_CLOSE, 0, 0)
	time.sleep(8)
	width, height = ImageGrab.grab().size
	pywinauto.mouse.move(coords=(width - 50, height // 2))  # the splash screen closes
	time.sleep(4)
	editor.set_focus()
	time.sleep(1)
	hover("Best", "r1_best_at_first")
	hover("OktalSE", "r2_oktalse_at_first")
	bar = item_named("Bookmarks bar")
	bar.click_input()
	time.sleep(0.5)
	pywinauto.keyboard.send_keys("{LEFT}")
	time.sleep(1)
	pywinauto.keyboard.send_keys("{RIGHT}")
	time.sleep(1)
	hover("Best", "r3_best_after_collapse_and_expand")
	hover("OktalSE", "r4_oktalse_after_collapse_and_expand")
	time.sleep(12)  # the cache of the recorder keeps the elements 10 seconds
	hover("Best", "r5_best_12_seconds_later")


if editor is not None:
	step("recorder", recorder_over_the_tree)
app.kill()
app_output.close()
chrome.kill()
say((out / "app_output.txt").read_text(encoding="utf-8", errors="replace")[-4000:])
log.close()
