"""
Tests of the items of the trees of the Qt applications: the argument item= with the backend uia (see qt_trees and
qt_server).

The tests with qt_application start the application qt_app.py: they need PySide6, a 64-bit Python and a desktop, where
they move the mouse cursor. They are skipped without PySide6.
"""

import json
import os
import queue
import subprocess
import sys
import threading
import time
import types

import mouse
import pytest
import pywintypes

from pywinauto_recorder import backends, items, player, qt_server, qt_trees, recorder
from pywinauto_recorder.player import FailedSearch, PlayerSettings, UIPath
from pywinauto_recorder.qt_trees import Row, ShownRows

COLLAPSED, EXPANDED, LEAF = 0, 1, 3


# ------------------------------------------ rows ------------------------------------------

def _rows(*rows, indentation=20, left=101):
	"""Returns Row objects, from the (level, text, state) of each one."""
	return [Row(text, left + level * indentation, 18 * number, 400, 18 * number + 18, state)
	        for number, (level, text, state) in enumerate(rows)]


_SCENE = (
	(0, "Scene", EXPANDED), (1, "Truck", EXPANDED), (2, "Wheel", LEAF), (2, "Wheel", LEAF), (1, "Car", EXPANDED),
	(2, "Wheel", LEAF), (1, "Boat", COLLAPSED))


def test_hierarchy_of_the_rows():
	"""Tests the parents and the children found from the indentation of the rows, and the item paths of the Recorder."""
	rows = ShownRows(_rows(*_SCENE), 100)
	assert [rows.parent(item) for item in range(1, 8)] == [0, 1, 2, 2, 1, 5, 1]
	assert (rows.children(0), rows.children(1), rows.children(2), rows.children(7)) == ([1], [2, 5, 7], [3, 4], [])
	assert [items.recorded_item_path(rows, item) for item in (1, 2, 3, 4, 6, 7)] == [
		"*", r"*\Truck", r"*\Truck\Wheel#[0]", r"*\Truck\Wheel#[1]", r"*\Car\Wheel", r"*\Boat"]
	# Several roots: their names are written. Qt 5 gives the same state to all the items.
	rows = ShownRows(_rows((0, "A", LEAF), (1, "B", LEAF), (0, "C", LEAF)), 100)
	assert [items.recorded_item_path(rows, item) for item in (1, 2, 3)] == ["A", r"A\B", "C"]
	assert ShownRows([]).children(0) == []


def test_hierarchy_of_the_rows_unknown():
	"""Tests the trees whose hierarchy is unknown: a tree that changed while it was read, or without indentation."""
	with pytest.raises(RuntimeError, match="The tree is changing: the parent of the item 'Wheel' is not expanded"):
		ShownRows(_rows((0, "Scene", EXPANDED), (1, "Truck", COLLAPSED), (2, "Wheel", LEAF)), 100)
	with pytest.raises(RuntimeError, match="The items of the tree are not indented"):
		ShownRows(_rows(*_SCENE, indentation=0), 100)
	# The children of the expanded items are hidden by the application: the items are on the same level
	rows = ShownRows(_rows((0, "A", EXPANDED), (0, "B", EXPANDED), left=121), 100)
	assert rows.children(0) == [1, 2]


def test_search_in_the_rows():
	"""Tests the items found in the rows, the identity of an item, and the search in a collapsed item."""
	rows = ShownRows(_rows(*_SCENE))

	def search(path):
		return qt_trees._search(rows, items.parse_item_path(path))

	assert (search("Scene"), search(r"*\*"), search(r"*\Car\Wheel"), search(r"*\Plane")) == ([1], [2, 5, 7], [6], [])
	assert (search(r"*\Truck\Wheel"), search(r"*\Truck\Wheel#[1]"), search(r"*\Truck\Wheel#[2]")) == ([3, 4], [4], [])
	with pytest.raises(qt_trees._CollapsedItem, match="Boat"):
		search(r"*\*\Wheel")
	identity = qt_trees._identity(rows, 4)
	assert identity == [("Scene", 0), ("Truck", 0), ("Wheel", 1)]
	assert qt_trees._find(rows, identity) == 4
	assert qt_trees._find(rows, [("Scene", 0), ("Truck", 0), ("Wheel", 2)]) is None


def test_part_of_a_row_in_the_view():
	"""Tests the rows that can be clicked: their whole height, and enough of their width, are in the view."""
	view = qt_trees.RECT(100, 100, 400, 300)
	for left, top, right, bottom, height_in_view, width_in_view in (
			(120, 100, 400, 118, True, True), (120, 90, 400, 108, False, True), (120, 290, 400, 308, False, True),
			(120, 100, 900, 118, True, True), (390, 100, 900, 118, True, False), (390, 100, 398, 118, True, True),
			(-500, 100, 90, 118, True, False)):
		row = Row("", left, top, right, bottom, LEAF)
		assert qt_trees._is_height_in_view(row, view) is height_in_view, row
		assert qt_trees._is_width_in_view(row, view) is width_in_view, row
	row = Row("", 120, 270, 400, 288, LEAF)
	assert qt_trees._is_height_in_view(row, view) and not qt_trees._is_height_in_view(row, view, margin=20)


class _FakeTree:
	"""A tree whose rows are read one by one: the reading of a row lasts 0.125 s."""

	element_info = types.SimpleNamespace(rectangle=types.SimpleNamespace(left=100))

	def __init__(self, clock, *rows):
		self.clock, self.rows, self.numbers_read = clock, _rows(*rows), []

	def count(self):
		return len(self.rows)

	def row(self, number):
		self.clock[0] += 0.125
		self.numbers_read.append(number)
		return self.rows[number]


def test_rows_read_in_several_times_by_the_recorder(monkeypatch):
	"""
	Tests the rows read for the Recorder: in several times if the application is busy, again if the row under the mouse
	cursor or one of its ancestors changed, if the number of rows changed, or after a while.
	"""
	clock = [1000.0]
	monkeypatch.setattr(qt_trees, "time", types.SimpleNamespace(monotonic=lambda: clock[0]))
	finder, tree = qt_trees.ItemFinder(), _FakeTree(clock, *_SCENE)

	def numbers_read(item, tree_id="id"):
		tree.numbers_read = []
		try:
			rows = finder._shown_rows(tree, tree_id, item)
			assert items.recorded_item_path(rows, item) == (r"*\Car\Wheel" if item == 6 else r"*\Truck")
		except RuntimeError as error:
			assert "not all read" in str(error)
		return tree.numbers_read

	# The first row is read to know if the tree changed since the last time
	in_three_times = [[0, 0, 1, 2], [0, 3, 4, 5], [0, 6]]
	assert [numbers_read(6) for _ in range(3)] == in_three_times
	assert [numbers_read(6), numbers_read(2)] == [[5, 4, 0], [1, 0]]  # the item and its ancestors
	assert numbers_read(6, "other id") == [0, 0, 1, 2]
	assert [numbers_read(6) for _ in range(3)] == in_three_times
	tree.rows[4] = tree.rows[4]._replace(text="Lorry")
	assert numbers_read(6) == [5, 4, 0, 0, 1, 2]
	tree.rows[4] = tree.rows[4]._replace(text="Car")
	assert [numbers_read(6) for _ in range(2)] == in_three_times[1:]
	clock[0] += 30
	assert numbers_read(6) == [5, 4, 0]  # the reading lasted 0.875 s: the rows are kept during 44 s
	clock[0] += 30
	assert numbers_read(6) == [0, 0, 1, 2]


def test_tree_too_long_to_read_for_the_recorder(monkeypatch):
	"""Tests that the Recorder gives up the reading of a large tree, or of a busy application, for some minutes."""
	clock = [1000.0]
	monkeypatch.setattr(qt_trees, "time", types.SimpleNamespace(monotonic=lambda: clock[0]))
	finder, tree = qt_trees.ItemFinder(), _FakeTree(clock, *[(0, "Item", LEAF)] * 100)

	def read():
		tree.numbers_read = []
		with pytest.raises(RuntimeError) as exc_info:
			finder._shown_rows(tree, "id", 50)
		return str(exc_info.value), tree.numbers_read[-1]

	assert [read() for _ in range(9)] == [("The rows of the tree are not all read.", 3 * i + 2) for i in range(9)]
	assert [read() for _ in range(2)] == [("The rows of the tree are too long to read.", 0)] * 2
	clock[0] += 200
	assert read() == ("The rows of the tree are not all read.", 2)


# ------------------------------------------ Qt server ------------------------------------------

class _FakeServer:
	"""A Qt server whose application has 2 screens, the second one with a scaling of 150 %, and a few widgets."""

	def __init__(self, windows):
		self.windows = windows
		self.requests = []

	def request(self, action, element_id=None):
		self.requests.append((action, element_id))
		if action == "GetAppInfo":
			return {"screens": [{"geom": [0, 0, 1920, 1080], "dpr": 1.0}, {"geom": [1920, 0, 1280, 720], "dpr": 1.5}]}
		widgets = self.windows if action == "GetRoots" else self._children(self.windows, element_id)
		return [{key: value for key, value in widget.items() if key != "children"} for widget in widgets]

	def _children(self, widgets, element_id):
		for widget in widgets:
			if widget["id"] == element_id:
				return widget["children"]
			children = self._children(widget["children"], element_id)
			if children is not None:
				return children
		return None


def _widget(widget_id, control_type, rect, children=(), name="", visible=True, class_name="BrowserView"):
	return {"id": widget_id, "control_type": control_type, "class": class_name, "rect": rect, "name": name,
	        "visible": visible, "children": list(children)}


def _tree_wrapper(rectangle, window_name):
	window = types.SimpleNamespace(element_info=types.SimpleNamespace(name=window_name))
	return types.SimpleNamespace(
		rectangle=lambda: qt_trees.RECT(*rectangle), element_info=types.SimpleNamespace(class_name="BrowserView"),
		top_level_parent=lambda: window)


def test_find_the_tree_in_the_qt_server():
	"""
	Tests that the tree found with UI Automation is found in the Qt server with its class and its rectangle, converted with
	the scaling of its screen, and with the name of its window if 2 windows have the same rectangle.
	"""
	tree_rect = [1940, 50, 200, 400]  # on the second screen: 1920 + 20 * 1.5...
	server = _FakeServer([
		_widget(1, "Window", [1920, 0, 800, 600], [
			_widget(2, "Pane", [1920, 30, 300, 500], [
				_widget(3, "Tree", tree_rect, visible=False), _widget(4, "Tree", tree_rect, class_name="OtherView"),
				_widget(5, "Tree", tree_rect)]),
			_widget(6, "Pane", [2300, 30, 300, 500])], name="A"),
		_widget(7, "Window", [0, 0, 800, 600], name="Other screen"),
		_widget(8, "Window", [1920, 0, 800, 600], [_widget(9, "Tree", tree_rect)], name="B")])
	assert qt_trees._find_tree_id(server, _tree_wrapper((1950, 75, 2251, 674), "A")) == 5  # 1 pixel of rounding
	assert ("GetChildren", 6) not in server.requests and ("GetChildren", 7) not in server.requests
	assert qt_trees._find_tree_id(server, _tree_wrapper((1950, 75, 2250, 675), "B")) == 9
	with pytest.raises(qt_server.QtServerError, match="Several trees of the application have the same rectangle"):
		qt_trees._find_tree_id(server, _tree_wrapper((1950, 75, 2250, 675), "C"))
	with pytest.raises(qt_server.QtServerError, match="does not find the tree of class 'BrowserView'"):
		qt_trees._find_tree_id(server, _tree_wrapper((1950, 75, 2250, 600), "A"))


def test_application_that_cannot_load_the_qt_server(monkeypatch, tmp_path):
	"""Tests the applications where the Qt server is not loaded: another version or another compiler of Qt, no rights."""
	qt6_core = tmp_path / "Qt6Core.dll"
	versions = {}
	loaded = []
	monkeypatch.setattr(qt_server, "win32api", types.SimpleNamespace(GetFileVersionInfo=lambda path, key: dict(
		FileVersionMS=versions["version"][0] << 16 | versions["version"][1], FileVersionLS=versions["version"][2] << 16)))
	monkeypatch.setattr(qt_server, "is64bitprocess", lambda pid: pid != 32)
	monkeypatch.setattr(qt_server, "is_x64_Python", lambda: True)
	monkeypatch.setattr(qt_server, "_load_library", lambda pid, path: loaded.append((pid, os.path.basename(path))))
	modules = {}
	monkeypatch.setattr(qt_server, "_modules", lambda pid: dict(modules, **({"qt6_srv.dll": ""} if loaded else {})))

	def error(pid=7):
		with pytest.raises(qt_server.QtServerUnavailable) as exc_info:
			qt_server._load_server(pid)
		return str(exc_info.value)

	assert "does not use the DLLs of Qt 6" in error()
	modules["qt6core.dll"] = str(qt6_core)
	qt6_core.write_bytes(b"...\0_ZN16QCoreApplication14applicationPidEv\0...")
	versions["version"] = (6, 5, 2)
	assert error() == "The application uses Qt 6.5.2, and the Qt server needs Qt 6.5.3 or later."
	versions["version"] = (6, 5, 3)
	assert "not compiled with Visual C++" in error()
	assert "needs a 64-bit application" in error(pid=32)
	qt6_core.write_bytes(b"...\0?applicationPid@QCoreApplication@@SA_JXZ\0...")
	assert loaded == []
	qt_server._load_server(7)
	qt_server._load_server(7)  # it is already loaded
	assert loaded == [(7, "qt6_srv.dll")]

	def access_denied(pid):
		raise pywintypes.error(5, "OpenProcess", "Access is denied.")

	monkeypatch.setattr(qt_server, "_modules", access_denied)
	assert "Access is denied. Run the script as administrator if the application runs as administrator." in error()


class _FakePipe:
	"""A pipe of Windows: the replies come in parts, after some calls of PeekNamedPipe."""

	def __init__(self, monkeypatch, parts, peeks_before_a_part=3):
		self.parts, self.peeks, self.peeks_before_a_part = list(parts), 0, peeks_before_a_part
		self.clock = 0.0
		monkeypatch.setattr(qt_server, "win32pipe", types.SimpleNamespace(PeekNamedPipe=self.peek))
		monkeypatch.setattr(qt_server, "win32file", types.SimpleNamespace(
			WriteFile=lambda handle, message: None, ReadFile=self.read))
		monkeypatch.setattr(qt_server, "time", types.SimpleNamespace(perf_counter=lambda: self.clock, sleep=self.sleep))

	def sleep(self, seconds):
		self.clock += seconds or 0.001

	def peek(self, handle, size):
		self.peeks += 1
		if not self.parts or self.peeks % self.peeks_before_a_part:
			return b"", 0, 0
		return b"", len(self.parts[0]), 0

	def read(self, handle, size):
		part = self.parts.pop(0)
		return 234 if self.parts else 0, part  # ERROR_MORE_DATA: the message has other parts


def test_replies_of_the_qt_server(monkeypatch):
	"""Tests the replies: a message longer than the buffer of the pipe, an error, a busy or a closed application."""
	reply = json.dumps({"status_code": 0, "value": ["é" * 100, "b"]}).encode("utf-8")
	_FakePipe(monkeypatch, [reply[:100], reply[100:250], reply[250:]])
	assert qt_server._Pipe(1).request("GetItems", element_id=3) == ["é" * 100, "b"]
	_FakePipe(monkeypatch, [b'{"status_code": 7, "message": "Tree item row not found"}'])
	with pytest.raises(qt_server.QtServerError, match="answers to GetItemText: Tree item row not found") as exc_info:
		qt_server._Pipe(1).request("GetItemText", path=[5])
	assert exc_info.value.status == qt_server.INVALID_VALUE
	_FakePipe(monkeypatch, [])
	with pytest.raises(qt_server.QtServerError, match="has not answered for 10.0 s: it is busy"):
		qt_server._Pipe(1).request("Ping")

	def broken_pipe(handle, size):
		raise pywintypes.error(109, "PeekNamedPipe", "The pipe has been ended.")

	monkeypatch.setattr(qt_server, "win32pipe", types.SimpleNamespace(PeekNamedPipe=broken_pipe))
	with pytest.raises(qt_server.QtServerError, match="does not answer any more: The pipe has been ended."):
		qt_server._Pipe(1).request("Ping")


# ------------------------------------------ application ------------------------------------------

_HERE = os.path.dirname(os.path.abspath(__file__))

EXPLORER = "Qt test application||Window->Explorer->||Tree"
"""The path of the tree "Explorer". The type of its dock is Window with Qt 6.5, and Pane with the last versions."""
OPTIONS = "Qt test application||Window->||Tree"


class _QtApplication:
	"""The application qt_app.py, and the events that it writes."""

	def __init__(self, *options, **environment):
		self.process = subprocess.Popen(
			[sys.executable, os.path.join(_HERE, "qt_app.py")] + list(options), stdout=subprocess.PIPE,
			env=dict(os.environ, **environment), encoding="utf-8")
		self._events = queue.Queue()
		threading.Thread(target=self._read_events, daemon=True).start()
		self.event("ready", timeout=60)

	def _read_events(self):
		for line in self.process.stdout:
			self._events.put(json.loads(line))

	def event(self, name, timeout=10):
		"""Returns the next event of this name: the other ones are forgotten."""
		deadline = time.time() + timeout
		while True:
			event = self._events.get(timeout=max(0.0, deadline - time.time()))
			if event["event"] == name:
				return event

	def events(self):
		"""Returns the names of the events written since the last call."""
		time.sleep(0.3)
		events = []
		while not self._events.empty():
			events.append(self._events.get()["event"])
		return events

	def server_is_loaded(self):
		return "qt6_srv.dll" in qt_server._modules(self.process.pid)

	def close(self):
		self.process.kill()
		self.process.wait()
		player.find_cache_clear()


@pytest.fixture
def qt_application():
	pytest.importorskip("PySide6")
	applications = []

	def start(*options, **environment):
		applications.append(_QtApplication(*options, **environment))
		return applications[-1]

	yield start
	for application in applications:
		application.close()


def test_click_on_displayed_items(qt_application):
	"""Tests the clicks on the items that the tree displays: the Qt server is not loaded in the application."""
	application = qt_application()
	with UIPath("Qt test application||Window"):
		item = player.click("Explorer->||Tree", item=r"Project\Scene", duration=0)
		assert application.event("clicked")["path"] == ["Project", "Scene"]
		player.double_click("Explorer->||Tree", item=["*", "Weather"], duration=0)
		assert application.event("doubleClicked")["path"] == ["Project", "Weather"]
		player.right_click("Explorer->||Tree", item=r"*\RegEx: M", duration=0)
		assert application.event("contextMenu")["path"] == ["Project", "Many"]
	assert isinstance(item, backends.TreeItem)
	assert (item.text(), item.path, item.is_expanded()) == ("Scene", r"Project\Scene", False)
	player.click(item, duration=0)
	assert application.event("clicked")["path"] == ["Project", "Scene"]
	player.click(item, duration=-1)  # the mouse cursor moves: Qt has no message to click on an item
	assert application.event("clicked")["path"] == ["Project", "Scene"]
	assert not application.server_is_loaded()


@pytest.mark.parametrize("options, environment", [
	((), {}), (("--scroll-per-pixel", "--animated"), {}), (("--wide",), {}), ((), {"QT_SCALE_FACTOR": "1.5"})])
def test_click_on_items_that_are_not_displayed(qt_application, options, environment):
	"""
	Tests the clicks on the items of collapsed items and on the ones out of the view: the search does not expand them, the
	click expands their ancestors and scrolls the tree. The tree scrolls by rows or by pixels, with a scaling or not.
	"""
	application = qt_application(*options, **environment)
	tree = player.find(EXPLORER)
	item = player.find(tree, item=r"*\Scene\Car\Part list\Wheel")
	assert application.server_is_loaded()
	assert application.events() == []
	player.click(item, duration=0)
	assert application.event("clicked")["rows"] == [0, 1, 2, 0, 0]
	for path, rows in (
			(r"*\Many\Row 250", [0, 2, 250]), (r"*\Many\Row 299", [0, 2, 299]), ("*", [0]),
			(["*", "Scene", "Names", "a\\b"], [0, 1, 3, 0]), (r"*\Scene\Names\RegEx: $", [0, 1, 3, 3]),
			(r"*\Scene\Truck\Part list\Wheel#[1]", [0, 1, 1, 0, 1]), (r"*\Lazy\Created", [0, 3, 0])):
		player.click(tree, item=path, duration=0)
		assert application.event("clicked")["rows"] == rows, path


def test_items_not_found(qt_application, monkeypatch):
	"""Tests the errors of item=: several items, no item, and a Qt server that cannot be loaded in the application."""
	application = qt_application()
	tree = player.find(EXPLORER)
	with pytest.raises(FailedSearch, match=r"There are 2 items that match the item path(.|\n)*Add #\[n\]"):
		player.find(tree, item=r"*\Scene\Truck\Part list\Wheel")
	with pytest.raises(FailedSearch, match="No item found with the item path .'.', 'Scene', 'Boat'."):
		player.find(tree, item=["*", "Scene", "Boat"], timeout=0.1)
	assert player.exists(tree, item=r"*\Scene\Boat", timeout=0.1) is None
	with pytest.raises(ValueError, match="'win32', or of a tree of a Qt application"):
		player.find("Qt test application||Window", item="*")
	application.close()
	application = qt_application("--expand-all")
	monkeypatch.setattr(qt_server, "_MINIMUM_QT_VERSION", (7, 0, 0))
	tree = player.find(EXPLORER)
	player.click(tree, item=r"*\Scene", duration=0)  # the item is in the view
	assert application.event("clicked")["path"] == ["Project", "Scene"]
	item = player.find(tree, item=r"*\Many\Row 250")
	with pytest.raises(qt_server.QtServerUnavailable, match=r"Row 250' is out of the view.*needs Qt 7\.0\.0 or later"):
		item.rectangle()
	application.close()
	application = qt_application()
	with pytest.raises(ValueError, match="The item 'Scene' is collapsed: the Qt server is needed to read its children"):
		player.find(EXPLORER, item=r"*\Scene\Truck")
	assert not application.server_is_loaded()


def test_suggested_corrections(qt_application):
	"""
	Tests RepairMode.suggest with UI Automation and with the Qt server: the path of a tree whose dock has another name,
	another title of the window, a level that does not exist, and the items of a collapsed item.
	"""
	qt_application()

	def suggestion(window, path, item=None):
		with UIPath(window), pytest.raises(FailedSearch) as exc_info:
			player.find(path, timeout=0.5, item=item)
		return str(exc_info.value).splitlines()[1:]

	window, path = "Qt test application||Window", "Explorer->||Tree"
	for old_path in ("explorer->||Tree", "Explorer->||Group->||Tree", "Explorer dock->||Tree"):
		assert suggestion(window, old_path) == [
			'Suggestion: in the script, replace "' + old_path + '" with "Explorer->||Tree".',
			"The closest element has the path '" + window + "->Explorer->||Tree'."]
	assert suggestion("Qt application||Window", path)[0] == \
		'Suggestion: in the script, replace "Qt application||Window" with "' + window + '".'
	assert suggestion(window, path, item=r"*\Scenes\Truck\Part list\Door") == [
		r'Suggestion: in the script, replace item=r"*\Scenes\Truck\Part list\Door" with '
		r'item=r"*\Scene\Truck\Part list\Door".']
	assert suggestion(window, path, item=r"*\Scene\Truck\Part list\Window") == [
		r"'Window' is not found in '*\Scene\Truck\Part list', whose items are: 'Wheel', 'Door'."]


def test_recorded_items(qt_application):
	"""
	Tests the items that the Recorder records: the tree and the item path of the row under the mouse cursor, which the
	Player finds again. The Qt server is not loaded in the application.
	"""
	application = qt_application("--expand-all")
	uia = backends.get_backend("uia")
	tree = player.find(EXPLORER)
	expected = [
		"*", r"*\Weather", r"*\Weather\Clouds", r"*\Weather\Rain", r"*\Scene", r"*\Scene\Part list", r"*\Scene\Truck",
		r"*\Scene\Truck\Part list", r"*\Scene\Truck\Part list\Wheel#[0]", r"*\Scene\Truck\Part list\Wheel#[1]",
		r"*\Scene\Truck\Part list\Door", r"*\Scene\Truck\Sensor", r"*\Scene\Truck\Sensor\IR", r"*\Scene\Car",
		r"*\Scene\Car\Part list", r"*\Scene\Car\Part list\Wheel", r"*\Scene\Names", r"*\Scene\Names\RegEx: a.b$",
		r"*\Scene\Names\RegEx: [*]$", r"*\Scene\Names\RegEx: x#.1[]]$", r"*\Scene\Names\RegEx: $",
		r"*\Scene\Names\RegEx: RegEx: z$", r'*\Scene\Names\quote"', r"*\Many", r"*\Many\Row 0"]
	rows = qt_trees._DisplayedTree(tree.element_info).rows().rows
	for row, path in zip(rows, expected):
		x, y = (row.left + min(row.right, tree.rectangle().right)) // 2, (row.top + row.bottom) // 2
		assert uia.recorded_from_point(x, y) == tree
		item = uia.item_from_point(tree, x, y)
		assert (item.path, item.exact) == (path, False)
		assert uia.item_from_point(tree, row.left - 5, y) == item._replace(exact=True)  # on the button of the item
		assert player.find(tree, item=item.path).rectangle() == item.rectangle
	assert not application.server_is_loaded()


def test_recorded_items_of_a_tree_with_columns(qt_application, monkeypatch):
	"""
	Tests what the Recorder records on a check box, whose position is written and replayed, on the second column, on the
	header and under the last row.
	"""
	application = qt_application()
	uia = backends.get_backend("uia")
	tree = player.find(OPTIONS)
	alpha, child, beta = qt_trees._DisplayedTree(tree.element_info).rows().rows[:3]
	y = (beta.top + beta.bottom) // 2
	assert uia.recorded_from_point(beta.right - 5, y) == tree
	assert uia.item_from_point(tree, beta.right - 5, y)[::2] == ("Beta", False)
	value = uia.recorded_from_point(beta.right + 20, y)
	assert (value.element_info.control_type, value.element_info.name) == ("TreeItem", "2")
	assert uia.item_from_point(tree, beta.right + 20, y) is None
	for point in ((beta.left, alpha.top - 5), (beta.left, tree.rectangle().bottom - 20)):
		assert uia.recorded_from_point(*point) == tree
		assert uia.item_from_point(tree, *point) is None
	player.click(tree, item="Beta", duration=0)
	assert application.event("clicked") == {"event": "clicked", "path": ["Beta"], "column": 0, "checked": False}
	check_box = uia.item_from_point(tree, beta.left + 10, y)
	assert check_box[::2] == ("Beta", True)
	event = recorder._click_event([
		recorder.ElementEvent(recorder.Strategy.unique_path, tree.rectangle(), OPTIONS, check_box),
		mouse.MoveEvent(beta.left + 10, y, 0), mouse.ButtonEvent("down", "left", 0), mouse.ButtonEvent("up", "left", 0)],
		2, 3, 1, (4, 4))
	monkeypatch.setattr(PlayerSettings, "mouse_move_duration", 0)
	exec(recorder._get_script_line(event, "", False), vars(player))
	assert application.event("clicked") == {"event": "clicked", "path": ["Beta"], "column": 0, "checked": True}


def test_drag_and_drop_of_items(qt_application):
	"""Tests a drag and drop from an item to another one."""
	application = qt_application()
	item = player.drag_and_drop(OPTIONS, OPTIONS, item1=r"Alpha\Child of Alpha", item2="Gamma", duration=0.5)
	assert item.text() == "Gamma"
	assert application.event("inserted")["parent"] == "Gamma"


def test_methods_of_an_item(qt_application):
	"""Tests the methods of an item that change it, or that read its children."""
	application = qt_application()
	tree = player.find(EXPLORER)
	scene = player.find(tree, item=r"*\Scene")
	assert [child.path for child in scene.children()] == [
		"Project\\Scene\\" + name for name in ("Part list", "Truck", "Car", "Names")]
	assert not scene.is_expanded()
	truck = scene.children()[1].expand()
	assert application.events() == ["expanded", "expanded"]
	assert scene.is_expanded() and truck.is_expanded()
	scene.collapse()
	assert not scene.is_expanded()
	assert truck.is_expanded()  # it is not displayed any more, but it stays expanded
	scene.draw_outline()
	with pytest.raises(AttributeError):
		scene.select()


def test_drag_and_drop_in_a_slow_application(qt_application):
	"""
	Tests a drag and drop in an application that needs 1 s to start it: the button is released when it is ready.

	Before, the button was released too early, and the application missed the drop. It happened sometimes in the CI with an
	application that is not slow: the first drag and drop since the start of Windows is slower than the next ones.
	"""
	application = qt_application("--slow-drag")
	player.drag_and_drop(OPTIONS, OPTIONS, item1=r"Alpha\Child of Alpha", item2="Gamma", duration=0.5)
	assert application.event("inserted")["parent"] == "Gamma"


_CONNECTION = """
import sys
from pywinauto_recorder import qt_server
qt_server._CONNECTION_TIMEOUT = float(sys.argv[2])
try:
	with qt_server.connection(int(sys.argv[1])) as server:
		print(server.request('Ping')['pid'])
except qt_server.QtServerError as error:
	print(error)
"""


def test_connections_with_the_qt_server(qt_application):
	"""
	Tests the connections: another process can connect after the use of the server, and waits when the server is busy. The
	backend 'qt6' of pywinauto, in the same process, does not keep the server busy. A reply can be very long.
	"""
	pid = qt_application("--long-texts").process.pid

	def connect_from_another_process(timeout):
		return subprocess.Popen(
			[sys.executable, "-c", _CONNECTION, str(pid), str(timeout)], stdout=subprocess.PIPE, encoding="utf-8",
			cwd=os.path.dirname(_HERE))

	tree = player.find(EXPLORER)
	with qt_server.connection(pid) as server:
		assert server.request("Ping")["pid"] == pid
		with qt_server.connection(pid) as same_server:
			assert same_server is server
		server_tree = qt_trees._ServerTree(server, tree)
		texts = [server_tree.text(item) for item in server_tree.children(())]
		assert len(texts) == 2001 and texts[2000] == "Item 1999 " + "x" * 90
		with pytest.raises(qt_server.QtServerError, match="GetItemText") as exc_info:
			server.request("GetItemText", element_id=server_tree._id, path=[5000])
		assert exc_info.value.status == qt_server.INVALID_VALUE
		assert "another process is connected" in connect_from_another_process(0.5).communicate()[0]
		waiting = connect_from_another_process(20)
		time.sleep(2)
		assert waiting.poll() is None
	assert waiting.communicate()[0].split()[-1] == str(pid)

	from injectlib.channel import InjectedBrokenPipeError
	from pywinauto.qt.qt6_element_info import Qt6ElementInfo

	def windows_given_by_pywinauto():
		for _ in range(100):
			try:
				return [window.name for window in Qt6ElementInfo().children(process=pid)]
			except InjectedBrokenPipeError:
				time.sleep(0.05)  # injectlib does not wait for the server, which is closing the last connection

	assert windows_given_by_pywinauto() == ["Qt test application"]
	with qt_server.connection(pid) as server:
		assert server.request("Ping")["pid"] == pid
	assert windows_given_by_pywinauto() == ["Qt test application"]
	qt_server._release_pipe_of_pywinauto(pid)
	assert connect_from_another_process(5).communicate()[0].split()[-1] == str(pid)


def test_connection_with_a_closed_application(qt_application):
	application = qt_application()
	with pytest.raises(qt_server.QtServerError):
		with qt_server.connection(application.process.pid) as server:
			application.close()
			server.request("Ping")
	with pytest.raises(qt_server.QtServerUnavailable):
		with qt_server.connection(application.process.pid):
			pass


def test_record_and_replay_the_clicks_on_items(qt_application, tmp_path):
	"""Tests the whole Recorder: the script of 2 clicks on the items of a tree, and its replay."""
	application = qt_application()
	qt_recorder = recorder.Recorder()
	qt_recorder.output_folder = str(tmp_path)
	try:
		qt_recorder.start_recording()
		for path in (r"*\Scene", r"*\Many"):
			item = player.move(EXPLORER, item=path, duration=0)
			deadline = time.time() + 20
			while getattr(getattr(qt_recorder.get_last_element_event(), "item", None), "path", None) != path:
				assert time.time() < deadline
				time.sleep(0.05)
			player.click(item, duration=0)
			time.sleep(0.5)  # 2 clicks, not a double click
		script = qt_recorder.stop_recording()
	finally:
		qt_recorder.quit()
	with open(script, encoding="utf-8") as file:
		lines = [line.strip() for line in file]
	assert [line for line in lines if "click" in line] == [
		r'click(u"||Tree", item=r"*\Scene")', r'click(u"||Tree", item=r"*\Many")']
	application.events()
	assert player.playback(filename=script, wait_for_enter=False)
	assert application.events() == ["clicked", "clicked"]
