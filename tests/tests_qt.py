"""
Tests of the items of the trees of a Qt application: the argument item= with the backend uia (see qt_trees and qt_server).

They need PySide6 for the application qt_app.py, a 64-bit Python, and a desktop: the mouse cursor moves.
"""

import json
import os
import queue
import subprocess
import sys
import threading
import time

import pytest

from pywinauto_recorder import backends, player, qt_server, qt_trees
from pywinauto_recorder.player import FailedSearch, UIPath

pytest.importorskip("PySide6")

EXPLORER = "Qt test application||Window->Explorer->||Tree"
"""The path of the tree "Explorer". The type of its dock is Window with Qt 6.5, and Pane with the last versions."""
OPTIONS = "Qt test application||Window->||Tree"


class _QtApplication:
	"""The application qt_app.py, and the events that it writes."""

	def __init__(self, *options, **environment):
		self.process = subprocess.Popen(
			[sys.executable, os.path.join(os.path.dirname(os.path.abspath(__file__)), "qt_app.py")] + list(options),
			stdout=subprocess.PIPE, env=dict(os.environ, **environment), encoding="utf-8")
		self._events = queue.Queue()
		threading.Thread(target=self._read_events, daemon=True).start()
		self.ready = self.event("ready", timeout=60)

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


@pytest.fixture
def qt_application():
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
	t0 = time.time()
	item = player.find(tree, item=r"*\Scene\Car\Part list\Wheel")
	print("find", time.time() - t0)
	assert application.server_is_loaded()
	assert application.events() == []
	t0 = time.time()
	player.click(item, duration=0)
	print("click", time.time() - t0)
	assert application.event("clicked")["rows"] == [0, 1, 2, 0, 0]
	for path, rows in (
			(r"*\Many\Row 250", [0, 2, 250]), (r"*\Many\Row 299", [0, 2, 299]), ("*", [0]),
			(["*", "Scene", "Names", "a\\b"], [0, 1, 3, 0]), (r"*\Scene\Names\RegEx: $", [0, 1, 3, 3]),
			(r"*\Scene\Truck\Part list\Wheel#[1]", [0, 1, 1, 0, 1]), (r"*\Lazy\Created", [0, 3, 0])):
		t0 = time.time()
		player.click(tree, item=path, duration=0)
		print("click", path, time.time() - t0)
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
	player.find_cache_clear()
	application = qt_application("--expand-all")
	monkeypatch.setattr(qt_server, "_MINIMUM_QT_VERSION", (7, 0, 0))
	tree = player.find(EXPLORER)
	player.click(tree, item=r"*\Scene", duration=0)  # the item is in the view
	assert application.event("clicked")["path"] == ["Project", "Scene"]
	item = player.find(tree, item=r"*\Many\Row 250")
	with pytest.raises(qt_server.QtServerUnavailable, match="'Row 250' is out of the view(.|\n)*needs Qt 7.0.0 or later"):
		item.rectangle()
	with pytest.raises(ValueError, match="The item 'Lazy' is collapsed: the Qt server is needed to read its children"):
		player.find(tree, item=r"*\Lazy\Created")
	assert not application.server_is_loaded()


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
	t0 = time.time()
	for row, path in zip(rows, expected):
		x, y = (row.left + min(row.right, tree.rectangle().right)) // 2, (row.top + row.bottom) // 2
		assert uia.recorded_from_point(x, y) == tree
		item = uia.item_from_point(tree, x, y)
		assert (item.path, item.exact) == (path, False)
		assert uia.item_from_point(tree, row.left - 5, y) == item._replace(exact=True)  # on the button of the item
		assert player.find(tree, item=item.path).rectangle() == item.rectangle
	print("25 rows", time.time() - t0)
	assert not application.server_is_loaded()


def test_recorded_items_of_a_tree_with_columns(qt_application):
	"""Tests what the Recorder records on a check box, on the second column, on the header and under the last row."""
	application = qt_application()
	uia = backends.get_backend("uia")
	tree = player.find(OPTIONS)
	alpha, child, beta = qt_trees._DisplayedTree(tree.element_info).rows().rows[:3]
	y = (beta.top + beta.bottom) // 2
	assert uia.recorded_from_point(beta.right - 5, y) == tree
	assert uia.item_from_point(tree, beta.right - 5, y)[::2] == ("Beta", False)
	check_box = uia.item_from_point(tree, beta.left + 10, y)
	assert check_box[::2] == ("Beta", True)
	value = uia.recorded_from_point(beta.right + 20, y)
	assert (value.element_info.control_type, value.element_info.name) == ("TreeItem", "2")
	assert uia.item_from_point(tree, beta.right + 20, y) is None
	for point in ((beta.left, alpha.top - 5), (beta.left, tree.rectangle().bottom - 20)):
		assert uia.recorded_from_point(*point) == tree
		assert uia.item_from_point(tree, *point) is None
	player.click(tree, item="Beta", duration=0)
	assert application.event("clicked") == {"event": "clicked", "path": ["Beta"], "column": 0, "checked": False}
	from pywinauto_recorder.recorder import _click_event, _get_script_line, ElementEvent, Strategy
	import mouse
	events = [
		ElementEvent(Strategy.unique_path, tree.rectangle(), OPTIONS, check_box), mouse.MoveEvent(beta.left + 10, y, 0),
		mouse.ButtonEvent("down", "left", 0), mouse.ButtonEvent("up", "left", 0)]
	line = _get_script_line(_click_event(events, 2, 3, 1, (4, 4)), "", False)
	print(line)
	player.PlayerSettings.mouse_move_duration, duration = 0, player.PlayerSettings.mouse_move_duration
	exec(line, vars(player))
	player.PlayerSettings.mouse_move_duration = duration
	assert application.event("clicked") == {"event": "clicked", "path": ["Beta"], "column": 0, "checked": True}


def test_drag_and_drop_of_items(qt_application):
	"""Tests a drag and drop from an item to another one: item1= and item2=."""
	application = qt_application()
	item = player.drag_and_drop(OPTIONS, OPTIONS, item1=r"Alpha\Child of Alpha", item2="Gamma", duration=0.5)
	assert item.text() == "Gamma"
	print(application.event("inserted"))


def test_methods_of_an_item(qt_application):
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


def test_qt_server(qt_application):
	"""
	Tests the Qt server: the connection is closed after its use, and another process can connect. It waits when the
	server is busy. A reply can be longer than the buffer of the pipe.
	"""
	application = qt_application("--long-texts")
	pid = application.process.pid

	def connect_from_another_process(timeout):
		return subprocess.Popen(
			[sys.executable, "-c", _CONNECTION, str(pid), str(timeout)], stdout=subprocess.PIPE, encoding="utf-8",
			cwd=os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

	tree = player.find(EXPLORER)
	with qt_server.connection(pid) as server:
		assert server.request("Ping")["pid"] == pid
		with qt_server.connection(pid) as same_server:
			assert same_server is server
		server_tree = qt_trees._ServerTree(server, tree)
		texts = [server_tree.text(item) for item in server_tree.children(())]
		assert len(texts) == 2001 and texts[2000] == "Item 1999 " + "x" * 90
		t0 = time.time()
		for _ in range(1000):
			server.request("Ping")
		print("request", (time.time() - t0) / 1000)
		with pytest.raises(qt_server.QtServerError, match="GetItemText") as error:
			server.request("GetItemText", element_id=server_tree._id, path=[5000])
		assert error.value.status == qt_server.INVALID_VALUE
		assert "another process is connected" in connect_from_another_process(0.5).communicate()[0]
		waiting = connect_from_another_process(20)
		time.sleep(2)
		assert waiting.poll() is None
	assert waiting.communicate()[0].split()[-1] == str(pid)
	assert connect_from_another_process(5).communicate()[0].split()[-1] == str(pid)
	t0 = time.time()
	rows = qt_trees._DisplayedTree(tree.element_info).rows()
	print("rows", len(rows.rows), time.time() - t0)
	application.close()
	with pytest.raises(qt_server.QtServerError):
		with qt_server.connection(pid):
			pass


def test_recorder(qt_application, tmp_path):
	from pywinauto_recorder.recorder import Recorder
	application = qt_application()
	recorder = Recorder()
	recorder.output_folder = str(tmp_path)
	try:
		recorder.start_recording()
		for path in (r"*\Scene", r"*\Many"):
			item = player.move(EXPLORER, item=path, duration=0)
			start = time.time()
			while time.time() - start < 20:
				event = recorder.get_last_element_event()
				if event is not None and event.item is not None and event.item.path == path:
					break
				time.sleep(0.05)
			print(path, time.time() - start, event)
			time.sleep(0.2)
			player.click(item, duration=0)
			time.sleep(0.5)
		script = recorder.stop_recording()
	finally:
		recorder.quit()
	print(open(script, encoding="utf-8").read())
	application.events()
	assert player.playback(filename=script, wait_for_enter=False)
	assert application.events() == ["clicked", "clicked"]
