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

from pywinauto_recorder import backends, player, qt_server
from pywinauto_recorder.player import FailedSearch, UIPath

pytest.importorskip("PySide6")

EXPLORER = "Qt test application||Window->Explorer->||Tree"
"""The path of the tree "Explorer". The type of its dock is Window with Qt 6.5, and Pane with the last versions."""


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
		"""Returns the events written since the last call."""
		time.sleep(0.5)
		events = []
		while not self._events.empty():
			events.append(self._events.get())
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
	tree = player.find(EXPLORER)
	print(tree.element_info.class_name, tree.rectangle(), application.ready)
	with UIPath("Qt test application||Window"):
		item = player.click("Explorer->||Tree", item=r"Project\Scene", duration=0)
		assert application.event("clicked")["path"] == ["Project", "Scene"]
		player.double_click("Explorer->||Tree", item=["*", "Weather"], duration=0)
		assert application.event("doubleClicked")["path"] == ["Project", "Weather"]
		player.right_click("Explorer->||Tree", item=r"*\Many", duration=0)
		assert application.event("contextMenu")["path"] == ["Project", "Many"]
	assert isinstance(item, backends.TreeItem)
	assert not application.server_is_loaded()


def test_click_on_an_item_of_collapsed_items(qt_application):
	application = qt_application()
	tree = player.find(EXPLORER)
	t0 = time.time()
	item = player.find(tree, item=r"*\Scene\Car\Part list\Wheel")
	print("find", time.time() - t0)
	assert [event for event in application.events() if event["event"] == "expanded"] == []
	t0 = time.time()
	player.click(item, duration=0)
	print("click", time.time() - t0)
	assert application.event("clicked")["path"] == ["Project", "Scene", "Car", "Part list", "Wheel"]
	t0 = time.time()
	player.click(tree, item=r"*\Many\Row 250", duration=0)
	print("click far", time.time() - t0)
	assert application.event("clicked")["path"] == ["Project", "Many", "Row 250"]
	player.click(tree, item=["*", "Scene", "Names", "a\\b"], duration=0)
	assert application.event("clicked")["path"] == ["Project", "Scene", "Names", "a\\b"]
	player.click(tree, item=r"*\Lazy\Created", duration=0)
	assert application.event("clicked")["path"] == ["Project", "Lazy", "Created"]
	with pytest.raises(FailedSearch, match="There are 2 items"):
		player.find(tree, item=r"*\Scene\Truck\Part list\Wheel", timeout=1)
	player.click(tree, item=r"*\Scene\Truck\Part list\Wheel#[1]", duration=0)
	assert application.event("clicked")["rows"] == [0, 1, 1, 0, 1]
