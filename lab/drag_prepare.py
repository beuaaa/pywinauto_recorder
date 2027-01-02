"""Adds a log to copies of tests/qt_app.py and tests/conftest.py: python drag_prepare.py folder_of_the_tests log_file"""
import sys

folder, log = sys.argv[1:3]
path = folder + "/qt_app.py"
text = open(path, encoding="utf-8").read()
assert text.count("def main():\n") == 1
text = text.replace("def main():\n", '''import os
import time


def note(what, **values):
	with open(%r, "a", encoding="utf-8") as file:
		file.write("%%.3f app %%d %%s %%s\\n" %% (time.time(), os.getpid(), what, values or ""))


class LoggedTree(QtWidgets.QTreeWidget):
	def text_at(self, event):
		item = self.itemAt(event.position().toPoint())
		return item and item.text(0)

	def mousePressEvent(self, event):
		note("press", item=self.text_at(event))
		super().mousePressEvent(event)

	def mouseDoubleClickEvent(self, event):
		note("double click", item=self.text_at(event))
		super().mouseDoubleClickEvent(event)

	def mouseMoveEvent(self, event):
		note("move", item=self.text_at(event), buttons=event.buttons().value)
		super().mouseMoveEvent(event)

	def mouseReleaseEvent(self, event):
		note("release", item=self.text_at(event))
		super().mouseReleaseEvent(event)

	def startDrag(self, actions):
		note("startDrag")
		super().startDrag(actions)
		note("end of startDrag")

	def dragEnterEvent(self, event):
		note("dragEnter", item=self.text_at(event))
		super().dragEnterEvent(event)

	def dragMoveEvent(self, event):
		super().dragMoveEvent(event)
		note("dragMove", item=self.text_at(event), accepted=event.isAccepted())

	def dragLeaveEvent(self, event):
		note("dragLeave")
		super().dragLeaveEvent(event)

	def dropEvent(self, event):
		note("drop", item=self.text_at(event))
		super().dropEvent(event)

	def changeEvent(self, event):
		note("change", type=event.type().name)
		super().changeEvent(event)

	def focusInEvent(self, event):
		note("focus in")
		super().focusInEvent(event)

	def focusOutEvent(self, event):
		note("focus out")
		super().focusOutEvent(event)


QtWidgets.QTreeWidget = LoggedTree
note("START")


def main():
''' % log)
open(path, "w", encoding="utf-8").write(text)

path = folder + "/conftest.py"
with open(path, "a", encoding="utf-8") as file:
    file.write('''

from pywinauto_recorder import player as _player

_mouse_event = _player.win32api_mouse_event
_names = {_player.MOUSEEVENTF_LEFTDOWN: "PRESS", _player.MOUSEEVENTF_LEFTUP: "RELEASE"}


def _logged_mouse_event(event, x, y, *args):
	with open(%r, "a", encoding="utf-8") as file:
		file.write("%%.3f PLAYER %%s (%%d, %%d)\\n" %% (time.time(), _names.get(event, "MOVE"), x, y))
	return _mouse_event(event, x, y, *args)


_player.win32api_mouse_event = _logged_mouse_event


@pytest.hookimpl(hookwrapper=True)
def pytest_runtest_call(item):
	with open(%r, "a", encoding="utf-8") as file:
		file.write("%%.3f TEST %%s\\n" %% (time.time(), item.name))
	outcome = yield
	with open(%r, "a", encoding="utf-8") as file:
		file.write("%%.3f RESULT %%s %%s\\n" %% (time.time(), item.name, "ok" if outcome.excinfo is None else "FAILED"))
''' % (log, log, log))
