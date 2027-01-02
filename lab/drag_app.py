"""The application qt_app.py, which also writes what the tree receives during a drag and drop, and which can be slow."""
import os
import sys
import time

import qt_app
from PySide6 import QtWidgets


def slow(name):
    time.sleep(float(os.environ.get(name) or "0"))


class LoggedTree(qt_app.OptionsTree if hasattr(qt_app, "OptionsTree") else QtWidgets.QTreeWidget):
    def note(self, what, **values):
        qt_app.write_event("log", what=what, t=time.time(), **values)

    def text_at(self, event):
        item = self.itemAt(event.position().toPoint())
        return item and item.text(0)

    def mousePressEvent(self, event):
        self.note("press", item=self.text_at(event))
        slow("SLOW_PRESS")
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        self.note("move", item=self.text_at(event), buttons=event.buttons().value)
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        self.note("release", item=self.text_at(event))
        super().mouseReleaseEvent(event)

    def startDrag(self, actions):
        self.note("startDrag")
        slow("SLOW_START")
        super().startDrag(actions)
        self.note("end of startDrag")

    def dragEnterEvent(self, event):
        self.note("dragEnter", item=self.text_at(event))
        slow("SLOW_ENTER")
        super().dragEnterEvent(event)

    def dragMoveEvent(self, event):
        super().dragMoveEvent(event)
        self.note("dragMove", item=self.text_at(event), accepted=event.isAccepted())

    def dropEvent(self, event):
        self.note("drop", item=self.text_at(event))
        super().dropEvent(event)


qt_app.OptionsTree = QtWidgets.QTreeWidget = LoggedTree
qt_app.main()
