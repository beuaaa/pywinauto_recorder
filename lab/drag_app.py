"""The application qt_app.py, which also writes what the tree receives during a drag and drop, with the time."""
import sys
import time

import qt_app
from PySide6 import QtWidgets


class LoggedTree(QtWidgets.QTreeWidget):
    moves = 0

    def note(self, what, **values):
        qt_app.write_event("log", what=what, t=time.time(), **values)

    def text_at(self, event):
        item = self.itemAt(event.position().toPoint())
        return item and item.text(0)

    def mousePressEvent(self, event):
        self.note("press", item=self.text_at(event))
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        self.moves += 1
        self.note("move", item=self.text_at(event), buttons=event.buttons().value)
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        self.note("release", item=self.text_at(event))
        super().mouseReleaseEvent(event)

    def startDrag(self, actions):
        self.note("startDrag")
        super().startDrag(actions)
        self.note("end of startDrag")

    def dragEnterEvent(self, event):
        self.note("dragEnter", item=self.text_at(event))
        super().dragEnterEvent(event)

    def dragMoveEvent(self, event):
        super().dragMoveEvent(event)
        self.note("dragMove", item=self.text_at(event), accepted=event.isAccepted())

    def dragLeaveEvent(self, event):
        self.note("dragLeave")
        super().dragLeaveEvent(event)

    def dropEvent(self, event):
        self.note("drop", item=self.text_at(event))
        super().dropEvent(event)


QtWidgets.QTreeWidget = LoggedTree
qt_app.main()
