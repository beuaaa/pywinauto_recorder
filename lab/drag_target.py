"""Another application, whose button "Target" takes the drop. It may be slow when the drag arrives."""
import json
import os
import time
from PySide6 import QtCore, QtWidgets


def write(name, **values):
    print(json.dumps(dict(values, event=name)), flush=True)


class Target(QtWidgets.QPushButton):
    def dragEnterEvent(self, event):
        write("log", what="TARGET dragEnter", t=time.time())
        time.sleep(float(os.environ.get("SLOW_TARGET") or "0"))
        event.acceptProposedAction()

    def dragMoveEvent(self, event):
        event.acceptProposedAction()

    def dropEvent(self, event):
        write("log", what="TARGET drop", t=time.time())
        event.acceptProposedAction()
        write("dropped")


app = QtWidgets.QApplication([])
window = QtWidgets.QMainWindow(None, QtCore.Qt.WindowStaysOnTopHint)
window.setWindowTitle("Drag target")
button = Target("Target")
button.setAcceptDrops(True)
window.setCentralWidget(button)
window.setGeometry(700, 60, 260, 200)
window.show()
QtCore.QTimer.singleShot(500, lambda: write("ready"))
app.exec()
