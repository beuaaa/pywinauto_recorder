"""A window with two buttons that writes each action of the mouse in the file given as argument: the event, the button and the place."""
import sys
from PySide6 import QtCore, QtWidgets

app = QtWidgets.QApplication([])
log = open(sys.argv[1], "a", encoding="utf-8")


class Button(QtWidgets.QPushButton):
    def note(self, what, event):
        widget = QtWidgets.QApplication.widgetAt(event.globalPosition().toPoint())
        log.write("%s %s on %s\n" % (event.button().name.replace("Button", ""), what, widget.text() if isinstance(widget, Button) else None))
        log.flush()

    def mousePressEvent(self, event):
        self.note("press", event)
        super().mousePressEvent(event)

    def mouseDoubleClickEvent(self, event):
        self.note("double", event)
        super().mouseDoubleClickEvent(event)

    def mouseReleaseEvent(self, event):
        self.note("release", event)
        super().mouseReleaseEvent(event)


window = QtWidgets.QMainWindow()
window.setWindowTitle("Mouse")
window.resize(500, 200)
central = QtWidgets.QWidget()
layout = QtWidgets.QHBoxLayout(central)
layout.setSpacing(30)
for name in ("Source", "Target"):
    layout.addWidget(Button(name))
window.setCentralWidget(central)
window.move(100, 100)
window.show()
app.exec()
