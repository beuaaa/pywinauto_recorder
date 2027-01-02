"""
A window whose title changes at each click on its buttons. Each click is written in the file given as argument, with the title
of the window at the time of the click.
"""
import sys
from PySide6 import QtWidgets

app = QtWidgets.QApplication([])
log = open(sys.argv[1], "a", encoding="utf-8")
window = QtWidgets.QMainWindow()
window.resize(500, 200)
page = [1]


def show(change, name=None):
    if name:
        log.write("Page %d: %s\n" % (page[0], name))
        log.flush()
    page[0] += change
    window.setWindowTitle("Page %d - Application" % page[0])


central = QtWidgets.QWidget()
layout = QtWidgets.QHBoxLayout(central)
layout.setSpacing(30)
for text, step in (("Previous", -1), ("Next", 1)):
    button = QtWidgets.QPushButton(text)
    button.clicked.connect(lambda _=False, step=step, text=text: show(step, text))
    layout.addWidget(button)
window.setCentralWidget(central)
show(0)
window.move(100, 100)
window.show()
app.exec()
