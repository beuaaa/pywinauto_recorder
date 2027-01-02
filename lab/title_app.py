"""A window whose title gives the number of the page: the buttons change it."""
import sys
from PySide6 import QtWidgets

app = QtWidgets.QApplication([])
window = QtWidgets.QMainWindow()
window.resize(500, 200)
page = [1]


def show(change):
    page[0] += change
    window.setWindowTitle("Page %d - Application" % page[0])


central = QtWidgets.QWidget()
layout = QtWidgets.QHBoxLayout(central)
for text, step in (("Previous", -1), ("Next", 1)):
    button = QtWidgets.QPushButton(text)
    button.clicked.connect(lambda _=False, step=step: show(step))
    layout.addWidget(button)
window.setCentralWidget(central)
show(0)
window.move(100, 100)
window.show()
app.exec()
