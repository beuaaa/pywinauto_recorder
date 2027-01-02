"""Two windows with the same content, "Error" and "Warning". Each click on a button is written in the file given as argument."""
import sys
from PySide6 import QtWidgets

app = QtWidgets.QApplication([])
log = open(sys.argv[1], "a", encoding="utf-8")
windows = []


def clicked(title, name):
    log.write(title + ": " + name + "\n")
    log.flush()


for i, title in enumerate(("Error", "Warning")):
    window = QtWidgets.QMainWindow()
    window.setWindowTitle(title)
    window.resize(360, 160)
    central = QtWidgets.QWidget()
    layout = QtWidgets.QHBoxLayout(central)
    for name in ("OK", "Details"):
        button = QtWidgets.QPushButton(name)
        button.clicked.connect(lambda _=False, title=title, name=name: clicked(title, name))
        layout.addWidget(button)
    window.setCentralWidget(central)
    window.move(60 + 450 * i, 100)
    window.show()
    windows.append(window)
app.exec()
