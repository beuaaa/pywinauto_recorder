"""A small Qt 6 application with trees, for the experiments: python qt_app.py <number of rows of the big branch>"""
import sys

from PySide6 import QtCore, QtGui, QtWidgets

rows = int(sys.argv[1]) if len(sys.argv) > 1 else 50
app = QtWidgets.QApplication(sys.argv)
window = QtWidgets.QMainWindow()
window.setWindowTitle("Qt tree test")
window.setGeometry(100, 100, 900, 600)


def add(parent, tree):
	for name, children in tree:
		item = QtGui.QStandardItem(name)
		item.setEditable(False)
		parent.appendRow(item)
		add(item, children)


model = QtGui.QStandardItemModel()
model.setHorizontalHeaderLabels(["Name"])
add(model.invisibleRootItem(), [
	("Project", [
		("Weather", [("Clouds", []), ("Rain", [])]),
		("Scene", [
			("Part list", []),
			("Truck", [("Part list", [("Wheel", []), ("Wheel", []), ("Door", [])]), ("Sensor", [("IR", [])])]),
			("Car", [("Part list", [("Wheel", [])])]),
			("Names", [("a\\b", []), ("*", []), ("x#[1]", []), ("", []), ("RegEx: z", [])]),
		]),
		("Many", [("Row %d" % i, []) for i in range(rows)]),
	])])

dock = QtWidgets.QDockWidget("Explorer")
dock.setObjectName("Explorer")
view = QtWidgets.QTreeView()
view.setModel(model)
view.setHeaderHidden(True)
view.expand(model.index(0, 0))
dock.setWidget(view)
window.addDockWidget(QtCore.Qt.LeftDockWidgetArea, dock)

tree = QtWidgets.QTreeWidget()
tree.setObjectName("options")
tree.setHeaderLabels(["Option", "Value"])
for name, value, checked in (("Alpha", "1", True), ("Beta", "2", False)):
	top = QtWidgets.QTreeWidgetItem([name, value])
	top.setCheckState(0, QtCore.Qt.Checked if checked else QtCore.Qt.Unchecked)
	top.addChild(QtWidgets.QTreeWidgetItem(["Child of " + name, "v"]))
	tree.addTopLevelItem(top)
tree.expandAll()
window.setCentralWidget(tree)
window.resizeDocks([dock], [350], QtCore.Qt.Horizontal)
window.show()
window.raise_()
window.activateWindow()
print("ready", QtCore.qVersion(), app.devicePixelRatio(), flush=True)
if len(sys.argv) > 2 and sys.argv[2] == "expand":
	view.expandAll()
sys.exit(app.exec())
