"""
A small Qt 6 application with trees, for tests_qt.py: python qt_app.py [options]

It writes an event in JSON on a line of its standard output when the user clicks on an item, expands an item...:
{"event": "clicked", "path": ["Project", "Scene"], "rows": [0, 1]}. The options are:

--expand-all         all the items of the tree "Explorer" are expanded
--scroll-per-pixel   the tree "Explorer" scrolls by pixels instead of rows
--animated           the tree "Explorer" animates the expansion of its items
--wide               the column of the tree "Explorer" is wider than the tree, which has a horizontal scroll bar
--long-texts         the tree "Explorer" has 2000 more items of 100 characters at the first level
--slow-drag          the tree "Options" needs 1 s to start a drag
"""

import json
import sys
import time

from PySide6 import QtCore, QtGui, QtWidgets


TREE = [
	("Project", [
		("Weather", [("Clouds", []), ("Rain", [])]),
		("Scene", [
			("Part list", []),
			("Truck", [("Part list", [("Wheel", []), ("Wheel", []), ("Door", [])]), ("Sensor", [("IR", [])])]),
			("Car", [("Part list", [("Wheel", [])])]),
			("Names", [(name, []) for name in ("a\\b", "*", "x#[1]", "", "RegEx: z", 'quote"')]),
		]),
		("Many", [("Row %d" % number, []) for number in range(300)]),
		("Lazy", []),
	])]


class ExplorerView(QtWidgets.QTreeView):
	"""A class of the application: its name is the class of the element."""


class OptionsTree(QtWidgets.QTreeWidget):
	"""A tree that may be slow to start a drag, like the one of an application that prepares a lot of data."""

	drag_delay = 0.0

	def startDrag(self, actions):
		time.sleep(self.drag_delay)
		super().startDrag(actions)


class ExplorerModel(QtGui.QStandardItemModel):
	"""The child of the item "Lazy" is created when it is expanded."""

	def hasChildren(self, parent=QtCore.QModelIndex()):
		return parent.data() == "Lazy" or super().hasChildren(parent)

	def create_child(self, parent):
		if parent.data() == "Lazy" and not self.rowCount(parent):
			add_items(self.itemFromIndex(parent), [("Created", [])])


def add_items(parent, tree):
	for name, children in tree:
		item = QtGui.QStandardItem(name)
		item.setEditable(False)
		parent.appendRow(item)
		add_items(item, children)


def write_event(name, **values):
	print(json.dumps(dict(values, event=name)), flush=True)


def write_index(name, index):
	path, rows = [], []
	while index.isValid():
		path.insert(0, index.siblingAtColumn(0).data())
		rows.insert(0, index.row())
		index = index.parent()
	write_event(name, path=path, rows=rows)


def explorer(options):
	"""Returns the dock "Explorer": a tree whose items are mostly collapsed."""
	model = ExplorerModel()
	add_items(model.invisibleRootItem(), TREE)
	if "--long-texts" in options:
		add_items(model.invisibleRootItem(), [("Item %d " % number + "x" * 90, []) for number in range(2000)])
	view = ExplorerView()
	view.setModel(model)
	view.setHeaderHidden(True)
	view.setAnimated("--animated" in options)
	if "--scroll-per-pixel" in options:
		view.setVerticalScrollMode(QtWidgets.QAbstractItemView.ScrollPerPixel)
	if "--wide" in options:
		view.header().setStretchLastSection(False)
		view.setColumnWidth(0, 900)
	view.expand(model.index(0, 0))
	if "--expand-all" in options:
		view.expandAll()
	view.expanded.connect(model.create_child)
	view.expanded.connect(lambda index: write_index("expanded", index))
	view.clicked.connect(lambda index: write_index("clicked", index))
	view.doubleClicked.connect(lambda index: write_index("doubleClicked", index))
	view.setContextMenuPolicy(QtCore.Qt.CustomContextMenu)
	view.customContextMenuRequested.connect(lambda position: write_index("contextMenu", view.indexAt(position)))
	dock = QtWidgets.QDockWidget("Explorer")
	dock.setObjectName("Explorer")
	dock.setWidget(view)
	return dock


def options_tree(options):
	"""Returns the tree "Options": 2 columns, a header, check boxes, and items that can be dragged."""
	tree = OptionsTree()
	tree.drag_delay = 1.0 if "--slow-drag" in options else 0.0
	tree.setObjectName("options")
	tree.setHeaderLabels(["Option", "Value"])
	for name, value in (("Alpha", "1"), ("Beta", "2"), ("Gamma", "3")):
		item = QtWidgets.QTreeWidgetItem([name, value])
		item.setCheckState(0, QtCore.Qt.Unchecked)
		item.addChild(QtWidgets.QTreeWidgetItem(["Child of " + name, "v"]))
		tree.addTopLevelItem(item)
	tree.expandAll()
	tree.itemClicked.connect(lambda item, column: write_event(
		"clicked", path=[item.text(0)], column=column, checked=item.checkState(0) == QtCore.Qt.Checked))
	tree.setDragDropMode(QtWidgets.QAbstractItemView.InternalMove)
	tree.model().rowsInserted.connect(lambda parent, first, last: write_event("inserted", parent=parent.data()))
	return tree


def main():
	app = QtWidgets.QApplication(sys.argv[:1])
	window = QtWidgets.QMainWindow(None, QtCore.Qt.WindowStaysOnTopHint)
	window.setWindowTitle("Qt test application")
	dock = explorer(sys.argv[1:])
	window.addDockWidget(QtCore.Qt.LeftDockWidgetArea, dock)
	window.setCentralWidget(options_tree(sys.argv[1:]))
	available = app.primaryScreen().availableGeometry()
	window.setGeometry(available.left() + 20, available.top() + 40, 600, min(550, available.height() - 60))
	window.resizeDocks([dock], [300], QtCore.Qt.Horizontal)
	window.show()
	window.raise_()
	window.activateWindow()
	QtCore.QTimer.singleShot(500, lambda: write_event("ready", qt=QtCore.qVersion(), scale=window.devicePixelRatio()))
	sys.exit(app.exec())


if __name__ == "__main__":
	main()
