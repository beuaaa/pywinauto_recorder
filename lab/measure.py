"""Measures: the duration of the reading of the rows, the memory that the application keeps, the backend qt6 of pywinauto."""
import os
import sys
import time
import traceback

import psutil
here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(os.path.dirname(here), "tests"))
from pywinauto_recorder import backends, player, qt_server, qt_trees
import tests_qt

QT5 = len(sys.argv) > 1
application = tests_qt._QtApplication("--expand-all")
print(application.ready)
process = psutil.Process(application.process.pid)
tree = player.find(tests_qt.EXPLORER)
print(tree.element_info.class_name, tree.element_info.auto_id)
displayed = qt_trees._DisplayedTree(tree.element_info)
memory = process.memory_info().private
for i in range(5):
	t0 = time.perf_counter()
	for _ in range(20):
		rows = displayed.rows()
	duration = (time.perf_counter() - t0) / 20
	new_memory = process.memory_info().private
	print("rows", len(rows.rows), "%.1f ms" % (duration * 1000), "%.3f ms per row" % (duration * 1000 / len(rows.rows)),
	      "memory +%.0f bytes per row read" % ((new_memory - memory) / 20.0 / len(rows.rows)))
	memory = new_memory
uia = backends.get_backend("uia")
row = rows.rows[7]
x, y = (row.left + row.right) // 2, (row.top + row.bottom) // 2
for i in range(3):
	t0 = time.perf_counter()
	for _ in range(50):
		wrapper = uia.recorded_from_point(x, y)
		item = uia.item_from_point(wrapper, x, y)
	print("recorder: %.1f ms per loop" % ((time.perf_counter() - t0) * 1000 / 50), item)
	new_memory = process.memory_info().private
	print("memory +%.0f bytes per loop" % ((new_memory - memory) / 50.0))
	memory = new_memory
t0 = time.perf_counter()
for _ in range(50):
	wrapper = uia.from_point(x, y)
	wrapper.element_info.control_type, wrapper.rectangle()
print("from_point: %.1f ms" % ((time.perf_counter() - t0) * 1000 / 50))
try:
	player.click(tree, item=r"*\Many\Row 5", duration=0)
	print(application.event("clicked"))
	player.click(tree, item=r"*\Many\Row 250", duration=0)
	print(application.event("clicked"))
except Exception as e:
	print(repr(e))
if not QT5:
	try:
		print("server loaded", application.server_is_loaded())
		t0 = time.perf_counter()
		with qt_server.connection(application.process.pid) as server:
			pass
		print("connection: %.1f ms" % ((time.perf_counter() - t0) * 1000))
		for i in range(20):
			t0 = time.perf_counter()
			with qt_server.connection(application.process.pid) as server:
				server_tree = qt_trees._ServerTree(server, tree)
			print("%.1f" % ((time.perf_counter() - t0) * 1000), end=" ")
		print()
		from pywinauto.qt.qt6_element_info import Qt6ElementInfo
		roots = Qt6ElementInfo().children(process=application.process.pid)
		print("pywinauto:", [(r.class_name, r.name) for r in roots])
		player.click(tree, item=r"*\Many\Row 10", duration=0)
		print(application.event("clicked"))
		player.click(tree, item=r"*\Many\Row 200", duration=0)
		print(application.event("clicked"))
		roots = Qt6ElementInfo().children(process=application.process.pid)
		print("pywinauto:", [(r.class_name, r.name) for r in roots])
	except Exception:
		traceback.print_exc()
application.close()
