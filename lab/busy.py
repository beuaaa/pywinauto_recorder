"""The durations when the application is busy: its user interface thread works during a part of the time."""
import os
import subprocess
import sys
import time

here = os.path.dirname(os.path.abspath(__file__))
tests = os.path.join(os.path.dirname(here), "tests")
sys.path.insert(0, tests)
text = open(os.path.join(tests, "qt_app.py"), encoding="utf-8").read()
text = text.replace("""	window.show()
""", """	if "--busy" in sys.argv:
		import time
		work = float(sys.argv[sys.argv.index("--busy") + 1]) / 1000
		period = int(sys.argv[sys.argv.index("--busy") + 2])
		def busy():
			t = time.perf_counter()
			while time.perf_counter() - t < work:
				pass
			window.update()
		timer = QtCore.QTimer(window)
		timer.timeout.connect(busy)
		timer.start(period)
	window.show()
""")
open(os.path.join(tests, "qt_app_busy.py"), "w", encoding="utf-8").write(text)
from pywinauto_recorder import backends, player, qt_server, qt_trees
import tests_qt
source = tests_qt._QtApplication.__init__
original = subprocess.Popen


def popen(arguments, **options):
	return original([argument.replace("qt_app.py", "qt_app_busy.py") for argument in arguments], **options)


subprocess.Popen = popen
uia = backends.get_backend("uia")
for work, period in ((0, 1000), (5, 16), (10, 16), (14, 16), (30, 33), (16, 0)):
	application = tests_qt._QtApplication("--expand-all", "--busy", str(work), str(period))
	t0 = time.perf_counter()
	tree = player.find(tests_qt.EXPLORER)
	t_find = time.perf_counter() - t0
	displayed = qt_trees._DisplayedTree(tree.element_info)
	t0 = time.perf_counter()
	rows = displayed.rows()
	t_rows = time.perf_counter() - t0
	row = rows.rows[7]
	x, y = (row.left + row.right) // 2, (row.top + row.bottom) // 2
	uia.recorded_from_point(x, y)
	t0 = time.perf_counter()
	for _ in range(10):
		uia.item_from_point(uia.recorded_from_point(x, y), x, y)
	t_recorder = (time.perf_counter() - t0) / 10
	request = tree.element_info.element
	from pywinauto.windows.uia_defines import IUIA
	t0 = time.perf_counter()
	n = request.FindAllBuildCache(2, IUIA().true_condition, displayed._request).Length
	t_visible = time.perf_counter() - t0
	with qt_server.connection(application.process.pid) as server:
		t0 = time.perf_counter()
		for _ in range(100):
			server.request("Ping")
		t_request = (time.perf_counter() - t0) / 100
	player.PlayerSettings.mouse_move_duration = 0
	t0 = time.perf_counter()
	player.click(tree, item=r"*\Scene\Truck\Sensor", duration=0)
	t_click = time.perf_counter() - t0
	application.event("clicked")
	print("work %d ms every %d ms: find the tree %.2f s, %d rows %.2f s (%.2f ms per row), %d visible rows %.3f s, recorder %.3f s, request %.2f ms, click %.2f s" % (
		work, period, t_find, len(rows.rows), t_rows, t_rows * 1000 / len(rows.rows), n, t_visible, t_recorder, t_request * 1000, t_click), flush=True)
	application.close()
