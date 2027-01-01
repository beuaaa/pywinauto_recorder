"""The duration of the reading of a row with several functions of UI Automation, when the application is busy or not."""
import concurrent.futures
import os
import runpy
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
from pywinauto.windows.uia_defines import IUIA
from pywinauto_recorder import player, qt_trees
import tests_qt
original = subprocess.Popen


def popen(arguments, **options):
	return original([argument.replace("qt_app.py", "qt_app_busy.py") for argument in arguments], **options)


subprocess.Popen = popen
requests = {
	"name": ("Name",), "rect": ("BoundingRectangle",), "name+rect": ("Name", "BoundingRectangle"),
	"name+rect+state": ("Name", "BoundingRectangle", "ExpandCollapseExpandCollapseState"),
	"name+rect+row": ("Name", "BoundingRectangle", "GridItemRow")}
for work, period in ((0, 1000), (10, 16), (14, 16), (16, 0)):
	application = tests_qt._QtApplication("--expand-all", "--busy", str(work), str(period))
	tree = player.find(tests_qt.EXPLORER)
	displayed = qt_trees._DisplayedTree(tree.element_info)
	n = 40 if work == 16 else 200
	print("--- work %d ms every %d ms" % (work, period))
	t0 = time.perf_counter()
	for i in range(n):
		displayed._grid.GetItem(i, 0)
	print("GetItem alone: %.2f ms per row" % ((time.perf_counter() - t0) * 1000 / n))
	for name, properties in requests.items():
		request = qt_trees._cache_request(*properties)
		t0 = time.perf_counter()
		for i in range(n):
			displayed._grid.GetItem(i, 0).BuildUpdatedCache(request)
		duration = (time.perf_counter() - t0) * 1000 / n
		t0 = time.perf_counter()
		visible = tree.element_info.element.FindAllBuildCache(2, IUIA().true_condition, request).Length
		print("%-16s GetItem + BuildUpdatedCache: %.2f ms per row, FindAllBuildCache: %.2f ms per row" % (
			name, duration, (time.perf_counter() - t0) * 1000 / visible))
	request = qt_trees._cache_request("Name", "BoundingRectangle")
	for threads in (4, 16):
		with concurrent.futures.ThreadPoolExecutor(threads) as executor:
			def read(i):
				return displayed._grid.GetItem(i, 0).BuildUpdatedCache(request).CachedName
			try:
				t0 = time.perf_counter()
				names = list(executor.map(read, range(n)))
				print("%d threads: %.2f ms per row %s" % (threads, (time.perf_counter() - t0) * 1000 / n, names[:3]), flush=True)
			except Exception as e:
				print(repr(e))
	application.close()
