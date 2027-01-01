"""Runs measure.py on the test application, then on a busy one: python lab/run_measure.py"""
import json
import os
import subprocess
import sys

BUSY = """
import runpy, sys, time
from PySide6 import QtCore, QtWidgets
busy = float(sys.argv.pop(1))
original = QtWidgets.QApplication.exec
def busy_exec(*args):
	timer = QtCore.QTimer()
	def work():
		end = time.perf_counter() + busy
		while time.perf_counter() < end:
			pass
	timer.timeout.connect(work)
	QtCore.QTimer.singleShot(1500, lambda: timer.start(0) if busy else None)
	return original()
QtWidgets.QApplication.exec = busy_exec
sys.argv[0] = "tests/qt_app.py"
runpy.run_path("tests/qt_app.py", run_name="__main__")
"""
for busy in ("0", "0.016"):
	app = subprocess.Popen([sys.executable, "-c", BUSY, busy, "--expand-all"], stdout=subprocess.PIPE, encoding="utf-8")
	print("busy", busy, json.loads(app.stdout.readline()), flush=True)
	import time
	time.sleep(2)
	result = subprocess.run([sys.executable, "-X", "utf8", "lab/measure.py"], timeout=400, env=dict(os.environ, PYTHONIOENCODING="utf-8"))
	print("exit code", result.returncode, "application", app.poll(), flush=True)
	app.kill()
