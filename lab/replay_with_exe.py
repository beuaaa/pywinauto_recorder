"""Replays a script with the executable on the Qt test application: python lab/replay_with_exe.py <exe>"""
import json
import os
import queue
import subprocess
import sys
import tempfile
import threading
import time

SCRIPT = '''# encoding: utf-8
from pywinauto_recorder.player import *

with UIPath(u"Qt test application||Window"):
	click(u"Explorer->||Tree", item=r"*\\Scene", duration=0)
	click(u"Explorer->||Tree", item=r"*\\Scene\\Car\\Part list\\Wheel", duration=0)
	click(u"Explorer->||Tree", item=["*", "Many", "Row 250"], duration=0)
'''

app = subprocess.Popen([sys.executable, "tests/qt_app.py"], stdout=subprocess.PIPE, encoding="utf-8")
events = queue.Queue()
threading.Thread(target=lambda: [events.put(json.loads(line)) for line in app.stdout], daemon=True).start()
print(events.get(timeout=60), flush=True)
path = os.path.join(tempfile.mkdtemp(), "script.py")
with open(path, "w", encoding="utf-8") as f:
	f.write(SCRIPT)
start = time.time()
replay = subprocess.run([sys.argv[1], path, "--no_splash_screen"], stdin=subprocess.DEVNULL, timeout=300)
print("exit code", replay.returncode, "after %.1f s" % (time.time() - start), flush=True)
time.sleep(1)
clicked = []
while not events.empty():
	event = events.get()
	print(event, flush=True)
	if event["event"] == "clicked":
		clicked.append(event["path"])
app.kill()
assert replay.returncode == 0
assert clicked == [
	["Project", "Scene"], ["Project", "Scene", "Car", "Part list", "Wheel"], ["Project", "Many", "Row 250"]], clicked
print("OK")
