"""
Repeats a drag and drop, each time in a new application: python drag_repeat.py number tree|target [click]
With target, the drop is in another application. With click, a click on another item follows a drop that is missed.
"""
import json
import os
import queue
import subprocess
import sys
import threading
import time

sys.stdout.reconfigure(encoding="utf-8")
from pywinauto_recorder import player

HERE = os.path.dirname(os.path.abspath(__file__))
OPTIONS = "Qt test application||Window->||Tree"
player._print_progress = lambda symbol: None
player_log = []
mouse_event = player.win32api_mouse_event


def logged_mouse_event(event, x, y, *args):
    names = {player.MOUSEEVENTF_LEFTDOWN: "PRESS", player.MOUSEEVENTF_LEFTUP: "RELEASE"}
    player_log.append((time.time(), names.get(event, "MOVE")))
    return mouse_event(event, x, y, *args)


player.win32api_mouse_event = logged_mouse_event


class Application:
    def __init__(self, script):
        self.process = subprocess.Popen([sys.executable, os.path.join(HERE, script)], stdout=subprocess.PIPE, encoding="utf-8")
        self.events, self.log = queue.Queue(), []
        threading.Thread(target=lambda: [self.events.put(json.loads(line)) for line in self.process.stdout], daemon=True).start()
        self.wait_for("ready", 60)

    def wait_for(self, name, timeout):
        deadline = time.time() + timeout
        while True:
            try:
                event = self.events.get(timeout=max(0.0, deadline - time.time()))
            except queue.Empty:
                return None
            if event["event"] == "log":
                self.log.append(event)
            elif event["event"] == name:
                return event

    def close(self):
        self.process.kill()
        self.process.wait()


def one_drag_and_drop(destination, click):
    applications = [Application("drag_app.py")] + ([Application("drag_target.py")] if destination == "target" else [])
    try:
        player_log.clear()
        if destination == "target":
            player.drag_and_drop(OPTIONS, "Drag target||Window->*->Target||Button", item1=r"Alpha\Child of Alpha")
            ok = applications[1].wait_for("dropped", 4) is not None
        else:
            player.drag_and_drop(OPTIONS, OPTIONS, item1=r"Alpha\Child of Alpha", item2="Gamma")
            inserted = applications[0].wait_for("inserted", 4)
            ok = bool(inserted) and inserted["parent"] == "Gamma"
        late = None
        if click and not ok:
            player.click(OPTIONS, item="Beta")
            late = applications[0].wait_for("inserted", 2)
        for application in applications:
            application.wait_for("nothing", 0.1)
        return ok, late, sum((application.log for application in applications), []), list(player_log)
    finally:
        for application in applications:
            application.close()
        player.find_cache_clear()


def main(number, destination, click=""):
    missed, releases, lates = 0, [], []
    for i in range(number):
        ok, late, log, actions = one_drag_and_drop(destination, click)
        t0 = next(t for t, name in actions if name == "PRESS")
        releases.append(next(t for t, name in actions if name == "RELEASE") - t0)
        if not ok and not missed and not click:
            lines = [(t - t0, "PLAYER " + name) for t, name in actions]
            lines += [(event["t"] - t0, "    app " + event["what"]) for event in log]
            print("   first missed drop:")
            for t, text in sorted(lines):
                print("      %7.3f %s" % (t, text))
        missed += not ok
        if late:
            lates.append(late["parent"])
    slow = " ".join("%s=%s" % (name, os.environ[name]) for name in sorted(os.environ) if name.startswith("SLOW_") and os.environ[name])
    print("MISSED %d of %d | %s %s | release after %.2f to %.2f s%s" % (
        missed, number, destination, slow or "fast", min(releases), max(releases),
        " | drops done by the next click: %s" % lates if click else ""), flush=True)


main(int(sys.argv[1]), *sys.argv[2:])
