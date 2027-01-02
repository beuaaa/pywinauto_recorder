"""Repeats the drag and drop of tests_qt.py, each time in a new application: python drag_repeat.py number duration"""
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


back_and_forth = player._move_back_and_forth


def patient_back_and_forth(x_source, y_source):
    """Moves over the destination until the source application has answered twice: it may start the drag after the first answer."""
    import win32gui
    window = win32gui.WindowFromPoint((int(x_source), int(y_source)))
    for _ in range(2):
        back_and_forth(x_source, y_source)
        time.sleep(0.1)
        t0 = time.time()
        try:
            win32gui.SendMessageTimeout(window, 0, 0, 0, 2, 10000)  # WM_NULL, SMTO_ABORTIFHUNG
        except Exception as error:
            player_log.append((time.time(), "NO ANSWER " + repr(error)))
        player_log.append((time.time(), "ANSWER after %.3f s" % (time.time() - t0)))


if os.environ.get("PATIENT"):
    player._move_back_and_forth = patient_back_and_forth


def one_drag_and_drop(duration):
    application = subprocess.Popen([sys.executable, os.path.join(HERE, "drag_app.py")], stdout=subprocess.PIPE, encoding="utf-8")
    events, log = queue.Queue(), []
    threading.Thread(target=lambda: [events.put(json.loads(line)) for line in application.stdout], daemon=True).start()

    def wait_for(name, timeout):
        deadline = time.time() + timeout
        while True:
            try:
                event = events.get(timeout=max(0.0, deadline - time.time()))
            except queue.Empty:
                return None
            if event["event"] == "log":
                log.append(event)
            elif event["event"] == name:
                return event

    try:
        wait_for("ready", 60)
        player_log.clear()
        player.drag_and_drop(OPTIONS, OPTIONS, item1=r"Alpha\Child of Alpha", item2="Gamma", duration=duration)
        inserted = wait_for("inserted", 3)
        wait_for("nothing", 0.2)
        return inserted, log, list(player_log)
    finally:
        application.kill()
        application.wait()
        player.find_cache_clear()


def main(number, duration):
    missed = 0
    for i in range(number):
        inserted, log, actions = one_drag_and_drop(duration)
        t0 = next(t for t, name in actions if name == "PRESS")
        ok = bool(inserted) and inserted["parent"] == "Gamma"
        start = next((event["t"] - t0 for event in log if event["what"] == "startDrag"), None)
        enter = next((event["t"] - t0 for event in log if event["what"] == "dragEnter"), None)
        release = next(t for t, name in actions if name == "RELEASE") - t0
        print("%3d %s release %.3f startDrag %s dragEnter %s" % (
            i, "OK    " if ok else "MISSED", release, start and "%.3f" % start, enter and "%.3f" % enter), flush=True)
        if not ok and not missed:
            lines = [(t - t0, "PLAYER " + name) for t, name in actions]
            lines += [(event["t"] - t0, "    app " + event["what"] + " " + str({
                key: value for key, value in event.items() if key not in ("event", "what", "t")})) for event in log]
            for t, text in sorted(lines):
                print("      %7.3f %s" % (t, text))
            print("      inserted:", inserted, flush=True)
        missed += not ok
    print("MISSED: %d of %d, PATIENT=%s SLOW_PRESS=%s SLOW_START=%s" % (
        missed, number, os.environ.get("PATIENT"), os.environ.get("SLOW_PRESS"), os.environ.get("SLOW_START")))


main(int(sys.argv[1]), float(sys.argv[2]))
