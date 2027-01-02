"""
Records clicks in the windows of windows_app.py with the real Recorder, then replays the script in a new application:
python windows_record.py record E:OK W:OK, then python windows_record.py replay
"""
import os
import subprocess
import sys
import time

from windows_mouse import move_to, description

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
TITLES = {"E": "Error", "W": "Warning"}


def start_application(log):
    if os.path.exists(log):
        os.remove(log)
    application = subprocess.Popen([sys.executable, os.path.join(HERE, "windows_app.py"), log])
    time.sleep(4)
    return application


def clicks(log):
    return open(log, encoding="utf-8").read().split("\n")[:-1]


def record(targets):
    import win32api
    import win32con
    from pywinauto_recorder import player
    from pywinauto_recorder.recorder import Recorder
    player._print_progress = lambda symbol: None
    log = os.path.join(HERE, "clicks_recorded.txt")
    application = start_application(log)
    try:
        points = []
        for target in targets:
            window, name = target.split(":")
            with player.UIPath(TITLES[window] + "||Window"):
                points.append(player.find("*->" + name + "||Button").rectangle().mid_point())
        move_to((points[0][0] - 30, points[0][1] + 200))
        recorder = Recorder()
        time.sleep(5)
        recorder.start_recording()
        for i, (x, y) in enumerate(points):
            for step in range(-3, 1):
                move_to((x + 6 * i + step, y))
                time.sleep(0.3)
            time.sleep(3)
            print("MOUSE:", description(recorder))
            win32api.mouse_event(win32con.MOUSEEVENTF_LEFTDOWN, 0, 0)
            time.sleep(0.05)
            win32api.mouse_event(win32con.MOUSEEVENTF_LEFTUP, 0, 0)
            time.sleep(2)
        name = str(recorder.stop_recording())
        recorder.quit()
        print("SCRIPT")
        print(open(name, encoding="utf-8", errors="replace").read().split("import *")[1].strip())
        print("END OF SCRIPT")
        print("CLICKS OF THE RECORDING:", clicks(log))
        with open(os.path.join(HERE, "recorded.txt"), "w") as file:
            file.write(name)
    finally:
        application.kill()
    sys.stdout.flush()
    os._exit(0)


def replay():
    name = open(os.path.join(HERE, "recorded.txt")).read()
    log = os.path.join(HERE, "clicks_replayed.txt")
    application = start_application(log)
    try:
        result = subprocess.run(
            [sys.executable, "-X", "utf8", name], stdout=subprocess.PIPE, stderr=subprocess.STDOUT, encoding="utf-8", timeout=100)
        time.sleep(0.5)
        recorded, replayed = clicks(os.path.join(HERE, "clicks_recorded.txt")), clicks(log)
        print("CLICKS OF THE REPLAY:   ", replayed)
        for line in result.stdout.splitlines():
            if "FailedSearch:" in line:
                print("   ", line)
        print("REPLAY: %s (exit code %d)" % ("SAME CLICKS" if replayed == recorded else "DIFFERENT CLICKS", result.returncode))
    finally:
        application.kill()


if __name__ == "__main__":
    if sys.argv[1] == "record":
        record(sys.argv[2:])
    replay()
