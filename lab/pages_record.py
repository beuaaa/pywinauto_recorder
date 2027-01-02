"""
Records clicks in the window of pages_app.py with the real Recorder, then replays the script in a new application:
python pages_record.py record NPN jump|gap|move, then python pages_record.py replay
"""
import os
import subprocess
import sys
import time

from windows_mouse import move_to, description

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
NAMES = {"N": "Next", "P": "Previous"}


def start_application(log):
    if os.path.exists(log):
        os.remove(log)
    application = subprocess.Popen([sys.executable, os.path.join(HERE, "pages_app.py"), log])
    time.sleep(4)
    return application


def clicks(log):
    return open(log, encoding="utf-8").read().split("\n")[:-1]


def record(buttons, way):
    import win32api
    import win32con
    from pywinauto_recorder import player
    from pywinauto_recorder.recorder import Recorder
    player._print_progress = lambda symbol: None
    log = os.path.join(HERE, "clicks_recorded.txt")
    application = start_application(log)
    try:
        with player.UIPath("Page 1 - Application||Window"):
            rectangles = {letter: player.find("*->" + NAMES[letter] + "||Button").rectangle() for letter in NAMES}
        points = {letter: rectangles[letter].mid_point() for letter in NAMES}
        gap = ((rectangles["P"].right + rectangles["N"].left) // 2, points["N"][1])
        x, y = points[buttons[0]]
        move_to((x - 30, y - 100))
        recorder = Recorder()
        time.sleep(5)
        recorder.start_recording()
        for i, letter in enumerate(buttons):
            x, y = points[letter][0] + 4 * i, points[letter][1]
            if i and letter != buttons[i - 1]:
                if way == "gap":  # the mouse stays one second between the two buttons
                    move_to(gap)
                    time.sleep(1)
                elif way == "move":  # an ordinary move, in 0.4 s
                    x0, y0 = win32api.GetCursorPos()
                    for step in range(1, 21):
                        move_to((x0 + (x - x0) * step // 20, y0 + (y - y0) * step // 20))
                        time.sleep(0.02)
            for step in range(-3, 1):
                move_to((x + step, y))
                time.sleep(0.3)
            time.sleep(3)
            last = recorder.last_element_event
            print("BEFORE THE CLICK ON %s: the last element found is %s" % (NAMES[letter], last and last.path))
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
        record(sys.argv[2], sys.argv[3])
    replay()
