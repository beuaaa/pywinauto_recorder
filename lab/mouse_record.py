"""Records actions of each mouse button with the real Recorder, then replays the script in a new application."""
import os
import subprocess
import sys
import time

from windows_mouse import move_to

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))


def start_application(log):
    if os.path.exists(log):
        os.remove(log)
    application = subprocess.Popen([sys.executable, os.path.join(HERE, "mouse_app.py"), log])
    time.sleep(4)
    return application


def actions(log):
    return open(log, encoding="utf-8").read().split("\n")[:-1]


def record():
    import win32api
    import win32con as c
    from pywinauto_recorder import player
    from pywinauto_recorder.recorder import Recorder
    player._print_progress = lambda symbol: None
    down_up = {
        "left": (c.MOUSEEVENTF_LEFTDOWN, c.MOUSEEVENTF_LEFTUP, 0), "middle": (c.MOUSEEVENTF_MIDDLEDOWN, c.MOUSEEVENTF_MIDDLEUP, 0),
        "right": (c.MOUSEEVENTF_RIGHTDOWN, c.MOUSEEVENTF_RIGHTUP, 0), "back": (0x80, 0x100, 1)}
    log = os.path.join(HERE, "actions_recorded.txt")
    application = start_application(log)
    try:
        with player.UIPath("Mouse||Window"):
            points = {name: player.find("*->" + name + "||Button").rectangle().mid_point() for name in ("Source", "Target")}
        move_to((points["Source"][0] - 30, points["Source"][1] + 200))
        recorder = Recorder()
        time.sleep(5)
        recorder.start_recording()

        def go(name, pause=3):
            x, y = points[name]
            for step in range(-3, 1):
                move_to((x + 2 * step, y))
                time.sleep(0.2)
            time.sleep(pause)

        def press(button):
            win32api.mouse_event(down_up[button][0], 0, 0, down_up[button][2])
            time.sleep(0.05)

        def release(button):
            win32api.mouse_event(down_up[button][1], 0, 0, down_up[button][2])
            time.sleep(0.05)

        def click(button, name, count=1):
            go(name)
            for _ in range(count):
                press(button)
                release(button)
            time.sleep(1.5)

        def drag(button):
            go("Source")
            press(button)
            (x0, y0), (x1, y1) = points["Source"], points["Target"]
            for step in range(1, 21):
                move_to((x0 + (x1 - x0) * step // 20, y0))
                time.sleep(0.05)
            time.sleep(2)
            release(button)
            time.sleep(1.5)

        click("middle", "Source")
        click("right", "Target", 2)
        click("middle", "Target", 2)
        click("right", "Source")
        click("left", "Target", 2)
        drag("right")
        drag("middle")
        drag("left")
        if "back" in sys.argv:
            click("back", "Source")
        name = str(recorder.stop_recording())
        recorder.quit()
        print("SCRIPT")
        print(open(name, encoding="utf-8", errors="replace").read().split("import *")[1].strip())
        print("END OF SCRIPT")
        with open(os.path.join(HERE, "recorded.txt"), "w") as file:
            file.write(name)
    finally:
        application.kill()
    sys.stdout.flush()
    os._exit(0)


def replay():
    name = open(os.path.join(HERE, "recorded.txt")).read()
    log = os.path.join(HERE, "actions_replayed.txt")
    application = start_application(log)
    try:
        result = subprocess.run(
            [sys.executable, "-X", "utf8", name], stdout=subprocess.PIPE, stderr=subprocess.STDOUT, encoding="utf-8", timeout=100)
        time.sleep(0.5)
        recorded, replayed = actions(os.path.join(HERE, "actions_recorded.txt")), actions(log)
        recorded = [action for action in recorded if not action.startswith("Back")]
        print("ACTIONS RECORDED:", recorded)
        print("ACTIONS REPLAYED:", replayed)
        for line in result.stdout.splitlines():
            if "Error" in line:
                print("   ", line[:200])
        print("REPLAY: %s (exit code %d)" % ("SAME ACTIONS" if replayed == recorded else "DIFFERENT ACTIONS", result.returncode))
    finally:
        application.kill()


if __name__ == "__main__":
    if sys.argv[1] == "record":
        record()
    replay()
