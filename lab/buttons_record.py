"""Records clicks of the other mouse buttons on a window of windows_app.py, then replays the script."""
import os
import subprocess
import sys
import time

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
sys.argv = sys.argv[:2]
from windows_record import start_application
from windows_mouse import move_to, description


def record(action):
    import win32api
    import win32con as c
    from pywinauto_recorder import player
    from pywinauto_recorder.recorder import Recorder
    player._print_progress = lambda symbol: None
    application = start_application(os.path.join(HERE, "clicks_buttons.txt"))
    buttons = {"middle": (c.MOUSEEVENTF_MIDDLEDOWN, c.MOUSEEVENTF_MIDDLEUP), "right": (c.MOUSEEVENTF_RIGHTDOWN, c.MOUSEEVENTF_RIGHTUP)}
    try:
        with player.UIPath("Error||Window"):
            x, y = player.find("*->OK||Button").rectangle().mid_point()
            x2, y2 = player.find("*->Details||Button").rectangle().mid_point()
        move_to((x - 30, y + 200))
        recorder = Recorder()
        time.sleep(5)
        recorder.start_recording()
        for step in range(-3, 1):
            move_to((x + step, y))
            time.sleep(0.3)
        time.sleep(3)
        down, up = buttons[action.split("_")[0]]
        for _ in range(2 if action.endswith("double") else 1):
            win32api.mouse_event(down, 0, 0)
            time.sleep(0.05)
            if action.endswith("drag"):
                for step in range(1, 11):
                    move_to((x + (x2 - x) * step // 10, y))
                    time.sleep(0.1)
                time.sleep(2)
            win32api.mouse_event(up, 0, 0)
            time.sleep(0.05)
        time.sleep(2)
        print("MOUSE:", description(recorder))
        name = str(recorder.stop_recording())
        recorder.quit()
        print("SCRIPT")
        print(open(name, encoding="utf-8", errors="replace").read().split("import *")[1].strip())
        sys.stdout.flush()
        result = subprocess.run(
            [sys.executable, "-X", "utf8", name], stdout=subprocess.PIPE, stderr=subprocess.STDOUT, encoding="utf-8", timeout=100)
        print("REPLAY: exit code %d, %s" % (result.returncode, result.stdout.strip().splitlines()[-1][:200] if result.stdout.strip() else ""))
    finally:
        application.kill()
    sys.stdout.flush()
    os._exit(0)


if __name__ == "__main__":
    record(sys.argv[1])
