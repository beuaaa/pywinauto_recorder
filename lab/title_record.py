"""Records clicks on "Next" (N) and "Previous" (P): the title changes at each click. Then replays the script."""
import os
import subprocess
import sys
import time

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))


def start_application():
    application = subprocess.Popen([sys.executable, os.path.join(HERE, "title_app.py")])
    time.sleep(4)
    return application


def record(buttons):
    import win32api
    import win32con
    from pywinauto_recorder import player
    from pywinauto_recorder.recorder import Recorder
    player._print_progress = lambda symbol: None
    application = start_application()
    try:
        with player.UIPath("Page 1 - Application||Window"):
            points = {name[0]: player.find("*->" + name + "||Button").rectangle().mid_point() for name in ("Next", "Previous")}
        x, y = points["N"]
        win32api.SetCursorPos((x - 30, y - 100))
        recorder = Recorder()
        time.sleep(5)
        recorder.start_recording()
        for i, letter in enumerate(buttons):
            x, y = points[letter]
            dx = 8 * i
            for step in range(-3, 1):
                win32api.SetCursorPos((x + dx + step, y))
                time.sleep(0.3)
            time.sleep(3)
            win32api.mouse_event(win32con.MOUSEEVENTF_LEFTDOWN, 0, 0)
            time.sleep(0.05)
            win32api.mouse_event(win32con.MOUSEEVENTF_LEFTUP, 0, 0)
            time.sleep(2)
        name = recorder.stop_recording()
        recorder.quit()
        return str(name)
    finally:
        application.kill()


def replay(name):
    application = start_application()
    try:
        t0 = time.time()
        result = subprocess.run(
            [sys.executable, "-X", "utf8", name], stdout=subprocess.PIPE, stderr=subprocess.STDOUT, encoding="utf-8", timeout=100)
        lines = [line for line in result.stdout.splitlines() if "FailedSearch" in line or "Suggestion" in line]
        print("REPLAY: exit code %d in %.1f s" % (result.returncode, time.time() - t0))
        for line in lines:
            print("   ", line)
        import win32gui
        titles = []
        win32gui.EnumWindows(lambda hwnd, _: titles.append(win32gui.GetWindowText(hwnd)) or True, None)
        print("LAST TITLE:", [title for title in titles if title.startswith("Page ")])
    finally:
        application.kill()


if __name__ == "__main__":
    if sys.argv[1] == "record":
        name = record(sys.argv[2])
        print("SCRIPT")
        print(open(name, encoding="utf-8", errors="replace").read())
        print("END OF SCRIPT")
        with open(os.path.join(HERE, "recorded.txt"), "w") as file:
            file.write(name)
        sys.stdout.flush()
        os._exit(0)
    replay(open(os.path.join(HERE, "recorded.txt")).read() if sys.argv[1] == "replay" else sys.argv[1])
