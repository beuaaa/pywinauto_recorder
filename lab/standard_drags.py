"""Drags and drops in standard applications of Windows: the time of the release, and the result."""
import os
import shutil
import subprocess
import sys
import time

sys.stdout.reconfigure(encoding="utf-8")
import win32gui
from PIL import ImageChops, ImageGrab
from pywinauto_recorder import player
from pywinauto_recorder.player import UIPath

player._print_progress = lambda symbol: None
times = []
mouse_event = player.win32api_mouse_event


def logged_mouse_event(event, x, y, *args):
    if event in (player.MOUSEEVENTF_LEFTDOWN, player.MOUSEEVENTF_LEFTUP, player.MOUSEEVENTF_RIGHTDOWN, player.MOUSEEVENTF_RIGHTUP):
        times.append(time.time())
    return mouse_event(event, x, y, *args)


player.win32api_mouse_event = logged_mouse_event


def drag(start, end, function=player.drag_and_drop, **kwargs):
    times.clear()
    function(start, end, duration=0.5, **kwargs)
    return "released after %.2f s" % (times[-1] - times[0])


def wait_window(text, class_name=None, timeout=30):
    deadline = time.time() + timeout
    while time.time() < deadline:
        found = []
        win32gui.EnumWindows(lambda hwnd, _: found.append(hwnd) if win32gui.IsWindowVisible(hwnd) and text in win32gui.GetWindowText(hwnd)
                             and (class_name is None or win32gui.GetClassName(hwnd) == class_name) else None, None)
        if found:
            time.sleep(2)
            return found[0]
        time.sleep(0.2)
    raise SystemExit("no window " + text)


def place(hwnd, x, y, width, height):
    win32gui.ShowWindow(hwnd, 1)
    win32gui.MoveWindow(hwnd, x, y, width, height, True)
    try:
        win32gui.SetForegroundWindow(hwnd)
    except Exception as error:
        print("   (not in the foreground: %s)" % error)
    time.sleep(1)


def paint():
    process = subprocess.Popen(["mspaint.exe"])
    hwnd = wait_window("Paint")
    place(hwnd, 0, 0, 900, 650)
    for button, function in (("left", player.drag_and_drop), ("right", player.right_drag_and_drop)):
        box = (150, 250, 600, 500)
        before = ImageGrab.grab(box)
        y = 300 if button == "left" else 400
        result = drag((200, y), (500, y + 50), function)
        time.sleep(0.5)
        player.move((700, 560), duration=0)
        time.sleep(0.5)
        after = ImageGrab.grab(box)
        difference = ImageChops.difference(before.convert("L"), after.convert("L"))
        print("Paint, %s button: %s, changed box %s, changed pixels %d" % (
            button, result, difference.getbbox(), sum(1 for value in difference.getdata() if value)))
    subprocess.run(["taskkill", "/f", "/im", "mspaint.exe"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


def move_a_window():
    subprocess.Popen(["notepad.exe"])
    hwnd = wait_window("Notepad")
    place(hwnd, 100, 100, 500, 300)
    before = win32gui.GetWindowRect(hwnd)
    result = drag((350, 115), (450, 215))
    time.sleep(0.5)
    after = win32gui.GetWindowRect(hwnd)
    print("Window moved by its title bar: %s, moved by %s" % (result, (after[0] - before[0], after[1] - before[1])))
    subprocess.run(["taskkill", "/f", "/im", "notepad.exe"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


def explorer():
    folder = r"C:\scenario_files"
    shutil.rmtree(folder, ignore_errors=True)
    os.makedirs(folder + r"\destination")
    for name in ("first.txt", "second.txt"):
        open(folder + "\\" + name, "w").write("x")
    subprocess.Popen(["explorer.exe", folder])
    hwnd = wait_window("scenario_files", "CabinetWClass")
    place(hwnd, 0, 0, 900, 600)
    with UIPath("RegEx: .*scenario_files.*||Window"):
        for name in ("first", "second"):
            try:
                times.clear()
                player.drag_and_drop("*->RegEx: %s||ListItem" % name, "*->destination||ListItem", duration=0.5)
                result = "released after %.2f s" % (times[-1] - times[0])
            except Exception as error:
                result = repr(error)[:300]
            time.sleep(1.5)
            print("Explorer, %s: %s, moved: %s" % (name, result, os.path.exists(r"%s\destination\%s.txt" % (folder, name))))


for scenario in (paint, move_a_window, explorer):
    try:
        scenario()
    except BaseException as error:
        print("%s: %r" % (scenario.__name__, error))
    sys.stdout.flush()
