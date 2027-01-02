"""One scenario in its own process: python title_scenario.py <name>"""
import importlib.metadata
import os
import subprocess
import sys
import time

sys.stdout.reconfigure(encoding="utf-8")
from pywinauto_recorder import player
from pywinauto_recorder.player import PlayerSettings, UIPath, click, find

player._print_progress = lambda symbol: None
PlayerSettings.mouse_move_duration = 0
PlayerSettings.timeout = 4
REGEX = "RegEx: Page .* - Application||Window"


def page(n):
    return "Page %d - Application||Window" % n


def new_title():
    with UIPath(page(1)):
        click("*->Next||Button")
    time.sleep(0.5)
    with UIPath(page(2)):
        click("*->Next||Button")


def new_title_other_button():
    with UIPath(page(1)):
        click("*->Next||Button")
    time.sleep(0.5)
    with UIPath(page(2)):
        click("*->Previous||Button")


def regular_expression():
    with UIPath(REGEX):
        click("*->Next||Button")
    time.sleep(0.5)
    with UIPath(REGEX):
        click("*->Next||Button")


def old_title_same_block():
    with UIPath(page(1)):
        click("*->Next||Button")
        time.sleep(0.5)
        click("*->Next||Button")


def old_title_same_block_other_button():
    with UIPath(page(1)):
        click("*->Next||Button")
        time.sleep(0.5)
        click("*->Previous||Button")


def old_title_new_block():
    with UIPath(page(1)):
        click("*->Next||Button")
    time.sleep(0.5)
    with UIPath(page(1)):
        click("*->Next||Button")


def old_title_new_block_other_button():
    with UIPath(page(1)):
        click("*->Next||Button")
    time.sleep(0.5)
    with UIPath(page(1)):
        click("*->Previous||Button")


def old_title_new_block_without_cache():
    PlayerSettings.use_cache = False
    old_title_new_block()


def new_title_without_cache():
    PlayerSettings.use_cache = False
    new_title()


if __name__ == "__main__":
    name = sys.argv[1]
    application = subprocess.Popen([sys.executable, os.path.join(os.path.dirname(os.path.abspath(__file__)), "title_app.py")])
    try:
        time.sleep(4)
        t0 = time.time()
        try:
            globals()[name]()
            result = "OK"
        except player.FailedSearch as error:
            result = "FailedSearch\n      " + str(error).replace("\n", "\n      ")
        duration = time.time() - t0
        time.sleep(0.3)
        with UIPath(REGEX):
            title = find(timeout=5).element_info.name
        print("%-40s %.1f s, last title: %r, %s" % (name, duration, title, result), flush=True)
    finally:
        application.kill()
