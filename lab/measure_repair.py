"""Measures and tries RepairMode.suggest with real applications: python lab/measure_repair.py"""
import contextlib
import subprocess
import sys
import time

sys.stdout.reconfigure(encoding="utf-8")
from pywinauto_recorder import backends, core, player, repair
from pywinauto_recorder.player import FailedSearch, PlayerSettings, RepairMode, UIPath, find

player._print_progress = lambda symbol: None


def message(blocks, path, **options):
    """Prints the message of find, and the duration of the search of the correction."""
    durations = []
    path_suggestion = repair.path_suggestion

    def timed(*args):
        t0 = time.perf_counter()
        try:
            return path_suggestion(*args)
        except Exception as error:
            print("ERROR", repr(error))
            raise
        finally:
            durations.append(time.perf_counter() - t0)

    repair.path_suggestion = timed
    print("\n###", blocks, "|", path, options or "")
    try:
        with contextlib.ExitStack() as stack:
            for block in blocks:
                stack.enter_context(UIPath(block, backend=options.get("backend")))
            try:
                print("FOUND", core.get_wrapper_path(find(path, timeout=0.5)))
            except FailedSearch as error:
                print(error)
    finally:
        repair.path_suggestion = path_suggestion
    if durations:
        print("duration: %.2f s" % durations[0])


def tree(path):
    """Prints the elements of a window."""
    window = core.find_elements(path)[0]
    elements = backends.get_backend("uia").find_elements(parent=window, top_level_only=False)
    print(len(elements), "elements in", path)
    for element in elements[:70]:
        print("   ", core.get_element_info_path(element, window.element_info, backends.get_backend("uia")))


def notepad():
    print("\n================ Notepad")
    process = subprocess.Popen(["notepad.exe"])
    time.sleep(4)
    try:
        for menu_path in ("Files->Save", "File->Save as", "File->Blah", "Format->Fonts"):
            print("\n### menu_click", menu_path)
            try:
                with UIPath("Untitled - Notepad||Window"):
                    find().set_focus()
                    player.menu_click(menu_path, timeout=0.5)
            except FailedSearch as error:
                print(error)
            player.send_keys("{ESC}{ESC}")
            time.sleep(0.5)
        window = "Untitled - Notepad||Window"
        message([window], "*->Text editor||Document")
        message([window], "Text Editor||Edit")
        message([window], "Text editor||Document")
        message(["notes.txt - Notepad||Window"], "*->Text Editor||Edit")
        message(["notes.txt - Notepad||Window"], "*->Text editor||Document")
        message([window], "*->Files||MenuItem")
        message([window], "*->Fichier||MenuItem")
        message([window], "*->Settings||Button")
        message(["Solitaire||Window"], "*->New game||Button")
        message([window], "*->Text Editor||Edti")
        message([window], "||Edti")
        message([window], "*->Blah||Edti")
        message([window], "*->Application||Barre->File||MenuItem")
        message([window + "->Save as||Window"], "*->Save||Button")
        with UIPath(window):
            find().set_focus()
            player.send_keys("text")
            player.send_keys("{VK_CONTROL down}s{VK_CONTROL up}")
        time.sleep(3)
        window = core.get_wrapper_path(core.find_elements("RegEx: .* - Notepad$||Window")[0])
        message([window + "->Save as||Window"], "*->Save||Button")
        message([window + "->Save as||Window"], None)
        message([window, "Save as||Window"], "*->File name||ComboBox->File name:||Edit")
        message([window, "Save As||Window"], "File name:||Edit")
        message([window, "Save As||Window"], "*->Annuler||Button")
        message([window, "Save As||Window"], "*->File names:||Edit")
    finally:
        process.kill()
        subprocess.run(["taskkill", "/f", "/im", "notepad.exe"])


def paint():
    print("\n================ Paint")
    try:
        process = subprocess.Popen(["mspaint.exe"])
    except OSError as error:
        print("No Paint:", error)
        return
    time.sleep(6)
    try:
        window = "Untitled - Paint||Window"
        message([window], "*->Resize and skew||Button")
        message([window], "*->Line||Button")
        message([window], "*->Shapes||Group->Size||Button")
        message([window], "*->Using Line tool on Canvas||Group")
        message([window], "*->Brush||Button")
        message([window], "*->Size||Buton")
        message([window], "*->Shapes||Group->Crop||Buton")
        message([window], "*->Eraser tool||Button")
    finally:
        process.kill()


def many_widgets():
    print("\n================ Qt application")
    code = '''
import sys
from PySide6 import QtCore, QtWidgets
app = QtWidgets.QApplication([])
window = QtWidgets.QMainWindow()
window.setWindowTitle("Big application - file.xml")
page = QtWidgets.QWidget()
layout = QtWidgets.QGridLayout(page)
for group in range(int(sys.argv[1]) // 50):
    box = QtWidgets.QGroupBox("Group %d" % group)
    box_layout = QtWidgets.QGridLayout(box)
    for row in range(10):
        for column, widget in enumerate((
                QtWidgets.QLabel("Label %d" % row), QtWidgets.QLineEdit("value"), QtWidgets.QPushButton("Button %d %d" % (group, row)),
                QtWidgets.QCheckBox("Option %d" % row), QtWidgets.QComboBox())):
            box_layout.addWidget(widget, row, column)
    layout.addWidget(box, group // 3, group % 3)
area = QtWidgets.QScrollArea()
area.setWidget(page)
window.setCentralWidget(area)
window.show()
app.exec()
'''
    for n in (1000, 5000, 20000):
        process = subprocess.Popen([sys.executable, "-c", code, str(n)])
        try:
            deadline = time.time() + 60
            while not core.find_elements("Big application - file.xml||Window") and time.time() < deadline:
                time.sleep(0.5)
            time.sleep(3)
            window = core.find_elements("Big application - file.xml||Window")[0]
            uia = backends.get_backend("uia")
            for criteria in (dict(entry_type="Button"), dict(name="Button 1 2"), dict(), dict(visible=None)):
                t0 = time.perf_counter()
                elements = uia.find_elements(parent=window, top_level_only=False, **criteria)
                t1 = time.perf_counter()
                for element in elements:
                    element.name
                t2 = time.perf_counter()
                print(n, criteria, len(elements), "elements, search %.2f s, names %.2f s" % (t1 - t0, t2 - t1))
            window = "Big application - file.xml||Window"
            message([window], "*->Group 1||Group->Buton 1 2||Button")
            message([window], "*->Group 1||Group->Button 1 2||CheckBox")
            message([window], "*->Group 1||Group->BUTTON 1 2||CheckBox")
            message([window], "*->Something else||Slider")
            message([window], "*->Something else||Button")
            message([window], "*->Group 1||Group->||Spinner#[0,0]")
            message(["Big application - other.xml||Window"], "*->Option 3||CheckBox#[0,0]")
            message([window], "*->Button 9999 2||Button")
        finally:
            process.kill()


def explorer():
    print("\n================ Explorer")
    subprocess.Popen(["explorer.exe", "C:\\Windows"])
    time.sleep(6)
    for window in core.find_elements("RegEx: .*||Window"):
        print(core.get_wrapper_path(window))
    windows = core.find_elements("RegEx: Windows||Window")
    if windows:
        path = core.get_wrapper_path(windows[0])
        message([path], "*->System 32||ListItem")
        message([path], "*->Addresses||ToolBar")
        message([path], "*->Blah||Button")


def qt_app():
    print("\n================ tests/qt_app.py")
    process = subprocess.Popen([sys.executable, "tests/qt_app.py"])
    time.sleep(6)
    try:
        window = "Qt test application||Window"
        tree(window)
        message([window], "Explorer->||Tre")
        message([window], "Explorer->||List")
        message([window, "Explorer||Dock"], "||Tree")
        message([window, "Exploreur||Window"], "||Tree")
        message([window, "||Window"], "||Tree")
        message([window], "||Tree->Alph||TreeItem")
        message([window], "||Tree->Alpha||DataItem")
    finally:
        process.kill()


PlayerSettings.repair_mode = RepairMode.suggest
for function in (notepad, paint, many_widgets, qt_app):
    try:
        function()
    except Exception as error:
        import traceback
        traceback.print_exc()
    sys.stdout.flush()
