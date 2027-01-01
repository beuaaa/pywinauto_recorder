# -*- coding: utf-8 -*-
"""
Tests that need no application under test (they run in CI on Windows runners).

They check that Pywinauto Recorder calls pywinauto 1.0 with keywords it accepts:
pytest.ini turns pywinauto's "[pywinauto>=0.7.0] Keyword is renamed" warnings into
errors, so any old keyword (title, title_re, process, visible_only...) fails here.
"""

import ctypes
from ctypes import wintypes
import os
import pytest
import pywinauto
from pywinauto import findwindows
from pywinauto_recorder import backends, core
from pywinauto_recorder.player import _translate_pywinauto_kwargs, connect_application, find_main_windows, UIPath, find, \
	FailedSearch, PlayerSettings, RepairMode

UNLIKELY_NAME = "Pywinauto Recorder CI - no such window 9f3c2a"
TEST_WINDOW_NAME = "Pywinauto Recorder CI - win32 window 5d1e"
FIRST_MAIN_WINDOW_NAME = "Pywinauto Recorder CI - first main window 7b2c"
SECOND_MAIN_WINDOW_NAME = "Pywinauto Recorder CI - second main window 7b2c"


def test_pywinauto_1_0_is_installed():
	assert int(pywinauto.__version__.split(".")[0]) >= 1


@pytest.mark.parametrize("old, new", [
	({'title': 'Calculator'}, {'name': 'Calculator'}),
	({'title_re': 'Calc.*'}, {'name_re': 'Calc.*'}),
	({'process': 1234}, {'pid': 1234}),
	({'visible_only': True}, {'visible': True}),
	({'visible_only': False}, {}),
	({'enabled_only': True}, {'enabled': True}),
	({'enabled_only': False}, {}),
	({'handle': 42, 'timeout': 5}, {'handle': 42, 'timeout': 5}),
	({'name': 'Calculator', 'path': 'calc.exe'}, {'name': 'Calculator', 'path': 'calc.exe'}),
])
def test_translate_pywinauto_kwargs(old, new):
	assert _translate_pywinauto_kwargs(old) == new


@pytest.mark.parametrize("kwargs", [
	{'title': 'a', 'name': 'b'},
	{'name': 'b', 'title': 'a'},
	{'process': 1, 'pid': 2},
	{'visible_only': True, 'visible': True},
])
def test_translate_pywinauto_kwargs_conflict(kwargs):
	with pytest.raises(ValueError):
		_translate_pywinauto_kwargs(kwargs)


def test_find_window_candidates_exact_and_regex():
	assert core.find_window_candidates(UNLIKELY_NAME + "||Window") == []
	assert core.find_window_candidates("RegEx: " + UNLIKELY_NAME + ".*||Window") == []
	assert isinstance(core.find_window_candidates("*"), list)


def test_find_main_windows():
	assert isinstance(find_main_windows(), list)


@pytest.fixture
def two_main_windows():
	"""
	Creates two top level windows, like the main windows of an application, in a thread that processes their
	messages, and destroys them at the end of the test. The second window is created last: it is in front of the first
	one.

	:return: The handles of the two windows
	"""
	import threading
	import win32api
	import win32con
	import win32gui
	windows = []
	thread_ids = []
	created = threading.Event()

	def create_the_windows_and_process_their_messages():
		thread_ids.append(win32api.GetCurrentThreadId())
		try:
			for name, position in ((FIRST_MAIN_WINDOW_NAME, 100), (SECOND_MAIN_WINDOW_NAME, 150)):
				windows.append(win32gui.CreateWindowEx(
					0, "STATIC", name, win32con.WS_OVERLAPPEDWINDOW | win32con.WS_VISIBLE, position, position, 300,
					200, 0, 0, 0, None))
		finally:
			created.set()
		win32gui.PumpMessages()
		for window in windows:
			win32gui.DestroyWindow(window)

	thread = threading.Thread(target=create_the_windows_and_process_their_messages, daemon=True)
	thread.start()
	assert created.wait(10) and len(windows) == 2
	try:
		yield windows
	finally:
		win32api.PostThreadMessage(thread_ids[0], win32con.WM_QUIT, 0, 0)
		thread.join(10)


def test_connect_application_keeps_the_main_window_given_by_the_keywords(two_main_windows):
	"""
	Tests connect_application with an application that has two main windows: the main window of the application
	returned is the window given by the keywords, a name or a handle, even when the other one is in front of it.
	With only the process, it is one of the windows of the application.
	"""
	import win32process
	first, second = two_main_windows
	assert connect_application(title=FIRST_MAIN_WINDOW_NAME).native_window_handle == first
	assert connect_application(name=SECOND_MAIN_WINDOW_NAME, timeout=5).native_window_handle == second
	assert connect_application(handle=first).native_window_handle == first
	top_window = connect_application(pid=os.getpid()).native_window_handle
	assert win32process.GetWindowThreadProcessId(top_window)[1] == os.getpid()


def test_find_elements_not_found():
	assert core.find_elements(UNLIKELY_NAME + "||Window->Nothing||Button") == []


def test_find_elements_keywords_accepted():
	# Same keyword combinations as the backend uia (backends.UIABackend.find_elements), used by core.find_elements()
	findwindows.find_elements(
		name=UNLIKELY_NAME, control_type="Window", backend="uia", visible=True, parent=None, top_level_only=True)
	findwindows.find_elements(
		name_re=UNLIKELY_NAME, control_type="Window", backend="uia", visible=True, parent=None, top_level_only=True)


@pytest.mark.parametrize("backend_name", backends.backend_names())
def test_the_searches_of_the_backends_use_the_keywords_of_pywinauto_1_0(backend_name):
	"""
	Tests that the searches of the backends call pywinauto 1.0 with keywords it accepts: pywinauto raises an error for
	an unknown keyword, and pytest.ini turns the "Keyword is renamed" warnings into errors.
	"""
	backend = backends.get_backend(backend_name)
	assert backend.find_windows(name=UNLIKELY_NAME) == []
	assert backend.find_windows(name_re=UNLIKELY_NAME + ".*", entry_type="Window") == []
	assert isinstance(backend.find_windows(), list)
	assert backend.find_elements(name=UNLIKELY_NAME, entry_type="Button") == []
	assert backend.find_elements(name_re=UNLIKELY_NAME + ".*") == []


def test_the_backend_win32_with_the_windows_of_the_session():
	"""
	Tests the backend win32 with the real windows: its wrappers, the entry of a window, the parent of a top level
	window (the desktop, not its owner), and the search of the descendants of a window.
	"""
	backend = backends.get_backend("win32")
	windows = backend.find_windows()
	if not windows:
		pytest.skip("No top level window in this session")
	window = windows[0]
	assert backends.backend_of(window) is backend
	assert backends.backend_of(window.element_info) is backend
	assert isinstance(window.element_info, backends.Win32ElementInfo)
	assert backend.exists(window.element_info)
	assert window.top_level_parent() == window
	assert isinstance(backend.entry_name(window.element_info), str)
	assert isinstance(backend.entry_type(window.element_info), str)
	assert isinstance(core.get_wrapper_path(window), str)
	assert backend.find_windows(handle=window.handle) == [window]
	assert backend.find_elements(name=UNLIKELY_NAME, parent=window, top_level_only=False) == []
	wrapper = backend.from_point(1, 1)
	if wrapper is not None:
		assert backends.backend_of(wrapper) is backend
		assert isinstance(core.get_wrapper_path(wrapper), str)


@pytest.fixture
def win32_test_window():
	"""
	Creates a window of win32 with a button, for the tests of the backend win32 with real windows, and destroys them at
	the end of the test.

	:return: The handles of the window and of the button
	"""
	import win32con
	import win32gui
	window = win32gui.CreateWindowEx(
		0, "STATIC", TEST_WINDOW_NAME, win32con.WS_OVERLAPPEDWINDOW | win32con.WS_VISIBLE, 100, 100, 300, 200, 0, 0, 0,
		None)
	try:
		button = win32gui.CreateWindowEx(
			0, "BUTTON", "OK", win32con.WS_CHILD | win32con.WS_VISIBLE | win32con.BS_PUSHBUTTON, 10, 10, 150, 30, window,
			0, 0, None)
		yield window, button
	finally:
		win32gui.DestroyWindow(window)  # and its button


def test_the_paths_of_win32_find_the_windows_again(win32_test_window):
	"""
	Tests the backend win32 of the Player with real windows: the paths of a window and of its button, given by
	get_wrapper_path, find them again with core.find_elements and in a UIPath block of the backend win32.
	"""
	window, button = win32_test_window
	win32 = backends.get_backend("win32")
	window_path = core.get_wrapper_path(win32.wrap(backends.Win32ElementInfo(window)))
	button_path = core.get_wrapper_path(win32.wrap(backends.Win32ElementInfo(button)))
	assert window_path == "win32::" + TEST_WINDOW_NAME + "||Static"
	assert button_path == window_path + "->OK||Button"
	assert [wrapper.handle for wrapper in core.find_elements(window_path)] == [window]
	assert [wrapper.handle for wrapper in core.find_elements(button_path)] == [button]
	assert [wrapper.handle for wrapper in core.find_elements("win32::RegEx: " + TEST_WINDOW_NAME + "||Static->*")] == \
		[button]
	with UIPath(TEST_WINDOW_NAME + "||Static", backend="win32"):
		assert find("OK||Button", timeout=5).handle == button
		assert find("OK||Button", timeout=5).handle == button


class _TVITEMEXW(ctypes.Structure):
	"""TVITEMEXW of Windows: an item to insert in a tree view (the largest member of TVINSERTSTRUCTW)."""
	_fields_ = [
		("mask", wintypes.UINT), ("hItem", ctypes.c_void_p), ("state", wintypes.UINT), ("stateMask", wintypes.UINT),
		("pszText", wintypes.LPWSTR), ("cchTextMax", ctypes.c_int), ("iImage", ctypes.c_int),
		("iSelectedImage", ctypes.c_int), ("cChildren", ctypes.c_int), ("lParam", wintypes.LPARAM),
		("iIntegral", ctypes.c_int), ("uStateEx", wintypes.UINT), ("hwnd", wintypes.HWND),
		("iExpandedImage", ctypes.c_int), ("iReserved", ctypes.c_int)]


class _TVINSERTSTRUCTW(ctypes.Structure):
	"""TVINSERTSTRUCTW of Windows: the message TVM_INSERTITEMW inserts this item under hParent."""
	_fields_ = [("hParent", ctypes.c_void_p), ("hInsertAfter", ctypes.c_void_p), ("item", _TVITEMEXW)]


class _INITCOMMONCONTROLSEX(ctypes.Structure):
	_fields_ = [("dwSize", wintypes.DWORD), ("dwICC", wintypes.DWORD)]


def _create_tree_view(parent, items):
	"""
	Creates a tree view of win32 (SysTreeView32) in a window of this process, with items.

	:param parent: The handle of the window
	:param items: The items: a list of (text, children), where children is a list of items too
	:return: The handle of the tree view
	"""
	import win32con
	import win32gui
	icc = _INITCOMMONCONTROLSEX(ctypes.sizeof(_INITCOMMONCONTROLSEX), 0x0002)  # ICC_TREEVIEW_CLASSES
	ctypes.WinDLL("comctl32").InitCommonControlsEx(ctypes.byref(icc))
	tree = win32gui.CreateWindowEx(
		0, "SysTreeView32", "", win32con.WS_CHILD | win32con.WS_VISIBLE | 0x0007, 10, 50, 270, 100, parent, 0, 0, None)
	send_message = ctypes.WinDLL("user32").SendMessageW  # a library object of its own: argtypes of its own
	send_message.argtypes = (wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM)
	send_message.restype = ctypes.c_void_p
	tvi_last = -0xFFFE & ((1 << (8 * ctypes.sizeof(ctypes.c_void_p))) - 1)

	def insert(items, parent_item):
		for text, children in items:
			insert_struct = _TVINSERTSTRUCTW(hParent=parent_item, hInsertAfter=tvi_last)
			insert_struct.item.mask = 0x0001 | 0x0040  # TVIF_TEXT | TVIF_CHILDREN
			insert_struct.item.pszText = text
			insert_struct.item.cChildren = 1 if children else 0
			item = send_message(tree, 0x1100 + 50, 0, ctypes.addressof(insert_struct))  # TVM_INSERTITEMW
			assert item, "the item '" + text + "' is not inserted"
			insert(children, item)

	insert(items, None)  # under the root of the tree view (hParent NULL)
	return tree


def test_the_items_of_a_tree_view_of_win32(win32_test_window):
	"""
	Tests item= with a real tree view of win32 and pywinauto 1.0: the items are found by their item path, with '*',
	the regular expressions and #[n], and the rectangle of an item is in the tree view.
	"""
	import win32gui
	window, _ = win32_test_window
	tree = _create_tree_view(window, [("Root", [("Child A", []), ("Child B", [("Leaf", [])]), ("Child B", [])])])
	with UIPath(TEST_WINDOW_NAME + "||Static", backend="win32"):
		item = find("||TreeView", item=r"Root\Child A", timeout=5)
		assert isinstance(item, backends.TreeItem)
		assert (item.path, item.text(), item.handle) == ("Root\\Child A", "Child A", tree)
		assert find("||TreeView", item=r"*\Child B#[0]\Leaf", timeout=5).path == "Root\\Child B\\Leaf"
		assert find("||TreeView", item=r"*\RegEx: Child B#[1]", timeout=5).item.text() == "Child B"
		# The window of the test belongs to this thread, which does not process its messages: Windows would take it
		# for a window that does not respond (IsHungAppWindow), and ensure_visible would refuse to wait for it
		win32gui.PumpWaitingMessages()
		rectangle = item.rectangle()
		left, top, right, bottom = win32gui.GetWindowRect(tree)
		assert left <= rectangle.left < rectangle.right <= right and top <= rectangle.top < rectangle.bottom <= bottom


def test_the_item_of_a_tree_view_of_win32_at_a_point(win32_test_window):
	"""
	Tests the item of a real tree view of win32 at a point, read by the Recorder with the messages of the tree view
	(TVM_HITTEST, TVM_GETITEMW...): its item path, as the Recorder writes it, and the rectangle of its text.
	"""
	import win32gui
	window, _ = win32_test_window
	tree = _create_tree_view(window, [("Root", [("Child A", []), ("Child B", []), ("Child B", [])])])
	win32 = backends.get_backend("win32")
	tree_view = win32.wrap(backends.Win32ElementInfo(tree))
	with UIPath(TEST_WINDOW_NAME + "||Static", backend="win32"):
		second_child_b = find("||TreeView", item=r"*\Child B#[1]", timeout=5)  # Root is expanded
	win32gui.PumpWaitingMessages()  # see test_the_items_of_a_tree_view_of_win32
	rectangle = second_child_b.rectangle()
	item = win32.item_from_point(tree_view, *rectangle.mid_point())
	assert (item.path, item.exact) == (r"*\Child B#[1]", False)
	assert (item.rectangle.left, item.rectangle.top, item.rectangle.right, item.rectangle.bottom) == (
		rectangle.left, rectangle.top, rectangle.right, rectangle.bottom)


def test_the_suggested_corrections_with_real_windows(win32_test_window, monkeypatch):
	"""
	Tests RepairMode.suggest with real windows and the backend win32: a button that has another name, a level that does not
	exist any more, another title of the window, a hidden button, and the items of a tree view.
	"""
	import win32gui
	window, button = win32_test_window
	_create_tree_view(window, [("Root", [("Child A", []), ("Child B", [])])])
	monkeypatch.setattr(PlayerSettings, "repair_mode", RepairMode.suggest)

	def suggestion(path, title=TEST_WINDOW_NAME, item=None):
		with UIPath(title + "||Static", backend="win32"), pytest.raises(FailedSearch) as exc_info:
			find(path, timeout=0.1, item=item)
		return str(exc_info.value).splitlines()[1:]

	assert suggestion("||Dialog->Ok||Button") == [
		'Suggestion: in the script, replace "||Dialog->Ok||Button" with "OK||Button".',
		"The closest element has the path 'win32::" + TEST_WINDOW_NAME + "||Static->OK||Button'."]
	other_title = TEST_WINDOW_NAME.replace("5d1e", "7c3b")
	assert suggestion("OK||Button", title=other_title) == [
		'Suggestion: in the script, replace "' + other_title + '||Static" with "' + TEST_WINDOW_NAME + '||Static".',
		"The closest element has the path 'win32::" + TEST_WINDOW_NAME + "||Static->OK||Button'.",
		'If the title of the window changes from one run to the next, use '
		'"RegEx: Pywinauto Recorder CI - win32 window .*$||Static" instead.']
	assert suggestion("Cancel||Button") == [
		"'Cancel||Button' is not found in '" + TEST_WINDOW_NAME + "||Static', where the elements of the type 'Button' are: 'OK'."]
	assert suggestion("||TreeView", item=r"*\Child b") == [
		r'Suggestion: in the script, replace item=r"*\Child b" with item=r"*\Child B".']
	assert suggestion("||TreeView", item=r"*\Nephew") == [
		"'Nephew' is not found in '*', whose items are: 'Child A', 'Child B'."]
	win32gui.ShowWindow(button, 0)  # SW_HIDE
	assert suggestion("OK||Button")[0].startswith("An element has this path, but it is not visible:")


def test_element_info_properties_used_by_recorder():
	windows = backends.get_backend("uia").desktop.windows()
	if not windows:
		pytest.skip("No top level window in this session")
	element_info = windows[0].element_info
	for prop in ("name", "control_type", "auto_id", "handle", "parent", "process_id"):
		getattr(element_info, prop)
	descendants = windows[0].descendants(name=UNLIKELY_NAME, control_type="Button")
	assert descendants == []
	assert isinstance(core.get_wrapper_path(windows[0]), str)


def test_visible_top_windows_uses_the_keywords_of_pywinauto_1_0():
	"""
	Tests that the search of the windows by 'start_application' calls pywinauto 1.0 without any renamed keyword.

	'_visible_top_windows' catches the exceptions, so the warnings are recorded instead of being raised.
	"""
	import warnings
	from pywinauto_recorder import player
	with warnings.catch_warnings(record=True) as caught:
		warnings.simplefilter("always")
		handles = player._visible_top_windows()
		player._visible_top_windows(title_re=UNLIKELY_NAME)
	assert not [w for w in caught if "Keyword is renamed" in str(w.message)]
	assert isinstance(handles, list)
	assert player._visible_top_windows(title_re=UNLIKELY_NAME) == []


def test_candidate_pids_with_the_real_processes():
	"""Tests '_candidate_pids' with psutil and the process running the tests."""
	import os
	import time
	import psutil
	from pywinauto_recorder import player
	me = psutil.Process(os.getpid())
	pids = player._candidate_pids(me.parent().pid, me.name().lower(), t_start=time.time() - 3600 * 24 * 365)
	assert os.getpid() in pids


def _usable_name(name):
	"""Returns True if a name can be written in a path without a regular expression."""
	return bool(name) and not name.startswith("RegEx: ") and not any(
		s in name for s in ("->", "||", "#[", "%(", "~Absolute_UIPath"))


def _window_and_child():
	"""
	Returns a top level window and one of its visible children, whose names can be written in a path.

	When no window has such a child, the child is None and the window is the first one.
	"""
	windows = core.get_window_candidates("*")
	if not windows:
		pytest.skip("No top level window in this session")
	for window in windows:
		if _usable_name(window.element_info.name):
			for child in window.element_info.children():
				if child.visible and _usable_name(child.name):
					return window, child
	return windows[0], None


def test_find_elements_in_the_windows_given_and_among_the_descendants_of_an_element():
	"""
	Tests the searches used by the elements kept for the UIPath blocks (issue #49) with the real UI Automation tree.

	find_elements searches in the windows given, and find_elements_in among the descendants of an element_info.
	"""
	window, child = _window_and_child()
	assert core.find_elements("*->" + UNLIKELY_NAME + "||Button", window_candidates=[window]) == []
	for entry_list in ([UNLIKELY_NAME + "||Button"], ["*", UNLIKELY_NAME + "||Button"], ["RegEx: " + UNLIKELY_NAME]):
		assert core.find_elements_in([window.element_info], entry_list) == []
	if child is not None:
		elements = core.find_elements_in([window.element_info], [child.name + "||" + child.control_type])
		assert child in [element.element_info for element in elements]


def test_a_unique_element_of_a_block_is_searched_in_the_window_kept_for_the_block():
	"""Tests the search of a unique element in a UIPath block with the real UI Automation tree (issue #49)."""
	from pywinauto_recorder import player
	from pywinauto_recorder.player import UIPath
	window, child = _window_and_child()
	assert player._exists(window.element_info)
	if child is None:
		pytest.skip("No window with a visible child whose names can be written in a path")
	child_entry = child.name + "||" + child.control_type
	with UIPath(window.element_info.name + "||" + window.element_info.control_type):
		for _ in range(2):  # the second search is done in the window kept for the block
			elements = player._search_elements(UIPath.get_full_path(child_entry), one_element=True)
			assert child in [element.element_info for element in elements]
	assert player._block_windows == {}
