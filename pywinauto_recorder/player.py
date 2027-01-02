"""Functions that replay a sequence of user actions automatically."""

# print('__file__={0:<35} | __name__={1:<20} | __package__={2:<20}'.format(__file__, __name__, str(__package__)))
from collections import namedtuple
from enum import Enum
from typing import Optional, Sequence, Union, NewType
import time
import re
import contextlib
import inspect
import ntpath
import pathlib
import warnings
import psutil
import pywinauto
from pywinauto import findwindows
from win32process import GetWindowThreadProcessId as win32process_GetWindowThreadProcessId
from win32api import GetCursorPos as win32api_GetCursorPos
from win32api import GetSystemMetrics as win32api_GetSystemMetrics
from win32api import mouse_event as win32api_mouse_event
from win32gui import LoadCursor as win32gui_LoadCursor
from win32gui import GetCursorInfo as win32gui_GetCursorInfo
from win32gui import GetWindowRect as win32gui_GetWindowRect
from win32gui import MoveWindow as win32gui_MoveWindow
from win32gui import ShowWindow as win32gui_ShowWindow
from win32gui import IsIconic as win32gui_IsIconic
from win32gui import SetWindowPos as win32gui_SetWindowPos
from win32gui import SendMessageTimeout as win32gui_SendMessageTimeout
from win32gui import WindowFromPoint as win32gui_WindowFromPoint
from win32con import IDC_WAIT, MOUSEEVENTF_MOVE, MOUSEEVENTF_ABSOLUTE, MOUSEEVENTF_LEFTDOWN, MOUSEEVENTF_LEFTUP, \
	MOUSEEVENTF_MIDDLEDOWN, MOUSEEVENTF_MIDDLEUP, MOUSEEVENTF_RIGHTDOWN, MOUSEEVENTF_RIGHTUP, MOUSEEVENTF_WHEEL, \
	WHEEL_DELTA, SW_RESTORE,HWND_NOTOPMOST, HWND_TOPMOST, SMTO_ABORTIFHUNG, WM_NULL
from .core import type_separator, path_separator, get_entry, get_entry_list, find_elements, find_elements_in, \
	get_window_candidates, get_sorted_region, get_wrapper_path, is_int, is_absolute_path, set_native_window_handle, \
	get_native_window_handle, find_window_candidates, SPECIAL_CHARACTERS, get_element_entry, split_backend_prefix, \
	add_backend_prefix, get_element_info_path, get_kept_parent, set_kept_parent
from .backends import backend_of, get_backend, TreeItem
from .items import displayed_item_path
from . import repair
from functools import partial, update_wrapper
from cachetools import func
import math
from .ocr_wrapper import OCRWrapper
import sys


UI_Coordinates = NewType('UI_Coordinates', (float, float))
UI_Path = str
PYWINAUTO_Wrapper = pywinauto.base_wrapper.BaseWrapper
UI_Selector = Union[UI_Path, PYWINAUTO_Wrapper, UI_Coordinates]
Item_Path = Union[str, Sequence[str]]


class PywinautoRecorderException(Exception):
	"""Base class for other exceptions."""

	...


class FailedSearch(PywinautoRecorderException):
	"""
	FailedSearch is a subclass of *PywinautoRecorderException* that is raised when a search for a control fails.

	The attribute 'not_found' is the full path, or the item path, that designates nothing, or None if the search failed for
	another reason, like several elements with the same path.
	"""

	def __init__(self, message="", not_found=None):
		"""
		Creates a FailedSearch.

		:param message: The message of the exception
		:param not_found: The full path, or the item path, that designates nothing, or None
		"""
		super().__init__(message)
		self.not_found = not_found


__all__ = [
	'PlayerSettings', 'RepairMode', 'MoveMode', 'ButtonLocation', 'load_dictionary', 'shortcut', 'full_definition', 'UIPath',
	'Window', 'Region', 'find', 'find_all', 'move_window', 'move', 'click', 'left_click', 'right_click', 'middle_click',
	'double_left_click', 'triple_left_click', 'double_click', 'triple_click',
	'double_right_click', 'triple_right_click', 'double_middle_click', 'triple_middle_click',
	'drag_and_drop', 'middle_drag_and_drop', 'right_drag_and_drop', 'menu_click',
	'mouse_wheel', 'send_keys', 'set_combobox', 'set_text', 'exists', 'select_file', 'playback',
	'find_cache_clear', 'UIApplication', 'start_application', 'connect_application', 'focus_on_application',
	'find_main_windows', 'kill_application', 'FailedSearch']


def unescape_special_char(string):
	"""Replaces the special characters escaped in a path by the recorder (see core.SPECIAL_CHARACTERS)."""
	for character, escaped in SPECIAL_CHARACTERS:
		string = string.replace(escaped, character)
	return string


class RepairMode(str, Enum):
	"""
	The RepairMode class is an enumeration of what the player does when an element is not found.

	The application may have changed since the script was written (see PlayerSettings.repair_mode). It is a 'str'
	enumeration, so a mode is equal to its value: RepairMode.suggest == "suggest".
	"""

	off = "off"
	"""The search fails: the message of the :class:`FailedSearch` gives the path that is not found."""

	suggest = "suggest"
	"""The default mode. The search fails too, but the message also suggests what to change in the script, if an element
	is close to the searched one: its name, its type or its ancestors changed. Otherwise, it gives the part of the path
	that is found. The correction is searched after the timeout, and this search is given up after about 10 seconds."""


class PlayerSettings:
	"""The player settings class contains the default settings."""
	
	typing_pause = 0.1
	"""The pause time between characters typed"""
	
	mouse_move_duration = 0.5
	"""Mouse move duration (in seconds)."""
	
	timeout = 10
	"""Maximum duration (in seconds) to wait for the :func:`find` function to search an element before giving up.
	If the element is not found after the given timeout, the search is interrupted."""

	use_cache = True
	"""If True, the :func:`find` function caches the results of the search.
	This is useful if the search is called several times on the same element."""

	keep_block_elements = True
	"""If True, the windows and the elements found in a 'with UIPath' block are kept until the end of the block, to
	speed up the next searches of the block: a unique element, searched without the [] operator, is searched among
	their descendants instead of all the windows of the desktop. When it is not found there, it is searched in all the
	windows of the desktop, like when keep_block_elements is False. See :doc:`/element_paths`."""

	repair_mode = RepairMode.suggest
	"""What the player does when an element is not found after the timeout (see :class:`RepairMode`). By default, the
	message of the error suggests a correction of the script. With RepairMode.off, it only gives the path that is not
	found, and nothing is searched after the timeout. See :doc:`/element_paths`."""
	
	@staticmethod
	def _apply_settings(
			typing_pause: Optional[float] = None,
			mouse_move_duration: Optional[float] = None,
			timeout: Optional[float] = None) -> dict:
		"""
		If the duration and timeout arguments are None, set them to the default values.
		
		:param typing_pause: The pause time between characters typed
		:param mouse_move_duration: The duration of the mouse movement
		:param timeout: The maximum duration to wait for the :func:`find` function to find an element before giving up
		:return: The duration and timeout are being returned.
		"""
		if typing_pause is None:
			typing_pause = PlayerSettings.typing_pause
		if mouse_move_duration is None:
			mouse_move_duration = PlayerSettings.mouse_move_duration
		if timeout is None:
			timeout = PlayerSettings.timeout
		return {"typing_pause": typing_pause, "mouse_move_duration": mouse_move_duration, "timeout": timeout}


class MoveMode(Enum):
	"""The MoveMode class is an enumeration of the different ways that the mouse can move."""
	
	linear = 0
	"""The mouse cursor moves in a straight line from the start point to the end point with a constant speed."""
	
	y_first = 1
	"""The mouse cursor moves at a right angle from the starting point to the ending point at a constant speed.
	The first segment of the right angle is vertical and the second is horizontal."""
	
	x_first = 2
	"""The mouse cursor moves at a right angle from the starting point to the ending point at a constant speed.
	The first segment of the right angle is horizontal and the second is vertical."""


class ButtonLocation(Enum):
	"""The ButtonLocation class is an enumeration of the different locations of the mouse buttons."""
	
	left = 0
	"""Left mouse button."""
	
	middle = 1
	"""Middle mouse button."""
	
	right = 2
	"""Right mouse button."""


_dictionary = {}
"""The keys of the path dictionaries loaded by load_dictionary: {key: (path of the parent, definition)}."""


def _read_dictionary_file(filename, encoding):
	"""
	Returns the lines of a file of a path dictionary, without their line breaks.

	The byte order mark that Notepad can write at the beginning of a UTF-8 file is removed.
	"""
	with open(filename, encoding=encoding) as dictionary_file:
		lines = dictionary_file.read().split("\n")
	if lines[-1] == "":
		lines.pop()  # the line break at the end of the last line
	if lines:
		lines[0] = lines[0].lstrip("\ufeff")
	return lines


def _split_dictionary_line(line, filename, line_number):
	"""
	Splits a line of a definition file into its level, the number of tabs at its beginning, and its text.

	The spaces and the tabs at the end of the line are ignored: a line that has only spaces and tabs is empty.

	:raises ValueError: if the line is indented with spaces, or if its text contains a tab
	"""
	line = line.rstrip()
	text = line.lstrip("\t")
	if text[:1].isspace():
		raise ValueError(
			"%s, line %d: the indentation must be made of tabs, one tab per level, not of spaces." % (filename, line_number))
	if "\t" in text:
		raise ValueError(
			"%s, line %d: a tab separates the levels, so a key or a definition cannot contain one." % (filename, line_number))
	return len(line) - len(text), text


def _dictionary_key(line, filename, line_number):
	"""
	Returns the key written on a line of a key file: its text, without the spaces and the tabs around it.

	:raises ValueError: if the key contains a tab
	"""
	key = line.strip()
	if "\t" in key:
		raise ValueError(
			"%s, line %d: a tab separates the levels, so a key or a definition cannot contain one." % (filename, line_number))
	return key


def load_dictionary(filename_key: str, filename_def: str, encoding: str = 'utf8') -> None:
	"""
	Loads a path dictionary: names, the keys, given to the paths of the elements (see :doc:`/path_dictionary`).

	Line n of the key file gives the key of the definition written on line n of the definition file: the path of an
	element relative to its parent. The tabs at the beginning of the lines of the definition file give the hierarchy of
	the elements, one tab per level: the indentation of the key file is ignored. The empty lines are ignored.
	The keys are added to the keys already loaded: shortcut() returns the definition of a key, and full_definition() its
	full path.

	:param filename_key: filename of the key file
	:param filename_def: filename of the definition file
	:param encoding: encoding of the dictionary files
	:raises ValueError: if the 2 files do not have the same number of lines, if a line is empty in only one of them, if
		a line is indented with spaces, or if a line is more than one level deeper than the line above it.
		Before, the keys of such files were loaded with wrong paths.
	"""
	key_lines = _read_dictionary_file(filename_key, encoding)
	definition_lines = _read_dictionary_file(filename_def, encoding)
	if len(key_lines) != len(definition_lines):
		raise ValueError("The key file %s has %d lines, and the definition file %s has %d lines: they must have the same lines." % (
			filename_key, len(key_lines), filename_def, len(definition_lines)))
	parents = []  # the definitions of the parents of the line, from the top level
	for line_number, (key_line, definition_line) in enumerate(zip(key_lines, definition_lines), start=1):
		key = _dictionary_key(key_line, filename_key, line_number)
		level, definition = _split_dictionary_line(definition_line, filename_def, line_number)
		if not key and not definition:
			continue  # an empty line
		if not key or not definition:
			raise ValueError("Line %d is empty in only one of the files %s and %s." % (line_number, filename_key, filename_def))
		if level > len(parents):
			raise ValueError("%s, line %d: the indentation has %d tabs, but at most %d are allowed: one more than the line above it." % (
				filename_def, line_number, level, len(parents)))
		del parents[level:]
		_dictionary[key] = (path_separator.join(parents), definition)
		parents.append(definition)


def shortcut(str_shortcut: str) -> str:
	"""
	Returns the definition of a key of the path dictionaries loaded by load_dictionary().

	The definition is the path of the element relative to its parent, to use in UIPath blocks that follow the hierarchy
	of the dictionary: with UIPath(shortcut("Number pad")): click(shortcut("1")).

	:param str_shortcut: The key
	:return: The definition of the key
	:raises KeyError: if the key is not in the dictionaries loaded
	"""
	return _dictionary[str_shortcut][1]


def full_definition(str_shortcut: str) -> str:
	"""
	Returns the full path of a key of the path dictionaries loaded by load_dictionary().

	It is the definitions of the parents of the key and its definition, joined by "->": click(full_definition("1")).

	:param str_shortcut: The key
	:return: The full path of the element of the key. Before, the path of a key of the first level was repeated twice.
	:raises KeyError: if the key is not in the dictionaries loaded
	"""
	parent_path, definition = _dictionary[str_shortcut]
	if not parent_path:
		return definition
	return parent_path + path_separator + definition


def wait_is_ready_try1(wrapper, timeout=120):
	"""
	Waits until element is ready (wait while greyed, not enabled, not visible, not ready, ...).

	So far, I didn't find better than wait_cpu_usage_lower when greyed but must be enhanced.
	"""
	t0 = time.time()
	while not wrapper.is_enabled() or not wrapper.is_visible():
		try:
			h_wait_cursor = win32gui_LoadCursor(0, IDC_WAIT)
			_, h_cursor, _ = win32gui_GetCursorInfo()
			app = backend_of(wrapper).application_of(wrapper)  # an Application of the backend of the element
			while h_cursor == h_wait_cursor:
				app.wait_cpu_usage_lower()
			spec = app.window(handle=wrapper.handle, top_level_only=False)
			while not wrapper.is_enabled() or not wrapper.is_visible():
				spec.wait("exists enabled visible ready")
				if (time.time() - t0) > timeout:
					break
		except Exception:
			time.sleep(0.1)
		if (time.time() - t0) > timeout:
			msg = "Element " + get_wrapper_path(wrapper) + " was not found after " + str(timeout) + " s of searching."
			raise TimeoutError("Time out! " + msg)


class UIPath(object):
	"""
	UIPath is a context manager used to keep track of the current path in the UI tree.

	The paths, and all the ways to identify an element with a path, are explained in :doc:`/element_paths`.
	
	.. code-block:: python
		:caption: Example of code not using a 'UIPath' object::
		:emphasize-lines: 3,4
		
		from pywinauto_recorder.player import click
		
		click("Calculator||Window->*->Number pad||Group->One||Button")
		click("Calculator||Window->*->Number pad||Group->Two||Button")
		
	The code above clicks on two buttons. On each line that corresponds to a click operation, the whole path is repeated.
	A UIPath object will allow to factorize a common path where several operations will be performed.
	
	The following code does the same as the previous example:
	
	.. code-block:: python
		:caption: Example of code using a 'UIPath' object::
		:emphasize-lines: 3,3
		
		from pywinauto_recorder.player import UIPath, click
		
		with UIPath("Calculator||Window"):
			click("*->Number pad||Group->One||Button")
			click("*->Number pad||Group->Two||Button")
	
	UIPath objects can be nested.
	
	The following code does the same as the previous example:
	
	.. code-block:: python
		:caption: Example of code using nested 'UIPath' objects::
		:emphasize-lines: 3,4
		
		from pywinauto_recorder.player import UIPath, click
		
		with UIPath("Calculator||Window"):
			with UIPath("*->Number pad||Group"):
				click("One||Button")
				click("Two||Button")

	The windows and the elements found in a block are kept until the end of the block: the next searches of the block
	are faster (see PlayerSettings.keep_block_elements).
	
	The elements are searched with UI Automation, the default backend. backend="win32" searches the elements of a block,
	and of the blocks nested in it, with the backend win32 (see :doc:`/element_paths`):
	
	.. code-block:: python
		:caption: Example of code using the backend win32
		:emphasize-lines: 3,3
		
		from pywinauto_recorder.player import UIPath, click
		
		with UIPath("Device Manager||MMCMainFrame", backend="win32"):
			click("*->||TreeView")
	
	:param relative_path: the path of the block, relative to the blocks around it
	:param regex_title: deprecated and ignored
	:param absolute_path: if True, the path of the block replaces the path of the blocks around it
	:param backend: the backend that searches the elements of the block: 'uia' (default) or 'win32'. A nested block has
		the backend of the blocks around it, unless absolute_path is True.
	:raises ValueError: if the backend does not exist, if it is given without a path, or if it is not the backend of
		the blocks around a nested block
	"""

	_stack = []
	_path_list = []
	
	@staticmethod
	def _get_backend() -> Optional[str]:
		"""Returns the name of the backend of the current blocks, or None outside the blocks."""
		if not UIPath._path_list:
			return None
		return split_backend_prefix(UIPath._path_list[0])[0]
	
	@staticmethod
	def _check_backend(backend: Optional[str]) -> None:
		"""
		Raises ValueError if a backend does not exist, or if it is not the backend of the current blocks: a path relative
		to the blocks is searched with their backend.
		"""
		if backend is None:
			return
		get_backend(backend)  # raises ValueError if the backend does not exist
		blocks_backend = UIPath._get_backend()
		if blocks_backend is not None and backend != blocks_backend:
			raise ValueError(
				"The backend '" + backend + "' is not the backend '" + blocks_backend + "' of the UIPath blocks: a path "
				"relative to the blocks is searched with their backend. A path that ends with '~Absolute_UIPath' can "
				"have another backend.")
	
	@staticmethod
	def get_full_path(element_path: Optional[UI_Path] = None, backend: Optional[str] = None) -> UI_Path:
		"""
		If the element_path is None, return the full path of the current UI element.

		:param element_path: Optional[UI_Path] = None
		:type element_path: Optional[UI_Path]
		:param backend: the backend of the element: 'uia' or 'win32', or None for the backend of the blocks, or the
			default backend outside the blocks. A path relative to the blocks has the backend of the blocks.
		:return: The full path of the element, with the prefix of its backend (see core.add_backend_prefix).
		:raises ValueError: if the backend does not exist, or if it is not the backend of the blocks of a relative path
		"""
		if element_path is None or element_path == "":
			UIPath._check_backend(backend)
			return path_separator.join(UIPath._path_list)
		elif UIPath._path_list and not is_absolute_path(element_path):
			UIPath._check_backend(backend)
			return path_separator.join(UIPath._path_list) + path_separator + element_path
		else:
			return add_backend_prefix(element_path, backend)
	
	def __init__(self, relative_path=None, regex_title=False, absolute_path=False, backend=None):
		"""
		Creates a UIPath, used with the 'with' statement.

		:param relative_path: The path added to the current path in the 'with' block
		:param regex_title: Deprecated and ignored: a path is searched as a regular expression when it starts with 'RegEx: '
		:param absolute_path: If True, relative_path replaces the current path in the 'with' block, instead of being added
		:param backend: The backend that searches the elements of the block: 'uia' (default) or 'win32'
		"""
		if regex_title:
			warnings.warn(
				"The parameter 'regex_title' of UIPath is ignored since Pywinauto Recorder 0.6.0: "
				"the path is searched as plain text unless it starts with 'RegEx: '. "
				"Please use the RegEx syntax of UIPath, for example: UIPath(\"RegEx: .* - Notepad||Window\")",
				FutureWarning, stacklevel=2)
		if backend is not None:
			get_backend(backend)  # raises ValueError if the backend does not exist
			if not relative_path:
				raise ValueError("The backend '" + backend + "' of a UIPath block is given without a path.")
		self.relative_path = relative_path
		self.regex_title = regex_title  # deprecated and ignored, kept for compatibility
		self.absolute_path = absolute_path
		self.backend = backend
	
	def __enter__(self):
		"""Adds relative_path to the current path, or replaces the current path when absolute_path is True."""
		# The backend is checked before the path of the blocks changes: an exception leaves it unchanged
		if self.relative_path:
			if UIPath._path_list and not self.absolute_path:
				UIPath._check_backend(self.backend)
				path = self.relative_path  # the backend of the blocks, given by the prefix of the first block
			else:
				path = add_backend_prefix(self.relative_path, self.backend)
		if self.absolute_path:
			UIPath._stack.append(UIPath._path_list)
			UIPath._path_list = []
		if self.relative_path:
			UIPath._path_list.append(path)
		return self
	
	def __exit__(self, exc_type, exc_value, exc_traceback):
		"""Restores the current path, and forgets the windows and the elements kept for the block."""
		if self.relative_path:
			_forget_block_elements(UIPath._path_list)
			UIPath._path_list = UIPath._path_list[0:-1]
		# Only the UIPath that saved the path in __enter__ (absolute_path=True) restores it.
		# A UIPath nested in it must not: it would restore the outer path too early.
		if self.absolute_path:
			UIPath._path_list = UIPath._stack.pop()


Window = UIPath
Region = UIPath


_SEARCH_AGAIN_PAUSE = 1.0
"""Pause (in seconds) between two searches when several elements match a path without index."""

_DRAG_AND_DROP_PAUSE = 0.2
"""Pause (in seconds) of drag_and_drop after the button is pressed, and before it is released."""

_DRAG_AND_DROP_TIMEOUT = 10.0
"""Maximum duration (in seconds) of the wait of drag_and_drop, before the release, for an application that is busy."""

_QUICK_ANSWER = 0.1
"""Maximum duration (in seconds) of the answer to a message of an application that is not busy."""

_PROGRESS_ASCII_SYMBOLS = {"🔎": "?", "🔴": ".", "🟢": "!"}
"""Symbols printed instead of the search progress symbols when the encoding of stdout cannot display them."""


def _print_progress(symbol):
	"""
	Prints a search progress symbol.

	The ASCII symbol of _PROGRESS_ASCII_SYMBOLS is printed when the encoding of stdout cannot display the symbol
	(for example cp1252 when the output is redirected on Windows). Nothing is printed when there is no stdout.
	"""
	try:
		print(symbol, end="", flush=True)
	except UnicodeEncodeError:
		print(_PROGRESS_ASCII_SYMBOLS.get(symbol, "?"), end="", flush=True)


def _index_out_of_range_message(full_element_path, y_x, candidates):
	"""Returns the message of the FailedSearch raised when the index of the [] operator is out of range."""
	if candidates:
		rows = str(len(candidates)) + " row(s) of " + ", ".join(str(len(row)) for row in candidates) + " element(s)"
	else:
		rows = "no row, because none of them is visible"
	return "The index [" + str(y_x[0]) + "," + str(y_x[1]) + "] of the UIPath '" + full_element_path + \
		"' is out of range: the elements found are arranged in " + rows + "."


_BlockLevel = namedtuple('_BlockLevel', ['key', 'n_entries', 'relative_entries', 'last_entry'])
"""
A 'with UIPath' block around a search: the key of the windows and of the elements kept for the block, the number of
entries of the path of the block, the entries of the searched path after the block, and the last entry of the block.
"""

_block_windows = {}
"""The windows kept for the outermost 'with UIPath' blocks: {key of the block: windows}."""

_block_elements = {}
"""The elements (element_info objects) kept for the 'with UIPath' blocks: {key of the block: elements}."""


def _forget_block_elements(path_list=None):
	"""
	Forgets the windows and the elements kept for a 'with UIPath' block, and for the blocks nested in it.

	:param path_list: The path list of the block (UIPath._path_list in the block), or None to forget the windows and the
		elements of all the blocks
	"""
	for kept in (_block_windows, _block_elements):
		for key in list(kept):
			if path_list is None or key[1][:len(path_list)] == tuple(path_list):
				del kept[key]


def _open_blocks(full_element_path):
	"""
	Returns the 'with UIPath' blocks around the search of a path, from the outermost one.

	:param full_element_path: The full path of the search
	:return: The blocks (_BlockLevel list), or [] if the path is not in the blocks, if it is an absolute path, or if
		its last entry is an OCR_Text: the OCR_Text elements are not in the UI Automation tree
	"""
	if not UIPath._path_list or not isinstance(full_element_path, str) or is_absolute_path(full_element_path):
		return []
	entries = get_entry_list(full_element_path)
	if get_entry(entries[-1])[1] == 'OCR_Text':
		return []
	handle = get_native_window_handle()
	levels = []
	for k in range(1, len(UIPath._path_list) + 1):
		block_entries = get_entry_list(path_separator.join(UIPath._path_list[:k]))
		if entries[:len(block_entries)] != block_entries:
			return []
		key = (handle, tuple(UIPath._path_list[:k]))
		levels.append(_BlockLevel(key, len(block_entries), entries[len(block_entries):], block_entries[-1]))
	return levels


def _exists(element_info):
	"""
	Returns True if an element still exists, as its backend tells it (see backends.Backend.exists): UI Automation gives
	None as the control type of an element that vanished.

	It is checked before searching among the descendants of the element: Pywinauto would emit a warning, "Can't get
	elements due to COM error", and find no element.
	"""
	return backend_of(element_info).exists(element_info)


def _same_windows(windows, other_windows):
	"""Returns True if two lists have the same windows, False otherwise or if a window vanished."""
	try:
		return len(windows) == len(other_windows) and all(window in other_windows for window in windows)
	except Exception:
		return False


def _search_in_block_windows(full_element_path, levels):
	"""
	Searches the elements of a path in the windows kept for the outermost 'with UIPath' block.

	When no element is found in these windows, the elements are searched in all the windows of the desktop: the windows
	that match the first entry of the path are searched again, and kept for the block.

	:param full_element_path: The full path of the elements
	:param levels: The blocks around the search, from the outermost one
	:return: The elements found
	"""
	key = levels[0].key
	windows = _block_windows.get(key)
	if windows and not all(_exists(window.element_info) for window in windows):
		windows = None  # a window vanished
	if windows:
		try:
			elements = find_elements(full_element_path, window_candidates=windows)
		except Exception:  # a window vanished during the search
			elements, windows = [], None
		if elements:
			return elements
	new_windows = get_window_candidates(get_entry_list(full_element_path)[0])
	if new_windows:
		_block_windows[key] = new_windows
	else:
		_block_windows.pop(key, None)
	if windows and _same_windows(new_windows, windows):
		return []  # these windows were just searched
	return find_elements(full_element_path, window_candidates=new_windows)


def _search_in_block_elements(levels, backend_name=None):
	"""
	Searches the elements of a path among the descendants of the elements kept for the innermost 'with UIPath' block.

	:param levels: The blocks around the search, from the outermost one
	:param backend_name: The name of the backend of the blocks, or None for the default backend
	:return: The elements found, and the index of the block in levels: [] and -1 if no element is kept for the blocks,
		or if the search raised an exception
	"""
	for index in range(len(levels) - 1, -1, -1):
		level = levels[index]
		if level.key not in _block_elements or not level.relative_entries:
			continue
		parents = [element for element in _block_elements[level.key] if _exists(element)]
		if not parents:  # the elements of the block vanished: the elements of the outer block are used
			del _block_elements[level.key]
			continue
		_block_elements[level.key] = parents
		try:
			return find_elements_in(parents, level.relative_entries, backend_name), index
		except Exception:  # an element vanished during the search
			del _block_elements[level.key]
			break
	return [], -1


def _keep_block_elements(levels, element):
	"""
	Keeps the elements of the 'with UIPath' blocks found among the ancestors of an element found in the blocks.

	The element of a block is the ancestor at the distance of the number of entries of the path after the block: it is
	known only if these entries have no '*'. The element of a block whose path has only one entry is its window, kept by
	_search_in_block_windows. The element of a block whose path ends with '*' is not kept: this path matches all the
	descendants of an element.

	:param levels: The blocks around the search, from the outermost one
	:param element: The element found
	:return: False if the element vanished: its ancestors are not all kept
	"""
	try:
		ancestor, distance = element.element_info, 0
		for level in reversed(levels):
			if '*' in level.relative_entries:
				break  # the entries after the outer blocks have this '*' too
			if level.n_entries < 2 or level.last_entry == '*':
				continue
			while distance < len(level.relative_entries):
				ancestor, distance = ancestor.parent, distance + 1
			kept = _block_elements.setdefault(level.key, [])
			if ancestor not in kept:
				kept.append(ancestor)
	except Exception:
		return False
	return True


def _search_elements(full_element_path, one_element=False):
	"""
	Returns the elements found with full_element_path.

	When a unique element is searched in 'with UIPath' blocks, the windows and the elements found for the blocks are
	kept until the end of the blocks (see PlayerSettings.keep_block_elements). The element is searched among the
	descendants of the elements kept for the innermost block, or else in the windows of the outermost block, or else in
	all the windows of the desktop.

	:param full_element_path: The full path of the elements
	:param one_element: True if a unique element is searched. The elements of all the windows are searched otherwise:
		they are all needed by find_all and by the [] operator.
	:return: The elements found
	"""
	parent, parent_path, top_level_parent, backend = get_kept_parent()
	elements = _search_elements_once(full_element_path, one_element)
	if elements or parent is None or not backend.keeps_parent_path(parent):
		return elements
	# The path kept for the parent of the last element found has an old name if, for example, the title of the window
	# changed since: the elements of this parent are not found with the new title. They are searched again in this case.
	kept_parent = get_kept_parent()
	set_kept_parent()
	try:
		if get_element_info_path(parent, top_level_parent, backend) not in ("", parent_path):
			elements = _search_elements_once(full_element_path, one_element)
	finally:
		if not elements:
			set_kept_parent(*kept_parent)  # a search that finds nothing changes nothing for the next ones
	return elements


def _search_elements_once(full_element_path, one_element):
	"""Returns the elements found with full_element_path, see _search_elements."""
	levels = _open_blocks(full_element_path) if one_element and PlayerSettings.keep_block_elements else []
	if not levels:
		return find_elements(full_element_path)
	elements, index = _search_in_block_elements(levels, split_backend_prefix(full_element_path)[0])
	if not elements:
		elements, index = _search_in_block_windows(full_element_path, levels), -1
	if len(elements) == 1:
		_keep_block_elements(levels[index + 1:], elements[0])
	return elements


def _find_elements_or(full_element_path, default, one_element=False):
	"""
	Returns the elements found with full_element_path, or default if the search raises an exception.

	The search raises an exception when the user interface changes during the search: for example, when an element
	that was found vanishes before its information is read.

	:param one_element: True if a unique element is searched, see _search_elements
	"""
	try:
		return _search_elements(full_element_path, one_element)
	except Exception:
		return default


def _add_suggestion(error, suggestion, *args):
	"""
	Adds to the message of a FailedSearch what RepairMode.suggest gives (see PlayerSettings.repair_mode and repair).

	:param error: The FailedSearch. Nothing is added if the search failed for another reason (see FailedSearch.not_found).
	:param suggestion: The function of the module repair that gives the text
	:param args: The arguments of this function
	"""
	if PlayerSettings.repair_mode != RepairMode.suggest or not error.not_found:
		return
	kept_parent = get_kept_parent()
	try:
		text = suggestion(*args)
	except Exception:
		return  # the user interface is changing, or it cannot be read: only the search that failed matters
	finally:
		set_kept_parent(*kept_parent)  # the script may catch the error: this search changes nothing for the next ones
	if text:
		error.args = (str(error) + "\n" + text,)


def _add_path_suggestion(error, full_element_path, script_path):
	"""
	Adds to the message of a FailedSearch the correction of the path that is not found (see repair.path_suggestion).

	:param error: The FailedSearch. Nothing is added if the search failed for another reason, or if the element of a
		wrapper vanished: it has no path.
	:param full_element_path: The full path of the searched element
	:param script_path: The path given by the script, relative to the UIPath blocks or not. None or '' for the element of
		the block, and a wrapper if the script does not give a path.
	"""
	if not error.not_found:
		return
	if error.not_found != full_element_path:  # the reference element of the operator [] is not found
		script_path = get_entry(get_entry_list(full_element_path)[-1])[2][0]
	if script_path and not isinstance(script_path, str):
		script_paths = []
	elif script_path and is_absolute_path(script_path):
		script_paths = [script_path]
	else:
		script_paths = UIPath._path_list + ([script_path] if script_path else [])
	_add_suggestion(error, repair.path_suggestion, error.not_found, script_paths)


def find_cache_clear():
	"""Clears the cache of the :func:`find` function, and forgets the elements kept for the UIPath blocks."""
	_cached_find.cache_clear()
	_forget_block_elements()


_ITEM_SEARCH_PAUSE = 0.5
"""Pause (in seconds) between two searches of an item that is not found."""


def _find_item(wrapper, item, timeout):
	"""
	Returns the item of an element, a tree view, designated by an item path (see items.parse_item_path).

	The search is done again until the timeout when no item matches: the tree view may still be loading.

	:param wrapper: The wrapper of the element
	:param item: The item path
	:param timeout: The duration of the search, in seconds
	:return: The TreeItem of the item
	:raises FailedSearch: if no item, or several items, match the item path
	:raises ValueError: if the element has no items, or if the item path is not valid
	"""
	backend = backend_of(wrapper)
	t0 = time.time()
	last_error = None
	while True:
		try:
			items = backend.find_items(wrapper, item)
		except ValueError:
			raise
		except Exception as e:
			items, last_error = [], e  # the tree view is changing, or it cannot be read: search again
		if len(items) == 1:
			return items[0]
		if len(items) > 1:
			raise FailedSearch(
				"There are " + str(len(items)) + " items that match the item path " + displayed_item_path(item) +
				" in the element '" + get_wrapper_path(wrapper) + "':\n" + "\n".join(found.path for found in items) +
				"\nAdd #[n] at the end of a level of the item path to designate the n-th item that matches it, from 0.")
		if (time.time() - t0) >= timeout:
			message = "No item found with the item path " + displayed_item_path(item) + " in the element '" + \
				get_wrapper_path(wrapper) + "' after " + str(timeout) + " s of searching."
			if last_error is not None:
				message += " Last error: " + repr(last_error)
			raise FailedSearch(message, not_found=item)
		time.sleep(min(_ITEM_SEARCH_PAUSE, max(0.0, timeout - (time.time() - t0))))


@func.ttl_cache(ttl=60)
def _cached_find(
		full_element_path: Optional[UI_Selector] = None,
		window_handle=None,
		timeout: Optional[float] = None) -> PYWINAUTO_Wrapper:
	"""
	Finds the element defined by the full_element_path.
	
	full_element_path must not contain the relative coordinates.
	"""
	return _find(full_element_path, timeout)


def _find(
		full_element_path: Optional[UI_Selector] = None,
		timeout: Optional[float] = None) -> PYWINAUTO_Wrapper:
	"""
	Finds the element defined by the full_element_path.
	
	When the [] operator is used and only one element is found, the row and column indices are not tested and the element is returned.
	"""
	_print_progress("🔎")
	_, _, y_x, _ = get_entry(get_entry_list(full_element_path)[-1])
	one_element = y_x is None  # the [] operator needs all the elements that match the path
	elements = []
	index_error_message = None
	t0 = time.time()
	while True:
		if not elements:
			elements = _wait_for_elements(full_element_path, timeout, t0, one_element)
		if len(elements) == 1:
			return elements[0]
		element, index_error_message = _find_element_at_index(full_element_path, y_x, elements)
		if element is not None:
			return element
		if (time.time() - t0) >= timeout:
			break
		# Several elements match the path: search again until the timeout, because it may be transient
		# (for example a window that is closing while another one is opening).
		# The pause between two searches is shortened at the end, so that the last search is done at the timeout.
		time.sleep(min(_SEARCH_AGAIN_PAUSE, max(0.0, timeout - (time.time() - t0))))
		# the previous elements if the search fails
		elements = _find_elements_or(full_element_path, elements, one_element)
	raise _failed_search(full_element_path, elements, index_error_message)


def _wait_for_elements(full_element_path, timeout, t0, one_element=False):
	"""
	Searches the elements of full_element_path until at least one is found.

	:param full_element_path: The full path of the elements
	:param timeout: The maximum duration of the search, in seconds
	:param t0: The time when the search started
	:param one_element: True if a unique element is searched, see _search_elements
	:return: The elements found
	:raises FailedSearch: if no element is found after the timeout
	"""
	elements = []
	while not elements:
		if (time.time() - t0) > timeout:
			msg = "No element found with the UIPath '" + full_element_path + "' after " + str(timeout) + " s of searching."
			raise FailedSearch(msg, not_found=full_element_path)
		try:
			elements = _search_elements(full_element_path, one_element)
			if not elements:
				_print_progress("🔴")
				time.sleep(2.0)
		except Exception:
			_print_progress("🟢")
	return elements


def _find_element_at_index(full_element_path, y_x, elements):
	"""
	Returns the element designated by the [] operator of the path, among the elements that match the path.

	:param full_element_path: The full path of the elements
	:param y_x: The indices of the [] operator: [row, column], or [path of a reference element, column].
		None if the path has no [] operator.
	:param elements: The elements that match the path
	:return: The element, or None if it is not found, and the message of the error if an index is out of range
	:raises FailedSearch: if the reference element is not found, or is not unique
	"""
	if y_x is None:
		return None, None
	nb_y, _, candidates = get_sorted_region(elements)
	if is_int(y_x[0]):
		try:
			return candidates[int(y_x[0])][int(y_x[1])], None
		except IndexError:
			# The search is done again until the timeout: the elements may still be loading
			return None, _index_out_of_range_message(full_element_path, y_x, candidates)
	if UIPath._path_list and not is_absolute_path(y_x[0]):
		full_smart_element_path = UIPath.get_full_path(y_x[0])  # with the backend of the blocks
	else:
		full_smart_element_path = add_backend_prefix(y_x[0], split_backend_prefix(full_element_path)[0])
	ref_r = _find_reference_element(full_element_path, full_smart_element_path).rectangle()
	index_error_message = None
	for r_y in range(nb_y):
		for candidate in candidates[r_y]:
			y_candidate = candidate.rectangle().mid_point()[1]
			if ref_r.top < y_candidate < ref_r.bottom:
				try:
					return candidates[r_y][y_x[1]], None
				except IndexError:
					index_error_message = _index_out_of_range_message(full_element_path, y_x, candidates)
				break
	return None, index_error_message


def _find_reference_element(full_element_path, full_smart_element_path):
	"""
	Returns the reference element of the [] operator of a path: the element in the same row as the searched element.

	:param full_element_path: The full path of the searched element
	:param full_smart_element_path: The full path of the reference element
	:return: The reference element
	:raises FailedSearch: if the reference element is not found, or is not unique
	"""
	ref_unique_element = _search_elements(full_smart_element_path, one_element=True)
	if len(ref_unique_element) == 1:
		return ref_unique_element[0]
	msg = f"While searching for the UIPath '{full_element_path}' :\n"
	if len(ref_unique_element) == 0:
		msg += f"No element found with the UIPath '{full_smart_element_path}'."
	elif len(ref_unique_element) > 12:
		msg += f"{len(ref_unique_element)} elements found with the UIPath '{full_smart_element_path}'."
	else:
		elements_list = "\n".join(
			get_element_entry(elem.element_info, backend_of(elem)) for elem in ref_unique_element)
		msg += f"{len(ref_unique_element) } elements found with the UIPath '{full_smart_element_path}': \n{elements_list}"
	raise FailedSearch(msg, not_found=None if ref_unique_element else full_smart_element_path)


def _failed_search(full_element_path, elements, index_error_message):
	"""
	Returns the FailedSearch exception raised when a unique element is not found after the timeout.

	:param full_element_path: The full path of the searched element
	:param elements: The elements that match the path
	:param index_error_message: The message of the error if an index of the [] operator is out of range, or None
	"""
	if index_error_message:
		return FailedSearch(index_error_message)
	if len(elements) > 1:
		message = "There are " + str(len(elements)) + " undiscriminated elements that match the path '" + full_element_path + "':"
		for e in elements:
			if isinstance(e, OCRWrapper):
				message += "\n" + str(e.result)
			else:
				message += "\n" + get_wrapper_path(e)
		return FailedSearch(message)
	return FailedSearch("Unique element not found using path '" + full_element_path + "'")


def find(
		element_path: Optional[UI_Selector] = None,
		regex: bool = False,
		timeout: Optional[float] = None,
		backend: Optional[str] = None,
		item: Optional[Item_Path] = None) -> PYWINAUTO_Wrapper:
	"""
	Finds the element matching element_path.
	
	This function is called in all the other functions (:func:`click`, :func:`move`, ...) that require to search an element.
	To significantly increase search performance, the user can enable a cache with 'Player.Setting.use_cache = True'.
	When the cache is active, it is sometimes necessary to empty it with the :func:`find_cache_clear` function.

	When the [] operator is used and only one element is found, the row and column indices are not tested and the element is returned.

	.. code-block:: python
		:caption: Example of code using the 'find' function::
		:emphasize-lines: 3,3
		
		from pywinauto_recorder.player import UIPath, find
		with UIPath("RegEx: .* Google Chrome$||Pane"):
			find().set_focus()  # Set focus to the Google Chrome window.
	
	The code above will set focus to the Google Chrome window.
	The :func:`find` function is used to find the Pywinauto wrapper of the window.
	It will work only if the window is not minimized.
	
	:param element_path: element path
	:param regex: The parameter 'regex' is deprecated. Please use the new RegEx syntax of UIPath!
	:param timeout: duration in seconds that will be allowed to find the element
	:param backend: the backend that searches the element: 'uia' (default) or 'win32' (see :class:`UIPath`). A path
		relative to the UIPath blocks is searched with the backend of the blocks.
		It is not used when element_path is a wrapper: the element is searched with the backend of the wrapper.
	:param item: the path of an item of the element, a tree view of the backend win32 or a tree of a Qt application, like
		``r"*\\Network adapters\\Intel(R) Ethernet Connection I219-LM"``, or the list of the names of the item and of its
		ancestors, like ``["*", "Network adapters"]`` (see :doc:`/element_paths`).
	:return: Pywinauto wrapper of found element, or the item (a TreeItem) when item is given
	:raises FailedSearch: if the element, or the item, is not found
	"""
	if regex:
		deprecated_msg = """
		The parameter 'regex' is deprecated. Please use the new RegEx syntax of UIPath!
		For example:
		
		with Window(".* - Notepad||Window", regex=True):
			edit = left_click("Text Editor||Edit")
		
		Must be coded with the new syntax:
		
		with UIPath("RegEx: .* - Notepad||Window"):
			edit = left_click("Text Editor||Edit")
			
		This parameter will be removed in the next release.
		"""
		print(deprecated_msg)
		
	timeout = PlayerSettings._apply_settings(timeout=timeout)["timeout"]
	
	if isinstance(element_path, TreeItem):
		return element_path
	t0 = time.time()
	script_path = element_path
	if element_path is None or isinstance(element_path, str):
		if element_path is not None:
			element_path = re.sub(r"%\([+-]?\d*.?\d*,\s?[+-]?\d*.?\d*\)$", "", element_path)  # remove "%(?, ?)"
		full_element_path = UIPath.get_full_path(element_path, backend)
	else:
		full_element_path = get_wrapper_path(element_path)
	try:
		wrapper = _find_with_cache(full_element_path, timeout, is_for_item=item is not None)
	except FailedSearch as error:
		_add_path_suggestion(error, full_element_path, script_path)
		raise
	if item is None:
		return wrapper
	try:
		return _find_item(wrapper, item, max(0.0, timeout - (time.time() - t0)))
	except FailedSearch as error:
		_add_suggestion(error, repair.item_suggestion, backend_of(wrapper), wrapper, item)
		raise


def _find_with_cache(full_element_path, timeout, is_for_item):
	"""
	Finds an element with its full path, in the cache of :func:`find` if it is used.

	:param full_element_path: The full path of the element
	:param timeout: The maximum duration of the search, in seconds
	:param is_for_item: True to search an item in the element
	:return: The wrapper of the element
	:raises FailedSearch: if the element is not found
	"""
	if not PlayerSettings.use_cache:
		return _find(full_element_path, timeout=timeout)
	wrapper = _cached_find(full_element_path, get_native_window_handle(), timeout=timeout)
	if is_for_item and not _exists(wrapper.element_info):
		# The element of the cache vanished: an item would be searched in vain in it
		find_cache_clear()
		wrapper = _find(full_element_path, timeout=timeout)
	return wrapper


def find_all(
		element_path: Optional[UI_Selector] = None,
		timeout: Optional[float] = None,
		backend: Optional[str] = None) -> list:
	"""
	Finds all elements matching element_path.

	.. code-block:: python
		:caption: Example of code using the 'find_all' function::
		:emphasize-lines: 4,4
		
		from pywinauto_recorder.player import UIPath, find, find_all
		with UIPath("RegEx: .* Google Chrome$||Pane"):
			find().set_focus()
			wrapper_tab_list = find_all("*->RegEx: .*||TabItem") # Find all tabs.
			for wrapper_tab in wrapper_tab_list:
				wrapper_tab.click_input()
				wrapper_url = find("*->Address and search bar||Edit")
				print(wrapper_url.get_value())
		
	The code above will click on all tabs of Google Chrome and print the URL of each tab.
	It will work only if the Google Chrome window is not minimized.
	The :func:`find_all` function is used to find all tabs.
	
	
	:param element_path: element path
	:param timeout: period of time in seconds that will be allowed to find the elements
	:param backend: the backend that searches the element: 'uia' (default) or 'win32' (see :class:`UIPath`). A path
		relative to the UIPath blocks is searched with the backend of the blocks.
	:return: Pywinauto wrapper list of found elements. The list is empty if no element is found after the timeout:
		unlike the :func:`find` function, no exception is raised.
		When the [] operator is used in element_path, the result is the one of the :func:`find` function:
		the Pywinauto wrapper of the element, or a FailedSearch exception if it is not found.
	"""
	timeout = PlayerSettings._apply_settings(timeout=timeout)["timeout"]
	if element_path is None or isinstance(element_path, str):
		full_element_path = UIPath.get_full_path(element_path, backend)
	else:
		full_element_path = get_wrapper_path(element_path)
	entry_list = get_entry_list(full_element_path)
	_, _, y_x, _ = get_entry(entry_list[-1])
	if y_x:
		return find(element_path, timeout=timeout, backend=backend)
	t0 = time.time()
	while (time.time() - t0) < timeout:
		elements = _find_elements_or(full_element_path, None)
		if elements:
			return elements
		if elements is not None:
			time.sleep(2.0)  # no element found: the next search is done later than after an error of the search
		time.sleep(0.1)
	return []


def move_window(
		element_path: Optional[UI_Selector] = None,
		x: Optional[int] = 0,
		y: Optional[int] = 0,
		width: Optional[int] = 0,
		height: Optional[int] = 0,
		backend: Optional[str] = None):
	"""
	Moves and resizes a window.

	:param element_path: element path
	:param x: new x coordinate of the upper left corner of the window
	:param y: new y coordinate of the upper left corner of the window
	:param width: new width of the window, if 0 then the width and the height are not modified
	:param height: new height of the window, if 0 then the width and the height are not modified
	:param backend: the backend that searches the element: 'uia' (default) or 'win32' (see :class:`UIPath`). A path
		relative to the UIPath blocks is searched with the backend of the blocks.
	:return: Pywinauto wrapper of found window
	:raises FailedSearch: if no element found
	"""
	window = find(element_path, backend=backend)
	while window.handle is None:
		window = window.parent()
	native_window_handle = window.handle
	
	if width == 0 or height == 0:
		rect = win32gui_GetWindowRect(native_window_handle)
		x0 = rect[0]
		y0 = rect[1]
		width = rect[2] - x0
		height = rect[3] - y0
	
	win32gui_MoveWindow(native_window_handle, x, y, width, height, True)
	return window


def _move(x, y, xd, yd, duration=1, refresh_rate=25):
	"""
	It moves the mouse from (x, y) to (xd, yd) in a straight line, with a duration of duration seconds.
	
	:param x: The x-coordinate of the mouse cursor before the move
	:param y: The y-coordinate of the mouse cursor before the move
	:param xd: The x-coordinate of the mouse cursor after the move
	:param yd: The y-coordinate of the mouse cursor after the move
	:param duration: The time (in seconds) it takes to move the mouse from (x, y) to (xd, yd)
	:param refresh_rate: 25 Hz is the default refresh rate of the mouse move
	"""
	x_max = win32api_GetSystemMetrics(0) - 1
	y_max = win32api_GetSystemMetrics(1) - 1
	if duration > 0:
		samples = duration * refresh_rate
		dt = 1 / refresh_rate
		step_x = (xd - x) / samples
		step_y = (yd - y) / samples
		t0 = time.time()
		for i in range(int(samples)):
			x, y = x+step_x, y+step_y
			t1 = time.time()
			if t1-t0 > i*dt:
				continue
			time.sleep(dt)
			nx = int(x * 65535 / x_max)
			ny = int(y * 65535 / y_max)
			win32api_mouse_event(MOUSEEVENTF_MOVE | MOUSEEVENTF_ABSOLUTE, nx, ny)
	nx = round(xd * 65535 / x_max)
	ny = round(yd * 65535 / y_max)
	win32api_mouse_event(MOUSEEVENTF_MOVE | MOUSEEVENTF_ABSOLUTE, nx, ny)


def _move_back_and_forth(x_from, y_from, distance=2):
	"""
	It moves the mouse cursor 'distance' pixels back towards (x_from, y_from), then forth to its current position.

	The mouse cursor stays on the straight line between (x_from, y_from) and its current position.
	Nothing is done if (x_from, y_from) is closer than 'distance' pixels.
	
	:param x_from: The x-coordinate of the point the mouse cursor comes from
	:param y_from: The y-coordinate of the point the mouse cursor comes from
	:param distance: The distance in pixels of the move
	"""
	x, y = win32api_GetCursorPos()
	length = math.hypot(x_from - x, y_from - y)
	if length < distance:
		return
	x_back = round(x + (x_from - x) * distance / length)
	y_back = round(y + (y_from - y) * distance / length)
	_move(x, y, x_back, y_back, duration=0)
	_move(x_back, y_back, x, y, duration=0)


def move(
		element_path: Optional[UI_Selector] = None,
		duration: Optional[float] = None,
		mode: Enum = MoveMode.linear,
		timeout: float = 120,
		backend: Optional[str] = None,
		item: Optional[Item_Path] = None) -> PYWINAUTO_Wrapper:
	"""
	Moves the mouse cursor over the user interface element.
	
	:param element_path: element path
	:param duration: duration in seconds of the mouse move (it doesn't take into account the time it takes to find),
		if duration is -1 the mouse cursor doesn't move.
	:param mode: move mouse mode (see :class:`MoveMode`)
	:param timeout: period of time in seconds that will be allowed to find the element
	:param backend: the backend that searches the element: 'uia' (default) or 'win32' (see :class:`UIPath`). A path
		relative to the UIPath blocks is searched with the backend of the blocks.
	:param item: the path of an item of the element, a tree view of the backend win32 or a tree of a Qt application, like
		``r"*\\Network adapters\\Intel(R) Ethernet Connection I219-LM"``, or the list of the names of the item and of its
		ancestors, like ``["*", "Network adapters"]`` (see :doc:`/element_paths`).
		The mouse cursor moves to the item, and %(dx,dy) at the end of element_path is a position in the item.
	:return: Pywinauto wrapper of clicked element, or the item (a TreeItem) when item is given
	:raises FailedSearch: if the element is not found
	"""
	duration = PlayerSettings._apply_settings(mouse_move_duration=duration)["mouse_move_duration"]
	if duration == -1:
		return
	
	if element_path is None or isinstance(element_path, str):
		unique_element = find(element_path, timeout=timeout, backend=backend, item=item)
		try:
			w_r = unique_element.rectangle()
		except Exception:
			#with _cached_find.cache_lock:
			#	_cached_find.cache.pop(_cached_find.cache_key(element_path, timeout=timeout), None)
			find_cache_clear()
			unique_element = find(element_path, timeout=timeout, backend=backend, item=item)
			w_r = unique_element.rectangle()
		xd, yd = w_r.mid_point()
		if element_path:
			_, _, _, dx_dy = get_entry(get_entry_list(element_path)[-1])
			if dx_dy:
				dx, dy = dx_dy
				xd, yd = round(xd + dx/100.0*(w_r.width()/2-1), 0), round(yd + dy/100.0*(w_r.height()/2-1), 0)
	elif isinstance(element_path, TreeItem) or isinstance(element_path, pywinauto.base_wrapper.BaseWrapper):
		unique_element = element_path
		if item is not None:
			unique_element = _find_item(element_path, item, timeout)
		w_r = unique_element.rectangle()
		xd, yd = w_r.mid_point()
	else:
		(xd, yd) = element_path
		unique_element = None
	x, y = win32api_GetCursorPos()
	if (x, y) != (xd, yd):
		if mode == MoveMode.linear:
			_move(x, y, xd, yd, duration)
		elif mode == MoveMode.x_first:
			_move(x, y, xd, y, duration / 2)
			_move(xd, y, xd, yd, duration / 2)
		elif mode == MoveMode.y_first:
			_move(x, y, x, yd, duration / 2)
			_move(x, yd, xd, yd, duration / 2)
	return unique_element


def _win32api_mouse_click(button: ButtonLocation = ButtonLocation.left, click_count: int = 1):
	"""
	Clicks the mouse.
	
	:param button: The button to click
	:param click_count: How many times to click, defaults to 1
	"""
	if button == ButtonLocation.left:
		event_down = MOUSEEVENTF_LEFTDOWN
		event_up = MOUSEEVENTF_LEFTUP
	elif button == ButtonLocation.middle:
		event_down = MOUSEEVENTF_MIDDLEDOWN
		event_up = MOUSEEVENTF_MIDDLEUP
	elif button == ButtonLocation.right:
		event_down = MOUSEEVENTF_RIGHTDOWN
		event_up = MOUSEEVENTF_RIGHTUP
	for _ in range(click_count):
		win32api_mouse_event(event_down, 0, 0)
		time.sleep(.01)
		win32api_mouse_event(event_up, 0, 0)
		time.sleep(.1)


def click(
		element_path: Optional[UI_Selector] = None,
		duration: Optional[float] = None,
		mode: MoveMode = MoveMode.linear,
		button: ButtonLocation = ButtonLocation.left,
		click_count: int = 1,
		timeout: float = None,
		wait_ready: bool = True,
		backend: Optional[str] = None,
		item: Optional[Item_Path] = None) -> PYWINAUTO_Wrapper:
	"""
	Clicks on found element.
	
	.. code-block:: python
		:caption: Example of code using the 'click' function::
		:emphasize-lines: 3,3
		
		from pywinauto_recorder.player import click, MoveMode
		
		click("Calculator||Window->*->One||Button", mode=MoveMode.x_first, duration=4)
	
	:param element_path: element path
	:param duration: duration in seconds of the mouse move (it doesn't take into account the time it takes to find)
		(if duration is -1 the mouse cursor doesn't move, it just sends WM_CLICK window message,
		useful for minimized or non-active window).
	:param mode: move mouse mode: MoveMode.linear, MoveMode.x_first, MoveMode.y_first
	:param button: mouse button:  ButtonLocation.left, ButtonLocation.middle, ButtonLocation.right
	:param click_count: number of clicks
	:param timeout: period of time in seconds that will be allowed to find the element
	:param wait_ready: if True waits until the element is ready
	:param backend: the backend that searches the element: 'uia' (default) or 'win32' (see :class:`UIPath`). A path
		relative to the UIPath blocks is searched with the backend of the blocks.
	:param item: the path of an item of the element, a tree view of the backend win32 or a tree of a Qt application, like
		``r"*\\Network adapters\\Intel(R) Ethernet Connection I219-LM"``, or the list of the names of the item and of its
		ancestors, like ``["*", "Network adapters"]`` (see :doc:`/element_paths`).
		The click is on the item.
	:return: Pywinauto wrapper of clicked element, or the item (a TreeItem) when item is given
	:raises FailedSearch: if the element is not found
	"""
	settings = PlayerSettings._apply_settings(mouse_move_duration=duration, timeout=timeout)
	duration = settings["mouse_move_duration"]
	timeout = settings["timeout"]
	
	if duration == -1:
		wrapper = find(element_path, backend=backend, item=item)
		has_get_value = getattr(wrapper, "click", None)
		if callable(has_get_value):
			wrapper.click()
		else:
			wrapper.click_input()
		return wrapper
	elif wait_ready and (
			element_path is None or isinstance(element_path, str) or isinstance(element_path, TreeItem) or
			isinstance(element_path, pywinauto.base_wrapper.BaseWrapper)):
		use_cache_old = PlayerSettings.use_cache
		PlayerSettings.use_cache = False
		try:
			wrapper = move(element_path, duration=duration, mode=mode, timeout=timeout, backend=backend, item=item)
			wait_is_ready_try1(wrapper, timeout=timeout)
		finally:
			# Restore the cache setting even if the element is not found or never ready
			PlayerSettings.use_cache = use_cache_old
	else:
		wrapper = move(element_path, duration=duration, mode=mode, timeout=timeout, backend=backend, item=item)
	_win32api_mouse_click(button, click_count)
	return wrapper


def wrapped_partial(func, *args, **kwargs):
	"""Returns a partial function of func, whose docstring gives the values of its arguments before the one of func."""
	partial_func = partial(func, *args, **kwargs)
	update_wrapper(partial_func, func)
	partial_func.__doc__ = "This function is a partial function derived from the :func:`" + func.__name__
	partial_func.__doc__ += "` general function.\nThe parameters of the function are set with the following values:\n"
	for key in kwargs.keys():
		partial_func.__doc__ += "\n- " + str(key) + "=" + str(kwargs[key])
	partial_func.__doc__ += "\n\n" + inspect.cleandoc(func.__doc__ or "")
	return partial_func


left_click = wrapped_partial(click, button=ButtonLocation.left)
right_click = wrapped_partial(click, button=ButtonLocation.right)
middle_click = wrapped_partial(click, button=ButtonLocation.middle)
double_left_click = wrapped_partial(click, button=ButtonLocation.left, click_count=2)
double_click = wrapped_partial(click, button=ButtonLocation.left, click_count=2)
triple_left_click = wrapped_partial(click, button=ButtonLocation.left, click_count=3)
triple_click = wrapped_partial(click, button=ButtonLocation.left, click_count=3)
double_right_click = wrapped_partial(click, button=ButtonLocation.right, click_count=2)
triple_right_click = wrapped_partial(click, button=ButtonLocation.right, click_count=3)
double_middle_click = wrapped_partial(click, button=ButtonLocation.middle, click_count=2)
triple_middle_click = wrapped_partial(click, button=ButtonLocation.middle, click_count=3)


def drag_and_drop(
		element_path1: UI_Selector,
		element_path2: UI_Selector,
		duration: Optional[float] = None,
		mode: Enum = MoveMode.linear,
		button: ButtonLocation = ButtonLocation.left,
		timeout: Optional[float] = None,
		backend: Optional[str] = None,
		item1: Optional[Item_Path] = None,
		item2: Optional[Item_Path] = None) -> PYWINAUTO_Wrapper:
	"""
	Drags and drops from element_path1 to element_path2.

	The button is released when the application is ready for the drop: an application that is slow to start the drag is
	waited for, up to 10 seconds.
	
	:param element_path1: source element path
	:param element_path2: destination element path
	:param duration: duration in seconds of the mouse move (it doesn't take into account the time it takes to find)
		(if duration is -1 the mouse cursor doesn't move, it just sends WM_CLICK window message,
		useful for minimized or non-active window).
	:param mode: move mouse mode: MoveMode.linear, MoveMode.x_first, MoveMode.y_first
	:param button: mouse button:  ButtonLocation.left, ButtonLocation.middle, ButtonLocation.right
	:param timeout: period of time in seconds that will be allowed to find the element
	:param backend: the backend that searches the element: 'uia' (default) or 'win32' (see :class:`UIPath`). A path
		relative to the UIPath blocks is searched with the backend of the blocks.
	:param item1: the path of an item of the source element, like the parameter item of :func:`click`: the drag starts
		on the item
	:param item2: the path of an item of the destination element: the drop is on the item
	:return: Pywinauto wrapper found with element_path2, or the item (a TreeItem) when item2 is given
	:raises FailedSearch: if the element is not found
	"""
	duration = PlayerSettings._apply_settings(mouse_move_duration=duration)["mouse_move_duration"]
	move(element_path1, duration=duration, mode=mode, timeout=timeout, backend=backend, item=item1)
	x_source, y_source = win32api_GetCursorPos()
	source_window_handle = win32gui_WindowFromPoint((x_source, y_source))
	if button == ButtonLocation.left:
		event_down = MOUSEEVENTF_LEFTDOWN
		event_up = MOUSEEVENTF_LEFTUP
	elif button == ButtonLocation.middle:
		event_down = MOUSEEVENTF_MIDDLEDOWN
		event_up = MOUSEEVENTF_MIDDLEUP
	elif button == ButtonLocation.right:
		event_down = MOUSEEVENTF_RIGHTDOWN
		event_up = MOUSEEVENTF_RIGHTUP
	win32api_mouse_event(event_down, 0, 0)
	try:
		# The application must take the press into account before the mouse moves
		time.sleep(_DRAG_AND_DROP_PAUSE)
		unique_element = move(element_path2, duration=duration, timeout=timeout, backend=backend, item=item2)
		if duration == -1:
			time.sleep(_DRAG_AND_DROP_PAUSE)
		else:
			_wait_before_the_drop(source_window_handle, x_source, y_source)
	finally:
		# Release the button even if the destination element is not found
		win32api_mouse_event(event_up, 0, 0)
	return unique_element


left_drag_and_drop = wrapped_partial(drag_and_drop, button=ButtonLocation.left)
middle_drag_and_drop = wrapped_partial(drag_and_drop, button=ButtonLocation.middle)
right_drag_and_drop = wrapped_partial(drag_and_drop, button=ButtonLocation.right)


def _answers_at_once(window_handle, timeout):
	"""
	Returns True if the application of a window is not busy: it answers at once to a message that does nothing.

	:param window_handle: The handle of the window
	:param timeout: The maximum duration of the wait for the answer, in seconds
	"""
	t0 = time.time()
	with contextlib.suppress(Exception):  # the window was closed, or the application hangs: it is not waited for
		win32gui_SendMessageTimeout(window_handle, WM_NULL, 0, 0, SMTO_ABORTIFHUNG, max(1, int(1000 * timeout)))
	return time.time() - t0 < _QUICK_ANSWER


def _wait_before_the_drop(source_window_handle, x_source, y_source):
	"""
	Waits until the button of a drag and drop can be released: the mouse cursor has just arrived on the destination.

	Some applications ignore the drop when the button is released as soon as the mouse arrives on the destination: they
	need mouse moves over the destination, and some time to take them into account.

	An application that is slow to start the drag misses the drop if the button is already released. Then the next click,
	somewhere else, does the drop. In the meantime, the application does not answer to the messages: the button can be
	released when the applications of the source and of the destination answer at once, 2 times in a row. The mouse moves
	before each message, because Qt needs a move after the start of the drag: the first answer may come just before it.

	:param source_window_handle: The handle of the window where the button was pressed
	:param x_source: The x coordinate of the press
	:param y_source: The y coordinate of the press
	"""
	windows = {source_window_handle, win32gui_WindowFromPoint(win32api_GetCursorPos())}
	deadline = time.time() + _DRAG_AND_DROP_TIMEOUT
	n_quick_answers = 0
	while n_quick_answers < 2 and time.time() < deadline:
		_move_back_and_forth(x_source, y_source)
		time.sleep(_DRAG_AND_DROP_PAUSE / 2)
		if all([_answers_at_once(window, deadline - time.time()) for window in windows]):
			n_quick_answers += 1
		else:
			n_quick_answers = 0


def _nearest_perimeter_point(rect, point):
	"""Returns the point of the rectangle that is the nearest to a point: the point itself if it is in the rectangle."""
	x1, y1, x2, y2 = rect.left, rect.top, rect.right, rect.bottom
	x, y = point
	if x1 <= x <= x2 and y1 <= y <= y2:
		return point
	if x < x1:
		x = x1
	elif x > x2:
		x = x2
	if y < y1:
		y = y1
	elif y > y2:
		y = y2
	return x, y


def _distance(pt_1, pt_2):
	"""Returns the distance between two points."""
	return math.hypot(pt_2[0] - pt_1[0], pt_2[1] - pt_1[1])


def _find_menu_items(menu_item_path, menu_path, index, timeout):
	"""
	Finds the items of an open menu that match menu_item_path.

	When no item is found, the search is done again in all the windows (a menu can be a top level window), then again
	1 s later (the menu may still be opening).

	:param menu_item_path: The path of the items
	:param menu_path: The path of the menu given to menu_click, for the message of the error
	:param index: The index of the items in this path
	:param timeout: The maximum duration of each search, in seconds
	:return: The items found
	:raises FailedSearch: if no item is found
	"""
	ws = find_all(menu_item_path, timeout=timeout)
	if ws == []:
		set_native_window_handle(None)
		ws = find_all(menu_item_path, timeout=timeout)
	if ws == []:
		time.sleep(1)
		ws = find_all(menu_item_path, timeout=timeout)
	if not ws:
		full_path = UIPath.get_full_path(menu_item_path)
		error = FailedSearch(
			"No menu item found with the UIPath '" + full_path + "' while clicking on the menu '" + menu_path + "'.",
			not_found=full_path)
		_add_suggestion(error, repair.menu_suggestion, full_path, menu_path, index)
		raise error
	return ws


def menu_click(
		menu_path: str,
		duration: Optional[float] = None,
		timeout: Optional[float] = None,
		absolute_path = False) -> PYWINAUTO_Wrapper:
	r"""
	Clicks on the menu items.
	
	.. code-block:: python
		:caption: Example of code using the 'menu_click' function to automate 'Notepad++'::
		:emphasize-lines: 5,5
		
		from pywinauto_recorder.player import UIPath, find, click, menu_click
	
		with UIPath("RegEx: .* - Notepad\+\+$||Window"):
			find().set_focus()
			menu_click("Language->P->Python")
		
	.. code-block:: python
		:caption: Example of code using the 'menu_click' function to automate 'WordPad'::
		:emphasize-lines: 6,6
		
		from pywinauto_recorder.player import UIPath, find, click, menu_click
		
		with UIPath("Document - WordPad||Window"):
			find().set_focus()
			click("*->File tab||Button")
			menu_click("New")
			
	In the above code, the 'File tab' element that opens the menu is not of type 'MenuItem', so it is not possible to call
	'menu_click("File tab->New")'. In this case the menu must be opened with 'click("*->File tab||Button")' before calling
	:func:`menu_click`.
	
	:param menu_path: menu item path
	:param duration: duration in seconds of the mouse move (it doesn't take into account the time it takes to find)
		(if duration is -1 the mouse cursor doesn't move, it just sends WM_CLICK window message,
		useful for minimized or non-active window).
	:param timeout: period of time in seconds that will be allowed to find the element
	:return: Pywinauto wrapper of the first clicked item
	:raises FailedSearch: if an element is not found
	"""
	if duration not in [None, -1]:
		duration = float(duration)/2
	
	native_window_handle_before_menu = get_native_window_handle()
	path_list_before_menu = UIPath._path_list
	menu_entry_list = menu_path.split(path_separator)
	str_menu, str_menu_item = '*', 'MenuItem'
	if absolute_path:
		str_menu, str_menu_item = 'RegEx: .*||Menu', 'MenuItem~Absolute_UIPath'
	try:
		for i, menu_entry in enumerate(menu_entry_list):
			if i > 0:
				UIPath._path_list = []
			mouse_cursor_pos = win32api_GetCursorPos()
			menu_item_path = str_menu + path_separator + menu_entry + type_separator + str_menu_item
			ws = _find_menu_items(menu_item_path, menu_path, i, timeout)
			ws.sort(key=lambda w: _distance(w.rectangle().mid_point(), mouse_cursor_pos))
			w = ws[0]
			if i == 0:
				w_to_return = w
			item_pos = w.rectangle().mid_point()
			r = w.parent().rectangle()
			nearest_p_point = _nearest_perimeter_point(r, mouse_cursor_pos)
			move(nearest_p_point, duration=duration)
			click(item_pos, duration=duration)
			time.sleep(0.1)  # wait for the menu to open (it is not always instantaneous depending on the animation settings)
			if i>0:
				UIPath._path_list = path_list_before_menu
			set_native_window_handle(None)
	finally:
		# Restore the current UIPath and the native window handle, even if a menu item is not found
		UIPath._path_list = path_list_before_menu
		set_native_window_handle(native_window_handle_before_menu)
	return w_to_return


def mouse_wheel(steps: int, pause: float = 0.05) -> None:
	"""
	Turns the mouse wheel up or down.
	
	:param steps: number of wheel steps, if positive the mouse wheel is turned up else it is turned down
	:param pause: pause in seconds between each wheel step
	"""
	if pause == 0:
		win32api_mouse_event(MOUSEEVENTF_WHEEL, 0, 0, WHEEL_DELTA * steps, 0)
	else:
		for _ in range(abs(steps)):
			if steps > 0:
				win32api_mouse_event(MOUSEEVENTF_WHEEL, 0, 0, WHEEL_DELTA, 0)
			else:
				win32api_mouse_event(MOUSEEVENTF_WHEEL, 0, 0, -WHEEL_DELTA, 0)
			time.sleep(pause)


def send_keys(
		str_keys: str,
		pause: Optional[float] = None,
		with_spaces: bool = True,
		with_tabs: bool = True,
		with_newlines: bool = True,
		turn_off_numlock: bool = True,
		vk_packet: bool = True) -> None:
	"""
	Parses the keys and types them.

	You can use any Unicode characters (on Windows) and some special keys.
	See https://pywinauto.readthedocs.io/en/latest/code/pywinauto.keyboard.html
	
	:param str_keys: string representing the keys to be typed
	:param pause: pause in seconds between each typed key
	:param with_spaces: if False spaces are not taken into account
	:param with_tabs: if False tabs are not taken into account
	:param with_newlines: if False newlines are not taken into account
	:param turn_off_numlock: if True numlock is turned off
	:param vk_packet: For Windows only, pywinauto defaults to sending a virtual key packet (VK_PACKET) for textual input
	"""
	typing_pause = PlayerSettings._apply_settings(typing_pause=pause)["typing_pause"]
	
	for r in (('(', '{(}'),  (')', '{)}'), ('+', '{+}')):
		str_keys = str_keys.replace(*r)
	pywinauto.keyboard.send_keys(   # lgtm [py/call/wrong-named-argument]
		str_keys,
		pause=typing_pause,
		with_spaces=with_spaces,
		with_tabs=with_tabs,
		with_newlines=with_newlines,
		turn_off_numlock=turn_off_numlock,
		vk_packet=vk_packet
	)


def set_combobox(
		element_path: UI_Selector,
		value: str,
		duration: Optional[float] = None,
		mode: Enum = MoveMode.linear,
		timeout: Optional[float] = None,
		wait_ready: bool = True,
		backend: Optional[str] = None) -> None:
	"""
	Sets the value of a combobox.
	
	:param element_path: element path
	:param value: value of the combobox
	:param duration: duration in seconds of the mouse move (it doesn't take into account the time it takes to find)
		(if duration is -1 the mouse cursor doesn't move, it just sends WM_CLICK window message,
		useful for minimized or non-active window).
	:param mode: move mouse mode: MoveMode.linear, MoveMode.x_first, MoveMode.y_first
	:param timeout: period of time in seconds that will be allowed to find the element
	:param backend: the backend that searches the element: 'uia' (default) or 'win32' (see :class:`UIPath`). A path
		relative to the UIPath blocks is searched with the backend of the blocks.
	:raises FailedSearch: if the element is not found
	"""
	click(element_path, duration=duration, mode=mode, timeout=timeout, wait_ready=wait_ready, backend=backend)
	time.sleep(0.9)
	send_keys(value + "{ENTER}")


def set_text(
		element_path: UI_Selector,
		value: str,
		duration: Optional[float] = None,
		mode: Enum = MoveMode.linear,
		timeout: Optional[float] = None,
		pause: float = None,
		end_with_enter: bool = True,
		backend: Optional[str] = None) -> None:
	"""
	Sets the value of a text field.
	
	:param element_path: element path
	:param value: value of the combobox
	:param duration: duration in seconds of the mouse move (it doesn't take into account the time it takes to find)
		(if duration is -1 the mouse cursor doesn't move, it just sends WM_CLICK window message,
		useful for minimized or non-active window)
	:param mode: move mouse mode: MoveMode.linear, MoveMode.x_first, MoveMode.y_first
	:param timeout: period of time in seconds that will be allowed to find the element
	:param pause: pause in seconds between each typed key
	:param end_with_enter: if True then Enter is sent after the value is entered
	:param backend: the backend that searches the element: 'uia' (default) or 'win32' (see :class:`UIPath`). A path
		relative to the UIPath blocks is searched with the backend of the blocks.
	:raises FailedSearch: if the element is not found
	"""
	typing_pause = PlayerSettings._apply_settings(typing_pause=pause)["typing_pause"]
	double_left_click(element_path, duration=duration, mode=mode, timeout=timeout, backend=backend)
	send_keys("{VK_CONTROL down}a{VK_CONTROL up}", pause=0)
	time.sleep(0.1)
	send_keys(value, pause=typing_pause)
	if end_with_enter:
		send_keys("{ENTER}", pause=typing_pause)


def exists(
		element_path: UI_Selector,
		timeout: Optional[float] = None,
		backend: Optional[str] = None,
		item: Optional[Item_Path] = None) -> PYWINAUTO_Wrapper:
	"""
	Tests if the user interface element exists. It returns the element if it exists, None otherwise.

	In both cases no exception is thrown as for the :func:`find` function.
	
	:param element_path: element path
	:param timeout: period of time in seconds that will be allowed to find the element
	:param backend: the backend that searches the element: 'uia' (default) or 'win32' (see :class:`UIPath`). A path
		relative to the UIPath blocks is searched with the backend of the blocks.
	:param item: the path of an item of the element, a tree view of the backend win32 or a tree of a Qt application, like
		``r"*\\Network adapters\\Intel(R) Ethernet Connection I219-LM"``, or the list of the names of the item and of its
		ancestors, like ``["*", "Network adapters"]`` (see :doc:`/element_paths`).
	:return: Pywinauto wrapper of the found element or None, or the item (a TreeItem) when item is given
	"""
	if timeout is None:
		timeout = PlayerSettings.timeout
	t0 = time.time()
		
	if element_path is None or isinstance(element_path, str):
		if element_path is not None:
			element_path = re.sub(r"%\([+-]?\d*.?\d*,\s?[+-]?\d*.?\d*\)$", "", element_path)  # remove "%(?, ?)"
		full_element_path = UIPath.get_full_path(element_path, backend)
	else:
		full_element_path = get_wrapper_path(element_path)
	try:
		wrapper = _find(full_element_path, timeout=timeout)
		if item is not None:
			return _find_item(wrapper, item, max(0.0, timeout - (time.time() - t0)))
		return wrapper
	except FailedSearch:
		return None


def select_file(
		window_path: UI_Selector,
		full_path: str,
		force_slow_path_typing: bool = False) -> None:
	"""
	Selects a file in an already opened file dialog.
	
	.. code-block:: python
		:caption: Example of code using 'select_file'::
		:emphasize-lines: 3,3
		
		from pywinauto_recorder.player import select_file
		
		select_file("Document - WordPad||Window->Open||Window", "Documents/file.txt")
	
	To make this code work, you must first launch 'WordPad' and click on 'File->Open'.

	:param window_path: window path of the file dialog (e.g. "Untitled - Paint||Window->Save As||Window"
	:param full_path: the full path of the file to select
	:param force_slow_path_typing: if True it will type the path even if the current path of the dialog box is the same as the file to select
	:raises FailedSearch: if an element is not found
	"""
	p = pathlib.Path(full_path)
	folder = p.parent
	filename = p.name
	with UIPath(window_path):
		find().set_focus()
		click("*->All locations||SplitButton")
	if not force_slow_path_typing:
		with UIPath(window_path):
			try:
				old_folder = find("*->Address||ComboBox->Address||Edit").get_value()
			except Exception:
				find_cache_clear()
				#with _cached_find.cache_lock:
				#	_cached_find.cache.pop(_cached_find.cache_key("*->Address||ComboBox->Address||Edit"), None)
				old_folder = find("*->Address||ComboBox->Address||Edit").get_value()
			
	# The folders are compared as paths: 'old_folder' is a string and 'folder' is a pathlib.Path
	if force_slow_path_typing or not old_folder or pathlib.Path(old_folder) != folder:
		send_keys(str(folder))
	send_keys("{ENTER}")
	with UIPath(window_path):
		double_left_click("*->File name:||ComboBox->File name:||Edit")
		send_keys(filename + "{ENTER}")


def playback(str_code='', filename='', wait_for_enter=True):
	"""
	Plays back a string of code or a Python file.

	If the played back code raises an exception, the error is printed. Then, when the function is run in a console,
	it waits for the Enter key so that the error can be read. It does not wait when nobody can press the key
	(input redirected: scheduled task, continuous integration...), or when wait_for_enter is False.

	:param str_code: The Python code to be played back
	:param filename: The name of the file corresponding to the Python code to be played back
	:param wait_for_enter: False to never wait for the Enter key after an error. "Start replaying clipboard" of the
		tray menu gives False: Pywinauto Recorder keeps running, and its console keeps the error.
	:return: True if the code is played back without error, False otherwise
	"""
	from ctypes import windll
	import traceback
	import os
	import codecs
	
	if str_code == '' and os.path.isfile(filename):
		with codecs.open(filename, "r", encoding='utf-8') as python_file:
			str_code = python_file.read()
	try:
		script_dir = os.path.abspath(os.path.dirname(filename))
		os.chdir(os.path.abspath(script_dir))
		sys.path.append(script_dir)
		compiled_code = compile(str_code, filename, 'exec')
		# Bandit B102 (use of exec): playing back a script is running it. The script comes from the caller.
		exec(compiled_code)  # nosec B102  # pylint: disable=exec-used
		return True
	except Exception:
		windll.user32.ShowWindow(windll.kernel32.GetConsoleWindow(), 3)
		exc_type, exc_value, exc_traceback = sys.exc_info()
		output = traceback.format_exception(exc_type, exc_value, exc_traceback)
		i_line = d_line = 0
		full_traceback = False
		if not full_traceback:
			for line in output:
				i_line += 1
				if "pywinauto_recorder.py" in line:
					d_line = i_line
		
		for line in output[d_line:]:
			print(line, file=sys.stderr, end='')
		if wait_for_enter and sys.stdin is not None and sys.stdin.isatty():
			input("Press Enter to continue...")
		return False


class UIApplication(object):
	"""An application started by :func:`start_application`, or connected by :func:`connect_application`."""

	def __init__(self, app, native_window_handle=None):
		"""
		Creates the object that represents an application.

		:param app: The pywinauto Application
		:param native_window_handle: The handle of the main window of the application
		"""
		self.app = app
		self.native_window_handle = native_window_handle


_APPLICATION_FRAME_HOST = "applicationframehost.exe"
"""Process that owns the main windows of the Universal Windows Platform (UWP) applications, like the Calculator."""


def _exe_name(cmd_line):
	"""
	Returns the lowercase file name of the executable started by a command line, or None if it cannot be found.

	".exe" is added when the executable is given without extension, like "calc" or "notepad".

	:param cmd_line: The command line that starts the application
	:return: The lowercase file name of the executable, for example "app.exe"
	"""
	m = re.match(r'\s*"([^"]+)"', cmd_line)  # "C:\Program Files\App\app.exe" -x
	if not m:
		m = re.match(r'\s*([^"]+?\.exe)(?:\s|$)', cmd_line, re.IGNORECASE)  # C:\Program Files\App\app.exe -x
	if not m:
		m = re.match(r'\s*(\S+)', cmd_line)  # notepad file.txt
	if not m:
		return None
	name = ntpath.basename(m.group(1)).lower()  # ntpath: Windows paths, whatever the platform running the tests
	if not name:
		return None
	if not ntpath.splitext(name)[1]:
		name = name + ".exe"
	return name


def _visible_top_windows(title_re=None):
	"""
	Returns the handles of the visible top level windows.

	:param title_re: if it is not None, only the windows whose title matches this regular expression are returned
	:return: The list of window handles, in the Z order (the top window first)
	"""
	criteria = {}
	if title_re is not None:
		criteria["name_re"] = title_re
	try:
		return findwindows.find_windows(top_level_only=True, visible=True, **criteria)
	except Exception:
		return []  # for example a window destroyed during the enumeration


def _candidate_pids(launcher_pid, exe_name, t_start):
	"""
	Returns the IDs of the processes that may own the windows of an application that has just been started.

	:param launcher_pid: The ID of the process started by the command line
	:param exe_name: The lowercase file name of the executable started by the command line, or None
	:param t_start: The time when the application was started
	:return: The set of the launcher process, its descendants, and the processes of the same executable started
		after t_start (case of a launcher that starts the real executable and then exits)
	"""
	pids = {launcher_pid}
	try:
		pids |= {child.pid for child in psutil.Process(launcher_pid).children(recursive=True)}
	except psutil.Error:
		pass  # the launcher has already exited
	if exe_name:
		for process in psutil.process_iter(["name", "create_time"]):
			if _is_instance_started_after(process, exe_name, t_start):
				pids.add(process.pid)
	return pids


def _is_instance_started_after(process, exe_name, t_start):
	"""
	Returns True if the process is an instance of the executable exe_name started after t_start (or 1 s before).

	:param process: A psutil.Process returned by psutil.process_iter, with the information "name" and "create_time"
	:param exe_name: The lowercase file name of the executable
	:param t_start: The time when the application was started
	"""
	try:
		return (process.info["name"] or "").lower() == exe_name and process.info["create_time"] >= t_start - 1
	except Exception:
		return False  # for example create_time is None, because the access to the process is denied


def _is_running(pid):
	"""Returns True if the process is running."""
	try:
		return psutil.Process(pid).is_running()
	except psutil.Error:
		return False


def _process_name(pid):
	"""Returns the lowercase name of the executable of a process, or "" if it is not found."""
	try:
		return psutil.Process(pid).name().lower()
	except psutil.Error:
		return ""


def _window_process_id(handle):
	"""Returns the ID of the process that owns a window, or None if the window has been destroyed in the meantime."""
	try:
		_, pid = win32process_GetWindowThreadProcessId(handle)
	except Exception:
		return None
	return pid


def _new_windows_of_application(launcher_pid, exe_name, t_start, windows_before, title_re=None):
	"""
	Returns the handles of the visible top level windows that appeared since the application was started and belong to it.

	:param launcher_pid: The ID of the process started by the command line
	:param exe_name: The lowercase file name of the executable started by the command line, or None
	:param t_start: The time when the application was started
	:param windows_before: The set of handles of the windows that were visible before the application was started
	:param title_re: if it is not None, the title of the windows must match this regular expression
	:return: The list of window handles, in the Z order (the top window first)
	"""
	pids = _candidate_pids(launcher_pid, exe_name, t_start)
	new_windows = []
	for handle in _visible_top_windows(title_re):
		if handle not in windows_before:
			pid = _window_process_id(handle)
			if pid is not None:
				new_windows.append((handle, pid))
	candidates = [handle for handle, pid in new_windows if pid in pids]
	if not candidates and not _is_running(launcher_pid):
		# UWP application (the Calculator...): the launcher exits at once, and the main window belongs to
		# ApplicationFrameHost.exe, a process of the system that is not related to the launcher.
		candidates = [handle for handle, pid in new_windows if _process_name(pid) == _APPLICATION_FRAME_HOST]
	return candidates


def _start_application_with_main_window_uipath(cmd_line, timeout, wait_for_idle, main_window_uipath):
	"""
	Starts an application, waits for a new window, then connects to the main window found with main_window_uipath.

	See :func:`start_application`.
	"""
	desktop = pywinauto.Desktop(backend='uia', allow_magic_lookup=False)
	window_candidates_1 = desktop.windows()
	app = pywinauto.Application(backend="win32")
	app.start(cmd_line=cmd_line, timeout=timeout, wait_for_idle=wait_for_idle)
	t0 = time.time()
	time.sleep(2)
	window_candidates_2 = desktop.windows()
	diff = set(window_candidates_2) - set(window_candidates_1)
	while not diff:
		if (time.time() - t0) >= timeout:
			raise TimeoutError(
				"No new window appeared " + str(timeout) + " s after starting '" + str(cmd_line) + "'. " +
				"Increase the 'timeout' parameter if the application is slow to start.")
		time.sleep(1)
		window_candidates_2 = desktop.windows()
		diff = set(window_candidates_2) - set(window_candidates_1)
	uiapp = connect_application(exclude_main_windows=window_candidates_1, main_window_uipath=main_window_uipath, timeout=timeout)
	set_native_window_handle(uiapp.native_window_handle)
	return uiapp


def start_application(cmd_line, timeout=10, wait_for_idle=True, main_window_uipath=None, title_re=None):
	"""
	Starts an application using the specified command line arguments.

	The main window of the application is the first visible top level window that appears after the start and that
	belongs to the application: to the process started by the command line, to one of its descendants, or to a
	process of the same executable started at the same time (case of a launcher that starts the real executable and
	then exits). The windows of other applications that appear at the same time are ignored.
	For a UWP application, like the Calculator, whose launcher exits at once, it is the first new window that belongs
	to ApplicationFrameHost.exe.

	:param cmd_line: The command line to start the application
	:param timeout: timeout (in seconds)  of the connection process. Default is 10 seconds.
		It is also the maximum duration to wait for the window of the application to appear.
	:param wait_for_idle: If True, waits for the application to become idle before proceeding. Default is True.
	:param main_window_uipath: The UI path of the main window. This parameter is mandatory if the application has multiple main windows,
		starts with a splash screen, or has any intermediate windows else it is optional.
	:param title_re: (optional) regular expression that the title of the main window must match.
		It is not used when main_window_uipath is given.
	:return: UIApplication Returns a UIApplication object representing the started application.
	:raises TimeoutError: if no window of the application appears after the timeout
	:raises FailedSearch: if main_window_uipath is given and the main window is not found
	"""
	if main_window_uipath:
		return _start_application_with_main_window_uipath(cmd_line, timeout, wait_for_idle, main_window_uipath)

	windows_before = set(_visible_top_windows())
	t_start = time.time()
	app = pywinauto.Application(backend="win32")
	app.start(cmd_line=cmd_line, timeout=timeout, wait_for_idle=wait_for_idle)
	exe_name = _exe_name(cmd_line)

	deadline = time.time() + timeout
	while True:
		candidates = _new_windows_of_application(app.process, exe_name, t_start, windows_before, title_re)
		if candidates:
			break
		if time.time() >= deadline:
			raise TimeoutError(
				"No window of '" + str(cmd_line) + "' appeared " + str(timeout) + " s after it was started. " +
				"Increase the 'timeout' parameter if the application is slow to start" +
				(", or check the 'title_re' parameter." if title_re is not None else "."))
		time.sleep(1)

	native_window_handle = candidates[0]
	set_native_window_handle(native_window_handle)
	return UIApplication(app, native_window_handle)


# Search keywords renamed in pywinauto 1.0 (old name -> new name).
# connect_application() still accepts the old names, so that scripts written
# for Pywinauto Recorder 0.6 keep working unchanged.
_PYWINAUTO_RENAMED_KWARGS = {
	'process': 'pid',
	'title': 'name',
	'title_re': 'name_re',
	'visible_only': 'visible',
	'enabled_only': 'enabled',
}

# Keywords of connect_application() that do not designate a window: they find the process of the application or wait
# for it, and the backend is the one of the application. The other keywords (name, name_re, handle...) designate its
# main window.
_CONNECT_ONLY_KWARGS = ('pid', 'path', 'timeout', 'retry_interval', 'backend')


def _translate_pywinauto_kwargs(kwargs):
	"""
	Returns a copy of kwargs where the search keywords renamed in pywinauto 1.0 are replaced by their new names.

	The renamed keywords are process, title, title_re, visible_only and enabled_only.
	visible_only=False and enabled_only=False mean "no filter", so they are dropped.
	"""
	translated = {}
	for key, value in kwargs.items():
		new_key = _PYWINAUTO_RENAMED_KWARGS.get(key, key)
		if new_key in ('visible', 'enabled') and key != new_key:
			if not value:
				continue
			value = True
		if new_key in translated:
			old_key = next(k for k in kwargs if _PYWINAUTO_RENAMED_KWARGS.get(k, k) == new_key and k != key)
			raise ValueError("'{}' and '{}' cannot be used together".format(old_key, key))
		translated[new_key] = value
	return translated


def connect_application(**kwargs):
	"""
	Connects to an already running application.

	The action is performed according to only one of parameters:

	:param pid: a process ID of the target (``process`` is still accepted)
	:param handle: a native window handle of the target
	:param path: a path used to launch the target
	:param main_window_uipath: The UI path of the main window. This parameter is mandatory if the application has multiple main windows,
		starts with a splash screen, or has any intermediate windows else it is optional.

	Then the following optional parameters can be used:

	:param timeout: a timeout (in seconds) for process start (relevant if path is specified)
	:param exclude_main_windows: A list of main windows to exclude from the search. This list could come from `find_main_windows`.
		All windows in this list will be excluded to find the main window of the application to be connected.

	:return: Returns a UIApplication object representing the connected application. Its main window, which
		focus_on_application brings to the foreground, is the window given by handle or by the search keywords (name,
		name_re...): an application can have several main windows. With only pid or path, it is the top window of the
		application.

	.. seealso::
		:func:`pywinauto.findwindows.find_elements` - the keyword arguments that
		are also can be used instead of **pid**, **handle** or **path**.
		The keywords renamed in pywinauto 1.0 (``title``, ``title_re``, ``process``, ``visible_only``,
		``enabled_only``) are still accepted and translated to their new names.
	"""
	kwargs = _translate_pywinauto_kwargs(kwargs)
	if 'exclude_main_windows' in kwargs or 'main_window_uipath' in kwargs:
		excluded_main_windows = kwargs['exclude_main_windows'] if 'exclude_main_windows' in kwargs else []
		main_window_uipath = kwargs['main_window_uipath'] if 'main_window_uipath' in kwargs else '*'
		timeout = kwargs['timeout'] if 'timeout' in kwargs else 20
		main_windows = []
		t0 = time.time()
		t1 = t0
		while len(main_windows) != 1 and t1-t0 < timeout:
			main_windows = find_main_windows(main_window_uipath)
			if main_windows:
				excluded_handles = [w.handle for w in excluded_main_windows]
				main_windows = [w for w in main_windows if w.handle not in excluded_handles]
			time.sleep(1)
			t1 = time.time()
		if len(main_windows) == 1:
			kwargs['handle'] = main_windows[0].handle
		else:
			raise FailedSearch("Window not found using args '" + str(kwargs) + "'")
	
	kwargs.pop('exclude_main_windows', None)
	kwargs.pop('main_window_uipath', None)
		
	app = pywinauto.Application(backend="uia")
	app.connect(**kwargs)
	# The top window of the application can be another of its main windows than the one asked for
	window_criteria = {key: value for key, value in kwargs.items() if key not in _CONNECT_ONLY_KWARGS}
	if window_criteria:
		main_window = app.window(**window_criteria).find()
	else:
		main_window = app.top_window().find()
	return UIApplication(app, main_window.handle)


def focus_on_application(application_or_window=None):
	"""
	Focuses on a specified application by bringing its main window to the foreground.

	If 'application_or_window' is None, it clears the focus, allowing subsequent automation commands
	to target any window without restrictions.

	:param application_or_window: UIApplication object, UIAWrapper object of a main window or None
		The object to focus on the main window.
		If None, the focus is cleared.
	"""
	if application_or_window is None:
		set_native_window_handle(None)
	else:
		if hasattr(application_or_window, "native_window_handle"):
			native_window_handle = application_or_window.native_window_handle  # UIApplication object
		else:
			native_window_handle = application_or_window.handle  # UIAWrapper object of a main window
		set_native_window_handle(native_window_handle)
		time.sleep(1)
		if win32gui_IsIconic(native_window_handle):
			win32gui_ShowWindow(native_window_handle, SW_RESTORE)
		win32gui_SetWindowPos(native_window_handle, HWND_TOPMOST, 0, 0, 0, 0, 3)
		win32gui_SetWindowPos(native_window_handle, HWND_NOTOPMOST, 0, 0, 0, 0, 3)


def find_main_windows(main_window_uipath='*'):
	"""
	Finds the main windows matching the specified UI path.

	:param main_window_uipath: The UI path to search for main windows. Default is '*' to match all windows.
	:return: Returns a list of windows matching the specified UI path.

	.. seealso::
		:func:`connect_application` - Connects to an already running application.
	"""
	return find_window_candidates(main_window_uipath, handle=None)


def kill_application(application, timeout=10):
	"""
	Kills an application.

	:param application: UIApplication object
	:param timeout: timeout of the connection process
	"""
	application.app.connect(handle=application.native_window_handle, timeout=timeout)
	application.app.kill()
