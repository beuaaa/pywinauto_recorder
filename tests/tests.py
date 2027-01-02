import ast
import builtins
import contextlib
import ctypes
import io
import pathlib
import re
import sys
import time
import types
import warnings
import pytest
import pywinauto_recorder
from pywinauto_recorder.core import get_entry_list, get_entry, match_entry_list, get_sorted_region
from pywinauto_recorder import backends, core, player, repair
from pywinauto_recorder.player import UIPath, PlayerSettings, FailedSearch, RepairMode, click


################################################################################################
#                                   Tests of low level functions                               #
################################################################################################

def test_get_entry_list():
	"""Tests get_entry_list(element_path)."""
	element_path = "D:\\Name||Window->||Pane->Property||Group->"
	element_path = element_path + "Label:||Text#[Name||Window->||Pane->Property||Group->Label:||Text,0]%(0,0)"
	entry_list = get_entry_list(element_path)
	assert entry_list[0] == 'D:\\Name||Window'
	assert entry_list[1] == '||Pane'
	assert entry_list[2] == 'Property||Group'
	assert entry_list[3] == 'Label:||Text#[Name||Window->||Pane->Property||Group->Label:||Text,0]%(0,0)'


def test_get_entry_list_with_asterisk():
	"""Tests get_entry_list(element_path) having element_path with some asterisks."""
	element_path = "Name||Window->*->||Group->Property||%(0,0)"
	entry_list2 = get_entry_list(element_path)
	assert entry_list2[1] == '*'
	assert entry_list2[2] == '||Group'
	assert entry_list2[3] == 'Property||%(0,0)'


def test_get_entry_elements():
	"""Tests get_entry(entry)."""
	str_name_with_colon = 'Name:'
	str_name_without_colon = 'Name'
	str_y_x_with_colon = 'y_name:||y_type'
	str_y_x_without_colon = 'y_name||y_type'
	test_data = [
		('Name:||Type#[0,0]%(2,-24)',      (str_name_with_colon, 'Type', [0,0], (2,-24))),
		('||Type#[0,0]%(2,-24)',           ('', 'Type', [0,0], (2,-24))),
		('Name:||#[0,0]%(2,-24)',          (str_name_with_colon, None, [0,0], (2,-24))),
		('Name:||Type#[0,0]',              (str_name_with_colon, 'Type', [0,0], None)),
		('||Type#[0,0]',                   ('', 'Type', [0,0], None)),
		('Name:||#[0,0]',                  (str_name_with_colon, None, [0,0], None)),
		('Name:||Type',                    (str_name_with_colon, 'Type', None, None)),
		('||Type',                         ('', 'Type', None, None)),
		('Name:||',                        (str_name_with_colon, None, None, None)),
		('Name||Type',                     (str_name_without_colon, 'Type', None, None)),
		('||Type',                         ('', 'Type', None, None)),
		('Name||',                         (str_name_without_colon, None, None, None)),
		('Name||Type#[y_name:||y_type,0]', (str_name_without_colon, 'Type', [str_y_x_with_colon, 0], None)),
		('||Type#[y_name:||y_type,0]',     ('', 'Type', [str_y_x_with_colon, 0], None)),
		('Name||#[y_name:||y_type,0]',     (str_name_without_colon, None, [str_y_x_with_colon, 0], None)),
		('Name||Type#[y_name||y_type,0]',  (str_name_without_colon, 'Type', [str_y_x_without_colon, 0], None)),
		('||Type#[y_name||y_type,0]',      ('', 'Type', [str_y_x_without_colon, 0], None)),
		('Name||#[y_name||y_type,0]',      (str_name_without_colon, None, [str_y_x_without_colon, 0], None))
	]
	for data in test_data:
		str_name, str_type, y_x, dx_dy = get_entry(data[0])
		assert str_name == data[1][0]
		assert str_type == data[1][1]
		assert y_x == data[1][2]
		assert dx_dy == data[1][3]


def test_match_entry_list():
	"""Tests if the entry_list matches the template_list."""
	entry = "wName||Window->pName||Pane->||Pane->materialFileLineEdit||Pane"
	template = "wName||Window->pName||Pane->*->RegEx: .*||Pane"
	assert match_entry_list(get_entry_list(entry), get_entry_list(template))

	template_list = get_entry_list("wName||Window->*->Tab1||Tab->A||Group->B||Group->*->Login||Button")
	entry_path_set = [
		("wName||Window->Tab1||Tab->A||Group->B||Group->Login||Button", True),
		("wName||Window->Tab1||Tab->A||Group->Login||Button", False),
		("wName||Window->bla||bla->Tab1||Tab->A||Group->B||Group->bla||bla->Login||Button", True),
		("wName||Window->bla||bla->Tab1||Tab->bla||bla->A||Group->B||Group->bla||bla->Login||Button", False),
		("wName||Window->bla||bla->bla||bla->Tab1||Tab->A||Group->B||Group->bla||bla->bla||bla->Login||Button", True),
	]
	for entry_path in entry_path_set:
		assert match_entry_list(get_entry_list(entry_path[0]), template_list) == entry_path[1]


@pytest.mark.parametrize("template, expected", [
	("Calculator||Window->Number pad||Group->One", True),
	("Calculator||Window->*->One", True),
	("*->One", True),
	("Calculator->*->One", True),
	("Calculator||Window->*->Number pad->One||Button", True),
	("Calculator||Window->*->Number pad||Group->One", True),
	("Calculator||Window->*->One||", True),
	("Calculator||Window->*->Two", False),
	("Calculator||Window->*->One||Text", False),
	("Calculator||Window->*->||Button", False),
	("Calculator||Window->*->Number pad->Two", False),
])
def test_match_entry_list_with_an_entry_without_control_type(template, expected):
	"""
	An entry without control type matches the elements that have its name, whatever their control type.

	Before, it matched no element after a '*' (found while documenting the paths, issue #35).
	"""
	element = "Calculator||Window->Number pad||Group->One||Button"
	assert match_entry_list(get_entry_list(element), get_entry_list(template)) == expected


@pytest.mark.parametrize("template, expected", [
	("*", True),
	("Calculator||Window->*", True),
	("Calculator||Window->*->*", True),
	("Calculator||Window->Number pad||Group->One||Button->*", True),
	("Calculator||Window->Number pad||Group->One||Button->*->*", True),
	("Calculator||Window->*->Number pad||Group->*->One||Button", True),
	("Calculator||Window", False),
	("Calculator||Window->Number pad||Group", False),
	("Calculator||Window->*->Number pad||Group", False),
	("Calculator||Window->Number pad||Group->One||Button->Two||Button", False),
	("Calculator||Window->*->Two||Button->*", False),
])
def test_match_entry_list_with_stars(template, expected):
	"""A '*' entry matches any number of entries, zero included, at any place of the path."""
	element = "Calculator||Window->Number pad||Group->One||Button"
	assert match_entry_list(get_entry_list(element), get_entry_list(template)) == expected



################################################################################################
#                                       Tests of UIPath                                        #
################################################################################################

def test_uipath_nested():
	"""Tests that nested UIPath objects build the full path and restore it when they exit."""
	assert UIPath.get_full_path() == ""
	with UIPath("W1||Window"):
		assert UIPath.get_full_path() == "W1||Window"
		with UIPath("A||Pane"):
			assert UIPath.get_full_path("OK||Button") == "W1||Window->A||Pane->OK||Button"
			with UIPath("B||Group"):
				assert UIPath.get_full_path("OK||Button") == "W1||Window->A||Pane->B||Group->OK||Button"
			assert UIPath.get_full_path("OK||Button") == "W1||Window->A||Pane->OK||Button"
		assert UIPath.get_full_path("OK||Button") == "W1||Window->OK||Button"
	assert UIPath.get_full_path() == ""


def test_uipath_absolute_path_with_nested_uipath():
	"""
	Tests a UIPath nested in a UIPath having absolute_path=True.

	It must not restore the path saved by the absolute UIPath when it exits.
	"""
	with UIPath("W1||Window"):
		with UIPath("W2||Window", absolute_path=True):
			assert UIPath.get_full_path("OK||Button") == "W2||Window->OK||Button"
			with UIPath("child||Pane"):
				assert UIPath.get_full_path("OK||Button") == "W2||Window->child||Pane->OK||Button"
			# The path of the absolute UIPath must still be the current one
			assert UIPath.get_full_path("Cancel||Button") == "W2||Window->Cancel||Button"
			with UIPath("other||Pane"):
				assert UIPath.get_full_path("OK||Button") == "W2||Window->other||Pane->OK||Button"
			assert UIPath.get_full_path("Cancel||Button") == "W2||Window->Cancel||Button"
		# The path of the outer UIPath must be restored only when the absolute UIPath exits
		assert UIPath.get_full_path("X||Button") == "W1||Window->X||Button"
	assert UIPath.get_full_path() == ""


def test_uipath_absolute_path_at_top_level():
	"""Tests a UIPath having absolute_path=True that is not nested in another UIPath."""
	with UIPath("W2||Window", absolute_path=True):
		with UIPath("child||Pane"):
			assert UIPath.get_full_path("OK||Button") == "W2||Window->child||Pane->OK||Button"
		assert UIPath.get_full_path("Cancel||Button") == "W2||Window->Cancel||Button"
	assert UIPath.get_full_path() == ""


def test_uipath_nested_absolute_paths():
	"""Tests two nested UIPath objects having absolute_path=True."""
	with UIPath("W1||Window"):
		with UIPath("W2||Window", absolute_path=True):
			with UIPath("W3||Window", absolute_path=True):
				with UIPath("child||Pane"):
					assert UIPath.get_full_path("OK||Button") == "W3||Window->child||Pane->OK||Button"
				assert UIPath.get_full_path("OK||Button") == "W3||Window->OK||Button"
			assert UIPath.get_full_path("OK||Button") == "W2||Window->OK||Button"
		assert UIPath.get_full_path("OK||Button") == "W1||Window->OK||Button"
	assert UIPath.get_full_path() == ""


def test_uipath_restored_after_exception():
	"""Tests that the path is restored when an exception is raised in nested UIPath blocks."""
	try:
		with UIPath("W1||Window"):
			with UIPath("W2||Window", absolute_path=True):
				with UIPath("child||Pane"):
					raise RuntimeError("error raised in the nested UIPath")
	except RuntimeError:
		pass
	assert UIPath.get_full_path() == ""
	assert UIPath._stack == []


def test_uipath_regex_title_is_deprecated():
	"""
	Tests the parameter 'regex_title' of UIPath, ignored since Pywinauto Recorder 0.6.0.

	It is still accepted but emits a warning, and it does not change the path.
	"""
	with pytest.warns(FutureWarning, match="regex_title"):
		ui_path = UIPath(".* - Notepad||Window", regex_title=True)
	with ui_path:
		assert UIPath.get_full_path("Text Editor||Edit") == ".* - Notepad||Window->Text Editor||Edit"
	assert UIPath.get_full_path() == ""


def test_uipath_without_regex_title_does_not_warn():
	"""Tests that no warning is emitted when the parameter 'regex_title' is not used."""
	with warnings.catch_warnings():
		warnings.simplefilter("error")
		with UIPath("RegEx: .* - Notepad||Window"):
			with UIPath("Text Editor||Edit", regex_title=False):
				assert UIPath.get_full_path() == "RegEx: .* - Notepad||Window->Text Editor||Edit"
	assert UIPath.get_full_path() == ""


################################################################################################
#                                  Tests of the path dictionary                                #
################################################################################################

TESTS_DIR = pathlib.Path(__file__).resolve().parent


@pytest.fixture
def empty_dictionary(monkeypatch):
	"""Replaces the path dictionary of the player by an empty one, restored after the test."""
	monkeypatch.setattr(player, "_dictionary", {})


def _dictionary_files(folder, keys, definitions, encoding="utf8"):
	"""Writes a key file and a definition file, and returns their names."""
	filename_key, filename_def = str(folder / "test.key"), str(folder / "test.def")
	pathlib.Path(filename_key).write_bytes(keys.encode(encoding))
	pathlib.Path(filename_def).write_bytes(definitions.encode(encoding))
	return filename_key, filename_def


def test_dictionary_of_the_calculator(empty_dictionary):
	"""Tests the dictionary of the example of the documentation, tests/Calculator.key and tests/Calculator.def."""
	player.load_dictionary(str(TESTS_DIR / "Calculator.key"), str(TESTS_DIR / "Calculator.def"))
	assert player.shortcut("Calculator") == "Calculator||Window->*"
	assert player.shortcut("Number pad") == "Number pad||Group"
	assert player.shortcut("1") == "One||Button"
	assert player.full_definition("1") == "Calculator||Window->*->Number pad||Group->One||Button"
	assert player.full_definition("=") == "Calculator||Window->*->Standard operators||Group->Equals||Button"
	assert player.full_definition("Number pad") == "Calculator||Window->*->Number pad||Group"
	# Before, the path of a key of the first level was repeated: "Calculator||Window->*->Calculator||Window->*"
	assert player.full_definition("Calculator") == "Calculator||Window->*"
	with UIPath(player.shortcut("Calculator")):
		with UIPath(player.shortcut("Number pad")):
			assert UIPath.get_full_path(player.shortcut("1")) == player.full_definition("1")


def test_dictionary_with_empty_lines_a_byte_order_mark_and_windows_line_breaks(empty_dictionary, tmp_path):
	"""
	Tests the files that Notepad can write: with a byte order mark and Windows line breaks.

	The empty lines are ignored, like the spaces at the end of the lines and the indentation of the key file.
	"""
	keys = "﻿Notepad\r\n\r\n    Text  \r\n\tMenu bar\r\n"
	definitions = "﻿RegEx: .* - Notepad||Window\r\n\r\n\tText editor||Document \r\n\tApplication||MenuBar\r\n"
	player.load_dictionary(*_dictionary_files(tmp_path, keys, definitions))
	assert player._dictionary == {
		"Notepad": ("", "RegEx: .* - Notepad||Window"),
		"Text": ("RegEx: .* - Notepad||Window", "Text editor||Document"),
		"Menu bar": ("RegEx: .* - Notepad||Window", "Application||MenuBar")}


def test_dictionaries_are_added(empty_dictionary, tmp_path):
	"""Tests that the keys of a dictionary are added to the keys already loaded, and that an unknown key is an error."""
	player.load_dictionary(*_dictionary_files(tmp_path, "A\n\tB\n", "A||Window\n\tB||Button\n"))
	player.load_dictionary(*_dictionary_files(tmp_path, "C\n", "C||Window\n"))
	assert (player.full_definition("B"), player.full_definition("C")) == ("A||Window->B||Button", "C||Window")
	with pytest.raises(KeyError):
		player.shortcut("D")


def test_dictionary_encoding(empty_dictionary, tmp_path):
	"""Tests that the files are read with the given encoding."""
	player.load_dictionary(*_dictionary_files(tmp_path, "Zéro\n", "Zéro||Button\n", encoding="cp1252"), encoding="cp1252")
	assert player.shortcut("Zéro") == "Zéro||Button"


@pytest.mark.parametrize("keys, definitions, message", [
	("A\n\tB\n", "A||Window\n", "test.key has 2 lines, and the definition file .*test.def has 1 lines"),
	("A\n\n", "A||Window\n\tB||Button\n", "Line 2 is empty in only one of the files"),
	("A\n\tB\n", "A||Window\n    B||Button\n", "test.def, line 2: the indentation must be made of tabs"),
	("A\n\tB\n", "A||Window\n\t\tB||Button\n", "test.def, line 2: the indentation has 2 tabs, but at most 1 are allowed"),
	("\tA\n", "\tA||Window\n", "test.def, line 1: the indentation has 1 tabs, but at most 0 are allowed"),
	("A\tB\n", "A||Window\n", "test.key, line 1: a tab separates the levels"),
	("A\n", "A||Window\tB||Button\n", "test.def, line 1: a tab separates the levels"),
])
def test_dictionary_errors(empty_dictionary, tmp_path, keys, definitions, message):
	"""Tests the errors of the files of a dictionary. Before, their keys were loaded with wrong paths, or not loaded."""
	with pytest.raises(ValueError, match=message):
		player.load_dictionary(*_dictionary_files(tmp_path, keys, definitions))


################################################################################################
#                                   Tests of get_wrapper_path                                  #
################################################################################################

class _FakePathElement:
	"""Stands for a Pywinauto wrapper in the tests of get_wrapper_path. It counts the comparisons of elements."""

	comparisons = 0

	def __init__(self, name, control_type, parent=None):
		self.element_info = types.SimpleNamespace(name=name, control_type=control_type)
		self._parent = parent

	def parent(self):
		return self._parent

	def top_level_parent(self):
		element = self
		while element._parent is not None:
			element = element._parent
		return element

	def __eq__(self, other):
		_FakePathElement.comparisons += 1
		return self is other

	__hash__ = object.__hash__


def _fake_path_elements(names=("Calculator", "Number pad", "One"), control_types=("Window", "Group", "Button")):
	"""Returns the elements of a window, from the window to the element at the end of the path."""
	elements = []
	for name, control_type in zip(names, control_types):
		elements.append(_FakePathElement(name, control_type, elements[-1] if elements else None))
	return elements


def test_get_wrapper_path(capsys):
	window, _, button = _fake_path_elements()
	assert core.get_wrapper_path(button) == "Calculator||Window->Number pad||Group->One||Button"
	assert core.get_wrapper_path(window) == "Calculator||Window"
	assert capsys.readouterr() == ("", "")


@pytest.mark.parametrize("names, control_types", [
	(("Calculator", "Number pad", None), ("Window", "Group", "Button")),
	(("Calculator", "Number pad", "One"), ("Window", "Group", None)),
	(("Calculator", None, "One"), ("Window", "Group", "Button")),
	((None, "Number pad", "One"), ("Window", "Group", "Button")),
])
def test_get_wrapper_path_of_an_element_that_vanished(capsys, names, control_types):
	"""
	Tests that the path of an element that vanished, a menu that was closed for example, is ''.

	Nothing is printed: UI Automation gives None as the name or the control type of a vanished element. Before, a
	traceback was printed.
	"""
	element = _fake_path_elements(names, control_types)[-1]
	_FakePathElement.comparisons = 0
	assert core.get_wrapper_path(element) == ""
	assert capsys.readouterr() == ("", "")
	if names[-1] is None or control_types[-1] is None:
		# the vanished element is not compared with its window: Pywinauto would print "Can't compare elements..."
		assert _FakePathElement.comparisons == 0


def test_get_wrapper_path_com_error(capsys):
	"""Tests that the path of an element is '', without printing anything, if UI Automation raises a COMError."""
	class VanishedElementInfo:
		control_type = "Button"

		@property
		def name(self):
			raise core.COMError(-2147220991, "An event was unable to invoke any of the subscribers", None)
	element = _fake_path_elements()[-1]
	element.element_info = VanishedElementInfo()
	assert core.get_wrapper_path(element) == ""
	assert capsys.readouterr() == ("", "")


def test_get_wrapper_path_unexpected_error(capsys):
	"""Tests that an unexpected error is still printed: here, an element without parent that is not its top level window."""
	window, group, button = _fake_path_elements()
	group._parent = None
	button.top_level_parent = lambda: window
	assert core.get_wrapper_path(button) == ""
	assert "Traceback" in capsys.readouterr().err


################################################################################################
#                                        Tests of click                                        #
################################################################################################

class _FakeWrapper:
	"""Stands for the Pywinauto wrapper returned by 'move' in the tests of 'click'."""


@pytest.mark.parametrize("use_cache", [True, False])
def test_click_restores_use_cache_when_the_search_fails(monkeypatch, use_cache):
	"""
	Tests that 'click' restores PlayerSettings.use_cache when the element is not found.

	'click' disables the cache while it searches the element and waits until it is ready.
	"""
	def move_raising_failed_search(*args, **kwargs):
		assert PlayerSettings.use_cache is False  # the cache is disabled during the search
		raise FailedSearch("No element found")

	monkeypatch.setattr(PlayerSettings, "use_cache", use_cache)
	monkeypatch.setattr(player, "move", move_raising_failed_search)
	with pytest.raises(FailedSearch):
		click("Not found||Window->OK||Button")
	assert PlayerSettings.use_cache is use_cache


@pytest.mark.parametrize("use_cache", [True, False])
def test_click_restores_use_cache_when_the_element_is_never_ready(monkeypatch, use_cache):
	"""Tests that 'click' restores PlayerSettings.use_cache when waiting for the element to be ready times out."""
	def wait_raising_timeout_error(*args, **kwargs):
		assert PlayerSettings.use_cache is False
		raise TimeoutError("Time out!")

	monkeypatch.setattr(PlayerSettings, "use_cache", use_cache)
	monkeypatch.setattr(player, "move", lambda *args, **kwargs: _FakeWrapper())
	monkeypatch.setattr(player, "wait_is_ready_try1", wait_raising_timeout_error)
	with pytest.raises(TimeoutError):
		click("Window||Window->Disabled||Button")
	assert PlayerSettings.use_cache is use_cache


@pytest.mark.parametrize("use_cache", [True, False])
def test_click_restores_use_cache_when_it_succeeds(monkeypatch, use_cache):
	"""Tests that 'click' restores PlayerSettings.use_cache and returns the clicked element when it succeeds."""
	wrapper = _FakeWrapper()
	clicks = []
	monkeypatch.setattr(PlayerSettings, "use_cache", use_cache)
	monkeypatch.setattr(player, "move", lambda *args, **kwargs: wrapper)
	monkeypatch.setattr(player, "wait_is_ready_try1", lambda *args, **kwargs: None)
	monkeypatch.setattr(player, "_win32api_mouse_click", lambda button, click_count: clicks.append((button, click_count)))
	assert click("Window||Window->OK||Button") is wrapper
	assert clicks == [(player.ButtonLocation.left, 1)]
	assert PlayerSettings.use_cache is use_cache


################################################################################################
#                                        Tests of _find                                        #
################################################################################################

class _FakeRectangle:
	"""Stands for the rectangle of a Pywinauto wrapper."""

	def __init__(self, left, top, width, height):
		self.left, self.top, self.right, self.bottom = left, top, left + width, top + height

	def width(self):
		return self.right - self.left

	def height(self):
		return self.bottom - self.top

	def mid_point(self):
		return (self.left + self.right) // 2, (self.top + self.bottom) // 2


class _FakeElement:
	"""Stands for a Pywinauto wrapper returned by 'find_elements' in the tests of '_find'."""

	def __init__(self, name, left=0, top=0, width=50, height=20, visible=True, parent=None):
		self.name = name
		self._rectangle = _FakeRectangle(left, top, width, height)
		self._visible = visible
		self._parent = parent

	def parent(self):
		return self._parent

	def rectangle(self):
		return self._rectangle

	def is_visible(self):
		return self._visible


class _FakeFindElements:
	"""Replaces 'find_elements': each call returns the next list of 'results', the last one is repeated."""

	def __init__(self, *results):
		self.results = list(results)
		self.call_count = 0

	def __call__(self, full_element_path=None):
		result = self.results[min(self.call_count, len(self.results) - 1)]
		self.call_count += 1
		return list(result)


@pytest.fixture
def fake_find_elements(monkeypatch):
	"""Returns a function that replaces 'find_elements' in the player by a '_FakeFindElements'."""
	def install(*results, search_again_pause=0.05):
		fake = _FakeFindElements(*results)
		monkeypatch.setattr(player, "find_elements", fake)
		monkeypatch.setattr(player, "_SEARCH_AGAIN_PAUSE", search_again_pause)  # short pause: fast tests
		monkeypatch.setattr(player, "get_wrapper_path", lambda wrapper: wrapper.name)
		return fake
	return install


def test_find_returns_a_unique_element_with_a_single_search(fake_find_elements):
	"""Tests that '_find' returns at once the element when only one element matches the path."""
	ok = _FakeElement("Window||Window->OK||Button")
	fake = fake_find_elements([ok])
	assert player._find("Window||Window->OK||Button", timeout=2) is ok
	assert fake.call_count == 1


def test_find_searches_again_when_several_elements_match(fake_find_elements):
	"""
	Tests that '_find' searches again when several elements match a path without index.

	The element is returned as soon as it is the only one that matches the path.
	"""
	ok = _FakeElement("Window||Window->OK||Button")
	closing = _FakeElement("Closing window||Window->OK||Button")
	fake = fake_find_elements([ok, closing], [ok, closing], [ok])
	assert player._find("RegEx: .*||Window->OK||Button", timeout=5) is ok
	assert fake.call_count == 3


def test_find_uses_the_result_of_the_last_search(fake_find_elements):
	"""Tests that '_find' returns the element when it becomes the only one at the last search, done at the timeout."""
	ok = _FakeElement("Window||Window->OK||Button")
	closing = _FakeElement("Closing window||Window->OK||Button")
	# Searches at about 0 s, 0.2 s, 0.4 s and 0.5 s (the timeout)
	fake_find_elements([ok, closing], [ok, closing], [ok, closing], [ok], search_again_pause=0.2)
	assert player._find("RegEx: .*||Window->OK||Button", timeout=0.5) is ok


def test_find_fails_when_several_elements_still_match_after_the_timeout(fake_find_elements):
	"""Tests that '_find' raises FailedSearch when several elements still match the path after the timeout."""
	ok_1 = _FakeElement("Window 1||Window->OK||Button")
	ok_2 = _FakeElement("Window 2||Window->OK||Button")
	fake = fake_find_elements([ok_1, ok_2])
	with pytest.raises(FailedSearch) as exc_info:
		player._find("RegEx: .*||Window->OK||Button", timeout=0.5)
	message = str(exc_info.value)
	assert "2 undiscriminated elements" in message
	assert ok_1.name in message and ok_2.name in message
	assert fake.call_count > 1  # the search was done again while waiting


def test_find_pauses_between_two_searches_when_several_elements_match(fake_find_elements):
	"""
	Tests that '_find' pauses between two searches when several elements match the path.

	The default pause is 1 second.
	"""
	assert player._SEARCH_AGAIN_PAUSE == 1.0
	ok_1 = _FakeElement("Window 1||Window->OK||Button")
	ok_2 = _FakeElement("Window 2||Window->OK||Button")
	fake = fake_find_elements([ok_1, ok_2], search_again_pause=0.3)
	t0 = time.time()
	with pytest.raises(FailedSearch):
		player._find("RegEx: .*||Window->OK||Button", timeout=1.0)
	duration = time.time() - t0
	# Searches at about 0 s, 0.3 s, 0.6 s, 0.9 s and 1.0 s (the last pause is shortened to respect the timeout)
	assert 2 <= fake.call_count <= 6
	assert 0.9 <= duration < 2.0


def test_find_fails_when_the_elements_disappear_after_matching(fake_find_elements):
	"""Tests that '_find' raises FailedSearch when the elements that matched the path are no longer found."""
	ok_1 = _FakeElement("Window 1||Window->OK||Button")
	ok_2 = _FakeElement("Window 2||Window->OK||Button")
	fake_find_elements([ok_1, ok_2], [])
	with pytest.raises(FailedSearch, match="No element found"):
		player._find("RegEx: .*||Window->OK||Button", timeout=0.3)


def _two_rows_of_buttons():
	"""Returns 4 fake buttons arranged in 2 rows of 2 buttons: [[a, b], [c, d]]."""
	a = _FakeElement("Window||Window->OK||Button", left=0, top=0)
	b = _FakeElement("Window||Window->OK||Button", left=100, top=0)
	c = _FakeElement("Window||Window->OK||Button", left=0, top=40)
	d = _FakeElement("Window||Window->OK||Button", left=100, top=40)
	return a, b, c, d


def test_find_with_index(fake_find_elements):
	"""Tests that '_find' returns the element at the row and column of the [] operator."""
	a, b, c, d = _two_rows_of_buttons()
	fake_find_elements([d, b, c, a])
	assert player._find("Window||Window->OK||Button#[0,0]", timeout=2) is a
	assert player._find("Window||Window->OK||Button#[0,1]", timeout=2) is b
	assert player._find("Window||Window->OK||Button#[1,0]", timeout=2) is c
	assert player._find("Window||Window->OK||Button#[1,1]", timeout=2) is d


@pytest.mark.parametrize("index", ["#[2,0]", "#[0,2]", "#[7,7]"])
def test_find_fails_when_the_index_is_out_of_range(fake_find_elements, index):
	"""
	Tests that '_find' raises FailedSearch, not IndexError, when an index of the [] operator is out of range.

	The row or the column is out of range after the timeout.
	"""
	fake = fake_find_elements(list(_two_rows_of_buttons()))
	with pytest.raises(FailedSearch) as exc_info:
		player._find("Window||Window->OK||Button" + index, timeout=0.3)
	message = str(exc_info.value)
	assert "out of range" in message
	assert "Window||Window->OK||Button" + index in message
	assert "2 row(s)" in message
	assert fake.call_count > 1  # the search was done again while waiting


def test_find_waits_until_the_index_is_in_range(fake_find_elements):
	"""Tests that '_find' searches again when the index is out of range (a list that is still being filled)."""
	a, b, c, d = _two_rows_of_buttons()
	fake = fake_find_elements([a, b], [a, b], [a, b, c, d])
	assert player._find("Window||Window->OK||Button#[1,0]", timeout=5) is c
	assert fake.call_count == 3


def test_find_fails_when_no_element_is_visible_with_an_index(fake_find_elements):
	"""Tests that '_find' raises FailedSearch when the [] operator is used and no found element is visible."""
	hidden_1 = _FakeElement("Window||Window->OK||Button", left=0, visible=False)
	hidden_2 = _FakeElement("Window||Window->OK||Button", left=100, visible=False)
	fake_find_elements([hidden_1, hidden_2])
	with pytest.raises(FailedSearch, match="out of range"):
		player._find("Window||Window->OK||Button#[0,0]", timeout=0.3)


def test_find_fails_when_the_column_is_out_of_range_with_a_reference_element(monkeypatch):
	"""
	Tests that '_find' raises FailedSearch, not IndexError, when the column is out of range.

	The row is given by a reference element: "...#[UIPath of the reference element,column]".
	"""
	a, b, c, d = _two_rows_of_buttons()
	label = _FakeElement("Label||Text", left=200, top=35, height=30)  # on the row of c and d

	def find_elements(full_element_path=None):
		return [label] if full_element_path == "Label||Text" else [a, b, c, d]

	monkeypatch.setattr(player, "find_elements", find_elements)
	monkeypatch.setattr(player, "get_wrapper_path", lambda wrapper: wrapper.name)
	monkeypatch.setattr(player, "_SEARCH_AGAIN_PAUSE", 0.05)
	assert player._find("Window||Window->OK||Button#[Label||Text,1]", timeout=2) is d
	with pytest.raises(FailedSearch, match="out of range"):
		player._find("Window||Window->OK||Button#[Label||Text,5]", timeout=0.3)


def test_get_sorted_region_without_visible_element():
	"""Tests that 'get_sorted_region' returns no row when there is no element or no visible element."""
	assert get_sorted_region([]) == (0, 0, [])
	assert get_sorted_region([_FakeElement("OK||Button", visible=False)]) == (0, 0, [])


class _CountedElement:
	"""An element whose visibility and rectangle are counted: each one is a request to the application."""

	requests = 0

	def __init__(self, left, top, width, height, visible=True):
		self._rectangle = _FakeRectangle(left, top, width, height)
		self._visible = visible

	def rectangle(self):
		_CountedElement.requests += 1
		return self._rectangle

	def is_visible(self):
		_CountedElement.requests += 1
		return self._visible


def _get_sorted_region_of_0_6_9(elements, min_height=8, max_height=9999, min_width=8, max_width=9999, line_tolerance=20):
	"""The sort of Pywinauto Recorder 0.6.9: the reference of the indices "#[row,column]" of the recorded scripts."""
	def is_filter_criteria_ok(child):
		if child.is_visible():
			r = child.rectangle()
			if (min_height <= r.height() <= max_height) and (min_width <= r.width() <= max_width):
				return True
		return False

	filtered_elements = list(filter(is_filter_criteria_ok, elements))
	filtered_elements.sort(key=lambda widget: (widget.rectangle().top, widget.rectangle().left))
	arrays = [[]]
	if filtered_elements and all(e.rectangle().height() == filtered_elements[0].rectangle().height() for e in filtered_elements):
		line_tolerance = filtered_elements[0].rectangle().height()
	h = 0
	w = -1
	if len(filtered_elements) > 0:
		y = filtered_elements[0].rectangle().top
		for e in filtered_elements:
			if (e.rectangle().top - y) < line_tolerance:
				arrays[h].append(e)
				if len(arrays[h]) > w:
					w = len(arrays[h])
			else:
				if w > -1:
					arrays[h].sort(key=lambda widget: (widget.rectangle().left, -widget.rectangle().width()))
				arrays.append([])
				h = h + 1
				arrays[h].append(e)
				y = e.rectangle().top
		arrays[h].sort(key=lambda widget: (widget.rectangle().left, -widget.rectangle().width()))
	else:
		return 0, 0, []
	return h + 1, w, arrays


def _generated_elements(rng):
	"""Returns elements in rows, in a column, at random places or at the same places, some of them small or hidden."""
	kind = rng.choice(["rows", "rows of the same height", "same places", "column", "random"])
	elements = []
	for k in range(rng.randint(0, 40)):
		if kind.startswith("rows"):
			height = 20 if kind == "rows of the same height" else rng.choice([20, 22, 30])
			rectangle = (10 + 70 * (k % 6) + rng.randint(-3, 3), 10 + 28 * (k // 6) + rng.randint(-12, 12), rng.choice([50, 4]), height)
		elif kind == "same places":
			rectangle = (rng.choice([0, 50, 100]), rng.choice([0, 15, 30]), rng.choice([40, 50]), rng.choice([20, 25]))
		elif kind == "column":
			rectangle = (5, 10 + 25 * k + rng.randint(-5, 5), 200, rng.choice([20, 24, 7]))
		else:
			rectangle = (rng.randint(-50, 800), rng.randint(-50, 600), rng.randint(0, 120), rng.randint(0, 60))
		elements.append(_CountedElement(*rectangle, visible=rng.random() > 0.1))
	return elements


def test_get_sorted_region_gives_the_indices_of_0_6_9():
	"""
	Tests that the rows and the columns are the ones of Pywinauto Recorder 0.6.9, with generated elements and criteria.

	They are the indices "#[row,column]" of the recorded scripts: the scripts recorded before must still be replayed.
	"""
	import random
	rng = random.Random(68)
	for _ in range(3000):
		elements = _generated_elements(rng)
		criteria = {}
		if rng.random() < 0.2:
			criteria = dict(
				min_height=rng.choice([0, 8, 21]), max_height=rng.choice([25, 9999]), min_width=rng.choice([0, 8]),
				max_width=rng.choice([55, 9999]), line_tolerance=rng.choice([-5, 0, 1, 20, 40]))
		assert get_sorted_region(elements, **criteria) == _get_sorted_region_of_0_6_9(elements, **criteria)


def test_get_sorted_rectangles_reads_each_rectangle_once():
	"""
	Tests that the visibility and the rectangle of each element are asked once: they are requests to the application.

	Before, the rectangle was read up to 8 times, at each loop of the recorder, which could make an application
	unresponsive (issue #68).
	"""
	elements = [_CountedElement(10 + 60 * (i % 10), 10 + 30 * (i // 10), 50, 25) for i in range(100)]
	_CountedElement.requests = 0
	nb_y, nb_x, rows = core.get_sorted_rectangles(elements)
	assert (nb_y, nb_x, _CountedElement.requests) == (10, 10, 200)
	assert rows[1] == [(element._rectangle, element) for element in elements[10:20]]


@pytest.mark.parametrize("encoding, expected", [("utf-8", "🔎"), ("cp1252", "?")])
def test_find_prints_its_progress_whatever_the_encoding_of_stdout(monkeypatch, fake_find_elements, encoding, expected):
	"""
	Tests that '_find' does not raise UnicodeEncodeError when stdout cannot display the progress symbols.

	ASCII symbols are printed instead, for example when the output is redirected to a file or a pipe on Windows.
	"""
	ok = _FakeElement("Window||Window->OK||Button")
	fake_find_elements([ok])
	stdout = io.TextIOWrapper(io.BytesIO(), encoding=encoding)
	monkeypatch.setattr(sys, "stdout", stdout)
	assert player._find("Window||Window->OK||Button", timeout=2) is ok
	stdout.flush()
	assert stdout.buffer.getvalue().decode(encoding) == expected


def test_find_works_without_stdout(monkeypatch, fake_find_elements):
	"""Tests that '_find' works when there is no stdout (sys.stdout is None with pythonw.exe or a windowed application)."""
	ok = _FakeElement("Window||Window->OK||Button")
	fake_find_elements([ok])
	monkeypatch.setattr(sys, "stdout", None)
	assert player._find("Window||Window->OK||Button", timeout=2) is ok


################################################################################################
#                               Tests of the searches in a fake desktop                        #
################################################################################################

class _TreeElement:
	"""
	Stands for a UI Automation element_info of a fake desktop, in the tests of the searches in the UIPath blocks.

	The requests to the application are counted in 'requests'. An element that vanished behaves like in Pywinauto: its
	name is '', its control type and its automation id are None, reading its parent raises a COMError, and the search of
	its descendants emits a warning and finds nothing.
	"""

	requests = 0

	def __init__(self, name, control_type, parent=None, visible=True, left=0):
		self._name, self._control_type, self._parent = name, control_type, parent
		self.visible, self.left = visible, left
		self.children = []
		self.vanished = False
		if parent is not None:
			parent.children.append(self)

	def _read(self, value, value_if_vanished):
		_TreeElement.requests += 1
		return value_if_vanished if self.vanished else value

	@property
	def name(self):
		return self._read(self._name, "")

	@property
	def control_type(self):
		return self._read(self._control_type, None)

	@property
	def auto_id(self):
		return self._read(self._name + "_id", None)

	@property
	def parent(self):
		_TreeElement.requests += 1
		if self.vanished:
			raise core.COMError(-2147220991, "An event was unable to invoke any of the subscribers", None)
		return self._parent

	def descendants(self):
		"""Returns the descendants of the element in the order of the tree, with one request like FindAll."""
		_TreeElement.requests += 1
		if self.vanished:
			warnings.warn("Can't get elements due to COM error", RuntimeWarning)
			return []
		descendants, stack = [], list(reversed(self.children))
		while stack:
			element = stack.pop()
			descendants.append(element)
			stack.extend(reversed(element.children))
		return descendants

	def vanish(self):
		"""Removes the element and its descendants from the fake desktop, like a window that is closed."""
		self._parent.children.remove(self)
		for element in [self] + self.descendants():
			element.vanished = True


class _TreeWrapper:
	"""Stands for the Pywinauto wrapper of a _TreeElement."""

	def __init__(self, element_info):
		self.element_info = element_info

	def __eq__(self, other):
		return self.element_info is getattr(other, "element_info", other)

	def __hash__(self):
		return id(self.element_info)

	def is_visible(self):
		return self.element_info.visible

	def rectangle(self):
		return _FakeRectangle(self.element_info.left, 0, 50, 20)


def _tree_element_matches(element, name=None, name_re=None, control_type=None, visible=None):
	"""Returns True if an element of the fake desktop matches the criteria of a search of Pywinauto."""
	return (
		(name is None or element._name == name) and (name_re is None or re.match(name_re, element._name) is not None)
		and (control_type is None or element._control_type == control_type) and (not visible or element.visible))


class _FakeDesktop:
	"""
	Replaces the desktop of Pywinauto and its searches, in the tests of the searches in the UIPath blocks (backend
	'uia').

	It counts the searches of the windows of the desktop, and keeps the parents of the searches of elements.
	"""

	def __init__(self, monkeypatch):
		self.root = _TreeElement("Desktop", "Pane")
		self.window_searches = 0
		self.parents_searched = []
		monkeypatch.setattr(backends.get_backend("uia"), "desktop", self)
		monkeypatch.setattr(backends, "findwindows", self)
		monkeypatch.setattr(backends, "UIAWrapper", _TreeWrapper)

	def windows(self, active_only=False, handle=None, **criteria):
		"""Replaces Desktop.windows: returns the windows that match the criteria."""
		self.window_searches += 1
		_TreeElement.requests += 1
		return [_TreeWrapper(window) for window in self.root.children if _tree_element_matches(window, **criteria)]

	def find_elements(self, backend=None, parent=None, top_level_only=True, **criteria):
		"""Replaces findwindows.find_elements: returns the windows, or descendants of parent, that match criteria."""
		parent = getattr(parent, "element_info", parent)
		self.parents_searched.append(parent)
		if top_level_only or parent is None:
			_TreeElement.requests += 1
			elements = list(self.root.children)
		else:
			elements = parent.descendants()
		return [element for element in elements if _tree_element_matches(element, **criteria)]

	def element(self, names):
		"""Returns the element at the end of a path of names, like 'Calculator->->Number pad->One'."""
		element = self.root
		for name in names.split("->"):
			element = next(child for child in element.children if child._name == name)
		return element


@pytest.fixture
def desktop(monkeypatch):
	"""
	Replaces the desktop by a fake desktop: a Calculator window, with its buttons in two groups, and a Notepad window.

	The cache of 'find' is disabled, so that each call of 'find' searches the element.
	"""
	monkeypatch.setattr(PlayerSettings, "use_cache", False)
	monkeypatch.setattr(PlayerSettings, "keep_block_elements", True)
	monkeypatch.setattr(core, "native_window_handle", None)
	for name in (
			"last_parent_element_info", "last_parent_element_info_path", "last_top_level_parent", "last_parent_backend"):
		monkeypatch.setattr(core, name, None)
	fake_desktop = _FakeDesktop(monkeypatch)
	calculator = _TreeElement("Calculator", "Window", fake_desktop.root)
	custom = _TreeElement("", "Custom", calculator)
	number_pad = _TreeElement("Number pad", "Group", custom)
	for name in ("One", "Two", "Three"):
		_TreeElement(name, "Button", number_pad)
	operators = _TreeElement("Standard operators", "Group", custom)
	for name in ("Plus", "Equals"):
		_TreeElement(name, "Button", operators)
	_TreeElement("Untitled - Notepad", "Window", fake_desktop.root)
	return fake_desktop


def _names(wrappers):
	"""Returns the names of the elements of the wrappers."""
	return [wrapper.element_info._name for wrapper in wrappers]


def test_get_element_info_path_from_an_element_of_the_window(desktop):
	"""
	Tests that the path kept for the parent of the last element is used only for the paths from the same element.

	Before, the path of an element from its window was used for the path of its sibling from an element of the window.
	"""
	calculator, number_pad = desktop.element("Calculator"), desktop.element("Calculator->->Number pad")
	one, two = desktop.element("Calculator->->Number pad->One"), desktop.element("Calculator->->Number pad->Two")
	assert core.get_element_info_path(one, calculator) == "Calculator||Window->||Custom->Number pad||Group->One||Button"
	assert core.get_element_info_path(two, number_pad) == "Number pad||Group->Two||Button"
	assert core.get_element_info_path(two, calculator) == "Calculator||Window->||Custom->Number pad||Group->Two||Button"


def test_get_element_info_path_reads_the_ancestors_of_the_elements_of_a_parent_once(desktop):
	"""Tests that the names of the ancestors are not read again for the path of an element of the same parent."""
	calculator = desktop.element("Calculator")
	one, two = desktop.element("Calculator->->Number pad->One"), desktop.element("Calculator->->Number pad->Two")
	core.get_element_info_path(one, calculator)
	_TreeElement.requests = 0
	assert core.get_element_info_path(two, calculator) == "Calculator||Window->||Custom->Number pad||Group->Two||Button"
	assert _TreeElement.requests == 4  # the name, the control type and the parent of Two, and the id of its parent


def test_get_element_info_path_of_a_window_from_itself(desktop):
	"""
	Tests that the path of a window from itself does not change the path kept for the parent of the last element.

	Before, the path kept became the path of the window without its last character: the path of the next element of the
	same parent was wrong, and the element was not found.
	"""
	calculator = desktop.element("Calculator")
	one, two = desktop.element("Calculator->->Number pad->One"), desktop.element("Calculator->->Number pad->Two")
	core.get_element_info_path(one, calculator)
	assert core.get_element_info_path(calculator, calculator) == "Calculator||Window"
	assert core.get_element_info_path(two, calculator) == "Calculator||Window->||Custom->Number pad||Group->Two||Button"


def test_get_element_info_path_after_an_element_whose_name_has_a_path_separator(desktop):
	"""
	Tests the path of an element after the path of its sibling whose name has '->'.

	Before, the path kept for their parent ended with the beginning of the name of the sibling.
	"""
	calculator, number_pad = desktop.element("Calculator"), desktop.element("Calculator->->Number pad")
	arrow = _TreeElement("x->y", "Button", number_pad)
	two = desktop.element("Calculator->->Number pad->Two")
	path_of_arrow = "Calculator||Window->||Custom->Number pad||Group->x->y||Button"
	assert core.get_element_info_path(arrow, calculator) == path_of_arrow
	assert core.get_element_info_path(two, calculator) == "Calculator||Window->||Custom->Number pad||Group->Two||Button"


def test_find_elements_after_the_search_of_a_window_with_a_regular_expression(desktop):
	"""
	Tests the search of an element after the search of its window with a regular expression.

	Before, the search of the window changed the path kept for the parent of the last element found, and the next
	element of the same parent was not found.
	"""
	assert _names(core.find_elements("Calculator||Window->*->One||Button")) == ["One"]
	assert _names(core.find_elements("RegEx: Calc.*||Window")) == ["Calculator"]
	assert _names(core.find_elements("Calculator||Window->*->Two||Button")) == ["Two"]


def test_find_elements_in_searches_among_the_descendants_of_elements(desktop):
	"""Tests find_elements_in: the path begins with the children of the elements, and each element is found once."""
	custom, number_pad = desktop.element("Calculator->"), desktop.element("Calculator->->Number pad")
	assert _names(core.find_elements_in([number_pad], ["Two||Button"])) == ["Two"]
	assert core.find_elements_in([number_pad], ["Plus||Button"]) == []
	assert core.find_elements_in([custom], ["Two||Button"]) == []  # Two is not a child of the Custom element
	assert _names(core.find_elements_in([custom], ["*", "Two||Button"])) == ["Two"]
	assert _names(core.find_elements_in([custom, number_pad], ["*", "Two||Button"])) == ["Two"]
	assert _names(core.find_elements_in([custom], ["RegEx: .*||Group", "RegEx: T.*||Button"])) == ["Two", "Three"]
	assert _names(core.find_elements_in([custom], ["Number pad||Group", "*"])) == ["Number pad", "One", "Two", "Three"]


def test_find_elements_in_the_windows_given(desktop):
	"""Tests that find_elements does not search the windows of the desktop when they are given."""
	windows = core.get_window_candidates("Calculator||Window")
	assert _names(windows) == ["Calculator"]
	assert _names(core.find_elements("Calculator||Window->*->Two||Button", window_candidates=windows)) == ["Two"]
	assert core.find_elements("Calculator||Window->*->Two||Button", window_candidates=[]) == []
	assert desktop.window_searches == 1


# ---------------------------- elements kept for the UIPath blocks -----------------------------

def test_open_blocks(desktop):
	"""Tests the blocks around the search of a path: the path must begin with the path of the blocks."""
	with UIPath("Calculator||Window"):
		with UIPath("*->Number pad||Group"):
			window_key = (None, ("Calculator||Window",))
			number_pad_key = (None, ("Calculator||Window", "*->Number pad||Group"))
			assert player._open_blocks("Calculator||Window->*->Number pad||Group->One||Button") == [
				player._BlockLevel(window_key, 1, ["*", "Number pad||Group", "One||Button"], "Calculator||Window"),
				player._BlockLevel(number_pad_key, 3, ["One||Button"], "Number pad||Group")]
			assert player._open_blocks("Untitled - Notepad||Window->Text Editor||Edit") == []
			assert player._open_blocks("Calculator||Window->*->One||Button") == []
			assert player._open_blocks("Calculator||Window->*->Number pad||Group->One||Button~Absolute_UIPath") == []
			assert player._open_blocks("Calculator||Window->*->Number pad||Group->One||OCR_Text") == []
	assert player._open_blocks("Calculator||Window->*->Number pad||Group->One||Button") == []


def test_the_windows_of_a_block_are_searched_once(desktop):
	"""Tests that the windows of a 'with UIPath' block are searched by its first search only (issue #49)."""
	with UIPath("Calculator||Window"):
		assert player.find("*->One||Button").element_info is desktop.element("Calculator->->Number pad->One")
		assert player.find("*->Plus||Button").element_info is desktop.element("Calculator->->Standard operators->Plus")
		assert player.find().element_info is desktop.element("Calculator")
	assert desktop.window_searches == 1
	assert player._block_windows == {}


def test_the_windows_are_searched_at_each_search_without_keep_block_elements(desktop, monkeypatch):
	"""Tests that the windows are searched at each search when PlayerSettings.keep_block_elements is False."""
	monkeypatch.setattr(PlayerSettings, "keep_block_elements", False)
	with UIPath("Calculator||Window"):
		with UIPath("*->Number pad||Group"):
			assert player.find("One||Button").element_info is desktop.element("Calculator->->Number pad->One")
			assert player.find("Two||Button").element_info is desktop.element("Calculator->->Number pad->Two")
	assert desktop.window_searches == 2
	assert (player._block_windows, player._block_elements) == ({}, {})


def test_the_elements_of_a_block_are_searched_among_the_descendants_of_its_element(desktop):
	"""
	Tests that the element of an inner block is found among the ancestors of the first element found in the block, and
	that the next searches of the block are done among its descendants only (issue #49).
	"""
	number_pad = desktop.element("Calculator->->Number pad")
	with UIPath("Calculator||Window"):
		with UIPath("*->Number pad||Group"):
			player.find("One||Button")
			assert player._block_elements == {(None, ("Calculator||Window", "*->Number pad||Group")): [number_pad]}
			desktop.parents_searched.clear()
			assert player.find("Two||Button").element_info is desktop.element("Calculator->->Number pad->Two")
			assert desktop.parents_searched == [number_pad]
			assert player.find().element_info is number_pad
	assert desktop.window_searches == 1


def test_the_windows_and_the_elements_of_a_block_are_forgotten_at_its_end(desktop):
	"""Tests that the windows and the elements kept for a block are forgotten at the end of the block, and only them."""
	with UIPath("Calculator||Window"):
		player.find("*->One||Button")
		with UIPath("*->Number pad||Group"):
			player.find("Two||Button")
			assert list(player._block_elements) == [(None, ("Calculator||Window", "*->Number pad||Group"))]
		assert player._block_elements == {}
		with UIPath("Untitled - Notepad||Window", absolute_path=True):
			assert player.find().element_info is desktop.element("Untitled - Notepad")
			assert len(player._block_windows) == 2
		assert list(player._block_windows) == [(None, ("Calculator||Window",))]
		with UIPath("*->Number pad||Group"):
			player.find("Three||Button")
	assert (player._block_windows, player._block_elements) == ({}, {})
	assert desktop.window_searches == 2


def test_find_cache_clear_forgets_the_windows_and_the_elements_of_the_blocks(desktop):
	"""Tests that find_cache_clear forgets the windows and the elements kept for the blocks."""
	with UIPath("Calculator||Window"):
		with UIPath("*->Number pad||Group"):
			player.find("One||Button")
			player.find_cache_clear()
			assert (player._block_windows, player._block_elements) == ({}, {})
			player.find("Two||Button")
	assert desktop.window_searches == 2


def test_an_element_is_searched_in_the_desktop_when_the_window_of_its_block_vanished(desktop):
	"""
	Tests that an element is searched in the windows of the desktop again when the window kept for its block vanished:
	a dialog box closed and opened again, for example. No warning is emitted.
	"""
	dialog = _TreeElement("Dialog", "Window", desktop.root)
	_TreeElement("OK", "Button", dialog)
	with UIPath("Dialog||Window"):
		player.find("OK||Button")
		dialog.vanish()
		new_dialog = _TreeElement("Dialog", "Window", desktop.root)
		new_ok = _TreeElement("OK", "Button", new_dialog)
		with warnings.catch_warnings():
			warnings.simplefilter("error")
			assert player.find("OK||Button").element_info is new_ok
		assert player._block_windows == {(None, ("Dialog||Window",)): [_TreeWrapper(new_dialog)]}
	assert desktop.window_searches == 2


def test_an_element_is_searched_in_the_window_when_the_element_of_its_block_vanished(desktop):
	"""
	Tests that an element is searched in the window again when the element kept for its block vanished. The new element
	of the block is found among the ancestors of the element. No warning is emitted.
	"""
	with UIPath("Calculator||Window->*->Number pad||Group"):
		player.find("One||Button")
		desktop.element("Calculator->->Number pad").vanish()
		new_number_pad = _TreeElement("Number pad", "Group", desktop.element("Calculator->"))
		new_two = _TreeElement("Two", "Button", new_number_pad)
		with warnings.catch_warnings():
			warnings.simplefilter("error")
			assert player.find("Two||Button").element_info is new_two
		assert player._block_elements == {(None, ("Calculator||Window->*->Number pad||Group",)): [new_number_pad]}
	assert desktop.window_searches == 1


def test_an_element_that_is_not_in_the_element_of_its_block_is_searched_in_the_window(desktop):
	"""
	Tests an element that is not among the descendants of the element kept for its block: the path of the block matches
	several elements. It is searched in the window, and the other element of the block is kept too.
	"""
	number_pad = desktop.element("Calculator->->Number pad")
	operators = desktop.element("Calculator->->Standard operators")
	with UIPath("Calculator||Window->||Custom->RegEx: .*||Group"):
		assert player.find("One||Button").element_info is desktop.element("Calculator->->Number pad->One")
		assert player.find("Plus||Button").element_info is desktop.element("Calculator->->Standard operators->Plus")
		assert list(player._block_elements.values()) == [[number_pad, operators]]
		desktop.parents_searched.clear()
		assert player.find("Two||Button").element_info is desktop.element("Calculator->->Number pad->Two")
		assert desktop.parents_searched == [number_pad, operators]
	assert desktop.window_searches == 1


def test_the_element_of_an_inner_block_stays_the_same_when_the_name_of_its_window_changes(desktop):
	"""
	Tests that the element kept for an inner block is used until the end of the block, even if the name of its window
	changes. The searches in the window check the path from the window: like before, they find nothing.
	"""
	with UIPath("Calculator||Window"):
		with UIPath("*->Number pad||Group"):
			player.find("One||Button")
			desktop.element("Calculator")._name = "Calculator - renamed"
			assert player.find("Two||Button").element_info is desktop.element("Calculator - renamed->->Number pad->Two")
		assert player._search_elements(UIPath.get_full_path("*->Plus||Button"), one_element=True) == []


def test_an_element_is_found_with_the_new_title_of_its_window(desktop):
	"""
	Tests the searches after a change of the title of a window, and then of the name of a group: a path that gives the new
	name designates the element, like a regular expression that matches the two names.

	Before, the path kept for the parent of the last element found had the old name: after a click on the button "Next" of
	"Page 1", this button was not found in "Page 2".
	"""
	def find_one(window_path, group="Number pad"):
		with UIPath(window_path):
			return player.exists("||Custom->" + group + "||Group->One||Button", timeout=0.01)

	one = desktop.element("Calculator->->Number pad->One")
	assert find_one("Calculator||Window").element_info is one
	desktop.element("Calculator")._name = "Calculator - Scientific"
	assert find_one("Calculator - Scientific||Window").element_info is one
	assert find_one("RegEx: Calc.*||Window").element_info is one
	assert find_one("Calculator||Window") is None
	desktop.element("Calculator - Scientific->->Number pad")._name = "Keypad"
	assert find_one("RegEx: Calc.*||Window", "Keypad").element_info is one
	assert find_one("RegEx: Calc.*||Window", "Number pad") is None


def test_the_recorder_finds_an_element_after_a_change_of_the_title_of_its_window(desktop):
	"""
	Tests the searches of the Recorder when a click on a button changes the title of the window: this button and the next
	one, which have the same parent, are found with the new title.

	Before, they were not found: a click on the next button was recorded as a click on the last button found.
	"""
	from pywinauto_recorder import recorder
	recorder.find_elements.cache_clear()
	path = "||Window->||Custom->Number pad||Group->"
	assert _names(recorder.find_elements("Calculator" + path + "One||Button")) == ["One"]
	desktop.element("Calculator")._name = "Calculator - Scientific"
	assert _names(recorder.find_elements("Calculator - Scientific" + path + "One||Button")) == ["One"]
	assert _names(recorder.find_elements("Calculator - Scientific" + path + "Two||Button")) == ["Two"]
	recorder.find_elements.cache_clear()


def test_a_search_that_finds_nothing_changes_nothing_for_the_next_ones(desktop, monkeypatch):
	"""
	Tests the searches in a block after a change of the name of a group.

	The elements that have the same parent as the last one found are still found with the old name: the scripts of the
	Recorder may need it, because it writes the next clicks in the same block. A search that finds nothing does not change
	this, nor the search of a correction. And the elements are searched again only if a name changed.
	"""
	searches = []
	search = player._search_elements_once

	def counted_search(*args):
		searches.append(args)
		return search(*args)

	def number_of_searches(path):
		searches.clear()
		assert player._search_elements(UIPath.get_full_path(path), one_element=True) == []
		return len(searches)

	monkeypatch.setattr(player, "_search_elements_once", counted_search)
	monkeypatch.setattr(player, "_print_progress", lambda symbol: None)
	monkeypatch.setattr(time, "sleep", lambda seconds: None)
	group = "||Custom->Number pad||Group->"
	with UIPath("Calculator||Window"):
		assert player.find(group + "One||Button").element_info.name == "One"
		assert number_of_searches(group + "Four||Button") == 1
		desktop.element("Calculator->->Number pad")._name = "Keypad"
		assert number_of_searches(group + "Four||Button") == 2
		assert player.find(group + "Two||Button").element_info.name == "Two"
		with pytest.raises(FailedSearch, match="Suggestion"):
			player.find(group + "Thre||Button", timeout=0.01)
		assert player.find(group + "Three||Button").element_info.name == "Three"


def test_the_ancestors_of_an_element_that_vanished_are_not_kept(desktop):
	"""Tests that _keep_block_elements keeps nothing when the element vanished before its ancestors were read."""
	key = (None, ("Calculator||Window->*->Number pad||Group",))
	levels = [player._BlockLevel(key, 3, ["One||Button"], "Number pad||Group")]
	one = desktop.element("Calculator->->Number pad->One")
	one.vanished = True
	assert player._keep_block_elements(levels, _TreeWrapper(one)) is False
	assert player._block_elements == {}
	one.vanished = False
	assert player._keep_block_elements(levels, _TreeWrapper(one)) is True
	assert player._block_elements == {key: [desktop.element("Calculator->->Number pad")]}


def test_find_all_searches_all_the_windows_in_a_block(desktop):
	"""
	Tests that find_all searches all the windows that match the path in a block, like the [] operator: the windows kept
	for the block are used to search a unique element only.
	"""
	with UIPath("Calculator||Window"):
		one = player.find("*->One||Button").element_info
		second_calculator = _TreeElement("Calculator", "Window", desktop.root)
		second_one = _TreeElement("One", "Button", second_calculator, left=100)
		assert [wrapper.element_info for wrapper in player.find_all("*->One||Button")] == [one, second_one]
		assert player.find("*->One||Button#[0,1]").element_info is second_one
		# the windows kept for the block were found by its first search
		assert player.find("*->One||Button").element_info is one
	assert desktop.window_searches == 3


@pytest.mark.parametrize("blocks, paths", [
	(["Calculator||Window"], ["*->One||Button", "*->Plus||Button", None, "||Custom->Number pad||Group->Two||Button"]),
	(["Calculator||Window", "*->Number pad||Group"], ["One||Button", "Two||Button", None, "Three||Button"]),
	(["Calculator||Window", "||Custom"],
		["Number pad||Group->One||Button", "*->Equals||Button", "Number pad||Group", None]),
	(["Calculator||Window->||Custom", "Standard operators||Group"], ["Plus||Button", "Equals||Button", None]),
	(["RegEx: Calc.*||Window", "*->RegEx: .*||Group"], ["One||Button", "Plus||Button", "RegEx: T.*||Button", None]),
	(["Calculator||Window->*"], ["Number pad||Group->Three||Button", "Plus||Button", "*->Two||Button"]),
	(["Calculator||Window->||Custom->Number pad||Group"], ["One||Button", "*->Three||Button", "RegEx: T.*||Button"]),
	(["Twin||Window"], ["A||Button", "B||Button", "A||Button"]),
])
def test_the_elements_kept_for_the_blocks_give_the_elements_of_all_the_windows(desktop, monkeypatch, blocks, paths):
	"""Tests that the searches in blocks find the same elements with or without the elements kept for the blocks."""
	for button in ("A", "B"):
		_TreeElement(button, "Button", _TreeElement("Twin", "Window", desktop.root))

	def search_paths():
		results = []
		with contextlib.ExitStack() as stack:
			for block in blocks:
				stack.enter_context(UIPath(block))
			for path in paths:
				elements = player._search_elements(UIPath.get_full_path(path), one_element=True)
				results.append([element.element_info for element in elements])
		return results

	results = search_paths()
	window_searches = desktop.window_searches
	assert all(results)
	monkeypatch.setattr(PlayerSettings, "keep_block_elements", False)
	assert search_paths() == results
	assert window_searches < desktop.window_searches - window_searches


################################################################################################
#                                     Tests of the backends                                    #
################################################################################################

def test_get_backend():
	"""Tests the backends of Pywinauto Recorder: uia by default, win32, and a clear error for another name."""
	assert backends.get_backend() is backends.get_backend("uia")
	assert backends.get_backend("win32").name == "win32"
	assert backends.backend_names() == ["uia", "win32"]
	with pytest.raises(ValueError, match="The backend 'qt6' does not exist: the backends are 'uia', 'win32'."):
		backends.get_backend("qt6")


def test_backend_of():
	"""Tests that the backend of an element is the backend of pywinauto of its wrapper, else the default backend."""
	assert backends.backend_of(types.SimpleNamespace(backend=types.SimpleNamespace(name="win32"))) is \
		backends.get_backend("win32")
	assert backends.backend_of(types.SimpleNamespace(backend=types.SimpleNamespace(name="uia"))) is \
		backends.get_backend("uia")
	assert backends.backend_of(object()) is backends.get_backend("uia")
	# The element_info objects of win32, like the elements kept for the UIPath blocks
	assert backends.backend_of(backends.Win32ElementInfo(5)) is backends.get_backend("win32")


def test_backend_prefix_of_the_paths():
	"""
	Tests the prefix of the paths searched with another backend than uia, the default backend: the name of the
	backend and '::' begin the path.
	"""
	assert core.split_backend_prefix("win32::Device Manager||MMCMainFrame->*->||TreeView") == \
		("win32", "Device Manager||MMCMainFrame->*->||TreeView")
	assert core.split_backend_prefix("Calculator||Window->One||Button") == ("uia", "Calculator||Window->One||Button")
	assert core.split_backend_prefix("win32:Title||Window") == ("uia", "win32:Title||Window")
	assert core.split_backend_prefix("") == ("uia", "")
	assert core.add_backend_prefix("Device Manager||MMCMainFrame", "win32") == "win32::Device Manager||MMCMainFrame"
	assert core.add_backend_prefix("win32::Device Manager||MMCMainFrame", "win32") == \
		"win32::Device Manager||MMCMainFrame"
	assert core.add_backend_prefix("win32::Device Manager||MMCMainFrame", None) == "win32::Device Manager||MMCMainFrame"
	assert core.add_backend_prefix("Calculator||Window", "uia") == "Calculator||Window"
	assert core.add_backend_prefix("Calculator||Window", None) == "Calculator||Window"
	with pytest.raises(ValueError, match="of the backend 'win32' is used with the backend 'uia'"):
		core.add_backend_prefix("win32::Device Manager||MMCMainFrame", "uia")
	with pytest.raises(ValueError, match="The backend 'qt6' does not exist"):
		core.add_backend_prefix("Calculator||Window", "qt6")


def test_uipath_with_a_backend():
	"""Tests that a UIPath block gives its backend to the paths of the blocks nested in it, and to the functions."""
	with UIPath("Device Manager||MMCMainFrame", backend="win32"):
		assert UIPath.get_full_path() == "win32::Device Manager||MMCMainFrame"
		assert UIPath.get_full_path("*->||TreeView") == "win32::Device Manager||MMCMainFrame->*->||TreeView"
		assert UIPath.get_full_path("*->||TreeView", "win32") == "win32::Device Manager||MMCMainFrame->*->||TreeView"
		with UIPath("*->||MMCChildFrm"):
			assert UIPath.get_full_path("||TreeView") == "win32::Device Manager||MMCMainFrame->*->||MMCChildFrm->||TreeView"
		with UIPath("*->||MMCChildFrm", backend="win32"):
			assert UIPath.get_full_path() == "win32::Device Manager||MMCMainFrame->*->||MMCChildFrm"
		# A path that ends with '~Absolute_UIPath' has its own backend: uia by default
		assert UIPath.get_full_path("Other||Window->OK||Button~Absolute_UIPath") == \
			"Other||Window->OK||Button~Absolute_UIPath"
		assert UIPath.get_full_path("Other||Dialog->OK||Button~Absolute_UIPath", "win32") == \
			"win32::Other||Dialog->OK||Button~Absolute_UIPath"
		with UIPath("Calculator||Window", absolute_path=True):
			assert UIPath.get_full_path("One||Button") == "Calculator||Window->One||Button"
		assert UIPath.get_full_path() == "win32::Device Manager||MMCMainFrame"
	with UIPath("Calculator||Window"):
		with UIPath("Device Manager||MMCMainFrame", absolute_path=True, backend="win32"):
			assert UIPath.get_full_path("*->||TreeView") == "win32::Device Manager||MMCMainFrame->*->||TreeView"
		assert UIPath.get_full_path("One||Button") == "Calculator||Window->One||Button"
	# Outside the blocks, the path has the backend given to the function, uia by default
	assert UIPath.get_full_path("Device Manager||MMCMainFrame", "win32") == "win32::Device Manager||MMCMainFrame"
	assert UIPath.get_full_path("Calculator||Window") == "Calculator||Window"
	assert UIPath.get_full_path() == ""


def test_uipath_with_a_wrong_backend():
	"""
	Tests the errors of the backends of UIPath: an unknown backend, a backend without path, and a backend that is not
	the backend of the blocks around a relative path. The path of the blocks does not change.
	"""
	with pytest.raises(ValueError, match="The backend 'qt6' does not exist"):
		UIPath("Calculator||Window", backend="qt6")
	with pytest.raises(ValueError, match="The backend 'win32' of a UIPath block is given without a path."):
		UIPath(backend="win32")
	with UIPath("Calculator||Window"):
		with pytest.raises(ValueError, match="The backend 'win32' is not the backend 'uia' of the UIPath blocks"):
			with UIPath("*->Number pad||Group", backend="win32"):
				pass
		assert UIPath.get_full_path() == "Calculator||Window"
		with pytest.raises(ValueError, match="The backend 'win32' is not the backend 'uia' of the UIPath blocks"):
			UIPath.get_full_path("*->One||Button", "win32")
	with UIPath("Device Manager||MMCMainFrame", backend="win32"):
		with pytest.raises(ValueError, match="The backend 'uia' is not the backend 'win32' of the UIPath blocks"):
			player.find("*->||TreeView", backend="uia")
	assert UIPath.get_full_path() == ""
	assert UIPath._stack == []


class _FakeElementOfASearch:
	"""Stands for the element found by the fake searches of _FakeSearches."""
	handle = 42

	def rectangle(self):
		return types.SimpleNamespace(mid_point=lambda: (50, 50), width=lambda: 100, height=lambda: 100)

	def is_enabled(self):
		return True

	def is_visible(self):
		return True


class _FakeSearches:
	"""
	Replaces the searches of the player (_find, _cached_find and find_elements), the mouse and the keyboard: 'paths' is
	the list of the full paths searched.
	"""

	def __init__(self, monkeypatch):
		self.paths = []
		self.element = _FakeElementOfASearch()
		monkeypatch.setattr(player, "_find", self.search)
		monkeypatch.setattr(player, "_cached_find", self.search)
		monkeypatch.setattr(player, "find_elements", lambda full_element_path: [self.search(full_element_path)])
		monkeypatch.setattr(player, "win32api_GetCursorPos", lambda: (50, 50))
		monkeypatch.setattr(player, "win32api_GetSystemMetrics", lambda index: (1920, 1080)[index])
		monkeypatch.setattr(player, "win32api_mouse_event", lambda *args: None)
		monkeypatch.setattr(player, "_win32api_mouse_click", lambda *args: None)
		monkeypatch.setattr(player, "wait_is_ready_try1", lambda *args, **kwargs: None)
		monkeypatch.setattr(player, "send_keys", lambda *args, **kwargs: None)
		monkeypatch.setattr(player, "win32gui_GetWindowRect", lambda handle: (0, 0, 100, 100))
		monkeypatch.setattr(player, "win32gui_MoveWindow", lambda *args: None)
		monkeypatch.setattr(time, "sleep", lambda seconds: None)

	def search(self, full_element_path, *args, **kwargs):
		self.paths.append(full_element_path)
		return self.element


def test_the_functions_of_the_player_search_with_the_backend(monkeypatch):
	"""Tests that the functions of the player that search an element give their backend to the search."""
	searches = _FakeSearches(monkeypatch)
	path = "Device Manager||MMCMainFrame->*->||TreeView"
	player.find(path, backend="win32")
	player.exists(path, backend="win32")
	player.find_all(path, backend="win32", timeout=0.01)
	player.move(path, duration=0, backend="win32")
	player.click(path, duration=0, backend="win32")
	player.click(path, duration=0, wait_ready=False, backend="win32")
	player.right_click(path, duration=0, backend="win32")
	player.double_click(path, duration=0, backend="win32")
	player.set_text(path, "text", duration=0, backend="win32")
	player.set_combobox(path, "value", duration=0, backend="win32")
	player.drag_and_drop(path, path, duration=0, backend="win32")
	player.move_window("Device Manager||MMCMainFrame", backend="win32")
	assert len(searches.paths) == 13
	assert all(full_path.startswith("win32::Device Manager||MMCMainFrame") for full_path in searches.paths)


def test_the_functions_of_the_player_search_with_the_backend_of_the_blocks(monkeypatch):
	"""Tests that a path relative to the UIPath blocks is searched with their backend, and that uia does not change."""
	searches = _FakeSearches(monkeypatch)
	with UIPath("Device Manager||MMCMainFrame", backend="win32"):
		player.click("*->||TreeView", duration=0)
		player.find()
		with UIPath("Calculator||Window", absolute_path=True):
			player.click("One||Button", duration=0)
	player.click("Calculator||Window->One||Button", duration=0)
	assert searches.paths == [
		"win32::Device Manager||MMCMainFrame->*->||TreeView",
		"win32::Device Manager||MMCMainFrame",
		"Calculator||Window->One||Button",
		"Calculator||Window->One||Button"]


def test_find_with_a_wrapper_searches_with_its_backend(monkeypatch):
	"""Tests that a wrapper given instead of a path is searched again with its own backend."""
	searches = _FakeSearches(monkeypatch)
	monkeypatch.setattr(player, "get_wrapper_path", lambda wrapper: "win32::Device Manager||MMCMainFrame")
	player.find(object())
	assert searches.paths == ["win32::Device Manager||MMCMainFrame"]


# ------------------------------------- backend win32 -------------------------------------

_DESKTOP_HANDLE = 0x10010


class _FakeWin32Window:
	"""A window of _FakeWin32Desktop."""

	def __init__(self, handle, text, class_name, friendly_class, parent, rect, owner=None, visible=True, enabled=True,
	             transparent_to_the_mouse=False, pid=4321):
		self.handle, self.text, self.class_name, self.friendly_class = handle, text, class_name, friendly_class
		self.parent, self.owner, self.rect, self.pid = parent, owner, rect, pid
		self.visible, self.enabled, self.transparent_to_the_mouse = visible, enabled, transparent_to_the_mouse
		self.destroyed = False
		self.children = []  # in the Z order
		self.tree_roots = None  # the roots of a tree view: _FakeTreeViewItem objects


class _FakeWindowInfo:
	"""The element_info of a window of _FakeWin32Desktop."""
	desktop = None

	def __init__(self, handle=None):
		self.handle = _DESKTOP_HANDLE if handle is None else handle

	def _window(self):
		return self.desktop.windows.get(self.handle)

	@property
	def name(self):
		window = self._window()
		return window.text if window else ""

	rich_text = name

	@property
	def class_name(self):
		window = self._window()
		return window.class_name if window else ""

	@property
	def process_id(self):
		return self._window().pid

	@property
	def visible(self):
		window = self._window()
		return bool(window and window.visible and not window.destroyed)

	@property
	def enabled(self):
		window = self._window()
		return bool(window and window.enabled)

	@property
	def control_type(self):
		self.desktop.forbidden_reads.append((self.handle, "control_type"))
		return ""

	@property
	def auto_id(self):
		self.desktop.forbidden_reads.append((self.handle, "auto_id"))
		return ""

	@property
	def top_level_parent(self):
		"""Like ElementInfo.top_level_parent of pywinauto 1.0: the ancestor whose parent is the desktop."""
		parent = self.parent
		if parent and parent != self.__class__():
			return parent.top_level_parent
		return self

	def __eq__(self, other):
		return self.handle == getattr(other, "handle", other)

	def __ne__(self, other):
		return not self == other

	def __repr__(self):
		return "<element_info " + str(self.handle) + ">"


class _FakeHwndElementInfo(_FakeWindowInfo):
	"""Like HwndElementInfo of pywinauto: the parent of a top level window is its owner (GetParent)."""

	@property
	def parent(self):
		window = self._window()
		if window is None or window.parent is None:
			return None
		if window.parent == _DESKTOP_HANDLE:
			return _FakeHwndElementInfo(window.owner) if window.owner else None
		return _FakeHwndElementInfo(window.parent)


class _FakeWin32ElementInfo(_FakeWindowInfo):
	"""Replaces backends.Win32ElementInfo: the parent of a window is the window that contains it (GA_PARENT)."""

	@property
	def parent(self):
		window = self._window()
		if window is None or window.parent is None:
			return None
		return _FakeWin32ElementInfo(window.parent)


class _FakeHwndWrapper:
	"""
	Replaces HwndWrapper: the wrapper of a window, with parent() and top_level_parent() of BaseWrapper in pywinauto 1.0,
	given by its element_info.
	"""
	backend = types.SimpleNamespace(name="win32")
	desktop = None

	def __init__(self, element_info):
		window = self.desktop.windows.get(element_info.handle)
		if window is None or window.destroyed:
			raise RuntimeError("Invalid window handle: " + str(element_info.handle))  # like InvalidWindowHandle
		self.element_info = element_info
		self.handle = element_info.handle
		if window.tree_roots is not None:
			self.roots = lambda: list(window.tree_roots)  # like TreeViewWrapper.roots

	def friendly_class_name(self):
		return self.desktop.windows[self.handle].friendly_class

	def parent(self):
		parent = self.element_info.parent
		return _FakeHwndWrapper(parent) if parent else None

	def top_level_parent(self):
		return _FakeHwndWrapper(self.element_info.top_level_parent)

	def rectangle(self):
		left, top, right, bottom = self.desktop.windows[self.handle].rect
		return types.SimpleNamespace(
			left=left, top=top, right=right, bottom=bottom, mid_point=lambda: ((left + right) // 2, (top + bottom) // 2),
			width=lambda: right - left, height=lambda: bottom - top)

	def is_enabled(self):
		return self.element_info.enabled

	def is_visible(self):
		return self.element_info.visible

	def __eq__(self, other):
		return self.element_info == getattr(other, "element_info", other)

	def __ne__(self, other):
		return not self == other

	def __hash__(self):
		return hash(self.handle)

	def __repr__(self):
		return "<wrapper " + str(self.handle) + ">"


class _FakeTreeViewItem:
	"""An item of the tree view of _FakeWin32Desktop, like common_controls._treeview_element of pywinauto."""

	def __init__(self, desktop, text, children=(), lazy=False, never_visible=False):
		self.desktop, self._text, self._children = desktop, text, list(children)
		self.lazy, self.never_visible = lazy, never_visible  # lazy: the children are created by expand()
		self.expanded = False
		self.shown = False

	def text(self):
		return self._text

	def children(self):
		return [] if self.lazy and not self.expanded else list(self._children)

	def expand(self):
		self.expanded = True
		self.desktop.tree_events.append(("expand", self._text))
		return self

	def ensure_visible(self):
		self.shown = not self.never_visible
		self.desktop.tree_events.append(("ensure_visible", self._text))
		return self

	def client_rect(self):
		"""The rectangle of the text, in the client area of the tree view: None until ensure_visible."""
		self.desktop.tree_events.append(("client_rect", self._text))
		if not self.shown:
			return None
		top = 18 * self.desktop.tree_rows.index(self)
		return types.SimpleNamespace(left=20, top=top, right=20 + 8 * len(self._text), bottom=top + 16)

	def click(self, button="left", double=False):
		self.desktop.tree_events.append(("click", self._text, button, double))


class _FakeWin32Desktop:
	"""
	Replaces the windows of Windows, and the classes of pywinauto that read them, in the tests of the backend win32.

	The device manager has a tree view in an MDI child. Its dialog box "Propriétés" is a top level window owned by its
	main window: GetParent gives the main window. Two windows of Notepad have the same title. The control type and the
	automation id of win32 must never be read: 'forbidden_reads' lists the reads. The cache of 'find' is disabled, and
	the elements of the UIPath blocks are kept.
	"""

	def __init__(self, monkeypatch):
		self.windows = {}
		self.forbidden_reads = []
		self.searches = []
		self.client_points = []
		self.add(_DESKTOP_HANDLE, "", "#32769", "", None, (0, 0, 1920, 1080))
		self.add(200, "Propriétés", "#32770", "Dialog", _DESKTOP_HANDLE, (300, 200, 700, 600), owner=100)
		self.add(201, "OK", "Button", "Button", 200, (500, 550, 580, 580))
		self.add(202, "Activer", "Button", "CheckBox", 200, (320, 300, 450, 320))
		self.add(203, "texte tapé", "Edit", "Edit", 200, (320, 340, 680, 360))
		self.add(204, "Étiquette", "Static", "Static", 200, (320, 380, 450, 400), transparent_to_the_mouse=True)
		self.add(205, "Désactivée", "Button", "CheckBox", 200, (320, 420, 450, 440), enabled=False)
		self.add(206, "Cachée", "Button", "Button", 200, (320, 460, 450, 480), visible=False)
		self.add(100, "Gestionnaire de périphériques", "MMCMainFrame", "MMCMainFrame", _DESKTOP_HANDLE,
		         (100, 100, 900, 700))
		self.add(101, "", "MDIClient", "MDIClient", 100, (110, 150, 890, 690))
		self.add(102, "", "MMCChildFrm", "MMCChildFrm", 101, (110, 150, 890, 690))
		self.add(103, "", "SysTreeView32", "TreeView", 102, (120, 160, 880, 680))
		self.add(104, "", "ToolbarWindow32", "Toolbar", 100, (100, 120, 900, 150))
		self.add(300, "Sans titre - Bloc-notes", "Notepad", "Notepad", _DESKTOP_HANDLE, (0, 0, 400, 300), pid=777)
		self.add(301, "", "Edit", "Edit", 300, (0, 30, 400, 300), pid=777)
		self.add(400, "Sans titre - Bloc-notes", "Notepad", "Notepad", _DESKTOP_HANDLE, (500, 0, 900, 300), pid=778)
		self.add(401, "", "Edit", "Edit", 400, (500, 30, 900, 300), pid=778)
		self.tree_events = []
		self.tree_rows = []
		self.windows[103].tree_roots = [self.tree_item("PC-DE-TEST", [
			self.tree_item("Cartes réseau", [
				self.tree_item("Intel(R) Ethernet Connection I219-LM"), self.tree_item("WAN Miniport (IP)")]),
			self.tree_item("Moniteurs", [
				self.tree_item("Moniteur PnP générique"), self.tree_item("Moniteur PnP générique")]),
			self.tree_item("Processeurs", [self.tree_item("Intel(R) Core(TM) i7-8650U")], lazy=True),
			self.tree_item("Caché", never_visible=True)])]
		for cls in (_FakeWindowInfo, _FakeHwndWrapper):
			monkeypatch.setattr(cls, "desktop", self)
		monkeypatch.setattr(backends, "Win32ElementInfo", _FakeWin32ElementInfo)
		monkeypatch.setattr(backends, "HwndElementInfo", _FakeWindowInfo)
		monkeypatch.setattr(backends, "HwndWrapper", _FakeHwndWrapper)
		monkeypatch.setattr(backends, "findwindows", self)
		monkeypatch.setattr(backends, "win32gui", types.SimpleNamespace(
			WindowFromPoint=self.window_from_point, ScreenToClient=self.screen_to_client,
			ChildWindowFromPointEx=self.child_window_from_point_ex, IsWindow=self.is_window,
			ClientToScreen=self.client_to_screen))
		monkeypatch.setattr(PlayerSettings, "use_cache", False)
		monkeypatch.setattr(PlayerSettings, "keep_block_elements", True)
		for name in ("last_parent_element_info", "last_parent_element_info_path", "last_top_level_parent",
		             "last_parent_backend"):
			monkeypatch.setattr(core, name, None)
		monkeypatch.setattr(core, "native_window_handle", None)
		monkeypatch.setattr(core, "core_settings", core.CoreSettings())

	def tree_item(self, text, children=(), **options):
		item = _FakeTreeViewItem(self, text, children, **options)
		self.tree_rows.append(item)  # a row of its own for each item, which gives the top of its rectangle
		return item

	def client_to_screen(self, handle, point):
		left, top, _, _ = self.windows[handle].rect
		return point[0] + left, point[1] + top

	def add(self, handle, text, class_name, friendly_class, parent, rect, **options):
		self.windows[handle] = _FakeWin32Window(handle, text, class_name, friendly_class, parent, rect, **options)
		if parent is not None:
			self.windows[parent].children.append(handle)

	def descendants(self, handle):
		"""The descendants of a window, as EnumChildWindows gives them."""
		result = []
		for child in self.windows[handle].children:
			result += [child] + self.descendants(child)
		return result

	def find_elements(self, name=None, name_re=None, top_level_only=True, visible=None, enabled=None,
	                  active_only=False, handle=None, parent=None, backend=None, **others):
		"""
		Like findwindows.find_elements of pywinauto 1.0 for the backend win32: the windows are filtered by visible or
		enabled only when these criteria are given.
		"""
		parent_handle = getattr(getattr(parent, "element_info", parent), "handle", None)
		self.searches.append(dict(backend=backend, name=name, name_re=name_re, top_level_only=top_level_only,
		                          visible=visible, handle=handle, parent=parent_handle, others=others))
		assert backend == "win32"
		assert "control_type" not in others, "a control type is given to the search of win32"
		if handle is not None:
			return [_FakeHwndElementInfo(handle)]
		if top_level_only:
			handles = self.windows[_DESKTOP_HANDLE].children
		else:
			handles = self.descendants(parent_handle)
		elements = [_FakeHwndElementInfo(h) for h in handles]
		if name is not None:
			elements = [e for e in elements if e.rich_text == name]
		elif name_re is not None:
			elements = [e for e in elements if re.match(name_re, e.rich_text)]
		if visible:
			elements = [e for e in elements if e.visible]
		if enabled:
			elements = [e for e in elements if e.enabled]
		return elements

	def is_window(self, handle):
		"""IsWindow: False for a window destroyed."""
		window = self.windows.get(handle)
		return window is not None and not window.destroyed

	def contains(self, handle, x, y):
		left, top, right, bottom = self.windows[handle].rect
		return left <= x < right and top <= y < bottom

	def window_from_point(self, point):
		"""WindowFromPoint: the deepest visible and enabled window at the point, without the statics."""
		handle = _DESKTOP_HANDLE
		while True:
			for child in self.windows[handle].children:
				window = self.windows[child]
				if (window.visible and window.enabled and not window.transparent_to_the_mouse
						and self.contains(child, *point)):
					handle = child
					break
			else:
				return handle

	def screen_to_client(self, handle, point):
		left, top, _, _ = self.windows[handle].rect
		return point[0] - left, point[1] - top

	def child_window_from_point_ex(self, handle, client_point, flags):
		"""ChildWindowFromPointEx: the first child at the point, in the client coordinates of the window."""
		self.client_points.append((handle, client_point, flags))
		left, top, _, _ = self.windows[handle].rect
		x, y = client_point[0] + left, client_point[1] + top
		if not self.contains(handle, x, y):
			return 0
		for child in self.windows[handle].children:
			if flags & 0x0001 and not self.windows[child].visible:
				continue
			if self.contains(child, x, y):
				return child
		return handle


@pytest.fixture
def win32_desktop(monkeypatch):
	"""Replaces the windows of Windows for the backend win32 (see _FakeWin32Desktop)."""
	player.find_cache_clear()
	fake_desktop = _FakeWin32Desktop(monkeypatch)
	yield fake_desktop
	player.find_cache_clear()
	assert fake_desktop.forbidden_reads == []


def _handles(wrappers):
	return [wrapper.handle for wrapper in wrappers]


def _wrap_win32(handle):
	return backends.get_backend("win32").wrap(_FakeHwndElementInfo(handle))


def test_win32_element_info_parent(monkeypatch):
	"""
	Tests that the parent of a window is the window that contains it (GetAncestor with GA_PARENT): the desktop for a
	top level window, never its owner. The parent of the desktop is None.
	"""
	ancestors = {201: 200, 200: _DESKTOP_HANDLE, _DESKTOP_HANDLE: 0}
	monkeypatch.setattr(backends, "_get_ancestor", lambda handle, flag: flag == 1 and ancestors.get(handle, 0))
	parent = backends.Win32ElementInfo(201).parent
	assert isinstance(parent, backends.Win32ElementInfo) and parent.handle == 200
	assert backends.Win32ElementInfo(200).parent.handle == _DESKTOP_HANDLE
	assert backends.Win32ElementInfo(_DESKTOP_HANDLE).parent is None
	assert backends.Win32ElementInfo(999).parent is None  # a destroyed window


def test_win32_paths_of_the_elements(win32_desktop):
	"""
	Tests the paths of win32: the prefix of the backend, the friendly classes of pywinauto, and the dialog box at the
	beginning of the paths of its elements, not its owner.
	"""
	assert core.get_wrapper_path(_wrap_win32(201)) == "win32::Propriétés||Dialog->OK||Button"
	assert core.get_wrapper_path(_wrap_win32(202)) == "win32::Propriétés||Dialog->Activer||CheckBox"
	assert core.get_wrapper_path(_wrap_win32(203)) == "win32::Propriétés||Dialog->texte tapé||Edit"
	assert core.get_wrapper_path(_wrap_win32(103)) == \
		"win32::Gestionnaire de périphériques||MMCMainFrame->||MDIClient->||MMCChildFrm->||TreeView"
	assert core.get_wrapper_path(_wrap_win32(100)) == "win32::Gestionnaire de périphériques||MMCMainFrame"


def test_win32_from_point(win32_desktop):
	"""
	Tests the element at a point: a static text or a disabled checkbox is found in the window given by WindowFromPoint,
	with the client coordinates of this window. A hidden window is not found.
	"""
	win32 = backends.get_backend("win32")
	assert win32.from_point(140, 200).handle == 103  # the tree view
	assert win32.from_point(530, 560).handle == 201  # the button OK of the dialog box, above its owner
	assert win32_desktop.window_from_point((330, 390)) == 200
	assert win32.from_point(330, 390).handle == 204  # the static text
	assert win32.from_point(330, 430).handle == 205  # the disabled checkbox
	assert (200, (30, 230), 0x0005) in win32_desktop.client_points
	assert win32.from_point(330, 470).handle == 200  # the hidden button is not found
	assert isinstance(win32.from_point(330, 430).element_info, _FakeWin32ElementInfo)


def test_win32_find_elements(win32_desktop):
	"""Tests the searches of core with the paths of win32."""
	assert _handles(core.find_elements("win32::Propriétés||Dialog->OK||Button")) == [201]
	assert _handles(core.find_elements("win32::Propriétés||Dialog->Activer||CheckBox")) == [202]
	assert core.find_elements("win32::Propriétés||Dialog->Activer||Button") == []
	assert _handles(core.find_elements("win32::Propriétés||Dialog->RegEx: .*||CheckBox")) == [202, 205]
	assert _handles(core.find_elements("win32::Propriétés||Dialog")) == [200]
	assert _handles(core.find_elements("win32::Gestionnaire de périphériques||MMCMainFrame->*->||TreeView")) == [103]
	assert _handles(core.find_elements("win32::RegEx: Gestionnaire.*||MMCMainFrame->*->||TreeView")) == [103]
	assert _handles(core.find_elements("win32::*->||TreeView")) == [103]
	assert _handles(core.find_elements("win32::Sans titre - Bloc-notes||Notepad->||Edit")) == [301, 401]
	assert _handles(core.find_elements("win32::Sans titre - Bloc-notes||Notepad->||Edit", window_handle=400)) == [401]
	assert _handles(core.find_elements("win32::Propriétés||Dialog->*")) == [201, 202, 203, 204, 205]
	# An element of the dialog box is not searched in its owner
	assert core.find_elements("win32::Gestionnaire de périphériques||MMCMainFrame->*->OK||Button") == []
	# The searches of win32 never give a control type to pywinauto, and the windows of all types are searched. The
	# elements are searched visible, the windows visible or not.
	assert all(search["others"] == {} for search in win32_desktop.searches)
	assert {(search["top_level_only"], search["visible"]) for search in win32_desktop.searches} == \
		{(True, None), (False, True)}


def test_win32_recorded_paths_are_found_again(win32_desktop):
	"""Tests that the path of each visible window finds this window alone, in its top level window."""
	for handle, window in win32_desktop.windows.items():
		if handle == _DESKTOP_HANDLE or not window.visible:
			continue
		path = core.get_wrapper_path(_wrap_win32(handle))
		top_level_window = _wrap_win32(handle).top_level_parent().handle
		assert _handles(core.find_elements(path, window_handle=top_level_window)) == [handle], path


def test_win32_destroyed_window(win32_desktop):
	"""Tests that a window destroyed during a search has no path and is not found."""
	win32_desktop.windows[203].destroyed = True
	assert core.get_element_info_path(
		_FakeWin32ElementInfo(203), _FakeWin32ElementInfo(200), backends.get_backend("win32")) == ""
	assert _handles(core.find_elements("win32::Propriétés||Dialog->*")) == [201, 202, 204, 205]


def test_win32_does_not_use_the_path_of_a_parent_of_uia(win32_desktop):
	"""
	Tests the path of the parent of the last element: it is not kept for win32, and the path kept for uia is not used
	for win32. The automation id of win32 is not read.
	"""
	uia = backends.get_backend("uia")
	window = _TreeElement("Propriétés", "Window")
	group = _TreeElement("Groupe", "Group", window)
	assert core.get_element_info_path(_TreeElement("A", "Button", group), window, uia) == \
		"Propriétés||Window->Groupe||Group->A||Button"
	win32 = backends.get_backend("win32")
	assert core.get_element_info_path(_FakeWin32ElementInfo(201), _FakeWin32ElementInfo(200), win32) == \
		"Propriétés||Dialog->OK||Button"
	assert core.get_element_info_path(_FakeWin32ElementInfo(202), _FakeWin32ElementInfo(200), win32) == \
		"Propriétés||Dialog->Activer||CheckBox"
	assert core.get_element_info_path(_TreeElement("B", "Button", group), window, uia) == \
		"Propriétés||Window->Groupe||Group->B||Button"


def test_win32_find_in_a_uipath_block(win32_desktop, monkeypatch):
	"""Tests the player with the backend win32: the elements of a UIPath block are searched with its backend."""
	monkeypatch.setattr(time, "sleep", lambda seconds: None)
	with UIPath("Gestionnaire de périphériques||MMCMainFrame", backend="win32"):
		assert player.find("*->||TreeView").handle == 103
		assert player.find().handle == 100
		assert player.exists("*->OK||Button", timeout=0) is None
	with UIPath("Propriétés||Dialog", backend="win32"):
		assert player.find("RegEx: .*||CheckBox#[1,0]").handle == 205
		assert _handles(player.find_all("RegEx: .*||CheckBox", timeout=0.01)) == [202, 205]
	assert player.find("Propriétés||Dialog->OK||Button", backend="win32").handle == 201


def test_win32_elements_kept_for_the_uipath_blocks(win32_desktop):
	"""
	Tests the elements kept for the UIPath blocks with the backend win32: the next search in a nested block is done
	among the descendants of the element of the block, with the backend win32. When this element is destroyed, the
	search is done in the window of the outer block, and the new element of the block is kept.
	"""

	def searches_of_the_next_find(handle):
		first_search = len(win32_desktop.searches)
		assert player.find("||TreeView").handle == handle
		return [(search["parent"], search["top_level_only"]) for search in win32_desktop.searches[first_search:]]

	with UIPath("Gestionnaire de périphériques||MMCMainFrame", backend="win32"):
		with UIPath("||MDIClient->||MMCChildFrm"):
			assert searches_of_the_next_find(103) == [(None, True), (100, False)]  # the window, then the tree view
			assert searches_of_the_next_find(103) == [(102, False)]
			for handle in (102, 103):  # the MDI child is closed, and opened again
				win32_desktop.windows[handle].destroyed = True
			win32_desktop.add(105, "", "MMCChildFrm", "MMCChildFrm", 101, (110, 150, 890, 690))
			win32_desktop.add(106, "", "SysTreeView32", "TreeView", 105, (120, 160, 880, 680))
			assert searches_of_the_next_find(106) == [(100, False)]
			assert searches_of_the_next_find(106) == [(105, False)]
	assert all(search["backend"] == "win32" for search in win32_desktop.searches)


def test_win32_application_of(win32_desktop, monkeypatch):
	"""Tests the Application of pywinauto used to wait until an element of win32 is ready."""
	applications = []

	class Application:
		def __init__(self, backend=None, allow_magic_lookup=True):
			self.backend, self.allow_magic_lookup = backend, allow_magic_lookup
			applications.append(self)

		def connect(self, pid=None):
			self.process = pid

	monkeypatch.setattr(backends, "pywinauto", types.SimpleNamespace(Application=Application))
	backends.get_backend("win32").application_of(_wrap_win32(201))
	backends.get_backend("uia").application_of(types.SimpleNamespace(element_info=types.SimpleNamespace(process_id=55)))
	assert [(a.backend, a.allow_magic_lookup, a.process) for a in applications] == \
		[("win32", False, 4321), ("uia", False, 55)]


def test_parse_item_path():
	"""Tests the levels of an item path: the texts, '*', the regular expressions and the indices #[n]."""
	levels = backends.parse_item_path(r"*\Cartes réseau\RegEx: Intel.*#[1]")
	assert [(text, pattern is not None, index) for text, pattern, index in levels] == \
		[("*", False, None), ("Cartes réseau", False, None), ("RegEx: Intel.*", True, 1)]
	# A level of a list can have a backslash, and an item can have a text on several lines
	levels = backends.parse_item_path(["*", "a\\b", r"RegEx: \d+$", "1\n2#[3]", ""])
	assert [(text, pattern and pattern.pattern, index) for text, pattern, index in levels] == \
		[("*", None, None), ("a\\b", None, None), (r"RegEx: \d+$", r"\d+$", None), ("1\n2", None, 3), ("", None, None)]
	assert backends.parse_item_path(("*", "a")) == backends.parse_item_path(r"*\a")
	for item in ("", [], ["*", 1], None):
		with pytest.raises(ValueError, match="is not a non-empty string, nor a non-empty list of strings"):
			backends.parse_item_path(item)
	with pytest.raises(ValueError, match="is not valid"):
		backends.parse_item_path(r"*\RegEx: (")


def test_win32_find_items(win32_desktop):
	"""
	Tests the items of a tree view of win32: the root designated by its text or by '*', the regular expressions, #[n]
	among items of the same text, and the children created when their parent is expanded.
	"""
	with UIPath("Gestionnaire de périphériques||MMCMainFrame", backend="win32"):
		item = player.find("*->||TreeView", item=r"*\Cartes réseau")
		assert isinstance(item, backends.TreeItem)
		assert item.path == "PC-DE-TEST\\Cartes réseau"
		assert item.text() == "Cartes réseau"  # a method of the item of pywinauto
		assert item.tree.handle == item.handle == 103
		assert player.find("*->||TreeView", item=r"PC-DE-TEST\Cartes réseau\Intel(R) Ethernet Connection I219-LM").path \
			== "PC-DE-TEST\\Cartes réseau\\Intel(R) Ethernet Connection I219-LM"
		assert player.find("*->||TreeView", item=r"*\RegEx: Cartes\RegEx: WAN").path == \
			"PC-DE-TEST\\Cartes réseau\\WAN Miniport (IP)"
		monitors = win32_desktop.windows[103].tree_roots[0].children()[1].children()
		assert player.find("*->||TreeView", item=r"*\Moniteurs\Moniteur PnP générique#[1]").item is monitors[1]
		assert player.find("*->||TreeView", item=r"*\*\Moniteur PnP générique#[0]").item is monitors[0]
		assert player.find("*->||TreeView", item=r"*\Processeurs\Intel(R) Core(TM) i7-8650U").text() == \
			"Intel(R) Core(TM) i7-8650U"
		assert player.exists("*->||TreeView", item=r"*\Moniteurs").text() == "Moniteurs"
		assert player.find("*->||TreeView", item=["*", "Cartes réseau", r"RegEx: Intel\(R\) "]).path == \
			"PC-DE-TEST\\Cartes réseau\\Intel(R) Ethernet Connection I219-LM"
	assert ("expand", "Processeurs") in win32_desktop.tree_events  # its children are created when it is expanded


def test_win32_items_not_found(win32_desktop, monkeypatch):
	"""Tests the errors of item=: several items, no item, an element that is not a tree view, and the backend uia."""
	monkeypatch.setattr(time, "sleep", lambda seconds: None)
	with UIPath("Gestionnaire de périphériques||MMCMainFrame", backend="win32"):
		with pytest.raises(FailedSearch, match=r"There are 2 items that match the item path(.|\n)*Add #\[n\]"):
			player.find("*->||TreeView", item=r"*\Moniteurs\Moniteur PnP générique")
		with pytest.raises(FailedSearch, match=r"No item found with the item path '\*\\Imprimantes'"):
			player.find("*->||TreeView", item=r"*\Imprimantes", timeout=0.01)
		assert player.exists("*->||TreeView", item=r"*\Imprimantes", timeout=0.01) is None
		with pytest.raises(FailedSearch, match=r"No item found with the item path \['\*', 'Imprimantes'\] in the element"):
			player.find("*->||TreeView", item=["*", "Imprimantes"], timeout=0.01)
	with pytest.raises(ValueError, match="the element is a 'Button', not a 'TreeView'"):
		player.find("Propriétés||Dialog->OK||Button", backend="win32", item="*")
	with pytest.raises(ValueError, match="With the backend 'uia', the items of a tree are elements"):
		backends.get_backend("uia").find_items(object(), "*")


def test_find_an_item_of_an_element_of_the_cache_that_vanished(win32_desktop, monkeypatch):
	"""Tests that an item is searched in the tree view that replaced the one of the cache of 'find'."""
	monkeypatch.setattr(PlayerSettings, "use_cache", True)
	player.find_cache_clear()
	path = "Gestionnaire de périphériques||MMCMainFrame->*->||TreeView"
	assert player.find(path, backend="win32").handle == 103
	win32_desktop.windows[103].destroyed = True
	win32_desktop.windows[102].children.remove(103)
	win32_desktop.add(105, "", "SysTreeView32", "TreeView", 102, (120, 160, 880, 680))
	win32_desktop.windows[105].tree_roots = [win32_desktop.tree_item("PC-DE-TEST")]
	assert player.find(path, backend="win32", item="PC-DE-TEST").handle == 105


def test_win32_click_on_an_item(win32_desktop, monkeypatch):
	"""
	Tests the clicks on the items: the tree view scrolls to show the item, and the mouse moves to the middle of its
	text, in pixels of the screen. With duration=-1, the item is clicked with messages.
	"""
	targets, clicks = [], []
	monkeypatch.setattr(player, "win32api_GetCursorPos", lambda: (0, 0))
	monkeypatch.setattr(player, "_move", lambda x, y, xd, yd, duration=1, refresh_rate=25: targets.append((xd, yd)))
	monkeypatch.setattr(player, "_win32api_mouse_click", lambda button, click_count: clicks.append((button, click_count)))
	tree = win32_desktop.windows[103]
	with UIPath("Gestionnaire de périphériques||MMCMainFrame", backend="win32"):
		item = player.click("*->||TreeView", item=r"*\Cartes réseau\Intel(R) Ethernet Connection I219-LM", duration=0)
		row = win32_desktop.tree_rows.index(item.item)
		text_width = 8 * len("Intel(R) Ethernet Connection I219-LM")
		assert targets == [(tree.rect[0] + 20 + text_width // 2, tree.rect[1] + 18 * row + 8)]
		assert win32_desktop.tree_events[-2:] == [
			("ensure_visible", "Intel(R) Ethernet Connection I219-LM"), ("client_rect", "Intel(R) Ethernet Connection I219-LM")]
		player.right_click("*->||TreeView", item=r"*\Moniteurs\Moniteur PnP générique#[1]", duration=0)
		player.click(item, duration=0)  # a TreeItem replaces the path
		assert targets[-1] == targets[0]
		assert clicks == [(player.ButtonLocation.left, 1), (player.ButtonLocation.right, 1), (player.ButtonLocation.left, 1)]
		player.click("*->||TreeView", item=r"*\Moniteurs", duration=-1)
	assert win32_desktop.tree_events[-1] == ("click", "Moniteurs", "left", False)
	assert len(targets) == 3  # the click with messages does not move the mouse
	with pytest.raises(RuntimeError, match="is not visible in its tree view"):
		player.find("Gestionnaire de périphériques||MMCMainFrame->*->||TreeView", backend="win32", item=r"*\Caché").rectangle()


# ------------------------------------ backend win32 in the Recorder ------------------------------------

def test_stable_class_name():
	"""Tests the classes of windows without the parts that change from one run of the application to the next."""
	assert backends.stable_class_name("Afx:00400000:8:00010003:00000000:00000000") == "Afx"
	assert backends.stable_class_name("ATL:00007FF8A1B2C3D0") == "ATL"
	assert backends.stable_class_name("HwndWrapper[App.exe;;5ae1b6c4-0c8e-4d8a-9f0e-0123456789ab]") == "HwndWrapper"
	assert backends.stable_class_name("WindowsForms10.Window.8.app.0.141b42a_r6_ad1") == "WindowsForms10.Window.8"
	assert backends.stable_class_name("WindowsForms10.BUTTON.app.0.2bf8098_r9_ad1") == "WindowsForms10.BUTTON"
	for class_name in ("MMCMainFrame", "TreeView", "AfxFrameOrView140u", "ATLAS", "#32770", ""):
		assert backends.stable_class_name(class_name) == class_name


def test_win32_classes_that_change_from_one_run_to_the_next(win32_desktop):
	"""Tests that a window of a dynamic class of MFC is found again by the path written before a new run."""
	afx = "Afx:00400000:8:00010003:00000000:00000000"
	win32_desktop.add(105, "", afx, afx, 100, (100, 680, 900, 700))  # pywinauto does not know this class
	path = core.get_wrapper_path(_wrap_win32(105), recorded=True)
	assert path == "win32::Gestionnaire de périphériques||MMCMainFrame->||Afx"
	win32_desktop.windows[105].class_name = win32_desktop.windows[105].friendly_class = \
		"Afx:00400000:8:00010005:00000006:00000000"  # the next run of the application
	assert _handles(core.find_elements(path)) == [105]


def test_win32_recorded_paths_of_the_edit_boxes(win32_desktop):
	"""
	Tests the paths written by the Recorder: the name of an edit box of win32 is its content, which changes, so the
	Recorder writes a regular expression that matches any name, and the edit boxes of the same parent are distinguished
	by their positions. The Player still gives the content in the paths of its messages.
	"""
	assert core.get_wrapper_path(_wrap_win32(203), recorded=True) == "win32::Propriétés||Dialog->RegEx: .*||Edit"
	assert core.get_wrapper_path(_wrap_win32(201), recorded=True) == "win32::Propriétés||Dialog->OK||Button"
	assert core.get_wrapper_path(_wrap_win32(203)) == "win32::Propriétés||Dialog->texte tapé||Edit"
	assert core.get_wrapper_path(_wrap_win32(301), recorded=True) == \
		"win32::Sans titre - Bloc-notes||Notepad->RegEx: .*||Edit"
	assert _handles(core.find_elements("win32::Propriétés||Dialog->RegEx: .*||Edit")) == [203]
	win32_desktop.add(207, "autre texte", "Edit", "Edit", 200, (320, 500, 680, 520))
	assert _handles(core.find_elements("win32::Propriétés||Dialog->RegEx: .*||Edit")) == [203, 207]
	with UIPath("Propriétés||Dialog", backend="win32"):
		assert player.find("RegEx: .*||Edit#[1,0]").handle == 207


class _FakeTreeViewMessages:
	"""
	Replaces backends._Win32TreeView for the tree view 103 of _FakeWin32Desktop: the handle of an item is its row + 1.
	"""

	def __init__(self, desktop, handle=103):
		self.desktop, self.handle = desktop, handle

	def _item(self, handle):
		return self.desktop.tree_rows[handle - 1]

	def handle_of(self, item):
		return self.desktop.tree_rows.index(item) + 1

	def children(self, handle):
		items = self.desktop.windows[self.handle].tree_roots if not handle else self._item(handle).children()
		return [self.handle_of(item) for item in items]

	def parent(self, handle):
		for item in self.desktop.tree_rows:
			if self._item(handle) in item.children():
				return self.handle_of(item)
		return 0

	def text(self, handle):
		return self._item(handle).text()


def test_recorded_item_paths_are_found_again(win32_desktop, monkeypatch):
	"""
	Tests the item paths written by the Recorder: '*' for the single root, the texts of the items, and #[n] for the
	items of the same text. The Player finds each item again with its item path.
	"""
	monkeypatch.setattr(time, "sleep", lambda seconds: None)
	tree = _FakeTreeViewMessages(win32_desktop)
	items = {item.text() + "#" + str(i): item for i, item in enumerate(win32_desktop.tree_rows)}
	items["Processeurs#7"].expanded = True  # its child is displayed, so created
	expected = {
		"Intel(R) Ethernet Connection I219-LM#0": r"*\Cartes réseau\Intel(R) Ethernet Connection I219-LM",
		"WAN Miniport (IP)#1": r"*\Cartes réseau\WAN Miniport (IP)",
		"Cartes réseau#2": r"*\Cartes réseau",
		"Moniteur PnP générique#3": r"*\Moniteurs\Moniteur PnP générique#[0]",
		"Moniteur PnP générique#4": r"*\Moniteurs\Moniteur PnP générique#[1]",
		"Moniteurs#5": r"*\Moniteurs",
		"Intel(R) Core(TM) i7-8650U#6": r"*\Processeurs\Intel(R) Core(TM) i7-8650U",
		"Processeurs#7": r"*\Processeurs",
		"Caché#8": r"*\Caché",
		"PC-DE-TEST#9": "*"}
	assert {key: backends.recorded_item_path(tree, tree.handle_of(item)) for key, item in items.items()} == expected
	with UIPath("Gestionnaire de périphériques||MMCMainFrame", backend="win32"):
		for key, item_path in expected.items():
			assert player.find("*->||TreeView", item=item_path).item is items[key], item_path


def test_recorded_item_paths_of_texts_read_otherwise(win32_desktop, monkeypatch):
	"""
	Tests the item paths of the texts that a level would read otherwise: '*', a text with '\\', a text that begins with
	'RegEx: ' or ends with #[n], an empty text. They are written as regular expressions without backslash, the
	separator of the levels. The other texts are compared exactly, even with the special characters of the regular
	expressions. The roots of a tree view that has several roots are designated by their texts.
	"""
	monkeypatch.setattr(time, "sleep", lambda seconds: None)
	texts = ["*", "C:\\Données (D:)", "RegEx: x", "Disque#[2]", "a.b", "a.b", "a+b", "", "^[x]", "^[x]\\y"]
	roots = [win32_desktop.tree_item(text) for text in texts]
	win32_desktop.windows[103].tree_roots = roots
	tree = _FakeTreeViewMessages(win32_desktop)
	paths = [backends.recorded_item_path(tree, tree.handle_of(root)) for root in roots]
	assert paths == [
		"RegEx: [*]$", "RegEx: C:.Données [(]D:[)]$", "RegEx: RegEx: x$", "RegEx: Disque#.2[]]$", "a.b#[0]", "a.b#[1]",
		"a+b", "RegEx: $", "^[x]", "RegEx: ..x[]].y$"]
	assert all("\\" not in path for path in paths)
	with UIPath("Gestionnaire de périphériques||MMCMainFrame", backend="win32"):
		for root, path in zip(roots, paths):
			assert player.find("*->||TreeView", item=path).item is root, path


def test_win32_tree_view_structures():
	"""Tests the layouts of the structures of the messages of a tree view, for 64-bit and 32-bit applications."""
	assert (ctypes.sizeof(backends._TVHITTESTINFO64), backends._TVHITTESTINFO64.item.offset) == (24, 16)
	assert (ctypes.sizeof(backends._TVHITTESTINFO32), backends._TVHITTESTINFO32.item.offset) == (16, 12)
	assert (ctypes.sizeof(backends._TVITEMW64), backends._TVITEMW64.text.offset, backends._TVITEMW64.param.offset) == \
		(56, 24, 48)
	assert (ctypes.sizeof(backends._TVITEMW32), backends._TVITEMW32.text.offset, backends._TVITEMW32.param.offset) == \
		(40, 16, 36)


class _FakeTreeViewProcess:
	"""
	Replaces the application of a tree view for backends._Win32TreeView: its memory, where RemoteMemoryBlock writes the
	structures, and the answers of its tree view 77 to the messages sent with SendMessageTimeout. The items are given by
	handle: (text, parent, rectangle of the text in the client area of the tree view). The client area begins at the
	point (100, 50) of the screen.
	"""
	ADDRESS = 0x2A0000

	def __init__(self, monkeypatch, is_64_bit, items, python_is_64_bit=True):
		self.is_64_bit, self.items = is_64_bit, items
		self.memory = bytearray(0x4000)
		self.messages, self.blocks = [], []
		monkeypatch.setattr(backends, "RemoteMemoryBlock", self.remote_memory_block)
		monkeypatch.setattr(backends, "_send_message_timeout", self.send)
		monkeypatch.setattr(backends, "is64bitprocess", lambda process_id: is_64_bit)
		monkeypatch.setattr(backends, "is_x64_Python", lambda: python_is_64_bit)
		monkeypatch.setattr(backends, "win32process", types.SimpleNamespace(
			GetWindowThreadProcessId=lambda handle: (1, 4321)))
		monkeypatch.setattr(backends, "win32gui", types.SimpleNamespace(
			ScreenToClient=lambda handle, point: (point[0] - 100, point[1] - 50),
			ClientToScreen=lambda handle, point: (point[0] + 100, point[1] + 50)))

	def remote_memory_block(self, window, size=4096):
		assert window.handle == 77 and size >= 4096
		process = self

		class Block:
			cleaned = False

			def Address(self):
				return process.ADDRESS

			def Write(self, data, address=None, size=None):
				offset = (address or process.ADDRESS) - process.ADDRESS
				process.memory[offset:offset + ctypes.sizeof(data)] = bytes(data)

			def Read(self, data, address=None, size=None):
				offset = (address or process.ADDRESS) - process.ADDRESS
				ctypes.memmove(ctypes.addressof(data), bytes(process.memory[offset:offset + ctypes.sizeof(data)]),
				               ctypes.sizeof(data))

			def CleanUp(self):
				self.cleaned = True

		block = Block()
		self.blocks.append(block)
		return block

	def _structure(self, structure_64, structure_32, address):
		"""Returns the structure at an address of the memory of the application: a view on its memory."""
		return (structure_64 if self.is_64_bit else structure_32).from_buffer(self.memory, address - self.ADDRESS)

	def _result(self, value):
		"""The result of a message: the handles of a 32-bit application are sign-extended above 2 GB."""
		return value | 0xFFFFFFFF00000000 if not self.is_64_bit and value & 0x80000000 else value

	def _children(self, parent):
		return [handle for handle, (_, item_parent, _) in self.items.items() if item_parent == parent]

	def send(self, handle, message, wparam, lparam):
		assert handle == 77
		self.messages.append(message)
		if message == backends._TVM_HITTEST:
			info = self._structure(backends._TVHITTESTINFO64, backends._TVHITTESTINFO32, lparam)
			info.item, info.flags = 0, 0x01  # TVHT_NOWHERE
			for item, (_, _, (left, top, right, bottom)) in self.items.items():
				if top <= info.y < bottom:
					info.item = item
					info.flags = 0x04 if left <= info.x < right else 0x10 if info.x < left else 0x20
			return self._result(info.item)
		if message == backends._TVM_GETNEXTITEM:
			if wparam == backends._TVGN_ROOT:
				return self._result(self._children(0)[0])
			if wparam == backends._TVGN_PARENT:
				return self._result(self.items[lparam][1])
			if wparam == backends._TVGN_CHILD:
				children = self._children(lparam)
				return self._result(children[0] if children else 0)
			siblings = self._children(self.items[lparam][1])  # TVGN_NEXT
			index = siblings.index(lparam) + 1
			return self._result(siblings[index] if index < len(siblings) else 0)
		if message == backends._TVM_GETITEMW:
			info = self._structure(backends._TVITEMW64, backends._TVITEMW32, lparam)
			assert (info.mask, info.text_max) == (0x11, 1024)
			encoding = "utf-16-le" if ctypes.sizeof(ctypes.c_wchar) == 2 else "utf-32-le"
			text = (self.items[info.item][0] + "\0").encode(encoding)
			self.memory[info.text - self.ADDRESS:info.text - self.ADDRESS + len(text)] = text
			return 1
		assert (message, wparam) == (backends._TVM_GETITEMRECT, 1)  # the rectangle of the text
		offset = lparam - self.ADDRESS
		item = int.from_bytes(self.memory[offset:offset + (8 if self.is_64_bit else 4)], "little")
		(ctypes.c_int32 * 4).from_buffer(self.memory, offset)[:] = self.items[item][2]
		return 1


_TREE_VIEW_ITEMS = {
	0x80001000: ("PC-DE-TEST", 0, (20, 0, 100, 16)),
	0x80002000: ("Claviers", 0x80001000, (40, 18, 110, 34)),
	0x80003000: ("Clavier PS/2 standard", 0x80002000, (60, 36, 200, 52)),
	0x80004000: ("Clavier PS/2 standard", 0x80002000, (60, 54, 200, 70))}
"""The items of the tree view of _FakeTreeViewProcess: handles above 2 GB."""


@pytest.mark.parametrize("is_64_bit", [True, False])
def test_win32_tree_view_messages(monkeypatch, is_64_bit):
	"""
	Tests the messages sent by the Recorder to a tree view of win32: the structures written in the memory of the
	application have the layout of its bitness, the handles of a 32-bit application have 32 bits, and the block of
	memory is freed at the end.
	"""
	process = _FakeTreeViewProcess(monkeypatch, is_64_bit, _TREE_VIEW_ITEMS)
	with backends._Win32TreeView(77) as tree:
		assert tree.item_at(200, 110) == (0x80004000, 0x04)  # on the text of the second keyboard
		assert tree.item_at(130, 110) == (0x80004000, 0x10)  # on its button
		assert tree.item_at(200, 500) == (0, 0x01)  # under the last item
		assert tree.children(0) == [0x80001000]
		assert tree.children(0x80002000) == [0x80003000, 0x80004000]
		assert (tree.parent(0x80004000), tree.parent(0x80001000)) == (0x80002000, 0)
		assert tree.text(0x80003000) == "Clavier PS/2 standard"
		rectangle = tree.rectangle(0x80004000)
		assert (rectangle.left, rectangle.top, rectangle.right, rectangle.bottom) == (160, 104, 300, 120)
		assert backends.recorded_item_path(tree, 0x80004000) == r"*\Claviers\Clavier PS/2 standard#[1]"
	assert [block.cleaned for block in process.blocks] == [True]


def test_win32_item_from_point(monkeypatch):
	"""
	Tests the item under the mouse cursor given to the Recorder: its item path, the rectangle of its text, exact on the
	button of the item, nothing outside the items or outside a tree view, and the item path read again after a second.
	"""
	process = _FakeTreeViewProcess(monkeypatch, True, _TREE_VIEW_ITEMS)
	win32 = backends.get_backend("win32")
	monkeypatch.setattr(win32, "_item_path_cache", None)
	clock = [100.0]
	monkeypatch.setattr(backends, "time", types.SimpleNamespace(monotonic=lambda: clock[0]))
	tree_view = types.SimpleNamespace(handle=77, friendly_class_name=lambda: "TreeView")
	item = win32.item_from_point(tree_view, 200, 110)
	assert (item.path, item.exact) == (r"*\Claviers\Clavier PS/2 standard#[1]", False)
	assert (item.rectangle.left, item.rectangle.top, item.rectangle.right, item.rectangle.bottom) == (160, 104, 300, 120)
	texts_read = process.messages.count(backends._TVM_GETITEMW)
	assert win32.item_from_point(tree_view, 130, 110).exact  # on the button: the Recorder writes the position
	assert process.messages.count(backends._TVM_GETITEMW) == texts_read  # the item path is kept
	clock[0] += 1.5
	assert win32.item_from_point(tree_view, 300, 110).path == r"*\Claviers\Clavier PS/2 standard#[1]"
	assert process.messages.count(backends._TVM_GETITEMW) > texts_read  # read again after a second
	assert win32.item_from_point(tree_view, 200, 500) is None  # under the last item
	assert win32.item_from_point(types.SimpleNamespace(handle=77, friendly_class_name=lambda: "ListView"), 200, 110) \
		is None
	tree_view.element_info = types.SimpleNamespace(control_type="Tree", framework_id="Win32")
	assert backends.get_backend("uia").item_from_point(tree_view, 200, 110) is None  # only the trees of Qt
	monkeypatch.setattr(backends, "is_x64_Python", lambda: False)
	assert win32.item_from_point(tree_view, 200, 110) is None  # a 64-bit application with a 32-bit Python
	monkeypatch.setattr(backends, "is_x64_Python", lambda: True)

	def hangs(*args):
		raise RuntimeError("The window 77 does not answer the message 0x1111.")

	monkeypatch.setattr(backends, "_send_message_timeout", hangs)
	assert win32.item_from_point(tree_view, 200, 110) is None


def test_win32_properties_of_the_tooltip():
	"""Tests the properties of a window of win32 displayed by the tooltip: its class and its control id."""
	element_info = types.SimpleNamespace(class_name="SysTreeView32", control_id=0x3E8)
	assert backends.get_backend("win32").properties(element_info) == [
		("class name", "SysTreeView32"), ("control id", 1000)]
	assert backends.get_backend("uia").properties(element_info) == []


def test_tree_item_draw_outline():
	"""Tests that the outline of an item, drawn by the code copied by the Recorder, is drawn around its text."""
	outlines = []
	tree = types.SimpleNamespace(
		backend=None, element_info=None, handle=77, draw_outline=lambda **options: outlines.append(options))
	item = backends.TreeItem(tree, None, "Claviers")
	item.rectangle = lambda: (1, 2, 3, 4)
	item.draw_outline()
	item.draw_outline(colour="red", thickness=4, fill=1, rect=(5, 6, 7, 8))
	assert outlines == [
		dict(colour="green", thickness=2, rect=(1, 2, 3, 4)), dict(colour="red", thickness=4, fill=1, rect=(5, 6, 7, 8))]


################################################################################################
#                         Tests of the correction of a path (repair_mode)                      #
################################################################################################

def _add_elements(parent, tree):
	"""
	Adds elements to an element of a fake desktop.

	:param parent: The _TreeElement
	:param tree: The elements: a dictionary of the children of each entry. The entry of a hidden element begins with '!'.
	"""
	for entry, children in tree.items():
		name, control_type = entry.lstrip("!").split("||")
		_add_elements(_TreeElement(name, control_type, parent, visible=not entry.startswith("!")), children)


@pytest.fixture
def changed_applications(desktop, monkeypatch):
	"""
	Adds to the fake desktop a part of Paint and of Notepad of Windows 11, where the paths recorded with Windows 10
	designate nothing any more.
	"""
	monkeypatch.setattr(core, "core_settings", core.CoreSettings())
	monkeypatch.setattr(time, "sleep", lambda seconds: None)
	monkeypatch.setattr(player, "_print_progress", lambda symbol: None)
	_add_elements(desktop.element("Untitled - Notepad"), {
		"||Pane": {"Text editor||Document": {}},
		"||MenuBar": {"File||MenuItem": {}, "Edit||MenuItem": {}, "View||MenuItem": {}},
		"||TitleBar": {"Close||Button": {}}})
	_add_elements(desktop.root, {"Untitled - Paint||Window": {
		"||Pane": {
			"Image||Group": {"Crop||Button": {}, "Resize and skew||Button": {}, "Rotate||Button": {}},
			"Tools||Group": {"Pencil||Button": {}, "Fill||Button": {}},
			"Shapes||Group": {"Line||Button": {}, "Curve||Button": {}, "Size||Button": {}},
			"Layers||Group": {"!Opacity||Slider": {}},
			"Color 1||Group": {"Edit||Button": {}}, "Color 2||Group": {"Edit||Button": {}},
			"||Group": {"Using Line tool on Canvas||Group": {}}},
		"||Custom": {"Resize and Skew||Window": {"||Pane": {
			"Pixels||RadioButton": {}, "Horizontal||Edit": {}, "Vertical||Edit": {}, "OK||Button": {}}}},
		"Save as||Window": {"File name:||ComboBox": {"File name:||Edit": {}}, "Save||Button": {}}}})
	return desktop


def _find_in_blocks(blocks, path, **options):
	"""Calls find in nested UIPath blocks."""
	with contextlib.ExitStack() as stack:
		for block in blocks:
			stack.enter_context(UIPath(block))
		return player.find(path, timeout=0.01, **options)


def _suggestion(blocks, path, **options):
	"""Returns what RepairMode.suggest adds to the message of the FailedSearch raised by _find_in_blocks."""
	with pytest.raises(FailedSearch) as e:
		_find_in_blocks(blocks, path, **options)
	_assert_message_is_a_sentence(e.value)
	first_line, _, suggestion = str(e.value).partition("\n")
	assert re.match("No element found with the UIPath '.*' after 0.01 s of searching[.]$", first_line)
	return suggestion


PAINT, NOTEPAD = "Untitled - Paint||Window", "Untitled - Notepad||Window"


@pytest.mark.parametrize("blocks, path, new_blocks, new_path", [
	# The corrections of the tests of Paint and Notepad, written by hand for Windows 11
	([PAINT], "*->Resize||Button%(10,20)", [PAINT], "*->Resize and skew||Button%(10,20)"),
	([PAINT, "Resize and Skew||Window->*"], "Pixels||RadioButton",
	 [PAINT, "*->Resize and Skew||Window->*"], "Pixels||RadioButton"),
	([PAINT], "*->Size||Group->Size||Button", [PAINT], "*->Shapes||Group->Size||Button"),
	([PAINT], "*->Using Line tool on Canvas||Pane", [PAINT], "*->Using Line tool on Canvas||Group"),
	([PAINT + "->Save As||Window"], None, [PAINT + "->Save as||Window"], None),
	([NOTEPAD], "Text editor||Document", [NOTEPAD], "*->Text editor||Document"),
	# Several changes
	([NOTEPAD], "Text Editor||Edit", [NOTEPAD], "*->Text editor||Document"),
	([PAINT + "->Save As||Window"], "File name||Edit",
	 [PAINT + "->Save as||Window"], "*->File name:||Edit"),
	# The other changes: a typing error, other letters of a regular expression, a dialog box of another type, a level
	# without name of another type, and a level removed
	([PAINT], "*->Pencl||Button", [PAINT], "*->Pencil||Button"),
	([PAINT], "*->RegEx: resize .*||Button", [PAINT], "*->Resize and skew||Button"),
	([PAINT, "*->Save as||Dialog"], "Save||Button", [PAINT, "*->Save as||Window"], "Save||Button"),
	([PAINT, "||Group"], "Tools||Group->Fill||Button", [PAINT, "||Pane"], "Tools||Group->Fill||Button"),
	([PAINT], "||Pane->||Group->Tools||Group->Fill||Button", [PAINT], "||Pane->Tools||Group->Fill||Button"),
	# Entries without type
	([PAINT], "*->tools->Fill||%(0,0)", [PAINT], "*->Tools->Fill||%(0,0)"),
	([PAINT], "*->Tools->fill||%(0,0)", [PAINT], "*->Tools->Fill||%(0,0)"),
	# A level added: '*' replaces it, unless the path has an index, which depends on the elements that match the path
	([PAINT], "||Pane->Fill||Button", [PAINT], "||Pane->*->Fill||Button"),
	([PAINT], "||Custom->||Pane->RegEx: .*||Edit#[0,1]",
	 [PAINT], "||Custom->Resize and Skew||Window->||Pane->RegEx: .*||Edit#[0,1]"),
	# A level removed between two '*', and two '*' of the script
	([PAINT], "*->Toolbar||ToolBar->*->Fill||Button", [PAINT], "*->Fill||Button"),
	(["*->*"], "Pencl||Button", ["*->*"], "Pencil||Button"),
	# Without window
	([], "*->Pencl||Button", [], "*->Pencil||Button"),
	([], PAINT + "->||Pane->Tool||Group->Fill||Button", [], PAINT + "->||Pane->Tools||Group->Fill||Button"),
])
def test_the_suggested_correction(changed_applications, blocks, path, new_blocks, new_path):
	"""Tests that the message gives what to change in the script, and that the element is found after this change."""
	replacements = [
		'replace "' + old + '" with "' + new + '"' for old, new in zip(blocks + [path], new_blocks + [new_path])
		if old != new]
	lines = _suggestion(blocks, path).splitlines()
	assert lines[0] == "Suggestion: in the script, " + " and ".join(replacements) + "."
	full_path = re.sub(r"%\(.*\)$", "", "->".join(new_blocks + ([new_path] if new_path else [])))
	assert lines[1:] == ["The closest element has the path '" + full_path + "'."]
	assert _find_in_blocks(new_blocks, new_path) in [
		_TreeWrapper(element) for element in changed_applications.root.descendants()]


def test_the_suggested_removal_of_a_block(changed_applications):
	"""Tests the message when a UIPath block designates an element that the application has no more."""
	assert _suggestion([PAINT, "||Pane", "||Group"], "Tools||Group->Fill||Button").splitlines() == [
		'Suggestion: in the script, remove the block UIPath("||Group").',
		"The closest element has the path 'Untitled - Paint||Window->||Pane->Tools||Group->Fill||Button'."]


def test_the_suggested_title_of_a_window(changed_applications):
	"""
	Tests the message when the title of a window gives the name of another document: it also gives a regular expression
	that designates the window whatever its document is.
	"""
	lines = _suggestion(["notes.txt - Notepad||Window"], "||Pane->Text editor||Document").splitlines()
	assert lines == [
		'Suggestion: in the script, replace "notes.txt - Notepad||Window" with "Untitled - Notepad||Window".',
		"The closest element has the path 'Untitled - Notepad||Window->||Pane->Text editor||Document'.",
		'If the title of the window changes from one run to the next, use "RegEx: .* - Notepad$||Window" instead.']
	assert _find_in_blocks(["RegEx: .* - Notepad$||Window"], "||Pane->Text editor||Document")
	changed_applications.element("Untitled - Notepad")._name = "*Untitled - Notepad"  # its text is modified
	assert _suggestion([NOTEPAD], "||Pane->Text editor||Document").splitlines()[0] == \
		'Suggestion: in the script, replace "Untitled - Notepad||Window" with "*Untitled - Notepad||Window".'
	changed_applications.element("*Untitled - Notepad")._name = "Untitled - Notepad"
	assert _suggestion(["notes.txt - Notepad||Window"], "*->Blah||Button") == (
		"No window is found with 'notes.txt - Notepad||Window', but the title of 'Untitled - Notepad||Window' is close. "
		"'Blah||Button' is not found in 'Untitled - Notepad||Window', where the elements of the type 'Button' are: 'Close'.")


@pytest.mark.parametrize("old_title, new_title, regex", [
	("Untitled - Notepad", "notes.txt - Notepad", ".* - Notepad$"),
	("Document1 - Word", "Document2 - Word", ".* - Word$"),
	("Editor - D:/data/first.xml", "Editor - D:/data/a folder/second.xml", "Editor - D:/data/.*[.]xml$"),
	("Report (1)", "Report (12)", "Report [(].*[)]$"),
	("Untitled - Notepad", "*Untitled - Notepad", ".*Untitled - Notepad$"),
	("Calculator", "Settings", None),
])
def test_the_regular_expression_of_two_titles(old_title, new_title, regex):
	"""Tests the regular expression that matches the old title of a window and the new one."""
	assert repair._titles_regex(old_title, new_title) == regex
	assert regex is None or (re.match(regex, old_title) and re.match(regex, new_title))


def test_several_suggested_corrections(changed_applications):
	"""Tests the message when several elements are as close to the searched one."""
	assert _suggestion([PAINT], "*->Color||Group->Edit||Button").splitlines() == [
		'Several elements are close to it. In the script, replace "*->Color||Group->Edit||Button" with:',
		'- "*->Color 1||Group->Edit||Button"', '- "*->Color 2||Group->Edit||Button"']
	assert _suggestion([PAINT, "*->Color||Group"], "Edits||Button").splitlines() == [
		"Several elements are close to it. In the script:",
		'- replace "*->Color||Group" with "*->Color 1||Group" and replace "Edits||Button" with "Edit||Button"',
		'- replace "*->Color||Group" with "*->Color 2||Group" and replace "Edits||Button" with "Edit||Button"']
	assert _suggestion([PAINT], "||Pane->Edit||Button").splitlines() == [
		'Several elements are close to it. In the script, replace "||Pane->Edit||Button" with:',
		'- "||Pane->Color 1||Group->Edit||Button"', '- "||Pane->Color 2||Group->Edit||Button"']
	# The same element twice: the operator [] designates one of them
	lines = _suggestion([PAINT], "*->Edits||Button").splitlines()
	assert lines[0] == 'Suggestion: in the script, replace "*->Edits||Button" with "*->Edit||Button".'
	assert lines[2] == "2 elements have this path: add #[row,column] at its end to designate one of them."
	assert len(_suggestion([PAINT], "*->Edits||Button#[0,1]").splitlines()) == 2


@pytest.mark.parametrize("blocks, path, explanation", [
	# An element, a dialog box that is not open, an element without name, a window
	([PAINT], "||Custom->Blah||Button",
	 "'Blah||Button' is not found in 'Untitled - Paint||Window->||Custom', where the elements of the type 'Button' are: "
	 "'OK'."),
	([PAINT, "*->Shapes||Group"], "Rectangle||Button",
	 "'Rectangle||Button' is not found in 'Untitled - Paint||Window->*->Shapes||Group', where the elements of the type "
	 "'Button' are: 'Line', 'Curve', 'Size'."),
	([PAINT, "Properties||Window"], "OK||Button",
	 "'Properties||Window' is not found in 'Untitled - Paint||Window', where the elements of the type 'Window' are: "
	 "'Resize and Skew', 'Save as'."),
	([NOTEPAD], "*->Blah||Window->Close||Button",
	 "'Blah||Window' is not found in 'Untitled - Notepad||Window'."),
	([PAINT], "*->||Edit",
	 "'||Edit' is not found in 'Untitled - Paint||Window', where the elements of the type 'Edit' are: 'Horizontal', "
	 "'Vertical', 'File name:'."),
	(["Solitaire||Window"], "New game||Button",
	 "No window is found with 'Solitaire||Window', and no window has a close title: the application may not be started."),
	([], "*->Blah||Slider", "No element is close to it in the windows."),
	# A hidden element
	([PAINT], "*->Opacity||Slider",
	 "An element has this path, but it is not visible: it may be in another tab, or out of the view, or its window may "
	 "be minimized."),
])
def test_the_explanation_when_no_element_is_close(changed_applications, blocks, path, explanation):
	"""Tests that the message gives the part of the path that is found, and the names of the other elements."""
	assert _suggestion(blocks, path) == explanation


def test_the_explanation_gives_the_closest_names(changed_applications):
	"""Tests that the message gives the closest names of a long list, and the beginning of a very long name."""
	names = ["Brush", "Eraser", "Fill with the color 1", "Magnifier", "Pick a color", "Selection", "Text", "Fill" * 50]
	_add_elements(changed_applications.element("Untitled - Paint->->Tools"), {name + "||Button": {} for name in names})
	explanation = _suggestion([PAINT, "||Pane->Tools||Group"], "Color picker||Button")
	assert explanation.startswith(
		"'Color picker||Button' is not found in 'Untitled - Paint||Window->||Pane->Tools||Group', where the elements of the "
		"type 'Button' are: 'Pick a color', ")
	assert explanation.endswith("' and 2 others.")
	assert _suggestion([PAINT, "||Pane->Tools||Group"], "Fill" * 25 + "||Button").split(" are: ")[1].startswith(
		"'" + "Fill" * 12 + "Fi...', ")


def test_the_elements_that_look_like_the_searched_one(changed_applications):
	"""Tests the elements that are not suggested, because they have little in common with the searched one."""
	_add_elements(changed_applications.root, {"Form||Window": {
		"Home||ToolBar": {"Resize||Button": {}, "Size||SplitButton": {}},
		"||Group": {"Name:||Text": {}, "Address:||Edit": {}, "||List": {}},
		"Channels||Group": {"Channel %d||CheckBox" % number: {} for number in range(1, 5)}}})
	# Size has another type, but Resize has another name
	assert '"*->Size||SplitButton"' in _suggestion(["Form||Window"], "*->Shapes||Group->Size||Button")
	# The label of an edit box is not the edit box
	assert _suggestion(["Form||Window"], "*->Name:||Edit") == (
		"'Name:||Edit' is not found in 'Form||Window', where the elements of the type 'Edit' are: 'Address:'.")
	# The names of many elements only differ by their number
	assert _suggestion(["Form||Window"], "*->Channel 8||CheckBox").endswith(
		"where the elements of the type 'CheckBox' are: 'Channel 1', 'Channel 2', 'Channel 3', 'Channel 4'.")
	# An element that has neither a name nor the same type is only designated by its place
	assert '"||Group->||List"' in _suggestion(["Form||Window"], "||Group->||Tree")
	assert _suggestion(["Form||Window"], "||Pane->||Tree") == "'||Pane' is not found in 'Form||Window'."
	assert '"||Group->Address:||Edit"' in _suggestion(["Form||Window"], "||Group->||Edit")
	assert _suggestion(["Form||Window"], "||Pane->||Edit") == "'||Pane' is not found in 'Form||Window'."


def test_the_explanation_of_a_window_that_is_filtered(changed_applications, monkeypatch):
	"""Tests the message when the window exists, but the window filter of the settings ignores it."""
	monkeypatch.setattr(core.core_settings.window_filtering, "ignore_windows", ["Paint"])
	assert _suggestion([PAINT], "*->Pencil||Button") == (
		"No window is found with 'Untitled - Paint||Window', because the window filter of the settings of Pywinauto "
		"Recorder ignores it.")


def test_the_suggestion_when_the_element_is_found_too_late(changed_applications, monkeypatch):
	"""Tests the message when the element appears after the timeout of the search."""
	path_suggestion = repair.path_suggestion

	def add_the_element(*args):
		_add_elements(changed_applications.element("Untitled - Paint->->Tools"), {"Eraser||Button": {}})
		return path_suggestion(*args)

	monkeypatch.setattr(repair, "path_suggestion", add_the_element)
	assert _suggestion([PAINT], "*->Eraser||Button") == \
		"An element has this path now: the timeout may be too short."


def test_the_suggestion_for_the_reference_element(changed_applications):
	"""Tests the message when the element that is not found is the reference element of the [] operator."""
	with pytest.raises(FailedSearch) as e:
		_find_in_blocks([PAINT, "*->Resize and Skew||Window"], "*->RegEx: .*||Edit#[*->Pixel||RadioButton,0]")
	assert str(e.value).splitlines()[1:] == [
		"No element found with the UIPath 'Untitled - Paint||Window->*->Resize and Skew||Window->*->Pixel||RadioButton'.",
		'Suggestion: in the script, replace "*->Pixel||RadioButton" with "*->Pixels||RadioButton".',
		"The closest element has the path "
		"'Untitled - Paint||Window->*->Resize and Skew||Window->*->Pixels||RadioButton'."]


def test_the_suggestion_for_a_wrapper_and_for_an_absolute_path(changed_applications, monkeypatch):
	"""
	Tests the message when the script gives a wrapper whose element changed: the script has no path to correct. An absolute
	path is corrected alone: it does not depend on the UIPath blocks.
	"""
	path, new_path = (PAINT + "->||Pane->Tools||Group->" + name + "||Button" for name in ("Pencils", "Pencil"))
	assert _suggestion(["Other||Window"], path + "~Absolute_UIPath").splitlines()[0] == \
		'Suggestion: in the script, replace "{}~Absolute_UIPath" with "{}~Absolute_UIPath".'.format(path, new_path)
	monkeypatch.setattr(player, "get_wrapper_path", lambda wrapper: path)
	assert _suggestion(["Other||Window"], object()) == "The closest element has the path '" + new_path + "'."
	monkeypatch.setattr(player, "get_wrapper_path", lambda wrapper: "")  # the element vanished
	assert _suggestion([PAINT], object()) == ""


def test_the_suggestion_of_an_item_of_a_menu(changed_applications, monkeypatch):
	"""Tests the message of menu_click: the correction of the path of the menu, or the names of the items."""
	monkeypatch.setattr(player, "win32api_GetCursorPos", lambda: (0, 0))
	for menu_path, suggestion in (
			("Files->Save", 'Suggestion: in the script, replace "Files->Save" with "File->Save".'),
			("Help", "The menu items found are: 'File', 'Edit', 'View'.")):
		with UIPath(NOTEPAD), pytest.raises(FailedSearch) as e:
			player.menu_click(menu_path, timeout=0.01)
		assert str(e.value).splitlines()[1] == suggestion
	_add_elements(changed_applications.root, {"File||Menu": {
		"Open...\tCtrl+O||MenuItem": {}, "Save\tCtrl+S||MenuItem": {}, "Save As...\tCtrl+Shift+S||MenuItem": {}}})
	for name, new_name in (("Save", r"Save\tCtrl+S"), ("Save as", r"Save As...\tCtrl+Shift+S")):
		assert repair.menu_suggestion("*->" + name + "||MenuItem", "File->" + name, 1) == \
			'Suggestion: in the script, replace "File->' + name + '" with "File->' + new_name + '".'


def test_the_suggestions_with_the_backend_win32(win32_desktop, monkeypatch):
	"""Tests the messages with the backend win32: for an element, and for an item of a tree view."""
	monkeypatch.setattr(time, "sleep", lambda seconds: None)
	monkeypatch.setattr(player, "_print_progress", lambda symbol: None)

	def suggestion(path, **options):
		with UIPath("Gestionnaire de périphériques||MMCMainFrame", backend="win32"), pytest.raises(FailedSearch) as e:
			player.find(path, timeout=0.01, **options)
		return str(e.value).splitlines()[1:]

	assert suggestion("*->||MMCChildFrm->||Pane->||TreeView") == [
		'Suggestion: in the script, replace "*->||MMCChildFrm->||Pane->||TreeView" with "*->||MMCChildFrm->||TreeView".',
		"The closest element has the path 'win32::Gestionnaire de périphériques||MMCMainFrame->*->||MMCChildFrm->||TreeView'."]
	for item, line in (
			(r"*\Carte réseau\WAN Miniport (IP)",
			 r'Suggestion: in the script, replace item=r"*\Carte réseau\WAN Miniport (IP)" with '
			 r'item=r"*\Cartes réseau\WAN Miniport (IP)".'),
			(["PC-DE-TEST", "MONITEURS"],
			 'Suggestion: in the script, replace item=["PC-DE-TEST", "MONITEURS"] with item=["PC-DE-TEST", "Moniteurs"].'),
			(r"*\Claviers\Clavier standard",
			 "'Claviers' is not found in '*', whose items are: 'Cartes réseau', 'Moniteurs', 'Processeurs', 'Caché'."),
			("Mon PC", "'Mon PC' is not found in the first level of the tree, whose items are: 'PC-DE-TEST'."),
			(r"*\Caché\Claviers", r"'Claviers' is not found in '*\Caché', which has no items."),
			# Two items have the same name: #[1] designates the second one. The other one is alone: #[1] is removed.
			(r"*\Moniteurs\Moniteur PnP#[1]",
			 r'Suggestion: in the script, replace item=r"*\Moniteurs\Moniteur PnP#[1]" with '
			 r'item=r"*\Moniteurs\Moniteur PnP générique#[1]".'),
			(r"*\Moniteurs\Moniteur PnP", r"'Moniteur PnP' is not found in '*\Moniteurs', whose items are: 'Moniteur PnP générique'."),
			(r"*\Moniteurs#[1]",
			 r'Suggestion: in the script, replace item=r"*\Moniteurs#[1]" with item=r"*\Moniteurs".')):
		assert suggestion("*->||TreeView", item=item) == [line]


def test_repair_mode_only_adds_a_text_to_the_error_of_a_search(changed_applications, monkeypatch):
	"""
	Tests that a correction is searched by default, and that RepairMode.off does not search it, nor exists and find_all,
	whose search may fail without an error. An error of the search of a correction does not replace the FailedSearch.
	"""
	assert PlayerSettings.repair_mode is RepairMode.suggest
	suggestions = []

	def path_suggestion(*args):
		suggestions.append(args)
		raise core.COMError(-2147220991, "An event was unable to invoke any of the subscribers", None)

	monkeypatch.setattr(repair, "path_suggestion", path_suggestion)
	path = PAINT + "->*->Pencl||Button"
	assert player.exists(path, timeout=0.01) is None
	assert player.find_all(path, timeout=0.01) == []
	assert suggestions == []
	messages = []
	for repair_mode in (RepairMode.suggest, "suggest", RepairMode.off):
		monkeypatch.setattr(PlayerSettings, "repair_mode", repair_mode)
		with pytest.raises(FailedSearch) as e:
			player.click(path, timeout=0.01)
		assert e.value.not_found == path
		messages.append(str(e.value))
	assert suggestions == [(path, [path])] * 2
	assert messages == ["No element found with the UIPath '" + path + "' after 0.01 s of searching."] * 3


def test_the_search_of_a_correction_is_given_up(changed_applications, monkeypatch):
	"""Tests the message when the application takes too much time to give its elements."""
	monkeypatch.setattr(repair, "_SEARCH_DURATION", -1)
	assert _suggestion([PAINT], "*->Pencl||Button") == \
		"No suggestion: the application takes too much time to give its elements."


@pytest.mark.parametrize("quick_search_duration, name", [(3.0, "Text editor"), (-1.0, None)])
def test_all_the_elements_are_only_read_if_the_application_is_fast(
		changed_applications, monkeypatch, quick_search_duration, name):
	"""
	Tests that an element whose type and name changed is not searched among all the elements of the window if the first
	searches, among the elements of the same type or of the same name, were long.
	"""
	monkeypatch.setattr(repair, "_QUICK_SEARCH_DURATION", quick_search_duration)
	assert ("with \"*->Text editor||Document\"" in _suggestion([NOTEPAD], "Text Editor||Edit")) == (name is not None)


@pytest.mark.parametrize("text, string", [
	("*->Save As...||Button", '"*->Save As...||Button"'),
	("D:\\a\\b \"c\" 'd'\t||Text", '"D:\\\\a\\\\b \\"c\\" \'d\'\\t||Text"'),
	("Propriétés\xa0:||Text", '"Propriétés\\xa0:||Text"'),
])
def test_the_strings_of_the_suggestions(text, string):
	"""Tests that the message gives the paths as strings that can be copied in a script."""
	assert repair._in_script(text) == string
	assert ast.literal_eval(string) == text
	for item in ("*\\" + text, ["*", text], "*\\Scene\\"):
		assert ast.literal_eval(repair._item_in_script(item)[len("item="):]) == item


@pytest.mark.parametrize("old_name, new_name, minimum, maximum", [
	("Save", "Save", 1.0, 1.0),
	("Save", "Save\tCtrl+S", 0.99, 0.99),
	("Save As...", "Save as", 0.95, 0.95),
	("Resize", "Resize and skew", 0.9, 0.9),
	("Skew", "Resize and skew", 0.8, 0.8),
	("Brightness/Contrast", "Brightness and contrast", 0.8, 0.95),
	("Propriétés", "Propriété", 0.9, 1.0),
	("Channel 1", "Channel 2", 0.6, 0.6),
	("Cut", "Out", 0.0, 0.0),
	("Name", "Surname", 0.0, 0.0),
	("OK", "Cancel", 0.0, 0.0),
	("Name" * 300, "Name" * 299, 0.0, 0.0),
	("...", "---", 0.0, 0.0),
	("", "Cancel", 0.0, 0.0),
])
def test_the_similarity_of_two_names(old_name, new_name, minimum, maximum):
	"""Tests the similarity of the name of a script and of the one of an element."""
	assert minimum <= repair.name_similarity(old_name, new_name) <= maximum
	assert minimum <= repair.name_similarity(new_name, old_name) <= maximum


################################################################################################
#                           Tests of the other functions of the player                         #
################################################################################################

@pytest.fixture
def no_sleep(monkeypatch):
	"""Replaces 'time.sleep' by a function that does not wait."""
	monkeypatch.setattr(time, "sleep", lambda seconds: None)


@pytest.fixture
def native_window_handle(monkeypatch):
	"""Sets the native window handle used by the searches to 1234, and restores it after the test."""
	monkeypatch.setattr(core, "native_window_handle", 1234)
	return 1234


def _assert_message_is_a_sentence(exception):
	"""Asserts that the exception was built with one string, not with several arguments displayed as a tuple."""
	assert len(exception.args) == 1
	assert isinstance(exception.args[0], str)
	assert not str(exception).startswith("(")


# ---------------------------------------- menu_click ----------------------------------------

class _FakeMenu:
	"""Replaces 'find_all', 'move', 'click' and the mouse cursor position in the tests of 'menu_click'."""

	def __init__(self, monkeypatch, items_by_name, cursor_pos=(100, 100)):
		self.items_by_name = items_by_name
		self.clicked_positions = []
		monkeypatch.setattr(player, "win32api_GetCursorPos", lambda: cursor_pos)
		monkeypatch.setattr(player, "find_all", self.find_all)
		monkeypatch.setattr(player, "move", lambda *args, **kwargs: None)
		monkeypatch.setattr(player, "click", lambda position, **kwargs: self.clicked_positions.append(position))

	def find_all(self, element_path=None, timeout=None):
		for name, items in self.items_by_name.items():
			if name + "||MenuItem" in element_path:
				return list(items)
		return []


def _menu_item(name, mid_x, mid_y):
	"""Returns a fake menu item of 50 x 20 pixels whose middle is (mid_x, mid_y)."""
	menu = _FakeElement("||Menu", left=0, top=0, width=1000, height=1000)
	return _FakeElement(name + "||MenuItem", left=mid_x - 25, top=mid_y - 10, width=50, height=20, parent=menu)


def test_menu_click_clicks_on_the_nearest_item(monkeypatch, no_sleep, native_window_handle):
	"""
	Tests that 'menu_click' clicks on the item that is the nearest to the mouse cursor.

	Several items have the same name: the vertical distance must be taken into account.
	"""
	far_below = _menu_item("Open", 100, 500)  # same x as the mouse cursor, but 400 pixels below
	near = _menu_item("Open", 150, 110)
	menu = _FakeMenu(monkeypatch, {"Open": [far_below, near]}, cursor_pos=(100, 100))
	assert player.menu_click("Open") is near
	assert menu.clicked_positions == [(150, 110)]


def test_menu_click_restores_the_path_and_the_window_handle(monkeypatch, no_sleep, native_window_handle):
	"""Tests that 'menu_click' clicks on each item and restores the current UIPath and the native window handle."""
	file_item, new_item = _menu_item("File", 20, 10), _menu_item("New", 30, 40)
	menu = _FakeMenu(monkeypatch, {"File": [file_item], "New": [new_item]})
	with UIPath("Window||Window"):
		assert player.menu_click("File->New") is file_item
		assert UIPath.get_full_path() == "Window||Window"
	assert menu.clicked_positions == [(20, 10), (30, 40)]
	assert core.get_native_window_handle() == native_window_handle


def test_menu_click_fails_when_a_menu_item_is_not_found(monkeypatch, no_sleep, native_window_handle):
	"""
	Tests that 'menu_click' raises FailedSearch, not IndexError, when a menu item is not found.

	It must restore the current UIPath and the native window handle.
	"""
	_FakeMenu(monkeypatch, {"File": [_menu_item("File", 20, 10)]})
	with UIPath("Window||Window"):
		with pytest.raises(FailedSearch, match="New") as exc_info:
			player.menu_click("File->New")
		assert UIPath.get_full_path() == "Window||Window"
	_assert_message_is_a_sentence(exc_info.value)
	assert core.get_native_window_handle() == native_window_handle


# --------------------------------------- drag_and_drop ---------------------------------------

class _FakeMouse:
	"""
	Replaces 'move', the mouse events, the mouse cursor position, the clock, and the messages sent to the windows, in the
	tests of 'drag_and_drop'.

	'log' is the sequence of what 'drag_and_drop' did. The handle of the window at a point is the point itself. The windows
	answer to the messages after the durations of 'answers', and then at once. None is a window that does not answer.
	"""

	SCREEN_SIZE = (1920, 1080)

	def __init__(self, monkeypatch, positions, answers=()):
		self.positions = positions  # {element path: position of the element}
		self.cursor_pos = (0, 0)
		self.answers = list(answers)
		self.clock = 1000.0
		self.log = []
		monkeypatch.setattr(player, "move", self.move)
		monkeypatch.setattr(player, "win32api_mouse_event", self.mouse_event)
		monkeypatch.setattr(player, "win32api_GetCursorPos", lambda: self.cursor_pos)
		monkeypatch.setattr(player, "win32api_GetSystemMetrics", lambda index: self.SCREEN_SIZE[index])
		monkeypatch.setattr(player, "win32gui_WindowFromPoint", lambda point: point)
		monkeypatch.setattr(player, "win32gui_SendMessageTimeout", self.send_message)
		monkeypatch.setattr(time, "time", lambda: self.clock)
		monkeypatch.setattr(time, "sleep", self.sleep)

	def sleep(self, seconds):
		self.clock += seconds
		self.log.append(("pause", seconds))

	def send_message(self, handle, message, wparam, lparam, flags, timeout):
		self.log.append(("message to", handle))
		answer = self.answers.pop(0) if self.answers else 0.0
		self.clock += min(answer or 0.0, timeout / 1000)
		if answer is None or answer > timeout / 1000:
			raise OSError("SendMessageTimeout")

	def move(self, element_path, duration=None, **kwargs):
		if element_path not in self.positions:
			raise FailedSearch("No element found")
		self.log.append(("move to", element_path))
		if duration != -1:
			self.cursor_pos = self.positions[element_path]
		return element_path

	def mouse_event(self, event, x=0, y=0):
		if event == player.MOUSEEVENTF_MOVE | player.MOUSEEVENTF_ABSOLUTE:
			# x and y are normalized absolute coordinates: 0..65535
			self.cursor_pos = (round(x * (self.SCREEN_SIZE[0] - 1) / 65535), round(y * (self.SCREEN_SIZE[1] - 1) / 65535))
			self.log.append(("mouse at", self.cursor_pos))
		else:
			self.log.append(event)

	def positions_after_the_arrival(self):
		"""Returns the positions of the mouse cursor set by the mouse events sent after the move to the destination."""
		return [entry[1] for entry in self.log if isinstance(entry, tuple) and entry[0] == "mouse at"]


def test_drag_and_drop_sequence(monkeypatch):
	"""
	Tests the sequence of 'drag_and_drop'.

	The button is pressed on the source, then there is a pause, and the move to the destination. Then there is 2 times a
	small move back and forth on the path that was followed, a pause, and a message to the windows of the source and of the
	destination, before the release.
	Some applications ignore the drop when the button is released as soon as the mouse arrives on the destination.
	"""
	mouse = _FakeMouse(monkeypatch, {"Source||Pane": (100, 100), "Destination||Pane": (300, 100)})
	pause = player._DRAG_AND_DROP_PAUSE
	assert pause > 0
	assert player.drag_and_drop("Source||Pane", "Destination||Pane", duration=0) == "Destination||Pane"
	messages = [entry for entry in mouse.log if isinstance(entry, tuple) and entry[0] == "message to"]
	assert sorted(messages) == [("message to", (100, 100))] * 2 + [("message to", (300, 100))] * 2
	assert [entry for entry in mouse.log if entry not in messages] == [
		("move to", "Source||Pane"),
		player.MOUSEEVENTF_LEFTDOWN,
		("pause", pause),
		("move to", "Destination||Pane"),
		("mouse at", (298, 100)),
		("mouse at", (300, 100)),
		("pause", pause / 2),
		("mouse at", (298, 100)),
		("mouse at", (300, 100)),
		("pause", pause / 2),
		player.MOUSEEVENTF_LEFTUP]


@pytest.mark.parametrize("answers, nb_messages", [
	([], 2), ([1.5], 3), ([0.0, 0.7, 0.0, 2.0], 6), ([0.05, 0.05], 2), ([None], 2),
], ids=["ready", "slow to start", "slow several times", "almost ready", "closed window"])
def test_drag_and_drop_waits_for_the_application(monkeypatch, answers, nb_messages):
	"""
	Tests that the button is released when the application answers at once to 2 messages in a row, and that the mouse moves
	over the destination before each message.

	Before, an application that needed 0.5 s to start the drag missed the drop: the button was already released.
	"""
	mouse = _FakeMouse(monkeypatch, {"Source||Pane": (100, 100), "Destination||Pane": (300, 100)}, answers)
	monkeypatch.setattr(player, "win32gui_WindowFromPoint", lambda point: 1)  # the same window
	player.drag_and_drop("Source||Pane", "Destination||Pane", duration=0)
	before_a_message = [("mouse at", (298, 100)), ("mouse at", (300, 100)), ("pause", 0.1), ("message to", 1)]
	assert mouse.log[4:] == before_a_message * nb_messages + [player.MOUSEEVENTF_LEFTUP]


def test_drag_and_drop_waits_for_the_application_of_the_destination(monkeypatch):
	"""Tests that the application of the destination is waited for too, when it is not the one of the source."""
	mouse = _FakeMouse(monkeypatch, {"Source||Pane": (100, 100), "Destination||Pane": (300, 100)})
	ready_at = mouse.clock + 4

	def send_message(handle, *args):
		if handle == (300, 100):
			mouse.clock = max(mouse.clock, ready_at)

	monkeypatch.setattr(player, "win32gui_SendMessageTimeout", send_message)
	player.drag_and_drop("Source||Pane", "Destination||Pane", duration=0)
	assert ready_at < mouse.clock < ready_at + 0.3


def test_drag_and_drop_does_not_wait_forever(monkeypatch):
	"""Tests that the button is released after about 10 s when the application is always busy."""
	mouse = _FakeMouse(monkeypatch, {"Source||Pane": (100, 100), "Destination||Pane": (300, 100)}, [0.5] * 1000)
	start = mouse.clock
	player.drag_and_drop("Source||Pane", "Destination||Pane", duration=0)
	assert 10 <= mouse.clock - start < 12
	assert mouse.log[-1] == player.MOUSEEVENTF_LEFTUP


def test_drag_and_drop_of_items(monkeypatch):
	"""Tests that 'drag_and_drop' moves the mouse cursor to an item of its source, then to an item of its destination."""
	_FakeMouse(monkeypatch, {})
	items = []
	monkeypatch.setattr(player, "move", lambda element_path, item=None, **kwargs: items.append((element_path, item)))
	player.drag_and_drop("||Tree", "||Tree", duration=-1, item1=r"*\Camion", item2=["*", "Voiture"])
	player.drag_and_drop("||Button", "||Pane", duration=-1)
	assert items == [("||Tree", r"*\Camion"), ("||Tree", ["*", "Voiture"]), ("||Button", None), ("||Pane", None)]


def test_drag_and_drop_moves_back_and_forth_on_the_path(monkeypatch):
	"""Tests that the small move before the release goes 2 pixels back towards the source, whatever the direction."""
	mouse = _FakeMouse(monkeypatch, {"Source||Pane": (500, 500), "Destination||Pane": (530, 540)})
	player.drag_and_drop("Source||Pane", "Destination||Pane", duration=0, button=player.ButtonLocation.right)
	assert mouse.positions_after_the_arrival() == [(529, 538), (530, 540)] * 2
	assert mouse.log[1] == player.MOUSEEVENTF_RIGHTDOWN
	assert mouse.log[-1] == player.MOUSEEVENTF_RIGHTUP
	assert mouse.cursor_pos == (530, 540)


def test_drag_and_drop_does_not_move_back_and_forth_when_the_mouse_does_not_move(monkeypatch):
	"""
	Tests that 'drag_and_drop' does not move back and forth when the mouse cursor does not move.

	The destination is the source, or the duration is -1 (the mouse cursor doesn't move).
	"""
	mouse = _FakeMouse(monkeypatch, {"Source||Pane": (100, 100), "Destination||Pane": (100, 100)})
	player.drag_and_drop("Source||Pane", "Destination||Pane", duration=0)
	assert mouse.positions_after_the_arrival() == []

	mouse = _FakeMouse(monkeypatch, {"Source||Pane": (100, 100), "Destination||Pane": (300, 100)})
	player.drag_and_drop("Source||Pane", "Destination||Pane", duration=-1)
	assert mouse.positions_after_the_arrival() == []
	assert mouse.log[-1] == player.MOUSEEVENTF_LEFTUP


def test_drag_and_drop_releases_the_button_when_the_destination_is_not_found(monkeypatch):
	"""Tests that 'drag_and_drop' releases the mouse button when the destination element is not found."""
	mouse = _FakeMouse(monkeypatch, {"Source||Pane": (100, 100)})
	with pytest.raises(FailedSearch):
		player.drag_and_drop("Source||Pane", "Destination||Pane", duration=0)
	assert [entry for entry in mouse.log if not isinstance(entry, tuple)] == [player.MOUSEEVENTF_LEFTDOWN, player.MOUSEEVENTF_LEFTUP]
	assert mouse.log[-1] == player.MOUSEEVENTF_LEFTUP



def test_move_to_an_absolute_path_written_by_the_recorder(monkeypatch):
	"""
	Tests the absolute path written by the recorder for the destination of a drag and drop in another window.

	The path of the UIPath block is not added to it, and the relative coordinates written before "~Absolute_UIPath" are
	used.
	"""
	destination = _FakeElement("W2||Window->Z||Button", left=100, top=200, width=102, height=42)
	searched_paths = []
	monkeypatch.setattr(
		player, "find_elements", lambda full_element_path=None: searched_paths.append(full_element_path) or [destination])
	moves = []
	monkeypatch.setattr(player, "_move", lambda x, y, xd, yd, duration: moves.append((xd, yd)))
	monkeypatch.setattr(player, "win32api_GetCursorPos", lambda: (0, 0))
	path = "W2||Window->Z||Button%(50.00,-50.00)~Absolute_UIPath"
	assert get_entry(get_entry_list(path)[-1]) == ("Z", "Button", None, (50.0, -50.0))
	with UIPath("W1||Window"):
		with UIPath("P||Pane"):
			assert player.move(path, duration=0) is destination
	assert searched_paths == [path]
	assert moves == [(151 + 25, 221 - 10)]  # center of the button + 50% and -50% of its half width and height


def test_find_elements_in_a_window(monkeypatch, native_window_handle):
	"""
	Tests that core.find_elements searches in the window given to it, else in the window of the application given to
	focus_on_application.

	The recorder gives the window under the mouse cursor: before, it set it for all the searches, those of a replay too.
	"""
	handles = []
	monkeypatch.setattr(core, "find_window_candidates", lambda root_entry, handle=None: handles.append(handle) or [])
	assert core.find_elements("W||Window->B||Button", window_handle=42) == []
	assert core.find_elements("W||Window->B||Button") == []
	assert handles == [42, native_window_handle]
	assert core.get_native_window_handle() == native_window_handle


# ---------------------------------------- select_file ----------------------------------------

class _FakeFileDialog:
	"""Replaces 'find', the clicks and 'send_keys' in the tests of 'select_file'."""

	def __init__(self, monkeypatch, current_folder):
		self.current_folder = current_folder
		self.sent_keys = []
		monkeypatch.setattr(player, "find", lambda *args, **kwargs: self)
		monkeypatch.setattr(player, "click", lambda *args, **kwargs: None)
		monkeypatch.setattr(player, "double_left_click", lambda *args, **kwargs: None)
		monkeypatch.setattr(player, "send_keys", lambda str_keys, **kwargs: self.sent_keys.append(str_keys))

	def set_focus(self):
		pass

	def get_value(self):
		return self.current_folder


def test_select_file_does_not_type_the_folder_when_it_is_the_current_one(monkeypatch):
	"""Tests that 'select_file' does not type the folder when the file dialog is already in the folder of the file."""
	dialog = _FakeFileDialog(monkeypatch, current_folder="C:/Users/me/Documents")
	player.select_file("Open||Window", "C:/Users/me/Documents/file.txt")
	assert dialog.sent_keys == ["{ENTER}", "file.txt{ENTER}"]


@pytest.mark.skipif(sys.platform != "win32", reason="Windows paths")
def test_select_file_compares_the_folders_as_windows_paths(monkeypatch):
	"""Tests that 'select_file' ignores the case and the kind of slashes when it compares the folders."""
	dialog = _FakeFileDialog(monkeypatch, current_folder="c:\\users\\me\\documents")
	player.select_file("Open||Window", "C:/Users/me/Documents/file.txt")
	assert dialog.sent_keys == ["{ENTER}", "file.txt{ENTER}"]


def test_select_file_types_the_folder_when_it_is_not_the_current_one(monkeypatch):
	"""Tests that 'select_file' types the folder when the file dialog is in another folder."""
	dialog = _FakeFileDialog(monkeypatch, current_folder="C:/Users/me/Pictures")
	player.select_file("Open||Window", "C:/Users/me/Documents/file.txt")
	assert dialog.sent_keys == [str(pathlib.Path("C:/Users/me/Documents")), "{ENTER}", "file.txt{ENTER}"]


def test_select_file_types_the_folder_when_slow_path_typing_is_forced(monkeypatch):
	"""Tests that 'select_file' always types the folder when 'force_slow_path_typing' is True."""
	dialog = _FakeFileDialog(monkeypatch, current_folder="C:/Users/me/Documents")
	player.select_file("Open||Window", "C:/Users/me/Documents/file.txt", force_slow_path_typing=True)
	assert dialog.sent_keys == [str(pathlib.Path("C:/Users/me/Documents")), "{ENTER}", "file.txt{ENTER}"]


# ------------------------------------- start_application -------------------------------------

@pytest.mark.parametrize("cmd_line, exe_name", [
	('"C:\\Program Files\\App\\app.exe" -x', "app.exe"),
	("C:\\Program Files\\App\\App.EXE -x", "app.exe"),
	("notepad.exe file.txt", "notepad.exe"),
	("calc", "calc.exe"),
	('"C:\\Tools\\tool" -x', "tool.exe"),
	('python "C:\\Scripts\\run.exe"', "python.exe"),
	("", None),
])
def test_exe_name(cmd_line, exe_name):
	"""Tests the name of the executable file found in a command line."""
	assert player._exe_name(cmd_line) == exe_name


class _FakeProcess:
	"""Stands for a psutil.Process."""

	def __init__(self, fake_psutil, pid, name, create_time=0.0, parent_pid=None, running=True):
		self.fake_psutil = fake_psutil
		self.pid = pid
		self.info = {"name": name, "create_time": create_time}
		self.parent_pid = parent_pid
		self.running = running

	def children(self, recursive=False):
		children = [p for p in self.fake_psutil.processes.values() if p.parent_pid == self.pid and p.running]
		if recursive:
			for child in list(children):
				children += child.children(recursive=True)
		return children

	def is_running(self):
		return self.running

	def name(self):
		return self.info["name"]


class _FakePsutil:
	"""Replaces the 'psutil' module: 'processes' are the processes of the system, by ID."""

	class Error(Exception):
		pass

	class NoSuchProcess(Error):
		pass

	def __init__(self):
		self.processes = {}

	def add(self, pid, name, create_time=0.0, parent_pid=None, running=True):
		self.processes[pid] = _FakeProcess(self, pid, name, create_time, parent_pid, running)

	def Process(self, pid):
		process = self.processes.get(pid)
		if process is None or not process.running:
			raise self.NoSuchProcess(pid)
		return process

	def process_iter(self, attrs=None):
		return [p for p in self.processes.values() if p.running]


def test_candidate_pids(monkeypatch):
	"""
	Tests the processes that may own the window of a started application.

	They are the launcher, its descendants and the processes of the same executable started after the launcher, but
	not the older processes of this executable nor the other processes.
	"""
	fake_psutil = _FakePsutil()
	fake_psutil.add(100, "launcher.exe", create_time=1000.0)
	fake_psutil.add(101, "helper.exe", create_time=1000.5, parent_pid=100)
	fake_psutil.add(102, "worker.exe", create_time=1000.6, parent_pid=101)
	fake_psutil.add(200, "app.exe", create_time=1001.0)  # started by the launcher, but not its child
	fake_psutil.add(201, "App.exe", create_time=900.0)  # an older instance of the application
	fake_psutil.add(300, "other.exe", create_time=1001.0)
	monkeypatch.setattr(player, "psutil", fake_psutil)
	assert player._candidate_pids(100, "app.exe", t_start=1000.0) == {100, 101, 102, 200}
	assert player._candidate_pids(100, None, t_start=1000.0) == {100, 101, 102}


def test_candidate_pids_when_the_launcher_has_exited(monkeypatch):
	"""Tests the candidate processes when the launcher has already exited."""
	fake_psutil = _FakePsutil()
	fake_psutil.add(100, "launcher.exe", running=False)
	fake_psutil.add(200, "app.exe", create_time=1001.0)
	monkeypatch.setattr(player, "psutil", fake_psutil)
	assert player._candidate_pids(100, "app.exe", t_start=1000.0) == {100, 200}


class _FakeDesktopForStart:
	"""
	Replaces pywinauto.Application, findwindows.find_windows, GetWindowThreadProcessId, psutil and time.

	It is used in the tests of 'start_application'.
	Each search of the windows returns the next list of 'windows_lists' (the last one is repeated). A window is a tuple
	(handle, pid of the process that owns it, title).
	"""

	def __init__(self, monkeypatch, *windows_lists, launcher_pid=100, launcher_running=True):
		self.windows_lists = windows_lists
		self.search_count = 0
		self.find_windows_kwargs = []
		self.fake_psutil = _FakePsutil()
		self.fake_psutil.add(launcher_pid, "launcher.exe", create_time=1000.0, running=launcher_running)
		self.launcher_pid = launcher_pid
		self.now = 1000.0
		self.owners = {}
		self.started_cmd_lines = []
		monkeypatch.setattr(player, "psutil", self.fake_psutil)
		monkeypatch.setattr(player, "pywinauto", self)
		monkeypatch.setattr(player, "findwindows", self)
		monkeypatch.setattr(player, "win32process_GetWindowThreadProcessId", self.get_window_thread_process_id)
		monkeypatch.setattr(time, "time", lambda: self.now)
		monkeypatch.setattr(time, "sleep", self.sleep)

	def sleep(self, seconds):
		self.now += seconds

	# --- pywinauto.Application
	def Application(self, backend=None):
		self.process = None
		return self

	def start(self, cmd_line=None, **kwargs):
		self.started_cmd_lines.append(cmd_line)
		self.process = self.launcher_pid

	# --- findwindows.find_windows
	def find_windows(self, **kwargs):
		self.find_windows_kwargs.append(kwargs)
		assert kwargs.get("top_level_only", True) is True
		assert kwargs.get("visible", kwargs.get("visible_only")) is True
		windows = self.windows_lists[min(self.search_count, len(self.windows_lists) - 1)]
		self.search_count += 1
		for handle, pid, title in windows:
			self.owners[handle] = pid
		title_re = kwargs.get("name_re", kwargs.get("title_re"))
		return [handle for handle, pid, title in windows if title_re is None or re.match(title_re, title)]

	def get_window_thread_process_id(self, handle):
		if handle not in self.owners:
			raise Exception("Invalid window handle")
		return 1, self.owners[handle]


def test_start_application_returns_the_new_window_of_the_application(monkeypatch, native_window_handle):
	"""
	Tests that 'start_application' returns the first new window of the started process.

	It ignores the windows that were already there and the new windows of other applications.
	"""
	desktop = _FakeDesktopForStart(
		monkeypatch,
		[(1, 100, "Old window of the application"), (2, 300, "Other application")],  # before the start
		[(1, 100, "Old window of the application"), (2, 300, "Other application")],
		[(3, 300, "Notification"), (1, 100, "Old window of the application"), (2, 300, "Other application")],
		[(3, 300, "Notification"), (4, 100, "Application"), (1, 100, "Old window of the application")])
	application = player.start_application("app.exe -x")
	assert desktop.started_cmd_lines == ["app.exe -x"]
	assert application.native_window_handle == 4
	assert application.app is desktop
	assert core.get_native_window_handle() == 4


def test_start_application_with_a_launcher_that_exits(monkeypatch, native_window_handle):
	"""
	Tests 'start_application' with a launcher that starts the real executable then exits.

	The window of the executable started after the launcher is returned, not the window of an older instance.
	"""
	desktop = _FakeDesktopForStart(monkeypatch, [(1, 201, "Old instance")], [(1, 201, "Old instance"), (2, 200, "App")])
	desktop.fake_psutil.add(201, "app.exe", create_time=900.0)
	desktop.fake_psutil.add(200, "app.exe", create_time=1000.5)
	desktop.fake_psutil.processes[100].running = False
	assert player.start_application('"C:\\Program Files\\App\\app.exe"').native_window_handle == 2


def test_start_application_with_a_uwp_application(monkeypatch, native_window_handle):
	"""
	Tests 'start_application' with a UWP application like the Calculator.

	The launcher exits at once and the main window belongs to ApplicationFrameHost.exe, a process of the system that is
	not related to the launcher.
	"""
	desktop = _FakeDesktopForStart(
		monkeypatch,
		[(1, 500, "Calculator")],  # a first Calculator, owned by ApplicationFrameHost.exe
		[(2, 500, "Calculator"), (1, 500, "Calculator")],
		launcher_running=False)
	desktop.fake_psutil.add(500, "ApplicationFrameHost.exe", create_time=10.0)
	assert player.start_application("calc").native_window_handle == 2


def test_start_application_ignores_uwp_windows_while_the_launcher_is_running(monkeypatch, native_window_handle):
	"""
	Tests that 'start_application' ignores the new windows of ApplicationFrameHost.exe while the launcher is running.

	Such a window belongs to another UWP application, not to the started application.
	"""
	desktop = _FakeDesktopForStart(
		monkeypatch,
		[],
		[(1, 500, "Settings")],
		[(1, 500, "Settings"), (2, 100, "Application")])
	desktop.fake_psutil.add(500, "ApplicationFrameHost.exe", create_time=10.0)
	assert player.start_application("app.exe").native_window_handle == 2


def test_start_application_with_title_re(monkeypatch, native_window_handle):
	"""Tests that 'start_application' returns the first new window whose title matches title_re (not the splash screen)."""
	desktop = _FakeDesktopForStart(
		monkeypatch,
		[],
		[(1, 100, "Splash screen")],
		[(1, 100, "Splash screen")],
		[(2, 100, "My App - Document 1"), (1, 100, "Splash screen")])
	assert player.start_application("app.exe", title_re="My App - .*").native_window_handle == 2
	assert any(kwargs.get("name_re", kwargs.get("title_re")) == "My App - .*" for kwargs in desktop.find_windows_kwargs)


def test_start_application_ignores_a_window_destroyed_during_the_search(monkeypatch, native_window_handle):
	"""Tests that 'start_application' ignores a window that is destroyed while it is searched."""
	desktop = _FakeDesktopForStart(monkeypatch, [], [(1, 100, "Destroyed"), (2, 100, "Application")])
	real_find_windows = desktop.find_windows

	def find_windows(**kwargs):
		handles = real_find_windows(**kwargs)
		desktop.owners.pop(1, None)  # window 1 is destroyed before its process is read
		return handles

	monkeypatch.setattr(player, "findwindows", type("FindWindows", (), {"find_windows": staticmethod(find_windows)}))
	assert player.start_application("app.exe").native_window_handle == 2


def test_start_application_fails_when_no_window_appears(monkeypatch, native_window_handle):
	"""Tests that 'start_application' raises TimeoutError after the timeout when no window of the application appears."""
	desktop = _FakeDesktopForStart(monkeypatch, [(1, 300, "Other application")], [(1, 300, "Other application"), (2, 300, "Other")])
	with pytest.raises(TimeoutError, match="app.exe") as exc_info:
		player.start_application("app.exe", timeout=3)
	_assert_message_is_a_sentence(exc_info.value)
	assert 3.0 <= desktop.now - 1000.0 <= 4.0  # it waited the timeout
	assert core.get_native_window_handle() == native_window_handle


def test_start_application_fails_at_once_when_timeout_is_0(monkeypatch, native_window_handle):
	"""Tests that 'start_application' searches the window once, then raises TimeoutError, when timeout is 0."""
	desktop = _FakeDesktopForStart(monkeypatch, [])
	with pytest.raises(TimeoutError):
		player.start_application("app.exe", timeout=0)
	assert desktop.search_count == 2  # the windows before the start, then one search


class _FakeWindow:
	"""Stands for a top level window in the test of 'start_application' with main_window_uipath."""

	def __init__(self, handle):
		self.handle = handle


class _FakePywinautoWithDesktop:
	"""
	Replaces the 'pywinauto' module in the test of 'start_application' with main_window_uipath.

	Each call to 'Desktop().windows()' returns the next list of 'windows_lists', the last one is repeated.
	"""

	def __init__(self, *windows_lists):
		self.windows_lists = windows_lists
		self.call_count = 0

	def Desktop(self, **kwargs):
		return self

	def Application(self, **kwargs):
		return self

	def start(self, **kwargs):
		pass

	def windows(self):
		self.call_count += 1
		return list(self.windows_lists[min(self.call_count, len(self.windows_lists)) - 1])


def test_start_application_with_main_window_uipath(monkeypatch, no_sleep, native_window_handle):
	"""
	Tests that 'start_application' with main_window_uipath connects to the main window found with this UIPath.

	The main windows that were there before the start are excluded.
	"""
	old_window, splash_screen = _FakeWindow(1), _FakeWindow(2)
	connect_kwargs = []

	def connect_application(**kwargs):
		connect_kwargs.append(kwargs)
		return player.UIApplication(app=None, native_window_handle=3)

	monkeypatch.setattr(player, "pywinauto", _FakePywinautoWithDesktop([old_window], [old_window, splash_screen]))
	monkeypatch.setattr(player, "connect_application", connect_application)
	application = player.start_application("app.exe", timeout=7, main_window_uipath="App||Window")
	assert application.native_window_handle == 3
	assert core.get_native_window_handle() == 3
	assert connect_kwargs == [{"exclude_main_windows": [old_window], "main_window_uipath": "App||Window", "timeout": 7}]


def test_start_application_with_main_window_uipath_fails_when_no_window_appears(monkeypatch, no_sleep, native_window_handle):
	"""Tests that 'start_application' with main_window_uipath raises TimeoutError when no new window appears."""
	monkeypatch.setattr(player, "pywinauto", _FakePywinautoWithDesktop([_FakeWindow(1)]))
	with pytest.raises(TimeoutError, match="app.exe") as exc_info:
		player.start_application("app.exe", timeout=0, main_window_uipath="App||Window")
	_assert_message_is_a_sentence(exc_info.value)


class _FakeApplicationWithTwoMainWindows:
	"""
	Replaces pywinauto.Application in the tests of 'connect_application': an application with two main windows, "First"
	(handle 1) and "Second" (handle 2). Its top window is "Second".
	"""

	def __init__(self):
		self.connect_kwargs = None
		self.window_criteria = []

	def connect(self, **kwargs):
		self.connect_kwargs = kwargs

	def window(self, **criteria):
		self.window_criteria.append(criteria)
		handles = [
			handle for name, handle in (("First", 1), ("Second", 2))
			if criteria.get('handle', handle) == handle and criteria.get('name', name) == name and
			re.fullmatch(criteria.get('name_re', '.*'), name)]
		return types.SimpleNamespace(find=lambda: types.SimpleNamespace(handle=handles[0]))

	def top_window(self):
		return types.SimpleNamespace(find=lambda: types.SimpleNamespace(handle=2))


def _connect_to_the_fake_application(monkeypatch, **kwargs):
	"""
	Calls 'connect_application' with kwargs, on _FakeApplicationWithTwoMainWindows.

	:return: The handle of the main window of the application returned by connect_application, and the fake application
	"""
	application = _FakeApplicationWithTwoMainWindows()
	monkeypatch.setattr(player, "pywinauto", types.SimpleNamespace(Application=lambda backend: application))
	return player.connect_application(**kwargs).native_window_handle, application


@pytest.mark.parametrize("kwargs, window_criteria", [
	({'title': "First"}, {'name': "First"}),
	({'name': "First", 'timeout': 5, 'retry_interval': 0.5}, {'name': "First"}),
	({'process': 42, 'title_re': "Fir.*"}, {'name_re': "Fir.*"}),
	({'handle': 1}, {'handle': 1}),
	({'name': "First", 'backend': "uia"}, {'name': "First"}),
])
def test_connect_application_keeps_the_main_window_given_by_the_keywords(monkeypatch, kwargs, window_criteria):
	"""
	Tests that the main window of the application returned by 'connect_application' is the window given by the
	keywords, and not the top window of the application, which can be another of its main windows.

	The keywords that do not designate a window are not given to pywinauto to find it: pywinauto refuses 'pid' with
	the application, and 'path', 'timeout', 'retry_interval' and 'backend' are not search keywords.
	"""
	handle, application = _connect_to_the_fake_application(monkeypatch, **kwargs)
	assert handle == 1
	assert application.connect_kwargs == player._translate_pywinauto_kwargs(kwargs)
	assert application.window_criteria == [window_criteria]


@pytest.mark.parametrize("kwargs", [
	{'process': 42},
	{'pid': 42, 'timeout': 5},
	{'path': "app.exe", 'timeout': 5, 'retry_interval': 0.5},
])
def test_connect_application_keeps_the_top_window_without_keywords_of_a_window(monkeypatch, kwargs):
	"""Tests that with only a process, a path or a timeout, the main window is the top window of the application."""
	handle, application = _connect_to_the_fake_application(monkeypatch, **kwargs)
	assert handle == 2
	assert application.window_criteria == []


def test_connect_application_with_main_window_uipath_keeps_the_window_found(monkeypatch, no_sleep):
	"""
	Tests that the main window of the application returned by 'connect_application' with main_window_uipath is the
	window found with this UIPath, and not the top window of the application, a splash screen for example.
	"""
	monkeypatch.setattr(player, "find_main_windows", lambda main_window_uipath="*": [_FakeWindow(1)])
	handle, application = _connect_to_the_fake_application(monkeypatch, main_window_uipath="First||Window", timeout=5)
	assert handle == 1
	assert application.connect_kwargs == {'timeout': 5, 'handle': 1}
	assert application.window_criteria == [{'handle': 1}]


# ------------------------------------- messages of errors -------------------------------------

def test_connect_application_fails_with_a_sentence_when_the_window_is_not_found(monkeypatch, no_sleep):
	"""Tests the message of the FailedSearch raised by 'connect_application' when the main window is not found."""
	monkeypatch.setattr(player, "find_main_windows", lambda main_window_uipath="*": [])
	with pytest.raises(FailedSearch, match="Window not found") as exc_info:
		player.connect_application(main_window_uipath="Not found||Window", timeout=0)
	_assert_message_is_a_sentence(exc_info.value)
	assert "Not found||Window" in str(exc_info.value)


def test_wait_is_ready_fails_with_a_sentence_when_the_element_is_never_ready(monkeypatch):
	"""Tests the message of the TimeoutError raised when an element is never enabled."""
	class DisabledElement:
		def is_enabled(self):
			return False

		def is_visible(self):
			return True

	monkeypatch.setattr(player, "get_wrapper_path", lambda wrapper: "Window||Window->Disabled||Button")
	with pytest.raises(TimeoutError, match="Disabled") as exc_info:
		player.wait_is_ready_try1(DisabledElement(), timeout=0.05)
	_assert_message_is_a_sentence(exc_info.value)


# ------------------------------- find_all, focus_on_application -------------------------------

def test_find_all_returns_an_empty_list_when_no_element_is_found(fake_find_elements, no_sleep):
	"""Tests that 'find_all' returns an empty list, without raising an exception, when no element is found."""
	fake_find_elements([])
	assert player.find_all("Not found||Window->OK||Button", timeout=0.2) == []


def test_find_all_returns_all_the_elements(fake_find_elements):
	"""Tests that 'find_all' returns all the elements that match the path."""
	ok_1, ok_2 = _FakeElement("Window||Window->OK||Button"), _FakeElement("Window||Window->OK||Button")
	fake_find_elements([ok_1, ok_2])
	assert player.find_all("Window||Window->OK||Button", timeout=2) == [ok_1, ok_2]


@pytest.fixture
def fake_window_functions(monkeypatch, no_sleep, native_window_handle):
	"""Replaces the win32gui functions used by 'focus_on_application'. Returns the handles put in the foreground."""
	handles = []
	monkeypatch.setattr(player, "win32gui_IsIconic", lambda handle: False)
	monkeypatch.setattr(player, "win32gui_ShowWindow", lambda handle, command: None)
	monkeypatch.setattr(player, "win32gui_SetWindowPos", lambda handle, *args: handles.append(handle))
	return handles


def test_focus_on_application_with_an_application(fake_window_functions):
	"""Tests 'focus_on_application' with a UIApplication object."""
	player.focus_on_application(player.UIApplication(app=None, native_window_handle=111))
	assert core.get_native_window_handle() == 111
	assert fake_window_functions == [111, 111]


def test_focus_on_application_with_a_window(fake_window_functions):
	"""Tests 'focus_on_application' with the Pywinauto wrapper of a main window, as its documentation allows."""
	player.focus_on_application(_FakeWindow(handle=222))
	assert core.get_native_window_handle() == 222
	assert fake_window_functions == [222, 222]


def test_focus_on_application_with_none(fake_window_functions):
	"""Tests that 'focus_on_application(None)' clears the native window handle used by the searches."""
	player.focus_on_application(None)
	assert core.get_native_window_handle() is None
	assert fake_window_functions == []


# ------------------------------------------ playback ------------------------------------------

@pytest.fixture
def playback_environment(monkeypatch):
	"""Restores 'sys.path' after 'playback', and counts the prompts 'Press Enter to continue...'."""
	prompts = []
	monkeypatch.setattr(sys, "path", list(sys.path))
	monkeypatch.setattr(builtins, "input", lambda prompt="": prompts.append(prompt))
	return prompts


class _FakeStdin:
	def __init__(self, interactive):
		self.interactive = interactive

	def isatty(self):
		return self.interactive


def test_playback_returns_true_when_the_script_succeeds(playback_environment):
	"""Tests that 'playback' returns True when the script is played back without error."""
	assert player.playback(str_code="result = 1 + 1") is True
	assert playback_environment == []


@pytest.mark.parametrize("stdin", [_FakeStdin(interactive=False), None])
def test_playback_does_not_wait_for_enter_when_nobody_can_press_it(monkeypatch, capsys, playback_environment, stdin):
	"""
	Tests that 'playback' returns False and prints the error when the script fails.

	It must not wait for the Enter key when the input is not a console (scheduled task, CI, pythonw.exe).
	"""
	monkeypatch.setattr(sys, "stdin", stdin)
	assert player.playback(str_code="raise ValueError('error raised by the script')") is False
	assert "ValueError: error raised by the script" in capsys.readouterr().err
	assert playback_environment == []


def test_playback_waits_for_enter_in_a_console(monkeypatch, capsys, playback_environment):
	"""Tests that 'playback' still waits for the Enter key after an error when it is run in a console."""
	monkeypatch.setattr(sys, "stdin", _FakeStdin(interactive=True))
	assert player.playback(str_code="raise ValueError('error raised by the script')") is False
	assert "ValueError: error raised by the script" in capsys.readouterr().err
	assert playback_environment == ["Press Enter to continue..."]


def test_playback_does_not_wait_for_enter_when_asked(monkeypatch, capsys, playback_environment):
	"""Tests that 'playback' does not wait for the Enter key after an error when wait_for_enter is False."""
	monkeypatch.setattr(sys, "stdin", _FakeStdin(interactive=True))
	assert player.playback(str_code="raise ValueError('error raised by the script')", wait_for_enter=False) is False
	assert "ValueError: error raised by the script" in capsys.readouterr().err
	assert playback_environment == []


################################################################################################
#                                   Tests of bin/VersionInfo.rc                                #
################################################################################################

def test_version_info_rc_has_the_version_of_the_package():
	"""
	Tests that bin/VersionInfo.rc gives the version of the package, read the same way as by app.get_latest_version.

	app.get_latest_version reads this file on the 'master' branch to tell the users that a new version is available.
	"""
	import pywinauto_recorder
	version_info = pathlib.Path(pywinauto_recorder.__file__).resolve().parent.parent / "bin" / "VersionInfo.rc"
	line = version_info.read_bytes().decode('utf-8')
	latest_version = line.split('ProductVersion')[1].split('"')[2]
	assert latest_version == pywinauto_recorder.__version__


@pytest.mark.parametrize("point, expected", [((50, 50), (50, 50)), ((-10, 50), (0, 50)), ((150, 250), (100, 200))])
def test_nearest_perimeter_point(point, expected):
	"""Tests the point of a rectangle that is the nearest to a point, where menu_click moves the mouse cursor."""
	rectangle = types.SimpleNamespace(left=0, top=0, right=100, bottom=200)
	assert player._nearest_perimeter_point(rectangle, point) == expected


def test_find_elements_or_when_the_search_fails(monkeypatch):
	"""Tests that _find_elements_or returns the default value when the search raises an exception."""
	def find_elements(path):
		raise RuntimeError("element vanished")

	monkeypatch.setattr(player, "find_elements", find_elements)
	previous_elements = ["element"]
	assert player._find_elements_or("Window||Window->OK||Button", previous_elements) is previous_elements


def test_is_instance_started_after_when_the_information_is_not_available():
	"""Tests a process whose creation time cannot be read (access denied): it is not a candidate."""
	process = types.SimpleNamespace(info={"name": "app.exe", "create_time": None})
	assert player._is_instance_started_after(process, "app.exe", 1000.0) is False
	process.info["create_time"] = 1000.5
	assert player._is_instance_started_after(process, "app.exe", 1000.0) is True


def test_window_process_id_of_a_destroyed_window(monkeypatch):
	"""Tests that the process of a window destroyed in the meantime is None."""
	def get_window_thread_process_id(handle):
		raise Exception("Invalid window handle")

	monkeypatch.setattr(player, "win32process_GetWindowThreadProcessId", get_window_thread_process_id)
	assert player._window_process_id(42) is None
	monkeypatch.setattr(player, "win32process_GetWindowThreadProcessId", lambda handle: (1, 300))
	assert player._window_process_id(42) == 300


################################################################################################
#                                     Tests of the package                                     #
################################################################################################

@pytest.mark.parametrize("version", ["0.6.9", "0.6.8", "0.5.4"])
def test_a_pywinauto_older_than_1_0_is_refused(version):
	"""
	Tests the message given when pywinauto 0.6 is installed.

	Before, each search of the player raised a TypeError and was done again until the timeout: a replay printed 🟢
	without end.
	"""
	folder = "C:\\Python38\\Lib\\site-packages\\pywinauto"
	message = "needs pywinauto 1.0 or later, but pywinauto {} is installed in {}".format(version, folder)
	with pytest.raises(ImportError, match=re.escape(message)):
		pywinauto_recorder._check_pywinauto_version(version, folder)


@pytest.mark.parametrize("version", ["1.0.0b1", "1.0.0", "1.1.0", "2.0", "", None, "dev"])
def test_pywinauto_1_0_or_an_unknown_version_is_accepted(version):
	"""Tests that pywinauto 1.0 and later, or a version that cannot be read, are accepted."""
	pywinauto_recorder._check_pywinauto_version(version)
