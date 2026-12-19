import builtins
import ctypes
import io
import os
import pathlib
import re
import socket
import ssl
import sys
import threading
import time
import types
import urllib.error
import warnings
import pytest
from pywinauto_recorder.core import get_entry_list, get_entry, match_entry_list, get_sorted_region
from pywinauto_recorder import backends, core, player, recorder
from pywinauto_recorder import keyboard_shortcuts
from pywinauto_recorder import colors as recorder_colors
from pywinauto_recorder import settings as recorder_settings
from pywinauto_recorder import window_filtering
from pywinauto_recorder.player import UIPath, PlayerSettings, FailedSearch, click
from pywinauto_recorder.settings import DEFAULT_OUTPUT_FOLDER, Settings, load_settings, save_settings
from pywinauto_recorder.keyboard_shortcuts import DEFAULT_SHORTCUTS, parse_shortcut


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
	Tests that a UIPath nested in a UIPath having absolute_path=True does not restore
	the path saved by the absolute UIPath when it exits.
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
	Tests that the parameter 'regex_title' of UIPath, ignored since Pywinauto Recorder 0.6.0,
	is still accepted but emits a warning, and that it does not change the path.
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
	"""
	Replaces 'find_elements': each call returns the next list of 'results', the last one is repeated.
	"""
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
	Tests that '_find' searches again when several elements match a path without index:
	the element is returned as soon as it is the only one that matches the path.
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
	Tests that '_find' pauses between two searches when several elements match the path,
	and that the default pause is 1 second.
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
	Tests that '_find' raises FailedSearch, not IndexError, when the row or the column
	of the [] operator is out of range after the timeout.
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
	Tests that '_find' raises FailedSearch, not IndexError, when the column is out of range
	and the row is given by a reference element: "...#[UIPath of the reference element,column]".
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


@pytest.mark.parametrize("encoding, expected", [("utf-8", "🔎"), ("cp1252", "?")])
def test_find_prints_its_progress_whatever_the_encoding_of_stdout(monkeypatch, fake_find_elements, encoding, expected):
	"""
	Tests that '_find' does not raise UnicodeEncodeError when the encoding of stdout cannot display
	the progress symbols (output redirected to a file or a pipe on Windows): ASCII symbols are printed instead.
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
	Stands for a UI Automation element_info of a fake desktop, in the tests of the searches.

	The requests to the application are counted in 'requests'.
	"""

	requests = 0

	def __init__(self, name, control_type, parent=None):
		self._name, self._control_type, self._parent = name, control_type, parent
		self.children = []
		if parent is not None:
			parent.children.append(self)

	def _read(self, value):
		_TreeElement.requests += 1
		return value

	name = property(lambda self: self._read(self._name))
	control_type = property(lambda self: self._read(self._control_type))
	automation_id = property(lambda self: self._read(self._name + "_id"))
	parent = property(lambda self: self._read(self._parent))

	def descendants(self):
		"""Returns the descendants of the element in the order of the tree, with one request like FindAll."""
		_TreeElement.requests += 1
		descendants, stack = [], list(reversed(self.children))
		while stack:
			element = stack.pop()
			descendants.append(element)
			stack.extend(reversed(element.children))
		return descendants


class _TreeWrapper:
	"""Stands for the Pywinauto wrapper of a _TreeElement."""

	def __init__(self, element_info):
		self.element_info = element_info

	def __eq__(self, other):
		return self.element_info is getattr(other, "element_info", other)

	def __hash__(self):
		return id(self.element_info)


def _tree_element_matches(element, title=None, title_re=None, control_type=None, visible_only=True, enabled_only=False):
	"""Returns True if an element of the fake desktop matches the criteria of a search of Pywinauto 0.6."""
	return (
		(title is None or element._name == title) and (title_re is None or re.match(title_re, element._name) is not None)
		and (control_type is None or element._control_type == control_type))


class _FakeDesktop:
	"""Replaces the desktop of Pywinauto and its searches, in the tests of the searches (backend 'uia')."""

	def __init__(self, monkeypatch):
		self.root = _TreeElement("Desktop", "Pane")
		monkeypatch.setattr(backends.get_backend("uia"), "desktop", self)
		monkeypatch.setattr(backends, "findwindows", self)
		monkeypatch.setattr(backends, "UIAWrapper", _TreeWrapper)

	def windows(self, active_only=False, handle=None, **criteria):
		"""Replaces Desktop.windows: returns the windows that match the criteria."""
		return [_TreeWrapper(window) for window in self.root.children if _tree_element_matches(window, **criteria)]

	def find_elements(self, backend=None, parent=None, top_level_only=True, **criteria):
		"""Replaces findwindows.find_elements: returns the windows, or descendants of parent, that match criteria."""
		parent = getattr(parent, "element_info", parent)
		elements = list(self.root.children) if top_level_only or parent is None else parent.descendants()
		return [element for element in elements if _tree_element_matches(element, **criteria)]

	def element(self, names):
		"""Returns the element at the end of a path of names, like 'Calculator->->Number pad->One'."""
		element = self.root
		for name in names.split("->"):
			element = next(child for child in element.children if child._name == name)
		return element


@pytest.fixture
def desktop(monkeypatch):
	"""Replaces the desktop by a fake desktop: a Calculator window, with its buttons in two groups, and a Notepad window."""
	monkeypatch.setattr(core, "native_window_handle", None)
	for name in ("last_parent_element_info", "last_parent_element_info_path", "last_top_level_parent"):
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


def test_find_elements_in_a_window(monkeypatch, native_window_handle):
	"""
	Tests that core.find_elements searches in the window given to it, else in the window of focus_on_application.

	The recorder gives the window under the mouse cursor: before, it set it for all the searches, those of a replay too.
	"""
	handles = []
	monkeypatch.setattr(core, "find_window_candidates", lambda root_entry, handle=None: handles.append(handle) or [])
	assert core.find_elements("W||Window->B||Button", window_handle=42) == []
	assert core.find_elements("W||Window->B||Button") == []
	assert handles == [42, native_window_handle]
	assert core.get_native_window_handle() == native_window_handle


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
	def automation_id(self):
		self.desktop.forbidden_reads.append((self.handle, "automation_id"))
		return ""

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
	"""Replaces HwndWrapper: the wrapper of a window, with parent() and top_level_parent() of BaseWrapper."""
	backend = types.SimpleNamespace(name="win32")
	desktop = None

	def __init__(self, element_info):
		window = self.desktop.windows.get(element_info.handle)
		if window is None or window.destroyed:
			raise RuntimeError("Invalid window handle: " + str(element_info.handle))  # like InvalidWindowHandle
		self.element_info = element_info
		self.handle = element_info.handle
		self._cache = {}
		if window.tree_roots is not None:
			self.roots = lambda: list(window.tree_roots)  # like TreeViewWrapper.roots

	def friendly_class_name(self):
		return self.desktop.windows[self.handle].friendly_class

	def parent(self):
		parent = self.element_info.parent
		return _FakeHwndWrapper(parent) if parent else None

	def root(self):
		return _FakeHwndWrapper(_FakeWin32ElementInfo())

	def top_level_parent(self):
		if "top_level_parent" not in self._cache:
			parent = self.parent()
			if parent:
				if self.parent() == self.root():
					self._cache["top_level_parent"] = self
				else:
					return self.parent().top_level_parent()
			else:
				self._cache["top_level_parent"] = self
		return self._cache["top_level_parent"]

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
	automation id of win32 must never be read: 'forbidden_reads' lists the reads.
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
		monkeypatch.setattr(backends, "HwndWrapper", _FakeHwndWrapper)
		monkeypatch.setattr(backends, "findwindows", self)
		monkeypatch.setattr(backends, "win32gui", types.SimpleNamespace(
			WindowFromPoint=self.window_from_point, ScreenToClient=self.screen_to_client,
			ChildWindowFromPointEx=self.child_window_from_point_ex, ClientToScreen=self.client_to_screen))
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

	def find_elements(self, title=None, title_re=None, top_level_only=True, visible_only=True, enabled_only=False,
	                  active_only=False, handle=None, parent=None, backend=None, **others):
		"""Like findwindows.find_elements of pywinauto for the backend win32."""
		self.searches.append(dict(title=title, title_re=title_re, top_level_only=top_level_only,
		                          visible_only=visible_only, handle=handle, others=others))
		assert backend == "win32"
		assert "control_type" not in others, "a control type is given to the search of win32"
		if handle is not None:
			return [_FakeHwndElementInfo(handle)]
		if top_level_only:
			handles = self.windows[_DESKTOP_HANDLE].children
		else:
			handles = self.descendants(getattr(parent, "element_info", parent).handle)
		elements = [_FakeHwndElementInfo(h) for h in handles]
		if title is not None:
			elements = [e for e in elements if e.rich_text == title]
		elif title_re is not None:
			elements = [e for e in elements if re.match(title_re, e.rich_text)]
		if visible_only:
			elements = [e for e in elements if e.visible]
		if enabled_only:
			elements = [e for e in elements if e.enabled]
		return elements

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
	# The searches of win32 never give a control type to pywinauto, and the windows of all types are searched
	assert all(search["others"] == {} for search in win32_desktop.searches)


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


def test_win32_application_of(win32_desktop, monkeypatch):
	"""Tests the Application of pywinauto used to wait until an element of win32 is ready."""
	applications = []

	class Application:
		def __init__(self, backend=None, allow_magic_lookup=True):
			self.backend, self.allow_magic_lookup = backend, allow_magic_lookup
			applications.append(self)

		def connect(self, process=None):
			self.process = process

	monkeypatch.setattr(backends, "pywinauto", types.SimpleNamespace(Application=Application))
	backends.get_backend("win32").application_of(_wrap_win32(201))
	backends.get_backend("uia").application_of(
		types.SimpleNamespace(element_info=types.SimpleNamespace(element=types.SimpleNamespace(CurrentProcessId=55))))
	assert [(a.backend, a.allow_magic_lookup, a.process) for a in applications] == \
		[("win32", False, 4321), ("uia", False, 55)]


def test_parse_item_path():
	"""Tests the levels of an item path: the texts, '*', the regular expressions and the indices #[n]."""
	levels = backends.parse_item_path(r"*\Cartes réseau\RegEx: Intel.*#[1]")
	assert [(text, pattern is not None, index) for text, pattern, index in levels] == \
		[("*", False, None), ("Cartes réseau", False, None), ("RegEx: Intel.*", True, 1)]
	with pytest.raises(ValueError, match="is not a non-empty string"):
		backends.parse_item_path("")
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
	with pytest.raises(ValueError, match="the element is a 'Button', not a 'TreeView'"):
		player.find("Propriétés||Dialog->OK||Button", backend="win32", item="*")
	with pytest.raises(ValueError, match="With the backend 'uia', the items of a tree are elements"):
		backends.get_backend("uia").find_items(object(), "*")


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
	assert backends.get_backend("uia").item_from_point(tree_view, 200, 110) is None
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
	Tests that 'menu_click' clicks on the item that is the nearest to the mouse cursor
	when several items have the same name: the vertical distance must be taken into account.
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
	Tests that 'menu_click' raises FailedSearch, not IndexError, when a menu item is not found,
	and that it restores the current UIPath and the native window handle.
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
	Replaces 'move', the mouse events, the mouse cursor position and 'time.sleep' in the tests of 'drag_and_drop'.
	'log' is the sequence of what 'drag_and_drop' did.
	"""
	SCREEN_SIZE = (1920, 1080)

	def __init__(self, monkeypatch, positions):
		self.positions = positions  # {element path: position of the element}
		self.cursor_pos = (0, 0)
		self.log = []
		monkeypatch.setattr(player, "move", self.move)
		monkeypatch.setattr(player, "win32api_mouse_event", self.mouse_event)
		monkeypatch.setattr(player, "win32api_GetCursorPos", lambda: self.cursor_pos)
		monkeypatch.setattr(player, "win32api_GetSystemMetrics", lambda index: self.SCREEN_SIZE[index])
		monkeypatch.setattr(time, "sleep", lambda seconds: self.log.append(("pause", seconds)))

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
	Tests the sequence of 'drag_and_drop': the button is pressed on the source, then there is a pause, the move to
	the destination, a small move back and forth on the path that was followed, and a pause before the release.
	Some applications ignore the drop when the button is released as soon as the mouse arrives on the destination.
	"""
	mouse = _FakeMouse(monkeypatch, {"Source||Pane": (100, 100), "Destination||Pane": (300, 100)})
	pause = player._DRAG_AND_DROP_PAUSE
	assert pause > 0
	assert player.drag_and_drop("Source||Pane", "Destination||Pane", duration=0) == "Destination||Pane"
	assert mouse.log == [
		("move to", "Source||Pane"),
		player.MOUSEEVENTF_LEFTDOWN,
		("pause", pause),
		("move to", "Destination||Pane"),
		("mouse at", (298, 100)),
		("mouse at", (300, 100)),
		("pause", pause),
		player.MOUSEEVENTF_LEFTUP]


def test_drag_and_drop_moves_back_and_forth_on_the_path(monkeypatch):
	"""Tests that the small move before the release goes 2 pixels back towards the source, whatever the direction."""
	mouse = _FakeMouse(monkeypatch, {"Source||Pane": (500, 500), "Destination||Pane": (530, 540)})
	player.drag_and_drop("Source||Pane", "Destination||Pane", duration=0, button=player.ButtonLocation.right)
	assert mouse.positions_after_the_arrival() == [(529, 538), (530, 540)]
	assert mouse.log[1] == player.MOUSEEVENTF_RIGHTDOWN
	assert mouse.log[-1] == player.MOUSEEVENTF_RIGHTUP
	assert mouse.cursor_pos == (530, 540)


def test_drag_and_drop_does_not_move_back_and_forth_when_the_mouse_does_not_move(monkeypatch):
	"""
	Tests that 'drag_and_drop' does not add a move when the destination is the source,
	or when the duration is -1 (the mouse cursor doesn't move).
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
	Tests that the candidate processes are the launcher, its descendants and the processes of the same executable
	started after the launcher, but not the older processes of this executable nor the other processes.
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
	Replaces pywinauto.Application, findwindows.find_windows, GetWindowThreadProcessId, psutil and time
	in the tests of 'start_application'.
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
	Tests that 'start_application' returns the first new window of the started process, and ignores the windows
	that were already there and the new windows of other applications.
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
	Tests 'start_application' with a launcher that starts the real executable then exits:
	the window of the executable started after the launcher is returned, not the window of an older instance.
	"""
	desktop = _FakeDesktopForStart(monkeypatch, [(1, 201, "Old instance")], [(1, 201, "Old instance"), (2, 200, "App")])
	desktop.fake_psutil.add(201, "app.exe", create_time=900.0)
	desktop.fake_psutil.add(200, "app.exe", create_time=1000.5)
	desktop.fake_psutil.processes[100].running = False
	assert player.start_application('"C:\\Program Files\\App\\app.exe"').native_window_handle == 2


def test_start_application_with_a_uwp_application(monkeypatch, native_window_handle):
	"""
	Tests 'start_application' with a UWP application like the Calculator: the launcher exits at once and the
	main window belongs to ApplicationFrameHost.exe, a process of the system that is not related to the launcher.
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
	Tests that 'start_application' does not take a new window of ApplicationFrameHost.exe while the launcher is still
	running: it is the window of another UWP application, not the window of the started application.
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
	Tests that 'start_application' with main_window_uipath connects to the main window found with this UIPath,
	excluding the main windows that were there before the start.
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
	Tests that 'playback' returns False and prints the error when the script fails, and that it does not
	wait for the Enter key when the input is not a console (scheduled task, CI, pythonw.exe).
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


@pytest.mark.parametrize("wait_for_enter", [True, False])
def test_recorder_playback_gives_wait_for_enter(monkeypatch, wait_for_enter):
	"""Tests that Recorder.playback displays the 'play' icon during the replay, and gives wait_for_enter to playback."""
	calls = []
	fake_recorder = types.SimpleNamespace(mode="Info", main_overlay=types.SimpleNamespace(refresh=lambda: None))

	def fake_playback(str_code, filename, wait_for_enter=True):
		calls.append((str_code, filename, wait_for_enter, fake_recorder.mode))
		return False

	monkeypatch.setattr(recorder, "playback", fake_playback)
	assert recorder.Recorder.playback(fake_recorder, "code", wait_for_enter=wait_for_enter) is False
	assert calls == [("code", "", wait_for_enter, "Play")]
	assert fake_recorder.mode == "Stop"


def test_recorder_playback_stops_after_an_interrupted_replay(playback_environment):
	"""
	Tests that the recorder is in the 'Stop' mode after a replay interrupted with CTRL+C in the console.

	Before, the 'play' icon stayed displayed, and "Start replaying clipboard" did nothing: playback does not catch
	KeyboardInterrupt, and the mode stayed 'Play'.
	"""
	fake_recorder = types.SimpleNamespace(mode="Info", main_overlay=types.SimpleNamespace(refresh=lambda: None))
	with pytest.raises(KeyboardInterrupt):
		recorder.Recorder.playback(fake_recorder, "raise KeyboardInterrupt")
	assert fake_recorder.mode == "Stop"


################################################################################################
#                                   Tests of bin/VersionInfo.rc                                #
################################################################################################

def test_version_info_rc_has_the_version_of_the_package():
	"""
	Tests that bin/VersionInfo.rc gives the version of the package, read the same way as in pywinauto_recorder.py.
	pywinauto_recorder.py reads this file on the 'master' branch to tell the users that a new version is available.
	"""
	import pywinauto_recorder
	version_info = pathlib.Path(pywinauto_recorder.__file__).resolve().parent.parent / "bin" / "VersionInfo.rc"
	line = version_info.read_bytes().decode('utf-8')
	latest_version = line.split('ProductVersion')[1].split('"')[2]
	assert latest_version == pywinauto_recorder.__version__


def _load_launcher():
	"""Loads pywinauto_recorder.py, the launcher of the recorder, as a module."""
	import importlib.util
	import os
	launcher_path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "pywinauto_recorder.py")
	spec = importlib.util.spec_from_file_location("pywinauto_recorder_launcher", launcher_path)
	launcher = importlib.util.module_from_spec(spec)
	spec.loader.exec_module(launcher)
	return launcher


@pytest.fixture(scope="module")
def launcher():
	"""The launcher of the recorder, pywinauto_recorder.py, loaded as a module."""
	return _load_launcher()


@pytest.mark.parametrize("older, newer", [
	("0.6.8", "0.6.9"), ("0.6.9", "0.7.0"), ("0.6.9", "0.10.0"), ("0.7.0", "1.0.0.dev0"), ("1.0.0.dev0", "1.0.0a1"),
	("1.0.0a1", "1.0.0b1"), ("1.0.0b1", "1.0.0b2"), ("1.0.0b2", "1.0.0rc1"), ("1.0.0rc1", "1.0.0"), ("1.0.0", "1.0.1"),
	("1.0.0", "1.0.0.post1"),
])
def test_version_key_order(launcher, older, newer):
	"""Tests that the versions are compared as numbers, and that a pre-release comes before its final release."""
	assert launcher.version_key(older) < launcher.version_key(newer)
	assert launcher.version_key(newer) > launcher.version_key(older)


@pytest.mark.parametrize("version, same_version", [
	("1.0", "1.0.0"), ("v0.6.9", "0.6.9"), (" 0.6.9\r\n", "0.6.9"), ("1.0.0B1", "1.0.0b1"), ("1.0.0-beta.1", "1.0.0b1"),
])
def test_version_key_same_version(launcher, version, same_version):
	assert launcher.version_key(version) == launcher.version_key(same_version)


@pytest.mark.parametrize("installed, latest, console_message, version_line", [
	("0.7.0", "0.7.0", "Your Pywinauto recorder is up to date.", "Pywinauto recorder 0.7.0"),
	(
		"0.6.9", "0.7.0", "Pywinauto recorder v0.7.0 is available!",
		"Your version of Pywinauto recorder (0.6.9) is not up to date (0.7.0 is available!)"),
	(
		"0.7.0", "0.6.9", "Your Pywinauto recorder 0.7.0 is newer than the latest published version (0.6.9).",
		"Pywinauto recorder 0.7.0"),
	(
		"0.7.0", None, "Cannot check whether a newer version of Pywinauto recorder is available.",
		"Pywinauto recorder 0.7.0"),
])
def test_version_messages(launcher, installed, latest, console_message, version_line):
	"""
	Tests the messages of the console and of the splash screen.

	Before, a version newer than the latest published version, like 0.7.0 before it was on master, was "not up to date
	(0.6.9 is available!)", and a version that could not be checked was "up to date".
	"""
	assert launcher.version_messages(installed, latest) == (console_message, version_line)


class _FakeResponse:
	"""Replaces the response of urllib.request.urlopen."""

	def __init__(self, content):
		self.content = content

	def __enter__(self):
		return self

	def __exit__(self, *exc_info):
		return False

	def read(self):
		return self.content


def test_get_latest_version_reads_version_info_rc(launcher, monkeypatch):
	"""Tests that the latest version is read in bin/VersionInfo.rc of the branch master, with a timeout."""
	import pywinauto_recorder
	version_info = pathlib.Path(pywinauto_recorder.__file__).resolve().parent.parent / "bin" / "VersionInfo.rc"
	requests = []

	def urlopen(url, timeout=None):
		requests.append((url, timeout))
		return _FakeResponse(version_info.read_bytes())
	monkeypatch.setattr(launcher.urllib.request, "urlopen", urlopen)
	assert launcher.get_latest_version() == pywinauto_recorder.__version__
	assert requests == [(launcher.LATEST_VERSION_URL, launcher.VERSION_CHECK_TIMEOUT)]
	assert launcher.LATEST_VERSION_URL.endswith("/beuaaa/pywinauto_recorder/master/bin/VersionInfo.rc")
	assert 0 < launcher.VERSION_CHECK_TIMEOUT <= 10


@pytest.mark.parametrize("content", [
	b"", b"<html>Proxy authentication required</html>", b'VALUE "ProductVersion", ""',
	b'VALUE "ProductVersion", "unknown"', b"\xff\xfe\x00"])
def test_get_latest_version_unexpected_content(launcher, monkeypatch, content):
	"""Tests that an unexpected content, a page of a proxy for example, gives no version."""
	monkeypatch.setattr(launcher.urllib.request, "urlopen", lambda url, timeout=None: _FakeResponse(content))
	assert launcher.get_latest_version() is None


@pytest.mark.parametrize("error", [
	urllib.error.URLError("no network"), socket.timeout("timed out"), ssl.SSLError("certificate verify failed"),
	ConnectionResetError("connection reset"), ValueError("unknown url type")])
def test_get_latest_version_network_errors(launcher, monkeypatch, error):
	"""
	Tests that the errors are ignored.

	Before, only URLError was caught: another error, a connection reset while reading the response for example, stopped
	Pywinauto Recorder at startup.
	"""
	def urlopen(url, timeout=None):
		raise error
	monkeypatch.setattr(launcher.urllib.request, "urlopen", urlopen)
	assert launcher.get_latest_version() is None


def test_check_version_is_done_once(launcher, monkeypatch, capsys):
	"""
	Tests that check_version() prints the message in the console and returns the line of the splash screen.

	The version is checked only once: the help of the menu displays the splash screen again without a new request.
	"""
	import pywinauto_recorder
	launcher.check_version.cache_clear()
	requests = []
	monkeypatch.setattr(launcher, "get_latest_version", lambda: requests.append("request") or "0.0.1")
	try:
		version_line = launcher.check_version()
		assert version_line == "Pywinauto recorder " + pywinauto_recorder.__version__
		assert capsys.readouterr().out == (
			"Your Pywinauto recorder " + pywinauto_recorder.__version__ +
			" is newer than the latest published version (0.0.1).\n")
		assert launcher.check_version() == version_line
		assert capsys.readouterr().out == ""
		assert requests == ["request"]
	finally:
		launcher.check_version.cache_clear()


def test_tray_icon_message_handlers_return_an_int(monkeypatch):
	"""
	Tests that the handlers of the messages of the tray icon return an int: the result of the window procedure. Before,
	restart, destroy and command returned None, which recent versions of pywin32 refuse: "WNDPROC return value cannot be
	converted to LRESULT" was printed, twice when quitting for example.
	"""
	import importlib.util
	import os
	launcher_path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "pywinauto_recorder.py")
	spec = importlib.util.spec_from_file_location("pywinauto_recorder_launcher", launcher_path)
	launcher = importlib.util.module_from_spec(spec)
	spec.loader.exec_module(launcher)
	calls = []
	monkeypatch.setattr(launcher, "win32gui", types.SimpleNamespace(
		NIM_DELETE=2, LOWORD=lambda value: value & 0xFFFF,
		Shell_NotifyIcon=lambda message, nid: calls.append("Shell_NotifyIcon"),
		PostQuitMessage=lambda exit_code: calls.append("PostQuitMessage")))
	tray = object.__new__(launcher.SysTrayIcon)
	tray.hwnd = 42
	tray.on_quit = lambda tray_: calls.append("on_quit")
	tray.menu_actions_by_id = {1024: lambda tray_: calls.append("action")}
	tray.default_menu_index = 1  # FIRST_ID + 1 = 1024
	tray.refresh_icon = lambda: calls.append("refresh_icon")
	tray.show_menu = lambda: calls.append("show_menu")
	results = [
		tray.restart(42, 0, 0, 0),
		tray.command(42, 0, 1024, 0),
		tray.notify(42, 0, 0, launcher.win32con.WM_LBUTTONDBLCLK),
		tray.notify(42, 0, 0, launcher.win32con.WM_RBUTTONUP),
		tray.destroy(42, 0, 0, 0)]
	assert all(isinstance(result, int) for result in results), results
	assert calls == ["refresh_icon", "action", "action", "show_menu", "on_quit", "Shell_NotifyIcon", "PostQuitMessage"]


def test_replay_clipboard_does_not_wait_for_enter(monkeypatch, launcher):
	"""
	Tests that "Start replaying clipboard" replays the clipboard without waiting for the Enter key after an error.

	Before, the tray menu did not respond until the Enter key was pressed in the console of Pywinauto Recorder.
	"""
	replays = []
	fake_recorder = types.SimpleNamespace(
		mode="Info", playback=lambda str_code, wait_for_enter=True: replays.append((str_code, wait_for_enter)))
	monkeypatch.setattr(launcher.pyperclip, "paste", lambda: "code of the clipboard")
	launcher.replay_clipboard(fake_recorder)
	fake_recorder.mode = "Play"  # a replay in progress
	launcher.replay_clipboard(fake_recorder)
	assert replays == [("code of the clipboard", False)]


class _FakeRecorderForReplays:
	"""Replaces the Recorder for "Start replaying a file": the replay changes the current folder and the import path,
	like player.playback."""

	def __init__(self, mode="Info", output_folder=None):
		self.mode = mode
		self.output_folder = output_folder
		self.calls = []

	def stop_recording(self):
		self.calls.append("stop_recording")
		self.mode = "Stop"

	def playback(self, str_code='', filename='', wait_for_enter=True):
		self.calls.append(("playback", str_code, filename, wait_for_enter, threading.current_thread().name))
		if filename:
			os.chdir(os.path.dirname(filename))
			sys.path.append(os.path.dirname(filename))
		return True


@pytest.fixture
def file_replay(monkeypatch, launcher, tmp_path):
	"""
	Replaces the 'Open' dialog box of "Start replaying a file", the initialization of COM and the error messages: they
	are written in the returned namespace. The dialog box returns the file 'chosen', None by default.
	"""
	replay = types.SimpleNamespace(chosen=None, dialogs=[], com=[], errors=[])

	def choose_file(**options):
		replay.dialogs.append(dict(options, thread=threading.current_thread().name))
		if isinstance(replay.chosen, Exception):
			raise replay.chosen
		return replay.chosen() if callable(replay.chosen) else replay.chosen

	monkeypatch.setattr(launcher, "_file_replay", None)
	monkeypatch.setattr(launcher, "choose_file", choose_file)
	monkeypatch.setattr(launcher, "initialize_com", lambda: replay.com.append("initialize") or True)
	monkeypatch.setattr(launcher, "uninitialize_com", lambda: replay.com.append("uninitialize"))
	monkeypatch.setattr(launcher, "show_error", lambda owner, *args, **kwargs: replay.errors.append(args))
	monkeypatch.chdir(tmp_path)
	monkeypatch.setattr(sys, "path", list(sys.path))
	return replay


def _wait_end_of(thread):
	assert thread is not None, "The replay is not started."
	thread.join(20)
	assert not thread.is_alive(), "The replay is not finished."


def test_replay_file_replays_the_chosen_file(launcher, file_replay, tmp_path):
	"""
	Tests "Start replaying a file" of the tray menu: it chooses a Python file in the 'Open' dialog box of Windows, in the
	output folder at first, then replays it in a thread, without waiting for the Enter key after an error. COM is
	initialized in this thread for the dialog box. The recording in progress is written before the replay: it is not
	lost. The current folder and the import path changed by the replay are given back after it.
	"""
	script = tmp_path / "scripts" / "recorded.py"
	script.parent.mkdir()
	script.write_text("print('replayed')", encoding="utf-8")
	file_replay.chosen = str(script)
	fake_recorder = _FakeRecorderForReplays(mode="Record", output_folder=tmp_path / "output")
	current_folder, import_path = os.getcwd(), list(sys.path)
	_wait_end_of(launcher.replay_file(fake_recorder))
	thread_name = "Pywinauto Recorder file replay"
	assert file_replay.dialogs == [
		dict(initial_folder=tmp_path / "output", title="Python file to replay", ok_label="Replay", thread=thread_name)]
	assert file_replay.com == ["initialize", "uninitialize"]
	assert fake_recorder.calls == ["stop_recording", ("playback", "", str(script), False, thread_name)]
	assert (os.getcwd(), sys.path) == (current_folder, import_path)
	assert file_replay.errors == []


def test_replay_file_displays_the_default_output_folder_at_first(launcher, file_replay):
	"""Tests that the 'Open' dialog box of "Start replaying a file" displays the default output folder at first."""
	_wait_end_of(launcher.replay_file(_FakeRecorderForReplays(output_folder=None)))
	assert file_replay.dialogs[0]["initial_folder"] == DEFAULT_OUTPUT_FOLDER


def test_replay_file_cancelled(launcher, file_replay):
	"""Tests that nothing is replayed when the 'Open' dialog box is cancelled: the recording in progress goes on."""
	fake_recorder = _FakeRecorderForReplays(mode="Record")
	_wait_end_of(launcher.replay_file(fake_recorder))
	assert (fake_recorder.calls, fake_recorder.mode) == ([], "Record")
	assert file_replay.com == ["initialize", "uninitialize"]


def test_replay_file_when_the_dialog_box_cannot_be_displayed(launcher, file_replay, capsys):
	"""Tests that an error message is displayed when the 'Open' dialog box cannot be displayed: nothing is replayed."""
	file_replay.chosen = OSError("No dialog box.")
	fake_recorder = _FakeRecorderForReplays()
	_wait_end_of(launcher.replay_file(fake_recorder))
	assert file_replay.errors == [("The file to replay cannot be chosen", "No dialog box.")]
	assert fake_recorder.calls == []
	assert file_replay.com == ["initialize", "uninitialize"]
	assert "The file to replay cannot be chosen: No dialog box." in capsys.readouterr().err


def test_replay_file_when_the_file_cannot_be_read(launcher, file_replay, tmp_path):
	"""Tests that an error message is displayed when the chosen file cannot be read, and that the folder is restored."""
	script = tmp_path / "not utf-8.py"
	file_replay.chosen = str(script)
	fake_recorder = _FakeRecorderForReplays()

	def playback(str_code='', filename='', wait_for_enter=True):
		os.chdir(os.path.dirname(filename) + os.sep + "..")
		raise UnicodeDecodeError("utf-8", b"\xe9", 0, 1, "invalid continuation byte")

	fake_recorder.playback = playback
	current_folder = os.getcwd()
	_wait_end_of(launcher.replay_file(fake_recorder))
	(instruction, details), = file_replay.errors
	assert instruction == "The file cannot be replayed"
	assert details.startswith(str(script) + "\n\n") and "invalid continuation byte" in details
	assert os.getcwd() == current_folder


def test_one_replay_at_a_time(launcher, file_replay):
	"""
	Tests that the tray menu starts one replay at a time: while the file to replay is chosen, and while a replay is in
	progress, "Start replaying a file" and "Start replaying clipboard" do nothing. The tray menu grays them.
	"""
	dialog_displayed, dialog_closed = threading.Event(), threading.Event()

	def chosen():
		dialog_displayed.set()
		assert dialog_closed.wait(20)
		return None

	file_replay.chosen = chosen
	fake_recorder = _FakeRecorderForReplays()
	thread = launcher.replay_file(fake_recorder)
	try:
		assert dialog_displayed.wait(20)
		assert launcher.is_replaying(fake_recorder)
		assert launcher.replay_file(fake_recorder) is None
		launcher.replay_clipboard(fake_recorder)
		assert fake_recorder.calls == []
	finally:
		dialog_closed.set()
		_wait_end_of(thread)
	assert not launcher.is_replaying(fake_recorder)
	fake_recorder.mode = "Play"  # a replay of the clipboard
	assert launcher.is_replaying(fake_recorder)
	assert launcher.replay_file(fake_recorder) is None
	assert len(file_replay.dialogs) == 1


def test_the_tray_menu_has_start_replaying_a_file_above_settings():
	"""Tests that the tray menu has "Start replaying a file", with the icon play.ico, just above "Settings..."."""
	launcher_path = pathlib.Path(__file__).resolve().parents[1] / "pywinauto_recorder.py"
	entries = re.findall(r"\['([^']+)', (\w+), (\w+)\]", launcher_path.read_text(encoding="utf-8"))
	labels = [label for label, icon, action in entries]
	assert labels.index("Start replaying a file") == labels.index("Settings...") - 1
	assert ("Start replaying a file", "icon_play", "action_replay_file") in entries
	assert 'icon_play = str(path_icons / Path("play.ico"))' in launcher_path.read_text(encoding="utf-8")


################################################################################################
#                         Tests of the keyboard events written by the recorder                 #
################################################################################################

class _Rectangle(tuple):
	"""Replaces the rectangle of an element: (left, top, right, bottom)."""

	left = property(lambda self: self[0])
	top = property(lambda self: self[1])
	right = property(lambda self: self[2])
	bottom = property(lambda self: self[3])

	def mid_point(self):
		"""Returns the center of the rectangle."""
		return (self.left + self.right) // 2, (self.top + self.bottom) // 2

	def width(self):
		"""Returns the width of the rectangle."""
		return self.right - self.left

	def height(self):
		"""Returns the height of the rectangle."""
		return self.bottom - self.top


def _move(x, y):
	"""Returns a mouse move event."""
	return recorder.mouse.MoveEvent(x, y, 0.0)


def _button(event_type, time_=1.0, button="left"):
	"""Returns a mouse button event: "down" or "up"."""
	return recorder.mouse.ButtonEvent(event_type, button, time_)


def _element(path, left, top, right, bottom):
	"""Returns the event of an element found under the mouse cursor by the loop of the recorder."""
	return recorder.ElementEvent(None, _Rectangle((left, top, right, bottom)), path)


_A = _element("W||Window->A||Button", 0, 0, 102, 42)
_B = _element("W||Window->B||Button", 200, 0, 302, 42)


_MODIFIER_SCAN_CODES = {"shift": 42, "ctrl": 29, "alt": 56, "alt gr": 541, "windows": 91}
"""The scan codes of the modifier keys in the keyboard events of Windows (541: the left ctrl sent with alt gr)."""


def _key(event_type, name, scan_code=0, is_keypad=False):
	"""Returns a keyboard event, like the 'keyboard' library gives it on Windows."""
	return recorder.keyboard.KeyboardEvent(event_type, scan_code, name=name, time=0.0, is_keypad=is_keypad)


def _press(name, scan_code=0, is_keypad=False):
	"""Returns the press and the release of a key."""
	return [_key("down", name, scan_code, is_keypad), _key("up", name, scan_code, is_keypad)]


def _typed(text):
	"""Returns the presses and the releases of the keys that type a text."""
	return [event for character in text for event in _press("space" if character == " " else character)]


def _held(modifier, events, name=None):
	"""Returns events while a modifier key is held. name: the name given by Windows in its language, like "maj"."""
	return [_key("down", name or modifier, _MODIFIER_SCAN_CODES[modifier])] + events + [
		_key("up", name or modifier, _MODIFIER_SCAN_CODES[modifier])]


_SHORTCUT_KEYS = {
	"record": recorder._ShortcutKey(19, 0x52, False, frozenset({"ctrl", "alt"})),
	"smart_mode": recorder._ShortcutKey(31, 0x53, False, frozenset({"ctrl", "alt"})),
	"element_info": recorder._ShortcutKey(32, 0x44, False, frozenset({"ctrl", "shift"})),
	"copy_code": recorder._ShortcutKey(33, 0x46, False, frozenset({"ctrl", "shift"})),
	"backend": recorder._ShortcutKey(17, 0x57, False, frozenset({"ctrl", "alt"}))}
"""The keys of the default keyboard shortcuts, with the scan codes of R, S, D, F and W (see recorder._shortcut_keys)."""

_SCAN_CODES = {0x52: 19, 0x53: 31, 0x44: 32, 0x46: 33, 0x57: 17, 0x41: 30, 0x78: 67, 0x24: 71, 0x67: 71}
"""The scan codes of some virtual-key codes: R, S, D, F, W, A, F9, HOME and NUM 7 (see win32api.MapVirtualKey)."""

_KEYBOARD_CASES = [
	pytest.param(_typed("2"), ['"2"'], id="key alone (issue #60)"),
	pytest.param(_typed("hello"), ['"hello"'], id="text without ENTER"),
	pytest.param(_held("shift", _typed("H")) + _typed("ello"), ['"Hello"'], id="shift"),
	pytest.param(_held("shift", _typed("H"), name="maj") + _typed("i"), ['"Hi"'], id="shift in French"),
	pytest.param(
		_typed("hello") + _press("tab", 15) + _typed("world") + _press("enter", 28), ['"hello{TAB}world{ENTER}"'],
		id="tab and enter"),
	pytest.param(_held("ctrl", _typed("s")), ['"{VK_CONTROL down}s{VK_CONTROL up}"'], id="ctrl+s"),
	pytest.param(_held("alt", _press("f4", 62)), ['"{VK_MENU down}{F4}{VK_MENU up}"'], id="alt+f4"),
	pytest.param(_held("shift", _press("tab", 15)), ['"{VK_SHIFT down}{TAB}{VK_SHIFT up}"'], id="shift+tab"),
	pytest.param(
		_held("ctrl", _held("shift", _press("esc", 1))),
		['"{VK_CONTROL down}{VK_SHIFT down}{ESC}{VK_SHIFT up}{VK_CONTROL up}"'], id="ctrl+shift+esc"),
	pytest.param(_typed("50%") + _press("enter", 28), ['"50{%}{ENTER}"'], id="percent"),
	pytest.param(
		_typed('{a}^b~c(d)e+f"g\\h'), ['"{{}a{}}{^}b{~}c(d)e+f\\"g\\\\h"'], id="special characters"),
	pytest.param(
		_press("suppr", 83) + _press("haut", 72) + _press("fin", 79) + _press("pg. suiv.", 81),
		['"{DELETE}{UP}{END}{PGDN}"'], id="keys named in French"),
	pytest.param(
		_typed("a") + _held("alt gr", _typed("@"), name="ctrl") + _typed("b.fr"), ['"a@b.fr"'], id="alt gr"),
	pytest.param(
		_typed("ab") + _held("ctrl", _typed("a")) + _held("shift", _typed("C")) + _typed("d"),
		['"ab{VK_CONTROL down}a{VK_CONTROL up}"', '"Cd"'], id="text after a shortcut"),
	pytest.param(_press("alt", 56) + _typed("f"), ['"{VK_MENU}f"'], id="alt alone"),
	pytest.param(_press("windows gauche", 91), ['"{LWIN}"'], id="windows alone"),
	pytest.param(
		_held("windows", _typed("e"), name="left windows"), ['"{VK_LWIN down}e{VK_LWIN up}"'], id="windows+e"),
	pytest.param(_press("ctrl", 29) + _press("shift", 42) + _typed("x"), ['"x"'], id="ctrl and shift alone"),
	pytest.param(
		_typed("a") + [_key("down", "ctrl", 29), _key("down", "alt", 56), _key("down", "s", 31), _key("up", "ctrl", 29),
		_key("up", "alt", 56)] + _typed("b"), ['"ab"'], id="shortcut of the recorder"),
	pytest.param(_typed("helo") + _press("backspace", 14) + _typed("lo"), ['"hello"'], id="backspace"),
	pytest.param(_press("backspace", 14) + _typed("ok"), ['"{BACKSPACE}ok"'], id="backspace of a previous text"),
	pytest.param(_press("caps lock", 58) + _typed("AB") + _press("verr.maj", 58), ['"AB"'], id="caps lock"),
	pytest.param(
		_press("1", 79, True) + _press("decimal", 83, True) + _press("end", 79, True), ['"1{VK_DECIMAL}{END}"'],
		id="numeric keypad"),
	pytest.param(
		_typed("a b") + _held("ctrl", _typed(" ")), ['"a b{VK_CONTROL down}{SPACE}{VK_CONTROL up}"'], id="space"),
	pytest.param(_typed("a") + _press("volume up", 48) + _typed("b"), ['"ab"'], id="unknown key"),
]
"""Keyboard events, and the strings of send_keys written in the script."""


@pytest.mark.parametrize("events, expected", _KEYBOARD_CASES)
def test_process_events_keyboard(events, expected):
	"""
	Tests the strings of send_keys written for keyboard events.

	Before, a text was lost when it was not followed by ENTER, like the keys that type no character, and the keys that
	type no character were written with names that send_keys does not know, like {f4} (issue #60).
	"""
	events = list(events)
	recorder._process_events(events, shortcut_keys=_SHORTCUT_KEYS)
	assert events == [recorder.SendKeysEvent(line) for line in expected]


def test_process_events_key_between_clicks():
	"""Tests that a key pressed between 2 clicks is written, like a digit typed in the Calculator (issue #60)."""
	events = [_move(10, 10), _A, _button("down"), _button("up", 1.1)] + _typed("2") + [
		_move(210, 10), _B, _button("down", 2.0), _button("up", 2.1)]
	recorder._process_events(events)
	assert [e for e in events if isinstance(e, (recorder.ClickEvent, recorder.SendKeysEvent))] == [
		recorder.ClickEvent("left", 1, "W||Window->A||Button", -0.82, -0.55, 1.1),
		recorder.SendKeysEvent('"2"'),
		recorder.ClickEvent("left", 1, "W||Window->B||Button", -0.82, -0.55, 2.1)]


def test_process_events_ctrl_click():
	"""
	Tests that CTRL stays pressed during a click, and that a shortcut typed after the click presses CTRL again.

	send_keys sends a character as a virtual key only after the press or the release of a key in the same string.
	"""
	events = [_key("down", "ctrl", 29), _move(10, 10), _A, _button("down"), _button("up", 1.1)] + _typed("c") + [
		_key("up", "ctrl", 29)]
	recorder._process_events(events)
	assert [e for e in events if isinstance(e, (recorder.ClickEvent, recorder.SendKeysEvent))] == [
		recorder.SendKeysEvent('"{VK_CONTROL down}"'),
		recorder.ClickEvent("left", 1, "W||Window->A||Button", -0.82, -0.55, 1.1),
		recorder.SendKeysEvent('"{VK_CONTROL down}c{VK_CONTROL up}"')]


def test_process_events_releases_the_modifier_keys_at_the_end():
	"""Tests that a modifier key still pressed at the end of the recording is released at the end of the script."""
	events = [_key("down", "ctrl", 29), _move(10, 10), _A, _button("down"), _button("up", 1.1)]
	recorder._process_events(events)
	assert [e for e in events if isinstance(e, (recorder.ClickEvent, recorder.SendKeysEvent))] == [
		recorder.SendKeysEvent('"{VK_CONTROL down}"'),
		recorder.ClickEvent("left", 1, "W||Window->A||Button", -0.82, -0.55, 1.1),
		recorder.SendKeysEvent('"{VK_CONTROL up}"')]


def test_process_events_keyboard_with_mouse_moves():
	"""Tests that the mouse moves between keyboard events do not cut the text in several strings of send_keys."""
	events = _typed("ab") + [_move(10, 10), _A] + _typed("c")
	recorder._process_events(events)
	assert events == [recorder.SendKeysEvent('"abc"'), _move(10, 10), _A]


@pytest.mark.skipif(sys.platform != "win32", reason="pywinauto needs Windows")
def test_send_keys_strings_are_parsed_by_pywinauto(monkeypatch):
	"""Tests that pywinauto parses the strings of send_keys written by the recorder, escaped by player.send_keys."""
	import ast
	import pywinauto.keyboard
	sent = []
	monkeypatch.setattr(pywinauto.keyboard, "send_keys", lambda keys, **kwargs: sent.append(keys))
	for case in _KEYBOARD_CASES:
		for line in case.values[1]:
			player.send_keys(ast.literal_eval(line))
	assert len(sent) == sum(len(case.values[1]) for case in _KEYBOARD_CASES)
	for keys in sent:
		assert pywinauto.keyboard.parse_keys(keys, with_spaces=True, with_tabs=True, with_newlines=True)


################################################################################################
#                            Tests of the searches of the recorder                             #
################################################################################################

def test_the_tray_menu_has_the_backend_after_the_smart_mode():
	"""Tests that the tray menu has "Switch backend to ...", with the icon monitor.ico, just after "Start Smart mode"."""
	launcher_path = pathlib.Path(__file__).resolve().parents[1] / "pywinauto_recorder.py"
	entries = re.findall(r"\['([^']+)', (\w+), (\w+)\]", launcher_path.read_text(encoding="utf-8"))
	labels = [label for label, icon, action in entries]
	assert labels.index("Switch backend to win32") == labels.index("Start Smart mode") + 1 == 4
	assert ("Switch backend to win32", "icon_monitor", "action_switch_backend") in entries
	assert 'icon_monitor = str(path_icons / Path("monitor.ico"))' in launcher_path.read_text(encoding="utf-8")


def test_recorder_searches_in_the_window_under_the_mouse_cursor(monkeypatch):
	"""
	Tests that the recorder searches the elements in the given window, and again in another window of the same title.

	The result of a search, kept 10 seconds, depends on the window too.
	"""
	searches = []
	monkeypatch.setattr(
		recorder, "not_ttl_cached_find_elements",
		lambda full_element_path=None, window_handle=None: searches.append((full_element_path, window_handle)) or ["a"])
	recorder.find_elements.cache_clear()
	try:
		assert recorder.find_elements("N||Window->B||Button", 1) == ["a"]
		assert recorder.find_elements("N||Window->B||Button", 2) == ["a"]
	finally:
		recorder.find_elements.cache_clear()
	assert searches == [("N||Window->B||Button", 1), ("N||Window->B||Button", 2)]


def test_recorder_loop_does_not_restrict_the_searches_of_the_player(monkeypatch):
	"""
	Tests that the loop of the recorder does not set the window where the player searches the elements.

	Before, it set the window under the mouse cursor: a replay from the tray menu, or from the command line, searched
	the elements only in this window, and failed in the other windows.
	"""
	monkeypatch.setattr(core, "native_window_handle", None)
	comtypes_client = types.SimpleNamespace(_code_cache=types.SimpleNamespace(_find_gen_dir=lambda: "gen"))
	monkeypatch.setitem(sys.modules, "comtypes", types.SimpleNamespace(client=comtypes_client))
	monkeypatch.setitem(sys.modules, "comtypes.client", comtypes_client)
	for name in ("hook", "start_recording", "unhook_all"):
		monkeypatch.setattr(recorder.keyboard, name, lambda *args: None)
	monkeypatch.setattr(recorder.keyboard, "stop_recording", lambda: ["event"])  # the keyboard hook works
	for name in ("hook", "unhook_all"):
		monkeypatch.setattr(recorder.mouse, name, lambda *args: None)
	monkeypatch.setattr(recorder.win32api, "keybd_event", lambda *args: None)
	monkeypatch.setattr(recorder.win32api, "GetCursorPos", lambda: (1, 2))
	monkeypatch.setattr(recorder, "get_wrapper_path", lambda wrapper, **options: "")  # no path: the loop goes on at once
	monkeypatch.setattr(time, "sleep", lambda seconds: None)
	fake_recorder = types.SimpleNamespace(
		mode="Initializing", event_list=[], _Recorder__key_on=None, _Recorder__mouse_on=None,
		main_overlay=types.SimpleNamespace(clear_all=lambda: None, quit=lambda: None))

	def from_point(x, y):
		fake_recorder.mode = "Quit"  # this loop is the last one
		return types.SimpleNamespace(handle=5, parent=lambda: None)

	fake_recorder.backend = types.SimpleNamespace(from_point=from_point)
	recorder.Recorder.run(fake_recorder)
	assert core.get_native_window_handle() is None
	assert fake_recorder._window_handle == 5


def test_recorder_does_not_search_in_the_windows_of_pywinauto_recorder(monkeypatch):
	"""
	Tests that the loop of the recorder neither colors nor records the elements of a window of Pywinauto Recorder, like
	its Settings window.
	"""
	comtypes_client = types.SimpleNamespace(_code_cache=types.SimpleNamespace(_find_gen_dir=lambda: "gen"))
	monkeypatch.setitem(sys.modules, "comtypes", types.SimpleNamespace(client=comtypes_client))
	monkeypatch.setitem(sys.modules, "comtypes.client", comtypes_client)
	for name in ("hook", "start_recording", "unhook_all"):
		monkeypatch.setattr(recorder.keyboard, name, lambda *args: None)
	monkeypatch.setattr(recorder.keyboard, "stop_recording", lambda: ["event"])  # the keyboard hook works
	for name in ("hook", "unhook_all"):
		monkeypatch.setattr(recorder.mouse, name, lambda *args: None)
	monkeypatch.setattr(recorder.win32api, "keybd_event", lambda *args: None)
	monkeypatch.setattr(recorder.win32api, "GetCursorPos", lambda: (1, 2))
	monkeypatch.setattr(recorder, "_is_window_of_this_process", lambda window_handle: window_handle == 7)
	searched_paths = []
	monkeypatch.setattr(recorder, "get_wrapper_path", lambda wrapper, **options: searched_paths.append(wrapper) or "")
	monkeypatch.setattr(time, "sleep", lambda seconds: None)
	refreshes = []
	fake_recorder = types.SimpleNamespace(
		mode="Initializing", event_list=[], _Recorder__key_on=None, _Recorder__mouse_on=None,
		main_overlay=types.SimpleNamespace(
			clear_all=lambda: None, refresh=lambda: refreshes.append("refresh"), quit=lambda: None))

	def from_point(x, y):
		fake_recorder.mode = "Quit"  # this loop is the last one
		return types.SimpleNamespace(handle=7, parent=lambda: None)

	fake_recorder.backend = types.SimpleNamespace(from_point=from_point)
	recorder.Recorder.run(fake_recorder)
	assert searched_paths == []
	assert refreshes == ["refresh"]  # the rectangles of the previous element are erased


class _FakeTooltipForColors:
	"""Replaces the element information tooltip: it writes the displays given to set_display."""

	def __init__(self):
		self.displays = []

	def set_display(self, colors, transparency):
		self.displays.append((dict(colors), transparency))


def test_recorder_colors_and_transparencies(monkeypatch):
	"""
	Tests the colors and the transparencies of the recorder: the frames drawn after a change have the new colors, the
	transparency of the frames is applied to the window of the overlay at once, and the element information is given
	its colors and its transparency.
	"""
	layered = []
	monkeypatch.setattr(recorder.win32gui, "SetLayeredWindowAttributes", lambda *args: layered.append(args))
	fake_recorder = types.SimpleNamespace(
		_colors=dict(recorder_colors.DEFAULT_COLORS), _transparencies=dict(recorder_colors.DEFAULT_TRANSPARENCIES),
		element_info_tooltip=_FakeTooltipForColors(), main_overlay=types.SimpleNamespace(h_window=12, transparency=153))
	recorder.Recorder.colors.fset(fake_recorder, {"unique_element": [1, 2, 3], "parent_outline": (255, 255, 255)})
	colors = recorder.Recorder.colors.fget(fake_recorder)
	assert colors == dict(recorder_colors.DEFAULT_COLORS, unique_element=(1, 2, 3), parent_outline=(255, 255, 255))
	assert recorder.Recorder._frame_color(fake_recorder, "unique_element") == (1, 2, 3)
	recorder.Recorder.transparencies.fset(fake_recorder, {"frames": 25, "information": 60})
	assert recorder.Recorder.transparencies.fget(fake_recorder) == {"frames": 25, "information": 60}
	assert fake_recorder.main_overlay.transparency == 191  # 255 * 75 %
	assert layered == [(12, 0xFFFFFF, 191, recorder.win32con.LWA_COLORKEY | recorder.win32con.LWA_ALPHA)]
	assert fake_recorder.element_info_tooltip.displays == [(colors, 0), (colors, 60)]
	with pytest.raises(ValueError):
		recorder.Recorder.transparencies.fset(fake_recorder, {"frames": 101})
	with pytest.raises(ValueError):
		recorder.Recorder.colors.fset(fake_recorder, {"unique_element": (0, 0, 300)})
	assert recorder.Recorder.colors.fget(fake_recorder) == colors


def test_overlay_transparency_before_the_creation_of_its_window(monkeypatch):
	"""
	Tests that the transparency of an overlay is used when its window is created after the constructor, like with
	overlay_arrows_and_more 0.5.
	"""
	monkeypatch.setattr(recorder.win32gui, "SetLayeredWindowAttributes", lambda *args: pytest.fail("no window yet"))
	overlay = types.SimpleNamespace(h_window=None, transparency=255)
	recorder._set_overlay_transparency(overlay, 0)
	assert overlay.transparency == 255
	recorder._set_overlay_transparency(overlay, 100)
	assert overlay.transparency == 0


def test_recorder_draws_the_frames_with_their_colors(monkeypatch):
	"""Tests that the frames of an element in an array and of the other elements of the same path have their colors."""
	brush_colors = []
	fake_recorder = types.SimpleNamespace(
		_colors=dict(recorder_colors.DEFAULT_COLORS, array_element=(1, 1, 1), same_path_elements=(255, 255, 255)),
		main_overlay=types.SimpleNamespace(add=lambda **kwargs: brush_colors.append(kwargs["brush_color"])))
	fake_recorder._frame_color = lambda name: recorder.Recorder._frame_color(fake_recorder, name)
	fake_recorder._Recorder__overlay_add_bold_rectangle = lambda rectangle, color: recorder.Recorder.\
		_Recorder__overlay_add_bold_rectangle(fake_recorder, rectangle, color)
	rectangles = [_Rectangle((0, 0, 10, 10)), _Rectangle((20, 0, 30, 10))]
	elements = [types.SimpleNamespace(rectangle=lambda rectangle=rectangle: rectangle) for rectangle in rectangles]
	monkeypatch.setattr(recorder, "get_sorted_region", lambda elements_: (1, 2, [elements]))
	unique_array_2d = recorder.Recorder._Recorder__find_unique_element_array_2d(fake_recorder, rectangles[1], elements)
	assert unique_array_2d == "#[0,1]"
	# 4 sides by frame: the other element in red, here white, drawn as #FFFFFE, then the element in an array
	assert brush_colors == [(255, 255, 254)] * 4 + [(1, 1, 1)] * 4


@pytest.mark.parametrize("window_handle, process_id, expected", [
	(5, "this process", True),
	(5, 99999999, False),
	(0, "this process", False),
	(None, "this process", False),
	(6, "error", False),
])
def test_is_window_of_this_process(monkeypatch, window_handle, process_id, expected):
	"""Tests that the recorder recognizes the windows of Pywinauto Recorder, like its Settings window."""
	def get_window_thread_process_id(handle):
		if process_id == "error":
			raise Exception("Invalid window handle.")
		return 1, os.getpid() if process_id == "this process" else process_id

	monkeypatch.setattr(recorder.win32process, "GetWindowThreadProcessId", get_window_thread_process_id)
	assert recorder._is_window_of_this_process(window_handle) is expected


@pytest.fixture
def fake_hooks(monkeypatch):
	"""
	The mouse cursor is over the window 7, which belongs to Pywinauto Recorder, and the window 8 is in the foreground.
	The window 6 is the hidden window of the tray icon of Pywinauto Recorder.
	"""
	windows = types.SimpleNamespace(under_the_cursor=7, foreground=8)
	monkeypatch.setattr(recorder.win32api, "GetCursorPos", lambda: (1, 2))
	monkeypatch.setattr(recorder.win32gui, "WindowFromPoint", lambda point: windows.under_the_cursor)
	monkeypatch.setattr(recorder.win32gui, "GetForegroundWindow", lambda: windows.foreground)
	monkeypatch.setattr(recorder.win32gui, "IsWindowVisible", lambda window_handle: window_handle != 6)
	monkeypatch.setattr(recorder, "_is_window_of_this_process", lambda window_handle: window_handle in (6, 7))
	return windows


def test_the_clicks_in_the_windows_of_pywinauto_recorder_are_not_recorded(fake_hooks):
	"""Tests that the clicks and the turns of the mouse wheel in the Settings window are not recorded."""
	fake_recorder = types.SimpleNamespace(mode="Record", event_list=[])
	mouse_on = recorder.Recorder._Recorder__mouse_on
	mouse_on(fake_recorder, _button("down"))
	mouse_on(fake_recorder, recorder.mouse.WheelEvent(1, 1.0))
	mouse_on(fake_recorder, _move(1, 2))
	mouse_on(fake_recorder, _move(3, 4))  # the moves are recorded: only the last one is kept
	assert fake_recorder.event_list == [_move(3, 4)]
	fake_hooks.under_the_cursor = 9  # a window of another application
	mouse_on(fake_recorder, _button("down"))
	assert fake_recorder.event_list == [_move(3, 4), _button("down")]


def test_the_keys_typed_in_the_windows_of_pywinauto_recorder_are_not_recorded(fake_hooks):
	"""Tests that the keys typed in the Settings window, when it is in the foreground, are not recorded."""
	fake_recorder = types.SimpleNamespace(mode="Record", event_list=[], _shortcut_keys=_SHORTCUT_KEYS)
	key_on = recorder.Recorder._Recorder__key_on
	key_on(fake_recorder, _key("down", "a"))
	fake_hooks.foreground = 7  # the Settings window
	key_on(fake_recorder, _key("down", "b"))
	assert [event.name for event in fake_recorder.event_list] == ["a"]


class _FakeRecorderForShortcuts(types.SimpleNamespace):
	"""A recorder that writes the actions started by its keyboard shortcuts."""

	def __init__(self, shortcuts, mode="Stop"):
		actions = []
		super().__init__(
			mode=mode, event_list=[], actions=actions, _shortcut_keys=recorder._shortcut_keys(shortcuts),
			_Recorder__start_stop_recording_by_key=lambda: actions.append("record"),
			_Recorder__display_found_element_by_key=lambda: actions.append("copy_code"),
			_Recorder__start_stop_displaying_info_by_key=lambda: actions.append("element_info"),
			switch_backend=lambda: actions.append("backend"))
		self._smart_mode = False

	@property
	def smart_mode(self):
		return self._smart_mode

	@smart_mode.setter
	def smart_mode(self, value):
		self.actions.append("smart_mode")
		self._smart_mode = value


@pytest.fixture
def pressed_keys(monkeypatch):
	"""The keys pressed, by scan code, like keyboard._pressed_events, and the scan codes of the keys of _SCAN_CODES."""
	pressed = {}
	monkeypatch.setattr(recorder.keyboard, "_pressed_events", pressed)
	monkeypatch.setattr(recorder.win32api, "MapVirtualKey", lambda virtual_key, map_type: _SCAN_CODES[virtual_key])
	return pressed


def _shortcut(fake_recorder, pressed_keys, modifiers, name, scan_code, is_keypad=False):
	"""Types a key while modifier keys are pressed: the release of the key starts the action of a keyboard shortcut."""
	key_on = recorder.Recorder._Recorder__key_on
	pressed_keys.clear()
	pressed_keys.update({_MODIFIER_SCAN_CODES[modifier]: None for modifier in modifiers})
	for event in _press(name, scan_code, is_keypad):
		key_on(fake_recorder, event)
	pressed_keys.clear()


def test_shortcut_keys(pressed_keys):
	"""Tests the keys of the keyboard shortcuts, as the 'keyboard' library gives them."""
	assert recorder._shortcut_keys(DEFAULT_SHORTCUTS) == _SHORTCUT_KEYS
	shortcuts = dict(record="F9", smart_mode="", element_info="unknown", copy_code="CTRL+NUM 7")
	assert recorder._shortcut_keys(shortcuts) == {
		"record": recorder._ShortcutKey(67, 0x78, False, frozenset()),
		"copy_code": recorder._ShortcutKey(71, 0x67, True, frozenset({"ctrl"}))}


def test_default_keyboard_shortcuts_start_the_actions(fake_hooks, pressed_keys):
	"""Tests that the default keyboard shortcuts start their actions when their keys are released."""
	fake_recorder = _FakeRecorderForShortcuts(DEFAULT_SHORTCUTS)
	_shortcut(fake_recorder, pressed_keys, ["ctrl", "alt"], "r", 19)
	_shortcut(fake_recorder, pressed_keys, ["ctrl", "alt"], "s", 31)
	_shortcut(fake_recorder, pressed_keys, ["ctrl", "shift"], "D", 32)
	_shortcut(fake_recorder, pressed_keys, ["ctrl", "shift"], "F", 33)
	_shortcut(fake_recorder, pressed_keys, ["ctrl", "alt"], "w", 17)
	assert fake_recorder.actions == ["record", "smart_mode", "element_info", "copy_code", "backend"]


def test_keyboard_shortcuts_need_their_modifier_keys_only(fake_hooks, pressed_keys):
	"""
	Tests that the modifier keys must be the ones of the keyboard shortcut: CTRL+ALT+SHIFT+R and ALT GR+R are not
	CTRL+ALT+R, and are recorded.
	"""
	fake_recorder = _FakeRecorderForShortcuts(DEFAULT_SHORTCUTS, mode="Record")
	_shortcut(fake_recorder, pressed_keys, ["ctrl", "alt", "shift"], "R", 19)
	_shortcut(fake_recorder, pressed_keys, ["alt gr", "alt"], "r", 19)
	_shortcut(fake_recorder, pressed_keys, ["ctrl"], "r", 19)
	assert fake_recorder.actions == []
	assert [(event.event_type, event.scan_code) for event in fake_recorder.event_list] == [("down", 19), ("up", 19)] * 3


def test_changed_keyboard_shortcuts_start_the_actions(fake_hooks, pressed_keys):
	"""Tests the keyboard shortcuts changed in the Settings window: a function key alone, a disabled keyboard shortcut,
	a navigation key that is not the key of the numeric keypad."""
	fake_recorder = _FakeRecorderForShortcuts(
		dict(record="F9", smart_mode="", element_info="CTRL+HOME", copy_code="CTRL+SHIFT+F"))
	_shortcut(fake_recorder, pressed_keys, [], "f9", 67)
	_shortcut(fake_recorder, pressed_keys, ["ctrl", "alt"], "r", 19)  # the default keyboard shortcuts
	_shortcut(fake_recorder, pressed_keys, ["ctrl", "alt"], "s", 31)
	_shortcut(fake_recorder, pressed_keys, ["ctrl"], "7", 71, is_keypad=True)
	_shortcut(fake_recorder, pressed_keys, ["ctrl"], "home", 71)
	assert fake_recorder.actions == ["record", "element_info"]


def test_keyboard_shortcuts_sent_without_scan_code(fake_hooks, pressed_keys):
	"""
	Tests the keyboard shortcuts sent by an application without the scan codes of their keys: the 'keyboard' library
	gives the opposite of their virtual-key codes.
	"""
	fake_recorder = _FakeRecorderForShortcuts(DEFAULT_SHORTCUTS)
	key_on = recorder.Recorder._Recorder__key_on
	pressed_keys.update({-0xA2: None, -0x12: None})  # VK_LCONTROL, VK_MENU
	key_on(fake_recorder, _key("up", "r", -0x52))
	assert fake_recorder.actions == ["record"]


def test_keyboard_shortcuts_are_ignored_in_the_settings_window(fake_hooks, pressed_keys):
	"""
	Tests that the keyboard shortcuts typed in the Settings window do not start their actions: they are typed in its
	fields of keyboard shortcuts. They are not ignored when the hidden window of the tray icon is in the foreground,
	after its menu.
	"""
	fake_recorder = _FakeRecorderForShortcuts(DEFAULT_SHORTCUTS)
	fake_hooks.foreground = 7  # the Settings window
	_shortcut(fake_recorder, pressed_keys, ["ctrl", "alt"], "r", 19)
	assert fake_recorder.actions == []
	fake_hooks.foreground = 6  # the hidden window of the tray icon
	_shortcut(fake_recorder, pressed_keys, ["ctrl", "alt"], "r", 19)
	assert fake_recorder.actions == ["record"]


def test_clean_events_removes_the_releases_of_the_modifier_keys_of_the_keyboard_shortcut():
	"""
	Tests that the releases of the modifier keys of the keyboard shortcut that starts the recording are removed, even
	after a key released before them, and only them: before, the 2 first releases were removed, for CTRL+ALT+R.
	"""
	events = [
		_move(1, 1), _key("down", "a", 30), _key("up", "ctrl", 29), _key("up", "a", 30), _key("up", "shift", 42)] + \
		_typed("b")
	recorder._clean_events(events, released_modifiers={"ctrl", "shift"})
	assert [(event.event_type, event.name) for event in events[1:]] == [
		("down", "a"), ("up", "a"), ("down", "b"), ("up", "b")]
	events = [_move(1, 1)] + _typed("c")
	recorder._clean_events(events, released_modifiers=())  # a keyboard shortcut without modifier key, like F9
	assert [(event.event_type, event.name) for event in events[1:]] == [("down", "c"), ("up", "c")]


def test_the_keys_of_the_keyboard_shortcuts_are_not_written():
	"""Tests that the keyboard shortcuts typed during a recording are not written, with their modifier keys only."""
	keys = dict(_SHORTCUT_KEYS, copy_code=recorder._ShortcutKey(67, 0x78, False, frozenset()))  # F9
	events = _press("f9", 67) + _held("ctrl", _held("shift", _press("F", 33))) + _held("ctrl", _held("alt", _held(
		"shift", _press("R", 19)))) + _typed("a")
	recorder._process_events(events, shortcut_keys=keys)
	assert events == [recorder.SendKeysEvent(
		'"{VK_CONTROL down}{VK_SHIFT down}F{VK_SHIFT up}{VK_CONTROL up}'
		'{VK_CONTROL down}{VK_MENU down}{VK_SHIFT down}R{VK_SHIFT up}{VK_MENU up}{VK_CONTROL up}"'),
		recorder.SendKeysEvent('"a"')]


# ------------------------------------------ backend win32 ------------------------------------------

_TREE_VIEW_PATH = "win32::Gestionnaire de périphériques||MMCMainFrame->||MDIClient->||MMCChildFrm->||TreeView"
"""The path of the tree view of the Device Manager, recorded with the backend win32."""

_KEYBOARD = backends.ItemAtPoint(r"*\Claviers\Clavier PS/2 standard", _Rectangle((150, 200, 270, 216)), False)
"""An item of the tree view of the Device Manager under the mouse cursor, on its text."""


def test_recorder_switches_its_backend():
	"""Tests that the recorder switches its backend between uia and win32, and gives it to the tooltip."""
	fake_recorder = recorder.Recorder.__new__(recorder.Recorder)  # without its thread and its overlays
	tooltip_backends = []
	fake_recorder.backend = backends.get_backend()
	fake_recorder.element_info_tooltip = types.SimpleNamespace(set_backend=tooltip_backends.append)
	assert (fake_recorder.backend_name, fake_recorder.next_backend_name) == ("uia", "win32")
	fake_recorder.switch_backend()
	assert (fake_recorder.backend_name, fake_recorder.backend) == ("win32", backends.get_backend("win32"))
	assert fake_recorder.next_backend_name == "uia"
	fake_recorder.switch_backend()
	assert fake_recorder.backend_name == "uia"
	assert tooltip_backends == ["win32", "uia"]
	with pytest.raises(ValueError, match="The backend 'qt' does not exist"):
		fake_recorder.backend_name = "qt"
	assert fake_recorder.backend_name == "uia"


@pytest.fixture
def fake_loop(monkeypatch):
	"""Replaces the hooks of the keyboard and of the mouse, and the pauses, of the loop of the recorder."""
	comtypes_client = types.SimpleNamespace(_code_cache=types.SimpleNamespace(_find_gen_dir=lambda: "gen"))
	monkeypatch.setitem(sys.modules, "comtypes", types.SimpleNamespace(client=comtypes_client))
	monkeypatch.setitem(sys.modules, "comtypes.client", comtypes_client)
	for name in ("hook", "start_recording", "unhook_all"):
		monkeypatch.setattr(recorder.keyboard, name, lambda *args: None)
	monkeypatch.setattr(recorder.keyboard, "stop_recording", lambda: ["event"])  # the keyboard hook works
	for name in ("hook", "unhook_all"):
		monkeypatch.setattr(recorder.mouse, name, lambda *args: None)
	monkeypatch.setattr(recorder.win32api, "keybd_event", lambda *args: None)
	monkeypatch.setattr(recorder, "_is_window_of_this_process", lambda window_handle: False)
	monkeypatch.setattr(time, "sleep", lambda seconds: None)


def test_recorder_loop_frames_and_records_the_item_under_the_mouse_cursor(monkeypatch, fake_loop):
	"""
	Tests the loop of the recorder with the backend win32: the item of the tree view under the mouse cursor is framed,
	and kept in the event of the element. The icon of the name of the backend is drawn after the icon of the speed of
	the loop.
	"""
	monkeypatch.setattr(recorder.win32api, "GetCursorPos", lambda: (200, 208))
	monkeypatch.setattr(recorder, "get_wrapper_path", lambda wrapper, recorded: _TREE_VIEW_PATH if recorded else "")
	tree_view = types.SimpleNamespace(
		handle=103, parent=lambda: None, rectangle=lambda: _Rectangle((120, 160, 880, 680)),
		backend=types.SimpleNamespace(name="win32"))
	monkeypatch.setattr(recorder, "find_elements", lambda path, window_handle: [tree_view])
	monkeypatch.setattr(backends.get_backend("win32"), "item_from_point", lambda wrapper, x, y: _KEYBOARD if (
		wrapper, x, y) == (tree_view, 200, 208) else None)
	monkeypatch.setattr(recorder, "_backend_icon", lambda backend_name: {"uia": 76, "win32": 77}[backend_name])
	drawn = []

	def refresh():
		fake_recorder.mode = "Quit"  # the loop ends after its first drawing

	fake_recorder = types.SimpleNamespace(
		mode="Initializing", event_list=[], _Recorder__key_on=None, _Recorder__mouse_on=None, smart_mode=False,
		_copy_count=0, _window_filtering_version=0, _colors=dict(recorder_colors.DEFAULT_COLORS),
		element_info_tooltip=types.SimpleNamespace(show=lambda: None),
		main_overlay=types.SimpleNamespace(
			clear_all=lambda: None, add=lambda **kwargs: drawn.append(kwargs), refresh=refresh, quit=lambda: None))
	fake_recorder._frame_color = lambda name: recorder.Recorder._frame_color(fake_recorder, name)
	fake_recorder._Recorder__overlay_add_bold_rectangle = lambda rectangle, color: drawn.append(("frame", rectangle))
	fake_recorder._Recorder__overlay_add_item_rectangle = lambda rectangle, color: recorder.Recorder.\
		_Recorder__overlay_add_item_rectangle(fake_recorder, rectangle, color)
	fake_recorder.backend = types.SimpleNamespace(from_point=lambda x, y: tree_view, name="win32")
	recorder.Recorder.run(fake_recorder)
	assert fake_recorder.last_element_event == recorder.ElementEvent(
		core.Strategy.unique_path, (120, 160, 880, 680), _TREE_VIEW_PATH, _KEYBOARD)
	assert ("frame", (120, 160, 880, 680)) in drawn
	shapes = [shape for shape in drawn if isinstance(shape, dict)]
	assert [(shape["x"], shape["y"], shape["width"], shape["height"], shape["color"]) for shape in shapes
	        if shape.get("thickness") == 2] == [(150, 200, 120, 16, recorder_colors.DEFAULT_COLORS["unique_element"])]
	assert [(shape["hicon"], shape["x"], shape["y"]) for shape in shapes if "hicon" in shape] == [(77, 72, 12)]


def test_letter_width():
	"""
	Tests the width of the letters given to CreateFont for the name of the backend: the text is narrowed to a ratio of
	its natural width, and more when it is still too wide. The width of a text is proportional to the width of its
	letters.
	"""
	from pywinauto_recorder import text_icon
	natural_widths = {"uia": 40, "win32": 78}

	def measure(text):
		# 15: the natural width of the letters
		return lambda width: natural_widths[text] if width == 0 else round(natural_widths[text] * width / 15)

	assert text_icon.letter_width(measure("uia"), 0.6, 44) == 9  # 24 pixels: 60 % of 40
	assert text_icon.letter_width(measure("win32"), 0.6, 44) == 8  # 42 pixels: 60 % would be 46.8 pixels
	assert text_icon.letter_width(lambda width: 0, 0.6, 44) == 0  # an empty text


def test_the_icon_of_the_backend_is_drawn_like_the_icons_of_the_modes(monkeypatch):
	"""
	Tests the icon of the name of the backend: it is created once by name, and drawn in a square like the icons of the
	modes.
	"""
	created = []
	monkeypatch.setattr(recorder, "_backend_icons", {})
	monkeypatch.setattr(recorder, "text_icon", lambda text, color: created.append((text, color)) or 100 + len(created))
	shapes = []
	overlay = types.SimpleNamespace(add=lambda **shape: shapes.append(shape))
	for backend_name in ("win32", "uia", "win32"):
		recorder._overlay_add_backend_icon(overlay, backend_name, 70, 10)
	assert created == [("win32", (0, 0, 160)), ("uia", (0, 0, 160))]
	assert [(shape["hicon"], shape["x"], shape["y"]) for shape in shapes if "hicon" in shape] == [
		(101, 72, 12), (102, 72, 12), (101, 72, 12)]
	squares = [shape for shape in shapes if shape.get("geometry") is recorder.oaam.Shape.rectangle]
	assert [(square["x"], square["y"], square["width"], square["height"]) for square in squares] == [
		(70, 10, 52, 52)] * 3


def test_the_name_of_the_backend_without_its_icon(monkeypatch, capsys):
	"""
	Tests that the name of the backend is written with a font of overlay_arrows_and_more when its icon cannot be
	created: the error is printed once.
	"""
	def text_icon(text, color):
		raise OSError("[WinError 8] Not enough memory resources are available to process this command.")

	monkeypatch.setattr(recorder, "_backend_icons", {})
	monkeypatch.setattr(recorder, "text_icon", text_icon)
	shapes = []
	overlay = types.SimpleNamespace(add=lambda **shape: shapes.append(shape))
	recorder._overlay_add_backend_icon(overlay, "uia", 70, 10)
	recorder._overlay_add_backend_icon(overlay, "uia", 70, 10)
	assert [(shape["text"], shape["x"], shape["y"], shape["width"], shape["text_color"]) for shape in shapes] == [
		("uia", 70, 10, 52, (0, 0, 160))] * 2
	assert capsys.readouterr().out.count("The icon of the backend 'uia' cannot be created") == 1


def test_recorder_waits_in_stop_mode_with_the_name_of_the_backend(monkeypatch):
	"""
	Tests the Stop mode: the icon of the mode and the name of the backend are drawn, again when the backend is switched,
	until the mode changes.
	"""
	monkeypatch.setattr(recorder, "_backend_icon", lambda backend_name: {"uia": 76, "win32": 77}[backend_name])
	drawings, current, pauses = [], [], []
	fake_recorder = types.SimpleNamespace(mode="Stop", backend=backends.get_backend("uia"), main_overlay=types.SimpleNamespace(
		clear_all=current.clear, add=lambda **shape: current.append(shape.get("hicon")),
		refresh=lambda: drawings.append([hicon for hicon in current if hicon is not None])))

	def sleep(seconds):
		pauses.append(seconds)
		if len(pauses) == 2:
			fake_recorder.backend = backends.get_backend("win32")  # CTRL+ALT+W in Stop mode
		elif len(pauses) == 4:
			fake_recorder.mode = "Info"

	monkeypatch.setattr(time, "sleep", sleep)
	recorder.Recorder._Recorder__wait_in_mode(fake_recorder, "Stop", "stop icon", 0.1)
	assert drawings == [["stop icon", 76], ["stop icon", 77]]
	assert pauses == [0.1] * 4


@pytest.mark.skipif(sys.platform != "win32", reason="the icons are drawn by Windows")
def test_text_icon_draws_high_letters_narrowed_to_fit_in_the_icon():
	"""
	Tests the icons of the names of the backends, drawn by Windows: the letters are high, in the color of the text, and
	narrowed to fit in the icon.
	"""
	from pywinauto_recorder import text_icon

	def ink(text):
		"""Returns the left, the right, the top and the bottom of the pixels covered by the letters."""
		pixels = text_icon.text_pixels(text, (0, 0, 160))
		assert len(pixels) == 48 * 48
		assert {pixel & 0xFFFFFF for pixel in pixels if pixel} == {0x0000A0}
		covered = [i for i, pixel in enumerate(pixels) if pixel >> 24 >= 128]
		xs, ys = [i % 48 for i in covered], [i // 48 for i in covered]
		return min(xs), max(xs), min(ys), max(ys)

	left, right, top, bottom = ink("win32")
	assert 2 <= left and right <= 45 and right - left >= 30  # narrowed to fit in the icon, without its margins
	assert bottom - top >= 17  # the digits are 20 pixels high
	left_uia, right_uia, _, _ = ink("uia")
	assert right_uia - left_uia < right - left
	assert text_icon.text_icon("uia", (0, 0, 160))


def test_process_events_click_on_an_item():
	"""Tests that a click on an item keeps its item, and that the position of the click is in the item."""
	events = [
		_move(200, 208), recorder.ElementEvent(None, _Rectangle((120, 160, 880, 680)), _TREE_VIEW_PATH, _KEYBOARD),
		_button("down"), _button("up", 1.1)]
	recorder._process_events(events)
	assert [e for e in events if isinstance(e, recorder.ClickEvent)] == [
		recorder.ClickEvent("left", 1, _TREE_VIEW_PATH, (200 - 210) / 59, 0.0, 1.1, _KEYBOARD)]


def test_script_of_a_recording_with_the_backend_win32(default_output_folder, tmp_path):
	"""
	Tests the script of a recording with the backend win32: the UIPath block of its window has backend="win32", the
	clicks on the items of a tree view have item=, and the position of a click on the button of an item is written.
	The elements of uia are in a block of their own.
	"""
	button_of_the_monitors = backends.ItemAtPoint(r"*\Moniteurs", _Rectangle((150, 100, 210, 116)), True)
	events = [
		recorder.ClickEvent("left", 1, _TREE_VIEW_PATH, 0.1, 0.2, 1.0, _KEYBOARD),
		recorder.ClickEvent("right", 1, _TREE_VIEW_PATH, 0.0, 0.0, 2.0, _KEYBOARD),
		recorder.ClickEvent("left", 1, _TREE_VIEW_PATH, -1.3, 0.0, 3.0, button_of_the_monitors),
		recorder.ClickEvent("left", 1, "Sans titre - Bloc-notes||Window->Éditeur de texte||Document", 0.0, 0.0, 4.0)]
	script = recorder._write_in_file(events, output_folder=tmp_path).read_text(encoding=sys.getdefaultencoding())
	assert script.endswith(
		'\n\nwith UIPath(u"Gestionnaire de périphériques||MMCMainFrame", backend="win32"):\n'
		'\twith UIPath(u"||MDIClient->||MMCChildFrm"):\n'
		'\t\tclick(u"||TreeView", item=r"*\\Claviers\\Clavier PS/2 standard")\n'
		'\t\tright_click(u"||TreeView", item=r"*\\Claviers\\Clavier PS/2 standard")\n'
		'\t\tclick(u"||TreeView%(-130.00,0.00)", item=r"*\\Moniteurs")\n'
		'\nwith UIPath(u"Sans titre - Bloc-notes||Window"):\n'
		'\tclick(u"Éditeur de texte||Document")\n')


def test_script_of_items_in_relative_coordinate_mode(default_output_folder, tmp_path):
	"""
	Tests the script of the actions on items in relative coordinate mode: the position in the item, and an item path
	that cannot be written in a raw string.
	"""
	disk = backends.ItemAtPoint('*\\Lecteurs de disque\\Disque "USB"', _Rectangle((150, 200, 270, 216)), False)
	events = [
		recorder.ClickEvent("left", 2, _TREE_VIEW_PATH, 0.25, -0.5, 1.0, disk),
		recorder.FindEvent(_TREE_VIEW_PATH, 0.0, 0.0, 2.0, _KEYBOARD)]
	script = recorder._write_in_file(events, relative_coordinate_mode=True, output_folder=tmp_path).read_text(
		encoding=sys.getdefaultencoding())
	assert script.endswith(
		'\t\tdouble_click(u"||TreeView%(25.00,-50.00)", item=u"*\\\\Lecteurs de disque\\\\Disque \\"USB\\"")\n'
		'\t\twrapper = find(u"||TreeView", item=r"*\\Claviers\\Clavier PS/2 standard")\n')


def test_copy_the_code_that_finds_an_item_of_win32(monkeypatch):
	"""Tests the code copied for an item of win32 under the mouse cursor: the backend of its window, and item=."""
	copied = []
	monkeypatch.setattr(recorder.pyperclip, "copy", copied.append)
	monkeypatch.setattr(recorder.win32api, "GetCursorPos", lambda: (200, 208))
	fake_recorder = types.SimpleNamespace(
		last_element_event=recorder.ElementEvent(None, _Rectangle((120, 160, 880, 680)), _TREE_VIEW_PATH, _KEYBOARD),
		relative_coordinate_mode=False, event_list=[_move(1, 1)], mode="Record", _copy_count=0)
	recorder.Recorder._Recorder__display_found_element_by_key(fake_recorder)
	assert copied == [
		'with UIPath(u"Gestionnaire de périphériques||MMCMainFrame", backend="win32"):\n'
		'\twrapper = find(u"||MDIClient->||MMCChildFrm->||TreeView", item=r"*\\Claviers\\Clavier PS/2 standard")\n'
		'\twrapper.draw_outline()\n']
	find_event = fake_recorder.event_list[-1]
	assert (find_event.path, find_event.dx, find_event.dy, find_event.item) == (
		_TREE_VIEW_PATH, (200 - 210) / 59, 0.0, _KEYBOARD)


def test_relative_path_of_an_element_of_an_array_with_a_reference():
	"""
	Tests the relative path of an element of a row given by a reference element: a regular expression keeps 'RegEx: ',
	like the name of an edit box of win32, and a single entry is not written after a path separator.
	"""
	assert recorder._get_relative_path(
		"win32::Propriétés||Dialog",
		"win32::Propriétés||Dialog->RegEx: .*||Edit#[win32::Propriétés||Dialog->Nom :||Static,0]"
	) == "RegEx: .*||Edit#[Nom :||Static,0]"
	assert recorder._get_relative_path("W||Window", "W||Window->||Pane->||Edit#[W||Window->||Pane->Nom :||Text,1]") == \
		"||Pane->||Edit#[||Pane->Nom :||Text,1]"
	assert recorder._get_relative_path("W||Window", "W||Window->||Edit#[W||Window->Nom :||Text,1]") == \
		"||Edit#[Nom :||Text,1]"


################################################################################################
#                                     Tests of the settings                                    #
################################################################################################

@pytest.mark.parametrize("text, color", [
	("#00FF00", (0, 255, 0)), ("00ff00", (0, 255, 0)), (" #FfC800 ", (255, 200, 0)), ("#000000", (0, 0, 0)),
	("#FFFFFF", (255, 255, 255)),
])
def test_parse_and_format_a_color(text, color):
	"""Tests that a color is written like #00FF00 in config.ini: red, green and blue, from 00 to FF."""
	assert recorder_colors.parse_color(text) == color
	assert recorder_colors.format_color(color) == "#" + text.strip().lstrip("#").upper()


@pytest.mark.parametrize("text", ["#00FF0", "green", "#00FF00FF", "", "#GG0000", "0, 255, 0"])
def test_parse_a_wrong_color(text):
	"""Tests that a text that is not a color is refused, with the way to write a color."""
	with pytest.raises(ValueError, match="is not a color: write it like #00FF00"):
		recorder_colors.parse_color(text)


@pytest.mark.parametrize("text, transparency", [("40", 40), ("40 %", 40), ("40%", 40), ("0", 0), (" 100 ", 100)])
def test_parse_a_transparency(text, transparency):
	"""Tests that a transparency is a percentage, from 0 (opaque) to 100 (invisible)."""
	assert recorder_colors.parse_transparency(text) == transparency
	assert recorder_colors.check_transparency(transparency) == transparency


@pytest.mark.parametrize("value", ["101", "-1", "4.5", "x", "", "40 %%"])
def test_parse_a_wrong_transparency(value):
	with pytest.raises(ValueError, match="is not a transparency: write a percentage from 0"):
		recorder_colors.parse_transparency(value)


@pytest.mark.parametrize("value", [101, -1, 40.5, "40", None, (40,)])
def test_check_a_wrong_transparency(value):
	with pytest.raises(ValueError, match="is not a transparency"):
		recorder_colors.check_transparency(value)


@pytest.mark.parametrize("value", [(0, 255), (0, 255, 256), (-1, 0, 0), "#00FF00", None, (0.5, 1, 2)])
def test_check_a_wrong_color(value):
	with pytest.raises(ValueError, match="is not a color"):
		recorder_colors.check_color(value)


def test_default_colors_and_transparencies():
	"""Tests the default colors and transparencies: the colors that Pywinauto Recorder has always used."""
	assert recorder_colors.DEFAULT_COLORS == dict(
		unique_element=(0, 255, 0), array_element=(255, 200, 0), reference_element=(0, 0, 255),
		same_path_elements=(255, 0, 0), element_outline=(0, 0, 255), parent_outline=(255, 0, 255))
	assert recorder_colors.DEFAULT_TRANSPARENCIES == dict(frames=40, information=0)
	assert [color.name for color in recorder_colors.COLORS] == list(recorder_colors.DEFAULT_COLORS)
	assert recorder_colors.check_color([0, 255.0, 0]) == (0, 255, 0)


def test_white_is_drawn_almost_white():
	"""Tests that pure white, the transparent color of the overlays, is drawn as #FFFFFE: it stays visible."""
	assert recorder_colors.overlay_color((255, 255, 255)) == (255, 255, 254)
	assert recorder_colors.overlay_color([0, 255, 0]) == (0, 255, 0)


def test_mix_of_a_color_with_its_transparency():
	"""Tests the color seen on the screen when a color is drawn with a transparency on another color."""
	assert recorder_colors.mix((0, 255, 0), (255, 255, 255), 40) == (102, 255, 102)
	assert recorder_colors.mix((0, 255, 0), (255, 255, 255), 0) == (0, 255, 0)
	assert recorder_colors.mix((0, 255, 0), (10, 20, 30), 100) == (10, 20, 30)
	assert recorder_colors.from_int(recorder_colors.to_int((255, 200, 1))) == (255, 200, 1)
	assert recorder_colors.to_int((255, 200, 1)) == 0xFFC801


def test_load_settings_without_configuration_file(tmp_path):
	"""Tests that the settings have their default values when the configuration file does not exist."""
	assert load_settings(tmp_path / "config.ini") == Settings(output_folder="", relative_coordinates=False, menu_click=False)


def test_settings_are_saved_and_loaded(tmp_path):
	"""Tests that the saved settings are loaded again, and that a new configuration file has the window filtering."""
	config_file = tmp_path / "Pywinauto recorder" / "config.ini"
	settings = Settings(output_folder=str(tmp_path / "scripts"), relative_coordinates=True, menu_click=False)
	save_settings(settings, config_file)
	assert load_settings(config_file) == settings
	text = config_file.read_text(encoding="utf-8")
	assert text.startswith(recorder_settings.DEFAULT_CONFIG_TEXT.rstrip())
	assert "relative_coordinates = yes\nmenu_click = no\n" in text


def test_save_settings_keeps_the_other_lines(tmp_path):
	"""Tests that the window filtering, the comments, the other sections and the line breaks of Windows are kept."""
	config_file = tmp_path / "config.ini"
	lines = [
		"[window_filtering]", "    mode = admit_windows", "    admit_windows = ['Notepad']", "    ignore_windows = []",
		"", "; my comment", "[generated_code]", "# menu_click is useful for Notepad", "menu_click = no", "",
		"[my_section]", "my_option = 1"]
	config_file.write_bytes("\r\n".join(lines).encode("utf-8") + b"\r\n")
	settings = load_settings(config_file)
	assert (settings.window_filtering_mode, settings.admit_windows, settings.ignore_windows) == (
		"admit_windows", ["Notepad"], [])
	settings.relative_coordinates = settings.menu_click = True
	save_settings(settings, config_file)
	new_lines = config_file.read_bytes().decode("utf-8").split("\r\n")
	assert new_lines == [
		"[window_filtering]", "    mode = admit_windows", "    admit_windows = ['Notepad']", "    ignore_windows = []",
		"", "; my comment", "[generated_code]", "# menu_click is useful for Notepad", "menu_click = yes",
		"relative_coordinates = yes", "", "[my_section]", "my_option = 1", "",
		"[output]", "# Folder of the recorded scripts (empty: the folder of this file)", "folder =", "",
		"[keyboard_shortcuts]", "# Keyboard shortcuts, like CTRL+ALT+R (empty: no keyboard shortcut)",
		"record = CTRL+ALT+R", "smart_mode = CTRL+ALT+S", "element_info = CTRL+SHIFT+D", "copy_code = CTRL+SHIFT+F",
		"backend = CTRL+ALT+W", "",
		"[colors]",
		"# Colors of the frames around the elements and of the outlines of the element information, like #00FF00 (red,",
		"# green and blue), and transparencies in % (0: opaque, 100: invisible)",
		"unique_element = #00FF00", "array_element = #FFC800", "reference_element = #0000FF",
		"same_path_elements = #FF0000", "frames_transparency = 40", "element_outline = #0000FF",
		"parent_outline = #FF00FF", "information_transparency = 0", ""]


def test_save_settings_replaces_the_values(tmp_path):
	"""Tests that the values of the settings are replaced, even a value written on several lines."""
	config_file = tmp_path / "config.ini"
	config_file.write_text(
		"[output]\nfolder = D:\\a\n    b\n    # comment\n[generated_code]\nMenu_Click: yes\nrelative_coordinates = no\n",
		encoding="utf-8")
	save_settings(Settings(output_folder="E:\\scripts", relative_coordinates=True, menu_click=False), config_file)
	assert config_file.read_text(encoding="utf-8").startswith(
		"[output]\nfolder = E:\\scripts\n    # comment\n[generated_code]\nMenu_Click = no\n"
		"relative_coordinates = yes\n\n[keyboard_shortcuts]\n")
	assert load_settings(config_file) == Settings(output_folder="E:\\scripts", relative_coordinates=True, menu_click=False)


@pytest.mark.parametrize("output_folder", ["", "  ", str(DEFAULT_OUTPUT_FOLDER), '"' + str(DEFAULT_OUTPUT_FOLDER) + '"'])
def test_the_default_output_folder_is_saved_as_an_empty_value(tmp_path, output_folder):
	"""Tests that the default output folder is saved as an empty value: the configuration file keeps working when the
	home folder of the user changes."""
	config_file = tmp_path / "config.ini"
	save_settings(Settings(output_folder=output_folder), config_file)
	assert "\nfolder =\n" in config_file.read_text(encoding="utf-8")
	assert load_settings(config_file).output_folder_path == DEFAULT_OUTPUT_FOLDER


def test_keyboard_shortcuts_are_saved_and_loaded(tmp_path):
	"""Tests that the keyboard shortcuts are saved in config.ini: an empty value disables a keyboard shortcut."""
	config_file = tmp_path / "config.ini"
	settings = Settings()
	assert settings.keyboard_shortcuts == DEFAULT_SHORTCUTS and settings.keyboard_shortcuts is not DEFAULT_SHORTCUTS
	settings.keyboard_shortcuts.update(record="F9", smart_mode="", copy_code="alt+ctrl+c")
	save_settings(settings, config_file)
	assert (
		"[keyboard_shortcuts]\n# Keyboard shortcuts, like CTRL+ALT+R (empty: no keyboard shortcut)\nrecord = F9\n"
		"smart_mode =\nelement_info = CTRL+SHIFT+D\ncopy_code = CTRL+ALT+C\nbackend = CTRL+ALT+W\n"
	) in config_file.read_text(encoding="utf-8")
	assert load_settings(config_file).keyboard_shortcuts == dict(
		record="F9", smart_mode="", element_info="CTRL+SHIFT+D", copy_code="CTRL+ALT+C", backend="CTRL+ALT+W")
	assert Settings().keyboard_shortcuts == DEFAULT_SHORTCUTS  # the default keyboard shortcuts are not changed


def test_load_keyboard_shortcuts_with_wrong_values(tmp_path, capsys):
	"""Tests that a keyboard shortcut that is unknown or not allowed in config.ini has its default value."""
	config_file = tmp_path / "config.ini"
	config_file.write_text(
		"[keyboard_shortcuts]\nrecord = SHIFT+R\nsmart_mode = CTRL+ALT+;\nelement_info = ctrl + num 5\n",
		encoding="utf-8")
	assert load_settings(config_file).keyboard_shortcuts == dict(DEFAULT_SHORTCUTS, element_info="CTRL+NUM 5")
	out = capsys.readouterr().out
	assert "keyboard shortcut 'record': CTRL or ALT is required" in out and "CTRL+ALT+R is used" in out
	assert "keyboard shortcut 'smart_mode': ';' is not a key of a keyboard shortcut" in out


def test_save_settings_with_a_keyboard_shortcut_not_allowed(tmp_path):
	"""Tests that a keyboard shortcut that is not allowed is not saved."""
	settings = Settings()
	settings.keyboard_shortcuts["record"] = "R"
	with pytest.raises(ValueError, match="CTRL or ALT is required"):
		save_settings(settings, tmp_path / "config.ini")
	assert not (tmp_path / "config.ini").exists()


def test_load_settings_with_wrong_values(tmp_path, capsys):
	"""Tests that a setting that cannot be read has its default value, and that the error is printed."""
	config_file = tmp_path / "config.ini"
	config_file.write_text("[generated_code]\nmenu_click = maybe\nrelative_coordinates = on\n", encoding="utf-8")
	assert load_settings(config_file) == Settings(output_folder="", relative_coordinates=True, menu_click=False)
	assert "'menu_click' must be 'yes' or 'no'" in capsys.readouterr().out
	config_file.write_text("folder = without section\n", encoding="utf-8")
	assert load_settings(config_file) == Settings()
	assert "the default settings are used" in capsys.readouterr().out


def test_colors_are_saved_and_loaded(tmp_path):
	"""Tests that the colors and the transparencies are saved in the section [colors] of config.ini, and loaded again."""
	config_file = tmp_path / "config.ini"
	settings = Settings()
	assert settings.colors == recorder_colors.DEFAULT_COLORS and settings.colors is not recorder_colors.DEFAULT_COLORS
	settings.colors.update(unique_element=(1, 2, 3), parent_outline=(255, 255, 255))
	settings.transparencies.update(frames=25)
	save_settings(settings, config_file)
	assert (
		"[colors]\n"
		"# Colors of the frames around the elements and of the outlines of the element information, like #00FF00 (red,\n"
		"# green and blue), and transparencies in % (0: opaque, 100: invisible)\n"
		"unique_element = #010203\narray_element = #FFC800\nreference_element = #0000FF\nsame_path_elements = #FF0000\n"
		"frames_transparency = 25\nelement_outline = #0000FF\nparent_outline = #FFFFFF\ninformation_transparency = 0\n"
	) in config_file.read_text(encoding="utf-8")
	loaded = load_settings(config_file)
	assert (loaded.colors, loaded.transparencies) == (settings.colors, settings.transparencies)
	assert Settings().colors == recorder_colors.DEFAULT_COLORS  # the default colors are not changed


def test_load_colors_with_wrong_values(tmp_path, capsys):
	"""Tests that a color or a transparency that cannot be read in config.ini has its default value."""
	config_file = tmp_path / "config.ini"
	config_file.write_text(
		"[colors]\nunique_element = green\narray_element = #123456\nframes_transparency = 150\n"
		"information_transparency = 10 %\n", encoding="utf-8")
	settings = load_settings(config_file)
	assert settings.colors == dict(recorder_colors.DEFAULT_COLORS, array_element=(0x12, 0x34, 0x56))
	assert settings.transparencies == dict(frames=40, information=10)
	out = capsys.readouterr().out
	assert "color 'unique_element': 'green' is not a color" in out and "The default color #00FF00 is used." in out
	assert "'frames_transparency': '150' is not a transparency" in out and "The default transparency 40 % is used." in out


def test_save_settings_with_a_wrong_color(tmp_path):
	"""Tests that a color or a transparency that is not valid is not saved."""
	settings = Settings()
	settings.colors["unique_element"] = (0, 256, 0)
	with pytest.raises(ValueError, match="is not a color"):
		save_settings(settings, tmp_path / "config.ini")
	settings = Settings()
	settings.transparencies["frames"] = 101
	with pytest.raises(ValueError, match="is not a transparency"):
		save_settings(settings, tmp_path / "config.ini")
	assert not (tmp_path / "config.ini").exists()


def test_configuration_file_in_the_encoding_of_windows(tmp_path, monkeypatch):
	"""Tests that a configuration file written in the encoding of Windows by a text editor is read, and stays in this
	encoding."""
	monkeypatch.setattr(recorder_settings.locale, "getpreferredencoding", lambda do_setlocale=True: "cp1252")
	config_file = tmp_path / "config.ini"
	config_file.write_bytes("[output]\nfolder = C:\\Users\\Hélène\\scripts\n".encode("cp1252"))
	settings = load_settings(config_file)
	assert settings.output_folder == "C:\\Users\\Hélène\\scripts"
	settings.menu_click = True
	save_settings(settings, config_file)
	assert config_file.read_bytes().decode("cp1252").startswith("[output]\nfolder = C:\\Users\\Hélène\\scripts\n")


@pytest.mark.parametrize("output_folder, expected", [
	("", DEFAULT_OUTPUT_FOLDER),
	("scripts", DEFAULT_OUTPUT_FOLDER / "scripts"),
	(str(pathlib.Path.home() / "scripts"), pathlib.Path.home() / "scripts"),
	('"' + str(pathlib.Path.home() / "scripts") + '" ', pathlib.Path.home() / "scripts"),
	(os.path.join("~", "scripts"), pathlib.Path.home() / "scripts"),
])
def test_output_folder_path(output_folder, expected):
	"""Tests the output folder written by the user: quotes, '~', relative path..."""
	assert Settings(output_folder=output_folder).output_folder_path == expected


def test_output_folder_path_with_an_environment_variable(monkeypatch, tmp_path):
	"""Tests that the environment variables of the output folder are replaced, like %USERPROFILE%."""
	monkeypatch.setenv("MY_SCRIPTS", str(tmp_path))
	variable = "%MY_SCRIPTS%" if sys.platform == "win32" else "$MY_SCRIPTS"
	assert Settings(output_folder=os.path.join(variable, "a")).output_folder_path == tmp_path / "a"


def test_read_config_file_with_the_settings_only(tmp_path, monkeypatch, capsys):
	"""Tests that the window filtering has its default values when the configuration file has the settings only."""
	config_file = tmp_path / "config.ini"
	save_settings(Settings(menu_click=True), config_file)
	config_file.write_text(
		config_file.read_text(encoding="utf-8").replace(recorder_settings.DEFAULT_CONFIG_TEXT.rstrip(), ""),
		encoding="utf-8")
	assert "window_filtering" not in config_file.read_text(encoding="utf-8")
	monkeypatch.setattr(recorder_settings, "CONFIG_FILE", config_file)
	monkeypatch.setattr(core, "core_settings", core.core_settings)  # restored after the test
	core.read_config_file()
	assert core.core_settings.window_filtering.mode == "ignore_windows"
	assert core.core_settings.window_filtering.ignore_windows == []
	assert "Reading configuration file" in capsys.readouterr().out


################################################################################################
#                                Tests of the window filtering                                 #
################################################################################################

def test_window_filtering_mode():
	"""Tests the modes of the window filtering: a mode that is not ignore_windows or admit_windows is refused."""
	assert [window_filtering.parse_mode(text) for text in ("ignore_windows", " admit_windows ")] == [
		"ignore_windows", "admit_windows"]
	assert window_filtering.DEFAULT_MODE == "ignore_windows"
	with pytest.raises(ValueError, match="'admit' is not a mode of the window filtering: write ignore_windows or "):
		window_filtering.parse_mode("admit")
	with pytest.raises(ValueError):
		window_filtering.check_mode(None)


@pytest.mark.parametrize("text, texts", [
	("['Notepad', 'Google Chrome']", ["Notepad", "Google Chrome"]),
	("[]", []),
	("('Notepad',)", ["Notepad"]),
	("['Notepad', '', 'Notepad', ' - Paint']", ["Notepad", " - Paint"]),  # without empty text and duplicates
	("[\n    'Notepad',\n    'Paint']", ["Notepad", "Paint"]),  # a value written on several lines in config.ini
	('["Bob\'s window", "é"]', ["Bob's window", "é"]),
])
def test_window_texts_are_read_like_a_list_of_python(text, texts):
	"""Tests that the texts of the window titles are written in config.ini like a list of Python, and read again."""
	assert window_filtering.parse_window_texts(text) == texts
	assert window_filtering.parse_window_texts(window_filtering.format_window_texts(texts)) == texts


@pytest.mark.parametrize("text", ["Notepad", "'Notepad'", "[1]", "{'Notepad'}", "['Notepad'", "[Notepad]", ""])
def test_wrong_window_texts(text):
	"""Tests that a text that is not a list of texts is refused, with an example of a list in the message."""
	message = "is not a list of texts: write it like ['Notepad', 'Google Chrome']."
	with pytest.raises(ValueError, match=re.escape(message)):
		window_filtering.parse_window_texts(text)


def test_check_window_texts():
	"""Tests that the texts are a new list, without empty texts and duplicates, and that a text alone is refused."""
	texts = ["Notepad", "Notepad", ""]
	assert window_filtering.check_window_texts(texts) == ["Notepad"] and texts == ["Notepad", "Notepad", ""]
	for wrong_texts in ("Notepad", [b"Notepad"], [None]):
		with pytest.raises(ValueError):
			window_filtering.check_window_texts(wrong_texts)


@pytest.mark.parametrize("title, mode, expected", [
	("Untitled - Notepad", "ignore_windows", True),
	("New Tab - Google Chrome", "ignore_windows", False),
	("Program Manager", "ignore_windows", False),
	("google chrome", "ignore_windows", True),  # the uppercase and lowercase letters must be the same
	(None, "ignore_windows", True),
	("Untitled - Notepad", "admit_windows", True),
	("Untitled - Paint", "admit_windows", False),
	("untitled - notepad", "admit_windows", False),
	(None, "admit_windows", False),
])
def test_is_taken_into_account(title, mode, expected):
	"""Tests the window filtering: a window is in a list when its title contains one of its texts."""
	assert window_filtering.is_taken_into_account(
		title, mode, admit_windows=["Notepad"], ignore_windows=["Google Chrome", "Program Manager"]) is expected


def test_no_window_is_admitted_with_an_empty_list():
	"""Tests that no window is taken into account in the mode admit_windows when its list is empty."""
	assert not window_filtering.is_taken_into_account("Untitled - Notepad", "admit_windows", [], ["Notepad"])
	assert window_filtering.is_taken_into_account("Untitled - Notepad", "ignore_windows", ["Paint"], [])


def test_window_filtering_is_saved_and_loaded(tmp_path):
	"""
	Tests that the window filtering is saved in the section [window_filtering] of config.ini, with the keys of the
	previous versions, and loaded again.
	"""
	config_file = tmp_path / "config.ini"
	settings = Settings(
		window_filtering_mode="admit_windows", admit_windows=["Notepad", "Bob's window"], ignore_windows=["Chrome"])
	save_settings(settings, config_file)
	assert load_settings(config_file) == settings
	text = config_file.read_text(encoding="utf-8")
	assert "[window_filtering]\n    mode = admit_windows\n    admit_windows = ['Notepad', \"Bob's window\"]\n" in text
	assert "    ignore_windows = ['Chrome']\n" in text
	assert Settings().window_filtering_mode == "ignore_windows"
	assert (Settings().admit_windows, Settings().ignore_windows) == ([], [])


def test_window_filtering_section_is_added_with_its_comments(tmp_path):
	"""Tests that the section [window_filtering] is added with comments when config.ini does not have it."""
	config_file = tmp_path / "config.ini"
	config_file.write_text("[output]\nfolder =\n", encoding="utf-8")
	save_settings(Settings(ignore_windows=["Google Chrome", "Program Manager"]), config_file)
	lines = config_file.read_text(encoding="utf-8").splitlines()
	start = lines.index("[window_filtering]")
	assert lines[start + 1:] == [
		"# Windows taken into account to record and to replay: all the windows except the windows of ignore_windows",
		"# (mode = ignore_windows), or only the windows of admit_windows (mode = admit_windows). A window is in a list",
		"# when its title contains one of its texts, like ['Notepad', 'Google Chrome']",
		"mode = ignore_windows", "admit_windows = []", "ignore_windows = ['Google Chrome', 'Program Manager']"]


def test_load_settings_with_a_wrong_window_filtering(tmp_path, capsys):
	"""
	Tests that a mode or a list of the window filtering that cannot be read has its default value, and that the error
	is printed.
	"""
	config_file = tmp_path / "config.ini"
	config_file.write_text(
		"[window_filtering]\nmode = admit\nadmit_windows = Notepad\nignore_windows = ['Google Chrome']\n",
		encoding="utf-8")
	settings = load_settings(config_file)
	assert (settings.window_filtering_mode, settings.admit_windows, settings.ignore_windows) == (
		"ignore_windows", [], ["Google Chrome"])
	output = capsys.readouterr().out
	assert "'admit' is not a mode of the window filtering" in output and "default mode ignore_windows is used" in output
	assert "'admit_windows': 'Notepad' is not a list of texts" in output and "The default list [] is used." in output


def test_save_settings_refuses_a_wrong_window_filtering(tmp_path):
	"""Tests that a wrong mode or a list that is not a list of texts is not saved."""
	config_file = tmp_path / "config.ini"
	wrong_settings = (
		Settings(window_filtering_mode="admit"), Settings(ignore_windows=[1]), Settings(admit_windows="Notepad"))
	for settings in wrong_settings:
		with pytest.raises(ValueError):
			save_settings(settings, config_file)
	assert not config_file.exists()


@pytest.fixture
def config_file_of_core(tmp_path, monkeypatch):
	"""The configuration file read by core.read_config_file. The window filtering of core is restored after the test."""
	config_file = tmp_path / "config.ini"
	monkeypatch.setattr(recorder_settings, "CONFIG_FILE", config_file)
	monkeypatch.setattr(core, "core_settings", core.core_settings)
	return config_file


def test_read_config_file_reads_the_window_filtering(config_file_of_core, capsys):
	"""
	Tests that core reads the window filtering of config.ini, written with tabulations like in a tutorial, and the 2
	lists whatever the mode.
	"""
	config_file_of_core.write_text(
		"[window_filtering]\n\t\tmode = admit_windows\n\t\tadmit_windows = ['Notepad']\n"
		"\t\tignore_windows = ['Google Chrome', 'Program Manager']", encoding="utf-8")
	core.read_config_file()
	window_filtering_of_core = core.core_settings.window_filtering
	assert (window_filtering_of_core.mode, window_filtering_of_core.admit_windows) == ("admit_windows", ["Notepad"])
	assert window_filtering_of_core.ignore_windows == ["Google Chrome", "Program Manager"]
	output = capsys.readouterr().out
	assert "Window filtering mode: admit_windows" in output and "Admitted windows: ['Notepad']" in output


@pytest.mark.parametrize("text, error", [
	("[window_filtering]\nmode = ignore_windows\nadmit_windows = []\nignore_windows = Notepad\n", True),
	("[window_filtering]\nmode = ignore\nadmit_windows = []\nignore_windows = []\n", True),
	("[window_filtering]\nmode = ignore_windows\n", False),  # the lists are missing: their default value
	("mode = ignore_windows\n", True),  # not an INI file: no section
	("[window_filtering]\nmode = ignore_windows\n[window_filtering]\n", True),  # 2 sections with the same name
])
def test_read_config_file_does_not_stop_on_a_wrong_window_filtering(config_file_of_core, capsys, text, error):
	"""
	Tests that core uses the default window filtering when config.ini cannot be read, and prints the error: before,
	pywinauto_recorder could not be imported, so Pywinauto Recorder and the replayed scripts stopped at once.
	"""
	core.set_window_filtering("admit_windows", ["Notepad"], [])
	config_file_of_core.write_text(text, encoding="utf-8")
	core.read_config_file()
	window_filtering_of_core = core.core_settings.window_filtering
	assert (window_filtering_of_core.mode, window_filtering_of_core.ignore_windows) == ("ignore_windows", [])
	output = capsys.readouterr().out
	assert "Window filtering mode: ignore_windows" in output
	assert ("Error in '" + str(config_file_of_core) + "'" in output) is error


def test_read_config_file_creates_the_configuration_file(config_file_of_core, capsys):
	"""Tests that core creates config.ini with the default window filtering when it does not exist."""
	core.set_window_filtering("admit_windows", ["Notepad"], [])
	core.read_config_file()
	assert config_file_of_core.read_text() == recorder_settings.DEFAULT_CONFIG_TEXT
	assert core.core_settings.window_filtering.mode == "ignore_windows"
	assert "not found" in capsys.readouterr().out


def _windows_named(*names):
	return [types.SimpleNamespace(element_info=types.SimpleNamespace(name=name)) for name in names]


def test_filter_window_candidates(monkeypatch):
	"""Tests that the windows where the elements are searched are filtered like before the Settings window."""
	monkeypatch.setattr(core, "core_settings", core.core_settings)
	windows = _windows_named("Untitled - Notepad", "New Tab - Google Chrome", "Program Manager", None)
	core.set_window_filtering("ignore_windows", ["Notepad"], ["Google Chrome", "Program Manager"])
	assert [window.element_info.name for window in core.filter_window_candidates(windows)] == [
		"Untitled - Notepad", None]
	core.set_window_filtering("admit_windows", ["Notepad"], ["Google Chrome", "Program Manager"])
	assert [window.element_info.name for window in core.filter_window_candidates(windows)] == ["Untitled - Notepad"]
	with pytest.raises(ValueError):
		core.set_window_filtering("admit", [], [])
	assert core.core_settings.window_filtering.mode == "admit_windows"  # not changed


def test_set_window_filtering_replaces_the_settings_of_core(monkeypatch):
	"""
	Tests that the window filtering of core is replaced at once: a search in another thread reads the old settings or
	the new ones, never a mix of them. The lists given are copied.
	"""
	monkeypatch.setattr(core, "core_settings", core.core_settings)
	old_settings = core.core_settings
	admit_windows = ["Notepad"]
	core.set_window_filtering("admit_windows", admit_windows, [])
	admit_windows.append("Paint")
	assert core.core_settings is not old_settings
	assert core.core_settings.window_filtering.admit_windows == ["Notepad"]


def test_recorder_set_window_filtering_searches_the_elements_again(monkeypatch):
	"""
	Tests that a new window filtering is used by the recorder at once: the elements found before are forgotten, and the
	element under the mouse cursor is searched again.
	"""
	monkeypatch.setattr(core, "core_settings", core.core_settings)
	cleared = []
	monkeypatch.setattr(recorder.find_elements, "cache_clear", lambda: cleared.append("recorder"), raising=False)
	monkeypatch.setattr(recorder, "find_cache_clear", lambda: cleared.append("player"))
	fake_recorder = types.SimpleNamespace(_window_filtering_version=0)
	recorder.Recorder.set_window_filtering(fake_recorder, "admit_windows", ["Notepad"], ["Paint"])
	window_filtering_of_core = core.core_settings.window_filtering
	assert (window_filtering_of_core.mode, window_filtering_of_core.admit_windows) == ("admit_windows", ["Notepad"])
	assert window_filtering_of_core.ignore_windows == ["Paint"]
	assert cleared == ["recorder", "player"] and fake_recorder._window_filtering_version == 1
	with pytest.raises(ValueError):
		recorder.Recorder.set_window_filtering(fake_recorder, "admit_windows", "Notepad", [])
	assert fake_recorder._window_filtering_version == 1


################################################################################################
#                                Tests of the keyboard shortcuts                               #
################################################################################################

@pytest.mark.parametrize("text, expected", [
	("CTRL+ALT+R", "CTRL+ALT+R"),
	("alt + ctrl + r", "CTRL+ALT+R"),
	("Control+Shift+f", "CTRL+SHIFT+F"),
	("ctrl+alt+shift+1", "CTRL+ALT+SHIFT+1"),
	("f9", "F9"),
	("shift+F24", "SHIFT+F24"),
	("ctrl+alt+page  up", "CTRL+ALT+PAGE UP"),
	("alt+num 5", "ALT+NUM 5"),
	("CTRL+NUM ADD", "CTRL+NUM ADD"),
	("", ""),
	("  ", ""),
])
def test_normalize_shortcut(text, expected):
	"""Tests the text of a keyboard shortcut, written like in config.ini and in the tray menu."""
	assert keyboard_shortcuts.normalize_shortcut(text) == expected


@pytest.mark.parametrize("text, message", [
	("CTRL+ALT", "'ALT' is not a key"),
	("CTRL+", "'' is not a key"),
	("WIN+R", "'WIN' is not a modifier key"),
	("CTRL+ALT+;", "';' is not a key"),
	("CTRL+NUM +", "'NUM' is not a modifier key"),
	("R", "CTRL or ALT is required"),
	("SHIFT+R", "CTRL or ALT is required"),
	("SHIFT+NUM 5", "CTRL or ALT is required"),
	("HOME", "CTRL or ALT is required"),
])
def test_normalize_shortcut_errors(text, message):
	"""Tests the keyboard shortcuts that are unknown or not allowed: CTRL or ALT is required, except with F1 to F24."""
	with pytest.raises(ValueError, match=re.escape(message)):
		keyboard_shortcuts.normalize_shortcut(text)


def test_find_problem_of_keyboard_shortcuts():
	"""Tests the problems of the keyboard shortcuts of the Settings window: not allowed, or of several actions."""
	shortcuts = {action.name: parse_shortcut(action.default) for action in keyboard_shortcuts.ACTIONS}
	assert keyboard_shortcuts.find_problem(shortcuts) is None
	assert keyboard_shortcuts.find_problem(dict(shortcuts, smart_mode=None, copy_code=None)) is None
	assert keyboard_shortcuts.find_problem(dict(shortcuts, element_info=parse_shortcut("SHIFT+A"))) == (
		["element_info"], 'The keyboard shortcut of "Display / hide element information" is not allowed',
		"SHIFT+A: CTRL or ALT is required, except with the function keys F1 to F24.")
	assert keyboard_shortcuts.find_problem(dict(shortcuts, copy_code=parse_shortcut("CTRL+ALT+R"))) == (
		["record", "copy_code"], "Several actions have the same keyboard shortcut",
		'CTRL+ALT+R: "Start / stop recording", "Copy the code that finds the element".')


@pytest.mark.parametrize("text, value", [
	("CTRL+ALT+R", 0x52 | (0x02 | 0x04) << 8),
	("SHIFT+F9", 0x78 | 0x01 << 8),
	("CTRL+HOME", 0x24 | (0x02 | 0x08) << 8),  # an extended key: not the key 7 of the numeric keypad
	("ALT+NUM 7", 0x67 | 0x04 << 8),
	("ALT+NUM DIVIDE", 0x6F | (0x04 | 0x08) << 8),
	("", 0),
])
def test_keyboard_shortcut_of_a_hotkey_control(text, value):
	"""Tests the value of the hotkey control of Windows that displays a keyboard shortcut in the Settings window."""
	shortcut = parse_shortcut(text)
	assert keyboard_shortcuts.to_hotkey(shortcut) == value
	assert keyboard_shortcuts.from_hotkey(value) == shortcut


def test_keyboard_shortcuts_of_all_the_keys_in_a_hotkey_control():
	"""Tests that the keyboard shortcuts of all the keys are given back by a hotkey control."""
	for key in keyboard_shortcuts.KEYS:
		for modifiers in ([], ["CTRL"], ["ALT", "SHIFT"], ["CTRL", "ALT", "SHIFT"]):
			shortcut = keyboard_shortcuts.Shortcut(frozenset(modifiers), key)
			assert keyboard_shortcuts.from_hotkey(keyboard_shortcuts.to_hotkey(shortcut)) == shortcut
			assert parse_shortcut(str(shortcut)) == shortcut


def test_keyboard_shortcut_of_the_numeric_keypad_without_num_lock():
	"""Tests that a key of the numeric keypad pressed without NUM LOCK is not taken for a navigation key."""
	assert str(keyboard_shortcuts.from_hotkey(0x24 | 0x02 << 8)) == "CTRL+NUM 7"  # VK_HOME, not extended
	assert str(keyboard_shortcuts.from_hotkey(0x0C | 0x02 << 8)) == "CTRL+NUM 5"  # VK_CLEAR
	assert str(keyboard_shortcuts.from_hotkey(0x2E | 0x04 << 8)) == "ALT+NUM DECIMAL"  # VK_DELETE, not extended


def test_keys_that_cannot_be_used_in_a_hotkey_control():
	"""Tests that the keys whose names depend on the keyboard layout cannot be used, like ; or the Windows keys."""
	for virtual_key in (0xBA, 0xDE, 0x5B, 0x20):  # VK_OEM_1, VK_OEM_7, VK_LWIN, VK_SPACE
		with pytest.raises(ValueError, match="This key cannot be used"):
			keyboard_shortcuts.from_hotkey(virtual_key | 0x02 << 8)


################################################################################################
#                                Tests of the output folder                                    #
################################################################################################

@pytest.fixture
def default_output_folder(tmp_path, monkeypatch):
	"""The default output folder of the recorder is a temporary folder, and the clipboard is not used."""
	folder = tmp_path / "default"
	monkeypatch.setattr(recorder, "DEFAULT_OUTPUT_FOLDER", folder)
	monkeypatch.setattr(recorder.pyperclip, "copy", lambda text: None)
	return folder


def test_the_script_is_written_in_the_output_folder(tmp_path, default_output_folder):
	"""Tests that the recorded script is written in the output folder of the settings."""
	script_file = recorder._write_in_file([], output_folder=tmp_path / "scripts")
	assert script_file.parent == tmp_path / "scripts"
	assert script_file.name.startswith("recorded ") and script_file.suffix == ".py"
	assert "from pywinauto_recorder.player import *" in script_file.read_text(encoding="utf-8")
	assert recorder._write_in_file([]).parent == default_output_folder


def test_the_script_is_written_in_the_default_folder_when_the_output_folder_cannot_be_written(
		tmp_path, default_output_folder, capsys):
	"""Tests that the recorded script is not lost when its folder cannot be created (a disconnected drive...)."""
	not_a_folder = tmp_path / "file.txt"
	not_a_folder.write_text("a file, not a folder", encoding="utf-8")
	script_file = recorder._write_in_file([], output_folder=not_a_folder / "scripts")
	assert script_file.parent == default_output_folder
	assert script_file.is_file()
	assert "Cannot write in the output folder" in capsys.readouterr().out


################################################################################################
#                       Tests of the settings in pywinauto_recorder.py                         #
################################################################################################

def test_apply_settings(launcher, tmp_path):
	"""Tests that the settings of the Settings window are applied to the recorder."""
	window_filterings = []
	fake_recorder = types.SimpleNamespace(
		output_folder=None, relative_coordinate_mode=False, process_menu_click_mode=False,
		set_window_filtering=lambda *args: window_filterings.append(args))
	settings = Settings(
		str(tmp_path), relative_coordinates=True, menu_click=True, window_filtering_mode="admit_windows",
		admit_windows=["Notepad"], ignore_windows=["Google Chrome"])
	settings.keyboard_shortcuts["record"] = "F9"
	settings.colors["unique_element"] = (1, 2, 3)
	settings.transparencies["frames"] = 25
	launcher.apply_settings(fake_recorder, settings)
	assert window_filterings == [("admit_windows", ["Notepad"], ["Google Chrome"])]
	assert (fake_recorder.output_folder, fake_recorder.relative_coordinate_mode, fake_recorder.process_menu_click_mode) == (
		tmp_path, True, True)
	assert fake_recorder.keyboard_shortcuts == dict(DEFAULT_SHORTCUTS, record="F9")
	assert fake_recorder.colors == dict(recorder_colors.DEFAULT_COLORS, unique_element=(1, 2, 3))
	assert fake_recorder.transparencies == dict(frames=25, information=0)
	launcher.apply_settings(fake_recorder, Settings())
	assert (fake_recorder.output_folder, fake_recorder.relative_coordinate_mode, fake_recorder.process_menu_click_mode) == (
		DEFAULT_OUTPUT_FOLDER, False, False)


def test_open_settings_saves_and_applies_the_new_settings(launcher, monkeypatch, tmp_path):
	"""Tests "Settings..." of the tray menu: the window displays the saved settings, and its OK button saves and
	applies the new settings."""
	saved_settings = Settings(menu_click=True)
	new_settings = Settings(str(tmp_path), relative_coordinates=True)
	windows, saves = [], []
	monkeypatch.setattr(launcher, "load_settings", lambda: saved_settings)
	monkeypatch.setattr(launcher, "save_settings", lambda settings: saves.append(settings))
	monkeypatch.setattr(
		launcher, "open_settings_window",
		lambda settings, on_ok, icons_folder: windows.append((settings, on_ok, icons_folder)) or "window")
	fake_recorder = types.SimpleNamespace(
		output_folder=None, relative_coordinate_mode=False, process_menu_click_mode=False,
		set_window_filtering=lambda *args: None)
	assert launcher.open_settings(fake_recorder, "Icons") == "window"
	(settings, on_ok, icons_folder), = windows
	assert (settings, icons_folder) == (saved_settings, "Icons")
	on_ok(new_settings)
	assert saves == [new_settings]
	assert (fake_recorder.output_folder, fake_recorder.relative_coordinate_mode) == (tmp_path, True)


def test_menu_labels_with_the_keyboard_shortcuts(launcher):
	"""Tests the labels of the tray menu: an action without keyboard shortcut has its label only."""
	assert launcher.menu_label("Start recording", "CTRL+ALT+R", "\t\t") == "Start recording\t\tCTRL+ALT+R"
	assert launcher.menu_label("Start displaying element info", "F9") == "Start displaying element info\tF9"
	assert launcher.menu_label("Start Smart mode", "", "\t\t") == "Start Smart mode"


def test_tray_menu_label_of_the_backend(launcher, monkeypatch):
	"""Tests the label of the backend in the tray menu: "Switch backend to win32" with uia, and "... to uia" with win32."""
	fake_recorder = types.SimpleNamespace(
		mode="Info", smart_mode=False, next_backend_name="win32", keyboard_shortcuts=dict(DEFAULT_SHORTCUTS))
	monkeypatch.setattr(launcher, "recorder", fake_recorder, raising=False)
	for name in ("icon_record", "icon_stop", "icon_play", "icon_search", "icon_light_on", "icon_monitor", "action_replay",
	             "action_replay_file"):
		monkeypatch.setattr(launcher, name, name, raising=False)  # defined when pywinauto_recorder.py is run
	monkeypatch.setattr(launcher, "is_replaying", lambda recorder_: False)
	monkeypatch.setattr(launcher, "win32gui_struct", types.SimpleNamespace(PackMENUITEMINFO=lambda **item: (item, None)))
	inserted = []
	monkeypatch.setattr(launcher, "win32gui", types.SimpleNamespace(
		InsertMenuItem=lambda menu, position, by_position, item: inserted.append(item["text"]),
		InsertMenu=lambda *args: inserted.append("separator")))
	labels = ["r", "c", "i", "s", "b", "- - - - - -", "o", "f", "S", "- - - - - -", "h", "Quit"]
	menu_options = [[label, None, None, 1023 + i] for i, label in enumerate(labels)]
	tray = object.__new__(launcher.SysTrayIcon)
	tray.menu_actions_by_id = {option[3]: None for option in menu_options}
	tray.prep_menu_icon = lambda icon: icon
	tray.create_menu("menu", menu_options)
	assert menu_options[4][:2] == ["Switch backend to win32\t\tCTRL+ALT+W", "icon_monitor"]
	assert inserted[-5] == "Switch backend to win32\t\tCTRL+ALT+W"  # the items are inserted from the last one
	fake_recorder.next_backend_name = "uia"
	tray.create_menu("menu", menu_options)
	assert menu_options[4][:2] == ["Switch backend to uia\t\tCTRL+ALT+W", "icon_monitor"]


def test_splash_screen_displays_the_keyboard_shortcuts(launcher):
	"""Tests that the splash screen displays the keyboard shortcuts under the titles of their actions."""
	assert launcher.splash_screen_columns() == [
		(9, "Record / Stop", "Smart mode On / Off"), (10, "CTRL+ALT+R", "CTRL+ALT+S"),
		(12, "Search algorithm speed", "Display / Hide information"), (13, "", "CTRL+SHIFT+D"),
		(15, "Copy python code in clipboard", 'Click on "Quit" in'), (16, "CTRL+SHIFT+F", "tray menu to quit")]
	columns = launcher.splash_screen_columns(dict(DEFAULT_SHORTCUTS, record="F9", smart_mode=""))
	assert columns[1] == (10, "F9", "")


def test_icons_of_the_tray_menu_and_of_the_settings_window_are_in_the_icons_folder():
	"""
	Tests that the icons of the tray menu (in pywinauto_recorder.py) and of the Settings window are in the folder of the
	icons: a missing icon is not displayed.
	"""
	from pywinauto_recorder import settings_window
	launcher_path = pathlib.Path(__file__).resolve().parents[1] / "pywinauto_recorder.py"
	tray_icons = re.findall(r'Path\("([\w.-]+\.ico)"\)', launcher_path.read_text(encoding="utf-8"))
	assert "folder-with-contents.ico" in tray_icons  # "Open output folder"
	assert {"components.ico", "home.ico", "error.ico"} <= set(settings_window._ICON_NAMES)
	for name in tray_icons + list(settings_window._ICON_NAMES):
		assert (settings_window.ICONS_FOLDER / name).is_file(), name


def test_settings_window_templates():
	"""
	Tests the templates of the Settings window: the tab control is its last control, so that the pages are displayed
	above it, and the label of each hotkey control is just before it: it is its name for the accessibility tools.
	"""
	from pywinauto_recorder import settings_window
	window = settings_window.SettingsWindow(Settings())
	header, *controls = window._template()
	assert controls[-1][:3] == ["SysTabControl32", "", settings_window.IDC_TABS]
	header, *controls = window._shortcuts_template()
	hotkeys = [i for i, control in enumerate(controls) if control[0] == "msctls_hotkey32"]
	assert [controls[i - 1][1] for i in hotkeys] == [action.label for action in keyboard_shortcuts.ACTIONS]
	header, *controls = window._general_template()
	assert settings_window.IDC_FOLDER_EDIT in [control[2] for control in controls]


def test_the_general_page_has_the_generated_code_at_the_top_and_the_output_folder_at_the_bottom():
	"""
	Tests the template of the page "General": the section "Generated code" is above the section "Output folder", the TAB
	key reaches the check boxes before the edit box of the folder, and the controls are in the page.
	"""
	from pywinauto_recorder import settings_window
	window = settings_window.SettingsWindow(Settings())
	header, *controls = window._general_template()
	page_height = header[1][3]
	ids = [control[2] for control in controls]
	tops = {control[2]: control[3][1] for control in controls}
	assert tops[settings_window.IDC_CODE_TITLE] < tops[settings_window.IDC_SEPARATOR] < tops[
		settings_window.IDC_FOLDER_TITLE]
	assert tops[settings_window.IDC_CODE_ICON] < tops[settings_window.IDC_FOLDER_ICON]
	check_boxes = [ids.index(option.check_box_id) for option in settings_window._CODE_OPTIONS]
	assert max(check_boxes) < ids.index(settings_window.IDC_FOLDER_EDIT) < ids.index(settings_window.IDC_BROWSE)
	# The title of the folder is just before the edit box: it is its name for the accessibility tools
	assert ids.index(settings_window.IDC_FOLDER_TITLE) == ids.index(settings_window.IDC_FOLDER_EDIT) - 1
	assert all(control[3][1] + control[3][3] <= page_height for control in controls)


def test_the_tabs_have_no_icon_and_the_sections_have_their_icon():
	"""
	Tests the icons of the Settings window: the tabs have no icon, and the section "Keyboard shortcuts" has the icon
	keyboard-shortcut.ico. These icons must be in the folder of the icons.
	"""
	from pywinauto_recorder import settings_window
	assert not hasattr(settings_window, "_TAB_ICONS")
	assert dict(settings_window._SECTION_ICONS) == {
		settings_window.IDC_CODE_ICON: "components.ico", settings_window.IDC_FOLDER_ICON: "folder.ico",
		settings_window.IDC_SHORTCUTS_ICON: "keyboard-shortcut.ico", settings_window.IDC_COLORS_ICON: "monitor.ico",
		settings_window.IDC_FILTER_ICON: "filter-list.ico"}
	assert dict(settings_window._BUTTON_ICONS)[settings_window.IDC_FILTER_ADD] == "add.ico"
	assert dict(settings_window._BUTTON_ICONS)[settings_window.IDC_FILTER_REMOVE] == "remove.ico"
	assert {
		"keyboard-shortcut.ico", "monitor.ico", "filter-list.ico", "add.ico", "remove.ico", "settings.ico", "check.ico",
		"error.ico", "help.ico"} <= set(settings_window._ICON_NAMES)


def test_colors_page_template():
	"""
	Tests the template of the page "Colors": a button by color in the order of colors.COLORS, which displays its
	color only (a bitmap, without the code of the color), the label of each button and of each trackbar just before
	it, and the previews on the right of the controls of their group, in the page. The text of a button, not displayed,
	is the label of its color: its name for the accessibility tools.
	"""
	from pywinauto_recorder import settings_window as sw
	header, *controls = sw.SettingsWindow._colors_template()
	page_width, page_height = header[1][2:]
	ids = [control[2] for control in controls]
	rects = {control[2]: control[3] for control in controls}
	buttons = [row.button_id for row in sw._COLOR_ROWS]
	assert [control[1] for control in controls if control[2] in buttons] == [
		color.label for color in recorder_colors.COLORS]
	assert not any(control[1].startswith("#") for control in controls)
	for row in sw._COLOR_ROWS:
		assert ids.index(row.label_id) == ids.index(row.button_id) - 1
		assert controls[ids.index(row.label_id)][1] == row.color.label
		style = controls[ids.index(row.button_id)][4]
		if isinstance(style, int):  # win32con is replaced on the other systems
			assert style & 0x0080  # BS_BITMAP: the text of the button is not displayed
	for row in sw._TRANSPARENCY_ROWS:
		assert ids.index(row.label_id) == ids.index(row.trackbar_id) - 1
		assert controls[ids.index(row.trackbar_id)][0] == "msctls_trackbar32"
	for title_id, title, colors, transparency_row, preview_id in sw._COLOR_GROUPS:
		left, top, width, height = rects[preview_id]
		group_ids = [title_id, transparency_row.trackbar_id, transparency_row.value_id] + [
			row.button_id for row in sw._COLOR_ROWS if row.color in colors]
		assert all(rects[control_id][0] + rects[control_id][2] < left for control_id in group_ids)
		assert top == rects[title_id][1] and top + height == sum(rects[transparency_row.trackbar_id][1::2])
		style = controls[ids.index(preview_id)][4]
		if isinstance(style, int):  # win32con is replaced on the other systems
			assert style & 0x1F == sw._SS_OWNERDRAW
	assert all(rect[0] + rect[2] <= page_width - 6 and rect[1] + rect[3] <= page_height - 6 for rect in rects.values())


def test_window_filter_page_template():
	"""
	Tests the template of the page "Window filter": the radio buttons of the modes in a group, the field and the list
	just after their label (their name for the accessibility tools), the buttons Add and Remove on their right, in the
	order of the TAB key, and in the page.
	"""
	from pywinauto_recorder import settings_window as sw
	header, *controls = sw.SettingsWindow._window_filter_template()
	page_width, page_height = header[1][2:]
	ids = [control[2] for control in controls]
	classes = {control[2]: control[0] for control in controls}
	texts = {control[2]: control[1] for control in controls}
	rects = {control[2]: control[3] for control in controls}
	styles = {control[2]: control[4] for control in controls}
	assert ids == [
		sw.IDC_FILTER_ICON, sw.IDC_FILTER_TITLE, sw.IDC_FILTER_TEXT, sw.IDC_FILTER_IGNORE, sw.IDC_FILTER_ADMIT,
		sw.IDC_FILTER_INPUT_LABEL, sw.IDC_FILTER_INPUT, sw.IDC_FILTER_ADD, sw.IDC_FILTER_LIST_LABEL, sw.IDC_FILTER_LIST,
		sw.IDC_FILTER_REMOVE, sw.IDC_FILTER_HINT, sw.IDC_FILTER_DEFAULT]
	assert (texts[sw.IDC_FILTER_TITLE], texts[sw.IDC_FILTER_TEXT]) == (
		"Window filter", "Define the windows to be taken into account or not, to record and to replay.")
	assert (texts[sw.IDC_FILTER_IGNORE], texts[sw.IDC_FILTER_ADMIT]) == (
		"All the windows, except these ones", "Only these windows")
	assert (classes[sw.IDC_FILTER_INPUT], classes[sw.IDC_FILTER_LIST]) == (0x0085, 0x0083)  # combo box, list box
	assert (texts[sw.IDC_FILTER_ADD], texts[sw.IDC_FILTER_REMOVE]) == ("&Add", "&Remove")
	assert texts[sw.IDC_FILTER_LIST_LABEL] == sw._FILTER_LIST_LABELS["ignore_windows"]
	assert dict(sw._FILTER_MODES) == {sw.IDC_FILTER_IGNORE: "ignore_windows", sw.IDC_FILTER_ADMIT: "admit_windows"}
	for button_id, control_id in ((sw.IDC_FILTER_ADD, sw.IDC_FILTER_INPUT), (sw.IDC_FILTER_REMOVE, sw.IDC_FILTER_LIST)):
		assert rects[button_id][0] > rects[control_id][0] + rects[control_id][2]  # on the right
		assert abs(rects[button_id][1] - rects[control_id][1]) <= 1
	if isinstance(styles[sw.IDC_FILTER_IGNORE], int):  # win32con is replaced on the other systems
		group, tab_stop = 0x00020000, 0x00010000  # WS_GROUP, WS_TABSTOP
		assert styles[sw.IDC_FILTER_IGNORE] & (group | tab_stop) == group | tab_stop
		assert not styles[sw.IDC_FILTER_ADMIT] & (group | tab_stop)  # the arrow keys select the other mode
		assert styles[sw.IDC_FILTER_INPUT_LABEL] & group  # the end of the group of the radio buttons
		assert styles[sw.IDC_FILTER_INPUT] & 0x000F == 0x0002  # CBS_DROPDOWN: a text can be typed
		assert styles[sw.IDC_FILTER_LIST] & 0x0001  # LBS_NOTIFY
	list_rect = rects[sw.IDC_FILTER_LIST]
	assert list_rect[1] + list_rect[3] <= rects[sw.IDC_FILTER_HINT][1]
	assert all(rect[0] + rect[2] <= page_width - 4 and rect[1] + rect[3] <= page_height - 6 for rect in rects.values())


def test_titles_of_the_open_windows():
	"""
	Tests the titles of the open windows proposed in the tab "Window filter": the windows seen by the user, without
	the windows of Pywinauto Recorder and without duplicates, sorted.
	"""
	from pywinauto_recorder import settings_window as sw
	windows = [
		("Untitled - Notepad", True, False, 10), ("Program Manager", True, False, 11), ("", True, False, 12),
		("Hidden window", False, False, 13), ("Settings", True, True, 14),  # cloaked: an application of the Store
		(sw.TITLE, True, False, 42), ("untitled - Notepad ", True, False, 15), ("Untitled - Notepad", True, False, 16),
		("  ", True, False, 17)]
	assert sw._window_titles(windows, process_id=42) == ["Program Manager", "Untitled - Notepad", "untitled - Notepad"]


def _fill_colors(shapes):
	return [shape[2] for shape in shapes if shape[0] == "fill"]


@pytest.mark.parametrize("transparency", [0, 40, 100])
def test_frames_preview(transparency):
	"""
	Tests the preview of the frames: sample elements of a window with their frames, in the colors seen through their
	transparency, inside the preview.
	"""
	from pywinauto_recorder import settings_window as sw
	colors = dict(recorder_colors.DEFAULT_COLORS, unique_element=(1, 2, 3))
	shapes = sw._frames_preview(182, 170, colors, transparency, scale=1.0)
	assert shapes[:2] == [("fill", (0, 0, 182, 170), (160, 160, 160)), ("fill", (1, 1, 181, 169), (255, 255, 255))]
	assert all(0 <= left <= right <= 182 and 0 <= top <= bottom <= 170 for _, (left, top, right, bottom), *_ in shapes)
	frames = _fill_colors(shapes)[-20:]  # 5 frames of 4 sides: the button, the label, its value and 2 items
	assert frames == [recorder_colors.mix(color, under, transparency) for color, under in (
		((1, 2, 3), (225, 225, 225)), ((0, 0, 255), (240, 240, 240)), ((255, 200, 0), (255, 255, 255)),
		((255, 0, 0), (255, 255, 255)), ((255, 0, 0), (255, 255, 255))) for side in range(4)]
	assert [shape[3] for shape in shapes if shape[0] == "text"] == ["OK", "Name", "Value", "Item 1", "Item 2"]


def test_preview_at_150_percent():
	"""Tests that the elements of the previews are larger at 150 %, and stay in the previews."""
	from pywinauto_recorder import settings_window as sw
	colors = recorder_colors.DEFAULT_COLORS
	for preview, width, height in ((sw._frames_preview, 273, 255), (sw._information_preview, 273, 165)):
		shapes = preview(width, height, colors, 40, scale=1.5)
		assert all(0 <= left <= right <= width and 0 <= top <= bottom <= height for _, (left, top, right, bottom), *_ in
		           shapes)
	button = sw._frames_preview(273, 255, colors, 40, scale=1.5)[2][1]
	assert button == (12, 12, 108, 48)  # 8 + 64 and 8 + 24 pixels at 100 %


def test_information_preview():
	"""Tests the preview of the element information: an element and its group, with their outlines."""
	from pywinauto_recorder import settings_window as sw
	colors = dict(recorder_colors.DEFAULT_COLORS, element_outline=(1, 2, 3), parent_outline=(4, 5, 6))
	shapes = sw._information_preview(182, 110, colors, 50, scale=1.0)
	outlines = _fill_colors(shapes)[-8:]  # the group, then the element
	assert outlines == [recorder_colors.mix((4, 5, 6), (243, 243, 243), 50)] * 4 + [
		recorder_colors.mix((1, 2, 3), (255, 255, 255), 50)] * 4
	assert [shape[3] for shape in shapes if shape[0] == "text"] == ["Group", "Text"]
	bars = [shape[1] for shape in shapes if shape[0] == "fill"][-4:]
	assert bars[0][3] - bars[0][1] == 4  # the outline of the element is 4 pixels thick, like on the screen


def test_custom_colors_of_the_color_dialog():
	"""Tests that the custom colors of the 'Color' dialog box are the default colors at first, without duplicates."""
	from pywinauto_recorder import settings_window as sw
	custom_colors = list(sw._default_custom_colors())
	assert custom_colors[:5] == [0x00FF00, 0x00C8FF, 0xFF0000, 0x0000FF, 0xFF00FF]  # COLORREF: 0x00BBGGRR
	assert custom_colors[5:] == [0xFFFFFF] * 11


def test_color_button_displays_a_rectangle_of_its_color(monkeypatch):
	"""
	Tests that a button of the tab "Colors" displays a rectangle of its color, with a gray border, as large as the
	inside of the button without its margins, and not the code of the color: the text of the button, its name for the
	accessibility tools, does not change. The previous rectangle is deleted.
	"""
	from pywinauto_recorder import settings_window as sw
	bitmaps, images, brushes, deleted = [], [], [], []

	def get_client_rect(control, rect):
		rect._obj.right, rect._obj.bottom = 152, 39  # 58 x 14 dialog units at 150 %
		return True

	def create_compatible_bitmap(hdc, width, height):
		bitmaps.append((width, height))
		return 100 + len(bitmaps)

	functions = types.SimpleNamespace(
		GetDpiForWindow=lambda hwnd: 144, GetClientRect=get_client_rect, GetDC=lambda hwnd: "hdc",
		ReleaseDC=lambda hwnd, hdc: 1, CreateCompatibleDC=lambda hdc: "memory hdc",
		CreateCompatibleBitmap=create_compatible_bitmap, SelectObject=lambda hdc, gdi_object: "old bitmap",
		CreateSolidBrush=lambda color: ("brush", color), FillRect=lambda hdc, rect, brush: brushes.append(brush),
		FrameRect=lambda hdc, rect, brush: brushes.append(brush), GetSysColorBrush=lambda index: ("system", index),
		DeleteObject=deleted.append, DeleteDC=lambda hdc: True,
		SendMessageW=lambda hwnd, message, wparam, lparam: images.append((hwnd, message, wparam, lparam)))
	monkeypatch.setattr(sw, "_windows_functions", lambda: functions)
	window = sw.SettingsWindow(Settings())
	row = sw._COLOR_ROWS[0]
	for color in ((1, 2, 3), (255, 255, 255)):
		window._set_color(row, color, button=42)
	assert bitmaps == [(152 - 2 * 9, 39 - 2 * 8)] * 2  # margins of 6 and 5 pixels at 100 %
	border = ("system", sw._COLOR_GRAYTEXT)
	assert brushes == [("brush", 0x030201), border, ("brush", 0xFFFFFF), border]
	assert images == [(42, sw._BM_SETIMAGE, sw._IMAGE_BITMAP, 101), (42, sw._BM_SETIMAGE, sw._IMAGE_BITMAP, 102)]
	assert deleted == [("brush", 0x030201), ("brush", 0xFFFFFF), 101]
	assert (window._colors[row.color.name], window._swatches) == ((255, 255, 255), {row.button_id: 102})


@pytest.mark.parametrize("high_contrast", [False, True])
def test_code_sample_is_gray_when_its_option_is_not_checked(monkeypatch, high_contrast):
	"""
	Tests the colors of the code samples of the tab "General": the code of an option that is not checked is gray, like
	the code of the options that are not implemented yet, also with a high contrast theme, with the colors of the theme.
	"""
	from pywinauto_recorder import settings_window as sw
	menu_click, = [option for option in sw._CODE_OPTIONS if option.name == "menu_click"]
	system_colors = {sw._COLOR_GRAYTEXT: 0x6D6D6D, sw._COLOR_BTNTEXT: 0x000001, sw._COLOR_BTNFACE: 0xF0F0F0}
	drawn = {}

	def send_message(control, message, wparam, lparam):
		checked = message == sw._BM_GETCHECK and control == ("page", menu_click.check_box_id)
		return sw._BST_CHECKED if checked else 0

	functions = types.SimpleNamespace(
		GetDlgCtrlID=lambda control: control, GetDlgItem=lambda page, control_id: (page, control_id),
		SendMessageW=send_message, GetSysColor=system_colors.__getitem__,
		SetTextColor=lambda hdc, color: drawn.update(text=color),
		SetBkColor=lambda hdc, color: drawn.update(background=color), CreateSolidBrush=lambda color: ("brush", color))
	monkeypatch.setattr(sw, "_windows_functions", lambda: functions)
	window = sw.SettingsWindow(Settings())
	window._high_contrast = high_contrast
	colors = []
	for option in sw._CODE_OPTIONS:
		drawn.clear()
		brush = window._on_ctl_color_static("page", 0x0138, "hdc", option.code_id)  # WM_CTLCOLORSTATIC
		assert brush == ("brush", drawn["background"])
		colors.append((drawn["text"], drawn["background"]))
	if high_contrast:
		gray, normal = (0x6D6D6D, 0xF0F0F0), (0x000001, 0xF0F0F0)
	else:
		gray, normal = (0x6D6D6D, sw._rgb(236, 236, 236)), (sw._rgb(51, 51, 51), sw._rgb(230, 230, 230))
	assert [option.name for option in sw._CODE_OPTIONS] == [
		"relative_coordinates", "menu_click", "set_text", "set_combobox"]
	assert colors == [gray, normal, gray, gray]


def test_click_on_a_check_box_draws_its_code_sample_again(monkeypatch):
	"""
	Tests that a click on the check box of an option draws its code sample again: it is gray when the option is not
	checked.
	"""
	from pywinauto_recorder import settings_window as sw
	invalidated = []
	functions = types.SimpleNamespace(
		GetDlgItem=lambda dialog, control_id: (dialog, control_id) if dialog == "general page" else 0,
		InvalidateRect=lambda control, rect, erase: invalidated.append((control, rect, erase)))
	monkeypatch.setattr(sw, "_windows_functions", lambda: functions)
	monkeypatch.setattr(sw.win32con, "BN_CLICKED", 0, raising=False)
	window = sw.SettingsWindow(Settings())
	window.hwnd, window.pages = "window", ["general page", "shortcuts page", "colors page"]
	implemented = [option for option in sw._CODE_OPTIONS if option.implemented]
	for option in implemented:
		check_box = ("general page", option.check_box_id)
		assert window._on_command("general page", 0x0111, option.check_box_id, check_box)  # WM_COMMAND, BN_CLICKED
	assert invalidated == [(("general page", option.code_id), None, True) for option in implemented]


def test_message_filter_of_the_settings_window_ignores_the_other_windows(monkeypatch):
	"""Tests that the filter of the messages ignores the messages of the other windows, like an error message."""
	from pywinauto_recorder import settings_window
	functions = types.SimpleNamespace(IsChild=lambda parent, child: False, GetKeyState=lambda key: -128)
	monkeypatch.setattr(settings_window, "_windows_functions", lambda: functions)
	monkeypatch.setattr(settings_window, "_class_name", lambda hwnd: "Button")
	window = settings_window.SettingsWindow(Settings())
	window.hwnd = 10
	selected = []
	monkeypatch.setattr(window, "_select_next_page", selected.append)
	assert not window._filter_message(settings_window._MSG(hwnd=20, message=0x0100, wParam=0x09))  # another window
	assert window._filter_message(settings_window._MSG(hwnd=10, message=0x0100, wParam=0x09))
	assert not window._filter_message(settings_window._MSG(hwnd=10, message=0x0200, wParam=0))  # WM_MOUSEMOVE
	assert selected == [-1]  # SHIFT is pressed too: the previous tab


def test_open_folder_creates_the_folder(monkeypatch, tmp_path):
	"""Tests that the folder opened in the Explorer is created if needed."""
	from pywinauto_recorder import settings_window
	opened = []
	output_folder = tmp_path / "Pywinauto recorder"
	monkeypatch.setattr(settings_window.os, "startfile", opened.append, raising=False)
	settings_window.open_folder(output_folder)
	assert output_folder.is_dir()
	assert opened == [str(output_folder)]


def test_task_dialog_configuration_has_the_size_given_by_windows():
	"""Tests that the configuration of a task dialog has the size of TASKDIALOGCONFIG in CommCtrl.h (packed)."""
	from pywinauto_recorder import settings_window
	assert ctypes.sizeof(settings_window._TASKDIALOGCONFIG) == (160 if ctypes.sizeof(ctypes.c_void_p) == 8 else 96)


@pytest.mark.parametrize("icon", [1234, None])
def test_show_error_displays_a_task_dialog_with_the_icon_error_ico(monkeypatch, icon):
	"""
	Tests that an error is displayed in a task dialog of Windows, with the icon error.ico at the size given by the DPI,
	or with the error icon of Windows if error.ico cannot be loaded.
	"""
	from pywinauto_recorder import settings_window
	task_dialogs, loaded_icons, destroyed_icons = [], [], []

	def task_dialog_indirect(config, button, radio_button, verification_flag_checked):
		fields = config.contents
		task_dialogs.append((
			fields.cbSize, fields.hwndParent, fields.dwFlags, fields.dwCommonButtons, fields.hMainIcon,
			fields.pszWindowTitle, fields.pszMainInstruction, fields.pszContent))
		return 0  # S_OK

	def load_icon_file(path, size):
		loaded_icons.append((pathlib.Path(path), size))
		return icon

	functions = types.SimpleNamespace(TaskDialogIndirect=task_dialog_indirect, GetDpiForWindow=lambda hwnd: 144)
	monkeypatch.setattr(settings_window, "_windows_functions", lambda: functions)
	monkeypatch.setattr(settings_window, "_load_icon_file", load_icon_file)
	monkeypatch.setattr(settings_window.win32gui, "DestroyIcon", destroyed_icons.append)
	settings_window.show_error(42, "The settings cannot be saved", "The disk is full.", icons_folder="Icons")
	assert loaded_icons == [(pathlib.Path("Icons", "error.ico"), 48)]  # 32 pixels at 150 %
	flags = settings_window._TDF_ALLOW_DIALOG_CANCELLATION | settings_window._TDF_POSITION_RELATIVE_TO_WINDOW
	if icon:
		flags |= settings_window._TDF_USE_HICON_MAIN
	assert task_dialogs == [(
		ctypes.sizeof(settings_window._TASKDIALOGCONFIG), 42, flags, settings_window._TDCBF_OK_BUTTON,
		icon or settings_window._TD_ERROR_ICON, settings_window.TITLE, "The settings cannot be saved",
		"The disk is full.")]
	assert destroyed_icons == ([icon] if icon else [])  # the icon is destroyed once the error is closed


@pytest.mark.parametrize("task_dialog_result", [None, -2147024809])  # no task dialogs, E_INVALIDARG
def test_show_error_displays_a_message_box_without_task_dialog(monkeypatch, task_dialog_result):
	"""
	Tests that an error is displayed in a message box, with the error icon of Windows, without the task dialogs (version
	5 of the common controls) or if the task dialog cannot be displayed.
	"""
	from pywinauto_recorder import settings_window
	message_boxes = []
	functions = types.SimpleNamespace(
		MessageBoxW=lambda *args: message_boxes.append(args), GetDpiForWindow=lambda hwnd: 96)
	if task_dialog_result is not None:
		functions.TaskDialogIndirect = lambda *args: task_dialog_result
	monkeypatch.setattr(settings_window, "_windows_functions", lambda: functions)
	monkeypatch.setattr(settings_window, "_load_icon_file", lambda path, size: None)
	settings_window.show_error(None, "The folder cannot be chosen", "The folder dialog box is not available.")
	error_style = settings_window.win32con.MB_OK | settings_window.win32con.MB_ICONERROR
	assert message_boxes == [(
		None, "The folder cannot be chosen\n\nThe folder dialog box is not available.", settings_window.TITLE,
		error_style)]


def test_info_tooltip_does_not_display_the_windows_of_pywinauto_recorder(monkeypatch):
	"""
	Tests that the information tooltip, displayed by another process, does not display the elements of a window of
	Pywinauto Recorder, like its Settings window: the information of the previous element is erased once.
	"""
	from pywinauto_recorder import element_observer
	monkeypatch.setattr(element_observer, "GetCursorPos", lambda: (1, 2))
	monkeypatch.setattr(element_observer, "wrapper_old_info_tip", "the previous element")
	calls = []
	overlay = types.SimpleNamespace(
		clear_all=lambda: calls.append("clear_all"), refresh=lambda: calls.append("refresh"),
		add=lambda **kwargs: calls.append("add"))
	element_of_the_settings_window = types.SimpleNamespace(element_info=types.SimpleNamespace(process_id=42))
	desktop = types.SimpleNamespace(from_point=lambda x, y: element_of_the_settings_window)
	element_observer._display_info_tooltip(desktop, overlay, 1920, recorder_process_id=42)
	element_observer._display_info_tooltip(desktop, overlay, 1920, recorder_process_id=42)
	assert calls == ["clear_all", "refresh"]
	assert element_observer.wrapper_old_info_tip is None


class _FakeDisplay(list):
	"""Replaces the array shared with the process of the tooltip: a list with a lock."""

	def get_lock(self):
		return threading.RLock()


def test_info_tooltip_applies_the_display_of_the_settings(monkeypatch):
	"""
	Tests that the process of the tooltip applies the colors and the transparency changed in the Settings window, once
	by change, and draws the tooltip again.
	"""
	from pywinauto_recorder import element_observer
	transparencies = []
	monkeypatch.setattr(element_observer, "_set_overlay_transparency", lambda overlay, value: transparencies.append(value))
	monkeypatch.setattr(element_observer, "outline_colors", dict(element_observer.outline_colors))
	monkeypatch.setattr(element_observer, "wrapper_old_info_tip", "the element under the mouse cursor")
	display = _FakeDisplay([0] + element_observer._display_values(recorder_colors.DEFAULT_COLORS, 0))
	tooltip = types.SimpleNamespace(display=display)
	assert element_observer._apply_display(display, None, "overlay") == 0
	assert (transparencies, element_observer.wrapper_old_info_tip) == ([0], None)
	element_observer.ElementInfoTooltip.set_display(
		tooltip, dict(recorder_colors.DEFAULT_COLORS, element_outline=(1, 2, 3), parent_outline=(4, 5, 6)), 30)
	assert display == [1, 0x010203, 0x040506, 30]
	assert element_observer._apply_display(display, 0, "overlay") == 1
	assert element_observer.outline_colors == {"element_outline": (1, 2, 3), "parent_outline": (4, 5, 6)}
	assert element_observer._apply_display(display, 1, "overlay") == 1  # no change
	assert transparencies == [0, 30]
	assert element_observer._apply_display(None, 7, "overlay") == 7  # no shared array: the default display


def test_info_tooltip_draws_the_outlines_with_their_colors(monkeypatch):
	"""Tests that the outlines of the element and of its common parent have the colors of the settings."""
	from pywinauto_recorder import element_observer
	window = types.SimpleNamespace(path="W||Window", rect=_Rectangle((0, 0, 400, 300)), parent=lambda: None)
	button = types.SimpleNamespace(path="W||Window->A||Button", rect=_Rectangle((10, 10, 50, 30)), parent=lambda: window)
	edit = types.SimpleNamespace(path="W||Window->B||Edit", rect=_Rectangle((10, 40, 50, 60)), parent=lambda: window)
	for element in (window, button, edit):
		element.rectangle = lambda element=element: element.rect
		element.element_info = types.SimpleNamespace(process_id=7, handle=None)
	monkeypatch.setattr(element_observer, "get_wrapper_path", lambda element, recorded: element.path)
	monkeypatch.setattr(element_observer, "GetCursorPos", lambda: (1, 2))
	monkeypatch.setattr(element_observer, "wrapper_old_info_tip", None)
	monkeypatch.setattr(
		element_observer, "outline_colors", {"element_outline": (1, 2, 3), "parent_outline": (255, 255, 255)})
	outlines = []

	def add(**kwargs):
		if kwargs.get("geometry") is element_observer.oaam.Shape.rectangle and kwargs.get("brush") is None:
			outlines.append((kwargs["x"], kwargs["y"], kwargs["thickness"], kwargs["color"]))

	overlay = types.SimpleNamespace(clear_all=lambda: None, refresh=lambda: None, add=add)
	for element in (button, edit):
		backend = types.SimpleNamespace(
			from_point=lambda x, y, element=element: element, item_from_point=lambda wrapper, x, y: None,
			properties=lambda element_info: [])
		element_observer._display_info_tooltip(backend, overlay, 1920, recorder_process_id=42)
	# The button, then the edit box and its common parent with the button, the window: pure white is drawn as #FFFFFE
	assert outlines == [(10, 10, 4, (1, 2, 3)), (0, 0, 1, (255, 255, 254)), (10, 40, 4, (1, 2, 3))]


def test_info_tooltip_displays_the_item_and_the_class_of_a_window_of_win32(monkeypatch):
	"""
	Tests the tooltip of a tree view of win32: it outlines the item under the mouse cursor and writes its item path under
	the path of the element, with the class and the control id of the window. It is drawn again when the mouse cursor
	goes to another item of the same element, and only then.
	"""
	from pywinauto_recorder import element_observer
	tree_view = types.SimpleNamespace(
		path=_TREE_VIEW_PATH, rectangle=lambda: _Rectangle((120, 160, 880, 680)), parent=lambda: None,
		element_info=types.SimpleNamespace(process_id=7, handle=103, class_name="SysTreeView32", control_id=0))
	items = [_KEYBOARD]
	backend = types.SimpleNamespace(
		from_point=lambda x, y: tree_view, item_from_point=lambda wrapper, x, y: items[0],
		properties=backends.get_backend("win32").properties)
	monkeypatch.setattr(element_observer, "get_wrapper_path", lambda element, recorded: element.path)
	monkeypatch.setattr(element_observer, "GetCursorPos", lambda: (200, 208))
	monkeypatch.setattr(element_observer, "wrapper_old_info_tip", None)
	monkeypatch.setattr(element_observer, "item_old_info_tip", None)
	drawn = []
	overlay = types.SimpleNamespace(
		clear_all=drawn.clear, refresh=lambda: None, add=lambda **shape: drawn.append(shape))
	element_observer._display_info_tooltip(backend, overlay, 1920, recorder_process_id=42)
	outlines = [(shape["x"], shape["y"], shape["width"], shape["height"], shape["thickness"]) for shape in drawn
	            if shape.get("geometry") is element_observer.oaam.Shape.rectangle and shape.get("brush") is None]
	assert outlines == [(120, 160, 760, 520, 4), (150, 200, 120, 16, 2)]
	texts = [shape["text"] for shape in drawn if "text" in shape]
	assert texts[1] == _TREE_VIEW_PATH + "\nitem: *\\Claviers\\Clavier PS/2 standard"
	assert "class name: SysTreeView32\ncontrol id: 0\n" in texts[2]
	items[0] = backends.ItemAtPoint(r"*\Claviers", _Rectangle((140, 180, 200, 196)), False)
	element_observer._display_info_tooltip(backend, overlay, 1920, recorder_process_id=42)
	assert [shape["text"] for shape in drawn if "text" in shape][1] == "->||TreeView\nitem: *\\Claviers"
	drawn.clear()
	element_observer._display_info_tooltip(backend, overlay, 1920, recorder_process_id=42)
	assert drawn == []  # the same element and the same item: the tooltip is not drawn again


def test_info_tooltip_follows_the_backend_of_the_recorder(monkeypatch):
	"""
	Tests that the process of the tooltip finds the elements with the backend of the recorder: its index in
	backend_names() is shared with the process.
	"""
	from pywinauto_recorder import element_observer
	tooltip = types.SimpleNamespace(backend_index=types.SimpleNamespace(value=0))
	element_observer.ElementInfoTooltip.set_backend(tooltip, "win32")
	assert tooltip.backend_index.value == backends.backend_names().index("win32")
	displayed = []
	quit_event, info_mode = threading.Event(), threading.Event()
	info_mode.set()

	def display_info_tooltip(backend, overlay, screen_width, recorder_process_id):
		displayed.append(backend.name)
		quit_event.set()

	monkeypatch.setattr(element_observer, "_display_info_tooltip", display_info_tooltip)
	monkeypatch.setattr(element_observer, "GetSystemMetrics", lambda index: 1920)
	monkeypatch.setattr(element_observer, "sleep", lambda seconds: None)
	overlay = types.SimpleNamespace(clear_all=lambda: None, refresh=lambda: None, quit=lambda: None)
	monkeypatch.setattr(element_observer, "oaam", types.SimpleNamespace(Overlay=lambda transparency: overlay))
	element_observer.task(info_mode, quit_event, 42, None, tooltip.backend_index)
	assert displayed == ["win32"]


def test_open_output_folder(launcher, monkeypatch, tmp_path, capsys):
	"""Tests "Open output folder" of the tray menu: it opens the folder of the settings."""
	opened_folders = []
	monkeypatch.setattr(launcher, "open_folder", lambda folder: opened_folders.append(folder))
	launcher.open_output_folder(types.SimpleNamespace(output_folder=tmp_path))
	launcher.open_output_folder(types.SimpleNamespace(output_folder=None))
	assert opened_folders == [tmp_path, DEFAULT_OUTPUT_FOLDER]

	def open_folder(folder):
		raise OSError("The drive is disconnected.")

	monkeypatch.setattr(launcher, "open_folder", open_folder)
	launcher.open_output_folder(types.SimpleNamespace(output_folder=tmp_path))
	assert "Cannot open the output folder" in capsys.readouterr().out


################################################################################################
#                                Tests of the Settings window                                  #
################################################################################################

_windows_only = pytest.mark.skipif(sys.platform != "win32", reason="the Settings window is a window of Windows")


class _BITMAP(ctypes.Structure):
	"""The structure BITMAP of Windows: the size of a bitmap."""
	_fields_ = [
		("bmType", ctypes.c_long), ("bmWidth", ctypes.c_long), ("bmHeight", ctypes.c_long),
		("bmWidthBytes", ctypes.c_long), ("bmPlanes", ctypes.c_ushort), ("bmBitsPixel", ctypes.c_ushort),
		("bmBits", ctypes.c_void_p)]


class _DisplayedSettingsWindow:
	"""A Settings window displayed in its own thread, like with "Settings..." in the tray menu."""

	def __init__(self, settings, on_ok=None):
		from pywinauto_recorder import settings_window
		self.module = settings_window
		self.window = settings_window.SettingsWindow(settings, on_ok=on_ok)
		self.returned = "not returned"
		self.thread = threading.Thread(target=self._show, daemon=True)
		self.thread.start()
		deadline = time.time() + 20
		while not (self.window.hwnd and recorder.win32gui.IsWindowVisible(self.window.hwnd)):
			assert time.time() < deadline, "The Settings window is not displayed."
			time.sleep(0.05)

	def _show(self):
		self.returned = self.window.show()

	def item(self, control_id):
		"""Returns a control of the window or of one of the pages of its tabs."""
		control = self.window._item(control_id)
		assert control, "The control " + str(control_id) + " is not found."
		return control

	def check_box(self, name):
		option, = [option for option in self.module._CODE_OPTIONS if option.name == name]
		return self.item(option.check_box_id)

	def is_checked(self, name):
		return recorder.win32gui.SendMessage(self.check_box(name), self.module._BM_GETCHECK, 0, 0) == 1

	def check(self, name, checked):
		recorder.win32gui.SendMessage(self.check_box(name), self.module._BM_SETCHECK, 1 if checked else 0, 0)

	def toggle(self, name):
		"""Clicks on the check box of an option: its page receives the notification of the click."""
		self.check(name, not self.is_checked(name))
		self.click(recorder.win32gui.GetDlgCtrlID(self.check_box(name)))

	def code_colors(self, name):
		"""
		Returns the colors of the code sample of an option, given by its page to draw it (WM_CTLCOLORSTATIC): (text,
		background), like 0x00BBGGRR.
		"""
		option, = [option for option in self.module._CODE_OPTIONS if option.name == name]
		code = self.item(option.code_id)
		win, gdi32 = self.module._windows_functions(), ctypes.WinDLL("gdi32")
		for function in (gdi32.GetTextColor, gdi32.GetBkColor):
			function.restype, function.argtypes = ctypes.c_uint32, (ctypes.c_void_p,)
		hdc = win.CreateCompatibleDC(None)
		try:
			brush = recorder.win32gui.SendMessage(recorder.win32gui.GetParent(code), 0x0138, hdc, code)
			assert brush, "The code sample of " + name + " has no background."
			return gdi32.GetTextColor(hdc), gdi32.GetBkColor(hdc)
		finally:
			win.DeleteDC(hdc)

	def click(self, button_id, wait=True):
		"""Clicks on a button: the window, or the page of the button, receives the notification of the click."""
		send = recorder.win32gui.SendMessage if wait else recorder.win32gui.PostMessage
		button = self.item(button_id)
		send(recorder.win32gui.GetParent(button), 0x0111, button_id, button)  # WM_COMMAND, BN_CLICKED

	@property
	def tabs(self):
		return self.item(self.module.IDC_TABS)

	@property
	def selected_tab(self):
		return recorder.win32gui.SendMessage(self.tabs, self.module._TCM_GETCURSEL, 0, 0)

	def select_tab(self, index):
		"""Clicks on a tab: the window receives the notification of the change of tab (TCN_SELCHANGE)."""
		recorder.win32gui.SendMessage(self.tabs, self.module._TCM_SETCURSEL, index, 0)
		header = self.module._NMHDR(hwndFrom=self.tabs, idFrom=self.module.IDC_TABS, code=self.module._TCN_SELCHANGE)
		recorder.win32gui.SendMessage(self.window.hwnd, 0x004E, self.module.IDC_TABS, ctypes.addressof(header))

	def page_is_visible(self, index):
		return bool(recorder.win32gui.IsWindowVisible(self.window.pages[index]))

	def hotkey(self, name):
		row, = [row for row in self.module._SHORTCUT_ROWS if row.action.name == name]
		return self.item(row.hotkey_id)

	def shortcut(self, name):
		"""Returns the keyboard shortcut of an action displayed by its hotkey control, like 'CTRL+ALT+R'."""
		shortcut = keyboard_shortcuts.from_hotkey(
			recorder.win32gui.SendMessage(self.hotkey(name), self.module._HKM_GETHOTKEY, 0, 0))
		return str(shortcut) if shortcut else ""

	def type_shortcut(self, name, shortcut):
		"""Types a keyboard shortcut in the hotkey control of an action: a Shortcut, or None to remove it."""
		recorder.win32gui.SendMessage(
			self.hotkey(name), self.module._HKM_SETHOTKEY, keyboard_shortcuts.to_hotkey(shortcut), 0)

	def color_row(self, name):
		row, = [row for row in self.module._COLOR_ROWS if row.color.name == name]
		return row

	def swatch(self, name):
		"""
		Returns the rectangle displayed by the button of a color: the color of its center, (red, green, blue), and its
		size in pixels.
		"""
		win = self.module._windows_functions()
		button = self.item(self.color_row(name).button_id)
		bitmap = recorder.win32gui.SendMessage(button, 0x00F6, self.module._IMAGE_BITMAP, 0)  # BM_GETIMAGE
		assert bitmap, "The button of the color " + name + " displays no rectangle."
		size = _BITMAP()
		assert win.GetObjectW(bitmap, ctypes.sizeof(size), ctypes.byref(size))
		get_pixel = ctypes.WinDLL("gdi32").GetPixel
		get_pixel.restype, get_pixel.argtypes = ctypes.c_uint32, (ctypes.c_void_p, ctypes.c_int, ctypes.c_int)
		hdc = win.CreateCompatibleDC(None)
		try:
			deadline = time.time() + 5
			old_bitmap = win.SelectObject(hdc, bitmap)
			while not old_bitmap:  # the bitmap is in another device context while the button is drawn
				assert time.time() < deadline, "The rectangle of the color " + name + " cannot be read."
				time.sleep(0.01)
				old_bitmap = win.SelectObject(hdc, bitmap)
			pixel = get_pixel(hdc, size.bmWidth // 2, size.bmHeight // 2)
			win.SelectObject(hdc, old_bitmap)
		finally:
			win.DeleteDC(hdc)
		return (pixel & 0xFF, (pixel >> 8) & 0xFF, (pixel >> 16) & 0xFF), (size.bmWidth, size.bmHeight)

	def color(self, name):
		"""Returns the color displayed by its button: (red, green, blue)."""
		return self.swatch(name)[0]

	def transparency_row(self, name):
		row, = [row for row in self.module._TRANSPARENCY_ROWS if row.transparency.name == name]
		return row

	def transparency(self, name):
		"""Returns the position of the trackbar of a transparency, and the text of its value, like (40, '40 %')."""
		row = self.transparency_row(name)
		position = recorder.win32gui.SendMessage(self.item(row.trackbar_id), self.module._TBM_GETPOS, 0, 0)
		return position, recorder.win32gui.GetWindowText(self.item(row.value_id))

	def move_trackbar(self, name, position):
		"""Moves the trackbar of a transparency: its page receives the notification of the move (WM_HSCROLL)."""
		trackbar = self.item(self.transparency_row(name).trackbar_id)
		recorder.win32gui.SendMessage(trackbar, self.module._TBM_SETPOS, 1, position)
		recorder.win32gui.SendMessage(recorder.win32gui.GetParent(trackbar), 0x0114, 4, trackbar)  # TB_THUMBPOSITION

	def filter_mode(self):
		"""Returns the mode of the radio button checked in the tab "Window filter"."""
		modes = [
			mode for control_id, mode in self.module._FILTER_MODES
			if recorder.win32gui.SendMessage(self.item(control_id), self.module._BM_GETCHECK, 0, 0) == 1]
		assert len(modes) == 1, modes
		return modes[0]

	def choose_filter_mode(self, mode):
		"""Clicks on the radio button of a mode in the tab "Window filter"."""
		for control_id, radio_button_mode in self.module._FILTER_MODES:
			recorder.win32gui.SendMessage(
				self.item(control_id), self.module._BM_SETCHECK, 1 if radio_button_mode == mode else 0, 0)
		self.click({mode: control_id for control_id, mode in self.module._FILTER_MODES}[mode])

	def filter_texts(self):
		"""Returns the texts of the list of the tab "Window filter"."""
		win = self.module._windows_functions()
		list_box = self.item(self.module.IDC_FILTER_LIST)
		texts = []
		for index in range(win.SendMessageW(list_box, self.module._LB_GETCOUNT, 0, 0)):
			buffer = ctypes.create_unicode_buffer(win.SendMessageW(list_box, 0x018A, index, 0) + 1)  # LB_GETTEXTLEN
			win.SendMessageW(list_box, 0x0189, index, ctypes.addressof(buffer))  # LB_GETTEXT
			texts.append(buffer.value)
		return texts

	def selected_filter_text(self):
		"""Returns the index of the text selected in the list of the tab "Window filter", -1 if none."""
		return self.module._windows_functions().SendMessageW(
			self.item(self.module.IDC_FILTER_LIST), self.module._LB_GETCURSEL, 0, 0)

	def filter_field(self):
		"""Returns the edit box of the field of the tab "Window filter": a combo box."""
		edit = recorder.win32gui.FindWindowEx(self.item(self.module.IDC_FILTER_INPUT), 0, "Edit", None)
		assert edit, "The field of the tab 'Window filter' has no edit box."
		return edit

	def is_enabled(self, control_id):
		return bool(recorder.win32gui.IsWindowEnabled(self.item(control_id)))

	@staticmethod
	def post_keys(hwnd, text="", key=None):
		"""Types a text in a control, then presses a key: the messages are processed like the keys of the keyboard."""
		for character in text:
			recorder.win32gui.PostMessage(hwnd, 0x0102, ord(character), 1)  # WM_CHAR
		if key is not None:
			recorder.win32gui.PostMessage(hwnd, 0x0100, key, 1)  # WM_KEYDOWN
			recorder.win32gui.PostMessage(hwnd, 0x0101, key, 0xC0000001)  # WM_KEYUP

	@property
	def folder(self):
		return recorder.win32gui.GetWindowText(self.item(self.module.IDC_FOLDER_EDIT))

	@folder.setter
	def folder(self, text):
		recorder.win32gui.SetWindowText(self.item(self.module.IDC_FOLDER_EDIT), text)

	def close(self, button_id):
		"""Presses the OK or the Cancel button, and returns what SettingsWindow.show returns."""
		self.click(button_id)
		self.thread.join(20)
		assert not self.thread.is_alive(), "The Settings window is not closed."
		return self.returned


@_windows_only
def test_settings_window_displays_the_settings(tmp_path):
	"""Tests that the Settings window displays the settings, and that the options not implemented yet are disabled."""
	window = _DisplayedSettingsWindow(Settings(str(tmp_path), relative_coordinates=False, menu_click=True))
	try:
		assert window.folder == str(tmp_path)
		assert (window.is_checked("relative_coordinates"), window.is_checked("menu_click")) == (False, True)
		for name in ("set_text", "set_combobox"):
			assert not recorder.win32gui.IsWindowEnabled(window.check_box(name))
		assert recorder.win32gui.GetWindowText(window.window.hwnd) == window.module.TITLE
	finally:
		assert window.close(2) is None  # IDCANCEL


@_windows_only
def test_settings_window_grays_the_code_of_the_options_that_are_not_checked(tmp_path):
	"""
	Tests that the code sample of an option is gray when the option is not checked, like the code of the options that
	are not implemented yet, and that it changes with a click on the check box of the option.
	"""
	window = _DisplayedSettingsWindow(Settings(str(tmp_path), relative_coordinates=False, menu_click=True))
	try:
		module = window.module
		gray = (module._windows_functions().GetSysColor(module._COLOR_GRAYTEXT), module._rgb(236, 236, 236))
		normal = (module._rgb(51, 51, 51), module._rgb(230, 230, 230))
		names = [option.name for option in module._CODE_OPTIONS]
		assert [window.code_colors(name) for name in names] == [gray, normal, gray, gray]
		for name in ("relative_coordinates", "menu_click"):
			window.toggle(name)
		assert [window.code_colors(name) for name in names] == [normal, gray, gray, gray]
	finally:
		assert window.close(2) is None  # IDCANCEL


@_windows_only
def test_settings_window_ok_gives_the_new_settings(tmp_path):
	"""Tests that the OK button gives the new settings to on_ok, and creates the output folder."""
	given_settings = []
	window = _DisplayedSettingsWindow(Settings(menu_click=True), on_ok=given_settings.append)
	assert window.folder == str(DEFAULT_OUTPUT_FOLDER)  # the default folder is displayed
	window.check("relative_coordinates", True)
	window.check("menu_click", False)
	window.folder = str(tmp_path / "new folder")
	new_settings = window.close(1)  # IDOK
	assert new_settings == Settings(str(tmp_path / "new folder"), relative_coordinates=True, menu_click=False)
	assert given_settings == [new_settings]
	assert (tmp_path / "new folder").is_dir()


@_windows_only
def test_settings_window_cancel_does_not_give_the_settings(tmp_path):
	"""Tests that the Cancel button closes the window without giving the settings."""
	given_settings = []
	window = _DisplayedSettingsWindow(Settings(), on_ok=given_settings.append)
	window.check("menu_click", True)
	assert window.close(2) is None  # IDCANCEL
	assert given_settings == []


@_windows_only
def test_settings_window_default_button(tmp_path):
	"""Tests that the Default button displays the default output folder."""
	window = _DisplayedSettingsWindow(Settings(str(tmp_path)))
	window.click(window.module.IDC_DEFAULT)
	assert window.folder == str(DEFAULT_OUTPUT_FOLDER)
	assert window.close(2) is None


def _error_messages(window):
	"""Returns the error messages displayed by the Settings window: the other dialog boxes of its thread."""
	thread_id = recorder.win32process.GetWindowThreadProcessId(window.window.hwnd)[0]
	messages = []

	def add_error_message(hwnd, extra):
		# A dialog box is visible once its controls are created
		if hwnd != window.window.hwnd and recorder.win32gui.GetClassName(hwnd) == "#32770" and \
				recorder.win32gui.IsWindowVisible(hwnd):
			messages.append(hwnd)
		return True

	recorder.win32gui.EnumThreadWindows(thread_id, add_error_message, None)
	return messages


@_windows_only
def test_settings_window_stays_open_when_the_settings_cannot_be_saved(monkeypatch, tmp_path):
	"""
	Tests that an error of on_ok is displayed in a task dialog of Windows, with the icon error.ico, and that the window
	stays open.
	"""
	from pywinauto_recorder import settings_window
	win = settings_window._windows_functions()
	assert hasattr(win, "TaskDialogIndirect"), "The version 6 of the common controls is not loaded."
	task_dialog_indirect = win.TaskDialogIndirect
	task_dialogs, results = [], []

	def displayed_task_dialog(config, *args):
		fields = config.contents
		error_icon = bool(fields.dwFlags & settings_window._TDF_USE_HICON_MAIN and fields.hMainIcon)
		task_dialogs.append((fields.pszWindowTitle, fields.pszMainInstruction, fields.pszContent, error_icon))
		results.append(task_dialog_indirect(config, *args))
		return results[-1]

	monkeypatch.setattr(win, "TaskDialogIndirect", displayed_task_dialog)

	def on_ok(settings):
		raise OSError("The disk is full.")

	window = _DisplayedSettingsWindow(Settings(str(tmp_path)), on_ok=on_ok)
	window.click(1, wait=False)  # IDOK: the error is displayed in the thread of the window
	deadline = time.time() + 20
	while not _error_messages(window):
		assert time.time() < deadline, "The error is not displayed."
		time.sleep(0.05)
	assert task_dialogs == [(settings_window.TITLE, "The settings cannot be saved", "The disk is full.", True)]
	task_dialog, = _error_messages(window)
	recorder.win32gui.PostMessage(task_dialog, 0x0466, 1, 0)  # TDM_CLICK_BUTTON: the OK button (IDOK) is pressed
	deadline = time.time() + 20
	while _error_messages(window) or not results:
		assert time.time() < deadline, "The error is not closed."
		time.sleep(0.05)
	assert results == [0]  # S_OK: the task dialog has been displayed
	assert window.thread.is_alive()
	assert window.close(2) is None


@_windows_only
def test_settings_window_has_the_tabs_general_and_keyboard_shortcuts(tmp_path):
	"""Tests the tabs of the Settings window: a click on a tab displays its page."""
	window = _DisplayedSettingsWindow(Settings(str(tmp_path)))
	try:
		module = window.module
		assert recorder.win32gui.SendMessage(window.tabs, module._TCM_GETITEMCOUNT, 0, 0) == 4
		titles = []
		for index in range(4):
			buffer = ctypes.create_unicode_buffer(64)
			item = module._TCITEMW(mask=module._TCIF_TEXT, pszText=ctypes.cast(buffer, ctypes.c_wchar_p), cchTextMax=64)
			recorder.win32gui.SendMessage(window.tabs, 0x133C, index, ctypes.addressof(item))  # TCM_GETITEMW
			titles.append(buffer.value)
		assert titles == ["General", "Keyboard shortcuts", "Colors", "Window filter"]
		assert recorder.win32gui.SendMessage(window.tabs, 0x1302, 0, 0) == 0  # TCM_GETIMAGELIST: no icon in the tabs
		for icon_id in (
				module.IDC_CODE_ICON, module.IDC_FOLDER_ICON, module.IDC_SHORTCUTS_ICON, module.IDC_COLORS_ICON,
				module.IDC_FILTER_ICON):
			assert recorder.win32gui.SendMessage(window.item(icon_id), 0x0171, 0, 0), icon_id  # STM_GETICON
		item_rect = module._RECT()
		recorder.win32gui.SendMessage(window.tabs, 0x130A, 0, ctypes.addressof(item_rect))  # TCM_GETITEMRECT
		tabs_left, tabs_top = recorder.win32gui.ClientToScreen(window.tabs, (0, 0))
		for page in window.window.pages:  # the pages are below the tabs: a click on a tab selects it
			assert recorder.win32gui.GetWindowRect(page)[1] >= tabs_top + item_rect.bottom
		def visible_pages():
			return [index for index in range(3) if window.page_is_visible(index)]

		assert (window.selected_tab, visible_pages()) == (0, [0])
		window.select_tab(1)
		assert (window.selected_tab, visible_pages()) == (1, [1])
		window.select_tab(2)
		assert (window.selected_tab, visible_pages()) == (2, [2])
		window.select_tab(0)
		assert visible_pages() == [0]
	finally:
		assert window.close(2) is None


@_windows_only
def test_settings_window_displays_the_keyboard_shortcuts(tmp_path):
	"""Tests that the Settings window displays the keyboard shortcuts, and that its Default button restores them."""
	settings = Settings(str(tmp_path))
	settings.keyboard_shortcuts.update(record="F9", smart_mode="", copy_code="CTRL+NUM 5")
	window = _DisplayedSettingsWindow(settings)
	assert [window.shortcut(action.name) for action in keyboard_shortcuts.ACTIONS] == [
		"F9", "", "CTRL+SHIFT+D", "CTRL+NUM 5", "CTRL+ALT+W"]
	window.click(window.module.IDC_SHORTCUTS_DEFAULT)
	assert [window.shortcut(action.name) for action in keyboard_shortcuts.ACTIONS] == [
		"CTRL+ALT+R", "CTRL+ALT+S", "CTRL+SHIFT+D", "CTRL+SHIFT+F", "CTRL+ALT+W"]
	assert window.close(1).keyboard_shortcuts == DEFAULT_SHORTCUTS  # IDOK


@_windows_only
def test_settings_window_ok_gives_the_new_keyboard_shortcuts(tmp_path):
	"""Tests that the OK button gives the keyboard shortcuts typed in the hotkey controls, even an empty one."""
	given_settings = []
	window = _DisplayedSettingsWindow(Settings(str(tmp_path)), on_ok=given_settings.append)
	window.select_tab(1)
	window.type_shortcut("record", parse_shortcut("CTRL+ALT+PAGE UP"))
	window.type_shortcut("smart_mode", None)
	window.type_shortcut("copy_code", parse_shortcut("SHIFT+F2"))
	new_settings = window.close(1)  # IDOK
	assert new_settings.keyboard_shortcuts == dict(
		record="CTRL+ALT+PAGE UP", smart_mode="", element_info="CTRL+SHIFT+D", copy_code="SHIFT+F2",
		backend="CTRL+ALT+W")
	assert given_settings == [new_settings]


@_windows_only
@pytest.mark.parametrize("action, shortcut, instruction", [
	("smart_mode", "CTRL+ALT+R", "Several actions have the same keyboard shortcut"),
	("element_info", "SHIFT+A", 'The keyboard shortcut of "Display / hide element information" is not allowed'),
	("record", 0xBA | 0x06 << 8, 'The keyboard shortcut of "Start / stop recording" cannot be used'),  # CTRL+ALT+;
])
def test_settings_window_refuses_the_wrong_keyboard_shortcuts(monkeypatch, tmp_path, action, shortcut, instruction):
	"""
	Tests that a keyboard shortcut of several actions, without CTRL or ALT, or with a key whose name depends on the
	keyboard layout, is refused: the error is displayed, and the tab "Keyboard shortcuts" is selected.
	"""
	from pywinauto_recorder import settings_window
	errors = []
	monkeypatch.setattr(settings_window, "show_error", lambda owner, instruction, details, *args: errors.append(
		(owner, instruction)))
	given_settings = []
	window = _DisplayedSettingsWindow(Settings(str(tmp_path)), on_ok=given_settings.append)
	if isinstance(shortcut, int):
		recorder.win32gui.SendMessage(window.hotkey(action), window.module._HKM_SETHOTKEY, shortcut, 0)
	else:
		key, modifiers = shortcut.split("+")[-1], shortcut.split("+")[:-1]
		window.type_shortcut(action, keyboard_shortcuts.Shortcut(frozenset(modifiers), key))
	window.click(1)  # IDOK
	assert errors == [(window.window.hwnd, instruction)]
	assert window.thread.is_alive() and given_settings == []
	assert (window.selected_tab, window.page_is_visible(1)) == (1, True)
	assert window.close(2) is None


@_windows_only
def test_settings_window_displays_the_colors(tmp_path):
	"""
	Tests that the tab "Colors" displays the colors and the transparencies of the settings, and that its Default button
	gives back the default ones. Each button displays a rectangle of its color, as large as the inside of the button,
	without the code of the color: its text, not displayed, is the label of its color.
	"""
	settings = Settings(str(tmp_path))
	settings.colors.update(unique_element=(1, 2, 3), parent_outline=(255, 255, 255))
	settings.transparencies.update(frames=25)
	window = _DisplayedSettingsWindow(settings)
	window.select_tab(2)
	assert [window.color(color.name) for color in recorder_colors.COLORS] == [
		(1, 2, 3), (255, 200, 0), (0, 0, 255), (255, 0, 0), (0, 0, 255), (255, 255, 255)]
	assert (window.transparency("frames"), window.transparency("information")) == ((25, "25 %"), (0, "0 %"))
	module = window.module
	for row in module._COLOR_ROWS:
		button = window.item(row.button_id)
		left, top, right, bottom = recorder.win32gui.GetClientRect(button)
		margin_x, margin_y = (module._scaled(margin, module._window_dpi(button)) for margin in module._SWATCH_MARGINS)
		assert window.swatch(row.color.name)[1] == (right - left - 2 * margin_x, bottom - top - 2 * margin_y)
		assert recorder.win32gui.GetWindowText(button) == row.color.label
		assert recorder.win32gui.GetWindowLong(button, -16) & 0x0080  # GWL_STYLE, BS_BITMAP: the text is not displayed
	window.click(module.IDC_COLORS_DEFAULT)
	assert [window.color(color.name) for color in recorder_colors.COLORS] == [
		color.default for color in recorder_colors.COLORS]
	assert (window.transparency("frames"), window.transparency("information")) == ((40, "40 %"), (0, "0 %"))
	new_settings = window.close(1)  # IDOK
	assert (new_settings.colors, new_settings.transparencies) == (
		recorder_colors.DEFAULT_COLORS, recorder_colors.DEFAULT_TRANSPARENCIES)


@_windows_only
def test_settings_window_ok_gives_the_new_colors(monkeypatch, tmp_path):
	"""
	Tests that a color chosen in the 'Color' dialog box of Windows, and a transparency changed with its trackbar, are
	given by the OK button. A cancelled 'Color' dialog box does not change the color.
	"""
	from pywinauto_recorder import settings_window
	chosen = []

	def choose_color(owner, color):
		chosen.append((owner, color))
		return (10, 20, 30) if len(chosen) == 1 else None  # the second 'Color' dialog box is cancelled

	monkeypatch.setattr(settings_window, "choose_color", choose_color)
	given_settings = []
	window = _DisplayedSettingsWindow(Settings(str(tmp_path)), on_ok=given_settings.append)
	window.select_tab(2)
	for name in ("same_path_elements", "same_path_elements"):
		window.click(window.color_row(name).button_id)
	assert chosen == [(window.window.hwnd, (255, 0, 0)), (window.window.hwnd, (10, 20, 30))]
	assert window.color("same_path_elements") == (10, 20, 30)
	window.move_trackbar("information", 70)
	assert window.transparency("information") == (70, "70 %")
	new_settings = window.close(1)  # IDOK
	assert new_settings.colors == dict(recorder_colors.DEFAULT_COLORS, same_path_elements=(10, 20, 30))
	assert new_settings.transparencies == dict(frames=40, information=70)
	assert given_settings == [new_settings]


@_windows_only
def test_settings_window_help_of_the_tabs(monkeypatch, tmp_path):
	"""
	Tests that the Help button opens the section of the documentation of the selected tab, like "Colors" when the tab
	"Colors" is selected.
	"""
	from pywinauto_recorder import settings_window
	opened_urls = []
	monkeypatch.setattr(settings_window.webbrowser, "open", opened_urls.append)
	window = _DisplayedSettingsWindow(Settings(str(tmp_path)))
	try:
		for tab in (0, 1, 2, 3):
			window.select_tab(tab)
			window.click(settings_window.IDC_HELP)
	finally:
		assert window.close(2) is None
	assert opened_urls == [
		settings_window.HELP_URL, settings_window.HELP_URL_KEYBOARD_SHORTCUTS, settings_window.HELP_URL_COLORS,
		settings_window.HELP_URL_WINDOW_FILTER]
	assert settings_window.HELP_URL_COLORS.endswith("pywinauto_recorder_exe.html#colors")
	assert settings_window.HELP_URL_WINDOW_FILTER.endswith("pywinauto_recorder_exe.html#window-filter")


def _wait_until(condition, timeout=10):
	"""Waits until a condition is true: the messages posted to a window are processed by its thread."""
	deadline = time.time() + timeout
	while not condition():
		assert time.time() < deadline, "The condition is still false."
		time.sleep(0.05)


@_windows_only
def test_settings_window_displays_the_window_filtering(tmp_path):
	"""
	Tests that the tab "Window filter" displays the mode and the list of the mode, that the list of each mode is kept
	when the other mode is chosen, and that Default gives back all the windows, with empty lists.
	"""
	settings = Settings(
		str(tmp_path), window_filtering_mode="admit_windows", admit_windows=["Notepad"],
		ignore_windows=["Google Chrome", "Program Manager"])
	window = _DisplayedSettingsWindow(settings)
	module = window.module
	try:
		window.select_tab(3)
		assert window.page_is_visible(3)
		list_label = window.item(module.IDC_FILTER_LIST_LABEL)
		assert (window.filter_mode(), window.filter_texts()) == ("admit_windows", ["Notepad"])
		assert recorder.win32gui.GetWindowText(list_label) == "Windows taken into account:"
		# Nothing is typed in the field and no text is selected in the list
		assert not window.is_enabled(module.IDC_FILTER_ADD) and not window.is_enabled(module.IDC_FILTER_REMOVE)
		window.choose_filter_mode("ignore_windows")
		assert (window.filter_mode(), window.filter_texts()) == ("ignore_windows", ["Google Chrome", "Program Manager"])
		assert recorder.win32gui.GetWindowText(list_label) == "Windows not taken into account:"
		window.choose_filter_mode("admit_windows")
		assert window.filter_texts() == ["Notepad"]
		window.click(module.IDC_FILTER_DEFAULT)
		assert (window.filter_mode(), window.filter_texts()) == ("ignore_windows", [])
		window.choose_filter_mode("admit_windows")
		assert window.filter_texts() == []
		window.choose_filter_mode("ignore_windows")
	except BaseException:
		window.close(2)
		raise
	new_settings = window.close(1)  # IDOK
	assert (new_settings.window_filtering_mode, new_settings.admit_windows, new_settings.ignore_windows) == (
		"ignore_windows", [], [])


@_windows_only
def test_settings_window_adds_the_typed_texts_and_removes_them(tmp_path):
	"""
	Tests the list of the tab "Window filter": a text typed in the field is added by ENTER, which does not press the OK
	button, or by the button Add, without duplicates; DELETE and the button Remove remove the selected text. The OK
	button gives the lists.
	"""
	window = _DisplayedSettingsWindow(Settings(str(tmp_path), ignore_windows=["Google Chrome"]))
	module = window.module
	try:
		window.select_tab(3)
		field, combo_box = window.filter_field(), window.item(module.IDC_FILTER_INPUT)
		window.post_keys(field, "  Notepad ")
		_wait_until(lambda: recorder.win32gui.GetWindowText(combo_box) == "  Notepad ")
		assert window.is_enabled(module.IDC_FILTER_ADD)
		window.post_keys(field, key=0x0D)  # VK_RETURN
		_wait_until(lambda: window.filter_texts() == ["Google Chrome", "Notepad"])
		assert window.thread.is_alive()  # ENTER did not press the OK button
		assert recorder.win32gui.GetWindowText(combo_box) == "" and not window.is_enabled(module.IDC_FILTER_ADD)
		assert window.selected_filter_text() == 1 and window.is_enabled(module.IDC_FILTER_REMOVE)
		for text in ("Google Chrome", "Paint"):  # a text of the list is not added again
			recorder.win32gui.SetWindowText(combo_box, text)
			window.click(module.IDC_FILTER_ADD)
		assert window.filter_texts() == ["Google Chrome", "Notepad", "Paint"]
		window.post_keys(window.item(module.IDC_FILTER_LIST), key=0x2E)  # VK_DELETE removes Paint
		_wait_until(lambda: window.filter_texts() == ["Google Chrome", "Notepad"])
		assert window.selected_filter_text() == 1  # the next text, or the last one
		window.click(module.IDC_FILTER_REMOVE)
		assert window.filter_texts() == ["Google Chrome"] and window.selected_filter_text() == 0
		window.choose_filter_mode("admit_windows")
		recorder.win32gui.SetWindowText(combo_box, "Calculator")
		window.click(module.IDC_FILTER_ADD)
		assert window.filter_texts() == ["Calculator"]
	except BaseException:
		window.close(2)
		raise
	new_settings = window.close(1)  # IDOK
	assert (new_settings.window_filtering_mode, new_settings.admit_windows, new_settings.ignore_windows) == (
		"admit_windows", ["Calculator"], ["Google Chrome"])


@_windows_only
def test_settings_window_refuses_only_these_windows_with_an_empty_list(monkeypatch, tmp_path):
	"""
	Tests that "Only these windows" with an empty list is refused, because no element could be found: the error is
	displayed, and the tab "Window filter" is selected.
	"""
	from pywinauto_recorder import settings_window
	errors = []
	monkeypatch.setattr(settings_window, "show_error", lambda owner, instruction, details, *args: errors.append(
		(owner, instruction)))
	given_settings = []
	window = _DisplayedSettingsWindow(
		Settings(str(tmp_path), window_filtering_mode="admit_windows", admit_windows=["Notepad"]),
		on_ok=given_settings.append)
	try:
		window.select_tab(3)
		window.click(settings_window.IDC_FILTER_DEFAULT)
		window.choose_filter_mode("admit_windows")
		window.select_tab(0)
		window.click(1)  # IDOK
		assert errors == [(window.window.hwnd, "No window is taken into account")]
		assert window.thread.is_alive() and given_settings == []
		assert (window.selected_tab, window.page_is_visible(3)) == (3, True)
	finally:
		assert window.close(2) is None


@_windows_only
def test_settings_window_proposes_the_open_windows(tmp_path):
	"""
	Tests that the list of the field of the tab "Window filter" has the titles of the open windows, without the windows
	of Pywinauto Recorder, and that a title chosen in it is added to the list.
	"""
	import subprocess
	title = "Window of the test of the window filter " + str(os.getpid())
	code = (
		"import tkinter; root = tkinter.Tk(); root.title(%r); root.after(60000, root.destroy); root.mainloop()" % title)
	process = subprocess.Popen([sys.executable, "-c", code])
	try:
		_wait_for_window(None, title)
		window = _DisplayedSettingsWindow(Settings(str(tmp_path)))
		module = window.module
		win = module._windows_functions()
		try:
			window.select_tab(3)
			combo_box = window.item(module.IDC_FILTER_INPUT)
			recorder.win32gui.SendMessage(combo_box, 0x014F, 1, 0)  # CB_SHOWDROPDOWN: the list is filled
			recorder.win32gui.SendMessage(combo_box, 0x014F, 0, 0)
			titles = []
			for index in range(win.SendMessageW(combo_box, 0x0146, 0, 0)):  # CB_GETCOUNT
				length = win.SendMessageW(combo_box, module._CB_GETLBTEXTLEN, index, 0)
				buffer = ctypes.create_unicode_buffer(length + 1)
				win.SendMessageW(combo_box, module._CB_GETLBTEXT, index, ctypes.addressof(buffer))
				titles.append(buffer.value)
			assert title in titles and module.TITLE not in titles
			assert titles == sorted(titles, key=lambda text: (text.casefold(), text))
			# The title is chosen in the list of the field
			recorder.win32gui.SendMessage(combo_box, 0x014E, titles.index(title), 0)  # CB_SETCURSEL
			recorder.win32gui.SendMessage(
				recorder.win32gui.GetParent(combo_box), 0x0111, module.IDC_FILTER_INPUT | (module._CBN_SELCHANGE << 16),
				combo_box)
			assert window.is_enabled(module.IDC_FILTER_ADD)
			window.click(module.IDC_FILTER_ADD)
			assert window.filter_texts() == [title]
		finally:
			assert window.close(2) is None
	finally:
		process.kill()
		process.wait(10)


@_windows_only
def test_choose_color_returns_the_color_of_the_color_dialog_box():
	"""
	Tests the 'Color' dialog box of Windows: it is displayed with the color given, its OK button gives the color typed in
	its fields of red, green and blue, and its Cancel button gives None.
	"""
	from pywinauto_recorder import settings_window
	win32gui = recorder.win32gui
	results = []

	def color_dialog(thread_id):
		deadline = time.time() + 20
		while time.time() < deadline:
			found = []
			win32gui.EnumThreadWindows(
				thread_id, lambda hwnd, extra: found.append(hwnd) if win32gui.GetClassName(hwnd) == "#32770" else None,
				None)
			if found and win32gui.IsWindowVisible(found[0]):
				return found[0]
			time.sleep(0.1)
		raise AssertionError("The 'Color' dialog box is not displayed.")

	for color, typed in (((255, 200, 0), (12, 34, 56)), ((1, 2, 3), None)):
		thread = threading.Thread(target=lambda color=color: results.append(settings_window.choose_color(None, color)))
		thread.start()
		dialog = color_dialog(thread.native_id)
		fields = [win32gui.GetDlgItem(dialog, control_id) for control_id in (706, 707, 708)]  # COLOR_RED, GREEN, BLUE
		assert [int(win32gui.GetWindowText(field)) for field in fields] == list(color)
		if typed:
			for field, value in zip(fields, typed):
				win32gui.SendMessage(field, 0x000C, 0, str(value))  # WM_SETTEXT
			win32gui.PostMessage(dialog, 0x0111, 1, 0)  # IDOK
		else:
			win32gui.PostMessage(dialog, 0x0111, 2, 0)  # IDCANCEL
		thread.join(20)
		assert not thread.is_alive(), "The 'Color' dialog box is not closed."
	assert results == [(12, 34, 56), None]


@_windows_only
def test_ctrl_tab_selects_the_next_tab(monkeypatch, tmp_path):
	"""Tests that CTRL+TAB and CTRL+PAGE DOWN select the next tab, and CTRL+SHIFT+TAB the previous one."""
	from pywinauto_recorder import settings_window
	pressed = {0x11}  # VK_CONTROL
	monkeypatch.setattr(
		settings_window._windows_functions(), "GetKeyState", lambda key: -128 if key in pressed else 0)
	window = _DisplayedSettingsWindow(Settings(str(tmp_path)))
	try:
		def key_down(hwnd, key):
			return window.window._filter_message(settings_window._MSG(hwnd=hwnd, message=0x0100, wParam=key))

		ok_button = window.item(1)
		assert key_down(ok_button, 0x09) and window.selected_tab == 1  # CTRL+TAB
		assert key_down(window.hotkey("record"), 0x09) and window.selected_tab == 2  # also in a hotkey control
		assert key_down(ok_button, 0x22) and window.selected_tab == 3  # CTRL+PAGE DOWN
		assert key_down(ok_button, 0x22) and window.selected_tab == 0  # after the last tab
		assert not key_down(window.hotkey("record"), 0x22)  # CTRL+PAGE DOWN can be typed in a hotkey control
		pressed.add(0x10)  # VK_SHIFT
		assert key_down(ok_button, 0x09) and window.selected_tab == 3  # CTRL+SHIFT+TAB, before the first tab
		assert [window.page_is_visible(index) for index in range(4)] == [False, False, False, True]
		pressed.clear()
		assert not key_down(ok_button, 0x09)  # TAB alone moves the focus
		alt_r = settings_window._MSG(hwnd=window.hotkey("record"), message=0x0106, wParam=ord("r"))  # WM_SYSCHAR
		assert window.window._filter_message(alt_r)  # ALT+R in a hotkey control is not the mnemonic of a button
		assert not window.window._filter_message(settings_window._MSG(hwnd=ok_button, message=0x0106, wParam=ord("h")))
	finally:
		assert window.close(2) is None


def test_uninitialize_com_processes_the_messages_before(monkeypatch):
	"""
	Tests that COM is uninitialized after the messages of the thread are processed during a delay: the tasks of the shell
	that display the folder of a dialog box closed at once call this thread. Before, they ended with errors.
	"""
	from pywinauto_recorder import settings_window
	calls = []
	monkeypatch.setattr(settings_window, "win32gui", types.SimpleNamespace(
		PumpWaitingMessages=lambda: calls.append("messages")))
	monkeypatch.setitem(sys.modules, "comtypes", types.SimpleNamespace(CoUninitialize=lambda: calls.append("end")))
	start = time.monotonic()
	settings_window.uninitialize_com(delay=0.2)
	assert time.monotonic() - start >= 0.2
	assert calls[-1] == "end" and calls.count("messages") >= 2 and calls.count("end") == 1
	calls.clear()
	settings_window.uninitialize_com(delay=0)
	assert calls == ["end"]
	assert settings_window.SHELL_TASKS_DELAY == 0.5


def _wait_for_window(class_name, title, timeout=20):
	"""Returns the handle of a window displayed within the timeout: its class and its title."""
	deadline = time.time() + timeout
	while time.time() < deadline:
		hwnd = recorder.win32gui.FindWindow(class_name, title)
		if hwnd and recorder.win32gui.IsWindowVisible(hwnd):
			return hwnd
		time.sleep(0.1)
	raise AssertionError("The window '" + title + "' is not displayed.")


@_windows_only
def test_choose_file_returns_the_file_chosen_in_the_open_dialog_box(tmp_path):
	"""
	Tests the 'Open' dialog box of "Start replaying a file": it has the title and the OK button given, and returns the
	chosen file, or None when it is cancelled. COM is initialized in its thread, in a single-threaded apartment.
	"""
	from pywinauto_recorder import settings_window
	script = tmp_path / "recorded.py"
	script.write_text("print('replayed')", encoding="utf-8")
	results = []

	def choose():
		com_initialized = settings_window.initialize_com()
		try:
			results.append(settings_window.choose_file(
				initial_folder=tmp_path, title="Python file to replay", ok_label="Replay"))
		finally:
			if com_initialized:
				# The dialog box is closed just after it is displayed: the tasks of the shell end before COM
				settings_window.uninitialize_com()

	win32gui = recorder.win32gui

	def descendants(hwnd, class_name, control_id=None):
		found = []
		win32gui.EnumChildWindows(hwnd, lambda child, extra: found.append(child) or True, None)
		return [child for child in found if win32gui.GetClassName(child) == class_name and (
			control_id is None or win32gui.GetDlgCtrlID(child) == control_id)]

	for chosen_file in (str(script), None):
		thread = threading.Thread(target=choose, daemon=True)
		thread.start()
		dialog = _wait_for_window("#32770", "Python file to replay")
		ok_button, = descendants(dialog, "Button", 1)  # IDOK
		assert win32gui.GetWindowText(ok_button).replace("&", "") == "Replay"
		if chosen_file:
			file_name, = descendants(dialog, "ComboBoxEx32", 0x047C)  # the combo box "File name:"
			edit = descendants(file_name, "Edit")[0]
			win32gui.SendMessage(edit, 0x00B1, 0, -1)  # EM_SETSEL: all the text
			win32gui.SendMessage(edit, 0x00C2, 1, chosen_file)  # EM_REPLACESEL: like typed with the keyboard
			win32gui.PostMessage(dialog, 0x0111, 1, ok_button)  # WM_COMMAND: the OK button is clicked
		else:
			win32gui.PostMessage(dialog, 0x0111, 2, 0)  # WM_COMMAND: IDCANCEL
		thread.join(20)
		assert not thread.is_alive(), "The 'Open' dialog box is not closed."
	assert results == [str(script), None]


@_windows_only
def test_open_settings_window_displays_one_window(tmp_path):
	"""Tests that "Settings..." brings the Settings window to the foreground when it is already displayed."""
	from pywinauto_recorder import settings_window
	window = settings_window.open_settings_window(Settings())
	try:
		deadline = time.time() + 20
		while not window.hwnd:
			assert time.time() < deadline, "The Settings window is not displayed."
			time.sleep(0.05)
		assert settings_window.open_settings_window(Settings()) is window
	finally:
		settings_window.close_settings_window()
		window.thread.join(20)
	assert not window.is_open()
