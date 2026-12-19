# -*- coding: utf-8 -*-

import re
import traceback
import types
from enum import Enum
import configparser
# from thefuzz import fuzz
from .backends import DEFAULT_BACKEND, get_backend, backend_of, backend_names
from .ocr_wrapper import find_all_ocr, OCRWrapper
from .window_filtering import DEFAULT_MODE, check_mode, check_window_texts, format_window_texts, is_taken_into_account


__all__ = ['path_separator', 'type_separator', 'backend_separator', 'Strategy', 'is_int', 'is_absolute_path',
           'get_wrapper_path', 'get_entry_list', 'get_entry', 'match_entry_list', 'get_sorted_region',
           'split_backend_prefix', 'add_backend_prefix', 'find_elements', 'read_config_file', 'set_window_filtering',
           'get_native_window_handle', 'set_native_window_handle']

native_window_handle = None


def get_native_window_handle():
	return native_window_handle


def set_native_window_handle(handle):
	global native_window_handle
	native_window_handle = handle




class CoreSettings:
	"""The settings of the search of the elements: the window filtering (see window_filtering)."""

	def __init__(self, mode=DEFAULT_MODE, admit_windows=(), ignore_windows=()):
		self.window_filtering = types.SimpleNamespace(
			mode=mode, admit_windows=list(admit_windows), ignore_windows=list(ignore_windows))


path_separator = "->"
type_separator = "||"
backend_separator = "::"
"""
The separator of the prefix of the paths searched with another backend than the default one: the name of the backend
and this separator begin the path, like "win32::Device Manager||MMCMainFrame->*->||TreeView". The paths of the default
backend (uia) have no prefix. The prefix is written by the Player for the argument backend= of UIPath and of its
functions: the full path of an element, and the caches indexed by it, then give its backend.
"""


def split_backend_prefix(path):
	"""
	Returns the backend of a path, given by its prefix, and the path without its prefix.

	:param path: The path, which begins with the name of a backend and backend_separator, like "win32::", or not
	:return: (the name of the backend, the path without the prefix), with DEFAULT_BACKEND for a path without prefix
	"""
	if path:
		for name in backend_names():
			if name != DEFAULT_BACKEND and path.startswith(name + backend_separator):
				return name, path[len(name) + len(backend_separator):]
	return DEFAULT_BACKEND, path


def add_backend_prefix(path, backend_name):
	"""
	Returns a path with the prefix of a backend: the name of the backend and backend_separator, except for the default
	backend, whose paths have no prefix.

	:param path: The path, with no prefix or with the prefix of the same backend
	:param backend_name: The name of the backend, or None to keep the backend of the path (its prefix, or the default
		backend)
	:return: The path with the prefix of the backend
	:raises ValueError: if the backend does not exist, or if the path has the prefix of another backend
	"""
	if backend_name is None:
		return path
	get_backend(backend_name)  # raises ValueError if the backend does not exist
	path_backend, _ = split_backend_prefix(path)
	if path_backend != DEFAULT_BACKEND:
		if path_backend != backend_name:
			raise ValueError(
				"The path '" + path + "' of the backend '" + path_backend + "' is used with the backend '" +
				backend_name + "'.")
		return path
	if backend_name == DEFAULT_BACKEND:
		return path
	return backend_name + backend_separator + path


# > The `Strategy` class is an enumeration of the different strategies that can be used to solve the problem
class Strategy(Enum):
	unique_path = 1
	array_1D = 2
	array_2D = 3


def get_element_entry(element_info, backend, recorded=False):
	"""
	Returns the entry of an element in the paths: its name and its type, as its backend gives them (see backends).

	:param element_info: The element_info of the element
	:param backend: The backend of the element (see backends.get_backend and backends.backend_of)
	:param recorded: True for the entry written by the Recorder: a name that is a content that changes, like the text of
		an edit box of win32, is replaced by a regular expression that matches any name (see
		backends.Backend.recorded_entry_name)
	:return: The entry, like "OK||Button"
	"""
	name = backend.recorded_entry_name(element_info) if recorded else backend.entry_name(element_info)
	return name + type_separator + backend.entry_type(element_info)


def get_wrapper_path(wrapper, wrapper_top_level_parent=None, recorded=False):
	"""
	Returns the full path of an element, from its window, with the prefix of its backend (see add_backend_prefix): the
	Player finds the element again with this path.

	:param wrapper: The wrapper of the element
	:param recorded: True for the path written by the Recorder (see get_element_entry): it may match other elements,
		which the Recorder distinguishes with their positions, #[y,x]
	:return: The path, or '' if it cannot be read (the element has vanished, for example)
	"""
	try:
		backend = backend_of(wrapper)
		path = ''
		wrapper_top_level_parent = wrapper.top_level_parent()
		while wrapper != wrapper_top_level_parent:
			path = path_separator + get_element_entry(wrapper.element_info, backend, recorded) + path
			wrapper = wrapper.parent()
		return add_backend_prefix(get_element_entry(wrapper.element_info, backend, recorded) + path, backend.name)
	except Exception as e:
		traceback.print_exc()
		print(e)
		return ''


def get_entry_list(path):
	"""
	It splits the path into a list of entries
	It only handles one #[y,x] at the end. It does not handle the #[y,x] in the middle.
	
	:param path: the path to the element
	:return: A list of the entries.
	"""
	i = path.rfind("#[")
	if i != -1:
		i = path.rfind(path_separator, 0, i)
	else:
		i = path.rfind(path_separator)
	if i == -1:
		return [path]
	last_entry = path[i + len(path_separator)::]
	start_entry = path[:i]
	return start_entry.split(path_separator) + [last_entry]


def is_int(s):
	"""
	"If the string can be converted to an integer, return True, otherwise return False."

	The try statement is used to catch exceptions. In this case, if the string can be converted to an integer, the int()
	function will return the integer. If the string cannot be converted to an integer, the int() function will raise a
	ValueError exception

	:param s: the string to check
	:return: True or False
	"""
	try:
		int(s)
		return True
	except ValueError:
		return False


def is_absolute_path(entry):
	return entry[-16:] == '~Absolute_UIPath'


def get_entry(entry):
	"""
	It takes a string of the form "name"#["y",x]%(dx,dy)~Absolute_UIPath and returns a tuple of the form (name, type, [y,x], (dx,dy))
	
	:param entry: the string that is the entry in the listbox
	:return: The name of the entry, the type of the entry, the size of the entry, and the dx and dy of the entry.
	"""
	if is_absolute_path(entry):
		entry = entry[:-16]
	if entry[0:7] == "RegEx: ":
		entry = entry[7:]
	i = entry.find(type_separator)
	if i == -1:
		return entry, None, None, None
	while i < len(entry) and entry[i] == type_separator[0]:
		i = i + 1
	i = i - len(type_separator)
	str_name = entry[0:i]
	
	entry2 = entry[i + len(type_separator):]
	i = entry2.rfind("""%(""")
	
	if i != -1:
		str_dx_dy = entry2[i + 2:]
		entry3 = entry2[0:i]
	else:
		str_dx_dy = None
		entry3 = entry2
	
	i = entry3.rfind("""#[""")
	if i != -1:
		str_array = entry3[i + 2:-1]
		str_type = entry3[0:i]
	else:
		str_array = None
		str_type = entry3
	
	if str_type == '':
		str_type = None
	if str_array:
		words = str_array.split(',')
		y = words[0]
		if is_int(y):
			y = int(y)
		x = int(words[1])
		y_x = [y, x]
	else:
		y_x = None
	if str_dx_dy:
		words = str_dx_dy.split(',')
		dx_dy = (float(words[0]), float(words[1].split(')')[0]))
	else:
		dx_dy = None
	return str_name, str_type, y_x, dx_dy


def is_regex_entry(entry):
	"""
	It returns True if the first seven characters of the string entry are "RegEx: " and False otherwise
	
	:param entry: The entry to check
	:return: A boolean value.
	"""
	return entry[0:7] == "RegEx: "


def match_entry(entry, template):
	"""
	It returns true if the entry matches the template, and false otherwise
	
	:param entry: the entry to be matched
	:param template: the template to match against
	:return: A boolean value.
	"""
	# print("match_entry: entry: " + entry + " template: " + template)
	template_name, template_type, _, _ = get_entry(template)
	entry_name, entry_type, _, _ = get_entry(entry)
	if is_regex_entry(template):
		return re.match(template_name, entry_name) and (template_type == entry_type or not template_type)
	else:
		return template_name == entry_name and (template_type == entry_type or not template_type)


def match_entry_list(l1, l2):
	"""
	It takes an entry list and a template list, and returns True if the entry list matches the template list

	A '*' entry of the template list matches any number of entries, zero included. The entries of the element are
	always compared with the entries of the template in this order: before, they were compared in the reverse order
	after a '*', so an entry of the template without control type, like "*->One", matched no element.

	:param l1: the entry list of an element
	:param l2: the template list (already completed with UIPath)
	:return: True if the entry list matches the template list.
	"""
	if not l2:
		return not l1
	if l2[0] == '*':
		return match_entry_list(l1, l2[1:]) or (bool(l1) and match_entry_list(l1[1:], l2))
	if not l1:
		return False
	return bool(match_entry(l1[0], l2[0])) and match_entry_list(l1[1:], l2[1:])


def is_filter_criteria_ok(child, min_height=8, max_height=200, min_width=8, max_width=800):
	"""
	"Return True if the child is visible and its height and width are within the specified ranges."
	
	The function is_filter_criteria_ok() takes four arguments:
	
	child: the child to check
	min_height: the minimum height of the child
	max_height: the maximum height of the child
	min_width: the minimum width of the child
	max_width: the maximum width of the child
	The function returns True if the child is visible and its height and width are within the specified ranges. Otherwise,
	it returns False
	
	:param child: the child element to check
	:param min_height: The minimum height of the element, defaults to 8 (optional)
	:param max_height: The maximum height of the element, defaults to 200 (optional)
	:param min_width: The minimum width of the element, defaults to 8 (optional)
	:param max_width: The maximum width of the element, defaults to 800 (optional)
	:return: A list of all the visible elements that meet the filter criteria.
	"""
	if child.is_visible():
		r = child.rectangle()
		h = r.height()
		w = r.width()
		if (min_height <= h <= max_height) and (min_width <= w <= max_width):
			return True
	return False


def all_height_equal(iterator):
	"""
	It returns True if all the elements in the iterator have the same height, and False otherwise
	
	:param iterator: an iterable object
	:return: A boolean value.
	"""
	iterator = iter(iterator)
	try:
		first = next(iterator)
		first_height = first.rectangle().height()
	except StopIteration:
		return True
	for x in iterator:
		if first_height != x.rectangle().height():
			return False
	return True


def get_sorted_region(elements, min_height=8, max_height=9999, min_width=8, max_width=9999, line_tolerance=20):
	"""
	It takes a list of elements, filters them based on the given criteria, sorts them by top and left, and then returns a
	list of lists of elements, where each list is a row of elements
	
	:param elements: the list of elements to be sorted
	:param min_height: The minimum height of the elements to be considered, defaults to 8 (optional)
	:param max_height: The maximum height of the elements in the region, defaults to 9999 (optional)
	:param min_width: The minimum width of the elements to be considered, defaults to 8 (optional)
	:param max_width: The maximum width of the elements in the region, defaults to 9999 (optional)
	:param line_tolerance: This is the maximum distance between two elements in the same row, defaults to 20 (optional)
	:return: The number of rows, the number of columns, and the sorted elements.
	"""
	filtered_elements = list(filter(
		lambda e: is_filter_criteria_ok(e, min_height, max_height, min_width, max_width), elements))
	filtered_elements.sort(key=lambda widget: (widget.rectangle().top, widget.rectangle().left))
	arrays = [[]]
	
	if filtered_elements and all_height_equal(filtered_elements):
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


def find_window_candidates(root_entry, handle=None):
	"""
	It returns a list of windows that match the given root entry
	
	:param root_entry: The first entry of a path, with the prefix of its backend (see add_backend_prefix)
	:param handle: The handle of the window, or None: when it is given, the window of this handle is returned
	:return: A list of window candidates.
	"""
	backend_name, root_entry = split_backend_prefix(root_entry)
	title, control_type, _, _ = get_entry(root_entry)
	if root_entry == "*":
		title = None
		control_type = None
	backend = get_backend(backend_name)
	if is_regex_entry(root_entry):
		window_candidates = backend.find_windows(title_re=title, entry_type=control_type, handle=handle)
	else:
		window_candidates = backend.find_windows(title=title, entry_type=control_type, handle=handle)
	return window_candidates


def filter_window_candidates(window_candidates):
	"""
	It filters out windows that are not in the list of admitted windows, or that are in the list of ignored windows
	
	:param window_candidates: a list of Window objects
	:return: A list of window candidates that have been filtered.
	"""
	window_filtering = core_settings.window_filtering  # the same settings for all the windows
	return [
		window for window in window_candidates if is_taken_into_account(
			window.element_info.name, window_filtering.mode, window_filtering.admit_windows,
			window_filtering.ignore_windows)]


def find_ocr_elements(ocr_text, window, entry_list):
	return []
	'''
	entry_list = entry_list[:-1]
	title, control_type, _, _ = get_entry(entry_list[-1])
	while entry_list[-1] == '*':
		entry_list = entry_list[:-1]
		title, control_type, _, _ = get_entry(entry_list[-1])
	descendants = window.descendants(title=title, control_type=control_type)
	candidates = list(filter(lambda e: match_entry_list(get_entry_list(get_wrapper_path(e, window)), entry_list), descendants))
	ocr_candidates = []
	if not candidates:
		candidates = [window]
	for wrapper in candidates:
		results = find_all_ocr(wrapper)
		for r in results:
			if fuzz.partial_ratio(ocr_text, r[1]) > 90:
				ocr_candidates.append(OCRWrapper(r))
	perfect_candidate = [ocr_candidate for ocr_candidate in ocr_candidates if ocr_candidate.result[1] == ocr_text]
	if len(perfect_candidate) == 1:
		return perfect_candidate
	return ocr_candidates
	'''


last_parent_element_info, last_parent_element_info_path = None, None
"""The parent of the last element whose path was computed by get_element_info_path, and its path."""

last_top_level_parent = None
"""
The element from which last_parent_element_info_path begins: the path of the parent is used only for the paths computed
from the same element.
"""

last_parent_backend = None
"""The backend of last_parent_element_info: the path of the parent is used only for the paths of the same backend."""


def get_element_info_path(element_info, element_info_top_level_parent=None, backend=None):
	"""
	Returns the path of an element_info object, from its top level parent to the element.

	The path of the parent of the last element is kept: the path of the next element that has the same parent is
	computed without reading the names and the control types of their ancestors again, when the backend allows it (see
	backends.Backend.keeps_parent_path).

	:param element_info: The element_info object
	:param element_info_top_level_parent: The element_info of the top level parent of the element, if it is known
	:param backend: The backend of the element, or None for the default backend (see backends.get_backend)
	:return: The path of the element from its top level parent.
	"""
	global last_parent_element_info, last_parent_element_info_path, last_top_level_parent, last_parent_backend
	if backend is None:
		backend = get_backend()
	first_parent, element_entry = None, ''
	try:
		path = ''
		if element_info_top_level_parent is None:
			element_info_top_level_parent = backend.wrap(element_info).top_level_parent()
		while element_info != element_info_top_level_parent:
			path = path_separator + get_element_entry(element_info, backend) + path
			element_info = element_info.parent
			if first_parent is None:
				first_parent, element_entry = element_info, path
				if last_parent_element_info and (
						last_parent_backend is not backend or not backend.keeps_parent_path(last_parent_element_info)):
					last_parent_element_info, last_parent_element_info_path = None, None
				if element_info == last_parent_element_info and (
						last_top_level_parent is element_info_top_level_parent
						or last_top_level_parent == element_info_top_level_parent):
					return last_parent_element_info_path + path
		element_path = get_element_entry(element_info, backend) + path
		if first_parent is not None:
			# The path of the parent is kept only when it is complete, and it is the path without the entry of the
			# element. Before, the parent was kept even when an exception stopped the computation of its path, or when
			# the element was the top level parent itself: the path of another element was then used for it.
			last_parent_element_info = first_parent
			last_parent_element_info_path = element_path[:-len(element_entry)]
			last_top_level_parent = element_info_top_level_parent
			last_parent_backend = backend
		return element_path
	except Exception:
		return ''


def filter_with_match_entry_list(window, descendants, entry_list, backend=None):
	result = []
	ds = {}
	for d in descendants:
		wp = get_element_info_path(d, window, backend)
		if wp not in ds:
			ds[wp] = []
		ds[wp].append(d)
	for k in ds.keys():
		if match_entry_list(get_entry_list(k), entry_list):
			result += ds[k]
	return result


def find_elements(full_element_path=None, window_handle=None):
	"""
	It returns the elements (list of wrappers of the backend, see backends) that match the full_element_path

	:param full_element_path: full path of the element(s) to find, with the prefix of its backend (see
		add_backend_prefix): the elements are searched with this backend
	:param window_handle: The handle of the window where the elements are searched. If it is None, they are searched in
		the window set by set_native_window_handle (the window of the application given to focus_on_application), or in
		all the windows if it is None too.
	:return: The elements found
	"""
	backend_name, full_element_path = split_backend_prefix(full_element_path)
	entry_list = get_entry_list(full_element_path)
	if window_handle is None:
		window_handle = native_window_handle
	window_candidates = find_window_candidates(add_backend_prefix(entry_list[0], backend_name), handle=window_handle)
	if window_candidates == []:
		return []
	window_candidates = filter_window_candidates(window_candidates)
	backend = get_backend(backend_name)
	if len(entry_list) == 1 and len(window_candidates) == 1:
		if entry_list == ['*']:
			return [window_candidates[0]]
		title, control_type, _, _ = get_entry(entry_list[0])
		window_info = window_candidates[0].element_info
		if backend.entry_name(window_info) == title and backend.entry_type(window_info) == control_type:
			return [window_candidates[0]]

	candidates = []
	title, control_type, _, _ = get_entry(entry_list[-1])
	for window in window_candidates:
		if entry_list[-1] == '*':
			eis = backend.find_elements(parent=window, top_level_only=False)
			candidates += filter_with_match_entry_list(window.element_info, eis, entry_list, backend)
		elif is_regex_entry(entry_list[-1]):
			eis = backend.find_elements(title_re=title, entry_type=control_type,
										parent=None if len(entry_list)==1 else window, top_level_only=len(entry_list)==1)
			candidates += filter_with_match_entry_list(window.element_info, eis, entry_list, backend)
		elif control_type == "OCR_Text":
				candidates += find_ocr_elements(title, window, entry_list)
		else:
			eis = backend.find_elements(title=title, entry_type=control_type,
										parent=None if len(entry_list)==1 else window, top_level_only=len(entry_list)==1)
			candidates += filter_with_match_entry_list(window.element_info, eis, entry_list, backend)
	candidates = [backend.wrap(ei) for ei in candidates]
	
	if not candidates:
			return []
	else:
		return candidates


# The following code should be called in recorder.py because it's useful only when recording
def read_config_file():
	"""
	It reads the window filtering in the configuration file and stores it in the global variable `core_settings`. A
	value that is missing, or that cannot be read, has its default value: the error is printed. The configuration file
	is created if it does not exist.
	"""
	# The Settings window of Pywinauto Recorder writes its settings in this file too (see settings.py)
	from .settings import (
		CONFIG_FILE as config_file, DEFAULT_CONFIG_TEXT as config_file_content, read_config_text, read_window_filtering)
	if config_file.is_file():
		print("Reading configuration file: " + str(config_file))
		config = configparser.RawConfigParser()
		try:
			# The file can be written in UTF-8 or in the encoding of Windows
			config.read_string(read_config_text(config_file)[0])
		except (OSError, configparser.Error) as error:
			print("Error in '" + str(config_file) + "': the default window filtering is used. " + str(error))
			config = configparser.RawConfigParser()
		mode, admit_windows, ignore_windows = read_window_filtering(config, config_file)
		set_window_filtering(mode, admit_windows, ignore_windows)
		print("Window filtering mode: " + mode)
		if mode == "admit_windows":
			print("Admitted windows: " + format_window_texts(admit_windows))
		else:
			print("Ignored windows: " + format_window_texts(ignore_windows))
	else:
		set_window_filtering(DEFAULT_MODE, [], [])
		print("Warning: '" + str(config_file) + "' not found! This file is created with a default configuration!")
		try:
			config_file.parent.mkdir(parents=True, exist_ok=True)
			with open(config_file, 'w') as out_file:
				out_file.write(config_file_content)
		except OSError as error:
			print("Error: '" + str(config_file) + "' cannot be created. " + str(error))


def set_window_filtering(mode, admit_windows, ignore_windows):
	"""
	Changes the windows where the elements are searched, to record and to replay (see window_filtering). The windows
	are taken into account at the next searches.

	:param mode: 'ignore_windows' for all the windows except the windows of ignore_windows, or 'admit_windows' for the
		windows of admit_windows only
	:param admit_windows: The texts of the titles of the windows taken into account in the mode 'admit_windows'
	:param ignore_windows: The texts of the titles of the windows that are not taken into account in the mode
		'ignore_windows'
	:raises ValueError: if the mode or a list of texts is not valid
	"""
	global core_settings
	# A new object: a search in another thread reads the old settings or the new ones, never a mix of them
	core_settings = CoreSettings(
		check_mode(mode), check_window_texts(admit_windows), check_window_texts(ignore_windows))


core_settings = CoreSettings()
