# -*- coding: utf-8 -*-
"""
The correction of a path that designates nothing any more.

It is what the message of a FailedSearch suggests with RepairMode.suggest (see player.PlayerSettings.repair_mode).
An application that changes breaks the paths of a script: a button is renamed, the type of an element changes, a level
is added between two elements, or the title of a window gives the name of another file. The correction is searched
without LLM, after the search of the Player failed:

* The elements that may be the searched one are read in the windows of the path: the ones of its type whose name is the
  same or a close one (see name_similarity), and the ones of another type that have its name.
* The entries of the path of each of them are aligned with the ones of the searched path (see _Alignment). The alignment
  gives what changed: the entries replaced, added and removed, and the cost of these changes. The element that has the
  lowest cost is the searched one, unless another one is almost as close.
* The searched path is corrected where it changed, and nowhere else. The correction is suggested only if the Player
  finds this element, and only this one, with the corrected path.

The items of the trees, which are not elements (see items), are searched level by level (see item_suggestion).
"""

import difflib
import re
import time
from . import core
from .backends import get_backend
from .items import ITEM_SEPARATOR, REGEX_PREFIX, item_level, parse_item_path, regex_character


__all__ = ['name_similarity', 'path_suggestion', 'menu_suggestion', 'item_suggestion']

_SEARCH_DURATION = 10.0
"""
The maximum duration, in seconds, of the search of a correction. An application that is always busy answers slowly: the
search is given up after this duration, at the end of the request in progress.
"""
_QUICK_SEARCH_DURATION = 3.0
"""
The maximum duration, in seconds, of the searches of the elements that have the same type or the same name, to read then
all the elements of the windows: they are much more numerous, and this reading cannot be interrupted.
"""
_MAX_CANDIDATES = 100
"""The maximum number of elements whose path is read: the ones whose name is the closest."""
_MAX_CHECKS = 8
"""The maximum number of corrected paths searched with the Player."""
_MAX_CORRECTIONS = 3
"""
The maximum number of corrections suggested when several elements are close to the searched one. Nothing tells which one
is the searched element if there are more, like the buttons of a list that only differ by their number.
"""
_MAX_NAMES = 8
"""The maximum number of names listed when no element is close to the searched one."""
_MAX_NAME_LENGTH, _MAX_TEXT_LENGTH = 50, 1000
"""The maximum length of a name listed, and of a name compared with another one: the longer ones are whole texts."""

_MINIMUM_SIMILARITY = 0.75
"""The part of the letters in common below which two names are unrelated, like 'Name' and 'Surname'."""
_OTHER_SHORTCUT, _SAME_WORDS, _SAME_BEGINNING, _ONE_IN_THE_OTHER, _SAME_APPLICATION, _OTHER_NUMBERS = \
	0.99, 0.95, 0.9, 0.8, 0.7, 0.6
"""
The similarity of two names that only differ by the keyboard shortcut of a menu item, or that have the same words, or when
one begins with the words of the other one, or contains them, the one of two titles of windows that have the same
application, and the one of two names that only differ by their numbers.
"""

_UNRELATED_NAME, _NAME_ADDED, _OTHER_TYPE, _UNNAMED_OTHER_TYPE = 2.5, 1.5, 1.5, 1.0
"""
The costs of an entry replaced by another one: with an unrelated name, with a name when it had none, with the same name
but another type, and with another type when none of them has a name. The cost of a close name depends on its similarity
(see _Entry.cost).
"""
_LEVEL_ADDED, _NEXT_LEVEL_ADDED, _LEVEL_REMOVED, _UNNAMED_LEVEL_REMOVED = 1.0, 0.25, 3.0, 1.0
"""The costs of an entry added, of each one added next to it, and of an entry removed, with or without a name."""
_WINDOW_TYPES = ('Window', 'Dialog')
"""
The types of the windows and of the dialog boxes, with the backends uia and win32. Two of them that have unrelated titles
are not the same one: the button OK of an error message is not the one of the searched dialog box.
"""
_FRAME_TYPES = ('TitleBar', 'ScrollBar')
"""
The types of the parts of the frame of a window: their elements are not the searched one, unless its path has this type.
The button Close of a title bar closes the application, it is not the one of a dialog box that is not open.
"""
_LABEL_TYPES = ('Text', 'Static')
"""
The types of the labels, with the backends uia and win32: an element of another type does not become a label, but the
label of an edit box often has the same name as the edit box.
"""
_MAX_OTHER_CHANGES = 3.0
"""
The changes of the entries before the last one must cost less, unless a single element has the name of the searched one:
an element that has a close name somewhere else in the window is not the searched one.
"""
_MARGIN, _SIMILARITY_MARGIN = 0.4, 0.08
"""The difference of cost, and the one of similarity, below which two elements are as close to the searched one."""


class _SearchTooLong(Exception):
	"""The search of a correction lasts more than _SEARCH_DURATION."""


class _Clock(object):
	"""The duration of the search of a correction."""

	def __init__(self):
		self._start = time.monotonic()

	def duration(self):
		"""Returns the duration since the beginning of the search, in seconds."""
		return time.monotonic() - self._start

	def check(self):
		"""Raises _SearchTooLong when the search must be given up."""
		if self.duration() > _SEARCH_DURATION:
			raise _SearchTooLong()


# ------------------------------------------------ names and entries ------------------------------------------------

def _words(name):
	"""Returns the words of a name, without case nor punctuation: they are the same for 'Save As...' and 'Save as'."""
	return re.findall(r'\w+', name.casefold())


def name_similarity(old_name, new_name):
	"""
	Returns the similarity of two names, from 0.0 when they are unrelated to 1.0 when they are identical.

	:param old_name: The name of the script
	:param new_name: The name of an element of the user interface
	"""
	if old_name == new_name:
		return 1.0
	if max(len(old_name), len(new_name)) > _MAX_TEXT_LENGTH:
		return 0.0
	if old_name.partition('\t')[0] == new_name.partition('\t')[0] != '':
		return _OTHER_SHORTCUT  # a tab separates them in the menus of win32: 'Save As...\tCtrl+Shift+S'
	old_words, new_words = _words(old_name), _words(new_name)
	if not old_words or not new_words:
		return 0.0
	if old_words == new_words:
		return _SAME_WORDS
	old_text, new_text = ' '.join(old_words), ' '.join(new_words)
	if re.sub(r'\d+', '', old_text) == re.sub(r'\d+', '', new_text) and len(old_text) > 3:
		return _OTHER_NUMBERS  # 'Channel 1' and 'Channel 2' have almost the same letters, but they are 2 elements
	return max(_similarity_of_letters(old_text, new_text), _similarity_of_words(old_words, new_words))


def _similarity_of_letters(old_text, new_text):
	"""Returns the part of the letters of two names that they have in common, or 0.0 if they have too few ones."""
	matcher = difflib.SequenceMatcher(None, old_text, new_text, autojunk=False)
	n_letters = sum(block.size for block in matcher.get_matching_blocks())
	# 'Cut' and 'Out' have 2 letters out of 3 in common: a few letters mean nothing
	return matcher.ratio() if matcher.ratio() >= _MINIMUM_SIMILARITY and n_letters >= 4 else 0.0


def _similarity_of_words(old_words, new_words):
	"""Returns _SAME_BEGINNING or _ONE_IN_THE_OTHER if one of two names has all the words of the other one, or else 0.0."""
	shorter, longer = sorted((old_words, new_words), key=len)
	if len(''.join(shorter)) < 3:
		return 0.0
	if longer[:len(shorter)] == shorter:
		return _SAME_BEGINNING
	is_in_the_other = any(longer[start:start + len(shorter)] == shorter for start in range(len(longer)))
	return _ONE_IN_THE_OTHER if is_in_the_other else 0.0


def _title_similarity(old_title, new_title):
	"""
	Returns the similarity of the titles of two windows (see name_similarity).

	The titles of two documents of the same application are close, like 'Untitled - Notepad' and 'notes.txt - Notepad'.
	"""
	similarity = name_similarity(old_title, new_title)
	old_parts, new_parts = (re.split(r'\s+[-\u2013\u2014|]\s+', title) for title in (old_title, new_title))
	if min(len(old_parts), len(new_parts)) > 1 and (old_parts[0] == new_parts[0] or old_parts[-1] == new_parts[-1]):
		return max(similarity, _SAME_APPLICATION)
	return similarity


def _titles_regex(old_title, new_title):
	"""
	Returns a regular expression that matches the titles of two windows, or None if they have too little in common.

	It is '.* - Notepad$' for 'Untitled - Notepad' and 'notes.txt - Notepad'. It matches the whole titles, and it has no
	backslash: the script can give it in any string.
	"""
	n_start = 0
	while n_start < min(len(old_title), len(new_title)) and old_title[n_start] == new_title[n_start]:
		n_start += 1
	n_end = 0
	while n_end < min(len(old_title), len(new_title)) - n_start and old_title[-1 - n_end] == new_title[-1 - n_end]:
		n_end += 1
	start, end = old_title[:n_start], old_title[len(old_title) - n_end:]
	# A word that is not the same in the two titles is replaced as a whole: 'Document1', not 'Document' and then '.*'
	if any(re.match(r'\w', title[n_start:]) for title in (old_title, new_title)):
		start = re.sub(r'\w+$', '', start)
	if any(re.search(r'\w$', title[:len(title) - n_end]) for title in (old_title, new_title)):
		end = re.sub(r'^\w+', '', end)
	if len(''.join(_words(start) + _words(end))) < 3:
		return None
	start, end = (''.join(regex_character(character) for character in text) for text in (start, end))
	return start + '.*' + end + '$'


class _Entry(object):
	"""An entry of a path: its text, the parts of this text, and its similarity with the entry of an element."""

	def __init__(self, text, is_window=False):
		self.text = text
		self.name, self.type, _, _ = core.get_entry(text)
		self.is_regex = core.is_regex_entry(text)
		self.is_any = text == '*'
		self._full_name = (REGEX_PREFIX if self.is_regex else '') + self.name
		self._separator = core.type_separator if text.startswith(self._full_name + core.type_separator) else ''
		self.suffix = text[len(self._full_name + self._separator + (self.type or '')):]
		"""The end of the entry after its type: its index, its position, ABSOLUTE_PATH_SUFFIX... or ''."""
		self._similarity = _title_similarity if is_window else name_similarity
		self._costs = {}

	def changed_to(self, entry):
		"""
		Returns the beginning of this entry, its name and its type, when it must match the entry of an element.

		The name does not change if it already matches, like a regular expression. An entry without type does not get one.
		"""
		name, entry_type, _, _ = core.get_entry(entry)
		if self.similarity(name) == 1.0:
			name = self._full_name
		return name + self._separator + (entry_type if self.type and entry_type else '')

	def accepts_any_name(self):
		"""Returns True if the entry has no name: an element that has a name now may be the searched one."""
		return not self.name and not self.is_regex

	def is_titled_window(self):
		"""Returns True if the entry designates a window or a dialog box by its title (see _WINDOW_TYPES)."""
		return self.type in _WINDOW_TYPES and not self.accepts_any_name()

	def similarity(self, name):
		"""Returns the similarity of the name of the entry and of the name of an element (see name_similarity)."""
		if not self.is_regex:
			return self._similarity(self.name, name)
		if re.match(self.name, name):
			return 1.0
		return _SAME_WORDS if re.match(self.name, name, re.IGNORECASE) else 0.0

	def cost(self, entry):
		"""
		Returns the cost of the replacement of this entry by the one of an element.

		It is 0.0 if this entry matches the element, and None if they have nothing in common.

		:param entry: The entry of the element, as a text
		"""
		if entry not in self._costs:
			name, entry_type, _, _ = core.get_entry(entry)
			self._costs[entry] = self._cost(name, entry_type)
		return self._costs[entry]

	def _cost(self, name, entry_type):
		similarity = self.similarity(name)
		if self.type and self.type != entry_type:
			if similarity < _SAME_WORDS or entry_type in _LABEL_TYPES:
				return None
			if not name:
				return _UNNAMED_OTHER_TYPE
			return _OTHER_TYPE if similarity == 1.0 else _OTHER_TYPE + 1.0
		if similarity == 1.0:
			return 0.0
		if similarity > 0.0:
			return 0.75 + 5.0 * (1.0 - similarity)
		if self.accepts_any_name():
			return _NAME_ADDED
		return None if self.is_titled_window() else _UNRELATED_NAME


# ------------------------------------------------ alignment of two paths ------------------------------------------------

class _Alignment(object):
	"""
	The alignment of the searched path with the path of an element, whose changes have the lowest cost.

	The first entry and the last one are always aligned with the window and with the element. A '*' replaces any number
	of entries.
	"""

	def __init__(self, entries, element_entries):
		"""
		Aligns two paths.

		:param entries: The _Entry objects of the searched path
		:param element_entries: The entries of the path of the element from its window, as texts
		"""
		self._entries, self._element_entries = entries, element_entries
		self._best = {}  # the results of _solve
		self.cost = self._solve(len(entries), len(element_entries), False)[0]
		"""The cost of the changes. It is infinite if the two paths cannot be aligned."""
		self.aligned = [None] * len(entries)
		"""The index of the entry of the element aligned with each searched entry. None if it is removed, or if it is '*'."""
		self.added = [[] for _ in entries]
		"""The indices of the entries of the element added before each searched entry."""
		if self.exists():
			self._read_choices()

	def exists(self):
		"""Returns True if the two paths can be aligned."""
		return self.cost < float('inf')

	def _solve(self, n, n_element, is_next_added):
		"""
		Returns the cost of the alignment of the first entries of the two paths, and the choice for the last ones.

		:param n: The number of searched entries
		:param n_element: The number of entries of the element
		:param is_next_added: True if the next entry of the element is added
		"""
		if n == 0:
			return (0.0 if n_element == 0 else float('inf')), None
		key = (n, n_element, is_next_added)
		if key not in self._best:
			choices = self._choices_for_any if self._entries[n - 1].is_any else self._choices
			self._best[key] = min(choices(*key), key=lambda choice: choice[0], default=(float('inf'), None))
		return self._best[key]

	def _choices_for_any(self, n, n_element, _):
		"""Gives the possible choices, and their costs, for a '*': the end of the entries that it replaces, or another one."""
		yield self._solve(n - 1, n_element, False)[0], 'skip'
		if n_element:
			yield self._solve(n, n_element - 1, False)[0], 'absorb'

	def _choices(self, n, n_element, is_next_added):
		"""Gives the possible choices, and their costs. The first one is taken when several ones have the same cost."""
		entry = self._entries[n - 1]
		cost = entry.cost(self._element_entries[n_element - 1]) if n_element else None
		if cost is not None:
			yield cost + self._solve(n - 1, n_element - 1, False)[0], 'align'
		if n == len(self._entries):
			return  # the last entry designates the element
		if n_element > 1:
			cost = _NEXT_LEVEL_ADDED if is_next_added else _LEVEL_ADDED
			yield cost + self._solve(n, n_element - 1, True)[0], 'add'
		if n > 1 and not entry.is_titled_window():
			cost = _LEVEL_REMOVED if entry.name else _UNNAMED_LEVEL_REMOVED
			yield cost + self._solve(n - 1, n_element, is_next_added)[0], 'remove'

	def _read_choices(self):
		"""Reads the choices of _solve, from the last entries to the first ones."""
		n, n_element, is_next_added = len(self._entries), len(self._element_entries), False
		following = None  # the next searched entry that is not removed
		while n:
			choice = self._solve(n, n_element, is_next_added)[1]
			if choice in ('align', 'add', 'absorb'):
				n_element -= 1
			if choice in ('align', 'skip'):
				following = n - 1
			if choice == 'align':
				self.aligned[following] = n_element
			elif choice == 'add':
				self.added[following].insert(0, n_element)
			if choice in ('align', 'skip', 'remove'):
				n -= 1
			is_next_added = choice == 'add' or (choice == 'remove' and is_next_added)


# ------------------------------------------------ correction of a path ------------------------------------------------

class _Correction(object):
	"""
	The changes of the searched path that make it designate an element.

	changes gives, for each searched entry, the entries added before it, and the beginning of the new entry, its name
	and its type: None if the entry does not change, and '' if it is removed.
	"""

	def __init__(self, searched, changes, element_entries, element_info):
		self.changes, self.element_entries, self.element_info = changes, element_entries, element_info
		self.path = core.add_backend_prefix(
			core.path_separator.join(self._corrected(searched.entries, changes)), searched.backend_name)
		"""The corrected path, with the prefix of its backend."""
		self.n_found = searched.n_found(self.path, element_info)
		"""The number of elements found with the corrected path, or 0 if the element is not one of them."""

	@staticmethod
	def _corrected(entries, changes):
		"""Returns the corrected entries of a path, or of a part of it."""
		texts, is_after_removed_entry = [], False
		for entry, (added, beginning) in zip(entries, changes):
			if beginning == '':
				is_after_removed_entry = True
				continue
			texts += added
			if not (entry.is_any and is_after_removed_entry and texts[-1:] == ['*']):  # '*->Group->*' becomes '*'
				texts.append(entry.text if beginning is None else beginning + entry.suffix)
			is_after_removed_entry = False
		return texts

	def replacements(self, script_paths):
		"""
		Returns what must be replaced in the script: the list of (old path, new path).

		The new path is '' if the old one must be removed.

		:param script_paths: See path_suggestion
		"""
		replacements, n = [], 0
		for path in script_paths:
			_, path = core.split_backend_prefix(path)
			entries = [_Entry(text) for text in core.get_entry_list(path)]
			new_path = core.path_separator.join(self._corrected(entries, self.changes[n:n + len(entries)]))
			if new_path != path:
				replacements.append((path, new_path))
			n += len(entries)
		return replacements


def _found_elements(search, *args, **criteria):
	"""Returns the elements given by a search, or [] if their type does not exist, like 'Buton': pywinauto raises KeyError."""
	try:
		return search(*args, **criteria)
	except KeyError:
		return []


class _SearchedPath(object):
	"""A path that designates nothing: the search of its correction."""

	def __init__(self, full_path, clock):
		self.full_path = full_path
		self.backend_name, path = core.split_backend_prefix(full_path)
		self._backend = get_backend(self.backend_name)
		self._clock = clock
		self._found = {}  # the elements found with each corrected path
		self.close_window = None
		"""The entry of the window whose title is the closest to the searched one, when no window has this title."""
		self.entries = [
			_Entry(text, is_window=index == 0) for index, text in enumerate(core.get_entry_list(path))]
		self._element = self.entries[-1]
		"""The last entry, which designates the element."""

	def _find(self, path, **criteria):
		"""Returns the element_info objects that the Player finds with a path."""
		self._clock.check()
		core.forget_parent_path()
		return [wrapper.element_info for wrapper in _found_elements(core.find_elements, path, **criteria)]

	def _path(self, texts):
		return core.add_backend_prefix(core.path_separator.join(texts), self.backend_name)

	def found_later(self):
		"""
		Returns the elements that have this path now, in two lists: the visible ones, and the other ones.

		The visible ones appeared after the timeout of the Player, which ignores the other ones.
		"""
		found = self._find(self.full_path, visible=None)
		return [info for info in found if info.visible], [info for info in found if not info.visible]

	def is_window_ignored(self):
		"""Returns True if the first entry designates windows, but the window filtering does not admit them."""
		windows = core.find_window_candidates(self._path([self.entries[0].text]), core.get_native_window_handle())
		return bool(windows) and not core.filter_window_candidates(windows)

	def windows(self):
		"""
		Returns the windows where the element is searched.

		They are the ones that the first entry designates, or else the visible ones whose title is close.
		"""
		windows = core.get_window_candidates(self._path([self.entries[0].text]))
		if windows:
			return windows
		close = []
		for window in core.get_window_candidates(self._path(['*'])):
			self._clock.check()
			info = window.element_info
			if info.visible and self.entries[0].similarity(self._backend.entry_name(info)):
				cost = self.entries[0].cost(core.get_element_entry(info, self._backend))
				if cost is not None:
					close.append((cost, len(close), window))
		close.sort(key=lambda item: item[:2])
		if close:
			self.close_window = core.get_element_entry(close[0][2].element_info, self._backend)
		return [window for _, _, window in close]

	def in_close_window(self):
		"""Returns the same _SearchedPath in the window whose title is close to the searched one (see close_window)."""
		return _SearchedPath(self._path([self.close_window] + [entry.text for entry in self.entries[1:]]), self._clock)

	def _close_elements(self, windows, searches):
		"""
		Returns the elements whose name is close to the searched one, from the closest one.

		:param windows: The windows where they are searched
		:param searches: The criteria of each search (see Backend.find_elements)
		:return: The list of (cost of the last entry, window, element_info)
		"""
		close = []
		for window in windows:
			for criteria in searches:
				self._clock.check()
				elements = [window.element_info] if len(self.entries) == 1 else _found_elements(
					self._backend.find_elements, parent=window, top_level_only=False, **criteria)
				for info in elements:
					self._clock.check()
					cost = self._cost_of_element(info, **criteria)
					if cost is not None:
						close.append((cost, len(close), window, info))
		close.sort(key=lambda item: item[:2])
		return [(cost, window, info) for cost, _, window, info in close]

	def _cost_of_element(self, info, name=None, entry_type=None):
		"""
		Returns the cost of the replacement of the last entry by the one of an element, or None (see _Entry.cost).

		:param info: The element_info of the element
		:param name: The name of the element if it was searched with its name: the ones of the type of the last entry were
			already found with their type
		:param entry_type: The type of the element if it was searched with its type
		"""
		if name is None:
			name = self._backend.entry_name(info)
			if name is None or not (self._element.similarity(name) or self._element.accepts_any_name()):
				return None  # the type is not read: it is a request to the application
		elif self._backend.entry_type(info) == self._element.type:
			return None
		entry_type = entry_type or self._backend.entry_type(info)
		return None if entry_type is None else self._element.cost(name + core.type_separator + entry_type)

	def _candidates(self, close_elements):
		"""
		Returns the elements that may be the searched one, from the closest one.

		:param close_elements: The elements given by _close_elements
		:return: The list of (_Alignment of the searched path and of the one of the element, entries of the element,
			element_info)
		"""
		costs = [cost for cost, _, _ in close_elements]
		# The only element that has the name of the searched one: with the same type, or with another one
		cost_if_alone = next((cost for cost in (0.0, _OTHER_TYPE) if cost in costs), None)
		if not self._element.name or costs.count(cost_if_alone) != 1:
			cost_if_alone = None
		other_types = set(_FRAME_TYPES) - {entry.type for entry in self.entries}
		candidates = []
		core.forget_parent_path()
		for cost, window, info in close_elements[:_MAX_CANDIDATES]:
			self._clock.check()
			path = core.get_element_info_path(info, window.element_info, self._backend)
			entries = core.get_entry_list(path)
			if not path or any(core.get_entry(entry)[1] in other_types for entry in entries):
				continue
			alignment = _Alignment(self.entries, entries)
			if alignment.exists() and (cost == cost_if_alone or self._is_at_the_same_place(alignment, entries)):
				candidates.append((alignment, entries, info))
		return sorted(candidates, key=lambda candidate: candidate[0].cost)

	def _is_at_the_same_place(self, alignment, element_entries):
		"""Returns True if the ancestors of an element are close enough to the ones of the searched one."""
		if len(self.entries) == 1:
			return True  # a window
		cost = self._element.cost(element_entries[-1])
		other_changes = alignment.cost - cost
		if self.close_window is not None:
			other_changes -= self.entries[0].cost(element_entries[0]) or 0.0  # the title changed, whatever the element is
		if cost and self._element.accepts_any_name():
			return other_changes == 0.0  # its name or its type was added or changed: only its place designates it
		return other_changes < _MAX_OTHER_CHANGES

	def n_found(self, path, element_info):
		"""Returns the number of elements found with a corrected path, or 0 if the element is not one of them."""
		if path not in self._found:
			self._found[path] = self._find(path)
		found = self._found[path]
		return len(found) if any(other == element_info for other in found) else 0

	def _correction(self, alignment, element_entries, element_info, with_added_entries):
		"""
		Returns the _Correction that makes the searched path designate an element.

		:param alignment: The _Alignment of the searched path and of the one of the element
		:param element_entries: The entries of the path of the element
		:param element_info: The element_info of the element
		:param with_added_entries: True to write the entries added in the path of the element, False to write '*'
		"""
		changes = []
		for entry, aligned, added in zip(self.entries, alignment.aligned, alignment.added):
			added = [element_entries[index] for index in added] if with_added_entries else ['*'] * bool(added)
			if entry.is_any or (aligned is not None and entry.cost(element_entries[aligned]) == 0.0):
				changes.append((added, None))
			elif aligned is None:
				changes.append((added, ''))
			else:
				changes.append((added, entry.changed_to(element_entries[aligned])))
		return _Correction(self, changes, element_entries, element_info)

	def _checked_corrections(self, candidates):
		"""
		Returns the _Correction objects that make the searched path designate the closest elements.

		The Player finds these elements with the corrected paths. '*' replaces the entries added, unless it designates other
		elements too: it would change the meaning of an index.

		:param candidates: The elements given by _candidates
		"""
		corrections = {}
		for alignment, element_entries, info in candidates:
			if (alignment.cost >= candidates[0][0].cost + _MARGIN or len(corrections) > _MAX_CORRECTIONS
					or len(self._found) >= _MAX_CHECKS):
				break
			correction = self._correction(alignment, element_entries, info, with_added_entries=self.has_index())
			if correction.n_found > 1 and any(alignment.added) and not self.has_index():
				correction = self._correction(alignment, element_entries, info, with_added_entries=True)
			if correction.n_found:
				corrections.setdefault(correction.path, correction)
		return list(corrections.values())

	def with_regex(self, correction):
		"""
		Returns a _Correction with a regular expression that matches the old title of the window and the new one.

		It is None if the title did not change, or if this regular expression does not designate the element alone.
		"""
		old_window, (title, window_type, _, _) = self.entries[0], core.get_entry(correction.element_entries[0])
		if old_window.is_any or old_window.is_regex or old_window.name == title:
			return None
		regex = _titles_regex(old_window.name, title)
		if regex is None:
			return None
		changes = [([], REGEX_PREFIX + regex + core.type_separator + window_type)] + correction.changes[1:]
		with_regex = _Correction(self, changes, correction.element_entries, correction.element_info)
		return with_regex if with_regex.n_found == 1 else None

	def has_index(self):
		"""Returns True if the path ends with the operator []: it designates an element among several ones."""
		return core.get_entry(self._element.text)[2] is not None

	def _searches(self):
		"""
		Gives the criteria of the successive searches of the elements (see Backend.find_elements).

		The elements that have the same type or the same name are searched first, and then all the elements of the windows.
		"""
		if len(self.entries) > 1:
			searches = [{'entry_type': self._element.type}] if self._element.type else []
			if self._element.name and not self._element.is_regex:
				searches.append({'name': self._element.name})
			yield searches
			if self._clock.duration() > _QUICK_SEARCH_DURATION:
				return
		yield [{}]

	def corrections(self):
		"""
		Searches the elements that may be the searched one, and corrects the path.

		:return: The list of the _Correction objects: a single one if an element is closer than the others, several ones if
			they are as close, and [] if no element is close
		"""
		windows = self.windows()
		if not windows:
			return []
		for searches in self._searches():
			corrections = self._checked_corrections(self._candidates(self._close_elements(windows, searches)))
			if len(corrections) > (1 if self._element.accepts_any_name() else _MAX_CORRECTIONS):
				return []  # nothing tells which one is the searched element
			if corrections:
				return corrections
		return []

	def found_part(self):
		"""
		Returns the number of the first entries that designate elements, and these elements.

		The '*' that follow them are not counted. It returns (0, []) if the window itself is not found.
		"""
		for n in range(len(self.entries) - 1, 0, -1):
			if not self.entries[n - 1].is_any:
				elements = self._find(self._path([entry.text for entry in self.entries[:n]]))
				if elements:
					return n, elements
		return 0, []

	def names_in(self, parents, entry_type):
		"""
		Returns the names of the descendants of some elements that have a type, each one once.

		:param parents: The elements, as wrappers or as element_info objects
		:param entry_type: The type, or None: [] is returned
		"""
		names = {}
		for parent in parents if entry_type else []:
			self._clock.check()
			for info in _found_elements(
					self._backend.find_elements, parent=parent, top_level_only=False, entry_type=entry_type):
				self._clock.check()
				names[self._backend.entry_name(info)] = True
		return [name for name in names if name]


# ------------------------------------------------ what the message suggests ------------------------------------------------

def _escaped(text):
	"""Returns a text whose special characters, like a tab or a no-break space, are escaped as in a string of a script."""
	return ''.join(repr(character)[1:-1] for character in text)


def _in_script(path):
	"""Returns a path as the scripts of the Recorder give it: between quotation marks."""
	return '"' + _escaped(path).replace('"', '\\"') + '"'


def _item_in_script(item):
	"""Returns an item path as a script gives it: a raw string like in the documentation, if possible, or a list."""
	if not isinstance(item, str):
		return 'item=[' + ', '.join(_in_script(level) for level in item) + ']'
	if '"' in item or item.endswith('\\') or not item.isprintable():
		return 'item=' + _in_script(item)
	return 'item=r"' + item + '"'


def _list_of_names(names, searched_name):
	"""Returns names separated by commas: only the closest ones to the searched name if there are many."""
	texts = [name if len(name) <= _MAX_NAME_LENGTH else name[:_MAX_NAME_LENGTH] + "..." for name in names]
	if len(names) > _MAX_NAMES:
		texts = difflib.get_close_matches(searched_name, texts, _MAX_NAMES, 0.0)
	n_others = len(names) - len(texts)
	return ", ".join("'" + _escaped(text) + "'" for text in texts) + (" and " + str(n_others) + " others" if n_others else "")


def _replacements_text(replacements):
	"""Returns what must be changed in the script (see _Correction.replacements)."""
	return " and ".join(
		"replace " + _in_script(old_path) + " with " + _in_script(new_path) if new_path
		else "remove the block UIPath(" + _in_script(old_path) + ")" for old_path, new_path in replacements)


def _one_correction_text(searched, correction, script_paths):
	"""
	Returns the message that suggests a correction.

	:param searched: The _SearchedPath
	:param correction: Its _Correction
	:param script_paths: See path_suggestion
	"""
	lines = []
	if script_paths:
		lines.append("Suggestion: in the script, " + _replacements_text(correction.replacements(script_paths)) + ".")
	lines.append("The closest element has the path '" + correction.path + "'.")
	if correction.n_found > 1 and not searched.has_index():
		lines.append(
			str(correction.n_found) + " elements have this path: add #[row,column] at its end to designate one of them.")
	with_regex = searched.with_regex(correction) if script_paths else None
	if with_regex is not None:
		new_path = with_regex.replacements(script_paths)[0][1]  # the path that begins with the window
		lines.append("If the title of the window changes from one run to the next, use " + _in_script(new_path) + " instead.")
	return "\n".join(lines)


def _corrections_text(corrections, script_paths):
	"""Returns the message that suggests several corrections, given by _SearchedPath.corrections."""
	if not script_paths:
		return "Several elements are close to it:" + "".join("\n- '" + correction.path + "'" for correction in corrections)
	replacements = [correction.replacements(script_paths) for correction in corrections]
	old_paths = {tuple(old_path for old_path, _ in changes) for changes in replacements}
	if len(old_paths) == 1 and all(len(changes) == 1 and changes[0][1] for changes in replacements):  # the usual case
		return "Several elements are close to it. In the script, replace " + _in_script(replacements[0][0][0]) + " with:" + \
			"".join("\n- " + _in_script(changes[0][1]) for changes in replacements)
	return "Several elements are close to it. In the script:" + "".join(
		"\n- " + _replacements_text(changes) for changes in replacements)


def _explanation(searched):
	"""Returns the message that gives the part of a path that is found, when no element is close to the searched one."""
	n, elements = searched.found_part()
	entries = [entry.text for entry in searched.entries]
	if n == 0:
		if searched.entries[0].is_any:
			return "No element is close to it in the windows."
		message = "No window is found with '" + entries[0] + "'"
		if searched.is_window_ignored():
			return message + ", because the window filter of the settings of Pywinauto Recorder ignores it."
		if searched.close_window is None:
			return message + ", and no window has a close title: the application may not be started."
		message += ", but the title of '" + searched.close_window + "' is close."
		return message + (" " + _explanation(searched.in_close_window()) if len(entries) > 1 else "")
	missing = next((entry for entry in searched.entries[n:] if not entry.is_any), searched.entries[-1])
	message = "'" + missing.text + "' is not found in '" + core.path_separator.join(entries[:n]) + "'"
	names = searched.names_in(elements, missing.type)
	if names:
		message += ", where the elements of the type '" + missing.type + "' are: " + _list_of_names(names, missing.name)
	return message + "."


def _with_time_limit(suggestion, *args):
	"""Returns the message given by a function called with a _Clock and with args, or why there is none."""
	try:
		return suggestion(_Clock(), *args)
	except _SearchTooLong:
		return "No suggestion: the application takes too much time to give its elements."


def path_suggestion(full_path, script_paths):
	"""
	Returns what the message of a FailedSearch suggests when no element is found with a path.

	It is the correction of the path, or the part of the path that is found.

	:param full_path: The full path of the searched element, with the prefix of its backend
	:param script_paths: The paths of the script whose entries make the full path: the ones of the UIPath blocks, from
		the outermost one, and the one given to the function of the Player. [] if they are unknown.
	"""
	def suggestion(clock):
		searched = _SearchedPath(full_path, clock)
		visible, hidden = searched.found_later()
		if visible:
			return "An element has this path now: the timeout may be too short."
		if hidden:
			return "An element has this path, but it is not visible: it may be in another tab, or out of the view, or its " \
				"window may be minimized."
		corrections = searched.corrections()
		if not corrections:
			return _explanation(searched)
		n_entries = sum(len(core.get_entry_list(path)) for path in script_paths)
		paths = script_paths if n_entries == len(searched.entries) else []
		if len(corrections) > 1:
			return _corrections_text(corrections, paths)
		return _one_correction_text(searched, corrections[0], paths)

	return _with_time_limit(suggestion)


def menu_suggestion(full_path, menu_path, index):
	"""
	Returns what the message of a FailedSearch suggests when an item of an open menu is not found.

	It is the correction of the path given to menu_click, or the names of the items.

	:param full_path: The full path of the searched item
	:param menu_path: The path given to menu_click, like 'File->Save As...'
	:param index: The index of the searched item in this path: 1 for 'Save As...'
	"""
	def suggestion(clock):
		searched = _SearchedPath(full_path, clock)
		menu_names = menu_path.split(core.path_separator)
		paths = []
		item_type = searched.entries[-1].type  # MenuItem: menu_click finds no element of another type
		for correction in searched.corrections():
			new_name, new_type, _, _ = core.get_entry(correction.changes[-1][1] or '')
			if new_type == item_type:
				new_names = menu_names[:index] + [new_name] + menu_names[index + 1:]
				paths.append(_in_script(core.path_separator.join(new_names)))
		if paths:
			return "Suggestion: in the script, replace " + _in_script(menu_path) + " with " + " or ".join(paths) + "."
		names = searched.names_in(searched.windows(), item_type)
		return "The menu items found are: " + _list_of_names(names, menu_names[index]) + "." if names else ""

	return _with_time_limit(suggestion)


def _corrected_levels(level, names):
	"""
	Returns what may replace a level of an item path that designates nothing (see items.parse_item_path).

	It is the closest name, with the same #[n] as the level and then without it.

	:param level: The level
	:param names: The names of the items at this level, each one once
	:return: The list of the new levels: [] if no name is close, or if several names are as close
	"""
	text, pattern, index = parse_item_path([level])[0]
	similarities = [0.0 if pattern else name_similarity(text, name) for name in names]
	minimum = max(0.0, max(similarities, default=0.0) - _SIMILARITY_MARGIN)
	closest = [name for name, similarity in zip(names, similarities) if similarity > minimum]
	if len(closest) != 1:
		return []
	new_level = item_level(closest[0])[0]
	return [new_level] if index is None else [new_level + '#[' + str(index) + ']', new_level]


def item_suggestion(backend, wrapper, item):
	"""
	Returns what the message of a FailedSearch suggests when no item of a tree is found with an item path.

	It is the correction of the item path, or the names of the items that have the same parent.

	:param backend: The backend of the tree (see backends)
	:param wrapper: The wrapper of the tree
	:param item: The item path: a string, or the list of its levels
	"""
	def suggestion(clock):
		def find(item_path):
			clock.check()
			return backend.find_items(wrapper, item_path)

		levels = item.split(ITEM_SEPARATOR) if isinstance(item, str) else list(item)
		n = next(n for n in range(len(levels) - 1, -1, -1) if n == 0 or find(levels[:n]))  # the first ones are found
		names = list(dict.fromkeys(found.text() for found in find(levels[:n] + ['*'])))
		for level in _corrected_levels(levels[n], names):
			new_levels = levels[:n] + [level] + levels[n + 1:]
			if len(find(new_levels)) == 1:
				new_item = ITEM_SEPARATOR.join(new_levels) if isinstance(item, str) else new_levels
				return "Suggestion: in the script, replace " + _item_in_script(item) + " with " + _item_in_script(new_item) + "."
		place = "'" + ITEM_SEPARATOR.join(levels[:n]) + "'" if n else "the first level of the tree"
		message = "'" + levels[n] + "' is not found in " + place
		return message + (", whose items are: " + _list_of_names(names, levels[n]) + "." if names else ", which has no items.")

	return _with_time_limit(suggestion)
