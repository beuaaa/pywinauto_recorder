# -*- coding: utf-8 -*-
"""
The items of the tree views: the syntax of their paths, and the items that the backends find.

The items of a tree view are not always elements of the paths: with the backend win32, they are not windows, and with
the backend uia, the rows of a tree of Qt have no hierarchy. The argument item= of the Player designates them with an
item path (see parse_item_path): Backend.find_items gives the TreeItem objects that match it, and
Backend.item_from_point gives the Recorder the item under the mouse cursor, with its item path (see
recorded_item_path).
"""

from collections import namedtuple
import re


__all__ = ['ITEM_SEPARATOR', 'MAX_ITEMS', 'REGEX_PREFIX', 'ItemAtPoint', 'TreeItem', 'displayed_item_path',
           'item_level', 'matching_items', 'parse_item_path', 'recorded_item_path', 'regex_character']

ITEM_SEPARATOR = "\\"
"""The separator of the levels of an item path, like r"*\\Network adapters\\Intel(R) Ethernet Connection I219-LM"."""

REGEX_PREFIX = "RegEx: "
"""The beginning of a name that is a regular expression, in an item path and in the entries of the paths."""

MAX_ITEMS = 100000
"""
The maximum number of items read in a level of a tree view, and of levels: a tree view that is changing is not read
forever.
"""

_ITEM_INDEX = re.compile(r"^(.*)#\[(\d+)\]$", re.DOTALL)


def displayed_item_path(item):
	"""Returns an item path as the messages display it: between quotes, or as a list (see parse_item_path)."""
	return "'" + item + "'" if isinstance(item, str) else str(item)


def parse_item_path(item):
	"""
	Returns the levels of an item path: the path of an item of a tree view, like
	r"*\\Network adapters\\Intel(R) Ethernet Connection I219-LM".

	The levels are the texts of the item and of its ancestors, from the root, separated by ITEM_SEPARATOR, or given in a
	list, like ["*", "Network adapters", r"RegEx: Intel\\(R\\) .*"]: a level of a list can have an ITEM_SEPARATOR.

	* '*' designates any item: as the first level, it designates the root whatever its text, like the name of the
	  computer, the root of the Device Manager;
	* a level that begins with 'RegEx: ' is a regular expression that must match the beginning of the text, as in the
	  entries of the paths;
	* any other level is the text of the item, compared exactly;
	* #[n] at the end of a level designates the n-th item, from 0, among the items of the level that match it.

	:param item: The item path: a string, or a list of strings
	:return: The list of the levels: (text of the level, compiled regular expression or None, index or None)
	:raises ValueError: if the item path is empty, or if a regular expression is not valid
	"""
	if isinstance(item, (list, tuple)) and item and all(isinstance(level, str) for level in item):
		texts = item
	elif isinstance(item, str) and item:
		texts = item.split(ITEM_SEPARATOR)
	else:
		raise ValueError("The item path " + repr(item) + " is not a non-empty string, nor a non-empty list of strings.")
	levels = []
	for level in texts:
		index = None
		match = _ITEM_INDEX.match(level)
		if match:
			level, index = match.group(1), int(match.group(2))
		if level.startswith(REGEX_PREFIX):
			try:
				pattern = re.compile(level[len(REGEX_PREFIX):])
			except re.error as e:
				raise ValueError("The regular expression of the level '" + level + "' of the item path " +
				                 displayed_item_path(item) + " is not valid: " + str(e)) from None
		else:
			pattern = None
		levels.append((level, pattern, index))
	return levels


def _item_level_matches(level, text):
	"""Returns True if the text of an item matches a level returned by parse_item_path."""
	level_text, pattern, _ = level
	if pattern is not None:
		return pattern.match(text) is not None
	return level_text == '*' or text == level_text


def matching_items(level, items, texts):
	"""
	Returns the items that match a level of an item path, among the items of the same parent: the one designated by #[n]
	if the level has an index.

	:param level: The level, as parse_item_path returns it
	:param items: The items of the same parent, in the order of the tree view
	:param texts: The texts of these items
	:return: The list of (item, text of the item)
	"""
	matches = [(item, text) for item, text in zip(items, texts) if _item_level_matches(level, text)]
	index = level[2]
	return matches if index is None else matches[index:index + 1]


def regex_character(character):
	"""
	Returns a character in a regular expression of an item path, which cannot have a backslash: it is the separator of
	the levels. A special character is put in a set, like '[.]'; '\\', '^' and '[' cannot be: '.' replaces them.
	"""
	if character in '\\^[':
		return '.'
	if character in '.$*+?{}]|()':
		return '[' + character + ']'
	return character


def item_level(text):
	"""
	Returns the level of an item path that designates the items of a text (see parse_item_path): the text itself, or a
	regular expression when the text would be read otherwise, like '*', a text with ITEM_SEPARATOR, a text that ends
	with #[n], or an empty text.

	:param text: The text of the item
	:return: (the level, the level as parse_item_path returns it)
	"""
	if not text or text == '*' or ITEM_SEPARATOR in text or text.startswith(REGEX_PREFIX) or _ITEM_INDEX.match(text):
		expression = ''.join(regex_character(character) for character in text) + '$'
		return REGEX_PREFIX + expression, (REGEX_PREFIX + expression, re.compile(expression), None)
	return text, (text, None, None)


def recorded_item_path(tree, item):
	"""
	Returns the item path of an item of a tree view, as the Recorder writes it (see parse_item_path): the texts of the
	item and of its ancestors, from the root, separated by ITEM_SEPARATOR, with:

	* '*' for the root of a tree view that has a single root, like the name of the computer in the Device Manager: the
	  script works on the other computers;
	* #[n] after a level that designates several items of the same parent, like 2 monitors of the same model.

	:param tree: The tree view: an object with the methods parent(item), children(item), which gives the roots for the
		item 0, and text(item), like backends._Win32TreeView and qt_trees.ShownRows
	:param item: The item
	:return: The item path
	"""
	levels = []
	while item and len(levels) < MAX_ITEMS:
		parent = tree.parent(item)
		siblings = tree.children(parent)
		texts = [tree.text(sibling) for sibling in siblings]
		if not parent and siblings == [item]:
			levels.append('*')
		else:
			text = texts[siblings.index(item)] if item in siblings else tree.text(item)
			level, parsed_level = item_level(text)
			matching = [sibling for sibling, sibling_text in zip(siblings, texts)
			            if _item_level_matches(parsed_level, sibling_text)]
			if len(matching) > 1 and item in matching:
				level += '#[' + str(matching.index(item)) + ']'
			levels.append(level)
		item = parent
	return ITEM_SEPARATOR.join(reversed(levels))


ItemAtPoint = namedtuple('ItemAtPoint', ['path', 'rectangle', 'exact'])
ItemAtPoint.__doc__ = """
The item of an element at a point of the screen, given by Backend.item_from_point: its item path (see
recorded_item_path), its rectangle in pixels of the screen, and exact=True when the point is not on the text or on the
icon of the item, but on the button that expands it or on its check box for example: a click there does not do what a
click on the text does, so the Recorder writes its position."""


class TreeItem(object):
	"""
	An item of a tree view, found with an item path (see parse_item_path and Backend.find_items).

	A TreeItem has the interface of a wrapper that the Player uses: rectangle() in pixels of the screen, is_enabled(),
	is_visible(), click(), parent(), top_level_parent(), and the backend, the element_info and the handle of its tree
	view. The backends derive it: see backends.Win32TreeItem and qt_trees.QtTreeItem.
	"""

	def __init__(self, tree, item, path):
		self.tree = tree
		"""The wrapper of the tree view."""
		self.item = item
		"""The item of the backend, like the one of pywinauto (common_controls._treeview_element) for win32."""
		self.path = path
		"""The texts of the item and of its ancestors, from the root, separated by ITEM_SEPARATOR."""
		self.backend = tree.backend
		self.element_info = tree.element_info
		self.handle = tree.handle

	def __repr__(self):
		return "<TreeItem " + repr(self.path) + ">"

	def rectangle(self):
		"""
		Returns the rectangle of the item, in pixels of the screen. The tree view first expands its ancestors and scrolls,
		to show the item.
		"""
		raise NotImplementedError()

	def is_enabled(self):
		return self.tree.is_enabled()

	def is_visible(self):
		return self.tree.is_visible()

	def click(self, button="left", double=False):
		"""Clicks on the item, when the mouse cursor must not move (duration=-1)."""
		raise NotImplementedError()

	def draw_outline(self, colour='green', thickness=2, fill=None, rect=None):
		"""
		Draws a rectangle around the item on the screen, like the draw_outline of the wrappers of pywinauto: the code
		copied by the Recorder calls it.
		"""
		options = {} if fill is None else {'fill': fill}
		self.tree.draw_outline(colour=colour, thickness=thickness, rect=rect or self.rectangle(), **options)

	def parent(self):
		"""Returns the wrapper of the parent of the tree view: the item is in the tree view, not in its parent."""
		return self.tree.parent()

	def top_level_parent(self):
		return self.tree.top_level_parent()
