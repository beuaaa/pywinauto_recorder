# -*- coding: utf-8 -*-
"""
The items of the trees of the Qt applications, with the backend 'uia': the argument item= of the Player.

UI Automation gives the rows that a tree of Qt (QTreeView, QTreeWidget) displays, in the view or scrolled out of it, but
without their hierarchy: each row is a TreeItem element of the tree. So the 'Wheel' of 'Truck' and the 'Wheel' of 'Car'
have the same path, and the children of a collapsed item do not exist. This module designates the items with an item
path instead (see items.parse_item_path), and finds the parent of a row from the indentation of the rows.

* The Recorder only uses UI Automation (see ItemFinder).
* The Player uses UI Automation too (see find_items and QtTreeItem). It only uses the Qt server, a DLL loaded in the
  application (see qt_server), when the item is in a collapsed item, or when the tree must be scrolled to show it.

The items are in the first column of the tree: the cells of the other columns are elements.
"""

from collections import namedtuple
import contextlib
import time
from pywinauto.windows.uia_defines import IUIA, NoPatternInterfaceError, get_elem_interface
from pywinauto.windows.uia_element_info import UIAElementInfo
from pywinauto.windows.win32structures import RECT
from . import qt_server
from .items import ITEM_SEPARATOR, MAX_ITEMS, ItemAtPoint, TreeItem, matching_items, parse_item_path, recorded_item_path


__all__ = ['ItemFinder', 'QtTreeItem', 'ShownRows', 'find_items', 'is_qt_tree']

_COLLAPSED, _EXPANDED, _LEAF = 0, 1, 3
"""
The states of a row given by UI Automation (ExpandCollapseState): _LEAF is the state of an item without children. Qt 5
gives it for all the items.
"""

Row = namedtuple('Row', ['text', 'left', 'top', 'right', 'bottom', 'state'])
Row.__doc__ = """
A row of a tree: the text of its first cell, the sides of this cell in pixels of the screen, and its state. The left side
depends on the level of the item: the cell begins after the indentation and the button that expands the item."""

_ITEM_LIFETIME = 1.0
"""The time in seconds during which the item under the mouse cursor, or its item path, is not read again."""
_READING_TIME = 0.3
"""The maximum duration, in seconds, of the reading of the rows of a tree in a loop of the Recorder."""
_MAX_READING_TIME = 3.0
"""
The maximum duration, in seconds, of the whole reading of the rows of a tree. The Player reads them for each click: the
items of a tree that is slower to read are recorded as elements.
"""
_ROWS_LIFETIME = 10.0
"""
The time in seconds after which the Recorder reads the rows of a tree again, even if the tree looks the same. It is at
least 50 times the duration of their reading.
"""

_DISPLAY_TIMEOUT = 2.0
"""The maximum duration, in seconds, of the wait for the display of an item whose ancestors have just been expanded."""
_ANIMATION_DURATION = 0.3
"""The duration, in seconds, of the animation of a tree that expands an item. The tree can scroll after it."""
_MAX_SCROLLS = 5
_SCROLL_BAR_SIZE = 20
"""The size, in pixels, of a scroll bar without scaling: 17 with the style of Windows."""
_MINIMUM_SIZE = 4
"""The minimum size, in pixels, of the part of an item that must be in the view to click on it."""


def is_qt_tree(element_info):
	"""Returns True if an element is a tree of a Qt application."""
	return element_info is not None and element_info.control_type == 'Tree' and element_info.framework_id == 'Qt'


def _property_id(name):
	return getattr(IUIA().UIA_dll, 'UIA_' + name + 'PropertyId')


def _cache_request(*names):
	"""Returns a request of UI Automation that reads several properties of an element in one call."""
	request = IUIA().iuia.CreateCacheRequest()
	for name in names:
		request.AddProperty(_property_id(name))
	return request


def _is_height_in_view(row, view, margin=0):
	"""Returns True if the whole height of a row is in the view, above a margin at the bottom of the view."""
	return row.top >= view.top and row.bottom <= view.bottom - margin


def _is_width_in_view(row, view, margin=0):
	"""Returns True if enough of the width of a row is in the view to click on it, before a margin on the right."""
	width = min(row.right, view.right - margin) - max(row.left, view.left)
	return width >= min(row.right - row.left, max(margin, _SCROLL_BAR_SIZE))


def _intersection(row, view):
	"""Returns the part of a row that is in the view: its width and its height are not positive if there is none."""
	return RECT(max(row.left, view.left), max(row.top, view.top), min(row.right, view.right), min(row.bottom, view.bottom))


# ---------------------------------------- the rows, with UI Automation ----------------------------------------

class _CollapsedItem(Exception):
	"""The children of an item are not displayed: UI Automation does not give them."""


class ShownRows(object):
	"""
	The rows that a tree displays, with their hierarchy: the parent of a row is the nearest row above it that is less
	indented.

	An item is the number of its row, from 1, and 0 is the root: the parent of the items of the first level. The methods
	parent, children and text are the ones that recorded_item_path needs.
	"""

	root = 0

	def __init__(self, rows, left_side=None):
		"""
		:param rows: The Row objects, in the order of the tree
		:param left_side: The left side of the tree: without indentation, all the rows begin there
		:raises RuntimeError: if the hierarchy is unknown: the tree is changing, or its rows are not indented
		"""
		self.rows = rows
		self._parents, self._children = [None], [[]]
		states_are_known = any(row.state != _LEAF for row in rows)
		ancestors = [self.root]
		for item, row in enumerate(rows, 1):
			while ancestors[-1] and self.row(ancestors[-1]).left >= row.left:
				ancestors.pop()
			parent = ancestors[-1]
			if parent and states_are_known and self.row(parent).state != _EXPANDED:
				raise RuntimeError("The tree is changing: the parent of the item '" + row.text + "' is not expanded.")
			self._parents.append(parent)
			self._children.append([])
			self._children[parent].append(item)
			ancestors.append(item)
		if left_side is not None and len(self.children(self.root)) == len(rows) and any(
				row.state == _EXPANDED and row.left <= left_side + _MINIMUM_SIZE for row in rows[:-1]):
			raise RuntimeError("The items of the tree are not indented: their parents are unknown.")

	def row(self, item):
		return self.rows[item - 1]

	def text(self, item):
		return self.row(item).text

	def parent(self, item):
		return self._parents[item]

	def children(self, item):
		return self._children[item]

	def searched_children(self, item, unique):
		"""
		Returns the children of an item that matches a level of an item path (see _search).

		:param item: The item
		:param unique: True if it is the only one that matches: see _ServerTree.searched_children
		:raises _CollapsedItem: if the item is collapsed
		"""
		if item and self.row(item).state == _COLLAPSED:
			raise _CollapsedItem(self.text(item))
		return self.children(item)

	def still_shows(self, tree, item):
		"""
		Returns True if a tree still has the same number of rows, and the same rows for an item and its ancestors.

		:param tree: The _DisplayedTree
		:param item: The item
		"""
		if tree.count() != len(self.rows):
			return False
		while item:
			row, current_row = self.row(item), tree.row(item - 1)
			if (row.text, row.left) != (current_row.text, current_row.left):
				return False
			item = self.parent(item)
		return True


class _DisplayedTree(object):
	"""A tree of Qt read with UI Automation: the rows that it displays, in the view or scrolled out of it."""

	def __init__(self, element_info):
		self.element_info = element_info
		try:
			self._grid = get_elem_interface(element_info.element, 'Grid')
		except NoPatternInterfaceError:
			raise ValueError("The tree does not give its rows to UI Automation.") from None
		self._request = _cache_request('Name', 'BoundingRectangle', 'ExpandCollapseExpandCollapseState')
		self._state_id = _property_id('ExpandCollapseExpandCollapseState')

	def count(self):
		"""Returns the number of rows."""
		return self._grid.CurrentRowCount

	def row(self, number):
		"""
		Returns a Row.

		:param number: The number of the row, from 0
		:raises RuntimeError: if the tree has no such row
		"""
		cell = self._grid.GetItem(number, 0)
		if not cell:
			raise RuntimeError("The tree is changing: it has no row " + str(number) + " any more.")
		cell = cell.BuildUpdatedCache(self._request)
		rectangle = cell.CachedBoundingRectangle
		return Row(cell.CachedName or '', rectangle.left, rectangle.top, rectangle.right, rectangle.bottom,
		           cell.GetCachedPropertyValue(self._state_id))

	def rows(self):
		"""Returns the ShownRows: all the rows, with their hierarchy."""
		count = self.count()
		rows = [self.row(number) for number in range(count)]
		if self.count() != count:
			raise RuntimeError("The tree is changing: it does not have " + str(count) + " rows any more.")
		return ShownRows(rows, self.element_info.rectangle.left)

	def view(self):
		"""
		Returns the rectangle of the tree without its header, in pixels of the screen. UI Automation does not give the
		scroll bars of the tree: they are in this rectangle.
		"""
		view, uia = self.element_info.rectangle, IUIA()
		first_child = uia.raw_tree_walker.GetFirstChildElement(self.element_info.element)
		if first_child and uia.known_control_type_ids.get(first_child.CurrentControlType) in ('Header', 'HeaderItem'):
			view.top = max(view.top, first_child.CurrentBoundingRectangle.bottom)
		return view


class _Reading(object):
	"""
	The rows of a tree read by the Recorder, in several times if the tree is large or if the application is busy: a row is
	read in 0.3 to 0.7 ms, but an application that displays images without pause only answers between 2 images.
	"""

	def __init__(self, tree_id, count, left):
		self.key = (tree_id, count, left)
		"""The runtime id of the tree, its number of rows, and the left side of its first row."""
		self.rows = []
		self._duration = 0.0
		self._end = time.monotonic()

	def is_recent(self):
		"""Returns False if the rows must be read again, even if the tree looks the same."""
		return time.monotonic() - self._end < max(_ROWS_LIFETIME, 50 * self._duration)

	def read(self, tree):
		"""
		Reads the next rows of the tree, during _READING_TIME at most.

		:raises RuntimeError: if the rows are not all read after this time, or if they are too long to read
		"""
		if self._duration > _MAX_READING_TIME:
			raise RuntimeError("The rows of the tree are too long to read.")
		start = time.monotonic()
		try:
			while len(self.rows) < self.key[1]:
				if time.monotonic() - start > _READING_TIME:
					raise RuntimeError("The rows of the tree are not all read.")
				self.rows.append(tree.row(len(self.rows)))
		finally:
			self._end = time.monotonic()
			self._duration += self._end - start


class ItemFinder(object):
	"""
	Finds the item of a tree of Qt under the mouse cursor, for the Recorder and for its tooltip.

	The hierarchy of an item needs all the rows. They are read again only when the tree changed (see
	ShownRows.still_shows), or after a while: with Qt 6.5, an application keeps about 200 bytes in memory for each row read.
	"""

	def __init__(self):
		self._reading = None
		"""The _Reading of the last tree, and its ShownRows, or None if its rows are not all read."""
		self._path = None
		"""The last item path: ((runtime id of the tree, number of the row, text, left side), time, item path)."""
		self._last = None
		"""The last item given by find: ((x, y), time, element_info of the tree, ItemAtPoint)."""

	def find(self, element_info, x, y):
		"""
		Finds the tree that displays the row under the mouse cursor.

		:param element_info: The element_info of the element under the mouse cursor
		:param x: The x coordinate of the mouse cursor, in pixels of the screen
		:param y: The y coordinate of the mouse cursor, in pixels of the screen
		:return: The element_info of the tree, or None if the element is not a row that item= can designate: it is not in
			the first column of a tree of Qt, or the hierarchy of the rows is unknown, not read yet, or too long to read
		"""
		self._last = None
		try:
			if element_info.control_type != 'TreeItem' or element_info.framework_id != 'Qt':
				return None
			tree_info = element_info.parent
			item = self._item(tree_info, element_info, x)
		except Exception:
			return None  # the element vanished, its rows are not all read, or its application is busy
		if item is None:
			return None
		self._last = ((x, y), time.monotonic(), tree_info, item)
		return tree_info

	def item_at(self, tree_info, x, y):
		"""
		Returns the item of a tree at a point of the screen.

		:param tree_info: The element_info of the tree, or of another element
		:return: The ItemAtPoint, or None if there is no item of a tree of Qt at this point
		"""
		if self._last is not None:
			position, last_time, last_tree_info, item = self._last
			if position == (x, y) and last_tree_info is tree_info and time.monotonic() - last_time < _ITEM_LIFETIME:
				return item
		try:
			if not is_qt_tree(tree_info):
				return None
			element_info = UIAElementInfo.from_point(x, y)
			if element_info.control_type != 'TreeItem' or element_info.parent != tree_info:
				return None
			return self._item(tree_info, element_info, x)
		except Exception:
			return None

	def _item(self, tree_info, element_info, x):
		"""Returns the ItemAtPoint of a cell of a tree, or None if the cell is not in the first column."""
		cell = element_info.element.BuildUpdatedCache(_cache_request(
			'Name', 'BoundingRectangle', 'GridItemRow', 'GridItemColumn', 'IsGridItemPatternAvailable',
			'IsTogglePatternAvailable'))
		has_position, number, column, has_check_box = (cell.GetCachedPropertyValue(_property_id(name)) for name in (
			'IsGridItemPatternAvailable', 'GridItemRow', 'GridItemColumn', 'IsTogglePatternAvailable'))
		if not has_position or column != 0 or number < 0:
			return None
		row = cell.CachedBoundingRectangle
		path = self._item_path(tree_info, number, cell.CachedName or '', row.left)
		# The button that expands the item is on the left of the cell, and its check box at the beginning of the cell
		text_side = row.left + (row.bottom - row.top) * 1.5 if has_check_box else row.left
		return ItemAtPoint(path, _intersection(row, tree_info.rectangle), x < text_side)

	def _item_path(self, tree_info, number, text, left):
		"""Returns the item path of a row, checked again after _ITEM_LIFETIME only (see recorded_item_path)."""
		tree_id = tree_info.runtime_id
		key, now = (tree_id, number, text, left), time.monotonic()
		if self._path is not None:
			cached_key, cached_time, path = self._path
			if cached_key == key and now - cached_time < _ITEM_LIFETIME:
				return path
		rows = self._shown_rows(_DisplayedTree(tree_info), tree_id, number + 1)
		if (rows.text(number + 1), rows.row(number + 1).left) != (text, left):
			raise RuntimeError("The tree is changing.")
		path = recorded_item_path(rows, number + 1)
		self._path = (key, time.monotonic(), path)
		return path

	def _shown_rows(self, tree, tree_id, item):
		"""
		Returns the rows of a tree: the last ones read if the tree did not change.

		:raises RuntimeError: if the rows are not all read: the next call will read the following ones
		"""
		reading, rows = self._reading or (None, None)
		is_recent = reading is not None and reading.key[0] == tree_id and reading.is_recent()
		if is_recent and rows is not None and rows.still_shows(tree, item):
			return rows
		count = tree.count()
		key = (tree_id, count, tree.row(0).left if count else None)
		if not is_recent or rows is not None or reading.key != key:
			reading = _Reading(*key)
			self._reading = (reading, None)
		reading.read(tree)
		rows = ShownRows(reading.rows, tree.element_info.rectangle.left)
		self._reading = (reading, rows)
		return rows


# ---------------------------------------- the tree, with the Qt server ----------------------------------------

class _ServerTree(object):
	"""
	A tree of Qt read and changed from the inside of the application, with the Qt server (see qt_server): all its items,
	displayed or not, and its scroll bars.

	An item is the tuple of the numbers of the rows that lead to it, from 0: (0, 2) is the third child of the first item
	of the tree, and () is the root.
	"""

	root = ()

	def __init__(self, server, wrapper):
		self._server = server
		self._id = _find_tree_id(server, wrapper)
		self._rectangle = wrapper.rectangle()
		self._left, self._top, width, _ = self._request('GetElementInfo')['rect']
		self._scale = self._rectangle.width() / float(width)
		"""The scaling of the screen: 1.5 for 150 %."""
		self._texts = {}
		"""The texts of the children of the items already read."""

	def _request(self, action, **parameters):
		return self._server.request(action, element_id=self._id, **parameters)

	def _texts_of_children(self, item):
		if item not in self._texts:
			self._texts[item] = self._read_texts_of_children(item)
		return self._texts[item]

	def _read_texts_of_children(self, item):
		if item == self.root:
			return self._request('GetItems')
		texts = []
		while len(texts) < MAX_ITEMS:
			try:
				texts.append(self._request('GetItemText', path=list(item) + [len(texts)]))
			except qt_server.QtServerError as error:
				if error.status != qt_server.INVALID_VALUE:
					raise
				break  # the item has no more children
		return texts

	def text(self, item):
		return self._texts_of_children(item[:-1])[item[-1]]

	def parent(self, item):
		return item[:-1]

	def children(self, item):
		return [item + (number,) for number in range(len(self._texts_of_children(item)))]

	def searched_children(self, item, unique):
		"""
		Returns the children of an item that matches a level of an item path (see _search). Some applications only create
		them when the item is expanded: an item without children is expanded, if it is the only one that matches.
		"""
		if item and unique and not self._texts_of_children(item):
			self.expand(item)
			del self._texts[item]
		return self.children(item)

	def is_expanded(self, item):
		return self._request('IsExpanded', path=list(item))

	def expand(self, item):
		"""Expands an item and its ancestors, from the first level."""
		expanded = False
		for level in range(1, len(item) + 1):
			if not self.is_expanded(item[:level]):
				self._request('Expand', path=list(item[:level]))
				expanded = True
		if expanded and self._request('GetProperty', name='animated'):
			time.sleep(_ANIMATION_DURATION)

	def collapse(self, item):
		self._request('Collapse', path=list(item))

	def _child_widget(self, object_name):
		"""Returns the description of a widget of the tree, from its objectName, or None."""
		return next((child for child in self._request('GetChildren') if child['auto_id'] == object_name), None)

	def view(self):
		"""Returns the rectangle where the tree displays its rows, in pixels of the screen."""
		left, top, width, height = self._child_widget('qt_scrollarea_viewport')['rect']
		left = self._rectangle.left + (left - self._left) * self._scale
		top = self._rectangle.top + (top - self._top) * self._scale
		return _rounded_rectangle(left, top, width * self._scale, height * self._scale)

	def scroll_to(self, number, row, view):
		"""
		Scrolls the tree to show a row: the row goes to the middle of the height of the view, and the beginning of its
		text to the left of the view, unless they are already in the view.

		:param number: The number of the row, from 0
		:param row: The Row
		:param view: The rectangle of the view
		:return: False if the tree did not scroll
		"""
		scrolled = False
		if not _is_height_in_view(row, view):
			scrolled = self._scroll(
				'qt_scrollarea_vcontainer', 'verticalScrollMode', (row.top + row.bottom - view.top - view.bottom) / 2.0,
				lambda rows_in_view: number - rows_in_view // 2)
		if not _is_width_in_view(row, view):
			scrolled = self._scroll(
				'qt_scrollarea_hcontainer', 'horizontalScrollMode', row.left - view.left, lambda columns_in_view: 0) or scrolled
		return scrolled

	def _scroll(self, container_name, mode_name, pixels, item_value):
		"""
		Moves a scroll bar of the tree.

		:param container_name: The objectName of the widget that contains the scroll bar
		:param mode_name: The property of the tree that gives the unit of the scroll bar: a pixel, or an item (a row, a
			column)
		:param pixels: The distance, in pixels of the screen, if the unit is a pixel
		:param item_value: The function that gives the new value of the scroll bar from the number of items in the view, if
			the unit is an item
		:return: False if the scroll bar did not move
		"""
		container = self._child_widget(container_name)
		children = [] if container is None else self._server.request('GetChildren', element_id=container['id'])
		scroll_bar = next((child['id'] for child in children if child['control_type'] == 'Slider'), None)
		if scroll_bar is None:
			return False
		value, minimum, maximum, page = (
			self._server.request('GetProperty', element_id=scroll_bar, name=name)
			for name in ('value', 'minimum', 'maximum', 'pageStep'))
		mode = self._request('GetProperty', name=mode_name)
		if mode == 1 or 'Pixel' in str(mode):  # QAbstractItemView.ScrollPerPixel
			new_value = value + int(round(pixels / self._scale))
		else:
			new_value = item_value(page)
		new_value = max(minimum, min(maximum, new_value))
		if new_value == value:
			return False
		self._server.request('SetValue', element_id=scroll_bar, value=new_value)
		return True


def _rounded_rectangle(left, top, width, height):
	return RECT(int(round(left)), int(round(top)), int(round(left + width)), int(round(top + height)))


def _to_pixels(rectangle, screen):
	"""
	Converts a rectangle of Qt to pixels of the screen. Qt counts in pixels without scaling, from the top left corner of
	each screen.

	:param rectangle: [left, top, width, height]
	:param screen: The description of the screen: its geometry ('geom') and its scaling ('dpr')
	"""
	left, top, width, height = rectangle
	(screen_left, screen_top), scale = screen['geom'][:2], screen['dpr']
	return _rounded_rectangle(
		screen_left + (left - screen_left) * scale, screen_top + (top - screen_top) * scale, width * scale, height * scale)


def _find_tree_id(server, wrapper):
	"""
	Returns the identifier, in the Qt server, of a tree found with UI Automation: the tree of the same class that has the
	same rectangle, in the window that has the same name if there are several.
	"""
	rectangle, class_name = wrapper.rectangle(), wrapper.element_info.class_name
	for screen in server.request('GetAppInfo')['screens']:
		found = _find_trees(server, screen, rectangle, class_name)
		if len(found) > 1:
			window_name = wrapper.top_level_parent().element_info.name
			found = [(tree_id, name) for tree_id, name in found if name == window_name] or found
		if len(found) > 1:
			raise qt_server.QtServerError("Several trees of the application have the same rectangle.")
		if found:
			return found[0][0]
	raise qt_server.QtServerError("The Qt server does not find the tree of class '" + str(class_name) + "'.")


def _find_trees(server, screen, rectangle, class_name):
	"""
	Searches the trees of a class that have a rectangle, in the visible windows of the application. Only the widgets that
	touch this rectangle are read.

	:param screen: The screen of the tree: Qt converts the coordinates of a window with the scaling of its screen
	:return: The list of (identifier of the tree, name of its window)
	"""
	found = []
	tolerance = 2 + screen['dpr']  # the coordinates are rounded
	widgets = [(window, window['name']) for window in server.request('GetRoots')]
	while widgets:
		widget, window_name = widgets.pop()
		widget_rectangle = _to_pixels(widget['rect'], screen)
		common_part = _intersection(widget_rectangle, rectangle)
		if not widget['visible'] or common_part.width() <= 0 or common_part.height() <= 0:
			continue
		if widget['control_type'] == 'Tree' and widget['class'] == class_name and all(
				abs(getattr(widget_rectangle, side) - getattr(rectangle, side)) <= tolerance
				for side in ('left', 'top', 'right', 'bottom')):
			found.append((widget['id'], window_name))
		else:
			widgets += [(child, window_name) for child in server.request('GetChildren', element_id=widget['id'])]
	return found


@contextlib.contextmanager
def _server_tree(wrapper, consequence):
	"""
	Connects to the Qt server of the application of a tree during a with statement, and gives the _ServerTree.

	:param wrapper: The wrapper of the tree
	:param consequence: What cannot be done without the server: the beginning of the message of the error
	"""
	try:
		with qt_server.connection(wrapper.element_info.process_id) as server:
			yield _ServerTree(server, wrapper)
	except qt_server.QtServerUnavailable as error:
		raise qt_server.QtServerUnavailable(consequence + " " + str(error)) from error


# ---------------------------------------- the items, for the Player ----------------------------------------

def _search(tree, levels):
	"""
	Returns the items of a tree that match an item path.

	:param tree: A ShownRows or a _ServerTree
	:param levels: The levels of the item path (see parse_item_path)
	:raises _CollapsedItem: if the children of a collapsed item must be read, and the tree is a ShownRows
	"""
	found = []

	def search(parent, depth, unique):
		children = tree.searched_children(parent, unique)
		matches = matching_items(levels[depth], children, [tree.text(child) for child in children])
		for item, _ in matches:
			if depth == len(levels) - 1:
				found.append(item)
			else:
				search(item, depth + 1, unique and len(matches) == 1)

	search(tree.root, 0, True)
	return found


def _items_of_text(tree, parent, text):
	return [item for item in tree.children(parent) if tree.text(item) == text]


def _identity(tree, item):
	"""
	Returns what identifies an item, even if the tree changes: the (text, rank) of its ancestors from the first level, and
	its own one. The rank is the one among the items of the same text that have the same parent.
	"""
	identity = []
	while item != tree.root:
		parent, text = tree.parent(item), tree.text(item)
		identity.append((text, _items_of_text(tree, parent, text).index(item)))
		item = parent
	return identity[::-1]


def _find(tree, identity):
	"""Returns the item of a tree that has an identity, or None."""
	item = tree.root
	for text, rank in identity:
		items = _items_of_text(tree, item, text)
		if rank >= len(items):
			return None
		item = items[rank]
	return item


class QtTreeItem(TreeItem):
	"""
	An item of a tree of Qt, found with find_items. It is searched again in the tree when the tree changed, from its text
	and the ones of its ancestors.
	"""

	def __init__(self, tree, identity, shown=None):
		"""
		:param tree: The wrapper of the tree
		:param identity: The identity of the item (see _identity)
		:param shown: The ShownRows and the item, or None if the item is not displayed
		"""
		super().__init__(tree, None, ITEM_SEPARATOR.join(text for text, _ in identity))
		self._identity = identity
		self._shown = shown

	def text(self):
		"""Returns the text of the item."""
		return self._identity[-1][0]

	def is_expanded(self):
		"""Returns True if the item is expanded."""
		tree = _DisplayedTree(self.element_info)
		number = self._row_number(tree)
		if number is not None:
			return tree.row(number).state == _EXPANDED
		with self._server_item() as (server_tree, item):
			return server_tree.is_expanded(item)

	def expand(self):
		"""Expands the item, and its ancestors."""
		with self._server_item() as (server_tree, item):
			server_tree.expand(item)
		return self

	def collapse(self):
		"""Collapses the item."""
		with self._server_item() as (server_tree, item):
			server_tree.collapse(item)
		return self

	def children(self):
		"""Returns the children of the item, even if it is collapsed."""
		with self._server_item() as (server_tree, item):
			return [QtTreeItem(self.tree, _identity(server_tree, child)) for child in server_tree.children(item)]

	def rectangle(self):
		"""
		Returns the rectangle of the part of the item that is in the view, in pixels of the screen. The tree first expands
		the ancestors of the item, and scrolls to show it.

		:raises RuntimeError: if the item cannot be displayed
		"""
		tree = _DisplayedTree(self.element_info)
		number = self._row_number(tree)
		if number is None:
			with self._server_item() as (server_tree, item):
				server_tree.expand(server_tree.parent(item))
			start = time.perf_counter()
			while number is None:
				if time.perf_counter() - start > _DISPLAY_TIMEOUT:
					raise RuntimeError("The tree does not display the item '" + self.path + "': the application may hide it.")
				time.sleep(0.02)
				with contextlib.suppress(RuntimeError):  # the tree is changing
					number = self._row_number(tree)
		row, view = self._show(tree, number)
		rectangle = _intersection(row, view)
		if rectangle.width() < _MINIMUM_SIZE or rectangle.height() < _MINIMUM_SIZE:
			raise RuntimeError("The item '" + self.path + "' is not visible in its tree: its column may be too narrow.")
		return rectangle

	def click(self, button="left", double=False):
		"""Clicks on the item with the mouse cursor, which moves at once: Qt cannot click on an item without it."""
		self.tree.click_input(button=button, double=double, coords=tuple(self.rectangle().mid_point()), absolute=True)
		return self

	def _row_number(self, tree):
		"""
		Returns the number of the row of the item, from 0, or None if the item is not displayed. The rows are read again if
		the tree changed since the last time.
		"""
		if self._shown is None or not self._shown[0].still_shows(tree, self._shown[1]):
			rows = tree.rows()
			item = _find(rows, self._identity)
			self._shown = None if item is None else (rows, item)
		return None if self._shown is None else self._shown[1] - 1

	def _show(self, tree, number):
		"""
		Scrolls the tree if the row of the item is out of the view, or near an edge where a scroll bar may hide it: only the
		Qt server knows the scroll bars.

		:return: The Row, and the rectangle of the view
		"""
		row, view = tree.row(number), tree.view()
		margin = max(_SCROLL_BAR_SIZE, row.bottom - row.top)
		if _is_height_in_view(row, view, margin) and _is_width_in_view(row, view, margin):
			return row, view
		consequence = "The item '" + self.path + "' is out of the view: the Qt server is needed to scroll its tree."
		try:
			with _server_tree(self.tree, consequence) as server_tree:
				view = server_tree.view()
				for _ in range(_MAX_SCROLLS):
					if _is_height_in_view(row, view) and _is_width_in_view(row, view) or \
							not server_tree.scroll_to(number, row, view):
						break
					row, view = tree.row(number), server_tree.view()
		except qt_server.QtServerError:
			if _intersection(row, view).height() * 2 < row.bottom - row.top or not _is_width_in_view(row, view):
				raise
		return row, view

	@contextlib.contextmanager
	def _server_item(self):
		"""Connects to the Qt server during a with statement, and gives the _ServerTree and the item of this tree."""
		with _server_tree(self.tree, "The Qt server is needed for the item '" + self.path + "'.") as server_tree:
			item = _find(server_tree, self._identity)
			if item is None:
				raise RuntimeError("The item '" + self.path + "' is not in its tree any more.")
			yield server_tree, item


def find_items(wrapper, item):
	"""
	Returns the items of a tree of Qt that match an item path.

	They are searched among the rows that the tree displays. If an item of the path is collapsed, they are searched again in
	the whole tree with the Qt server, without expanding it (except an item whose children are not created yet, see
	_ServerTree.searched_children).

	:param wrapper: The wrapper of the tree
	:param item: The item path (see parse_item_path)
	:return: The QtTreeItem objects of the items, in the order of the tree
	:raises ValueError: if the item path is not valid, or if the Qt server is needed and cannot be loaded in the application
	"""
	levels = parse_item_path(item)
	rows = _DisplayedTree(wrapper.element_info).rows()
	try:
		return [QtTreeItem(wrapper, _identity(rows, found), (rows, found)) for found in _search(rows, levels)]
	except _CollapsedItem as error:
		consequence = "The item '" + str(error) + "' is collapsed: the Qt server is needed to read its children."
	with _server_tree(wrapper, consequence) as server_tree:
		return [QtTreeItem(wrapper, _identity(server_tree, found)) for found in _search(server_tree, levels)]
