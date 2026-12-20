# -*- coding: utf-8 -*-
"""
The backends of Pywinauto Recorder: the operations that depend on the backend of pywinauto used to find the elements.

The Recorder and the Player do not call the backend of pywinauto directly: they call a Backend object, given by
get_backend or by backend_of, which finds the element under a point, gives the entry (name||type) of an element in
the paths, finds the windows and the elements that match an entry, creates the wrappers, checks that an element still
exists, and connects to the process of an element to wait until it is ready. The rest of Pywinauto Recorder (the syntax
of the paths, their comparison, the strategies of the Recorder, the actions of the Player) does not depend on the
backend.

Two backends are implemented:

* 'uia', the default backend: UI Automation, as before. Its implementation makes the same calls to pywinauto as
  Pywinauto Recorder did before this module.
* 'win32': the windows of Windows, read with the API of Windows. The type in the entry of an element is the
  "friendly" class of pywinauto (TreeView, Edit, CheckBox, Dialog...), or the class of the window when pywinauto does
  not know it, like MMCMainFrame. The control type of win32 is never read: it is empty except for WinForms, and reading
  it sends a message to the window with a block of memory in the application, which blocks if the application hangs.

The wrappers given by a backend have the interface of the wrappers of pywinauto (rectangle, parent, top_level_parent,
element_info...), and their rectangles are in pixels of the screen.

The items of a tree view of win32 are not windows, so not elements of the paths: the argument item= of the Player
designates them with an item path (see parse_item_path), and Backend.find_items gives them as TreeItem objects.
"""

import ctypes
from ctypes import wintypes
import re
import pywinauto
from pywinauto import findwindows
from pywinauto.controls.uiawrapper import UIAWrapper
from pywinauto.controls.hwndwrapper import HwndWrapper
from pywinauto.windows.win32_element_info import HwndElementInfo
from pywinauto.windows.win32structures import RECT
import win32gui


__all__ = ['DEFAULT_BACKEND', 'Backend', 'UIABackend', 'Win32Backend', 'Win32ElementInfo', 'TreeItem', 'get_backend',
           'backend_of', 'backend_names', 'parse_item_path']

DEFAULT_BACKEND = 'uia'
"""The name of the backend used when no backend is given."""

_GA_PARENT, _GA_ROOT = 1, 2
"""The flags of GetAncestor: the parent window (never the owner), and the top level window."""

_CWP_SKIPINVISIBLE, _CWP_SKIPTRANSPARENT = 0x0001, 0x0004
"""The flags of ChildWindowFromPointEx: the hidden windows and the transparent windows are skipped."""

_get_ancestor_function = None


def _name_criteria(name, name_re):
	"""
	Returns the criteria of pywinauto for the name of the elements searched: name_re if it is given, else name if it is
	given.
	"""
	if name_re is not None:
		return {'name_re': name_re}
	if name is not None:
		return {'name': name}
	return {}


def _get_ancestor(handle, flag):
	"""
	Returns the handle of an ancestor of a window, with GetAncestor of Windows.

	:param handle: The handle of the window
	:param flag: _GA_PARENT for its parent, or _GA_ROOT for its top level window
	:return: The handle of the ancestor, or 0 if the window has none
	"""
	global _get_ancestor_function
	if _get_ancestor_function is None:
		# A library object of its own: the argument types of the functions shared with pywinauto are not changed
		function = ctypes.WinDLL('user32').GetAncestor
		function.argtypes = (wintypes.HWND, wintypes.UINT)
		function.restype = wintypes.HWND
		_get_ancestor_function = function
	return _get_ancestor_function(handle, flag) or 0


class Win32ElementInfo(HwndElementInfo):
	"""
	The element_info of a window for the win32 backend of Pywinauto Recorder: its parent is the window that contains it,
	never its owner.

	The parent given by HwndElementInfo is the owner of a top level window, like the main window of a dialog box
	(GetParent). The path of an element of the dialog box would then begin with the main window, where the element is
	not searched, because the dialog box is a top level window. Here, the parent of a top level window is the desktop,
	as with UI Automation: wrapper.parent() and wrapper.top_level_parent() give the windows where the elements are
	searched.
	"""

	@property
	def parent(self):
		"""Returns the window that contains this window (the desktop for a top level window), or None for the desktop."""
		handle = _get_ancestor(self.handle, _GA_PARENT)
		if handle and handle != self.handle:
			return Win32ElementInfo(handle)
		return None


ITEM_SEPARATOR = "\\"
"""The separator of the levels of an item path, like r"*\\Network adapters\\Intel(R) Ethernet Connection I219-LM"."""

_ITEM_INDEX = re.compile(r"^(.*)#\[(\d+)\]$")
_REGEX_PREFIX = "RegEx: "


def parse_item_path(item):
	"""
	Returns the levels of an item path: the path of an item of a tree view, like
	r"*\\Network adapters\\Intel(R) Ethernet Connection I219-LM".

	The levels are the texts of the item and of its ancestors, from the root, separated by ITEM_SEPARATOR:

	* '*' designates any item: as the first level, it designates the root whatever its text, like the name of the
	  computer, the root of the Device Manager;
	* a level that begins with 'RegEx: ' is a regular expression that must match the beginning of the text, as in the
	  entries of the paths;
	* any other level is the text of the item, compared exactly;
	* #[n] at the end of a level designates the n-th item, from 0, among the items of the level that match it.

	:param item: The item path
	:return: The list of the levels: (text of the level, compiled regular expression or None, index or None)
	:raises ValueError: if the item path is empty, or if a regular expression is not valid
	"""
	if not isinstance(item, str) or not item:
		raise ValueError("The item path " + repr(item) + " is not a non-empty string.")
	levels = []
	for level in item.split(ITEM_SEPARATOR):
		index = None
		match = _ITEM_INDEX.match(level)
		if match:
			level, index = match.group(1), int(match.group(2))
		if level.startswith(_REGEX_PREFIX):
			try:
				pattern = re.compile(level[len(_REGEX_PREFIX):])
			except re.error as e:
				raise ValueError("The regular expression of the level '" + level + "' of the item path '" + item +
				                 "' is not valid: " + str(e)) from None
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


class TreeItem(object):
	"""
	An item of a tree view of win32, found with an item path (see parse_item_path and Backend.find_items).

	The items of a tree view are not windows, so not elements of the paths. A TreeItem has the interface of a wrapper
	that the Player uses: rectangle() in pixels of the screen, is_enabled(), is_visible(), click(), parent(),
	top_level_parent(), and the backend, the element_info and the handle of its tree view. The other attributes are the
	ones of the item of pywinauto: text(), expand(), collapse(), select(), is_expanded(), children()...
	"""

	def __init__(self, tree, item, path):
		self.tree = tree
		"""The wrapper of the tree view."""
		self.item = item
		"""The item of pywinauto (common_controls._treeview_element)."""
		self.path = path
		"""The texts of the item and of its ancestors, from the root, separated by ITEM_SEPARATOR."""
		self.backend = tree.backend
		self.element_info = tree.element_info
		self.handle = tree.handle

	def __getattr__(self, name):
		# Called only for the attributes that a TreeItem does not have: those of the item of pywinauto
		if name in ('tree', 'item') or name.startswith('__'):
			raise AttributeError(name)
		return getattr(self.item, name)

	def __repr__(self):
		return "<TreeItem " + repr(self.path) + ">"

	def rectangle(self):
		"""
		Returns the rectangle of the text of the item, in pixels of the screen. The tree view first scrolls to show the
		item, and expands its ancestors.

		:raises RuntimeError: if the item is not visible after that
		"""
		self.item.ensure_visible()
		rect = self.item.client_rect()  # in the coordinates of the client area of the tree view
		if rect is None:
			raise RuntimeError("The item '" + self.path + "' is not visible in its tree view.")
		left, top = win32gui.ClientToScreen(self.handle, (rect.left, rect.top))
		right, bottom = win32gui.ClientToScreen(self.handle, (rect.right, rect.bottom))
		return RECT(left, top, right, bottom)

	def is_enabled(self):
		return self.tree.is_enabled()

	def is_visible(self):
		return self.tree.is_visible()

	def click(self, button="left", double=False):
		"""Clicks on the item with messages, without moving the mouse cursor."""
		self.item.click(button=button, double=double)
		return self

	def parent(self):
		"""Returns the wrapper of the parent of the tree view: the item is in the tree view, not in its parent."""
		return self.tree.parent()

	def top_level_parent(self):
		return self.tree.top_level_parent()


class Backend(object):
	"""
	The operations of Pywinauto Recorder that depend on the backend of pywinauto.

	The wrappers given by a backend have the interface of the wrappers of pywinauto, with rectangles in pixels of the
	screen.
	"""

	name = None
	"""The name of the backend in pywinauto: 'uia' or 'win32'."""

	def __init__(self):
		self.desktop = pywinauto.Desktop(backend=self.name, allow_magic_lookup=False)
		"""The desktop of pywinauto for this backend."""

	def __repr__(self):
		return "<Backend " + repr(self.name) + ">"

	def from_point(self, x, y):
		"""
		Returns the element at a point of the screen.

		:param x: The x coordinate of the point, in pixels of the screen
		:param y: The y coordinate of the point, in pixels of the screen
		:return: The wrapper of the element, or None if there is none
		"""
		return self.desktop.from_point(x, y)

	def wrap(self, element_info):
		"""Returns the wrapper of an element_info of this backend."""
		raise NotImplementedError()

	def entry_name(self, element_info):
		"""Returns the name of an element in its entry (the part before '||'), or None if the element vanished."""
		return element_info.name

	def entry_type(self, element_info):
		"""Returns the type of an element in its entry (the part after '||'), or None if the element vanished."""
		raise NotImplementedError()

	def find_windows(self, name=None, name_re=None, entry_type=None, handle=None):
		"""
		Returns the top level windows that match the first entry of a path, visible or not, enabled or not.

		:param name: The name of the windows, or None
		:param name_re: A regular expression that the name of the windows must match, or None. When it is given, name
			is not used.
		:param entry_type: The type of the windows in their entry, or None for any type
		:param handle: The handle of the window, or None: when it is given, the other criteria are not used
		:return: The wrappers of the windows
		"""
		raise NotImplementedError()

	def find_elements(self, name=None, name_re=None, entry_type=None, parent=None, top_level_only=True):
		"""
		Returns the visible elements that match an entry of a path.

		:param name: The name of the elements, or None
		:param name_re: A regular expression that the name of the elements must match, or None. When it is given, name
			is not used.
		:param entry_type: The type of the elements in their entry, or None for any type
		:param parent: The wrapper or the element_info of the element whose descendants are searched, or None
		:param top_level_only: True to search the top level windows, False to search the descendants of parent
		:return: The element_info objects of the elements
		"""
		raise NotImplementedError()

	def keeps_parent_path(self, element_info):
		"""
		Returns True if the path of the parent of an element can be kept for the next element of the same parent (see
		core.get_element_info_path), False to compute it again.
		"""
		raise NotImplementedError()

	def exists(self, element_info):
		"""Returns True if an element still exists: the Player checks it before searching among its descendants."""
		raise NotImplementedError()

	def find_items(self, wrapper, item):
		"""
		Returns the items of an element, like a tree view, that match an item path (see parse_item_path).

		:param wrapper: The wrapper of the element
		:param item: The item path
		:return: The TreeItem objects of the items, in the order of the tree
		:raises ValueError: if the backend, or the element, has no items, or if the item path is not valid
		"""
		raise ValueError(
			"item= designates the items of the tree views of the backend win32. With the backend '" + self.name +
			"', the items of a tree are elements, designated by their path, like '*->Network adapters||TreeItem'.")

	def process_id(self, element_info):
		"""Returns the id of the process of an element."""
		return element_info.process_id

	def application_of(self, wrapper):
		"""
		Returns an Application of pywinauto, of this backend, connected to the process of an element: it is used to wait
		until the element is ready.

		:param wrapper: The wrapper of the element
		:return: The Application object
		"""
		app = pywinauto.Application(backend=self.name, allow_magic_lookup=False)
		app.connect(pid=self.process_id(wrapper.element_info))
		return app


class UIABackend(Backend):
	"""
	The backend 'uia': UI Automation. It calls pywinauto as Pywinauto Recorder did before the backends.

	The type in the entry of an element is its control type: Button, Edit, Window...
	"""

	name = 'uia'

	def wrap(self, element_info):
		return UIAWrapper(element_info)

	def entry_type(self, element_info):
		return element_info.control_type

	def find_windows(self, name=None, name_re=None, entry_type=None, handle=None):
		if name_re is not None:
			return self.desktop.windows(name_re=name_re, control_type=entry_type, active_only=False, handle=handle)
		return self.desktop.windows(name=name, control_type=entry_type, active_only=False, handle=handle)

	def find_elements(self, name=None, name_re=None, entry_type=None, parent=None, top_level_only=True):
		criteria = dict(backend=self.name, visible=True, parent=parent, top_level_only=top_level_only)
		criteria.update(_name_criteria(name, name_re))
		if entry_type is not None:
			criteria['control_type'] = entry_type
		return findwindows.find_elements(**criteria)

	def keeps_parent_path(self, element_info):
		# The path is computed again for a parent without automation id
		return element_info.auto_id not in [None, '']

	def exists(self, element_info):
		# UI Automation gives None as the control type of an element that vanished. Pywinauto would emit a warning,
		# "Can't get elements due to COM error", and find no element among its descendants.
		try:
			return element_info.control_type is not None
		except Exception:
			return False


class Win32Backend(Backend):
	"""
	The backend 'win32': the windows of Windows, read with the API of Windows.

	The type in the entry of an element is the "friendly" class of pywinauto: TreeView, Edit, CheckBox, Button, Dialog
	(for the class #32770)..., or the class of the window when pywinauto does not know it, like MMCMainFrame. The name
	of an element is the text of its window: the content of an edit box, the title of a top level window.
	"""

	name = 'win32'

	def from_point(self, x, y):
		# WindowFromPoint gives the deepest visible and enabled window at the point, but neither a disabled window nor a
		# static text: its parent is given. The child at the point is then searched in the window found, and so on.
		# HwndElementInfo.from_point gives the screen coordinates to ChildWindowFromPoint, which needs the coordinates
		# of the client area of the window: it can give a child far from the point.
		handle = win32gui.WindowFromPoint((x, y))
		if not handle:
			return None
		while True:
			try:
				child = win32gui.ChildWindowFromPointEx(
					handle, win32gui.ScreenToClient(handle, (x, y)), _CWP_SKIPINVISIBLE | _CWP_SKIPTRANSPARENT)
			except Exception:
				break  # the window has been destroyed in the meantime
			if not child or child == handle:
				break
			handle = child
		return self.wrap(Win32ElementInfo(handle))

	def wrap(self, element_info):
		"""
		Returns the wrapper of a window: an HwndWrapper, or a wrapper of a class of pywinauto for this class of window
		(ButtonWrapper, TreeViewWrapper...).

		:raises InvalidWindowHandle: if the window no longer exists
		"""
		if not isinstance(element_info, Win32ElementInfo):
			element_info = Win32ElementInfo(element_info.handle)
		return HwndWrapper(element_info)

	def entry_type(self, element_info):
		try:
			wrapper = self.wrap(element_info)
		except Exception:
			return None  # the window has been destroyed (InvalidWindowHandle)
		return self._entry_type_of(wrapper)

	@staticmethod
	def _entry_type_of(wrapper):
		# A wrapper of the class of the window gives the friendly class (a checkbox is a Button window, for example)
		return wrapper.friendly_class_name()

	def _wrap_existing_windows(self, element_infos):
		"""Returns the wrappers of the windows that still exist, in the same order."""
		wrappers = []
		for element_info in element_infos:
			try:
				wrappers.append(self.wrap(element_info))
			except Exception:
				pass  # the window has been destroyed since the search (InvalidWindowHandle)
		return wrappers

	def find_windows(self, name=None, name_re=None, entry_type=None, handle=None):
		# The control type of win32 is never given to pywinauto: it would be read for each window. The windows are
		# searched visible or not, enabled or not, as with UI Automation.
		criteria = dict(active_only=False, handle=handle, backend=self.name, top_level_only=True)
		criteria.update(_name_criteria(name, name_re))
		windows = self._wrap_existing_windows(findwindows.find_elements(**criteria))
		if entry_type is None or handle is not None:
			return windows  # the window of the handle, whatever its type, as with UI Automation
		return [window for window in windows if self._entry_type_of(window) == entry_type]

	def find_elements(self, name=None, name_re=None, entry_type=None, parent=None, top_level_only=True):
		criteria = dict(backend=self.name, visible=True, parent=parent, top_level_only=top_level_only)
		criteria.update(_name_criteria(name, name_re))
		element_infos = [Win32ElementInfo(element_info.handle) for element_info in findwindows.find_elements(**criteria)]
		if entry_type is None:
			return element_infos
		return [wrapper.element_info for wrapper in self._wrap_existing_windows(element_infos)
		        if self._entry_type_of(wrapper) == entry_type]

	def keeps_parent_path(self, element_info):
		# The names and the classes of the windows are read again: they are read without UI Automation, and the title of
		# a window may have changed since the last path
		return False

	def exists(self, element_info):
		try:
			return bool(win32gui.IsWindow(element_info.handle))
		except Exception:
			return False

	def find_items(self, wrapper, item):
		"""
		Returns the items of a tree view that match an item path (see parse_item_path).

		The items of the path are expanded to read their children, as TreeViewWrapper.get_item of pywinauto does: some
		tree views create the children of an item when it is expanded. The texts of the items are read with a block of
		memory in the application: a 64-bit application needs a 64-bit Python.
		"""
		if not callable(getattr(wrapper, 'roots', None)):
			element_type = getattr(wrapper, 'friendly_class_name', lambda: type(wrapper).__name__)()
			raise ValueError(
				"item= designates an item of a tree view, but the element is a '" + element_type + "', not a 'TreeView'.")
		levels = parse_item_path(item)
		found = []

		def search(candidates, depth, texts):
			level = levels[depth]
			matches = []
			for candidate in candidates:
				text = candidate.text()
				if _item_level_matches(level, text):
					matches.append((candidate, text))
			index = level[2]
			if index is not None:
				matches = matches[index:index + 1]
			for candidate, text in matches:
				if depth == len(levels) - 1:
					found.append(TreeItem(wrapper, candidate, ITEM_SEPARATOR.join(texts + [text])))
				else:
					candidate.expand()
					search(candidate.children(), depth + 1, texts + [text])

		search(wrapper.roots(), 0, [])
		return found


_backends = {backend.name: backend for backend in (UIABackend(), Win32Backend())}


def backend_names():
	"""Returns the names of the backends of Pywinauto Recorder, the default backend first."""
	return [DEFAULT_BACKEND] + sorted(name for name in _backends if name != DEFAULT_BACKEND)


def get_backend(name=None):
	"""
	Returns a backend of Pywinauto Recorder.

	:param name: The name of the backend ('uia' or 'win32'), or None for the default backend (DEFAULT_BACKEND)
	:return: The Backend object
	:raises ValueError: if there is no backend of this name
	"""
	if name is None:
		name = DEFAULT_BACKEND
	try:
		return _backends[name]
	except (KeyError, TypeError):
		raise ValueError(
			"The backend '" + str(name) + "' does not exist: the backends are " +
			", ".join("'" + backend_name + "'" for backend_name in backend_names()) + ".") from None


def backend_of(element):
	"""
	Returns the backend of an element.

	:param element: The wrapper of the element, given by pywinauto or by a backend, or its element_info
	:return: The backend of pywinauto of the element, or the default backend if it is not a backend of Pywinauto Recorder
	"""
	name = getattr(getattr(element, 'backend', None), 'name', None)
	if isinstance(name, str) and name in _backends:
		return _backends[name]
	if isinstance(element, HwndElementInfo):
		return _backends['win32']
	return get_backend()
