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
  not know it, like MMCMainFrame, without the parts that change from one run of the application to the next (see
  stable_class_name). The control type of win32 is never read: it is empty except for WinForms, and reading it sends a
  message to the window with a block of memory in the application, which blocks if the application hangs.

The wrappers given by a backend have the interface of the wrappers of pywinauto (rectangle, parent, top_level_parent,
element_info...), and their rectangles are in pixels of the screen.

The items of a tree view of win32 are not windows, so not elements of the paths: the argument item= of the Player
designates them with an item path (see parse_item_path), Backend.find_items gives them as TreeItem objects, and
Backend.item_from_point gives the Recorder the item under the mouse cursor.
"""

import ctypes
from ctypes import wintypes
from collections import namedtuple
import re
import time
import pywinauto
from pywinauto import findwindows
from pywinauto.controls.uiawrapper import UIAWrapper
from pywinauto.controls.hwndwrapper import HwndWrapper
from pywinauto.handleprops import is64bitprocess
from pywinauto.sysinfo import is_x64_Python
from pywinauto.windows.remote_memory_block import RemoteMemoryBlock
from pywinauto.windows.win32_element_info import HwndElementInfo
from pywinauto.windows.win32structures import RECT
import win32gui
import win32process


__all__ = ['DEFAULT_BACKEND', 'Backend', 'UIABackend', 'Win32Backend', 'Win32ElementInfo', 'TreeItem', 'ItemAtPoint',
           'get_backend', 'backend_of', 'backend_names', 'parse_item_path', 'recorded_item_path', 'stable_class_name']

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


_VOLATILE_CLASSES = (
	(re.compile(r"Afx:"), "Afx"),
	(re.compile(r"ATL:"), "ATL"),
	(re.compile(r"HwndWrapper\["), "HwndWrapper"),
	(re.compile(r"(WindowsForms\d+\..+?)\.app\."), None),
)
"""
The classes of windows whose name changes from one run of the application to the next, and their stable name (None:
the first group of the regular expression):

* MFC: Afx:<module>:<style>:<cursor>:<brush>:<icon>, like Afx:00400000:8:00010003:00000000:00000000;
* ATL: ATL:<address of the procedure of the window>, like ATL:00007FF8A1B2C3D0;
* WPF: HwndWrapper[<application>;;<GUID>];
* WinForms: WindowsForms10.<class>.app.<application domain>, like WindowsForms10.Window.8.app.0.141b42a_r6_ad1.
"""


def stable_class_name(class_name):
	"""
	Returns the class of a window without the parts that change from one run of the application to the next (see
	_VOLATILE_CLASSES): 'Afx' for 'Afx:00400000:8:00010003:00000000:00000000', for example. The paths written by the
	Recorder are then found again by the next runs of the application.

	:param class_name: The class of the window, or its friendly class given by pywinauto
	:return: The stable name of the class, or the class itself
	"""
	for pattern, stable_name in _VOLATILE_CLASSES:
		match = pattern.match(class_name)
		if match:
			return stable_name or match.group(1)
	return class_name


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


def _regex_character(character):
	"""
	Returns a character in a regular expression of an item path, which cannot have a backslash: it is the separator of
	the levels. A special character is put in a set, like '[.]'; '\\', '^' and '[' cannot be: '.' replaces them.
	"""
	if character in '\\^[':
		return '.'
	if character in '.$*+?{}]|()':
		return '[' + character + ']'
	return character


def _item_level(text):
	"""
	Returns the level of an item path that designates the items of a text (see parse_item_path): the text itself, or a
	regular expression when the text would be read otherwise, like '*', a text with ITEM_SEPARATOR, a text that ends
	with #[n], or an empty text.

	:param text: The text of the item
	:return: (the level, the level as parse_item_path returns it)
	"""
	if not text or text == '*' or ITEM_SEPARATOR in text or text.startswith(_REGEX_PREFIX) or _ITEM_INDEX.match(text):
		expression = ''.join(_regex_character(character) for character in text) + '$'
		return _REGEX_PREFIX + expression, (_REGEX_PREFIX + expression, re.compile(expression), None)
	return text, (text, None, None)


_MAX_ITEMS = 100000
"""
The maximum number of items read in a level of a tree view, and of levels: a tree view that is changing is not read
forever.
"""


def recorded_item_path(tree, item):
	"""
	Returns the item path of an item of a tree view, as the Recorder writes it (see parse_item_path): the texts of the
	item and of its ancestors, from the root, separated by ITEM_SEPARATOR, with:

	* '*' for the root of a tree view that has a single root, like the name of the computer in the Device Manager: the
	  script works on the other computers;
	* #[n] after a level that designates several items of the same parent, like 2 monitors of the same model.

	:param tree: The tree view: an object with the methods parent(item), children(item), which gives the roots for the
		item 0, and text(item), like _Win32TreeView
	:param item: The item
	:return: The item path
	"""
	levels = []
	while item and len(levels) < _MAX_ITEMS:
		parent = tree.parent(item)
		siblings = tree.children(parent)
		texts = [tree.text(sibling) for sibling in siblings]
		if not parent and siblings == [item]:
			levels.append('*')
		else:
			text = texts[siblings.index(item)] if item in siblings else tree.text(item)
			level, parsed_level = _item_level(text)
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
recorded_item_path), the rectangle of its text in pixels of the screen, and exact=True when the point is not on the
text or on the icon of the item, but on the button that expands it or on its check box for example: a click there does
not do what a click on the text does, so the Recorder writes its position."""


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


_TVM_GETITEMRECT, _TVM_GETNEXTITEM, _TVM_HITTEST, _TVM_GETITEMW = 0x1104, 0x110A, 0x1111, 0x113E
"""The messages of a tree view: the rectangle of an item, an item next to another one, the item at a point, an item."""
_TVGN_ROOT, _TVGN_NEXT, _TVGN_PARENT, _TVGN_CHILD = 0, 1, 3, 4
"""The relations of TVM_GETNEXTITEM: the first root, the next sibling, the parent, and the first child of an item."""
_TVIF_TEXT, _TVIF_HANDLE = 0x0001, 0x0010
"""The members of TVITEMW read by TVM_GETITEMW: the text of the item given by its handle."""
_TVHT_ONITEMICON, _TVHT_ONITEMLABEL, _TVHT_ONITEMINDENT = 0x02, 0x04, 0x08
_TVHT_ONITEMBUTTON, _TVHT_ONITEMRIGHT, _TVHT_ONITEMSTATEICON = 0x10, 0x20, 0x40
"""
The places of a point on the line of an item, given by TVM_HITTEST: its icon, its text, the indentation on its left,
the button that expands it, the space on its right, and its check box.
"""
_TVHT_ON_THE_LINE = (_TVHT_ONITEMICON | _TVHT_ONITEMLABEL | _TVHT_ONITEMINDENT | _TVHT_ONITEMBUTTON |
                     _TVHT_ONITEMRIGHT | _TVHT_ONITEMSTATEICON)
_SMTO_ABORTIFHUNG = 0x0002
_MESSAGE_TIMEOUT = 1000
"""The time in milliseconds after which a tree view that does not answer a message is given up."""
_MEMORY_SIZE, _TEXT_OFFSET, _TEXT_LENGTH = 4096, 64, 1024
"""
The size of the block of memory written in the application, the offset of the text of an item in it, after the
structure, and the maximum length of the text read.
"""
_ITEM_PATH_LIFETIME = 1.0
"""The time in seconds during which the item path of the item under the mouse cursor is not read again."""


class _TVHITTESTINFO64(ctypes.Structure):
	"""TVHITTESTINFO of a 64-bit application: the point, in the client area, and the place and the item found there."""
	_fields_ = [('x', ctypes.c_int32), ('y', ctypes.c_int32), ('flags', ctypes.c_uint32), ('item', ctypes.c_uint64)]


class _TVHITTESTINFO32(ctypes.Structure):
	"""TVHITTESTINFO of a 32-bit application."""
	_fields_ = [('x', ctypes.c_int32), ('y', ctypes.c_int32), ('flags', ctypes.c_uint32), ('item', ctypes.c_uint32)]


class _TVITEMW64(ctypes.Structure):
	"""TVITEMW of a 64-bit application: the handles and the address of the text have 64 bits."""
	_fields_ = [
		('mask', ctypes.c_uint32), ('item', ctypes.c_uint64), ('state', ctypes.c_uint32),
		('state_mask', ctypes.c_uint32), ('text', ctypes.c_uint64), ('text_max', ctypes.c_int32),
		('image', ctypes.c_int32), ('selected_image', ctypes.c_int32), ('children', ctypes.c_int32),
		('param', ctypes.c_uint64)]


class _TVITEMW32(ctypes.Structure):
	"""TVITEMW of a 32-bit application."""
	_fields_ = [
		('mask', ctypes.c_uint32), ('item', ctypes.c_uint32), ('state', ctypes.c_uint32),
		('state_mask', ctypes.c_uint32), ('text', ctypes.c_uint32), ('text_max', ctypes.c_int32),
		('image', ctypes.c_int32), ('selected_image', ctypes.c_int32), ('children', ctypes.c_int32),
		('param', ctypes.c_uint32)]


_send_message_timeout_function = None


def _send_message_timeout(handle, message, wparam, lparam):
	"""
	Sends a message to a window with SendMessageTimeout of Windows, which gives up after _MESSAGE_TIMEOUT, or at once if
	the application hangs.

	:return: The result of the message
	:raises RuntimeError: if the window does not answer, or no longer exists
	"""
	global _send_message_timeout_function
	if _send_message_timeout_function is None:
		# A library object of its own: the argument types of the functions shared with pywinauto are not changed
		function = ctypes.WinDLL('user32').SendMessageTimeoutW
		function.argtypes = (
			wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM, wintypes.UINT, wintypes.UINT,
			ctypes.POINTER(ctypes.c_size_t))
		function.restype = ctypes.c_ssize_t
		_send_message_timeout_function = function
	result = ctypes.c_size_t()
	if not _send_message_timeout_function(
			handle, message, wparam, lparam, _SMTO_ABORTIFHUNG, _MESSAGE_TIMEOUT, ctypes.byref(result)):
		raise RuntimeError("The window " + str(handle) + " does not answer the message " + hex(message) + ".")
	return result.value


class _Win32TreeView(object):
	"""
	A tree view of win32 whose items are read by the Recorder and by its tooltip: the item at a point, its parent, its
	siblings, its text and its rectangle.

	The messages are sent with a timeout (see _send_message_timeout): an application that hangs does not block the
	Recorder, whereas the items of pywinauto send messages without timeout. The structures given to the messages are
	written in a block of memory of the application, with the layout of its bitness: a 64-bit application needs a 64-bit
	Python. Use it in a with statement: the block of memory is freed at the end.
	"""

	def __init__(self, handle):
		self.handle = handle
		"""The handle of the tree view (RemoteMemoryBlock uses it to open the process of the application)."""
		self._memory = None
		self._is_64_bit = None

	def __enter__(self):
		return self

	def __exit__(self, exc_type, exc_value, exc_traceback):
		self.close()

	def close(self):
		"""Frees the block of memory written in the application."""
		memory, self._memory = self._memory, None
		if memory is not None:
			memory.CleanUp()

	def _is_64_bit_application(self):
		if self._is_64_bit is None:
			process_id = win32process.GetWindowThreadProcessId(self.handle)[1]
			is_64_bit = is64bitprocess(process_id)
			if is_64_bit and not is_x64_Python():
				raise RuntimeError("The items of a 64-bit application cannot be read with a 32-bit Python.")
			self._is_64_bit = is_64_bit
		return self._is_64_bit

	def _send(self, message, wparam=0, lparam=0):
		result = _send_message_timeout(self.handle, message, wparam, lparam)
		# The handles of the items of a 32-bit application have 32 bits
		return result if self._is_64_bit_application() else result & 0xFFFFFFFF

	def _memory_block(self):
		if self._memory is None:
			self._memory = RemoteMemoryBlock(self, size=_MEMORY_SIZE)
		return self._memory

	def item_at(self, x, y):
		"""
		Returns the item at a point of the screen (TVM_HITTEST).

		:return: (the handle of the item, 0 if there is none; the place of the point, TVHT_ONITEMLABEL for example)
		"""
		info = (_TVHITTESTINFO64 if self._is_64_bit_application() else _TVHITTESTINFO32)()
		info.x, info.y = win32gui.ScreenToClient(self.handle, (x, y))
		memory = self._memory_block()
		memory.Write(info)
		item = self._send(_TVM_HITTEST, 0, memory.Address())
		memory.Read(info)
		return item, info.flags

	def _next_item(self, relation, item=0):
		return self._send(_TVM_GETNEXTITEM, relation, item)

	def parent(self, item):
		"""Returns the parent of an item, 0 for a root."""
		return self._next_item(_TVGN_PARENT, item)

	def children(self, item):
		"""Returns the children of an item, or the roots for the item 0: the items created, even if it is collapsed."""
		children = []
		child = self._next_item(_TVGN_CHILD, item) if item else self._next_item(_TVGN_ROOT)
		while child and len(children) < _MAX_ITEMS:
			children.append(child)
			child = self._next_item(_TVGN_NEXT, child)
		return children

	def text(self, item):
		"""Returns the text of an item (TVM_GETITEMW)."""
		memory = self._memory_block()
		info = (_TVITEMW64 if self._is_64_bit_application() else _TVITEMW32)()
		info.mask = _TVIF_TEXT | _TVIF_HANDLE
		info.item = item
		info.text = memory.Address() + _TEXT_OFFSET
		info.text_max = _TEXT_LENGTH
		memory.Write(info)
		if not self._send(_TVM_GETITEMW, 0, memory.Address()):
			raise RuntimeError("The text of the item " + str(item) + " cannot be read.")
		memory.Read(info)  # the tree view may give the address of its own copy of the text
		text = ctypes.create_unicode_buffer(_TEXT_LENGTH)
		memory.Read(text, info.text)
		return text.value

	def rectangle(self, item):
		"""Returns the rectangle of the text of an item in pixels of the screen, or None if it is not visible."""
		memory = self._memory_block()
		rect = (ctypes.c_int32 * 4)()  # the handle of the item is given in its first bytes
		(ctypes.c_uint64 if self._is_64_bit_application() else ctypes.c_uint32).from_buffer(rect).value = item
		memory.Write(rect)
		if not self._send(_TVM_GETITEMRECT, 1, memory.Address()):  # 1: the rectangle of the text only
			return None
		memory.Read(rect)
		left, top = win32gui.ClientToScreen(self.handle, (rect[0], rect[1]))
		right, bottom = win32gui.ClientToScreen(self.handle, (rect[2], rect[3]))
		return RECT(left, top, right, bottom)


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

	def recorded_entry_name(self, element_info):
		"""
		Returns the name of an element in the entries written by the Recorder (see core.get_wrapper_path): its name, or
		a regular expression that matches any name, 'RegEx: .*', when its name is a content that changes, like the text
		of an edit box of win32. The searches compare the entries with entry_name, the name itself.
		"""
		return self.entry_name(element_info)

	def entry_type(self, element_info):
		"""Returns the type of an element in its entry (the part after '||'), or None if the element vanished."""
		raise NotImplementedError()

	def item_from_point(self, wrapper, x, y):
		"""
		Returns the item of an element at a point of the screen, like the item of a tree view of win32 under the mouse
		cursor: the Recorder records it with the argument item= of the Player.

		:param wrapper: The wrapper of the element at the point
		:param x: The x coordinate of the point, in pixels of the screen
		:param y: The y coordinate of the point, in pixels of the screen
		:return: The ItemAtPoint, or None if the element has no item at this point
		"""
		return None

	def properties(self, element_info):
		"""
		Returns the properties of an element that the tooltip of the Recorder displays besides its path.

		:return: The list of (name, value) pairs
		"""
		return []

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


_CONTENT_TYPES = frozenset(('Edit', 'ComboBox', 'ComboBoxEx', 'DateTimePicker', 'IPAddress', 'StatusBar'))
"""
The types of the windows of win32 whose text is a content that changes: an edit box, a combo box, a date and time
picker, an IP address and a status bar.
"""

_ANY_NAME = _REGEX_PREFIX + '.*'
"""The name of an entry that matches any name: a regular expression."""


class Win32Backend(Backend):
	"""
	The backend 'win32': the windows of Windows, read with the API of Windows.

	The type in the entry of an element is the "friendly" class of pywinauto: TreeView, Edit, CheckBox, Button, Dialog
	(for the class #32770)..., or the class of the window when pywinauto does not know it, like MMCMainFrame, without
	the parts that change from one run of the application to the next (see stable_class_name). The name of an element
	is the text of its window: the content of an edit box, the title of a top level window. The Recorder writes
	'RegEx: .*' instead of the content of an edit box (see _CONTENT_TYPES).
	"""

	name = 'win32'

	def __init__(self):
		super().__init__()
		self._item_path_cache = None
		"""The last item path read by item_from_point: ((handle of the tree view, item), time, item path)."""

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
		return stable_class_name(wrapper.friendly_class_name())

	def recorded_entry_name(self, element_info):
		if self.entry_type(element_info) in _CONTENT_TYPES:
			return _ANY_NAME
		return self.entry_name(element_info)

	def properties(self, element_info):
		return [('class name', element_info.class_name), ('control id', element_info.control_id)]

	def item_from_point(self, wrapper, x, y):
		"""
		Returns the item of a tree view at a point (TVM_HITTEST), with the item path written by the Recorder (see
		recorded_item_path). The messages are sent with a timeout: an application that hangs does not block the
		Recorder (see _Win32TreeView).
		"""
		try:
			if self._entry_type_of(wrapper) != 'TreeView':
				return None
			with _Win32TreeView(wrapper.handle) as tree:
				item, place = tree.item_at(x, y)
				if not item or not place & _TVHT_ON_THE_LINE:
					return None
				rectangle = tree.rectangle(item)
				if rectangle is None:
					return None
				path = self._item_path(tree, item)
		except Exception:
			return None  # the tree view has been destroyed, it does not answer, or its application cannot be read
		return ItemAtPoint(path, rectangle, not place & (_TVHT_ONITEMLABEL | _TVHT_ONITEMICON))

	def _item_path(self, tree, item):
		"""Returns the item path of an item, read again after _ITEM_PATH_LIFETIME only (see recorded_item_path)."""
		key, now = (tree.handle, item), time.monotonic()
		if self._item_path_cache is not None:
			cached_key, cached_time, path = self._item_path_cache
			if cached_key == key and now - cached_time < _ITEM_PATH_LIFETIME:
				return path
		path = recorded_item_path(tree, item)
		self._item_path_cache = (key, now, path)
		return path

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
