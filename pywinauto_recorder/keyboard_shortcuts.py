"""
This module contains the keyboard shortcuts of Pywinauto Recorder that the user changes in the Settings window: their
actions, their default values, and their rules.

A keyboard shortcut is written like 'CTRL+ALT+R' in config.ini and in the tray menu: the modifier keys CTRL, ALT and
SHIFT, in this order, then a key. CTRL or ALT is required, except with the function keys F1 to F24, so that the keys
typed in the recorded applications do not start the actions of Pywinauto Recorder. An empty text is a disabled keyboard
shortcut.
"""

from collections import namedtuple

__all__ = [
	'Action', 'ACTIONS', 'DEFAULT_SHORTCUTS', 'MODIFIERS', 'KEYS', 'Shortcut', 'parse_shortcut', 'normalize_shortcut',
	'shortcut_problem', 'find_problem', 'from_hotkey', 'to_hotkey']

Action = namedtuple('Action', ['name', 'label', 'default'])
Action.__doc__ = """
An action of Pywinauto Recorder started by a keyboard shortcut: its name in config.ini, its label in the Settings
window, and its default keyboard shortcut."""

ACTIONS = (
	Action('record', 'Start / stop recording', 'CTRL+ALT+R'),
	Action('smart_mode', 'Smart mode on / off', 'CTRL+ALT+S'),
	Action('element_info', 'Display / hide element information', 'CTRL+SHIFT+D'),
	Action('copy_code', 'Copy the code that finds the element', 'CTRL+SHIFT+F'),
	Action('backend', 'Backend win32 on / off', 'CTRL+ALT+W'),
)
"""The actions started by a keyboard shortcut, in the order of the Settings window."""

DEFAULT_SHORTCUTS = {action.name: action.default for action in ACTIONS}
"""The default keyboard shortcuts, by action name."""

MODIFIERS = ('CTRL', 'ALT', 'SHIFT')
"""The modifier keys of the keyboard shortcuts, in the order of their texts."""

_MODIFIER_NAMES = {'CTRL': 'CTRL', 'CONTROL': 'CTRL', 'ALT': 'ALT', 'SHIFT': 'SHIFT'}

_NAVIGATION_KEYS = {
	'INSERT': 0x2D, 'DELETE': 0x2E, 'HOME': 0x24, 'END': 0x23, 'PAGE UP': 0x21, 'PAGE DOWN': 0x22, 'LEFT': 0x25,
	'UP': 0x26, 'RIGHT': 0x27, 'DOWN': 0x28}
_KEYPAD_OPERATORS = {
	'NUM MULTIPLY': 0x6A, 'NUM ADD': 0x6B, 'NUM SUBTRACT': 0x6D, 'NUM DECIMAL': 0x6E, 'NUM DIVIDE': 0x6F}


def _keys():
	keys = {}
	for code in list(range(ord('A'), ord('Z') + 1)) + list(range(ord('0'), ord('9') + 1)):
		keys[chr(code)] = code
	for number in range(1, 25):
		keys['F' + str(number)] = 0x6F + number  # VK_F1 is 0x70
	keys.update(_NAVIGATION_KEYS)
	for number in range(10):
		keys['NUM ' + str(number)] = 0x60 + number  # VK_NUMPAD0 is 0x60
	keys.update(_KEYPAD_OPERATORS)
	return keys


KEYS = _keys()
"""
The keys of the keyboard shortcuts, by name: their virtual-key codes. They are the letters, the digits, the function
keys, the navigation keys and the keys of the numeric keypad: their names do not depend on the keyboard layout.
"""

_KEY_NAMES = {code: name for name, code in KEYS.items()}
_FUNCTION_KEYS = {'F' + str(number) for number in range(1, 25)}
_EXTENDED_KEYS = set(_NAVIGATION_KEYS) | {'NUM DIVIDE'}
"""The extended keys: the navigation keys are the keys of the numeric keypad without NUM LOCK, without this flag."""
_KEYPAD_WITHOUT_NUM_LOCK = {
	0x2D: 'NUM 0', 0x23: 'NUM 1', 0x28: 'NUM 2', 0x22: 'NUM 3', 0x25: 'NUM 4', 0x0C: 'NUM 5', 0x27: 'NUM 6',
	0x24: 'NUM 7', 0x26: 'NUM 8', 0x21: 'NUM 9', 0x2E: 'NUM DECIMAL'}
"""The keys of the numeric keypad without NUM LOCK, by virtual-key code: they are not extended keys."""

HOTKEYF_SHIFT = 0x01
HOTKEYF_CONTROL = 0x02
HOTKEYF_ALT = 0x04
HOTKEYF_EXT = 0x08
_HOTKEY_MODIFIERS = (('CTRL', HOTKEYF_CONTROL), ('ALT', HOTKEYF_ALT), ('SHIFT', HOTKEYF_SHIFT))


class Shortcut(namedtuple('Shortcut', ['modifiers', 'key'])):
	"""A keyboard shortcut: its modifier keys, a frozenset of 'CTRL', 'ALT' and 'SHIFT', and the name of its key."""

	__slots__ = ()

	def __str__(self):
		return '+'.join([modifier for modifier in MODIFIERS if modifier in self.modifiers] + [self.key])

	@property
	def virtual_key(self):
		"""The virtual-key code of the key."""
		return KEYS[self.key]

	@property
	def is_keypad(self):
		"""True if the key is a key of the numeric keypad."""
		return self.key.startswith('NUM ')


def parse_shortcut(text):
	"""
	Returns the keyboard shortcut written in a text, like 'CTRL+ALT+R' or 'ctrl + alt + r'.

	:param text: The text of the keyboard shortcut, empty for no keyboard shortcut
	:return: The keyboard shortcut, or None if the text is empty
	:raises ValueError: if a modifier key or the key is unknown
	"""
	*modifier_names, key = [' '.join(part.split()).upper() for part in text.split('+')]
	if not modifier_names and not key:
		return None
	unknown = [name for name in modifier_names if name not in _MODIFIER_NAMES]
	if unknown:
		raise ValueError("'" + unknown[0] + "' is not a modifier key: CTRL, ALT or SHIFT.")
	if key not in KEYS:
		raise ValueError(
			"'" + key + "' is not a key of a keyboard shortcut: a letter, a digit, F1 to F24, INSERT, DELETE, HOME, "
			"END, PAGE UP, PAGE DOWN, LEFT, UP, RIGHT, DOWN, or a key of the numeric keypad, like NUM 5 or NUM ADD.")
	return Shortcut(frozenset(_MODIFIER_NAMES[name] for name in modifier_names), key)


def shortcut_problem(shortcut):
	"""
	Returns why a keyboard shortcut is not allowed, or None: CTRL or ALT is required, except with the function keys F1
	to F24, so that the keys typed in the recorded applications do not start the actions of Pywinauto Recorder.

	:param shortcut: The keyboard shortcut, or None
	:return: The problem, or None if the keyboard shortcut is allowed
	"""
	if shortcut is None or shortcut.key in _FUNCTION_KEYS or shortcut.modifiers & {'CTRL', 'ALT'}:
		return None
	return "CTRL or ALT is required, except with the function keys F1 to F24."


def normalize_shortcut(text):
	"""
	Returns the text of a keyboard shortcut written like in config.ini, for example 'CTRL+ALT+R' for 'alt + ctrl + r'.

	:param text: The text of the keyboard shortcut, empty for no keyboard shortcut
	:return: The text of the keyboard shortcut, empty for no keyboard shortcut
	:raises ValueError: if the keyboard shortcut is unknown or not allowed
	"""
	shortcut = parse_shortcut(text)
	problem = shortcut_problem(shortcut)
	if problem:
		raise ValueError(problem)
	return str(shortcut) if shortcut else ''


def find_problem(shortcuts):
	"""
	Returns the first problem of the keyboard shortcuts of the actions: a keyboard shortcut that is not allowed, or a
	keyboard shortcut of several actions.

	:param shortcuts: The keyboard shortcuts (Shortcut or None), by action name
	:return: None, or (the names of the actions, the main instruction and the details of an error message)
	"""
	labels = {action.name: action.label for action in ACTIONS}
	for name, shortcut in shortcuts.items():
		problem = shortcut_problem(shortcut)
		if problem:
			return [name], 'The keyboard shortcut of "' + labels.get(name, name) + '" is not allowed', \
				str(shortcut) + ': ' + problem
	actions = {}
	for name, shortcut in shortcuts.items():
		if shortcut is not None:
			actions.setdefault(shortcut, []).append(name)
	for shortcut, names in actions.items():
		if len(names) > 1:
			return names, 'Several actions have the same keyboard shortcut', \
				str(shortcut) + ': ' + ', '.join('"' + labels.get(name, name) + '"' for name in names) + '.'
	return None


def from_hotkey(value):
	"""
	Returns the keyboard shortcut of a hotkey control of Windows: the value given by HKM_GETHOTKEY has the virtual-key
	code in its low byte, and the flags of the modifier keys in its high byte.

	:param value: The value of the hotkey control
	:return: The keyboard shortcut, or None if the hotkey control is empty
	:raises ValueError: if the key cannot be used in a keyboard shortcut
	"""
	virtual_key, flags = value & 0xFF, (value >> 8) & 0xFF
	if not virtual_key:
		return None
	if not flags & HOTKEYF_EXT and virtual_key in _KEYPAD_WITHOUT_NUM_LOCK:
		key = _KEYPAD_WITHOUT_NUM_LOCK[virtual_key]
	else:
		key = _KEY_NAMES.get(virtual_key)
	if key is None:
		raise ValueError(
			"This key cannot be used: use a letter, a digit, a function key, a navigation key or a key of the numeric "
			"keypad.")
	return Shortcut(frozenset(name for name, flag in _HOTKEY_MODIFIERS if flags & flag), key)


def to_hotkey(shortcut):
	"""
	Returns the value of a hotkey control of Windows for a keyboard shortcut (HKM_SETHOTKEY).

	:param shortcut: The keyboard shortcut, or None
	:return: The virtual-key code in the low byte, and the flags of the modifier keys in the high byte
	"""
	if shortcut is None:
		return 0
	flags = sum(flag for name, flag in _HOTKEY_MODIFIERS if name in shortcut.modifiers)
	if shortcut.key in _EXTENDED_KEYS:
		flags |= HOTKEYF_EXT
	return shortcut.virtual_key | (flags << 8)
