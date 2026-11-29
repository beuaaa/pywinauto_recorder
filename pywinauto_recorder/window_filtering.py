"""
This module contains the window filtering of Pywinauto Recorder: the windows taken into account, or not, to record and
to replay. It is written in the section [window_filtering] of 'config.ini', for example::

	[window_filtering]
	mode = ignore_windows
	admit_windows = ['Notepad']
	ignore_windows = ['Google Chrome', 'Program Manager']

In the mode 'ignore_windows', all the windows are taken into account, except the windows whose title contains a text of
ignore_windows. In the mode 'admit_windows', only the windows whose title contains a text of admit_windows are taken
into account. The uppercase and lowercase letters must be the same.
"""

import ast

__all__ = [
	'MODES', 'DEFAULT_MODE', 'parse_mode', 'check_mode', 'parse_window_texts', 'format_window_texts',
	'check_window_texts', 'is_taken_into_account']

MODES = ('ignore_windows', 'admit_windows')
"""The modes of the window filtering: all the windows except the ignored windows, or the admitted windows only."""

DEFAULT_MODE = 'ignore_windows'
"""The default mode: all the windows are taken into account, except the windows of the list ignore_windows."""


def parse_mode(text):
	"""
	Returns the mode of the window filtering written in a text.

	:param text: The text of the mode: 'ignore_windows' or 'admit_windows'
	:return: The mode
	:raises ValueError: if the text is not a mode
	"""
	return check_mode(text.strip())


def check_mode(mode):
	"""
	Returns a mode of the window filtering.

	:param mode: 'ignore_windows' or 'admit_windows'
	:return: The mode
	:raises ValueError: if it is not a mode
	"""
	if mode not in MODES:
		raise ValueError(repr(mode) + " is not a mode of the window filtering: write ignore_windows or admit_windows.")
	return mode


def parse_window_texts(text):
	"""
	Returns the texts of the titles of windows written in a text, like a list of Python.

	:param text: The text of the list, like "['Notepad', 'Google Chrome']"
	:return: The texts (see check_window_texts)
	:raises ValueError: if the text is not a list of texts
	"""
	try:
		texts = ast.literal_eval(text.strip())
		if not isinstance(texts, (list, tuple)):
			raise ValueError()
		return check_window_texts(texts)
	except (ValueError, SyntaxError, TypeError, MemoryError, RecursionError):
		raise ValueError(
			"'" + text.strip() + "' is not a list of texts: write it like ['Notepad', 'Google Chrome'].") from None


def format_window_texts(texts):
	"""
	Returns the text of a list of texts of window titles, written like in config.ini.

	:param texts: The texts
	:return: The text of the list, like "['Notepad', 'Google Chrome']"
	"""
	return repr(list(texts))


def check_window_texts(texts):
	"""
	Returns texts of window titles without the empty texts and the duplicates: an empty text is in all the titles.

	:param texts: The texts
	:return: A new list of the texts
	:raises ValueError: if an element is not a text
	"""
	if isinstance(texts, str):
		raise ValueError(repr(texts) + " is not a list of texts.")
	result = []
	for text in texts:
		if not isinstance(text, str):
			raise ValueError(repr(text) + " is not a text of a window title.")
		if text and text not in result:
			result.append(text)
	return result


def is_taken_into_account(title, mode, admit_windows, ignore_windows):
	"""
	Returns True if a window is taken into account by the window filtering.

	:param title: The title of the window
	:param mode: 'ignore_windows' or 'admit_windows'
	:param admit_windows: The texts of the titles of the windows taken into account in the mode 'admit_windows'
	:param ignore_windows: The texts of the titles of the windows that are not taken into account in the mode
		'ignore_windows'
	:return: True if the window is taken into account
	"""
	title = title or ''
	if mode == 'admit_windows':
		return any(text in title for text in admit_windows)
	return not any(text in title for text in ignore_windows)
