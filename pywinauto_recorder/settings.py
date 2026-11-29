"""
This module contains the settings that the user changes in the Settings window of Pywinauto Recorder: the output folder
of the recorded scripts, the options of the generated code, the keyboard shortcuts, the colors and the transparencies
of the drawings, and the window filtering. They are saved in the configuration file 'config.ini'.

The other lines of 'config.ini' are kept when the settings are saved. The window filtering is also read by
core.read_config_file, when pywinauto_recorder is imported: it is used to record and to replay.
"""

import configparser
import locale
import os
import re
from dataclasses import dataclass, field
from pathlib import Path

from .colors import (
	DEFAULT_COLORS, DEFAULT_TRANSPARENCIES, COLORS, FRAME_COLORS, INFORMATION_COLORS, TRANSPARENCIES, check_color,
	check_transparency, format_color, parse_color, parse_transparency)
from .keyboard_shortcuts import ACTIONS, DEFAULT_SHORTCUTS, normalize_shortcut
from .window_filtering import (
	DEFAULT_MODE, check_mode, check_window_texts, format_window_texts, parse_mode, parse_window_texts)

__all__ = ['DEFAULT_OUTPUT_FOLDER', 'CONFIG_FILE', 'DEFAULT_CONFIG_TEXT', 'Settings', 'expand_folder',
           'is_default_folder', 'read_config_text', 'load_settings', 'save_settings', 'read_window_filtering']

DEFAULT_OUTPUT_FOLDER = Path.home() / 'Pywinauto recorder'
"""The default folder of the recorded scripts. The configuration file is always in this folder."""

CONFIG_FILE = DEFAULT_OUTPUT_FOLDER / 'config.ini'
"""The configuration file of Pywinauto Recorder."""

DEFAULT_CONFIG_TEXT = '''[window_filtering]
    mode = ignore_windows
    admit_windows = []
    ignore_windows = []
    '''
"""The content of the configuration file when it does not exist."""

_OUTPUT_SECTION = 'output'
_OUTPUT_COMMENTS = ['# Folder of the recorded scripts (empty: the folder of this file)']
_CODE_SECTION = 'generated_code'
_CODE_COMMENTS = ['# Options of the code written in the recorded scripts (yes or no)']
_SHORTCUTS_SECTION = 'keyboard_shortcuts'
_SHORTCUTS_COMMENTS = ['# Keyboard shortcuts, like CTRL+ALT+R (empty: no keyboard shortcut)']
_COLORS_SECTION = 'colors'
_COLORS_COMMENTS = [
	'# Colors of the frames around the elements and of the outlines of the element information, like #00FF00 (red,',
	'# green and blue), and transparencies in % (0: opaque, 100: invisible)']
_TRANSPARENCY_SUFFIX = '_transparency'
_FILTER_SECTION = 'window_filtering'
_FILTER_COMMENTS = [
	'# Windows taken into account to record and to replay: all the windows except the windows of ignore_windows',
	'# (mode = ignore_windows), or only the windows of admit_windows (mode = admit_windows). A window is in a list',
	"# when its title contains one of its texts, like ['Notepad', 'Google Chrome']"]

_SECTION_PATTERN = re.compile(r'^\s*\[(?P<name>[^\]]*)\]')
_OPTION_PATTERN = re.compile(r'^(?P<indent>\s*)(?P<key>[^=:\s][^=:]*?)\s*[=:]')


@dataclass
class Settings:
	"""The settings of the Settings window of Pywinauto Recorder."""

	output_folder: str = ''
	"""The folder of the recorded scripts, as written by the user: an empty string is the default folder."""

	relative_coordinates: bool = False
	"""True to write the position of the clicks in the elements, in % (Recorder.relative_coordinate_mode)."""

	menu_click: bool = False
	"""True to write the selection of a menu item in one menu_click instruction (Recorder.process_menu_click_mode)."""

	keyboard_shortcuts: dict = field(default_factory=lambda: dict(DEFAULT_SHORTCUTS))
	"""
	The keyboard shortcuts of the actions, by action name (see keyboard_shortcuts.ACTIONS): texts like 'CTRL+ALT+R',
	empty for no keyboard shortcut (Recorder.keyboard_shortcuts).
	"""

	colors: dict = field(default_factory=lambda: dict(DEFAULT_COLORS))
	"""
	The colors of the frames around the elements and of the outlines of the element information, by name (see
	colors.COLORS): (red, green, blue) (Recorder.colors).
	"""

	transparencies: dict = field(default_factory=lambda: dict(DEFAULT_TRANSPARENCIES))
	"""
	The transparencies of the frames and of the element information, by name (see colors.TRANSPARENCIES), in %: from 0
	(opaque) to 100 (invisible) (Recorder.transparencies).
	"""

	window_filtering_mode: str = DEFAULT_MODE
	"""
	The windows taken into account to record and to replay: 'ignore_windows' for all the windows except the windows of
	ignore_windows, or 'admit_windows' for the windows of admit_windows only (see window_filtering).
	"""

	admit_windows: list = field(default_factory=list)
	"""The texts of the titles of the windows taken into account in the mode 'admit_windows'."""

	ignore_windows: list = field(default_factory=list)
	"""The texts of the titles of the windows that are not taken into account in the mode 'ignore_windows'."""

	@property
	def output_folder_path(self):
		"""
		The folder of the recorded scripts: output_folder where the environment variables and '~' are replaced, or
		DEFAULT_OUTPUT_FOLDER when output_folder is empty. A relative path is relative to DEFAULT_OUTPUT_FOLDER.

		:return: The folder of the recorded scripts
		"""
		return expand_folder(self.output_folder)


def expand_folder(folder):
	"""
	Returns the folder written by the user, where the environment variables and '~' are replaced.

	:param folder: A folder as written by the user, for example '%USERPROFILE%\\Documents\\scripts'
	:return: The folder, DEFAULT_OUTPUT_FOLDER if it is empty. A relative path is relative to DEFAULT_OUTPUT_FOLDER.
	"""
	folder = os.path.expandvars(os.path.expanduser(_strip_folder(folder)))
	if not folder:
		return DEFAULT_OUTPUT_FOLDER
	return DEFAULT_OUTPUT_FOLDER / folder  # a full path replaces DEFAULT_OUTPUT_FOLDER


def _strip_folder(folder):
	"""Returns a folder without the spaces and the quotes around it: "Copy as path" of the Explorer adds quotes."""
	return folder.strip().strip('"').strip()


def is_default_folder(folder):
	"""
	Returns True if a folder written by the user is the default folder of the recorded scripts.

	:param folder: A folder as written by the user
	:return: True if the folder is empty or is DEFAULT_OUTPUT_FOLDER
	"""
	def normalized(path):
		return os.path.normcase(os.path.normpath(os.path.abspath(str(path))))
	return not _strip_folder(folder) or normalized(expand_folder(folder)) == normalized(DEFAULT_OUTPUT_FOLDER)


def read_config_text(config_file=CONFIG_FILE):
	"""
	Reads the text of the configuration file. It is usually written in UTF-8, but it can have been written in the
	encoding of Windows by a text editor.

	:param config_file: The configuration file
	:return: The text, and the encoding of the file
	:raises OSError: if the file cannot be read
	"""
	data = Path(config_file).read_bytes()
	try:
		return data.decode('utf-8-sig'), 'utf-8'
	except UnicodeDecodeError:
		encoding = locale.getpreferredencoding(False)
		return data.decode(encoding, errors='replace'), encoding


def load_settings(config_file=CONFIG_FILE):
	"""
	Reads the settings in the configuration file. A missing setting, or a setting that cannot be read, has its default
	value.

	:param config_file: The configuration file
	:return: The settings
	"""
	settings = Settings()
	try:
		text = read_config_text(config_file)[0]
	except OSError:
		return settings
	config = configparser.RawConfigParser()
	try:
		config.read_string(text)
	except configparser.Error as error:
		print("Error in '" + str(config_file) + "': the default settings are used. " + str(error))
		return settings
	settings.output_folder = config.get(_OUTPUT_SECTION, 'folder', fallback='').strip()
	for name in ('relative_coordinates', 'menu_click'):
		try:
			setattr(settings, name, config.getboolean(_CODE_SECTION, name, fallback=getattr(settings, name)))
		except ValueError:
			print("Error in '" + str(config_file) + "': '" + name + "' must be 'yes' or 'no'.")
	for action in ACTIONS:
		text = config.get(_SHORTCUTS_SECTION, action.name, fallback=None)
		if text is None:
			continue
		try:
			settings.keyboard_shortcuts[action.name] = normalize_shortcut(text)
		except ValueError as error:
			print(
				"Error in '" + str(config_file) + "', keyboard shortcut '" + action.name + "': " + str(error) +
				" The default keyboard shortcut " + action.default + " is used.")
	_load_colors(config, settings, config_file)
	settings.window_filtering_mode, settings.admit_windows, settings.ignore_windows = read_window_filtering(
		config, config_file)
	return settings


def read_window_filtering(config, config_file=CONFIG_FILE):
	"""
	Reads the window filtering in a configuration. A value that is missing, or that cannot be read, has its default
	value: the error is printed.

	:param config: The configuration read in the configuration file: a configparser.RawConfigParser
	:param config_file: The configuration file, written in the error messages
	:return: The mode, the texts of the titles of the windows taken into account in the mode 'admit_windows', and the
		texts of the titles of the windows that are not taken into account in the mode 'ignore_windows'
	"""
	mode = DEFAULT_MODE
	text = config.get(_FILTER_SECTION, 'mode', fallback=None)
	if text is not None:
		try:
			mode = parse_mode(text)
		except ValueError as error:
			print(
				"Error in '" + str(config_file) + "', window filtering: " + str(error) + " The default mode " +
				DEFAULT_MODE + " is used.")
	lists = []
	for name in ('admit_windows', 'ignore_windows'):
		texts = []
		text = config.get(_FILTER_SECTION, name, fallback=None)
		if text is not None:
			try:
				texts = parse_window_texts(text)
			except ValueError as error:
				print(
					"Error in '" + str(config_file) + "', window filtering, '" + name + "': " + str(error) +
					" The default list [] is used.")
		lists.append(texts)
	return mode, lists[0], lists[1]


def _load_colors(config, settings, config_file):
	"""Reads the colors and the transparencies. A value that cannot be read has its default value."""
	for color in COLORS:
		text = config.get(_COLORS_SECTION, color.name, fallback=None)
		if text is None:
			continue
		try:
			settings.colors[color.name] = parse_color(text)
		except ValueError as error:
			print(
				"Error in '" + str(config_file) + "', color '" + color.name + "': " + str(error) +
				" The default color " + format_color(color.default) + " is used.")
	for transparency in TRANSPARENCIES:
		name = transparency.name + _TRANSPARENCY_SUFFIX
		text = config.get(_COLORS_SECTION, name, fallback=None)
		if text is None:
			continue
		try:
			settings.transparencies[transparency.name] = parse_transparency(text)
		except ValueError as error:
			print(
				"Error in '" + str(config_file) + "', '" + name + "': " + str(error) + " The default transparency " +
				str(transparency.default) + " % is used.")


def save_settings(settings, config_file=CONFIG_FILE):
	"""
	Writes the settings in the configuration file. Its other lines are kept, its comments too.

	:param settings: The settings
	:param config_file: The configuration file
	:raises OSError: if the file cannot be written
	:raises ValueError: if a keyboard shortcut is unknown or not allowed, if a color or a transparency is not valid, or
		if the window filtering is not valid
	"""
	config_file = Path(config_file)
	try:
		text, encoding = read_config_text(config_file)
	except FileNotFoundError:
		text, encoding = DEFAULT_CONFIG_TEXT, 'utf-8'
	output_folder = '' if is_default_folder(settings.output_folder) else _strip_folder(settings.output_folder)
	text = _set_options(text, _OUTPUT_SECTION, {'folder': output_folder}, _OUTPUT_COMMENTS)
	text = _set_options(text, _CODE_SECTION, {
		'relative_coordinates': _yes_no(settings.relative_coordinates),
		'menu_click': _yes_no(settings.menu_click)}, _CODE_COMMENTS)
	text = _set_options(text, _SHORTCUTS_SECTION, {
		action.name: normalize_shortcut(settings.keyboard_shortcuts.get(action.name, action.default))
		for action in ACTIONS}, _SHORTCUTS_COMMENTS)
	text = _set_options(text, _COLORS_SECTION, _color_options(settings), _COLORS_COMMENTS)
	text = _set_options(text, _FILTER_SECTION, {
		'mode': check_mode(settings.window_filtering_mode),
		'admit_windows': format_window_texts(check_window_texts(settings.admit_windows)),
		'ignore_windows': format_window_texts(check_window_texts(settings.ignore_windows))}, _FILTER_COMMENTS)
	try:
		data = text.encode(encoding)
	except UnicodeEncodeError:
		data = text.encode('utf-8')  # a folder whose name cannot be written in the encoding of the file
	config_file.parent.mkdir(parents=True, exist_ok=True)
	temporary_file = config_file.with_name(config_file.name + '.tmp')
	temporary_file.write_bytes(data)
	os.replace(str(temporary_file), str(config_file))  # the file is never written halfway


def _yes_no(value):
	return 'yes' if value else 'no'


def _color_options(settings):
	"""
	Returns the options of the section of the colors, in the order of the Settings window: the colors of the frames and
	their transparency, then the colors of the element information and its transparency.

	:raises ValueError: if a color or a transparency is not valid
	"""
	colors = dict(DEFAULT_COLORS, **settings.colors)
	transparencies = dict(DEFAULT_TRANSPARENCIES, **settings.transparencies)
	options = {}
	for colors_of_a_group, transparency in zip((FRAME_COLORS, INFORMATION_COLORS), TRANSPARENCIES):
		for color in colors_of_a_group:
			options[color.name] = format_color(check_color(colors[color.name]))
		options[transparency.name + _TRANSPARENCY_SUFFIX] = str(check_transparency(transparencies[transparency.name]))
	return options


def _set_options(text, section, options, comments=()):
	"""
	Returns the text of an INI file where the options of a section have new values. The other lines are kept.

	:param text: The text of the INI file
	:param section: The name of the section
	:param options: The new values of the options, by name
	:param comments: The comments written before the options when the section is added
	:return: The new text
	"""
	newline = '\r\n' if '\r\n' in text else '\n'
	lines = text.splitlines()
	start = next((i for i, line in enumerate(lines) if _section_name(line) == section), None)
	if start is None:
		while lines and not lines[-1].strip():
			lines.pop()
		if lines:
			lines.append('')
		lines.append('[' + section + ']')
		lines.extend(comments)
		lines.extend(_option_line(key, value) for key, value in options.items())
		return newline.join(lines) + newline
	end = next((i for i in range(start + 1, len(lines)) if _section_name(lines[i]) is not None), len(lines))
	missing = dict(options)
	i = start + 1
	while i < end:
		match = _OPTION_PATTERN.match(lines[i])
		if match and not lines[i].lstrip().startswith(('#', ';')) and match.group('key').strip().lower() in missing:
			key = match.group('key').strip()
			indent = match.group('indent')
			lines[i] = indent + _option_line(key, missing.pop(key.lower()))
			# The lines of a value written on several lines are more indented than its name: they are removed
			while (
					i + 1 < end and lines[i + 1].strip() and not lines[i + 1].lstrip().startswith(('#', ';')) and
					_indent(lines[i + 1]) > len(indent)):
				del lines[i + 1]
				end -= 1
		i += 1
	if missing:
		last = end
		while last > start + 1 and not lines[last - 1].strip():
			last -= 1
		lines[last:last] = [_option_line(key, value) for key, value in missing.items()]
	return newline.join(lines) + newline


def _option_line(key, value):
	return key + ' = ' + value if value else key + ' ='


def _section_name(line):
	match = _SECTION_PATTERN.match(line)
	return match.group('name').strip() if match else None


def _indent(line):
	return len(line) - len(line.lstrip())
