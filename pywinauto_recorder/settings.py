"""
This module contains the settings that the user changes in the Settings window of Pywinauto Recorder: the output folder
of the recorded scripts, the options of the generated code, and the keyboard shortcuts. They are saved in the
configuration file 'config.ini'.

The other lines of 'config.ini', like the window filtering read by core.read_config_file, are kept when the settings are
saved.
"""

import configparser
import locale
import os
import re
from dataclasses import dataclass, field
from pathlib import Path

from .keyboard_shortcuts import ACTIONS, DEFAULT_SHORTCUTS, normalize_shortcut

__all__ = ['DEFAULT_OUTPUT_FOLDER', 'CONFIG_FILE', 'DEFAULT_CONFIG_TEXT', 'Settings', 'expand_folder',
           'is_default_folder', 'read_config_text', 'load_settings', 'save_settings']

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
	return settings


def save_settings(settings, config_file=CONFIG_FILE):
	"""
	Writes the settings in the configuration file. Its other lines are kept, its comments too.

	:param settings: The settings
	:param config_file: The configuration file
	:raises OSError: if the file cannot be written
	:raises ValueError: if a keyboard shortcut is unknown or not allowed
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
