"""
This module contains the colors and the transparencies that the user changes in the Settings window of Pywinauto
Recorder: the colors of the frames drawn around the elements, the colors of the outlines of the element information, and
the transparencies of these drawings.

A color is written like '#00FF00' in config.ini: red, green and blue, from 00 to FF. A transparency is a percentage,
from 0 (opaque) to 100 (invisible).
"""

import re
from collections import namedtuple

__all__ = [
	'ColorSetting', 'FRAME_COLORS', 'INFORMATION_COLORS', 'COLORS', 'DEFAULT_COLORS', 'TransparencySetting',
	'TRANSPARENCIES', 'DEFAULT_TRANSPARENCIES', 'parse_color', 'format_color', 'check_color', 'parse_transparency',
	'check_transparency', 'overlay_color', 'mix', 'to_int', 'from_int']

ColorSetting = namedtuple('ColorSetting', ['name', 'label', 'default'])
ColorSetting.__doc__ = """
A color of the drawings of Pywinauto Recorder: its name in config.ini, its label in the Settings window, and its default
value (red, green, blue)."""

FRAME_COLORS = (
	ColorSetting('unique_element', 'Unique element', (0, 255, 0)),
	ColorSetting('array_element', 'Element in an array', (255, 200, 0)),
	ColorSetting('reference_element', 'Reference element', (0, 0, 255)),
	ColorSetting('same_path_elements', 'Same path (not unique)', (255, 0, 0)),
)
"""
The colors of the frames drawn around the elements under the mouse cursor: the element whose path is unique, the element
found by its position in an array (#[...]), the reference element on its left (Smart mode), and the elements that have
the same path.
"""

INFORMATION_COLORS = (
	ColorSetting('element_outline', 'Element outline', (0, 0, 255)),
	ColorSetting('parent_outline', 'Common parent outline', (255, 0, 255)),
)
"""
The colors of the outlines of "Display element information": the element under the mouse cursor, and its ancestor that
it has in common with the previous element.
"""

COLORS = FRAME_COLORS + INFORMATION_COLORS
"""The colors, in the order of the Settings window."""

DEFAULT_COLORS = {color.name: color.default for color in COLORS}
"""The default colors, by name: (red, green, blue)."""

TransparencySetting = namedtuple('TransparencySetting', ['name', 'label', 'default'])
TransparencySetting.__doc__ = """
A transparency of the drawings of Pywinauto Recorder: its name in config.ini (followed by '_transparency'), its label in
the Settings window, and its default value in %."""

TRANSPARENCIES = (
	TransparencySetting('frames', 'Transparency', 40),
	TransparencySetting('information', 'Transparency', 0),
)
"""
The transparencies: of the frames, and of the icons of the modes at the top left of the screen, which are drawn in the
same overlay; and of the element information, its outlines and its tooltip.
"""

DEFAULT_TRANSPARENCIES = {transparency.name: transparency.default for transparency in TRANSPARENCIES}
"""The default transparencies, by name, in %."""

_COLOR_PATTERN = re.compile(r'^#?([0-9a-fA-F]{6})$')
_TRANSPARENCY_PATTERN = re.compile(r'^(\d{1,3})\s*%?$')

_WHITE = (255, 255, 255)
_ALMOST_WHITE = (255, 255, 254)


def parse_color(text):
	"""
	Returns the color written in a text, like '#00FF00' or '00ff00'.

	:param text: The text of the color: red, green and blue in hexadecimal, from 00 to FF
	:return: The color: (red, green, blue)
	:raises ValueError: if the text is not a color
	"""
	match = _COLOR_PATTERN.match(text.strip())
	if not match:
		raise ValueError(
			"'" + text.strip() + "' is not a color: write it like #00FF00 (red, green and blue, from 00 to FF).")
	value = int(match.group(1), 16)
	return from_int(value)


def format_color(color):
	"""
	Returns the text of a color, written like in config.ini.

	:param color: The color: (red, green, blue)
	:return: The text of the color, like '#00FF00'
	"""
	return '#' + ''.join('{:02X}'.format(int(component)) for component in color)


def check_color(color):
	"""
	Returns a color as 3 integers.

	:param color: The color: (red, green, blue), from 0 to 255
	:return: The color: a tuple of 3 integers
	:raises ValueError: if it is not a color
	"""
	try:
		components = tuple(int(component) for component in color)
		if components != tuple(color):  # 0.5 is not a component of a color
			components = ()
	except (TypeError, ValueError):
		components = ()
	if len(components) != 3 or not all(0 <= component <= 255 for component in components):
		raise ValueError(repr(color) + " is not a color: (red, green, blue), from 0 to 255.")
	return components


def parse_transparency(text):
	"""
	Returns the transparency written in a text, like '40' or '40 %'.

	:param text: The text of the transparency, from 0 (opaque) to 100 (invisible)
	:return: The transparency in %
	:raises ValueError: if the text is not a transparency
	"""
	match = _TRANSPARENCY_PATTERN.match(text.strip())
	if not match or int(match.group(1)) > 100:
		raise ValueError(
			"'" + text.strip() + "' is not a transparency: write a percentage from 0 (opaque) to 100 (invisible).")
	return int(match.group(1))


def check_transparency(transparency):
	"""
	Returns a transparency as an integer.

	:param transparency: The transparency in %, from 0 (opaque) to 100 (invisible)
	:return: The transparency: an integer
	:raises ValueError: if it is not a transparency
	"""
	try:
		value = int(transparency)
	except (TypeError, ValueError):
		value = -1
	if value != transparency or not 0 <= value <= 100:
		raise ValueError(repr(transparency) + " is not a transparency: a percentage from 0 (opaque) to 100 (invisible).")
	return value


def overlay_color(color):
	"""
	Returns a color that can be drawn in an overlay of overlay_arrows_and_more: pure white is its transparent color, so
	it is drawn as (255, 255, 254).

	:param color: The color: (red, green, blue)
	:return: The color to draw
	"""
	return _ALMOST_WHITE if tuple(color) == _WHITE else tuple(color)


def mix(color, background, transparency):
	"""
	Returns the color seen on the screen when a color is drawn with a transparency over a background color.

	:param color: The color drawn: (red, green, blue)
	:param background: The color under it: (red, green, blue)
	:param transparency: The transparency in %, from 0 (opaque) to 100 (invisible)
	:return: The color seen: (red, green, blue)
	"""
	opacity = 1.0 - transparency / 100.0
	return tuple(
		int(round(component * opacity + under * (1.0 - opacity))) for component, under in zip(color, background))


def to_int(color):
	"""Returns a color as an integer 0xRRGGBB, like the colors written in config.ini."""
	red, green, blue = color
	return (int(red) << 16) | (int(green) << 8) | int(blue)


def from_int(value):
	"""Returns the color of an integer 0xRRGGBB: (red, green, blue)."""
	return (value >> 16) & 0xFF, (value >> 8) & 0xFF, value & 0xFF
