# -*- coding: utf-8 -*-
"""
This module draws a short text in an icon, with letters that overlay_arrows_and_more cannot draw: bold, high and narrow.
The texts of overlay_arrows_and_more have the normal weight and the width of their font. The Recorder draws the name of
its backend with it, next to the icons of its modes, like 'uia' or 'win32'.

The icon has an alpha channel: the edges of the letters are smoothed on what is under the icon.
"""

import ctypes
from ctypes import wintypes

__all__ = ['text_icon', 'letter_width']

_FW_BOLD = 700
_DEFAULT_CHARSET = 1
_ANTIALIASED_QUALITY = 4
"""The edges of the letters are smoothed in gray levels, never with the colors of ClearType."""
_TRANSPARENT = 1
_DT_CENTER, _DT_VCENTER, _DT_SINGLELINE, _DT_NOPREFIX = 0x0001, 0x0004, 0x0020, 0x0800
_DIB_RGB_COLORS = 0
_REFERENCE_WIDTH = 10
"""The average width of the letters given to CreateFont to measure how the width of a text depends on it."""


class _BITMAPINFOHEADER(ctypes.Structure):
	_fields_ = [
		('biSize', wintypes.DWORD), ('biWidth', wintypes.LONG), ('biHeight', wintypes.LONG), ('biPlanes', wintypes.WORD),
		('biBitCount', wintypes.WORD), ('biCompression', wintypes.DWORD), ('biSizeImage', wintypes.DWORD),
		('biXPelsPerMeter', wintypes.LONG), ('biYPelsPerMeter', wintypes.LONG), ('biClrUsed', wintypes.DWORD),
		('biClrImportant', wintypes.DWORD)]


class _ICONINFO(ctypes.Structure):
	_fields_ = [
		('fIcon', wintypes.BOOL), ('xHotspot', wintypes.DWORD), ('yHotspot', wintypes.DWORD),
		('hbmMask', ctypes.c_void_p), ('hbmColor', ctypes.c_void_p)]


class _Functions(object):
	"""
	The functions of Windows that draw the text, with their argument types: the handles have 64 bits with a 64-bit
	Python. Library objects of their own: the argument types of the functions shared with pywinauto are not changed.
	"""

	def __init__(self):
		user32, gdi32 = ctypes.WinDLL('user32'), ctypes.WinDLL('gdi32')
		handle = ctypes.c_void_p
		prototypes = (
			(user32, 'GetDC', handle, [handle]),
			(user32, 'ReleaseDC', ctypes.c_int, [handle, handle]),
			(user32, 'DrawTextW', ctypes.c_int, [
				handle, wintypes.LPCWSTR, ctypes.c_int, ctypes.POINTER(wintypes.RECT), wintypes.UINT]),
			(user32, 'CreateIconIndirect', handle, [ctypes.POINTER(_ICONINFO)]),
			(gdi32, 'CreateCompatibleDC', handle, [handle]),
			(gdi32, 'DeleteDC', wintypes.BOOL, [handle]),
			(gdi32, 'CreateDIBSection', handle, [
				handle, ctypes.POINTER(_BITMAPINFOHEADER), wintypes.UINT, ctypes.POINTER(ctypes.c_void_p), handle,
				wintypes.DWORD]),
			(gdi32, 'CreateBitmap', handle, [ctypes.c_int, ctypes.c_int, wintypes.UINT, wintypes.UINT, ctypes.c_void_p]),
			(gdi32, 'CreateFontW', handle, [ctypes.c_int] * 5 + [wintypes.DWORD] * 8 + [wintypes.LPCWSTR]),
			(gdi32, 'SelectObject', handle, [handle, handle]),
			(gdi32, 'DeleteObject', wintypes.BOOL, [handle]),
			(gdi32, 'GetTextExtentPoint32W', wintypes.BOOL, [
				handle, wintypes.LPCWSTR, ctypes.c_int, ctypes.POINTER(wintypes.SIZE)]),
			(gdi32, 'SetTextColor', wintypes.DWORD, [handle, wintypes.DWORD]),
			(gdi32, 'SetBkMode', ctypes.c_int, [handle, ctypes.c_int]),
			(gdi32, 'GdiFlush', wintypes.BOOL, []),
		)
		for library, name, result_type, argument_types in prototypes:
			function = getattr(library, name)
			function.restype, function.argtypes = result_type, argument_types
			setattr(self, name, function)


_functions = None


def _windows_functions():
	global _functions
	if _functions is None:
		_functions = _Functions()
	return _functions


def letter_width(measure, ratio, max_width):
	"""
	Returns the average width of the letters to give to CreateFont, so that a text is narrower: ratio times its natural
	width, and at most max_width. The width of a text is proportional to the average width of its letters.

	:param measure: A function that gives the width of the text, in pixels, for an average width of its letters, 0 for
		the natural width of the font
	:param ratio: The width of the text relative to its natural width, like 0.6
	:param max_width: The maximum width of the text, in pixels
	:return: The average width of the letters, at least 1
	"""
	natural_width = measure(0)
	reference_width = measure(_REFERENCE_WIDTH)
	if natural_width <= 0 or reference_width <= 0:
		return 0  # an empty text: the natural width
	width = max(1, round(_REFERENCE_WIDTH * min(natural_width * ratio, max_width) / reference_width))
	while width > 1 and measure(width) > max_width:
		width -= 1
	return width


def text_pixels(text, color, size=48, font='Arial', height=28, ratio=0.6, margin=2):
	"""
	Returns the pixels of an image of size x size pixels with a text in its middle, in bold letters, narrowed: ratio
	times their natural width, and narrower if the text is wider than the image without its margins.

	:param text: The text, like 'win32'
	:param color: The color of the text: (red, green, blue)
	:param size: The width and the height of the image, in pixels
	:param font: The font of the text
	:param height: The height of the letters, in pixels: the em of the font
	:param ratio: The width of the letters relative to their natural width
	:param margin: The space on the left and on the right of the text, in pixels
	:return: The pixels, from the top left corner, line by line: integers 0xAARRGGBB whose alpha is the part of the pixel
		covered by the letters (not premultiplied, as in the icons)
	"""
	functions = _windows_functions()
	screen_dc = functions.GetDC(None)
	dc = functions.CreateCompatibleDC(screen_dc)
	bits = ctypes.c_void_p()
	header = _BITMAPINFOHEADER(ctypes.sizeof(_BITMAPINFOHEADER), size, -size, 1, 32)  # from the top left corner
	bitmap = functions.CreateDIBSection(dc, ctypes.byref(header), _DIB_RGB_COLORS, ctypes.byref(bits), None, 0)
	try:
		if not bitmap:
			raise ctypes.WinError()
		ctypes.memset(bits.value, 0, size * size * 4)  # black
		old_bitmap = functions.SelectObject(dc, bitmap)

		def create_font(width):
			return functions.CreateFontW(
				-height, width, 0, 0, _FW_BOLD, 0, 0, 0, _DEFAULT_CHARSET, 0, 0, _ANTIALIASED_QUALITY, 0, font)

		def measure(width):
			font_handle = create_font(width)
			old_font = functions.SelectObject(dc, font_handle)
			extent = wintypes.SIZE()
			functions.GetTextExtentPoint32W(dc, text, len(text), ctypes.byref(extent))
			functions.SelectObject(dc, old_font)
			functions.DeleteObject(font_handle)
			return extent.cx

		font_handle = create_font(letter_width(measure, ratio, size - 2 * margin))
		old_font = functions.SelectObject(dc, font_handle)
		functions.SetTextColor(dc, 0xFFFFFF)  # white on black: the brightness of a pixel is its part in the letters
		functions.SetBkMode(dc, _TRANSPARENT)
		rectangle = wintypes.RECT(0, 0, size, size)
		functions.DrawTextW(
			dc, text, len(text), ctypes.byref(rectangle), _DT_CENTER | _DT_VCENTER | _DT_SINGLELINE | _DT_NOPREFIX)
		functions.SelectObject(dc, old_font)
		functions.DeleteObject(font_handle)
		functions.GdiFlush()
		functions.SelectObject(dc, old_bitmap)
		red, green, blue = color
		rgb = red << 16 | green << 8 | blue
		pixels = []
		for pixel in (ctypes.c_uint32 * (size * size)).from_address(bits.value):
			coverage = max(pixel & 0xFF, pixel >> 8 & 0xFF, pixel >> 16 & 0xFF)
			pixels.append(coverage << 24 | rgb if coverage else 0)
		return pixels
	finally:
		functions.DeleteDC(dc)  # first: a bitmap still selected in a device context cannot be deleted
		if bitmap:
			functions.DeleteObject(bitmap)
		functions.ReleaseDC(None, screen_dc)


def text_icon(text, color, size=48, **options):
	"""
	Returns an icon of size x size pixels with a text in its middle, in bold, high and narrow letters (see text_pixels).

	:param text: The text, like 'win32'
	:param color: The color of the text: (red, green, blue)
	:param size: The width and the height of the icon, in pixels
	:param options: The other options of text_pixels: font, height, ratio and margin
	:return: The handle of the icon, an integer, to draw with DrawIconEx, like overlay_arrows_and_more does
	:raises OSError: if the icon cannot be created
	"""
	pixels = text_pixels(text, color, size, **options)
	functions = _windows_functions()
	screen_dc = functions.GetDC(None)
	bits = ctypes.c_void_p()
	header = _BITMAPINFOHEADER(ctypes.sizeof(_BITMAPINFOHEADER), size, -size, 1, 32)
	color_bitmap = functions.CreateDIBSection(
		screen_dc, ctypes.byref(header), _DIB_RGB_COLORS, ctypes.byref(bits), None, 0)
	# The mask, 1 bit by pixel and lines of 16 bits: 1 for the transparent pixels, outside the letters. Windows draws the
	# icon with its alpha channel, and with its mask where the alpha channel is not used.
	line_bytes = (size + 15) // 16 * 2
	mask = (ctypes.c_ubyte * (line_bytes * size))()
	for i, pixel in enumerate(pixels):
		if not pixel:
			y, x = divmod(i, size)
			mask[y * line_bytes + x // 8] |= 0x80 >> x % 8
	mask_bitmap = functions.CreateBitmap(size, size, 1, 1, mask)
	try:
		if not color_bitmap or not mask_bitmap:
			raise ctypes.WinError()
		(ctypes.c_uint32 * (size * size)).from_address(bits.value)[:] = pixels
		icon = functions.CreateIconIndirect(ctypes.byref(_ICONINFO(True, 0, 0, mask_bitmap, color_bitmap)))
		if not icon:
			raise ctypes.WinError()
		return icon
	finally:
		# The icon has its own copies of the bitmaps
		for bitmap in (color_bitmap, mask_bitmap):
			if bitmap:
				functions.DeleteObject(bitmap)
		functions.ReleaseDC(None, screen_dc)
