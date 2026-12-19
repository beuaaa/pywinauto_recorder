import os
import overlay_arrows_and_more as oaam
from pywinauto_recorder.core import path_separator, get_wrapper_path, get_entry
from pywinauto_recorder.backends import get_backend, backend_names
from win32api import GetSystemMetrics, GetCursorPos
from time import sleep
from multiprocessing import Process, Event, Array, Value
from pywinauto_recorder.recorder import IconSet, _find_common_path, _overlay_add_mode_icon, _set_overlay_transparency
from pywinauto_recorder.colors import DEFAULT_COLORS, DEFAULT_TRANSPARENCIES, overlay_color, to_int, from_int
import traceback

wrapper_old_info_tip = None
item_old_info_tip = None
"""The item of wrapper_old_info_tip under the mouse cursor: (its item path, left, top, right, bottom), or None."""
common_path_info_tip = ''

outline_colors = {name: DEFAULT_COLORS[name] for name in ('element_outline', 'parent_outline')}
"""
The colors of the outlines of the element and of its common parent, in the process of the tooltip (see
ElementInfoTooltip.set_display).
"""


def _display_info_tooltip(backend, info_overlay, screen_width, recorder_process_id=None):
	"""
	It displays the information of the element under the mouse cursor.

	:param backend: The backend that finds the element under the mouse cursor (see backends)
	:param recorder_process_id: The process id of Pywinauto Recorder: the information of its windows, like its Settings
		window, is not displayed
	"""
	global wrapper_old_info_tip
	global item_old_info_tip
	global common_path_info_tip
	tooltip_width = 500
	tooltip_height = 25
	
	x, y = GetCursorPos()
	wrapper = backend.from_point(x, y)
	
	if wrapper is None:
		return
	if recorder_process_id is not None and wrapper.element_info.process_id == recorder_process_id:
		if wrapper_old_info_tip is not None:  # the information of the previous element is erased
			wrapper_old_info_tip = None
			info_overlay.clear_all()
			info_overlay.refresh()
		return
	
	# The item of the element under the mouse cursor, like the item of a tree view of win32: the tooltip is drawn again
	# when the mouse cursor goes to another item of the same element
	item = backend.item_from_point(wrapper, x, y)
	item_info_tip = None if item is None else (
		item.path, item.rectangle.left, item.rectangle.top, item.rectangle.right, item.rectangle.bottom)
	common_path_info_tip = ''
	parent_wrapper = None
	if wrapper != wrapper_old_info_tip or item_info_tip != item_old_info_tip:
		if wrapper_old_info_tip:
			# The paths written by the Recorder (see core.get_wrapper_path)
			common_path_info_tip = _find_common_path(
				get_wrapper_path(wrapper, recorded=True), get_wrapper_path(wrapper_old_info_tip, recorded=True))
			if common_path_info_tip:
				parent_wrapper = wrapper.parent()
				while parent_wrapper and get_wrapper_path(parent_wrapper, recorded=True) != common_path_info_tip:
					parent_wrapper = parent_wrapper.parent()
		wrapper_old_info_tip = wrapper
		item_old_info_tip = item_info_tip
	else:
		return
		
	info_overlay.clear_all()
	
	if parent_wrapper:
		r = parent_wrapper.rectangle()
		info_overlay.add(
			geometry=oaam.Shape.rectangle, x=r.left, y=r.top, width=r.width(), height=r.height(),
			thickness=1, color=overlay_color(outline_colors['parent_outline']))
		
	r = wrapper.rectangle()
	info_overlay.add(
		geometry=oaam.Shape.rectangle, x=r.left, y=r.top, width=r.width(), height=r.height(),
		thickness=4, color=overlay_color(outline_colors['element_outline']))
	if item is not None:
		r = item.rectangle
		info_overlay.add(
			geometry=oaam.Shape.rectangle, x=r.left, y=r.top, width=r.width(), height=r.height(),
			thickness=2, color=overlay_color(outline_colors['element_outline']))
	
	end_path = get_wrapper_path(wrapper, recorded=True)[len(common_path_info_tip)::]
	# The item path is written under the path of the element: the argument item= of the Player
	end_text = end_path if item is None else end_path + '\nitem: ' + item.path

	text = ''
	text_width = 0
	for c in common_path_info_tip:
		if c == '\n':
			text_width = 0
			tooltip_height = tooltip_height + 16
		else:
			text_width = text_width + 7.8
		text = text + c
		if text_width > tooltip_width:
			text = text + '\n'
			text_width = 0
			tooltip_height = tooltip_height + 16
	text = common_path_info_tip # TEST
	
	tooltip2_height = tooltip_height
	text2 = ''
	text_width = 0
	for c in end_text:
		if c == '\n':
			text_width = 0
			tooltip2_height = tooltip2_height + 16
		else:
			text_width = text_width + 6.8
		text2 = text2 + c
		if text_width > tooltip_width:
			text2 = text2 + '\n'
			text_width = 0
			tooltip2_height = tooltip2_height + 16
	text2 = end_text # TEST

	if x > screen_width / 2:
		info_left = 9
	else:
		info_left = screen_width - tooltip_width - 10
	info_top = 150

	_overlay_add_mode_icon(info_overlay, IconSet.hicon_search, info_left, info_top - 54)
	
	info_overlay.add(
		geometry=oaam.Shape.rectangle, x=info_left, y=info_top - 2, width=tooltip_width, height=tooltip_height,
		thickness=1, color=(0, 0, 0), brush=oaam.Brush.solid, brush_color=(222, 254, 255))
	info_overlay.add(
		x=info_left + 5, y=info_top + 1, width=tooltip_width - 7,
		height=tooltip_height - 5,
		text=text,
		text_format="win32con.DT_LEFT|win32con.DT_WORDBREAK|win32con.DT_EXPANDTABS|win32con.DT_EDITCONTROL|win32con.DT_NOCLIP",
		font_size=16, text_color=(255, 0, 255), brush=oaam.Brush.solid, brush_color=(222, 254, 255),
		geometry=oaam.Shape.rectangle, thickness=0
	)
	info_overlay.add(
		geometry=oaam.Shape.rectangle, x=info_left, y=info_top - 2 + tooltip_height,
		width=tooltip_width, height=tooltip2_height,
		thickness=1, color=(0, 0, 0), brush=oaam.Brush.solid, brush_color=(180, 254, 255))
	info_overlay.add(
		x=info_left + 5, y=info_top + tooltip_height, width=tooltip_width - 7,
		height=tooltip_height - 5,
		text=text2,
		text_format="win32con.DT_LEFT | win32con.DT_WORDBREAK | win32con.DT_EXPANDTABS | win32con.DT_EDITCONTROL|win32con.DT_NOCLIP",
		font_size=16, text_color=(0, 0, 255), brush=oaam.Brush.solid, brush_color=(180, 254, 255),
		geometry=oaam.Shape.rectangle, thickness=0
	)
	
	text = ""
	text += "process id: " + str(wrapper.element_info.process_id) + "\n"
	text += "native window handle: " + str(wrapper.element_info.handle) + "\n"
	for name, value in backend.properties(wrapper.element_info):  # like the class of a window of win32
		text += name + ": " + str(value) + "\n"
	try:
		has_get_value = getattr(wrapper, "get_value", None)
		if callable(has_get_value):
			text += "wrapper.get_value(): " + wrapper.get_value()
	except:
		has_get_value = False
	has_legacy_properties = getattr(wrapper, "legacy_properties", None)
	if callable(has_legacy_properties):
		if wrapper.legacy_properties()['Value']:
			if not has_get_value or (has_get_value and wrapper.get_value() != wrapper.legacy_properties()['Value']):
				if text:
					text = text + "\n"
				text = text + " wrapper.legacy_properties()['Value']: " + wrapper.legacy_properties()['Value']
	str_name, str_type, _, _ = get_entry(end_path.split(path_separator)[-1])
	try:
		if str_type in ("Button", "CheckBox", "RadioButton", "GroupBox"):
			if text:
				text = text + "\n"
			text = text + "wrapper.legacy_properties()['State']: " + str(wrapper.legacy_properties()['State']) + "\n"
			# l'un ou l'autre fonctionne mais pas les 2 en même temps! Pourquoi? Une exception??
			# text = text + "wrapper.get_toggle_state(): " + str(wrapper.get_toggle_state()) + "\n"
			
			from pywinauto.controls.win32_controls import ButtonWrapper
			text = text + "ButtonWrapper(wrapper).is_checked(): " + str(ButtonWrapper(wrapper).is_checked()) + "\n"
		elif str_type in ("ComboBox"):
			from pywinauto.controls.win32_controls import ComboBoxWrapper
			if text:
				text = text + "\n"
				text = text + " ComboBoxWrapper(wrapper).selected_text(): " + str(
					ComboBoxWrapper(wrapper).selected_text()) + "\n"
		elif str_type in ("Edit"):
			if text:
				str_wrapper_text_block = str(wrapper.text_block())
				if str_wrapper_text_block != str_name:
					text = text + "\n"
					text = text + "wrapper.text_block(): " + str_wrapper_text_block + "\n"
	except:
		pass
	tooltip3_height = tooltip_height
	text3 = ''
	text_width = 0
	for c in text:
		if c == '\n':
			text_width = 0
			tooltip3_height = tooltip3_height + 16
		else:
			text_width = text_width + 6.8
		text3 = text3 + c
		if text_width > tooltip_width:
			text3 = text3 + '\n'
			text_width = 0
			tooltip3_height = tooltip3_height + 16
	text3 = text
	if text3:
		info_overlay.add(
			geometry=oaam.Shape.rectangle, x=info_left, y=info_top - 4 + tooltip_height + tooltip2_height,
			width=tooltip_width,
			height=tooltip3_height, thickness=1, color=(0, 0, 0), brush=oaam.Brush.solid, brush_color=(2, 254, 255))
		info_overlay.add(
			x=info_left + 5, y=info_top + tooltip_height + tooltip2_height, width=tooltip_width - 7,
			height=tooltip3_height - 5,
			text=text3,
			text_format="win32con.DT_LEFT|win32con.DT_WORDBREAK|win32con.DT_EXPANDTABS|win32con.DT_EDITCONTROL|win32con.DT_NOCLIP",
			font_size=16, text_color=(0, 0, 0), brush=oaam.Brush.solid, brush_color=(2, 254, 255),
			geometry=oaam.Shape.rectangle, thickness=0
		)
	info_overlay.refresh()


def _display_values(colors, transparency):
	"""
	Returns the values of the display of the tooltip, in the array shared with its process (see set_display): the colors
	of the outlines of the element and of its common parent, as integers 0xRRGGBB, and the transparency in %.
	"""
	return [to_int(colors['element_outline']), to_int(colors['parent_outline']), int(transparency)]


def _apply_display(display, version, info_overlay):
	"""
	It applies the display of the tooltip changed in the Settings window: the colors of the outlines, and the
	transparency. The tooltip is drawn again.

	:param display: The array shared with the process of the tooltip: a version number, then the values given by
		_display_values. None: the default display is kept.
	:param version: The version number of the display already applied, None at first
	:param info_overlay: The overlay of the tooltip
	:return: The version number of the display applied
	"""
	global wrapper_old_info_tip
	if display is None:
		return version
	with display.get_lock():
		values = list(display)
	if values[0] == version:
		return version
	outline_colors['element_outline'], outline_colors['parent_outline'] = from_int(values[1]), from_int(values[2])
	_set_overlay_transparency(info_overlay, values[3])
	wrapper_old_info_tip = None  # the tooltip of the element under the mouse cursor is drawn again
	return values[0]


def task(info_mode_event, info_mode_quit_event, recorder_process_id=None, display=None, backend_index=None):
	"""
	The loop of the process of the tooltip.

	:param backend_index: The index of the backend of the Recorder in backends.backend_names(), shared with the process
		of the Recorder (see ElementInfoTooltip.set_backend), or None for the default backend
	"""
	global wrapper_old_info_tip
	global common_path_info_tip
	screen_width = GetSystemMetrics(0)
	info_overlay = oaam.Overlay(transparency=DEFAULT_TRANSPARENCIES['information'] / 100.0)
	names = backend_names()
	display_version = None
	while not info_mode_quit_event.is_set():
		try:
			display_version = _apply_display(display, display_version, info_overlay)
			if info_mode_event.is_set():
					backend = get_backend(names[backend_index.value] if backend_index is not None else None)
					_display_info_tooltip(backend, info_overlay, screen_width, recorder_process_id)
			else:
				info_overlay.clear_all()
				info_overlay.refresh()
			sleep(0.1)
		except:
			wrapper_old_info_tip = None
			common_path_info_tip = ''
			info_overlay.clear_all()
			info_overlay.refresh()
			sleep(2.0)
	info_overlay.clear_all()
	info_overlay.refresh()
	info_overlay.quit()


class ElementInfoTooltip:
	def __init__(self):
		self.info_mode_quit = Event()
		self.info_mode_quit.clear()
		self.info_mode = Event()
		self.info_mode.clear()
		# The colors of the outlines and the transparency, shared with the process: a version number, then the values
		self.display = Array('i', [0] + _display_values(DEFAULT_COLORS, DEFAULT_TRANSPARENCIES['information']))
		# The backend of the Recorder, shared with the process: its index in backend_names(), the default backend first
		self.backend_index = Value('i', 0)
		# The tooltip is displayed by another process: it is given the process id of Pywinauto Recorder
		self.process = Process(
			target=task, args=(self.info_mode, self.info_mode_quit, os.getpid(), self.display, self.backend_index))
		self.process.start()

	def set_backend(self, name):
		"""
		It sets the backend that finds the element under the mouse cursor, like the backend of the Recorder (see
		Recorder.backend_name): the process of the tooltip uses it at once.

		:param name: The name of the backend, like 'win32'
		"""
		self.backend_index.value = backend_names().index(name)

	def set_display(self, colors, transparency):
		"""
		It sets the colors of the outlines of the element and of its common parent, and the transparency of the tooltip:
		the process of the tooltip applies them at once (Settings window).

		:param colors: The colors, by name (see colors.INFORMATION_COLORS): (red, green, blue). The other colors are
			not used.
		:param transparency: The transparency in %, from 0 (opaque) to 100 (invisible)
		"""
		with self.display.get_lock():
			self.display[1:] = _display_values(colors, transparency)
			self.display[0] += 1
	
	def show(self):
		if not self.info_mode.is_set():
			self.info_mode.set()
			print("def show(self):")
	
	def hide(self):
		if self.info_mode.is_set():
			self.info_mode.clear()
			print("def hide(self):")
	
	def __del__(self):
		self.info_mode_quit.set()
		self.process.join()


if __name__ == '__main__':
	element_info_tooltip = ElementInfoTooltip()
	
	element_info_tooltip.show()
	print('\nMain process blocking', flush=True)
	sleep(88)
	
	element_info_tooltip.hide()
	print("\n2 seconds without displaying info tip")
	sleep(2)
	
	del element_info_tooltip
