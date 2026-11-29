"""
This module contains the Settings window of Pywinauto Recorder, opened with "Settings..." in the menu of its tray icon.

It is a native dialog box of Windows with 2 tabs: "General", with the options of the generated code and the output
folder, and "Keyboard shortcuts". CTRL+TAB selects the next tab. Each tab displays its page: a child dialog box, like in
the property sheets of Windows.

Its check boxes are drawn with the icon check.ico, in a box larger than the box of the standard check boxes, but they
are standard check boxes for the keyboard, the accessibility tools and Pywinauto. Its keyboard shortcuts are typed in
the hotkey controls of Windows. Its errors are displayed with the icon error.ico, in a task dialog of Windows.
"""

import ctypes
import os
import threading
import time
import traceback
import webbrowser
from collections import namedtuple
from ctypes import wintypes
from pathlib import Path

import win32con
import win32gui

from .keyboard_shortcuts import ACTIONS, DEFAULT_SHORTCUTS, find_problem, from_hotkey, parse_shortcut, to_hotkey
from .settings import DEFAULT_OUTPUT_FOLDER, Settings, expand_folder

__all__ = [
	'TITLE', 'SettingsWindow', 'open_settings_window', 'close_settings_window', 'open_folder', 'choose_folder',
	'choose_file', 'initialize_com', 'uninitialize_com', 'show_error']

TITLE = 'Pywinauto Recorder settings'
"""The title of the Settings window."""

ICONS_FOLDER = Path(__file__).resolve().parent / 'Icons'
"""The folder of the icons of the package (the compiled Pywinauto Recorder gives its own folder of icons)."""

HELP_URL = 'https://pywinauto-recorder.readthedocs.io/en/latest/pywinauto_recorder_exe.html#settings'
"""The page of the documentation opened by the Help button."""

HELP_URL_KEYBOARD_SHORTCUTS = HELP_URL.replace('#settings', '#keyboard-shortcuts')
"""The section of the documentation opened by the Help button when the tab "Keyboard shortcuts" is selected."""

IDC_FOLDER_ICON = 1001
IDC_FOLDER_TITLE = 1002
IDC_FOLDER_TEXT = 1003
IDC_FOLDER_EDIT = 1004
IDC_BROWSE = 1005
IDC_OPEN = 1006
IDC_DEFAULT = 1007
IDC_SEPARATOR = 1008
IDC_CODE_ICON = 1009
IDC_CODE_TITLE = 1010
IDC_CODE_TEXT = 1011
IDC_HELP = 1030
IDC_TABS = 1031
IDC_SHORTCUTS_ICON = 1041
IDC_SHORTCUTS_TITLE = 1042
IDC_SHORTCUTS_TEXT = 1043
IDC_SHORTCUTS_HINT = 1044
IDC_SHORTCUTS_DEFAULT = 1045

GENERAL_PAGE = 0
"""The index of the tab "General": the options of the generated code and the output folder."""
SHORTCUTS_PAGE = 1
"""The index of the tab "Keyboard shortcuts"."""

_CodeOption = namedtuple('_CodeOption', ['name', 'label', 'code', 'implemented', 'check_box_id', 'code_id'])
_CODE_OPTIONS = (
	_CodeOption(
		'relative_coordinates', 'Position of the click in the element, in %', 'click("...||Button%(25.00,-50.00)")',
		True, 1012, 1022),
	_CodeOption(
		'menu_click', 'Menu selection in one instruction', 'menu_click("File->Save As...")',
		True, 1013, 1023),
	_CodeOption(
		'set_text', 'Text typed in an edit box in one instruction (not implemented yet)', 'set_text("...||Edit", "Hello")',
		False, 1014, 1024),
	_CodeOption(
		'set_combobox', 'Combo box selection in one instruction (not implemented yet)',
		'set_combobox("...||ComboBox", "Arial")', False, 1015, 1025),
)
"""The options of the generated code: the code written by an option is displayed under its check box."""

_CHECK_BOX_IDS = {option.check_box_id: option for option in _CODE_OPTIONS}
_CODE_IDS = {option.code_id: option for option in _CODE_OPTIONS}

_ShortcutRow = namedtuple('_ShortcutRow', ['action', 'label_id', 'hotkey_id'])
_SHORTCUT_ROWS = tuple(_ShortcutRow(action, 1050 + i, 1060 + i) for i, action in enumerate(ACTIONS))
"""The rows of the tab "Keyboard shortcuts": an action, its label, and the hotkey control of its keyboard shortcut."""

_TITLE_IDS = (IDC_FOLDER_TITLE, IDC_CODE_TITLE, IDC_SHORTCUTS_TITLE)
_TEXT_IDS = (IDC_FOLDER_TEXT, IDC_CODE_TEXT, IDC_SHORTCUTS_TEXT, IDC_SHORTCUTS_HINT)

_WINDOW_ICON = 'settings.ico'
"""The icon of the window, in its title bar and in the taskbar. The tabs have no icon."""
_SECTION_ICONS = (
	(IDC_CODE_ICON, 'components.ico'), (IDC_FOLDER_ICON, 'folder.ico'), (IDC_SHORTCUTS_ICON, 'keyboard-shortcut.ico'))
"""The large icons of the sections: the generated code, the output folder and the keyboard shortcuts."""
_BUTTON_ICONS = (
	(IDC_BROWSE, 'folder.ico'), (IDC_OPEN, 'folder-with-contents.ico'), (IDC_DEFAULT, 'home.ico'),
	(IDC_HELP, 'help.ico'))
"""The small icons of the buttons. The default folder is in the home folder of the user."""
_CHECK_ICON = 'check.ico'
"""The icon drawn in the box of a checked check box."""
_ERROR_ICON = 'error.ico'
"""The icon of the error messages."""
_ICON_NAMES = tuple(sorted(
	{_WINDOW_ICON, _CHECK_ICON, _ERROR_ICON} | {name for _, name in _SECTION_ICONS + _BUTTON_ICONS}))
"""The icons of the window and of its error messages: they must be in the folder of the icons."""

_CHECK_BOX_SIZE = 24
"""The size of the boxes of the check boxes, in pixels at 100 % (the box of a standard check box is 13 pixels)."""
_CHECK_BOX_GAP = 8
"""The space between the box and the text of the check boxes, in pixels at 100 %."""

_BUTTON = 0x0080  # the classes of the controls of the dialog template
_EDIT = 0x0081
_STATIC = 0x0082
_TAB_CONTROL = 'SysTabControl32'
_HOTKEY_CONTROL = 'msctls_hotkey32'

_WM_NOTIFY = 0x004E
_WM_SETICON = 0x0080
_WM_KEYDOWN = 0x0100
_WM_SYSCHAR = 0x0106
_WM_FOREGROUND = 0x8000 + 1  # WM_APP + 1: brings the window to the foreground once it is displayed
_STM_SETICON = 0x0170
_BM_GETCHECK = 0x00F0
_BM_SETCHECK = 0x00F1
_BM_SETIMAGE = 0x00F7
_BST_CHECKED = 1
_HKM_SETHOTKEY = 0x0401
_HKM_GETHOTKEY = 0x0402
_TCM_GETITEMCOUNT = 0x1304
_TCM_GETCURSEL = 0x130B
_TCM_SETCURSEL = 0x130C
_TCM_ADJUSTRECT = 0x1328
_TCM_INSERTITEMW = 0x133E
_TCIF_TEXT = 0x0001
_TCN_SELCHANGE = -551
_NM_CUSTOMDRAW = -12
_CDDS_PREPAINT = 0x0001
_CDRF_DODEFAULT = 0x0000
_CDRF_SKIPDEFAULT = 0x0004
_CDIS_SELECTED = 0x0001
_CDIS_FOCUS = 0x0010
_CDIS_HOT = 0x0040
_CDIS_SHOWKEYBOARDCUES = 0x0200
_DWLP_MSGRESULT = 0
_COLOR_WINDOW = 5
_COLOR_WINDOWTEXT = 8
_COLOR_BTNFACE = 15
_COLOR_GRAYTEXT = 17
_COLOR_BTNTEXT = 18
_COLOR_HOTLIGHT = 26
_DT_LEFT = 0x0000
_DT_VCENTER = 0x0004
_DT_SINGLELINE = 0x0020
_DT_CALCRECT = 0x0400
_DT_NOPREFIX = 0x0800
_DT_END_ELLIPSIS = 0x8000
_DI_NORMAL = 0x0003
_TRANSPARENT = 1
_NULL_BRUSH = 5
_LOGPIXELSY = 90
_SPI_GETHIGHCONTRAST = 0x0042
_HCF_HIGHCONTRASTON = 0x0001
_HWND_TOP = 0
_SWP_NOZORDER = 0x0004
_SWP_NOACTIVATE = 0x0010
_FW_SEMIBOLD = 600
_DS_CONTROL = 0x0400
_WS_EX_CONTROLPARENT = 0x00010000
_ETDT_ENABLETAB = 0x0006
_ICC_TAB_CLASSES = 0x0008
_ICC_HOTKEY_CLASS = 0x0040
_WH_MSGFILTER = -1
_MSGF_DIALOGBOX = 0
_VK_TAB = 0x09
_VK_SHIFT = 0x10
_VK_CONTROL = 0x11
_VK_PRIOR = 0x21
_VK_NEXT = 0x22
_TDF_USE_HICON_MAIN = 0x0002
_TDF_ALLOW_DIALOG_CANCELLATION = 0x0008
_TDF_POSITION_RELATIVE_TO_WINDOW = 0x1000
_TDCBF_OK_BUTTON = 0x0001
_TD_ERROR_ICON = 0xFFFE  # MAKEINTRESOURCE(-2): the error icon of Windows
_S_OK = 0


class _RECT(ctypes.Structure):
	_fields_ = [('left', ctypes.c_long), ('top', ctypes.c_long), ('right', ctypes.c_long), ('bottom', ctypes.c_long)]


class _SIZE(ctypes.Structure):
	_fields_ = [('cx', ctypes.c_long), ('cy', ctypes.c_long)]


class _NMHDR(ctypes.Structure):
	_fields_ = [('hwndFrom', wintypes.HWND), ('idFrom', ctypes.c_size_t), ('code', ctypes.c_int)]


class _NMCUSTOMDRAW(ctypes.Structure):
	_fields_ = [
		('hdr', _NMHDR), ('dwDrawStage', wintypes.DWORD), ('hdc', wintypes.HDC), ('rc', _RECT),
		('dwItemSpec', ctypes.c_size_t), ('uItemState', wintypes.UINT), ('lItemlParam', wintypes.LPARAM)]


class _LOGFONTW(ctypes.Structure):
	_fields_ = [
		('lfHeight', ctypes.c_long), ('lfWidth', ctypes.c_long), ('lfEscapement', ctypes.c_long),
		('lfOrientation', ctypes.c_long), ('lfWeight', ctypes.c_long), ('lfItalic', ctypes.c_ubyte),
		('lfUnderline', ctypes.c_ubyte), ('lfStrikeOut', ctypes.c_ubyte), ('lfCharSet', ctypes.c_ubyte),
		('lfOutPrecision', ctypes.c_ubyte), ('lfClipPrecision', ctypes.c_ubyte), ('lfQuality', ctypes.c_ubyte),
		('lfPitchAndFamily', ctypes.c_ubyte), ('lfFaceName', ctypes.c_wchar * 32)]


class _HIGHCONTRASTW(ctypes.Structure):
	_fields_ = [('cbSize', wintypes.UINT), ('dwFlags', wintypes.DWORD), ('lpszDefaultScheme', wintypes.LPWSTR)]


class _TCITEMW(ctypes.Structure):
	_fields_ = [
		('mask', wintypes.UINT), ('dwState', wintypes.DWORD), ('dwStateMask', wintypes.DWORD),
		('pszText', wintypes.LPWSTR), ('cchTextMax', ctypes.c_int), ('iImage', ctypes.c_int),
		('lParam', wintypes.LPARAM)]


class _INITCOMMONCONTROLSEX(ctypes.Structure):
	_fields_ = [('dwSize', wintypes.DWORD), ('dwICC', wintypes.DWORD)]


class _MSG(ctypes.Structure):
	_fields_ = [
		('hwnd', wintypes.HWND), ('message', wintypes.UINT), ('wParam', wintypes.WPARAM), ('lParam', wintypes.LPARAM),
		('time', wintypes.DWORD), ('pt', wintypes.POINT)]


class _TASKDIALOGCONFIG(ctypes.Structure):
	_layout_ = 'ms'  # the layout of Windows, also on the other systems (Python 3.14 or later)
	_pack_ = 1  # like in CommCtrl.h
	_fields_ = [
		('cbSize', wintypes.UINT), ('hwndParent', wintypes.HWND), ('hInstance', wintypes.HINSTANCE),
		('dwFlags', ctypes.c_int), ('dwCommonButtons', ctypes.c_int), ('pszWindowTitle', wintypes.LPCWSTR),
		('hMainIcon', ctypes.c_void_p), ('pszMainInstruction', wintypes.LPCWSTR), ('pszContent', wintypes.LPCWSTR),
		('cButtons', wintypes.UINT), ('pButtons', ctypes.c_void_p), ('nDefaultButton', ctypes.c_int),
		('cRadioButtons', wintypes.UINT), ('pRadioButtons', ctypes.c_void_p), ('nDefaultRadioButton', ctypes.c_int),
		('pszVerificationText', wintypes.LPCWSTR), ('pszExpandedInformation', wintypes.LPCWSTR),
		('pszExpandedControlText', wintypes.LPCWSTR), ('pszCollapsedControlText', wintypes.LPCWSTR),
		('hFooterIcon', ctypes.c_void_p), ('pszFooter', wintypes.LPCWSTR), ('pfCallback', ctypes.c_void_p),
		('lpCallbackData', ctypes.c_ssize_t), ('cxWidth', wintypes.UINT)]


_HOOKPROC = getattr(ctypes, 'WINFUNCTYPE', ctypes.CFUNCTYPE)(
	ctypes.c_ssize_t, ctypes.c_int, wintypes.WPARAM, wintypes.LPARAM)
"""The type of the procedure of a hook of Windows (HOOKPROC)."""


def _functions():
	"""
	Returns the functions of Windows used by this module. They are declared on private instances of the DLLs: the
	declarations of the other modules, like Pywinauto, are not changed.
	"""
	user32 = ctypes.WinDLL('user32', use_last_error=True)
	gdi32 = ctypes.WinDLL('gdi32', use_last_error=True)
	kernel32 = ctypes.WinDLL('kernel32', use_last_error=True)
	lresult = ctypes.c_ssize_t

	def declare(dll, name, restype, *argtypes):
		function = getattr(dll, name)
		function.restype = restype
		function.argtypes = argtypes
		return function

	functions = dict(
		SendMessageW=declare(user32, 'SendMessageW', lresult, wintypes.HWND, wintypes.UINT, wintypes.WPARAM,
		                     wintypes.LPARAM),
		PostMessageW=declare(user32, 'PostMessageW', wintypes.BOOL, wintypes.HWND, wintypes.UINT, wintypes.WPARAM,
		                     wintypes.LPARAM),
		GetDlgItem=declare(user32, 'GetDlgItem', wintypes.HWND, wintypes.HWND, ctypes.c_int),
		GetDlgCtrlID=declare(user32, 'GetDlgCtrlID', ctypes.c_int, wintypes.HWND),
		GetParent=declare(user32, 'GetParent', wintypes.HWND, wintypes.HWND),
		IsChild=declare(user32, 'IsChild', wintypes.BOOL, wintypes.HWND, wintypes.HWND),
		GetFocus=declare(user32, 'GetFocus', wintypes.HWND),
		GetClassNameW=declare(user32, 'GetClassNameW', ctypes.c_int, wintypes.HWND, wintypes.LPWSTR, ctypes.c_int),
		GetKeyState=declare(user32, 'GetKeyState', ctypes.c_short, ctypes.c_int),
		GetWindowTextLengthW=declare(user32, 'GetWindowTextLengthW', ctypes.c_int, wintypes.HWND),
		GetWindowTextW=declare(user32, 'GetWindowTextW', ctypes.c_int, wintypes.HWND, wintypes.LPWSTR, ctypes.c_int),
		SetWindowTextW=declare(user32, 'SetWindowTextW', wintypes.BOOL, wintypes.HWND, wintypes.LPCWSTR),
		IsWindow=declare(user32, 'IsWindow', wintypes.BOOL, wintypes.HWND),
		IsWindowEnabled=declare(user32, 'IsWindowEnabled', wintypes.BOOL, wintypes.HWND),
		IsWindowVisible=declare(user32, 'IsWindowVisible', wintypes.BOOL, wintypes.HWND),
		IsIconic=declare(user32, 'IsIconic', wintypes.BOOL, wintypes.HWND),
		ShowWindow=declare(user32, 'ShowWindow', wintypes.BOOL, wintypes.HWND, ctypes.c_int),
		SetForegroundWindow=declare(user32, 'SetForegroundWindow', wintypes.BOOL, wintypes.HWND),
		SetFocus=declare(user32, 'SetFocus', wintypes.HWND, wintypes.HWND),
		GetWindowRect=declare(user32, 'GetWindowRect', wintypes.BOOL, wintypes.HWND, ctypes.POINTER(_RECT)),
		GetClientRect=declare(user32, 'GetClientRect', wintypes.BOOL, wintypes.HWND, ctypes.POINTER(_RECT)),
		MapWindowPoints=declare(user32, 'MapWindowPoints', ctypes.c_int, wintypes.HWND, wintypes.HWND,
		                        ctypes.c_void_p, wintypes.UINT),
		SetWindowPos=declare(user32, 'SetWindowPos', wintypes.BOOL, wintypes.HWND, wintypes.HWND, ctypes.c_int,
		                     ctypes.c_int, ctypes.c_int, ctypes.c_int, wintypes.UINT),
		GetDC=declare(user32, 'GetDC', wintypes.HDC, wintypes.HWND),
		ReleaseDC=declare(user32, 'ReleaseDC', ctypes.c_int, wintypes.HWND, wintypes.HDC),
		FillRect=declare(user32, 'FillRect', ctypes.c_int, wintypes.HDC, ctypes.POINTER(_RECT), wintypes.HBRUSH),
		FrameRect=declare(user32, 'FrameRect', ctypes.c_int, wintypes.HDC, ctypes.POINTER(_RECT), wintypes.HBRUSH),
		DrawFocusRect=declare(user32, 'DrawFocusRect', wintypes.BOOL, wintypes.HDC, ctypes.POINTER(_RECT)),
		DrawTextW=declare(user32, 'DrawTextW', ctypes.c_int, wintypes.HDC, wintypes.LPCWSTR, ctypes.c_int,
		                  ctypes.POINTER(_RECT), wintypes.UINT),
		DrawIconEx=declare(user32, 'DrawIconEx', wintypes.BOOL, wintypes.HDC, ctypes.c_int, ctypes.c_int,
		                   wintypes.HICON, ctypes.c_int, ctypes.c_int, wintypes.UINT, wintypes.HBRUSH, wintypes.UINT),
		GetSysColor=declare(user32, 'GetSysColor', wintypes.DWORD, ctypes.c_int),
		GetSysColorBrush=declare(user32, 'GetSysColorBrush', wintypes.HBRUSH, ctypes.c_int),
		SystemParametersInfoW=declare(user32, 'SystemParametersInfoW', wintypes.BOOL, wintypes.UINT, wintypes.UINT,
		                              ctypes.c_void_p, wintypes.UINT),
		MessageBoxW=declare(user32, 'MessageBoxW', ctypes.c_int, wintypes.HWND, wintypes.LPCWSTR, wintypes.LPCWSTR,
		                    wintypes.UINT),
		SetWindowsHookExW=declare(user32, 'SetWindowsHookExW', ctypes.c_void_p, ctypes.c_int, _HOOKPROC,
		                          wintypes.HINSTANCE, wintypes.DWORD),
		UnhookWindowsHookEx=declare(user32, 'UnhookWindowsHookEx', wintypes.BOOL, ctypes.c_void_p),
		CallNextHookEx=declare(user32, 'CallNextHookEx', lresult, ctypes.c_void_p, ctypes.c_int, wintypes.WPARAM,
		                       wintypes.LPARAM),
		GetCurrentThreadId=declare(kernel32, 'GetCurrentThreadId', wintypes.DWORD),
		SetTextColor=declare(gdi32, 'SetTextColor', wintypes.COLORREF, wintypes.HDC, wintypes.COLORREF),
		SetBkColor=declare(gdi32, 'SetBkColor', wintypes.COLORREF, wintypes.HDC, wintypes.COLORREF),
		SetBkMode=declare(gdi32, 'SetBkMode', ctypes.c_int, wintypes.HDC, ctypes.c_int),
		SelectObject=declare(gdi32, 'SelectObject', wintypes.HGDIOBJ, wintypes.HDC, wintypes.HGDIOBJ),
		DeleteObject=declare(gdi32, 'DeleteObject', wintypes.BOOL, wintypes.HGDIOBJ),
		GetStockObject=declare(gdi32, 'GetStockObject', wintypes.HGDIOBJ, ctypes.c_int),
		CreateSolidBrush=declare(gdi32, 'CreateSolidBrush', wintypes.HBRUSH, wintypes.COLORREF),
		CreateFontIndirectW=declare(gdi32, 'CreateFontIndirectW', wintypes.HFONT, ctypes.POINTER(_LOGFONTW)),
		GetObjectW=declare(gdi32, 'GetObjectW', ctypes.c_int, wintypes.HGDIOBJ, ctypes.c_int, ctypes.c_void_p),
		GetTextExtentPoint32W=declare(gdi32, 'GetTextExtentPoint32W', wintypes.BOOL, wintypes.HDC, wintypes.LPCWSTR,
		                              ctypes.c_int, ctypes.POINTER(_SIZE)),
		GetDeviceCaps=declare(gdi32, 'GetDeviceCaps', ctypes.c_int, wintypes.HDC, ctypes.c_int),
	)
	set_window_long = 'SetWindowLongPtrW' if hasattr(user32, 'SetWindowLongPtrW') else 'SetWindowLongW'  # 32-bit
	functions['SetWindowLongPtrW'] = declare(user32, set_window_long, ctypes.c_ssize_t, wintypes.HWND, ctypes.c_int,
	                                         ctypes.c_ssize_t)
	if hasattr(user32, 'GetDpiForWindow'):  # Windows 10 1607 or later
		functions['GetDpiForWindow'] = declare(user32, 'GetDpiForWindow', wintypes.UINT, wintypes.HWND)
	comctl32 = ctypes.WinDLL('comctl32', use_last_error=True)
	functions['InitCommonControlsEx'] = declare(
		comctl32, 'InitCommonControlsEx', wintypes.BOOL, ctypes.POINTER(_INITCOMMONCONTROLSEX))
	if hasattr(comctl32, 'TaskDialogIndirect'):  # version 6 of the common controls, asked by the manifest of Python
		functions['TaskDialogIndirect'] = declare(
			comctl32, 'TaskDialogIndirect', ctypes.c_long, ctypes.POINTER(_TASKDIALOGCONFIG),
			ctypes.POINTER(ctypes.c_int), ctypes.POINTER(ctypes.c_int), ctypes.POINTER(wintypes.BOOL))
	try:
		uxtheme = ctypes.WinDLL('uxtheme', use_last_error=True)
	except OSError:  # no visual styles
		uxtheme = None
	if uxtheme is not None:
		functions.update(
			EnableThemeDialogTexture=declare(
				uxtheme, 'EnableThemeDialogTexture', ctypes.c_long, wintypes.HWND, wintypes.DWORD),
			DrawThemeParentBackground=declare(
				uxtheme, 'DrawThemeParentBackground', ctypes.c_long, wintypes.HWND, wintypes.HDC,
				ctypes.POINTER(_RECT)))
	return type('_Functions', (), functions)


_win = None
"""The functions of Windows, declared at the first use."""


def _windows_functions():
	global _win
	if _win is None:
		_win = _functions()
	return _win


def _rgb(red, green, blue):
	return red | (green << 8) | (blue << 16)


def _scaled(size, dpi):
	return int(round(size * dpi / 96.0))


def _window_text(hwnd):
	win = _windows_functions()
	length = win.GetWindowTextLengthW(hwnd)
	buffer = ctypes.create_unicode_buffer(length + 1)
	win.GetWindowTextW(hwnd, buffer, length + 1)
	return buffer.value


def _class_name(hwnd):
	"""Returns the name of the class of a window, like 'msctls_hotkey32'."""
	buffer = ctypes.create_unicode_buffer(256)
	_windows_functions().GetClassNameW(hwnd, buffer, len(buffer))
	return buffer.value


def _is_high_contrast():
	"""Returns True if a high contrast theme is used: the colors of the system are not changed."""
	win = _windows_functions()
	high_contrast = _HIGHCONTRASTW()
	high_contrast.cbSize = ctypes.sizeof(high_contrast)
	if win.SystemParametersInfoW(_SPI_GETHIGHCONTRAST, high_contrast.cbSize, ctypes.byref(high_contrast), 0):
		return bool(high_contrast.dwFlags & _HCF_HIGHCONTRASTON)
	return False


def _window_dpi(hwnd):
	"""Returns the DPI of a window: 96 at 100 %, 144 at 150 %..."""
	win = _windows_functions()
	if hasattr(win, 'GetDpiForWindow'):
		dpi = win.GetDpiForWindow(hwnd)
		if dpi:
			return dpi
	hdc = win.GetDC(None)
	try:
		return win.GetDeviceCaps(hdc, _LOGPIXELSY) or 96
	finally:
		win.ReleaseDC(None, hdc)


def _load_icon_file(path, size):
	"""
	Loads an icon file at a size in pixels.

	:param path: The icon file
	:param size: The size of the icon, in pixels
	:return: The icon, or None if it cannot be loaded
	"""
	try:
		return win32gui.LoadImage(0, str(path), win32con.IMAGE_ICON, size, size, win32con.LR_LOADFROMFILE)
	except Exception:  # pywintypes.error: the icon is not found
		traceback.print_exc()
		return None


def _safe(handler):
	"""Returns a message handler that prints its errors instead of stopping the dialog box in the middle of a message."""
	def safe_handler(*args):
		try:
			return handler(*args)
		except Exception:
			traceback.print_exc()
			return 0
	return safe_handler


def open_folder(folder):
	"""
	Opens a folder in the Explorer. The folder is created if it does not exist.

	:param folder: The folder
	:raises OSError: if the folder cannot be created or opened
	"""
	folder = Path(folder)
	folder.mkdir(parents=True, exist_ok=True)
	os.startfile(str(folder))


def _existing_folder(folder):
	"""Returns a folder if it exists, otherwise its nearest parent folder that exists, or None."""
	folder = Path(folder) if folder else None
	while folder is not None:
		if folder.is_dir():
			return folder
		if folder.parent == folder:
			return None
		folder = folder.parent
	return None


_file_dialog = None
"""The COM interfaces of the dialog boxes of Windows that choose a folder or a file, declared at the first use."""


def _file_dialog_interfaces():
	"""Returns the COM interfaces of the dialog boxes that choose a folder or a file: IFileOpenDialog and IShellItem."""
	global _file_dialog
	if _file_dialog is not None:
		return _file_dialog
	from comtypes import GUID, COMMETHOD, HRESULT, IUnknown
	from ctypes import POINTER, c_int, c_uint, c_ulong, c_void_p, c_wchar_p

	class IShellItem(IUnknown):
		_iid_ = GUID('{43826D1E-E718-42EE-BC55-A1E261C37BFE}')

	IShellItem._methods_ = [
		COMMETHOD([], HRESULT, 'BindToHandler', (['in'], c_void_p, 'pbc'), (['in'], POINTER(GUID), 'bhid'),
		          (['in'], POINTER(GUID), 'riid'), (['out'], POINTER(c_void_p), 'ppv')),
		COMMETHOD([], HRESULT, 'GetParent', (['out'], POINTER(POINTER(IShellItem)), 'ppsi')),
		COMMETHOD([], HRESULT, 'GetDisplayName', (['in'], c_ulong, 'sigdnName'), (['out'], POINTER(c_void_p), 'ppszName')),
		COMMETHOD([], HRESULT, 'GetAttributes', (['in'], c_ulong, 'sfgaoMask'), (['out'], POINTER(c_ulong), 'psfgaoAttribs')),
		COMMETHOD([], HRESULT, 'Compare', (['in'], POINTER(IShellItem), 'psi'), (['in'], c_ulong, 'hint'),
		          (['out'], POINTER(c_int), 'piOrder'))]

	class IModalWindow(IUnknown):
		_iid_ = GUID('{B4DB1657-70D7-485E-8E3E-6FCB5A5C1802}')
		_methods_ = [COMMETHOD([], HRESULT, 'Show', (['in'], wintypes.HWND, 'hwndOwner'))]

	class IFileDialog(IModalWindow):
		_iid_ = GUID('{42F85136-DB7E-439C-85F1-E4075D135FC8}')
		_methods_ = [
			COMMETHOD([], HRESULT, 'SetFileTypes', (['in'], c_uint, 'cFileTypes'), (['in'], c_void_p, 'rgFilterSpec')),
			COMMETHOD([], HRESULT, 'SetFileTypeIndex', (['in'], c_uint, 'iFileType')),
			COMMETHOD([], HRESULT, 'GetFileTypeIndex', (['out'], POINTER(c_uint), 'piFileType')),
			COMMETHOD([], HRESULT, 'Advise', (['in'], c_void_p, 'pfde'), (['out'], POINTER(wintypes.DWORD), 'pdwCookie')),
			COMMETHOD([], HRESULT, 'Unadvise', (['in'], wintypes.DWORD, 'dwCookie')),
			COMMETHOD([], HRESULT, 'SetOptions', (['in'], wintypes.DWORD, 'fos')),
			COMMETHOD([], HRESULT, 'GetOptions', (['out'], POINTER(wintypes.DWORD), 'pfos')),
			COMMETHOD([], HRESULT, 'SetDefaultFolder', (['in'], POINTER(IShellItem), 'psi')),
			COMMETHOD([], HRESULT, 'SetFolder', (['in'], POINTER(IShellItem), 'psi')),
			COMMETHOD([], HRESULT, 'GetFolder', (['out'], POINTER(POINTER(IShellItem)), 'ppsi')),
			COMMETHOD([], HRESULT, 'GetCurrentSelection', (['out'], POINTER(POINTER(IShellItem)), 'ppsi')),
			COMMETHOD([], HRESULT, 'SetFileName', (['in'], c_wchar_p, 'pszName')),
			COMMETHOD([], HRESULT, 'GetFileName', (['out'], POINTER(c_void_p), 'pszName')),
			COMMETHOD([], HRESULT, 'SetTitle', (['in'], c_wchar_p, 'pszTitle')),
			COMMETHOD([], HRESULT, 'SetOkButtonLabel', (['in'], c_wchar_p, 'pszText')),
			COMMETHOD([], HRESULT, 'SetFileNameLabel', (['in'], c_wchar_p, 'pszLabel')),
			COMMETHOD([], HRESULT, 'GetResult', (['out'], POINTER(POINTER(IShellItem)), 'ppsi')),
			COMMETHOD([], HRESULT, 'AddPlace', (['in'], POINTER(IShellItem), 'psi'), (['in'], c_int, 'fdap')),
			COMMETHOD([], HRESULT, 'SetDefaultExtension', (['in'], c_wchar_p, 'pszDefaultExtension')),
			COMMETHOD([], HRESULT, 'Close', (['in'], ctypes.c_long, 'hr')),
			COMMETHOD([], HRESULT, 'SetClientGuid', (['in'], POINTER(GUID), 'guid')),
			COMMETHOD([], HRESULT, 'ClearClientData'),
			COMMETHOD([], HRESULT, 'SetFilter', (['in'], c_void_p, 'pFilter'))]

	class IFileOpenDialog(IFileDialog):
		_iid_ = GUID('{D57C7288-D4AD-4768-BE02-9D969532D960}')
		_methods_ = [
			COMMETHOD([], HRESULT, 'GetResults', (['out'], POINTER(c_void_p), 'ppenum')),
			COMMETHOD([], HRESULT, 'GetSelectedItems', (['out'], POINTER(c_void_p), 'ppsai'))]

	shell32 = ctypes.WinDLL('shell32', use_last_error=True)
	create_item = shell32.SHCreateItemFromParsingName
	create_item.restype = ctypes.c_long
	create_item.argtypes = [wintypes.LPCWSTR, c_void_p, POINTER(GUID), POINTER(POINTER(IShellItem))]
	ole32 = ctypes.WinDLL('ole32', use_last_error=True)
	free = ole32.CoTaskMemFree
	free.restype = None
	free.argtypes = [c_void_p]
	_file_dialog = type('_FileDialog', (), dict(
		IShellItem=IShellItem, IFileOpenDialog=IFileOpenDialog, SHCreateItemFromParsingName=create_item,
		CoTaskMemFree=free, CLSID_FileOpenDialog=GUID('{DC1C5A9C-E88A-4DDE-A5A1-60F82A20AEF7}')))
	return _file_dialog


_FOS_NOCHANGEDIR = 0x0008
_FOS_PICKFOLDERS = 0x0020
_FOS_FORCEFILESYSTEM = 0x0040
_FOS_PATHMUSTEXIST = 0x0800
_FOS_FILEMUSTEXIST = 0x1000
_SIGDN_FILESYSPATH = 0x80058000
_ERROR_CANCELLED = 0x800704C7  # HRESULT_FROM_WIN32(ERROR_CANCELLED)


class _COMDLG_FILTERSPEC(ctypes.Structure):
	_fields_ = [('pszName', wintypes.LPCWSTR), ('pszSpec', wintypes.LPCWSTR)]


PYTHON_FILE_TYPES = (('Python files', '*.py'), ('All files', '*.*'))
"""The types of files of the 'Open' dialog box that chooses a Python file: (name, pattern)."""


def initialize_com():
	"""
	Initializes COM in the calling thread, in a single-threaded apartment: the dialog boxes of Windows that choose a
	folder or a file need it.

	:return: True if COM must be uninitialized (see uninitialize_com), False if COM is already initialized in another
		mode in this thread
	"""
	try:
		import comtypes
		comtypes.CoInitializeEx(comtypes.COINIT_APARTMENTTHREADED)
		return True
	except Exception:  # COM already initialized in another mode in this thread
		return False


SHELL_TASKS_DELAY = 0.5
"""
The duration, in seconds, during which the messages of a thread are processed after a dialog box that chooses a folder
or a file, before COM is uninitialized (see uninitialize_com).
"""


def uninitialize_com(delay=SHELL_TASKS_DELAY):
	"""
	Uninitializes COM in the calling thread, after a dialog box that chooses a folder or a file (see initialize_com).

	Before, it processes the messages of the thread during a delay. When the dialog box is closed just after it is
	displayed, the tasks of the shell that display the folder still call this thread: uninitialized at once, COM ends
	them with errors (RPC_E_DISCONNECTED). Measured on Windows Server 2025: errors in all the tries without delay, none
	with 0.5 second.

	:param delay: The duration, in seconds, during which the messages of the thread are processed
	"""
	deadline = time.monotonic() + delay
	while time.monotonic() < deadline:
		win32gui.PumpWaitingMessages()
		time.sleep(0.01)
	import comtypes
	comtypes.CoUninitialize()


def choose_folder(owner=None, initial_folder=None, title=None):
	"""
	Displays the 'Select Folder' dialog box of Windows. COM must be initialized in the calling thread, in a
	single-threaded apartment (see initialize_com).

	:param owner: The handle of the window that owns the dialog box
	:param initial_folder: The folder displayed at first, or its nearest existing parent folder
	:param title: The title of the dialog box
	:return: The chosen folder, or None if the dialog box is cancelled
	"""
	return _choose(_FOS_PICKFOLDERS, owner, initial_folder, title)


def choose_file(owner=None, initial_folder=None, title=None, file_types=PYTHON_FILE_TYPES, ok_label=None):
	"""
	Displays the 'Open' dialog box of Windows to choose an existing file. COM must be initialized in the calling thread,
	in a single-threaded apartment (see initialize_com).

	:param owner: The handle of the window that owns the dialog box
	:param initial_folder: The folder displayed at first, or its nearest existing parent folder
	:param title: The title of the dialog box
	:param file_types: The types of files that can be chosen: (name, pattern like '*.py'), the first one at first
	:param ok_label: The label of the OK button, 'Open' by default
	:return: The chosen file, or None if the dialog box is cancelled
	"""
	return _choose(_FOS_FILEMUSTEXIST, owner, initial_folder, title, file_types, ok_label)


def _choose(options, owner, initial_folder, title, file_types=(), ok_label=None):
	"""
	Displays the dialog box of Windows that chooses a folder or a file.

	:param options: The options of the dialog box: _FOS_PICKFOLDERS to choose a folder
	:return: The chosen folder or file, or None if the dialog box is cancelled
	"""
	import comtypes
	interfaces = _file_dialog_interfaces()
	dialog = comtypes.CoCreateInstance(
		interfaces.CLSID_FileOpenDialog, interface=interfaces.IFileOpenDialog, clsctx=comtypes.CLSCTX_INPROC_SERVER)
	dialog.SetOptions(dialog.GetOptions() | options | _FOS_FORCEFILESYSTEM | _FOS_PATHMUSTEXIST | _FOS_NOCHANGEDIR)
	filter_specs = (_COMDLG_FILTERSPEC * len(file_types))(*file_types)  # kept until the dialog box is closed
	if file_types:
		dialog.SetFileTypes(len(file_types), ctypes.addressof(filter_specs))
	if title:
		dialog.SetTitle(title)
	if ok_label:
		dialog.SetOkButtonLabel(ok_label)
	folder = _existing_folder(initial_folder)
	if folder is not None:
		item = ctypes.POINTER(interfaces.IShellItem)()
		if interfaces.SHCreateItemFromParsingName(
				str(folder), None, ctypes.byref(interfaces.IShellItem._iid_), ctypes.byref(item)) >= 0 and item:
			dialog.SetFolder(item)
	try:
		dialog.Show(owner)
	except comtypes.COMError as error:
		if error.hresult & 0xFFFFFFFF == _ERROR_CANCELLED:
			return None
		raise
	address = dialog.GetResult().GetDisplayName(_SIGDN_FILESYSPATH)
	try:
		return ctypes.wstring_at(address)
	finally:
		interfaces.CoTaskMemFree(address)


def show_error(owner, instruction, details='', icons_folder=ICONS_FOLDER, title=TITLE):
	"""
	Displays an error message with the icon error.ico, in a task dialog of Windows. Without the task dialogs (version 5
	of the common controls), the message is displayed in a message box, with the error icon of Windows.

	:param owner: The handle of the window disabled until the message is closed, or None
	:param instruction: What cannot be done, displayed in large characters
	:param details: The details of the error
	:param icons_folder: The folder of the icons
	:param title: The title of the message
	"""
	win = _windows_functions()
	if hasattr(win, 'TaskDialogIndirect') and _show_task_dialog(
			win, owner, instruction, details, Path(icons_folder) / _ERROR_ICON, title):
		return
	message = instruction + '\n\n' + details if details else instruction
	win.MessageBoxW(owner, message, title, win32con.MB_OK | win32con.MB_ICONERROR)


def _show_task_dialog(win, owner, instruction, details, icon_path, title):
	"""Displays a task dialog with an OK button and the icon of a file. Returns False if it cannot be displayed."""
	config = _TASKDIALOGCONFIG()
	config.cbSize = ctypes.sizeof(config)
	config.hwndParent = owner
	config.dwFlags = _TDF_ALLOW_DIALOG_CANCELLATION | _TDF_POSITION_RELATIVE_TO_WINDOW
	config.dwCommonButtons = _TDCBF_OK_BUTTON
	config.pszWindowTitle = title
	config.pszMainInstruction = instruction
	config.pszContent = details or None
	icon = _load_icon_file(icon_path, _scaled(32, _window_dpi(owner)))
	if icon:
		config.dwFlags |= _TDF_USE_HICON_MAIN
		config.hMainIcon = icon
	else:
		config.hMainIcon = _TD_ERROR_ICON
	try:
		return win.TaskDialogIndirect(ctypes.pointer(config), None, None, None) >= _S_OK
	finally:
		if icon:
			win32gui.DestroyIcon(icon)


class SettingsWindow(object):
	"""
	The Settings window of Pywinauto Recorder: a modal dialog box, displayed by show() until it is closed.

	.. code-block:: python
		:caption: Example of code displaying the Settings window::

			from pywinauto_recorder.settings import load_settings, save_settings
			from pywinauto_recorder.settings_window import SettingsWindow

			new_settings = SettingsWindow(load_settings(), on_ok=save_settings).show()
	"""

	def __init__(self, settings, on_ok=None, icons_folder=ICONS_FOLDER):
		"""
		:param settings: The settings displayed at first
		:param on_ok: The function called with the new settings when the OK button is pressed. If it raises an error,
			the error is displayed and the window stays open.
		:param icons_folder: The folder of the icons
		"""
		self.settings = settings
		self.on_ok = on_ok
		self.icons_folder = Path(icons_folder)
		self.hwnd = None
		"""The handle of the window while it is displayed."""
		self.pages = []
		"""The handles of the pages of the tabs while the window is displayed: GENERAL_PAGE and SHORTCUTS_PAGE."""
		self.result = None
		"""The new settings, after the OK button is pressed."""
		self.thread = None
		"""The thread of the window, when it is displayed by open_settings_window."""
		self._icons = []
		self._fonts = []
		self._brushes = {}
		self._message_maps = []
		self._message_filter = None
		self._check_icon = None
		self._title_font = None
		self._code_font = None
		self._box_size = _CHECK_BOX_SIZE
		self._gap = _CHECK_BOX_GAP
		self._high_contrast = False

	def show(self):
		"""
		Displays the window until it is closed.

		:return: The new settings if the OK button is pressed, None otherwise
		"""
		com_initialized = initialize_com()  # for the 'Select Folder' dialog box
		win = _windows_functions()
		controls = _INITCOMMONCONTROLSEX(ctypes.sizeof(_INITCOMMONCONTROLSEX), _ICC_TAB_CLASSES | _ICC_HOTKEY_CLASS)
		win.InitCommonControlsEx(ctypes.byref(controls))
		hook = self._install_message_filter()
		try:
			message_map = self._page_message_map(self._on_init_dialog)
			message_map.update({win32con.WM_CLOSE: _safe(self._on_close), _WM_FOREGROUND: _safe(self._on_foreground)})
			win32gui.DialogBoxIndirect(win32gui.GetModuleHandle(None), self._template(), 0, message_map)
		finally:
			if hook:
				win.UnhookWindowsHookEx(hook)
			self.hwnd = None
			self.pages = []
			self._message_maps = []
			self._message_filter = None
			self._free_resources()
			if com_initialized:
				import comtypes
				comtypes.CoUninitialize()
		return self.result

	def is_open(self):
		"""Returns True while the window is displayed by open_settings_window."""
		return self.thread is not None and self.thread.is_alive()

	def bring_to_foreground(self):
		"""Displays the window above the other windows, and restores it if it is minimized."""
		hwnd = self.hwnd
		if hwnd:
			win = _windows_functions()
			win.ShowWindow(hwnd, win32con.SW_RESTORE if win.IsIconic(hwnd) else win32con.SW_SHOW)
			win.SetForegroundWindow(hwnd)

	def close(self):
		"""Closes the window, like its Cancel button. It can be called from another thread."""
		hwnd = self.hwnd
		if hwnd:
			_windows_functions().PostMessageW(hwnd, win32con.WM_COMMAND, win32con.IDCANCEL, 0)

	def _page_message_map(self, on_init_dialog):
		"""Returns the message map of the window or of a page: the messages of the controls are processed by name."""
		return {
			win32con.WM_INITDIALOG: _safe(on_init_dialog),
			win32con.WM_COMMAND: _safe(self._on_command),
			_WM_NOTIFY: _safe(self._on_notify),
			win32con.WM_CTLCOLORSTATIC: _safe(self._on_ctl_color_static)}

	def _template(self):
		"""
		Returns the dialog template of the window. The sizes are in dialog units, a quarter of the average width of the
		characters horizontally, and an eighth of their height vertically.

		The tab control is the last control: the pages are displayed above it, and it is the last control reached with
		the TAB key, like in the property sheets of Windows.
		"""
		tab_stop = win32con.WS_CHILD | win32con.WS_VISIBLE | win32con.WS_TABSTOP
		style = (
			win32con.WS_POPUP | win32con.WS_CAPTION | win32con.WS_SYSMENU | win32con.DS_MODALFRAME |
			win32con.DS_SETFONT | win32con.DS_CENTER)
		return [
			[TITLE, (0, 0, 320, 282), style, win32con.WS_EX_APPWINDOW, (9, 'Segoe UI')],
			[_BUTTON, '&Help', IDC_HELP, (6, 262, 52, 14), tab_stop | win32con.BS_PUSHBUTTON],
			[_BUTTON, 'OK', win32con.IDOK, (204, 262, 52, 14), tab_stop | win32con.BS_DEFPUSHBUTTON],
			[_BUTTON, 'Cancel', win32con.IDCANCEL, (262, 262, 52, 14), tab_stop | win32con.BS_PUSHBUTTON],
			[_TAB_CONTROL, '', IDC_TABS, (6, 6, 308, 250), tab_stop | win32con.WS_CLIPSIBLINGS]]

	@staticmethod
	def _page_template():
		"""Returns the dialog template of a page without its controls: a child dialog box of the window."""
		style = win32con.WS_CHILD | _DS_CONTROL | win32con.DS_SETFONT
		return [['', (0, 0, 302, 234), style, _WS_EX_CONTROLPARENT, (9, 'Segoe UI')]]

	def _general_template(self):
		"""
		Returns the dialog template of the page "General": the options of the generated code at the top, and the output
		folder at the bottom. The order of the controls is the order of the TAB key.
		"""
		output_folder = self.settings.output_folder or str(DEFAULT_OUTPUT_FOLDER)
		child = win32con.WS_CHILD | win32con.WS_VISIBLE
		tab_stop = child | win32con.WS_TABSTOP
		text = child | win32con.SS_LEFTNOWORDWRAP | win32con.SS_NOPREFIX | win32con.SS_ENDELLIPSIS
		template = self._page_template()

		def add(class_atom, text_, control_id, rect, control_style):
			template.append([class_atom, text_, control_id, rect, control_style])

		add(_STATIC, '', IDC_CODE_ICON, (6, 8, 20, 20), child | win32con.SS_ICON)
		add(_STATIC, 'Generated code', IDC_CODE_TITLE, (34, 8, 262, 13), text)
		add(_STATIC, 'How your actions are written in the recorded script.', IDC_CODE_TEXT, (34, 22, 262, 10), text)
		y = 35
		for option in _CODE_OPTIONS:
			check_box_style = tab_stop | win32con.BS_AUTOCHECKBOX
			if not option.implemented:
				check_box_style |= win32con.WS_DISABLED
			add(_BUTTON, option.label, option.check_box_id, (34, y, 262, 14), check_box_style)
			add(_STATIC, ' ' + option.code + ' ', option.code_id, (52, y + 15, 200, 11), text | win32con.SS_CENTERIMAGE)
			y += 30
		y += 4  # under the code of the last option
		add(_STATIC, '', IDC_SEPARATOR, (6, y, 292, 1), child | win32con.SS_ETCHEDHORZ)
		y += 7
		add(_STATIC, '', IDC_FOLDER_ICON, (6, y + 2, 20, 20), child | win32con.SS_ICON)
		add(_STATIC, 'Each recording is saved in a new file "recorded <date>.py".', IDC_FOLDER_TEXT,
		    (34, y + 14, 262, 10), text)
		# The title is just before the edit box: it is the name of the edit box for the accessibility tools
		add(_STATIC, 'Output folder', IDC_FOLDER_TITLE, (34, y, 262, 13), text)
		add(_EDIT, output_folder, IDC_FOLDER_EDIT, (34, y + 27, 206, 14),
		    tab_stop | win32con.WS_BORDER | win32con.ES_AUTOHSCROLL)
		add(_BUTTON, '&Browse...', IDC_BROWSE, (246, y + 27, 52, 14), tab_stop | win32con.BS_PUSHBUTTON)
		add(_BUTTON, '&Open', IDC_OPEN, (34, y + 45, 58, 14), tab_stop | win32con.BS_PUSHBUTTON)
		add(_BUTTON, '&Default', IDC_DEFAULT, (96, y + 45, 58, 14), tab_stop | win32con.BS_PUSHBUTTON)
		return template

	@classmethod
	def _shortcuts_template(cls):
		"""Returns the dialog template of the page "Keyboard shortcuts": an action and its hotkey control by row."""
		child = win32con.WS_CHILD | win32con.WS_VISIBLE
		tab_stop = child | win32con.WS_TABSTOP
		text = child | win32con.SS_LEFTNOWORDWRAP | win32con.SS_NOPREFIX | win32con.SS_ENDELLIPSIS
		paragraph = child | win32con.SS_LEFT | win32con.SS_NOPREFIX
		template = cls._page_template()

		def add(class_atom, text_, control_id, rect, control_style):
			template.append([class_atom, text_, control_id, rect, control_style])

		add(_STATIC, '', IDC_SHORTCUTS_ICON, (6, 8, 20, 20), child | win32con.SS_ICON)
		add(_STATIC, 'Keyboard shortcuts', IDC_SHORTCUTS_TITLE, (34, 8, 262, 13), text)
		add(_STATIC, 'They start the actions of Pywinauto Recorder in all the applications. Click in a field, then '
		    'press the new keyboard shortcut.', IDC_SHORTCUTS_TEXT, (34, 22, 262, 18), paragraph)
		y = 48
		for row in _SHORTCUT_ROWS:
			# The label is just before the hotkey control: it is its name for the accessibility tools
			add(_STATIC, row.action.label, row.label_id, (34, y + 2, 156, 10), text)
			add(_HOTKEY_CONTROL, '', row.hotkey_id, (194, y, 104, 14), tab_stop | win32con.WS_BORDER)
			y += 22
		add(_STATIC, 'CTRL or ALT is required, except with the function keys F1 to F24. Backspace removes a keyboard '
		    'shortcut.', IDC_SHORTCUTS_HINT, (34, y + 6, 262, 18), paragraph)
		add(_BUTTON, 'Default', IDC_SHORTCUTS_DEFAULT, (34, y + 30, 58, 14), tab_stop | win32con.BS_PUSHBUTTON)
		return template

	def _item(self, control_id):
		"""Returns a control of the window or of one of its pages, or None."""
		win = _windows_functions()
		for dialog in [self.hwnd] + list(self.pages):
			if dialog:
				control = win.GetDlgItem(dialog, control_id)
				if control:
					return control
		return None

	def _load_icon(self, name, size):
		"""Loads an icon of the folder of the icons, at a size in pixels. The icon is destroyed with the window."""
		icon = _load_icon_file(self.icons_folder / name, size)
		if icon:
			self._icons.append(icon)
		return icon

	def _on_init_dialog(self, hwnd, msg, wparam, lparam):
		win = _windows_functions()
		self.hwnd = hwnd
		dpi = _window_dpi(hwnd)
		self._high_contrast = _is_high_contrast()
		small_size, large_size = _scaled(16, dpi), _scaled(32, dpi)
		for icon_type, size in ((0, small_size), (1, large_size)):  # ICON_SMALL, ICON_BIG
			icon = self._load_icon(_WINDOW_ICON, size)
			if icon:
				win.SendMessageW(hwnd, _WM_SETICON, icon_type, icon)
		self._set_button_icons(hwnd, small_size)
		dialog_font = win.SendMessageW(hwnd, win32con.WM_GETFONT, 0, 0)
		self._title_font = self._font(dialog_font, height_ratio=1.4, weight=_FW_SEMIBOLD)
		self._code_font = self._font(dialog_font, face='Consolas')
		self._create_tabs(win.GetDlgItem(hwnd, IDC_TABS))
		# The focus is on the OK button: Enter closes the window, and the folder is not selected in the edit box
		win.SetFocus(win.GetDlgItem(hwnd, win32con.IDOK))
		# The window is displayed after this message: it is brought to the foreground then
		win.PostMessageW(hwnd, _WM_FOREGROUND, 0, 0)
		return False  # the focus is set

	def _create_tabs(self, tab):
		"""Adds the tabs to the tab control, and creates their pages in its display area."""
		win = _windows_functions()
		for index, title in enumerate(('General', 'Keyboard shortcuts')):
			item = _TCITEMW(mask=_TCIF_TEXT, pszText=title)
			win.SendMessageW(tab, _TCM_INSERTITEMW, index, ctypes.addressof(item))
		# The display area of the tab control is below its tabs: they are inserted before
		rect = self._client_rect(tab)
		win.SendMessageW(tab, _TCM_ADJUSTRECT, False, ctypes.addressof(rect))
		for template, on_init_dialog in (
				(self._general_template(), self._on_init_general_page),
				(self._shortcuts_template(), self._on_init_shortcuts_page)):
			message_map = self._page_message_map(on_init_dialog)
			self._message_maps.append(message_map)
			page = win32gui.CreateDialogIndirect(win32gui.GetModuleHandle(None), template, self.hwnd, message_map, 0)
			self.pages.append(page)
			win.SetWindowPos(
				page, _HWND_TOP, rect.left, rect.top, rect.right - rect.left, rect.bottom - rect.top, _SWP_NOACTIVATE)
		self._select_page(GENERAL_PAGE)

	def _init_page(self, page, section_icons):
		"""Draws the background of a page like the tabs of the theme, and sets the icons and the fonts of its titles."""
		win = _windows_functions()
		if hasattr(win, 'EnableThemeDialogTexture'):
			win.EnableThemeDialogTexture(page, _ETDT_ENABLETAB)
		large_size = _scaled(32, _window_dpi(page))
		for control_id, name in section_icons:
			icon = self._load_icon(name, large_size)
			if icon:
				win.SendMessageW(win.GetDlgItem(page, control_id), _STM_SETICON, icon, 0)
		for control_id in _TITLE_IDS:
			title = win.GetDlgItem(page, control_id)
			if title:
				win.SendMessageW(title, win32con.WM_SETFONT, self._title_font, 0)

	def _set_button_icons(self, dialog, size):
		"""Sets the small icons of the buttons of the window or of a page (see _BUTTON_ICONS)."""
		win = _windows_functions()
		for control_id, name in _BUTTON_ICONS:
			button = win.GetDlgItem(dialog, control_id)
			icon = self._load_icon(name, size) if button else None
			if icon:
				win.SendMessageW(button, _BM_SETIMAGE, win32con.IMAGE_ICON, icon)

	def _on_init_general_page(self, page, msg, wparam, lparam):
		win = _windows_functions()
		dpi = _window_dpi(page)
		self._init_page(page, [icon for icon in _SECTION_ICONS if icon[0] in (IDC_CODE_ICON, IDC_FOLDER_ICON)])
		self._set_button_icons(page, _scaled(16, dpi))
		# The boxes of the check boxes, as large as possible in the height of the check boxes
		check_box_rect = self._client_rect(win.GetDlgItem(page, _CODE_OPTIONS[0].check_box_id))
		self._box_size = max(13, min(_scaled(_CHECK_BOX_SIZE, dpi), check_box_rect.bottom - check_box_rect.top - 2))
		self._gap = _scaled(_CHECK_BOX_GAP, dpi)
		self._check_icon = self._load_icon(_CHECK_ICON, self._box_size)
		for option in _CODE_OPTIONS:
			checked = option.implemented and bool(getattr(self.settings, option.name, False))
			win.SendMessageW(win.GetDlgItem(page, option.check_box_id), _BM_SETCHECK, _BST_CHECKED if checked else 0, 0)
			code = win.GetDlgItem(page, option.code_id)
			win.SendMessageW(code, win32con.WM_SETFONT, self._code_font, 0)
			self._fit_code_sample(code, self._code_font, check_box_rect.left + 1 + self._box_size + self._gap)
		return False

	def _on_init_shortcuts_page(self, page, msg, wparam, lparam):
		self._init_page(page, [icon for icon in _SECTION_ICONS if icon[0] == IDC_SHORTCUTS_ICON])
		self._set_shortcuts(getattr(self.settings, 'keyboard_shortcuts', DEFAULT_SHORTCUTS), page)
		return False

	def _set_shortcuts(self, keyboard_shortcuts, page=None):
		"""Displays keyboard shortcuts in the hotkey controls. An unknown keyboard shortcut has its default value."""
		win = _windows_functions()
		for row in _SHORTCUT_ROWS:
			try:
				shortcut = parse_shortcut(keyboard_shortcuts.get(row.action.name, row.action.default))
			except ValueError:
				shortcut = parse_shortcut(row.action.default)
			hotkey = win.GetDlgItem(page, row.hotkey_id) if page else self._item(row.hotkey_id)
			win.SendMessageW(hotkey, _HKM_SETHOTKEY, to_hotkey(shortcut), 0)

	def _shortcuts_of_the_hotkeys(self):
		"""
		Returns the keyboard shortcuts typed in the hotkey controls, and their first problem.

		:return: The keyboard shortcuts (Shortcut or None) by action name, and None or (the names of the actions, the
			main instruction and the details of an error message)
		"""
		win = _windows_functions()
		shortcuts = {}
		for row in _SHORTCUT_ROWS:
			try:
				value = win.SendMessageW(self._item(row.hotkey_id), _HKM_GETHOTKEY, 0, 0)
				shortcuts[row.action.name] = from_hotkey(value)
			except ValueError as error:
				return shortcuts, ([row.action.name], 'The keyboard shortcut of "' + row.action.label +
				                   '" cannot be used', str(error))
		return shortcuts, find_problem(shortcuts)

	def _select_page(self, index):
		"""Displays the page of a tab, and selects the tab."""
		win = _windows_functions()
		tab = self._item(IDC_TABS)
		if win.SendMessageW(tab, _TCM_GETCURSEL, 0, 0) != index:
			win.SendMessageW(tab, _TCM_SETCURSEL, index, 0)
		for page_index, page in enumerate(self.pages):
			if page_index == index:
				win.ShowWindow(page, win32con.SW_SHOW)
		for page_index, page in enumerate(self.pages):
			if page_index != index:
				win.ShowWindow(page, win32con.SW_HIDE)

	def _selected_page(self):
		return _windows_functions().SendMessageW(self._item(IDC_TABS), _TCM_GETCURSEL, 0, 0)

	def _select_next_page(self, step):
		"""Selects the next tab (CTRL+TAB) or the previous one (CTRL+SHIFT+TAB), and gives the focus to the tabs."""
		if self.pages:
			self._select_page((self._selected_page() + step) % len(self.pages))
			_windows_functions().SetFocus(self._item(IDC_TABS))

	def _install_message_filter(self):
		"""
		Installs a filter of the messages of the thread of the window, read before the dialog box (WH_MSGFILTER).

		:return: The hook, to remove with UnhookWindowsHookEx, or None
		"""
		win = _windows_functions()

		def message_filter(code, wparam, lparam):
			try:
				if code == _MSGF_DIALOGBOX and self._filter_message(_MSG.from_address(lparam)):
					return 1
			except Exception:
				traceback.print_exc()
			return win.CallNextHookEx(None, code, wparam, lparam)

		self._message_filter = _HOOKPROC(message_filter)  # kept while the hook is installed
		return win.SetWindowsHookExW(_WH_MSGFILTER, self._message_filter, None, win.GetCurrentThreadId())

	def _filter_message(self, msg):
		"""
		Processes a message of the window before the dialog box. CTRL+TAB and CTRL+PAGE DOWN select the next tab, like
		in the property sheets of Windows. ALT+key typed in a hotkey control is a keyboard shortcut, not the mnemonic of
		a button.

		:return: True if the message is processed
		"""
		win = _windows_functions()
		tab_key = msg.message == _WM_KEYDOWN and msg.wParam in (_VK_TAB, _VK_PRIOR, _VK_NEXT)
		if not (tab_key or msg.message == _WM_SYSCHAR) or not self.hwnd or not (
				msg.hwnd == self.hwnd or win.IsChild(self.hwnd, msg.hwnd)):
			return False  # another message, or a message of another window, like an error message
		in_hotkey = _class_name(msg.hwnd) == _HOTKEY_CONTROL
		if msg.message == _WM_SYSCHAR:
			return in_hotkey
		if win.GetKeyState(_VK_CONTROL) >= 0 or (msg.wParam != _VK_TAB and in_hotkey):  # CTRL+PAGE UP can be a shortcut
			return False
		if msg.wParam == _VK_TAB:
			self._select_next_page(-1 if win.GetKeyState(_VK_SHIFT) < 0 else 1)
		else:
			self._select_next_page(-1 if msg.wParam == _VK_PRIOR else 1)
		return True

	def _on_foreground(self, hwnd, msg, wparam, lparam):
		_windows_functions().SetForegroundWindow(hwnd)
		return True

	def _client_rect(self, control):
		"""Returns the rectangle of a control in the client area of its parent: the window or a page."""
		win = _windows_functions()
		rect = _RECT()
		win.GetWindowRect(control, ctypes.byref(rect))
		win.MapWindowPoints(None, win.GetParent(control), ctypes.byref(rect), 2)
		return rect

	def _font(self, font, height_ratio=1.0, weight=None, face=None):
		"""Returns a font derived from another font. It is deleted with the window."""
		win = _windows_functions()
		log_font = _LOGFONTW()
		if not font or not win.GetObjectW(font, ctypes.sizeof(log_font), ctypes.byref(log_font)):
			return font
		log_font.lfHeight = int(round(log_font.lfHeight * height_ratio))
		if weight:
			log_font.lfWeight = weight
		if face:
			log_font.lfFaceName = face
		new_font = win.CreateFontIndirectW(ctypes.byref(log_font))
		if not new_font:
			return font
		self._fonts.append(new_font)
		return new_font

	def _fit_code_sample(self, code, font, left):
		"""Places a code sample under the text of its check box, and fits its width to its text."""
		win = _windows_functions()
		rect = self._client_rect(code)
		text = _window_text(code)
		size = _SIZE()
		hdc = win.GetDC(code)
		try:
			old_font = win.SelectObject(hdc, font)
			win.GetTextExtentPoint32W(hdc, text, len(text), ctypes.byref(size))
			win.SelectObject(hdc, old_font)
		finally:
			win.ReleaseDC(code, hdc)
		height = max(rect.bottom - rect.top, size.cy + 2)
		win.SetWindowPos(code, None, left, rect.top, size.cx, height, _SWP_NOZORDER | _SWP_NOACTIVATE)

	def _brush(self, color):
		if color not in self._brushes:
			self._brushes[color] = _windows_functions().CreateSolidBrush(color)
		return self._brushes[color]

	def _free_resources(self):
		win = _windows_functions()
		for icon in self._icons:
			win32gui.DestroyIcon(icon)
		for gdi_object in self._fonts + list(self._brushes.values()):
			win.DeleteObject(gdi_object)
		self._icons, self._fonts, self._brushes, self._check_icon = [], [], {}, None

	@staticmethod
	def _draw_page_background(control, hdc, rect=None):
		"""Draws the background of the page of a control, like the tabs of the theme, in the context of the control."""
		win = _windows_functions()
		if hasattr(win, 'DrawThemeParentBackground') and \
				win.DrawThemeParentBackground(control, hdc, ctypes.byref(rect) if rect else None) >= _S_OK:
			return
		if rect is None:
			rect = _RECT()
			win.GetClientRect(control, ctypes.byref(rect))
		win.FillRect(hdc, ctypes.byref(rect), win.GetSysColorBrush(_COLOR_BTNFACE))

	def _on_ctl_color_static(self, hwnd, msg, hdc, control):
		"""Colors the titles, the descriptions and the code samples, except with a high contrast theme."""
		if self._high_contrast:
			return 0
		win = _windows_functions()
		control_id = win.GetDlgCtrlID(control)
		if control_id in _TITLE_IDS:
			win.SetTextColor(hdc, win.GetSysColor(_COLOR_HOTLIGHT))
		elif control_id in _TEXT_IDS:
			win.SetTextColor(hdc, _rgb(96, 96, 96))
		elif control_id in _CODE_IDS:
			implemented = _CODE_IDS[control_id].implemented
			background = _rgb(230, 230, 230) if implemented else _rgb(236, 236, 236)
			win.SetTextColor(hdc, _rgb(51, 51, 51) if implemented else win.GetSysColor(_COLOR_GRAYTEXT))
			win.SetBkColor(hdc, background)
			return self._brush(background)
		else:
			return 0
		# The text is drawn on the background of the page
		self._draw_page_background(control, hdc)
		win.SetBkMode(hdc, _TRANSPARENT)
		return win.GetStockObject(_NULL_BRUSH)

	def _on_notify(self, hwnd, msg, wparam, lparam):
		"""Displays the page of the selected tab, and draws the check boxes: a large box with the icon check.ico."""
		header = _NMHDR.from_address(lparam)
		if header.idFrom == IDC_TABS and header.code == _TCN_SELCHANGE:
			self._select_page(self._selected_page())
			return 0
		if header.code != _NM_CUSTOMDRAW or header.idFrom not in _CHECK_BOX_IDS:
			return 0
		draw = _NMCUSTOMDRAW.from_address(lparam)
		result = _CDRF_DODEFAULT
		if draw.dwDrawStage == _CDDS_PREPAINT:
			self._draw_check_box(draw)
			result = _CDRF_SKIPDEFAULT
		_windows_functions().SetWindowLongPtrW(hwnd, _DWLP_MSGRESULT, result)
		return True

	def _draw_check_box(self, draw):
		win = _windows_functions()
		control, hdc, state = draw.hdr.hwndFrom, draw.hdc, draw.uItemState
		rect = _RECT(draw.rc.left, draw.rc.top, draw.rc.right, draw.rc.bottom)
		enabled = bool(win.IsWindowEnabled(control))
		checked = win.SendMessageW(control, _BM_GETCHECK, 0, 0) == _BST_CHECKED
		hot, pressed = enabled and bool(state & _CDIS_HOT), enabled and bool(state & _CDIS_SELECTED)
		self._draw_page_background(control, hdc, rect)
		# The box
		box = self._box_size
		top = rect.top + (rect.bottom - rect.top - box) // 2
		box_rect = _RECT(rect.left + 1, top, rect.left + 1 + box, top + box)
		background = _COLOR_WINDOW if enabled and not pressed else _COLOR_BTNFACE
		win.FillRect(hdc, ctypes.byref(box_rect), win.GetSysColorBrush(background))
		frame = win.GetSysColorBrush(_COLOR_GRAYTEXT if not enabled else _COLOR_HOTLIGHT if hot else _COLOR_WINDOWTEXT)
		win.FrameRect(hdc, ctypes.byref(box_rect), frame)
		if hot:  # a thicker frame under the mouse cursor
			inner_rect = _RECT(box_rect.left + 1, box_rect.top + 1, box_rect.right - 1, box_rect.bottom - 1)
			win.FrameRect(hdc, ctypes.byref(inner_rect), frame)
		if checked and self._check_icon:
			win.DrawIconEx(hdc, box_rect.left, box_rect.top, self._check_icon, box, box, 0, None, _DI_NORMAL)
		# The text
		text = _window_text(control)
		font = win.SendMessageW(control, win32con.WM_GETFONT, 0, 0)
		old_font = win.SelectObject(hdc, font) if font else None
		win.SetBkMode(hdc, _TRANSPARENT)
		win.SetTextColor(hdc, win.GetSysColor(_COLOR_BTNTEXT if enabled else _COLOR_GRAYTEXT))
		text_rect = _RECT(box_rect.right + self._gap, rect.top, rect.right, rect.bottom)
		flags = _DT_LEFT | _DT_VCENTER | _DT_SINGLELINE | _DT_NOPREFIX | _DT_END_ELLIPSIS
		win.DrawTextW(hdc, text, -1, ctypes.byref(text_rect), flags)
		if state & _CDIS_FOCUS and state & _CDIS_SHOWKEYBOARDCUES:
			focus_rect = _RECT(text_rect.left, text_rect.top, text_rect.right, text_rect.bottom)
			win.DrawTextW(hdc, text, -1, ctypes.byref(focus_rect), flags | _DT_CALCRECT)
			height = focus_rect.bottom - focus_rect.top
			focus_rect.top = rect.top + (rect.bottom - rect.top - height) // 2
			focus_rect.bottom = focus_rect.top + height
			focus_rect.left, focus_rect.right = focus_rect.left - 2, min(focus_rect.right + 2, rect.right)
			win.DrawFocusRect(hdc, ctypes.byref(focus_rect))
		if old_font:
			win.SelectObject(hdc, old_font)

	def _on_command(self, hwnd, msg, wparam, lparam):
		control_id, notification = wparam & 0xFFFF, (wparam >> 16) & 0xFFFF
		if notification != win32con.BN_CLICKED:
			return 0
		if control_id == win32con.IDOK and hwnd == self.hwnd:
			self._ok()
		elif control_id == win32con.IDCANCEL and hwnd == self.hwnd:
			win32gui.EndDialog(hwnd, win32con.IDCANCEL)
		elif control_id == IDC_BROWSE:
			self._browse()
		elif control_id == IDC_OPEN:
			folder = expand_folder(self._folder_text())
			try:
				open_folder(folder)
			except OSError as error:
				self._error('The folder cannot be opened', str(folder) + '\n\n' + str(error))
		elif control_id == IDC_DEFAULT:
			_windows_functions().SetWindowTextW(self._item(IDC_FOLDER_EDIT), str(DEFAULT_OUTPUT_FOLDER))
		elif control_id == IDC_SHORTCUTS_DEFAULT:
			self._set_shortcuts(DEFAULT_SHORTCUTS)
		elif control_id == IDC_HELP:
			webbrowser.open(HELP_URL_KEYBOARD_SHORTCUTS if self._selected_page() == SHORTCUTS_PAGE else HELP_URL)
		else:
			return 0
		return True

	def _on_close(self, hwnd, msg, wparam, lparam):
		win32gui.EndDialog(hwnd, win32con.IDCANCEL)
		return True

	def _folder_text(self):
		return _window_text(self._item(IDC_FOLDER_EDIT))

	def _is_checked(self, control_id):
		return _windows_functions().SendMessageW(self._item(control_id), _BM_GETCHECK, 0, 0) == _BST_CHECKED

	def _browse(self):
		try:
			folder = choose_folder(self.hwnd, expand_folder(self._folder_text()), 'Output folder of the recorded scripts')
		except Exception as error:
			self._error('The folder cannot be chosen', str(error))
			return
		if folder:
			_windows_functions().SetWindowTextW(self._item(IDC_FOLDER_EDIT), folder)

	def _ok(self):
		"""Checks the keyboard shortcuts and the output folder, gives the new settings to on_ok, closes the window."""
		win = _windows_functions()
		shortcuts, problem = self._shortcuts_of_the_hotkeys()
		if problem:
			names, instruction, details = problem
			self._select_page(SHORTCUTS_PAGE)
			self._error(instruction, details)
			win.SetFocus(self._item({row.action.name: row.hotkey_id for row in _SHORTCUT_ROWS}[names[0]]))
			return
		text = self._folder_text().strip()
		folder = expand_folder(text)
		try:
			folder.mkdir(parents=True, exist_ok=True)
		except OSError as error:
			self._select_page(GENERAL_PAGE)
			self._error('The output folder cannot be created', str(folder) + '\n\n' + str(error))
			win.SetFocus(self._item(IDC_FOLDER_EDIT))
			return
		values = {option.name: self._is_checked(option.check_box_id) for option in _CODE_OPTIONS if option.implemented}
		keyboard_shortcuts = {name: str(shortcut) if shortcut else '' for name, shortcut in shortcuts.items()}
		new_settings = Settings(output_folder=text, keyboard_shortcuts=keyboard_shortcuts, **values)
		if self.on_ok is not None:
			try:
				self.on_ok(new_settings)
			except Exception as error:
				self._error('The settings cannot be saved', str(error))
				return
		self.result = new_settings
		win32gui.EndDialog(self.hwnd, win32con.IDOK)

	def _error(self, instruction, details):
		"""Displays an error with the icon error.ico. The window is disabled until the error is closed."""
		show_error(self.hwnd, instruction, details, self.icons_folder)


_lock = threading.Lock()
_window = None
"""The Settings window displayed by open_settings_window."""


def open_settings_window(settings, on_ok=None, icons_folder=ICONS_FOLDER):
	"""
	Displays the Settings window in its own thread, or brings it to the foreground if it is already displayed.

	:param settings: The settings displayed at first
	:param on_ok: The function called with the new settings when the OK button is pressed, in the thread of the window
	:param icons_folder: The folder of the icons
	:return: The SettingsWindow
	"""
	global _window
	with _lock:
		if _window is not None and _window.is_open():
			_window.bring_to_foreground()
			return _window
		window = SettingsWindow(settings, on_ok, icons_folder)
		window.thread = threading.Thread(target=window.show, name='Settings window', daemon=True)
		_window = window
		window.thread.start()
		return window


def close_settings_window():
	"""Closes the Settings window if it is displayed, like its Cancel button."""
	window = _window
	if window is not None:
		window.close()
