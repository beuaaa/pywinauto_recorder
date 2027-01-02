# -*- coding: utf-8 -*-
"""
Tests of the Pywinauto Recorder application (pywinauto_recorder/app.py).

They need no application under test and no user interaction, so they run in the CI.
"""

import ctypes
import itertools
import pathlib
import re
import warnings

import pytest

import pywinauto_recorder
from pywinauto_recorder import app, core, recorder
from pywinauto_recorder import keyboard_shortcuts
from pywinauto_recorder import colors as recorder_colors
from pywinauto_recorder import settings as recorder_settings
from pywinauto_recorder import window_filtering
from pywinauto_recorder.settings import DEFAULT_OUTPUT_FOLDER, Settings, load_settings, save_settings
from pywinauto_recorder.keyboard_shortcuts import DEFAULT_SHORTCUTS, parse_shortcut

PACKAGE_DIR = pathlib.Path(pywinauto_recorder.__file__).resolve().parent


def test_app_has_main():
	"""Tests that the application is started by pywinauto_recorder.app.main."""
	assert callable(app.main)


def test_icons_are_in_the_package():
	"""Tests that the icons are in the package, where the application and the recorder search them."""
	icons_dir = PACKAGE_DIR / "Icons"
	for name in (
			"IconPyRec.ico", "record.ico", "stop.ico", "play.ico", "folder.ico", "search.ico", "light-on.ico",
			"settings.ico", "check.ico", "cross.ico", "power.ico", "help.ico", "comments.ico", "favourite.ico",
			"paste.ico", "folder-with-contents.ico", "components.ico", "home.ico", "error.ico"):
		assert (icons_dir / name).is_file(), name
	assert pathlib.Path(recorder.IconSet.path_icons).resolve() == PACKAGE_DIR


def test_command_pywinauto_recorder():
	"""Tests that installing the package installs the command 'pywinauto-recorder'."""
	from importlib import metadata
	try:
		distribution = metadata.distribution("pywinauto_recorder")
	except metadata.PackageNotFoundError:
		pytest.skip("The package is not installed")
	entry_points = [
		entry_point for entry_point in distribution.entry_points
		if entry_point.group == "console_scripts" and entry_point.name == "pywinauto-recorder"]
	assert len(entry_points) == 1
	assert entry_points[0].value == "pywinauto_recorder.app:main"


def test_python_m_pywinauto_recorder():
	"""Tests that the package can be started with 'python -m pywinauto_recorder'."""
	assert (PACKAGE_DIR / "__main__.py").is_file()
	assert "from pywinauto_recorder.app import main" in (PACKAGE_DIR / "__main__.py").read_text()


################################################################################################
#                                     Modes of the recorder                                    #
################################################################################################

@pytest.mark.parametrize("mode, value", [
	(recorder.RecorderMode.INITIALIZING, "Initializing"),
	(recorder.RecorderMode.RECORD, "Record"),
	(recorder.RecorderMode.PLAY, "Play"),
	(recorder.RecorderMode.INFO, "Info"),
	(recorder.RecorderMode.STOP, "Stop"),
	(recorder.RecorderMode.QUIT, "Quit"),
])
def test_recorder_mode_is_equal_to_its_value(mode, value):
	"""Tests that a mode is equal to its former string value, so that code comparing it with a string keeps working."""
	assert isinstance(mode, str)
	assert mode == value and value == mode
	assert mode in (value,)
	assert recorder.RecorderMode(value) is mode


class _FakeRecorder:
	"""Has the attribute used by the 'mode' property of the Recorder, without starting a recorder."""

	_mode = None


@pytest.mark.parametrize("value", ["Record", recorder.RecorderMode.RECORD])
def test_recorder_mode_setter_accepts_a_string_or_a_mode(value):
	"""Tests that the mode of the recorder can be set with a RecorderMode or with its value."""
	fake_recorder = _FakeRecorder()
	recorder.Recorder.mode.fset(fake_recorder, value)
	assert recorder.Recorder.mode.fget(fake_recorder) is recorder.RecorderMode.RECORD


def test_recorder_mode_setter_refuses_an_unknown_mode():
	"""Tests that the mode of the recorder cannot be set with an unknown value."""
	with pytest.raises(ValueError):
		recorder.Recorder.mode.fset(_FakeRecorder(), "Pause")


def test_recorder_mode_is_exported_by_the_package():
	"""Tests that RecorderMode can be imported from the package."""
	assert pywinauto_recorder.RecorderMode is recorder.RecorderMode


################################################################################################
#                                 Command line and file replay                                 #
################################################################################################

# Bandit B404 and B603 (subprocess): the tests run Pywinauto Recorder in a new process, with the current Python
import subprocess  # nosec B404
import sys
import types


def test_parse_arguments_without_argument():
	"""Tests the command line without argument: the recorder starts with its splash screen."""
	args = app.parse_arguments([])
	assert args.filename == ""
	assert args.no_splash_screen is False


def test_parse_arguments_with_a_script_and_no_splash_screen():
	"""Tests the command line with a script to replay and --no_splash_screen."""
	args = app.parse_arguments(["C:\\Scripts\\recorded file.py", "--no_splash_screen"])
	assert args.filename == "C:\\Scripts\\recorded file.py"
	assert args.no_splash_screen is True


@pytest.mark.parametrize("argv0, program_name", [
	("C:\\Python\\Lib\\site-packages\\pywinauto_recorder\\__main__.py", "python -m pywinauto_recorder"),
	("C:\\Program Files\\Pywinauto recorder\\pywinauto_recorder.exe", "pywinauto_recorder.exe"),
	("pywinauto-recorder", "pywinauto-recorder"),
	("", "python -m pywinauto_recorder"),
])
def test_program_name_in_the_help(monkeypatch, argv0, program_name):
	"""Tests the name of the program displayed by the help of the command line."""
	monkeypatch.setattr(sys, "argv", [argv0])
	monkeypatch.setattr(app.os.path, "basename", lambda path: path.replace("/", "\\").split("\\")[-1])
	assert app._program_name() == program_name


@pytest.mark.parametrize("ac_line_status, on_battery", [(0, True), (1, False), (255, False), (None, False)])
def test_is_on_battery(ac_line_status, on_battery):
	"""Tests that only the status 'on battery' (0) is a reason to warn, not the unknown status (255)."""
	assert app.is_on_battery(ac_line_status) is on_battery


def _fake_windll(
		get_system_power_status=None, console_window=0, console_process_ids=(), message_boxes=None, shown_windows=None):
	"""Returns a fake ctypes.windll with the functions used by the application."""
	def get_console_process_list(process_ids, size):
		for i, process_id in enumerate(console_process_ids[:size]):
			process_ids[i] = process_id
		return len(console_process_ids)

	return types.SimpleNamespace(
		kernel32=types.SimpleNamespace(
			GetSystemPowerStatus=get_system_power_status,
			GetConsoleWindow=lambda: console_window,
			GetConsoleProcessList=get_console_process_list),
		user32=types.SimpleNamespace(
			MessageBoxW=lambda *args: message_boxes.append(args),
			ShowWindow=lambda *args: shown_windows.append(args)))


@pytest.mark.parametrize("ac_line_status", [0, 1, 255])
def test_get_ac_line_status(monkeypatch, ac_line_status):
	"""Tests that the AC power status is read as an unsigned byte: the unknown status is 255, not -1."""
	def get_system_power_status(status_pointer):
		status_pointer.contents.ACLineStatus = ac_line_status
		return 1

	monkeypatch.setattr(app, "windll", _fake_windll(get_system_power_status))
	assert app.get_ac_line_status() == ac_line_status


def test_get_ac_line_status_when_windows_cannot_give_it(monkeypatch):
	"""Tests that the AC power status is None when GetSystemPowerStatus fails."""
	monkeypatch.setattr(app, "windll", _fake_windll(lambda status_pointer: 0))
	assert app.get_ac_line_status() is None


@pytest.mark.parametrize("ac_line_status, nb_message_boxes", [(0, 1), (1, 0), (255, 0), (None, 0)])
def test_warn_if_on_battery(monkeypatch, ac_line_status, nb_message_boxes):
	"""Tests that the modal message box is displayed only when the computer runs on battery."""
	message_boxes = []
	monkeypatch.setattr(app, "windll", _fake_windll(message_boxes=message_boxes))
	monkeypatch.setattr(app, "get_ac_line_status", lambda: ac_line_status)
	app.warn_if_on_battery()
	assert len(message_boxes) == nb_message_boxes


@pytest.mark.parametrize("other_process_names, minimize", [
	([], True),  # double click on pywinauto_recorder.exe
	(["pywinauto-recorder.exe"], True),  # launcher of the command installed by pip, started from a shortcut
	(["cmd.exe"], False),
	(["PowerShell.exe", "pywinauto-recorder.exe"], False),
	(["pwsh.exe"], False),
])
def test_should_minimize_console(other_process_names, minimize):
	"""Tests that the console is minimized only when no command interpreter is attached to it."""
	assert app.should_minimize_console(other_process_names) is minimize


@pytest.mark.parametrize("console_window, other_process_names, minimized", [
	(1234, [], True), (1234, ["cmd.exe"], False), (0, [], False)])
def test_minimize_console_if_owned(monkeypatch, console_window, other_process_names, minimized):
	"""Tests that the console is minimized only if it exists and belongs to Pywinauto Recorder."""
	shown_windows = []
	monkeypatch.setattr(app, "windll", _fake_windll(console_window=console_window, shown_windows=shown_windows))
	monkeypatch.setattr(app, "_other_console_process_names", lambda: other_process_names)
	app.minimize_console_if_owned()
	assert shown_windows == ([(console_window, app.win32con.SW_MINIMIZE)] if minimized else [])


def test_console_process_ids(monkeypatch):
	"""Tests the IDs of the processes attached to the console, also when there are more than the first array can hold."""
	process_ids = tuple(range(100, 140))
	monkeypatch.setattr(app, "windll", _fake_windll(console_process_ids=process_ids))
	assert app._console_process_ids() == list(process_ids)


class _FakeRecorderForReplay:
	"""
	Replaces the Recorder in the tests of the replay of a file.

	playback() raises 'error' if it is not None, else it returns 'result'.
	"""

	instances = []
	result = True
	error = None

	def __init__(self):
		self.played_back = []
		self.calls = []
		_FakeRecorderForReplay.instances.append(self)

	def playback(self, str_code='', filename=''):
		self.played_back.append(filename)
		self.calls.append("playback")
		if _FakeRecorderForReplay.error is not None:
			raise _FakeRecorderForReplay.error
		return _FakeRecorderForReplay.result

	def quit(self):
		self.calls.append("quit")


@pytest.fixture
def fake_recorder_for_replay(monkeypatch):
	"""Replaces the Recorder of the application, and makes stdin a non interactive input."""
	_FakeRecorderForReplay.instances = []
	_FakeRecorderForReplay.result = True
	_FakeRecorderForReplay.error = None
	monkeypatch.setattr(app, "Recorder", _FakeRecorderForReplay)
	monkeypatch.setattr(sys, "stdin", None)
	return _FakeRecorderForReplay


@pytest.mark.parametrize("result, exit_code", [(True, app.EXIT_OK), (False, app.EXIT_REPLAY_FAILED)])
def test_replay_file(tmp_path, fake_recorder_for_replay, result, exit_code):
	"""Tests the exit code of the replay of a file, when the script succeeds or fails."""
	script = tmp_path / "recorded.py"
	script.write_text("pass\n")
	fake_recorder_for_replay.result = result
	assert app.replay_file(str(script)) == exit_code
	assert [recorder_.played_back for recorder_ in fake_recorder_for_replay.instances] == [[str(script)]]
	assert fake_recorder_for_replay.instances[0].calls == ["playback", "quit"]


def test_replay_file_quits_the_recorder_after_an_interruption(tmp_path, fake_recorder_for_replay):
	"""Tests that the recorder quits, so that the application exits, even if the replay is interrupted by CTRL+C."""
	script = tmp_path / "recorded.py"
	script.write_text("pass\n")
	fake_recorder_for_replay.error = KeyboardInterrupt()
	with pytest.raises(KeyboardInterrupt):
		app.replay_file(str(script))
	assert fake_recorder_for_replay.instances[0].calls == ["playback", "quit"]


def test_replay_file_not_found(tmp_path, fake_recorder_for_replay):
	"""Tests that a missing file gives EXIT_FILE_NOT_FOUND at once, without starting a recorder."""
	assert app.replay_file(str(tmp_path / "missing.py")) == app.EXIT_FILE_NOT_FOUND
	assert fake_recorder_for_replay.instances == []


@pytest.mark.parametrize("argv, expected", [(["script.py"], ("replay", "script.py")), ([], ("interactive", ""))])
def test_main(monkeypatch, argv, expected):
	"""Tests that main() warns if the computer runs on battery, in both modes, then replays or starts the recorder."""
	calls = []
	monkeypatch.setattr(app, "warn_if_on_battery", lambda: calls.append("warn"))
	monkeypatch.setattr(app, "minimize_console_if_owned", lambda: calls.append("minimize"))
	monkeypatch.setattr(app, "replay_file", lambda filename: calls.append(("replay", filename)) or 7)
	monkeypatch.setattr(app, "run_interactive", lambda args: calls.append(("interactive", args.filename)) or 8)
	assert app.main(argv) == (7 if argv else 8)
	assert calls == ["warn", "minimize", expected]


@pytest.mark.skipif(sys.platform != "win32", reason="The package imports Windows modules")
@pytest.mark.parametrize("command", [
	[sys.executable, "-m", "pywinauto_recorder", "--help"],
	[sys.executable, str(PACKAGE_DIR.parent / "pywinauto_recorder.py"), "--help"],
])
def test_help_of_the_command_line(command):
	"""
	Tests 'python -m pywinauto_recorder --help' and the launcher, in a new process.

	On the Windows runner of the CI, with Python 3.8, a new process sometimes blocks in 'import win32ui', imported by
	pywinauto, with the code of Pywinauto recorder before and after the issue #49: the command is run again, up to 3
	times. It ends in less than a second otherwise.
	"""
	for attempt in range(1, 4):
		exit_code, output, _ = _run_in_a_new_process(command, timeout=30, cwd=str(PACKAGE_DIR.parent))
		if exit_code is not None:
			break
		warnings.warn("Attempt {}: {} did not end in 30 s".format(attempt, command))
	assert exit_code == 0, output
	assert "--no_splash_screen" in output


_REPLAY_LAUNCHER = """
import faulthandler, runpy, sys
faulthandler.dump_traceback_later(60, exit=True)  # a blocked replay prints the stacks of its threads, then exits
sys.argv = ["pywinauto-recorder", sys.argv[1]]
runpy.run_module("pywinauto_recorder", run_name="__main__", alter_sys=True)
"""


def _run_in_a_new_process(command, timeout, cwd):
	"""
	Runs a command in a new process, and kills at the end the processes it started.

	The output is written in a file, not in a pipe that a remaining child process could keep open, so that a blocked
	process cannot block the tests.

	:return: The exit code, or None if the process did not end within the timeout, the output, and the number of the
		child processes still running when the process ended
	"""
	import psutil
	import tempfile
	import time
	with tempfile.TemporaryFile() as output:
		process = subprocess.Popen(  # nosec B603
			command, stdout=output, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL, cwd=cwd)
		children = set()
		deadline = time.monotonic() + timeout
		while process.poll() is None and time.monotonic() < deadline:
			try:
				children.update(psutil.Process(process.pid).children(recursive=True))
			except psutil.Error:
				pass
			time.sleep(0.2)
		exit_code = process.poll()
		if exit_code is None:
			process.kill()
			process.wait()
		remaining_children = 0
		for child in children:
			try:
				if child.is_running():
					remaining_children += 1
					child.kill()
			except psutil.Error:
				pass
		output.seek(0)
		return exit_code, output.read().decode(errors="replace"), remaining_children


@pytest.mark.skipif(sys.platform != "win32", reason="The recorder needs Windows")
@pytest.mark.parametrize("script, expected_exit_code", [
	("print('The script is replayed')\n", app.EXIT_OK),
	("raise RuntimeError('The script fails')\n", app.EXIT_REPLAY_FAILED),
])
def test_replay_of_a_file_in_a_new_process(tmp_path, script, expected_exit_code):
	"""
	Tests the replay of a file by the command line in a new process.

	The process ends with the exit code of the replay, and the process of the element information tooltip ends too.
	Before, the process of the tooltip kept the application running after the replay.
	"""
	recorded_file = tmp_path / "recorded.py"
	recorded_file.write_text(script)
	exit_code, output, remaining_children = _run_in_a_new_process(
		[sys.executable, "-c", _REPLAY_LAUNCHER, str(recorded_file)], timeout=120, cwd=str(PACKAGE_DIR.parent))
	diagnostic = "AC line status: " + str(app.get_ac_line_status()) + "\n" + output
	assert exit_code == expected_exit_code, diagnostic
	assert "Timeout (" not in output, diagnostic  # no stacks printed by faulthandler
	assert "Replaying: " + str(recorded_file) in output, diagnostic
	assert "did not stop" not in output, diagnostic  # the loop of the recorder ended at once
	assert remaining_children == 0, diagnostic


################################################################################################
#                              Recorder: replay and keyboard shortcuts                         #
################################################################################################

class _FakeOverlay:
	def refresh(self):
		pass


@pytest.mark.parametrize("playback_result", [True, False])
def test_recorder_playback_returns_the_result_and_stops(monkeypatch, playback_result):
	"""Tests that Recorder.playback returns the result of the replay and sets the mode back to STOP."""
	modes = []
	fake_recorder = types.SimpleNamespace(main_overlay=_FakeOverlay(), mode=None)
	monkeypatch.setattr(
		recorder, "playback",
		lambda str_code, filename, wait_for_enter=True: modes.append(fake_recorder.mode) or playback_result)
	assert recorder.Recorder.playback(fake_recorder, filename="script.py") is playback_result
	assert modes == [recorder.RecorderMode.PLAY]
	assert fake_recorder.mode is recorder.RecorderMode.STOP


@pytest.mark.parametrize("wait_for_enter", [True, False])
def test_recorder_playback_gives_wait_for_enter(monkeypatch, wait_for_enter):
	"""Tests that Recorder.playback gives wait_for_enter to playback: True by default."""
	calls = []
	fake_recorder = types.SimpleNamespace(main_overlay=_FakeOverlay(), mode=None)
	monkeypatch.setattr(
		recorder, "playback", lambda str_code, filename, wait_for_enter=True: calls.append(wait_for_enter) or True)
	recorder.Recorder.playback(fake_recorder, str_code="pass")
	recorder.Recorder.playback(fake_recorder, str_code="pass", wait_for_enter=wait_for_enter)
	assert calls == [True, wait_for_enter]


def test_recorder_playback_stops_when_the_replay_is_interrupted(monkeypatch):
	"""Tests that the mode is set back to STOP even if the replay is interrupted (KeyboardInterrupt)."""
	def interrupted_playback(str_code, filename, wait_for_enter=True):
		raise KeyboardInterrupt

	fake_recorder = types.SimpleNamespace(main_overlay=_FakeOverlay(), mode=None)
	monkeypatch.setattr(recorder, "playback", interrupted_playback)
	with pytest.raises(KeyboardInterrupt):
		recorder.Recorder.playback(fake_recorder, str_code="pass")
	assert fake_recorder.mode is recorder.RecorderMode.STOP


class _FakeKeyboard:
	"""Replaces the 'keyboard' module: CTRL and ALT (or CTRL and SHIFT) are pressed."""

	SCAN_CODES = {"ctrl": 29, "alt": 56, "shift": 42}

	def __init__(self, *pressed):
		self._pressed_events = {self.SCAN_CODES[name]: True for name in pressed}

	def key_to_scan_codes(self, name):
		return (self.SCAN_CODES[name],)


class _FakeKeyboardHooks:
	"""
	Replaces the keyboard hooks and keybd_event.

	The releases of the Shift key whose numbers are in received_releases are received by the hook, after delay seconds,
	by another thread like the thread of the 'keyboard' library.
	"""

	def __init__(self, received_releases, delay=0.0):
		self.received_releases = received_releases
		self.delay = delay
		self.callbacks = []
		self.unhooked = []
		self.releases = []

	def hook(self, callback):
		self.callbacks.append(callback)
		return "hook " + str(len(self.callbacks))

	def unhook(self, hooked):
		self.unhooked.append(hooked)

	def keybd_event(self, virtual_key, scan_code, flags, extra_info):
		self.releases.append(virtual_key)
		if len(self.releases) in self.received_releases:
			threading.Timer(self.delay, self.callbacks[-1], args=("left shift up",)).start()


def _check_keyboard_hooks(monkeypatch, fake_hooks, timeout, interval):
	"""Returns the result of keyboard_hooks_work with the fake keyboard hooks, and its duration in seconds."""
	import time
	monkeypatch.setattr(recorder, "keyboard", fake_hooks)
	monkeypatch.setattr(recorder, "win32api", types.SimpleNamespace(keybd_event=fake_hooks.keybd_event))
	start = time.monotonic()
	result = recorder.keyboard_hooks_work(timeout=timeout, interval=interval)
	return result, time.monotonic() - start


def test_keyboard_hooks_work_at_once(monkeypatch):
	"""Tests that the check returns as soon as the hook receives the release of the left Shift key."""
	fake_hooks = _FakeKeyboardHooks(received_releases={1}, delay=0.05)
	result, duration = _check_keyboard_hooks(monkeypatch, fake_hooks, timeout=5.0, interval=2.0)
	assert result is True
	assert duration < 1.0
	assert fake_hooks.releases == [0xA0]  # VK_LSHIFT
	assert fake_hooks.unhooked == ["hook 1"]


def test_keyboard_hooks_installed_late(monkeypatch):
	"""
	Tests that the release of the Shift key is sent again until the hook receives it.

	The hook is installed by a thread of the 'keyboard' library, which may not be ready yet. Before, a single release
	was sent, and the result was read at once.
	"""
	fake_hooks = _FakeKeyboardHooks(received_releases={3})
	result, _ = _check_keyboard_hooks(monkeypatch, fake_hooks, timeout=5.0, interval=0.1)
	assert result is True
	assert len(fake_hooks.releases) >= 3
	assert fake_hooks.unhooked == ["hook 1"]


def test_keyboard_hooks_do_not_work(monkeypatch):
	"""Tests that the check fails after the timeout if the hook receives nothing, and removes its hook."""
	fake_hooks = _FakeKeyboardHooks(received_releases=set())
	result, duration = _check_keyboard_hooks(monkeypatch, fake_hooks, timeout=0.3, interval=0.05)
	assert result is False
	assert duration >= 0.3
	assert len(fake_hooks.releases) >= 2
	assert fake_hooks.unhooked == ["hook 1"]
	assert recorder.KEYBOARD_HOOKS_CHECK_TIMEOUT == 1.0


_SHORTCUT_KEYS = {
	"record": recorder._ShortcutKey(19, 0x52, False, frozenset({"ctrl", "alt"})),
	"smart_mode": recorder._ShortcutKey(31, 0x53, False, frozenset({"ctrl", "alt"})),
	"element_info": recorder._ShortcutKey(32, 0x44, False, frozenset({"ctrl", "shift"})),
	"copy_code": recorder._ShortcutKey(33, 0x46, False, frozenset({"ctrl", "shift"})),
	"backend": recorder._ShortcutKey(17, 0x57, False, frozenset({"ctrl", "alt"}))}
"""The keys of the default keyboard shortcuts, with the scan codes of R, S, D, F and W (see recorder._shortcut_keys)."""

_SCAN_CODES = {0x52: 19, 0x53: 31, 0x44: 32, 0x46: 33, 0x57: 17, 0x41: 30, 0x78: 67, 0x24: 71, 0x67: 71}
"""The scan codes of some virtual-key codes: R, S, D, F, W, A, F9, HOME and NUM 7 (see win32api.MapVirtualKey)."""


@pytest.fixture
def fake_hooks(monkeypatch):
	"""
	The window 7 belongs to the recorder, like its Settings window, and the window 8 is in the foreground. The window 6
	is the hidden window of the tray icon of the recorder.
	"""
	windows = types.SimpleNamespace(foreground=8)
	monkeypatch.setattr(recorder.win32gui, "GetForegroundWindow", lambda: windows.foreground)
	monkeypatch.setattr(recorder.win32gui, "IsWindowVisible", lambda window_handle: window_handle != 6)
	monkeypatch.setattr(recorder, "_is_window_of_this_process", lambda window_handle: window_handle in (6, 7))
	return windows


def test_the_keys_typed_in_the_windows_of_the_recorder_are_not_recorded(fake_hooks):
	"""Tests that the keys typed in a window of the recorder, like the Settings window, are not recorded."""
	recording = _FakeRecorderForShortcuts(DEFAULT_SHORTCUTS, recorder.RecorderMode.RECORD)
	recorder.Recorder._Recorder__key_on(recording, _key("down", "a", 30))
	fake_hooks.foreground = 7  # the Settings window
	recorder.Recorder._Recorder__key_on(recording, _key("down", "b", 48))
	assert [event.name for event in recording.event_list] == ["a"]


class _FakeRecorderForShortcuts(types.SimpleNamespace):
	"""A recorder that writes the actions started by its keyboard shortcuts."""

	def __init__(self, shortcuts, mode=recorder.RecorderMode.STOP):
		actions = []
		super().__init__(
			mode=mode, event_list=[], actions=actions, _shortcut_keys=recorder._shortcut_keys(shortcuts),
			_Recorder__start_stop_recording_by_key=lambda: actions.append("record"),
			_Recorder__display_found_element_by_key=lambda: actions.append("copy_code"),
			_Recorder__start_stop_displaying_info_by_key=lambda: actions.append("element_info"),
			switch_backend=lambda: actions.append("backend"))
		self._smart_mode = False

	@property
	def smart_mode(self):
		return self._smart_mode

	@smart_mode.setter
	def smart_mode(self, value):
		self.actions.append("smart_mode")
		self._smart_mode = value


@pytest.fixture
def pressed_keys(monkeypatch):
	"""The keys pressed, by scan code, like keyboard._pressed_events, and the scan codes of the keys of _SCAN_CODES."""
	pressed = {}
	monkeypatch.setattr(recorder.keyboard, "_pressed_events", pressed, raising=False)
	monkeypatch.setattr(recorder.win32api, "MapVirtualKey", lambda virtual_key, map_type: _SCAN_CODES[virtual_key])
	return pressed


def _shortcut(fake_recorder, pressed_keys, modifiers, name, scan_code, is_keypad=False):
	"""Types a key while modifier keys are pressed: the release of the key starts the action of a keyboard shortcut."""
	key_on = recorder.Recorder._Recorder__key_on
	pressed_keys.clear()
	pressed_keys.update({_MODIFIER_SCAN_CODES[modifier]: None for modifier in modifiers})
	for event in _press(name, scan_code, is_keypad):
		key_on(fake_recorder, event)
	pressed_keys.clear()


def test_shortcuts_are_ignored_during_a_replay(fake_hooks, pressed_keys):
	"""Tests that the keyboard shortcuts work when the recorder is stopped, and are ignored during a replay."""
	stopped = _FakeRecorderForShortcuts(DEFAULT_SHORTCUTS)
	playing = _FakeRecorderForShortcuts(DEFAULT_SHORTCUTS, recorder.RecorderMode.PLAY)
	for fake_recorder in (stopped, playing):
		_shortcut(fake_recorder, pressed_keys, ["ctrl", "alt"], "r", 19)
		_shortcut(fake_recorder, pressed_keys, ["ctrl", "shift"], "D", 32)
		_shortcut(fake_recorder, pressed_keys, ["ctrl", "shift"], "F", 33)
	assert stopped.actions == ["record", "element_info", "copy_code"]
	assert playing.actions == [] and playing.event_list == []


def test_shortcut_keys(pressed_keys):
	"""Tests the keys of the keyboard shortcuts, as the 'keyboard' library gives them."""
	assert recorder._shortcut_keys(DEFAULT_SHORTCUTS) == _SHORTCUT_KEYS
	shortcuts = dict(record="F9", smart_mode="", element_info="unknown", copy_code="CTRL+NUM 7")
	assert recorder._shortcut_keys(shortcuts) == {
		"record": recorder._ShortcutKey(67, 0x78, False, frozenset()),
		"copy_code": recorder._ShortcutKey(71, 0x67, True, frozenset({"ctrl"}))}


def test_default_keyboard_shortcuts_start_the_actions(fake_hooks, pressed_keys):
	"""Tests that the default keyboard shortcuts start their actions when their keys are released."""
	fake_recorder = _FakeRecorderForShortcuts(DEFAULT_SHORTCUTS)
	_shortcut(fake_recorder, pressed_keys, ["ctrl", "alt"], "r", 19)
	_shortcut(fake_recorder, pressed_keys, ["ctrl", "alt"], "s", 31)
	_shortcut(fake_recorder, pressed_keys, ["ctrl", "shift"], "D", 32)
	_shortcut(fake_recorder, pressed_keys, ["ctrl", "shift"], "F", 33)
	_shortcut(fake_recorder, pressed_keys, ["ctrl", "alt"], "w", 17)
	assert fake_recorder.actions == ["record", "smart_mode", "element_info", "copy_code", "backend"]


def test_keyboard_shortcuts_need_their_modifier_keys_only(fake_hooks, pressed_keys):
	"""
	Tests that the modifier keys must be the ones of the keyboard shortcut: CTRL+ALT+SHIFT+R and ALT GR+R are not
	CTRL+ALT+R, and are recorded.
	"""
	fake_recorder = _FakeRecorderForShortcuts(DEFAULT_SHORTCUTS, mode=recorder.RecorderMode.RECORD)
	_shortcut(fake_recorder, pressed_keys, ["ctrl", "alt", "shift"], "R", 19)
	_shortcut(fake_recorder, pressed_keys, ["alt gr", "alt"], "r", 19)
	_shortcut(fake_recorder, pressed_keys, ["ctrl"], "r", 19)
	assert fake_recorder.actions == []
	assert [(event.event_type, event.scan_code) for event in fake_recorder.event_list] == [("down", 19), ("up", 19)] * 3


def test_changed_keyboard_shortcuts_start_the_actions(fake_hooks, pressed_keys):
	"""Tests the keyboard shortcuts changed in the Settings window: a function key alone, a disabled keyboard shortcut,
	a navigation key that is not the key of the numeric keypad."""
	fake_recorder = _FakeRecorderForShortcuts(
		dict(record="F9", smart_mode="", element_info="CTRL+HOME", copy_code="CTRL+SHIFT+F"))
	_shortcut(fake_recorder, pressed_keys, [], "f9", 67)
	_shortcut(fake_recorder, pressed_keys, ["ctrl", "alt"], "r", 19)  # the default keyboard shortcuts
	_shortcut(fake_recorder, pressed_keys, ["ctrl", "alt"], "s", 31)
	_shortcut(fake_recorder, pressed_keys, ["ctrl"], "7", 71, is_keypad=True)
	_shortcut(fake_recorder, pressed_keys, ["ctrl"], "home", 71)
	assert fake_recorder.actions == ["record", "element_info"]


def test_keyboard_shortcuts_sent_without_scan_code(fake_hooks, pressed_keys):
	"""
	Tests the keyboard shortcuts sent by an application without the scan codes of their keys: the 'keyboard' library
	gives the opposite of their virtual-key codes.
	"""
	fake_recorder = _FakeRecorderForShortcuts(DEFAULT_SHORTCUTS)
	key_on = recorder.Recorder._Recorder__key_on
	pressed_keys.update({-0xA2: None, -0x12: None})  # VK_LCONTROL, VK_MENU
	key_on(fake_recorder, _key("up", "r", -0x52))
	assert fake_recorder.actions == ["record"]


def test_keyboard_shortcuts_are_ignored_in_the_settings_window(fake_hooks, pressed_keys):
	"""
	Tests that the keyboard shortcuts typed in the Settings window do not start their actions: they are typed in its
	fields of keyboard shortcuts. They are not ignored when the hidden window of the tray icon is in the foreground,
	after its menu.
	"""
	fake_recorder = _FakeRecorderForShortcuts(DEFAULT_SHORTCUTS)
	fake_hooks.foreground = 7  # the Settings window
	_shortcut(fake_recorder, pressed_keys, ["ctrl", "alt"], "r", 19)
	assert fake_recorder.actions == []
	fake_hooks.foreground = 6  # the hidden window of the tray icon
	_shortcut(fake_recorder, pressed_keys, ["ctrl", "alt"], "r", 19)
	assert fake_recorder.actions == ["record"]


def test_clean_events_removes_the_releases_of_the_modifier_keys_of_the_keyboard_shortcut():
	"""
	Tests that the releases of the modifier keys of the keyboard shortcut that starts the recording are removed, even
	after a key released before them, and only them: before, the 2 first releases were removed, for CTRL+ALT+R.
	"""
	events = [
		_move(1, 1), _key("down", "a", 30), _key("up", "ctrl", 29), _key("up", "a", 30), _key("up", "shift", 42)] + \
		_typed("b")
	recorder._clean_events(events, released_modifiers={"ctrl", "shift"})
	assert [(event.event_type, event.name) for event in events[1:]] == [
		("down", "a"), ("up", "a"), ("down", "b"), ("up", "b")]
	events = [_move(1, 1)] + _typed("c")
	recorder._clean_events(events, released_modifiers=())  # a keyboard shortcut without modifier key, like F9
	assert [(event.event_type, event.name) for event in events[1:]] == [("down", "c"), ("up", "c")]


def test_the_keys_of_the_keyboard_shortcuts_are_not_written():
	"""Tests that the keyboard shortcuts typed during a recording are not written, with their modifier keys only."""
	keys = dict(_SHORTCUT_KEYS, copy_code=recorder._ShortcutKey(67, 0x78, False, frozenset()))  # F9
	events = _press("f9", 67) + _held("ctrl", _held("shift", _press("F", 33))) + _held("ctrl", _held("alt", _held(
		"shift", _press("R", 19)))) + _typed("a")
	recorder._process_events(events, shortcut_keys=keys)
	assert events == [recorder.SendKeysEvent(
		'"{VK_CONTROL down}{VK_SHIFT down}F{VK_SHIFT up}{VK_CONTROL up}'
		'{VK_CONTROL down}{VK_MENU down}{VK_SHIFT down}R{VK_SHIFT up}{VK_MENU up}{VK_CONTROL up}"'),
		recorder.SendKeysEvent('"a"')]


################################################################################################
#                                     Tray icon and its menu                                   #
################################################################################################

import threading


class _FakeRecorderForMenu:
	"""Replaces the Recorder in the tests of the menu: it records the calls of its methods."""

	def __init__(self, mode=recorder.RecorderMode.STOP):
		self.mode = mode
		self.smart_mode = False
		self.relative_coordinate_mode = False
		self.process_menu_click_mode = False
		self.output_folder = None
		self.keyboard_shortcuts = dict(DEFAULT_SHORTCUTS)
		self.next_backend_name = "win32"
		self.calls = []

	def start_recording(self):
		self.calls.append("start_recording")
		self.mode = recorder.RecorderMode.RECORD

	def switch_backend(self):
		self.calls.append("switch_backend")
		self.next_backend_name = "uia" if self.next_backend_name == "win32" else "win32"

	def stop_recording(self):
		self.calls.append("stop_recording")
		self.mode = recorder.RecorderMode.STOP

	def toggle_element_info(self):
		self.calls.append("toggle_element_info")

	def set_window_filtering(self, mode, admit_windows, ignore_windows):
		self.window_filtering = (mode, admit_windows, ignore_windows)


class _FakeReplay:
	"""Replaces the Replay in the tests of the menu."""

	def __init__(self, running=False):
		self.running = running
		self.started = []

	def is_running(self):
		return self.running

	def start(self, code):
		self.started.append(code)
		return True

	def start_file(self):
		self.started.append("a chosen file")
		return True


def _menu(recorder_=None, replay=None):
	"""Returns the tray menu with fake recorder and replay, and the TrayIcons."""
	icons = app.TrayIcons()
	return app.build_menu(recorder_ or _FakeRecorderForMenu(), replay or _FakeReplay(), icons), icons


def _entries(menu):
	"""Returns the entries of a menu by text, without the shortcut: {"Start recording": MenuItem, ...}."""
	return {item.current_text().split("\t")[0]: item for item in menu if item is not app.MENU_SEPARATOR}


def test_menu_item_values_and_functions():
	"""Tests that the text, icon and state of an entry can be values or functions evaluated when the menu is displayed."""
	state = {"enabled": False}
	item = app.MenuItem(lambda: "Text", "icon.ico", enabled=lambda: state["enabled"])
	assert (item.current_text(), item.current_icon(), item.is_enabled()) == ("Text", "icon.ico", False)
	state["enabled"] = True
	assert item.is_enabled() is True
	assert app.MenuItem("Text").is_enabled() is True


def test_menu_when_the_recorder_is_stopped():
	"""Tests the texts and icons of the menu when the recorder is stopped."""
	menu, icons = _menu()
	assert [item.current_text() if item is not app.MENU_SEPARATOR else None for item in menu] == [
		"Start recording\t\t" + recorder.HOTKEY_RECORD,
		"Start replaying clipboard",
		"Start displaying element information\t" + recorder.HOTKEY_ELEMENT_INFO,
		"Start Smart mode\t\t" + recorder.HOTKEY_SMART_MODE,
		"Switch backend to win32\t\t" + recorder.HOTKEY_BACKEND,
		None, "Open output folder", "Start replaying a file", "Settings...", None, "Help", "Quit"]
	assert [item.current_icon() for item in menu[:5]] == [
		icons.record, icons.play, icons.search, icons.light_on, icons.monitor]
	assert all(item.is_enabled() for item in menu if item is not app.MENU_SEPARATOR)
	assert _entries(menu)["Start replaying a file"].current_icon() == icons.play


def test_menu_with_the_keyboard_shortcuts_of_the_settings():
	"""Tests that the menu displays the keyboard shortcuts of the Settings window: an action can have none."""
	fake_recorder = _FakeRecorderForMenu()
	fake_recorder.keyboard_shortcuts.update(record="F9", smart_mode="")
	menu, icons = _menu(fake_recorder)
	assert [item.current_text() for item in menu[:4]] == [
		"Start recording\t\tF9", "Start replaying clipboard", "Start displaying element information\tCTRL+SHIFT+D",
		"Start Smart mode"]
	assert app.menu_label("Start recording", "CTRL+ALT+R", "\t\t") == "Start recording\t\tCTRL+ALT+R"


def test_menu_depends_on_the_state_of_the_recorder():
	"""Tests the texts and icons of the menu during a recording, the display of information and the Smart mode."""
	fake_recorder = _FakeRecorderForMenu(recorder.RecorderMode.RECORD)
	fake_recorder.smart_mode = True
	menu, icons = _menu(fake_recorder)
	entries = _entries(menu)
	assert entries["Stop recording"].current_icon() == icons.stop
	assert entries["Stop Smart mode"].current_icon() == icons.stop
	fake_recorder.mode = recorder.RecorderMode.INFO
	entries = _entries(menu)  # the same menu, displayed again
	assert entries["Stop displaying element information"].current_icon() == icons.stop
	assert "Start recording" in entries


def test_menu_during_a_replay():
	"""
	Tests that, during a replay, and while the file to replay is chosen, the entries that would interfere with the
	replay are grayed.

	"Quit" is grayed too. The other entries stay enabled.
	"""
	menu, icons = _menu(replay=_FakeReplay(running=True))
	entries = _entries(menu)
	assert entries["Wait end of replay"].current_icon() == icons.stop
	grayed = {text for text, item in entries.items() if not item.is_enabled()}
	assert grayed == {
		"Start recording", "Wait end of replay", "Start displaying element information", "Start Smart mode",
		"Switch backend to win32", "Start replaying a file", "Quit"}
	help_entries = _entries(entries["Help"].submenu)
	assert not help_entries["About"].is_enabled()
	assert help_entries["Web site"].is_enabled()
	assert entries["Settings..."].is_enabled()


def test_menu_settings_opens_the_settings_window(monkeypatch):
	"""Tests that "Settings..." opens the Settings window. It replaces the submenu "Process events"."""
	opened = []
	monkeypatch.setattr(app, "open_settings", opened.append)
	fake_recorder = _FakeRecorderForMenu()
	menu, icons = _menu(fake_recorder)
	settings_entry = _entries(menu)["Settings..."]
	assert (settings_entry.current_icon(), settings_entry.submenu) == (icons.settings, None)
	settings_entry.action(None)
	assert opened == [fake_recorder]


def test_menu_actions(monkeypatch, tmp_path):
	"""Tests the actions of the entries of the menu."""
	fake_recorder = _FakeRecorderForMenu()
	replay = _FakeReplay()
	menu, _ = _menu(fake_recorder, replay)
	entries = _entries(menu)
	entries["Start recording"].action(None)
	assert fake_recorder.calls == ["start_recording"]
	_entries(menu)["Stop recording"].action(None)
	assert fake_recorder.calls == ["start_recording", "stop_recording"]

	monkeypatch.setattr(app.pyperclip, "paste", lambda: "print('replayed')")
	entries["Start replaying clipboard"].action(None)
	assert replay.started == ["print('replayed')"]
	entries["Start replaying a file"].action(None)
	assert replay.started == ["print('replayed')", "a chosen file"]

	entries["Start displaying element information"].action(None)
	assert fake_recorder.calls[-1] == "toggle_element_info"

	entries["Start Smart mode"].action(None)
	assert fake_recorder.smart_mode is True

	entries["Switch backend to win32"].action(None)
	assert fake_recorder.calls[-1] == "switch_backend"
	assert "Switch backend to uia" in _entries(menu)  # the menu gives the next backend

	quit_calls = []
	entries["Quit"].action(types.SimpleNamespace(quit=lambda: quit_calls.append("quit")))
	assert quit_calls == ["quit"]


def test_info_tooltip_displays_the_item_and_the_class_of_a_window_of_win32(monkeypatch):
	"""
	Tests the tooltip of a tree view of win32: it outlines the item under the mouse cursor and writes its item path under
	the path of the element, with the class and the control id of the window. It is drawn again when the mouse cursor
	goes to another item of the same element, and only then.
	"""
	from pywinauto_recorder import element_observer
	tree_view = types.SimpleNamespace(
		path=_TREE_VIEW_PATH, rectangle=lambda: _Rectangle((120, 160, 880, 680)), parent=lambda: None,
		element_info=types.SimpleNamespace(process_id=7, handle=103, class_name="SysTreeView32", control_id=0))
	items = [_KEYBOARD]
	backend = types.SimpleNamespace(
		recorded_from_point=lambda x, y: tree_view, item_from_point=lambda wrapper, x, y: items[0],
		properties=backends.get_backend("win32").properties)
	monkeypatch.setattr(element_observer, "get_wrapper_path", lambda element, recorded: element.path)
	monkeypatch.setattr(element_observer, "GetCursorPos", lambda: (200, 208))
	monkeypatch.setattr(element_observer, "wrapper_old_info_tip", None)
	monkeypatch.setattr(element_observer, "item_old_info_tip", None)
	drawn = []
	overlay = types.SimpleNamespace(
		clear_all=drawn.clear, refresh=lambda: None, add=lambda **shape: drawn.append(shape))
	element_observer._display_info_tooltip(backend, overlay, 1920, recorder_process_id=42)
	outlines = [(shape["x"], shape["y"], shape["width"], shape["height"], shape["thickness"]) for shape in drawn
	            if shape.get("geometry") is element_observer.oaam.Shape.rectangle and shape.get("brush") is None]
	assert outlines == [(120, 160, 760, 520, 4), (150, 200, 120, 16, 2)]
	texts = [shape["text"] for shape in drawn if "text" in shape]
	assert texts[1] == _TREE_VIEW_PATH + "\nitem: *\\Claviers\\Clavier PS/2 standard"
	assert "class name: SysTreeView32\ncontrol id: 0\n" in texts[2]
	items[0] = backends.ItemAtPoint(r"*\Claviers", _Rectangle((140, 180, 200, 196)), False)
	element_observer._display_info_tooltip(backend, overlay, 1920, recorder_process_id=42)
	assert [shape["text"] for shape in drawn if "text" in shape][1] == "->||TreeView\nitem: *\\Claviers"
	drawn.clear()
	element_observer._display_info_tooltip(backend, overlay, 1920, recorder_process_id=42)
	assert drawn == []  # the same element and the same item: the tooltip is not drawn again


def test_info_tooltip_follows_the_backend_of_the_recorder(monkeypatch):
	"""
	Tests that the process of the tooltip finds the elements with the backend of the recorder: its index in
	backend_names() is shared with the process.
	"""
	from pywinauto_recorder import element_observer
	tooltip = types.SimpleNamespace(backend_index=types.SimpleNamespace(value=0))
	element_observer.ElementInfoTooltip.set_backend(tooltip, "win32")
	assert tooltip.backend_index.value == backends.backend_names().index("win32")
	displayed = []
	quit_event, info_mode = threading.Event(), threading.Event()
	info_mode.set()

	def display_info_tooltip(backend, overlay, screen_width, recorder_process_id):
		displayed.append(backend.name)
		quit_event.set()

	monkeypatch.setattr(element_observer, "_display_info_tooltip", display_info_tooltip)
	monkeypatch.setattr(element_observer, "GetSystemMetrics", lambda index: 1920)
	monkeypatch.setattr(element_observer, "sleep", lambda seconds: None)
	overlay = types.SimpleNamespace(clear_all=lambda: None, refresh=lambda: None, quit=lambda: None)
	monkeypatch.setattr(element_observer, "oaam", types.SimpleNamespace(Overlay=lambda transparency: overlay))
	element_observer.task(info_mode, quit_event, 42, None, tooltip.backend_index)
	assert displayed == ["win32"]


def test_open_output_folder(monkeypatch, tmp_path, capsys):
	"""Tests that 'Open output folder' opens the output folder of the settings, or the default folder."""
	opened = []
	monkeypatch.setattr(app, "open_folder", opened.append)
	app.open_output_folder(types.SimpleNamespace(output_folder=tmp_path))
	app.open_output_folder(types.SimpleNamespace(output_folder=None))
	assert opened == [tmp_path, DEFAULT_OUTPUT_FOLDER]

	def open_folder(folder):
		raise OSError("The drive is disconnected.")

	monkeypatch.setattr(app, "open_folder", open_folder)
	app.open_output_folder(types.SimpleNamespace(output_folder=tmp_path))
	assert "Cannot open the output folder" in capsys.readouterr().out


def test_info_tooltip_does_not_display_the_windows_of_the_recorder(monkeypatch):
	"""
	Tests that the information tooltip, displayed by another process, does not display the elements of a window of the
	recorder, like its Settings window: the tooltip of the previous element is erased once.
	"""
	from pywinauto_recorder import element_observer
	monkeypatch.setattr(element_observer, "GetCursorPos", lambda: (1, 2))
	monkeypatch.setattr(element_observer, "wrapper_old_info_tip", "the previous element")
	calls = []
	overlay = types.SimpleNamespace(
		clear_all=lambda: calls.append("clear_all"), refresh=lambda: calls.append("refresh"),
		add=lambda **kwargs: calls.append("add"))
	element_of_the_settings_window = types.SimpleNamespace(element_info=types.SimpleNamespace(process_id=42))
	desktop = types.SimpleNamespace(recorded_from_point=lambda x, y: element_of_the_settings_window)
	element_observer._display_info_tooltip(desktop, overlay, 1920, recorder_process_id=42)
	element_observer._display_info_tooltip(desktop, overlay, 1920, recorder_process_id=42)
	assert calls == ["clear_all", "refresh"]
	assert element_observer.wrapper_old_info_tip is None


class _FakeTooltipForColors:
	"""Replaces the element information tooltip: it writes the displays given to set_display."""

	def __init__(self):
		self.displays = []

	def set_display(self, colors, transparency):
		self.displays.append((dict(colors), transparency))


def test_recorder_colors_and_transparencies(monkeypatch):
	"""
	Tests the colors and the transparencies of the recorder: the frames drawn after a change have the new colors, the
	transparency of the frames is applied to the window of the overlay at once, and the element information is given
	its colors and its transparency.
	"""
	layered = []
	monkeypatch.setattr(recorder.win32gui, "SetLayeredWindowAttributes", lambda *args: layered.append(args))
	fake_recorder = types.SimpleNamespace(
		_colors=dict(recorder_colors.DEFAULT_COLORS), _transparencies=dict(recorder_colors.DEFAULT_TRANSPARENCIES),
		element_info_tooltip=_FakeTooltipForColors(), main_overlay=types.SimpleNamespace(h_window=12, transparency=153))
	recorder.Recorder.colors.fset(fake_recorder, {"unique_element": [1, 2, 3], "parent_outline": (255, 255, 255)})
	colors = recorder.Recorder.colors.fget(fake_recorder)
	assert colors == dict(recorder_colors.DEFAULT_COLORS, unique_element=(1, 2, 3), parent_outline=(255, 255, 255))
	assert recorder.Recorder._frame_color(fake_recorder, "unique_element") == (1, 2, 3)
	recorder.Recorder.transparencies.fset(fake_recorder, {"frames": 25, "information": 60})
	assert recorder.Recorder.transparencies.fget(fake_recorder) == {"frames": 25, "information": 60}
	assert fake_recorder.main_overlay.transparency == 191  # 255 * 75 %
	assert layered == [(12, 0xFFFFFF, 191, recorder.win32con.LWA_COLORKEY | recorder.win32con.LWA_ALPHA)]
	assert fake_recorder.element_info_tooltip.displays == [(colors, 0), (colors, 60)]
	with pytest.raises(ValueError):
		recorder.Recorder.transparencies.fset(fake_recorder, {"frames": 101})
	with pytest.raises(ValueError):
		recorder.Recorder.colors.fset(fake_recorder, {"unique_element": (0, 0, 300)})
	assert recorder.Recorder.colors.fget(fake_recorder) == colors


def test_overlay_transparency_before_the_creation_of_its_window(monkeypatch):
	"""
	Tests that the transparency of an overlay is used when its window is created after the constructor, like with
	overlay_arrows_and_more 0.5.
	"""
	monkeypatch.setattr(recorder.win32gui, "SetLayeredWindowAttributes", lambda *args: pytest.fail("no window yet"))
	overlay = types.SimpleNamespace(h_window=None, transparency=255)
	recorder._set_overlay_transparency(overlay, 0)
	assert overlay.transparency == 255
	recorder._set_overlay_transparency(overlay, 100)
	assert overlay.transparency == 0


def test_recorder_draws_the_frames_with_their_colors(monkeypatch):
	"""Tests that the frames of an element in an array and of the other elements of the same path have their colors."""
	brush_colors = []
	fake_recorder = types.SimpleNamespace(
		_colors=dict(recorder_colors.DEFAULT_COLORS, array_element=(1, 1, 1), same_path_elements=(255, 255, 255)),
		main_overlay=types.SimpleNamespace(add=lambda **kwargs: brush_colors.append(kwargs["brush_color"])))
	fake_recorder._frame_color = lambda name: recorder.Recorder._frame_color(fake_recorder, name)
	fake_recorder._Recorder__overlay_add_bold_rectangle = lambda rectangle, color: recorder.Recorder.\
		_Recorder__overlay_add_bold_rectangle(fake_recorder, rectangle, color)
	rectangles = [_Rectangle((0, 0, 10, 10)), _Rectangle((20, 0, 30, 10))]
	elements = ["element 1", "element 2"]
	monkeypatch.setattr(
		recorder, "get_sorted_rectangles", lambda elements_: (1, 2, [list(zip(rectangles, elements))]))
	unique_array_2d = recorder.Recorder._Recorder__find_unique_element_array_2d(fake_recorder, rectangles[1], elements)
	assert unique_array_2d == "#[0,1]"
	# 4 sides by frame: the other element in red, here white, drawn as #FFFFFE, then the element in an array
	assert brush_colors == [(255, 255, 254)] * 4 + [(1, 1, 1)] * 4


class _FakeDisplay(list):
	"""Replaces the array shared with the process of the tooltip: a list with a lock."""

	def get_lock(self):
		return threading.RLock()


def test_info_tooltip_applies_the_display_of_the_settings(monkeypatch):
	"""
	Tests that the process of the tooltip applies the colors and the transparency changed in the Settings window, once
	by change, and draws the tooltip again.
	"""
	from pywinauto_recorder import element_observer
	transparencies = []
	monkeypatch.setattr(element_observer, "_set_overlay_transparency", lambda overlay, value: transparencies.append(value))
	monkeypatch.setattr(element_observer, "outline_colors", dict(element_observer.outline_colors))
	monkeypatch.setattr(element_observer, "wrapper_old_info_tip", "the element under the mouse cursor")
	display = _FakeDisplay([0] + element_observer._display_values(recorder_colors.DEFAULT_COLORS, 0))
	tooltip = types.SimpleNamespace(display=display)
	assert element_observer._apply_display(display, None, "overlay") == 0
	assert (transparencies, element_observer.wrapper_old_info_tip) == ([0], None)
	element_observer.ElementInfoTooltip.set_display(
		tooltip, dict(recorder_colors.DEFAULT_COLORS, element_outline=(1, 2, 3), parent_outline=(4, 5, 6)), 30)
	assert display == [1, 0x010203, 0x040506, 30]
	assert element_observer._apply_display(display, 0, "overlay") == 1
	assert element_observer.outline_colors == {"element_outline": (1, 2, 3), "parent_outline": (4, 5, 6)}
	assert element_observer._apply_display(display, 1, "overlay") == 1  # no change
	assert transparencies == [0, 30]
	assert element_observer._apply_display(None, 7, "overlay") == 7  # no shared array: the default display


def test_info_tooltip_draws_the_outlines_with_their_colors(monkeypatch):
	"""Tests that the outlines of the element and of its common parent have the colors of the settings."""
	from pywinauto_recorder import element_observer
	window = types.SimpleNamespace(path="W||Window", rect=_Rectangle((0, 0, 400, 300)), parent=lambda: None)
	button = types.SimpleNamespace(path="W||Window->A||Button", rect=_Rectangle((10, 10, 50, 30)), parent=lambda: window)
	edit = types.SimpleNamespace(path="W||Window->B||Edit", rect=_Rectangle((10, 40, 50, 60)), parent=lambda: window)
	for element in (window, button, edit):
		element.rectangle = lambda element=element: element.rect
		element.element_info = types.SimpleNamespace(process_id=7, handle=None)
	monkeypatch.setattr(element_observer, "get_wrapper_path", lambda element, recorded: element.path)
	monkeypatch.setattr(element_observer, "GetCursorPos", lambda: (1, 2))
	monkeypatch.setattr(element_observer, "wrapper_old_info_tip", None)
	monkeypatch.setattr(
		element_observer, "outline_colors", {"element_outline": (1, 2, 3), "parent_outline": (255, 255, 255)})
	outlines = []

	def add(**kwargs):
		if kwargs.get("geometry") is element_observer.oaam.Shape.rectangle and kwargs.get("brush") is None:
			outlines.append((kwargs["x"], kwargs["y"], kwargs["thickness"], kwargs["color"]))

	overlay = types.SimpleNamespace(clear_all=lambda: None, refresh=lambda: None, add=add)
	for element in (button, edit):
		backend = types.SimpleNamespace(
			recorded_from_point=lambda x, y, element=element: element, item_from_point=lambda wrapper, x, y: None,
			properties=lambda element_info: [])
		element_observer._display_info_tooltip(backend, overlay, 1920, recorder_process_id=42)
	# The button, then the edit box and its common parent with the button, the window: pure white is drawn as #FFFFFE
	assert outlines == [(10, 10, 4, (1, 2, 3)), (0, 0, 1, (255, 255, 254)), (10, 40, 4, (1, 2, 3))]


def test_icons_of_the_tray_menu_and_of_the_settings_window_are_in_the_icons_folder():
	"""Tests that the icons of the tray menu and of the Settings window are in the folder of the icons: a missing icon
	is not displayed."""
	from pywinauto_recorder import settings_window
	icons = app.TrayIcons()
	assert icons.folder_with_contents.endswith("folder-with-contents.ico")  # "Open output folder"
	assert {"components.ico", "home.ico", "error.ico"} <= set(settings_window._ICON_NAMES)
	for path in vars(icons).values():
		assert pathlib.Path(path).is_file(), path
	for name in settings_window._ICON_NAMES:
		assert (settings_window.ICONS_FOLDER / name).is_file(), name


def test_settings_window_templates():
	"""
	Tests the templates of the Settings window: the tab control is its last control, so that the pages are displayed
	above it, and the label of each hotkey control is just before it: it is its name for the accessibility tools.
	"""
	from pywinauto_recorder import settings_window
	window = settings_window.SettingsWindow(Settings())
	header, *controls = window._template()
	assert controls[-1][:3] == ["SysTabControl32", "", settings_window.IDC_TABS]
	header, *controls = window._shortcuts_template()
	hotkeys = [i for i, control in enumerate(controls) if control[0] == "msctls_hotkey32"]
	assert [controls[i - 1][1] for i in hotkeys] == [action.label for action in keyboard_shortcuts.ACTIONS]
	header, *controls = window._general_template()
	assert settings_window.IDC_FOLDER_EDIT in [control[2] for control in controls]


def test_the_general_page_has_the_generated_code_at_the_top_and_the_output_folder_at_the_bottom():
	"""
	Tests the template of the page "General": the section "Generated code" is above the section "Output folder", the TAB
	key reaches the check boxes before the edit box of the folder, and the controls are in the page.
	"""
	from pywinauto_recorder import settings_window
	window = settings_window.SettingsWindow(Settings())
	header, *controls = window._general_template()
	page_height = header[1][3]
	ids = [control[2] for control in controls]
	tops = {control[2]: control[3][1] for control in controls}
	assert tops[settings_window.IDC_CODE_TITLE] < tops[settings_window.IDC_SEPARATOR] < tops[
		settings_window.IDC_FOLDER_TITLE]
	assert tops[settings_window.IDC_CODE_ICON] < tops[settings_window.IDC_FOLDER_ICON]
	check_boxes = [ids.index(option.check_box_id) for option in settings_window._CODE_OPTIONS]
	assert max(check_boxes) < ids.index(settings_window.IDC_FOLDER_EDIT) < ids.index(settings_window.IDC_BROWSE)
	# The title of the folder is just before the edit box: it is its name for the accessibility tools
	assert ids.index(settings_window.IDC_FOLDER_TITLE) == ids.index(settings_window.IDC_FOLDER_EDIT) - 1
	assert all(control[3][1] + control[3][3] <= page_height for control in controls)


def test_the_tabs_have_no_icon_and_the_sections_have_their_icon():
	"""
	Tests the icons of the Settings window: the tabs have no icon, and the section "Keyboard shortcuts" has the icon
	keyboard-shortcut.ico. These icons must be in the folder of the icons.
	"""
	from pywinauto_recorder import settings_window
	assert not hasattr(settings_window, "_TAB_ICONS")
	assert dict(settings_window._SECTION_ICONS) == {
		settings_window.IDC_CODE_ICON: "components.ico", settings_window.IDC_FOLDER_ICON: "folder.ico",
		settings_window.IDC_SHORTCUTS_ICON: "keyboard-shortcut.ico", settings_window.IDC_COLORS_ICON: "monitor.ico",
		settings_window.IDC_FILTER_ICON: "filter-list.ico"}
	assert dict(settings_window._BUTTON_ICONS)[settings_window.IDC_FILTER_ADD] == "add.ico"
	assert dict(settings_window._BUTTON_ICONS)[settings_window.IDC_FILTER_REMOVE] == "remove.ico"
	assert {
		"keyboard-shortcut.ico", "monitor.ico", "filter-list.ico", "add.ico", "remove.ico", "settings.ico", "check.ico",
		"error.ico", "help.ico"} <= set(settings_window._ICON_NAMES)


def test_colors_page_template():
	"""
	Tests the template of the page "Colors": a button by color in the order of colors.COLORS, which displays its
	color only (a bitmap, without the code of the color), the label of each button and of each trackbar just before
	it, and the previews on the right of the controls of their group, in the page. The text of a button, not displayed,
	is the label of its color: its name for the accessibility tools.
	"""
	from pywinauto_recorder import settings_window as sw
	header, *controls = sw.SettingsWindow._colors_template()
	page_width, page_height = header[1][2:]
	ids = [control[2] for control in controls]
	rects = {control[2]: control[3] for control in controls}
	buttons = [row.button_id for row in sw._COLOR_ROWS]
	assert [control[1] for control in controls if control[2] in buttons] == [
		color.label for color in recorder_colors.COLORS]
	assert not any(control[1].startswith("#") for control in controls)
	for row in sw._COLOR_ROWS:
		assert ids.index(row.label_id) == ids.index(row.button_id) - 1
		assert controls[ids.index(row.label_id)][1] == row.color.label
		style = controls[ids.index(row.button_id)][4]
		if isinstance(style, int):  # win32con is replaced on the other systems
			assert style & 0x0080  # BS_BITMAP: the text of the button is not displayed
	for row in sw._TRANSPARENCY_ROWS:
		assert ids.index(row.label_id) == ids.index(row.trackbar_id) - 1
		assert controls[ids.index(row.trackbar_id)][0] == "msctls_trackbar32"
	for title_id, title, colors, transparency_row, preview_id in sw._COLOR_GROUPS:
		left, top, width, height = rects[preview_id]
		group_ids = [title_id, transparency_row.trackbar_id, transparency_row.value_id] + [
			row.button_id for row in sw._COLOR_ROWS if row.color in colors]
		assert all(rects[control_id][0] + rects[control_id][2] < left for control_id in group_ids)
		assert top == rects[title_id][1] and top + height == sum(rects[transparency_row.trackbar_id][1::2])
		style = controls[ids.index(preview_id)][4]
		if isinstance(style, int):  # win32con is replaced on the other systems
			assert style & 0x1F == sw._SS_OWNERDRAW
	assert all(rect[0] + rect[2] <= page_width - 6 and rect[1] + rect[3] <= page_height - 6 for rect in rects.values())


def test_window_filter_page_template():
	"""
	Tests the template of the page "Window filter": the radio buttons of the modes in a group, the field and the list
	just after their label (their name for the accessibility tools), the buttons Add and Remove on their right, in the
	order of the TAB key, and in the page.
	"""
	from pywinauto_recorder import settings_window as sw
	header, *controls = sw.SettingsWindow._window_filter_template()
	page_width, page_height = header[1][2:]
	ids = [control[2] for control in controls]
	classes = {control[2]: control[0] for control in controls}
	texts = {control[2]: control[1] for control in controls}
	rects = {control[2]: control[3] for control in controls}
	styles = {control[2]: control[4] for control in controls}
	assert ids == [
		sw.IDC_FILTER_ICON, sw.IDC_FILTER_TITLE, sw.IDC_FILTER_TEXT, sw.IDC_FILTER_IGNORE, sw.IDC_FILTER_ADMIT,
		sw.IDC_FILTER_INPUT_LABEL, sw.IDC_FILTER_INPUT, sw.IDC_FILTER_ADD, sw.IDC_FILTER_LIST_LABEL, sw.IDC_FILTER_LIST,
		sw.IDC_FILTER_REMOVE, sw.IDC_FILTER_HINT, sw.IDC_FILTER_DEFAULT]
	assert (texts[sw.IDC_FILTER_TITLE], texts[sw.IDC_FILTER_TEXT]) == (
		"Window filter", "Define the windows to be taken into account or not, to record and to replay.")
	assert (texts[sw.IDC_FILTER_IGNORE], texts[sw.IDC_FILTER_ADMIT]) == (
		"All the windows, except these ones", "Only these windows")
	assert (classes[sw.IDC_FILTER_INPUT], classes[sw.IDC_FILTER_LIST]) == (0x0085, 0x0083)  # combo box, list box
	assert (texts[sw.IDC_FILTER_ADD], texts[sw.IDC_FILTER_REMOVE]) == ("&Add", "&Remove")
	assert texts[sw.IDC_FILTER_LIST_LABEL] == sw._FILTER_LIST_LABELS["ignore_windows"]
	assert dict(sw._FILTER_MODES) == {sw.IDC_FILTER_IGNORE: "ignore_windows", sw.IDC_FILTER_ADMIT: "admit_windows"}
	for button_id, control_id in ((sw.IDC_FILTER_ADD, sw.IDC_FILTER_INPUT), (sw.IDC_FILTER_REMOVE, sw.IDC_FILTER_LIST)):
		assert rects[button_id][0] > rects[control_id][0] + rects[control_id][2]  # on the right
		assert abs(rects[button_id][1] - rects[control_id][1]) <= 1
	if isinstance(styles[sw.IDC_FILTER_IGNORE], int):  # win32con is replaced on the other systems
		group, tab_stop = 0x00020000, 0x00010000  # WS_GROUP, WS_TABSTOP
		assert styles[sw.IDC_FILTER_IGNORE] & (group | tab_stop) == group | tab_stop
		assert not styles[sw.IDC_FILTER_ADMIT] & (group | tab_stop)  # the arrow keys select the other mode
		assert styles[sw.IDC_FILTER_INPUT_LABEL] & group  # the end of the group of the radio buttons
		assert styles[sw.IDC_FILTER_INPUT] & 0x000F == 0x0002  # CBS_DROPDOWN: a text can be typed
		assert styles[sw.IDC_FILTER_LIST] & 0x0001  # LBS_NOTIFY
	list_rect = rects[sw.IDC_FILTER_LIST]
	assert list_rect[1] + list_rect[3] <= rects[sw.IDC_FILTER_HINT][1]
	assert all(rect[0] + rect[2] <= page_width - 4 and rect[1] + rect[3] <= page_height - 6 for rect in rects.values())


def test_titles_of_the_open_windows():
	"""
	Tests the titles of the open windows proposed in the tab "Window filter": the windows seen by the user, without
	the windows of Pywinauto Recorder and without duplicates, sorted.
	"""
	from pywinauto_recorder import settings_window as sw
	windows = [
		("Untitled - Notepad", True, False, 10), ("Program Manager", True, False, 11), ("", True, False, 12),
		("Hidden window", False, False, 13), ("Settings", True, True, 14),  # cloaked: an application of the Store
		(sw.TITLE, True, False, 42), ("untitled - Notepad ", True, False, 15), ("Untitled - Notepad", True, False, 16),
		("  ", True, False, 17)]
	assert sw._window_titles(windows, process_id=42) == ["Program Manager", "Untitled - Notepad", "untitled - Notepad"]


def _fill_colors(shapes):
	return [shape[2] for shape in shapes if shape[0] == "fill"]


@pytest.mark.parametrize("transparency", [0, 40, 100])
def test_frames_preview(transparency):
	"""
	Tests the preview of the frames: sample elements of a window with their frames, in the colors seen through their
	transparency, inside the preview.
	"""
	from pywinauto_recorder import settings_window as sw
	colors = dict(recorder_colors.DEFAULT_COLORS, unique_element=(1, 2, 3))
	shapes = sw._frames_preview(182, 170, colors, transparency, scale=1.0)
	assert shapes[:2] == [("fill", (0, 0, 182, 170), (160, 160, 160)), ("fill", (1, 1, 181, 169), (255, 255, 255))]
	assert all(0 <= left <= right <= 182 and 0 <= top <= bottom <= 170 for _, (left, top, right, bottom), *_ in shapes)
	frames = _fill_colors(shapes)[-20:]  # 5 frames of 4 sides: the button, the label, its value and 2 items
	assert frames == [recorder_colors.mix(color, under, transparency) for color, under in (
		((1, 2, 3), (225, 225, 225)), ((0, 0, 255), (240, 240, 240)), ((255, 200, 0), (255, 255, 255)),
		((255, 0, 0), (255, 255, 255)), ((255, 0, 0), (255, 255, 255))) for side in range(4)]
	assert [shape[3] for shape in shapes if shape[0] == "text"] == ["OK", "Name", "Value", "Item 1", "Item 2"]


def test_preview_at_150_percent():
	"""Tests that the elements of the previews are larger at 150 %, and stay in the previews."""
	from pywinauto_recorder import settings_window as sw
	colors = recorder_colors.DEFAULT_COLORS
	for preview, width, height in ((sw._frames_preview, 273, 255), (sw._information_preview, 273, 165)):
		shapes = preview(width, height, colors, 40, scale=1.5)
		assert all(0 <= left <= right <= width and 0 <= top <= bottom <= height for _, (left, top, right, bottom), *_ in
		           shapes)
	button = sw._frames_preview(273, 255, colors, 40, scale=1.5)[2][1]
	assert button == (12, 12, 108, 48)  # 8 + 64 and 8 + 24 pixels at 100 %


def test_information_preview():
	"""Tests the preview of the element information: an element and its group, with their outlines."""
	from pywinauto_recorder import settings_window as sw
	colors = dict(recorder_colors.DEFAULT_COLORS, element_outline=(1, 2, 3), parent_outline=(4, 5, 6))
	shapes = sw._information_preview(182, 110, colors, 50, scale=1.0)
	outlines = _fill_colors(shapes)[-8:]  # the group, then the element
	assert outlines == [recorder_colors.mix((4, 5, 6), (243, 243, 243), 50)] * 4 + [
		recorder_colors.mix((1, 2, 3), (255, 255, 255), 50)] * 4
	assert [shape[3] for shape in shapes if shape[0] == "text"] == ["Group", "Text"]
	bars = [shape[1] for shape in shapes if shape[0] == "fill"][-4:]
	assert bars[0][3] - bars[0][1] == 4  # the outline of the element is 4 pixels thick, like on the screen


def test_custom_colors_of_the_color_dialog():
	"""Tests that the custom colors of the 'Color' dialog box are the default colors at first, without duplicates."""
	from pywinauto_recorder import settings_window as sw
	custom_colors = list(sw._default_custom_colors())
	assert custom_colors[:5] == [0x00FF00, 0x00C8FF, 0xFF0000, 0x0000FF, 0xFF00FF]  # COLORREF: 0x00BBGGRR
	assert custom_colors[5:] == [0xFFFFFF] * 11


def test_color_button_displays_a_rectangle_of_its_color(monkeypatch):
	"""
	Tests that a button of the tab "Colors" displays a rectangle of its color, with a gray border, as large as the
	inside of the button without its margins, and not the code of the color: the text of the button, its name for the
	accessibility tools, does not change. The previous rectangle is deleted.
	"""
	from pywinauto_recorder import settings_window as sw
	bitmaps, images, brushes, deleted = [], [], [], []

	def get_client_rect(control, rect):
		rect._obj.right, rect._obj.bottom = 152, 39  # 58 x 14 dialog units at 150 %
		return True

	def create_compatible_bitmap(hdc, width, height):
		bitmaps.append((width, height))
		return 100 + len(bitmaps)

	functions = types.SimpleNamespace(
		GetDpiForWindow=lambda hwnd: 144, GetClientRect=get_client_rect, GetDC=lambda hwnd: "hdc",
		ReleaseDC=lambda hwnd, hdc: 1, CreateCompatibleDC=lambda hdc: "memory hdc",
		CreateCompatibleBitmap=create_compatible_bitmap, SelectObject=lambda hdc, gdi_object: "old bitmap",
		CreateSolidBrush=lambda color: ("brush", color), FillRect=lambda hdc, rect, brush: brushes.append(brush),
		FrameRect=lambda hdc, rect, brush: brushes.append(brush), GetSysColorBrush=lambda index: ("system", index),
		DeleteObject=deleted.append, DeleteDC=lambda hdc: True,
		SendMessageW=lambda hwnd, message, wparam, lparam: images.append((hwnd, message, wparam, lparam)))
	monkeypatch.setattr(sw, "_windows_functions", lambda: functions)
	window = sw.SettingsWindow(Settings())
	row = sw._COLOR_ROWS[0]
	for color in ((1, 2, 3), (255, 255, 255)):
		window._set_color(row, color, button=42)
	assert bitmaps == [(152 - 2 * 9, 39 - 2 * 8)] * 2  # margins of 6 and 5 pixels at 100 %
	border = ("system", sw._COLOR_GRAYTEXT)
	assert brushes == [("brush", 0x030201), border, ("brush", 0xFFFFFF), border]
	assert images == [(42, sw._BM_SETIMAGE, sw._IMAGE_BITMAP, 101), (42, sw._BM_SETIMAGE, sw._IMAGE_BITMAP, 102)]
	assert deleted == [("brush", 0x030201), ("brush", 0xFFFFFF), 101]
	assert (window._colors[row.color.name], window._swatches) == ((255, 255, 255), {row.button_id: 102})


@pytest.mark.parametrize("high_contrast", [False, True])
def test_code_sample_is_gray_when_its_option_is_not_checked(monkeypatch, high_contrast):
	"""
	Tests the colors of the code samples of the tab "General": the code of an option that is not checked is gray, like
	the code of the options that are not implemented yet, also with a high contrast theme, with the colors of the theme.
	"""
	from pywinauto_recorder import settings_window as sw
	menu_click, = [option for option in sw._CODE_OPTIONS if option.name == "menu_click"]
	system_colors = {sw._COLOR_GRAYTEXT: 0x6D6D6D, sw._COLOR_BTNTEXT: 0x000001, sw._COLOR_BTNFACE: 0xF0F0F0}
	drawn = {}

	def send_message(control, message, wparam, lparam):
		checked = message == sw._BM_GETCHECK and control == ("page", menu_click.check_box_id)
		return sw._BST_CHECKED if checked else 0

	functions = types.SimpleNamespace(
		GetDlgCtrlID=lambda control: control, GetDlgItem=lambda page, control_id: (page, control_id),
		SendMessageW=send_message, GetSysColor=system_colors.__getitem__,
		SetTextColor=lambda hdc, color: drawn.update(text=color),
		SetBkColor=lambda hdc, color: drawn.update(background=color), CreateSolidBrush=lambda color: ("brush", color))
	monkeypatch.setattr(sw, "_windows_functions", lambda: functions)
	window = sw.SettingsWindow(Settings())
	window._high_contrast = high_contrast
	colors = []
	for option in sw._CODE_OPTIONS:
		drawn.clear()
		brush = window._on_ctl_color_static("page", 0x0138, "hdc", option.code_id)  # WM_CTLCOLORSTATIC
		assert brush == ("brush", drawn["background"])
		colors.append((drawn["text"], drawn["background"]))
	if high_contrast:
		gray, normal = (0x6D6D6D, 0xF0F0F0), (0x000001, 0xF0F0F0)
	else:
		gray, normal = (0x6D6D6D, sw._rgb(236, 236, 236)), (sw._rgb(51, 51, 51), sw._rgb(230, 230, 230))
	assert [option.name for option in sw._CODE_OPTIONS] == [
		"relative_coordinates", "menu_click", "set_text", "set_combobox"]
	assert colors == [gray, normal, gray, gray]


def test_click_on_a_check_box_draws_its_code_sample_again(monkeypatch):
	"""
	Tests that a click on the check box of an option draws its code sample again: it is gray when the option is not
	checked.
	"""
	from pywinauto_recorder import settings_window as sw
	invalidated = []
	functions = types.SimpleNamespace(
		GetDlgItem=lambda dialog, control_id: (dialog, control_id) if dialog == "general page" else 0,
		InvalidateRect=lambda control, rect, erase: invalidated.append((control, rect, erase)))
	monkeypatch.setattr(sw, "_windows_functions", lambda: functions)
	monkeypatch.setattr(sw.win32con, "BN_CLICKED", 0, raising=False)
	window = sw.SettingsWindow(Settings())
	window.hwnd, window.pages = "window", ["general page", "shortcuts page", "colors page"]
	implemented = [option for option in sw._CODE_OPTIONS if option.implemented]
	for option in implemented:
		check_box = ("general page", option.check_box_id)
		assert window._on_command("general page", 0x0111, option.check_box_id, check_box)  # WM_COMMAND, BN_CLICKED
	assert invalidated == [(("general page", option.code_id), None, True) for option in implemented]


def test_message_filter_of_the_settings_window_ignores_the_other_windows(monkeypatch):
	"""Tests that the filter of the messages ignores the messages of the other windows, like an error message."""
	from pywinauto_recorder import settings_window
	functions = types.SimpleNamespace(IsChild=lambda parent, child: False, GetKeyState=lambda key: -128)
	monkeypatch.setattr(settings_window, "_windows_functions", lambda: functions)
	monkeypatch.setattr(settings_window, "_class_name", lambda hwnd: "Button")
	window = settings_window.SettingsWindow(Settings())
	window.hwnd = 10
	selected = []
	monkeypatch.setattr(window, "_select_next_page", selected.append)
	assert not window._filter_message(settings_window._MSG(hwnd=20, message=0x0100, wParam=0x09))  # another window
	assert window._filter_message(settings_window._MSG(hwnd=10, message=0x0100, wParam=0x09))
	assert not window._filter_message(settings_window._MSG(hwnd=10, message=0x0200, wParam=0))  # WM_MOUSEMOVE
	assert selected == [-1]  # SHIFT is pressed too: the previous tab


def test_open_folder_creates_the_folder(monkeypatch, tmp_path):
	"""Tests that the folder opened in the Explorer is created if needed."""
	from pywinauto_recorder import settings_window
	opened = []
	output_folder = tmp_path / "Pywinauto recorder"
	monkeypatch.setattr(settings_window.os, "startfile", opened.append, raising=False)
	settings_window.open_folder(output_folder)
	assert output_folder.is_dir()
	assert opened == [str(output_folder)]


def test_task_dialog_configuration_has_the_size_given_by_windows():
	"""Tests that the configuration of a task dialog has the size of TASKDIALOGCONFIG in CommCtrl.h (packed)."""
	from pywinauto_recorder import settings_window
	assert ctypes.sizeof(settings_window._TASKDIALOGCONFIG) == (160 if ctypes.sizeof(ctypes.c_void_p) == 8 else 96)


@pytest.mark.parametrize("icon", [1234, None])
def test_show_error_displays_a_task_dialog_with_the_icon_error_ico(monkeypatch, icon):
	"""
	Tests that an error is displayed in a task dialog of Windows, with the icon error.ico at the size given by the DPI,
	or with the error icon of Windows if error.ico cannot be loaded.
	"""
	from pywinauto_recorder import settings_window
	task_dialogs, loaded_icons, destroyed_icons = [], [], []

	def task_dialog_indirect(config, button, radio_button, verification_flag_checked):
		fields = config.contents
		task_dialogs.append((
			fields.cbSize, fields.hwndParent, fields.dwFlags, fields.dwCommonButtons, fields.hMainIcon,
			fields.pszWindowTitle, fields.pszMainInstruction, fields.pszContent))
		return 0  # S_OK

	def load_icon_file(path, size):
		loaded_icons.append((pathlib.Path(path), size))
		return icon

	functions = types.SimpleNamespace(TaskDialogIndirect=task_dialog_indirect, GetDpiForWindow=lambda hwnd: 144)
	monkeypatch.setattr(settings_window, "_windows_functions", lambda: functions)
	monkeypatch.setattr(settings_window, "_load_icon_file", load_icon_file)
	monkeypatch.setattr(settings_window.win32gui, "DestroyIcon", destroyed_icons.append)
	settings_window.show_error(42, "The settings cannot be saved", "The disk is full.", icons_folder="Icons")
	assert loaded_icons == [(pathlib.Path("Icons", "error.ico"), 48)]  # 32 pixels at 150 %
	flags = settings_window._TDF_ALLOW_DIALOG_CANCELLATION | settings_window._TDF_POSITION_RELATIVE_TO_WINDOW
	if icon:
		flags |= settings_window._TDF_USE_HICON_MAIN
	assert task_dialogs == [(
		ctypes.sizeof(settings_window._TASKDIALOGCONFIG), 42, flags, settings_window._TDCBF_OK_BUTTON,
		icon or settings_window._TD_ERROR_ICON, settings_window.TITLE, "The settings cannot be saved",
		"The disk is full.")]
	assert destroyed_icons == ([icon] if icon else [])  # the icon is destroyed once the error is closed


@pytest.mark.parametrize("task_dialog_result", [None, -2147024809])  # no task dialogs, E_INVALIDARG
def test_show_error_displays_a_message_box_without_task_dialog(monkeypatch, task_dialog_result):
	"""
	Tests that an error is displayed in a message box, with the error icon of Windows, without the task dialogs (version
	5 of the common controls) or if the task dialog cannot be displayed.
	"""
	from pywinauto_recorder import settings_window
	message_boxes = []
	functions = types.SimpleNamespace(
		MessageBoxW=lambda *args: message_boxes.append(args), GetDpiForWindow=lambda hwnd: 96)
	if task_dialog_result is not None:
		functions.TaskDialogIndirect = lambda *args: task_dialog_result
	monkeypatch.setattr(settings_window, "_windows_functions", lambda: functions)
	monkeypatch.setattr(settings_window, "_load_icon_file", lambda path, size: None)
	settings_window.show_error(None, "The folder cannot be chosen", "The folder dialog box is not available.")
	error_style = settings_window.win32con.MB_OK | settings_window.win32con.MB_ICONERROR
	assert message_boxes == [(
		None, "The folder cannot be chosen\n\nThe folder dialog box is not available.", settings_window.TITLE,
		error_style)]


def test_open_web_site(monkeypatch):
	"""Tests that 'Web site' opens the documentation in the default browser."""
	opened = []
	monkeypatch.setattr(app.webbrowser, "open", opened.append)
	app.open_web_site()
	assert opened == ["https://pywinauto-recorder.readthedocs.io"]


@pytest.mark.parametrize("mode, calls", [
	(recorder.RecorderMode.RECORD, ["stop_recording"]), (recorder.RecorderMode.INFO, []), (recorder.RecorderMode.STOP, [])])
def test_show_about_stops_the_recording_first(monkeypatch, mode, calls):
	"""Tests that 'About' writes the recording in progress (stop_recording) before displaying the splash screen."""
	splash_screens = []
	monkeypatch.setattr(app, "display_splash_screen", lambda *args, **kwargs: splash_screens.append(args))
	fake_recorder = _FakeRecorderForMenu(mode)
	app.show_about(fake_recorder)
	assert fake_recorder.calls == calls
	assert fake_recorder.mode is recorder.RecorderMode.STOP
	assert len(splash_screens) == 1


class _FakeRecorderForQuit:
	"""Replaces the Recorder in the tests of Recorder.quit: it records the calls in their order."""

	def __init__(self, mode, alive_after_join=False):
		self.mode = mode
		self.calls = []
		self.alive_after_join = alive_after_join
		self.main_overlay = types.SimpleNamespace(
			clear_all=lambda: self.calls.append("clear overlay"), refresh=lambda: self.calls.append("refresh overlay"))
		self.element_info_tooltip = "tooltip"

	def stop_recording(self):
		self.calls.append("stop_recording")
		self.mode = recorder.RecorderMode.STOP

	def join(self, timeout=None):
		self.calls.append(("join", timeout, self.mode))

	def is_alive(self):
		return self.alive_after_join


@pytest.mark.parametrize("mode, calls", [
	(recorder.RecorderMode.RECORD, ["stop_recording"]), (recorder.RecorderMode.INFO, []), (recorder.RecorderMode.STOP, [])])
def test_recorder_quit(capsys, mode, calls):
	"""
	Tests that quit() writes the recording in progress, stops the recorder, and then stops the tooltip.

	It waits for the end of the loop of the recorder at most QUIT_TIMEOUT seconds, and then stops the element
	information tooltip. Before, the recording in progress was lost.
	"""
	fake_recorder = _FakeRecorderForQuit(mode)
	recorder.Recorder.quit(fake_recorder)
	assert fake_recorder.calls == calls + [
		"clear overlay", "refresh overlay", ("join", recorder.QUIT_TIMEOUT, recorder.RecorderMode.QUIT)]
	assert not hasattr(fake_recorder, "element_info_tooltip")
	assert capsys.readouterr().out == "Quit\n"


def test_recorder_quit_does_not_wait_forever(capsys):
	"""Tests that quit() returns, and stops the tooltip, when the loop of the recorder is blocked."""
	fake_recorder = _FakeRecorderForQuit(recorder.RecorderMode.INFO, alive_after_join=True)
	recorder.Recorder.quit(fake_recorder)
	assert not hasattr(fake_recorder, "element_info_tooltip")
	assert recorder.QUIT_TIMEOUT == 10
	assert capsys.readouterr().out == "The recorder did not stop within 10 seconds.\nQuit\n"


@pytest.mark.parametrize("mode, calls, new_mode", [
	(recorder.RecorderMode.STOP, [], recorder.RecorderMode.INFO),
	(recorder.RecorderMode.INFO, [], recorder.RecorderMode.STOP),
	(recorder.RecorderMode.RECORD, ["stop_recording"], recorder.RecorderMode.INFO),
])
def test_recorder_toggle_element_info(mode, calls, new_mode):
	"""
	Tests that displaying element information stops the recording in progress with stop_recording().

	The recorded script is written. Before, the recording was lost (menu and CTRL+SHIFT+D).
	"""
	fake_recorder = _FakeRecorderForMenu(mode)
	recorder.Recorder.toggle_element_info(fake_recorder)
	assert fake_recorder.calls == calls
	assert fake_recorder.mode is new_mode


class _BlockingRecorder:
	"""A recorder whose replay lasts until 'finish' is set."""

	def __init__(self):
		self.finish = threading.Event()
		self.codes = []
		self.waits_for_enter = []

	def playback(self, str_code='', filename='', wait_for_enter=True):
		self.codes.append(str_code)
		self.waits_for_enter.append(wait_for_enter)
		self.finish.wait(5)
		return True


def test_clipboard_replay_runs_in_a_thread():
	"""
	Tests that the clipboard is replayed in a thread.

	start() returns at once, is_running() is True until the end of the replay, and a second replay cannot start
	meanwhile.
	"""
	blocking_recorder = _BlockingRecorder()
	replay = app.Replay(blocking_recorder)
	assert replay.is_running() is False
	assert replay.start("first code") is True
	assert replay.is_running() is True
	assert replay.start("second code") is False
	blocking_recorder.finish.set()
	replay._thread.join(5)
	assert replay.is_running() is False
	assert blocking_recorder.codes == ["first code"]
	assert replay.start("third code") is True
	replay._thread.join(5)
	assert blocking_recorder.codes == ["first code", "third code"]


def test_clipboard_replay_does_not_wait_for_enter():
	"""
	Tests that the replay of the clipboard does not wait for the Enter key after an error.

	Before, it ended only when the Enter key was pressed in the console of Pywinauto Recorder: until then, the 'play'
	icon stayed displayed, and the menu entries, 'Quit' included, stayed grayed.
	"""
	blocking_recorder = _BlockingRecorder()
	blocking_recorder.finish.set()
	replay = app.Replay(blocking_recorder)
	assert replay.start("code") is True
	replay._thread.join(5)
	assert blocking_recorder.waits_for_enter == [False]


class _FakeRecorderForReplays:
	"""Replaces the Recorder for "Start replaying a file": the replay changes the current folder and the import path,
	like player.playback."""

	def __init__(self, mode=recorder.RecorderMode.INFO, output_folder=None):
		self.mode = mode
		self.output_folder = output_folder
		self.calls = []

	def stop_recording(self):
		self.calls.append("stop_recording")
		self.mode = recorder.RecorderMode.STOP

	def playback(self, str_code='', filename='', wait_for_enter=True):
		self.calls.append(("playback", str_code, filename, wait_for_enter, threading.current_thread().name))
		if filename:
			os.chdir(os.path.dirname(filename))
			sys.path.append(os.path.dirname(filename))
		return True


@pytest.fixture
def file_replay(monkeypatch, tmp_path):
	"""
	Replaces the 'Open' dialog box of "Start replaying a file", the initialization of COM and the error messages: they
	are written in the returned namespace. The dialog box returns the file 'chosen', None by default.
	"""
	replay = types.SimpleNamespace(chosen=None, dialogs=[], com=[], errors=[])

	def choose_file(**options):
		replay.dialogs.append(dict(options, thread=threading.current_thread().name))
		if isinstance(replay.chosen, Exception):
			raise replay.chosen
		return replay.chosen() if callable(replay.chosen) else replay.chosen

	monkeypatch.setattr(app, "choose_file", choose_file)
	monkeypatch.setattr(app, "initialize_com", lambda: replay.com.append("initialize") or True)
	monkeypatch.setattr(app, "uninitialize_com", lambda: replay.com.append("uninitialize"))
	monkeypatch.setattr(app, "show_error", lambda owner, *args, **kwargs: replay.errors.append(args))
	monkeypatch.chdir(tmp_path)
	monkeypatch.setattr(sys, "path", list(sys.path))
	return replay


def _replay_a_chosen_file(fake_recorder):
	"""Starts the replay of a file chosen in the 'Open' dialog box, and waits for its end."""
	replay = app.Replay(fake_recorder)
	assert replay.start_file() is True
	replay._thread.join(20)
	assert not replay.is_running(), "The replay is not finished."
	return replay


def test_replay_file_replays_the_chosen_file(file_replay, tmp_path):
	"""
	Tests "Start replaying a file" of the tray menu: it chooses a Python file in the 'Open' dialog box of Windows, in the
	output folder at first, then replays it in a thread, without waiting for the Enter key after an error. COM is
	initialized in this thread for the dialog box. The recording in progress is written before the replay: it is not
	lost. The current folder and the import path changed by the replay are given back after it.
	"""
	script = tmp_path / "scripts" / "recorded.py"
	script.parent.mkdir()
	script.write_text("print('replayed')", encoding="utf-8")
	file_replay.chosen = str(script)
	fake_recorder = _FakeRecorderForReplays(recorder.RecorderMode.RECORD, output_folder=tmp_path / "output")
	current_folder, import_path = os.getcwd(), list(sys.path)
	_replay_a_chosen_file(fake_recorder)
	thread_name = "Pywinauto Recorder replay"
	assert file_replay.dialogs == [
		dict(initial_folder=tmp_path / "output", title="Python file to replay", ok_label="Replay", thread=thread_name)]
	assert file_replay.com == ["initialize", "uninitialize"]
	assert fake_recorder.calls == ["stop_recording", ("playback", "", str(script), False, thread_name)]
	assert (os.getcwd(), sys.path) == (current_folder, import_path)
	assert file_replay.errors == []


def test_replay_file_displays_the_default_output_folder_at_first(file_replay):
	"""Tests that the 'Open' dialog box of "Start replaying a file" displays the default output folder at first."""
	_replay_a_chosen_file(_FakeRecorderForReplays(output_folder=None))
	assert file_replay.dialogs[0]["initial_folder"] == DEFAULT_OUTPUT_FOLDER


def test_replay_file_cancelled(file_replay):
	"""Tests that nothing is replayed when the 'Open' dialog box is cancelled: the recording in progress goes on."""
	fake_recorder = _FakeRecorderForReplays(recorder.RecorderMode.RECORD)
	_replay_a_chosen_file(fake_recorder)
	assert (fake_recorder.calls, fake_recorder.mode) == ([], recorder.RecorderMode.RECORD)
	assert file_replay.com == ["initialize", "uninitialize"]


def test_replay_file_when_the_dialog_box_cannot_be_displayed(file_replay, capsys):
	"""Tests that an error message is displayed when the 'Open' dialog box cannot be displayed: nothing is replayed."""
	file_replay.chosen = OSError("No dialog box.")
	fake_recorder = _FakeRecorderForReplays()
	_replay_a_chosen_file(fake_recorder)
	assert file_replay.errors == [("The file to replay cannot be chosen", "No dialog box.")]
	assert fake_recorder.calls == []
	assert file_replay.com == ["initialize", "uninitialize"]
	assert "The file to replay cannot be chosen: No dialog box." in capsys.readouterr().err


def test_replay_file_when_the_file_cannot_be_read(file_replay, tmp_path):
	"""Tests that an error message is displayed when the chosen file cannot be read, and that the folder is restored."""
	script = tmp_path / "not utf-8.py"
	file_replay.chosen = str(script)
	fake_recorder = _FakeRecorderForReplays()

	def playback(str_code='', filename='', wait_for_enter=True):
		os.chdir(os.path.dirname(filename) + os.sep + "..")
		raise UnicodeDecodeError("utf-8", b"\xe9", 0, 1, "invalid continuation byte")

	fake_recorder.playback = playback
	current_folder = os.getcwd()
	_replay_a_chosen_file(fake_recorder)
	(instruction, details), = file_replay.errors
	assert instruction == "The file cannot be replayed"
	assert details.startswith(str(script) + "\n\n") and "invalid continuation byte" in details
	assert os.getcwd() == current_folder


def test_one_replay_at_a_time(file_replay):
	"""
	Tests that the tray menu starts one replay at a time: while the file to replay is chosen, and during a replay,
	start_file() and start() do nothing. The tray menu grays the entries of the replays.
	"""
	dialog_displayed, dialog_closed = threading.Event(), threading.Event()

	def chosen():
		dialog_displayed.set()
		assert dialog_closed.wait(20)
		return None

	file_replay.chosen = chosen
	fake_recorder = _FakeRecorderForReplays()
	replay = app.Replay(fake_recorder)
	assert replay.start_file() is True
	try:
		assert dialog_displayed.wait(20)
		assert replay.is_running()
		assert (replay.start_file(), replay.start("code")) == (False, False)
		assert fake_recorder.calls == []
	finally:
		dialog_closed.set()
		replay._thread.join(20)
	assert not replay.is_running()
	assert len(file_replay.dialogs) == 1


class _FakeWin32Gui:
	"""Records the native menus built by SysTrayIcon._fill_menu."""

	def __init__(self):
		self.menus = {}

	def CreatePopupMenu(self):
		handle = 1000 + len(self.menus)
		self.menus[handle] = []
		return handle

	def InsertMenu(self, menu, position, flags, item_id, text):
		self.menus[menu].insert(position, "separator")

	def InsertMenuItem(self, menu, position, by_position, menu_item_info):
		self.menus[menu].insert(position, menu_item_info)

	@staticmethod
	def LOWORD(value):
		return value & 0xFFFF


def test_tray_menu_is_built_from_the_entries(monkeypatch):
	"""Tests that the native menu has the current texts, the grayed state, the submenus, and calls the right actions."""
	fake_win32gui = _FakeWin32Gui()
	monkeypatch.setattr(app, "win32gui", fake_win32gui)
	monkeypatch.setattr(app.win32gui_struct, "PackMENUITEMINFO", lambda **kwargs: (kwargs, None))
	tray = object.__new__(app.SysTrayIcon)
	tray._actions_by_id = {}
	monkeypatch.setattr(tray, "_menu_bitmap", lambda icon: "bitmap of " + icon, raising=False)
	clicked = []
	items = [
		app.MenuItem(lambda: "First", "first.ico", action=lambda tray_: clicked.append("first")),
		app.MENU_SEPARATOR,
		app.MenuItem("Submenu", None, submenu=[app.MenuItem("Grayed", enabled=False)]),
		app.MenuItem("Last", action=lambda tray_: clicked.append("last")),
	]
	menu = fake_win32gui.CreatePopupMenu()
	tray._fill_menu(menu, items)
	entries = fake_win32gui.menus[menu]
	assert [entry if entry == "separator" else entry["text"] for entry in entries] == ["First", "separator", "Submenu", "Last"]
	assert entries[0]["hbmpItem"] == "bitmap of first.ico" and entries[0]["fState"] is None
	submenu_entries = fake_win32gui.menus[entries[2]["hSubMenu"]]
	assert submenu_entries[0]["text"] == "Grayed"
	assert submenu_entries[0]["fState"] == app.win32con.MFS_GRAYED
	tray.command(None, None, entries[3]["wID"], None)
	tray.command(None, None, entries[0]["wID"], None)
	tray.command(None, None, submenu_entries[0]["wID"], None)  # a grayed entry has no action
	assert clicked == ["last", "first"]


def test_tray_icon_message_handlers_return_an_int(monkeypatch):
	"""
	Tests that the handlers of the messages of the tray icon return an int: the result of the window procedure.

	Before, restart, destroy and command returned None, which recent versions of pywin32 refuse: "WNDPROC return value
	cannot be converted to LRESULT" was printed, twice when quitting for example.
	"""
	calls = []
	monkeypatch.setattr(app, "win32gui", types.SimpleNamespace(
		NIM_DELETE=2, LOWORD=lambda value: value & 0xFFFF,
		Shell_NotifyIcon=lambda message, nid: calls.append("Shell_NotifyIcon"),
		PostQuitMessage=lambda exit_code: calls.append("PostQuitMessage")))
	tray = object.__new__(app.SysTrayIcon)
	tray.hwnd = 42
	tray.on_quit = lambda tray_: calls.append("on_quit")
	tray.default_action = lambda tray_: calls.append("default_action")
	tray._actions_by_id = {1024: lambda tray_: calls.append("action")}
	tray.refresh_icon = lambda: calls.append("refresh_icon")
	tray.show_menu = lambda: calls.append("show_menu")
	results = [
		tray.restart(42, 0, 0, 0),
		tray.command(42, 0, 1024, 0),
		tray.command(42, 0, 9999, 0),  # an entry without action
		tray.notify(42, 0, 0, app.win32con.WM_LBUTTONDBLCLK),
		tray.notify(42, 0, 0, app.win32con.WM_RBUTTONUP),
		tray.destroy(42, 0, 0, 0)]
	assert [type(result) for result in results] == [int] * 6
	assert calls == [
		"refresh_icon", "action", "default_action", "show_menu", "on_quit", "Shell_NotifyIcon", "PostQuitMessage"]


def test_tray_icon_removed_even_if_on_quit_fails(monkeypatch):
	"""
	Tests that the tray icon is removed and run() stopped, even if on_quit raises an exception.

	Before, the application kept running without its tray icon.
	"""
	calls = []
	monkeypatch.setattr(app, "win32gui", types.SimpleNamespace(
		NIM_DELETE=2, Shell_NotifyIcon=lambda message, nid: calls.append(("Shell_NotifyIcon", message, nid)),
		PostQuitMessage=lambda exit_code: calls.append(("PostQuitMessage", exit_code))))
	tray = object.__new__(app.SysTrayIcon)
	tray.hwnd = 42

	def on_quit(tray_):
		raise RuntimeError("The recorded script cannot be written")
	tray.on_quit = on_quit
	with pytest.raises(RuntimeError):
		tray.destroy(42, None, None, None)
	assert calls == [("Shell_NotifyIcon", 2, (42, 0)), ("PostQuitMessage", 0)]


################################################################################################
#                               Version check and splash screen                                #
################################################################################################

import socket
import ssl
import urllib.error

VERSION_INFO_RC = PACKAGE_DIR.parent / "bin" / "VersionInfo.rc"


@pytest.fixture
def version_not_checked():
	"""check_version() checks the version once: this fixture clears its cache before and after the test."""
	app.check_version.cache_clear()
	yield
	app.check_version.cache_clear()


@pytest.mark.parametrize("older, newer", [
	("0.6.8", "0.6.9"), ("0.6.9", "0.10.0"), ("0.6.9", "1.0.0.dev0"), ("1.0.0.dev0", "1.0.0a1"), ("1.0.0a1", "1.0.0b1"),
	("1.0.0b1", "1.0.0b2"), ("1.0.0b2", "1.0.0rc1"), ("1.0.0rc1", "1.0.0"), ("1.0.0", "1.0.1"), ("1.0.0", "1.0.0.post1"),
])
def test_version_key_order(older, newer):
	"""Tests that the versions are compared as numbers, and that a pre-release comes before its final release."""
	assert app.version_key(older) < app.version_key(newer)
	assert app.version_key(newer) > app.version_key(older)


@pytest.mark.parametrize("version, same_version", [
	("1.0", "1.0.0"), ("v0.6.9", "0.6.9"), (" 0.6.9\r\n", "0.6.9"), ("1.0.0B1", "1.0.0b1"), ("1.0.0-beta.1", "1.0.0b1"),
])
def test_version_key_same_version(version, same_version):
	assert app.version_key(version) == app.version_key(same_version)


@pytest.mark.parametrize("installed, latest, console_message, version_line", [
	("0.6.9", "0.6.9", "Your Pywinauto recorder is up to date.", "Pywinauto recorder 0.6.9"),
	(
		"0.6.8", "0.6.9", "Pywinauto recorder v0.6.9 is available!",
		"Your version of Pywinauto recorder (0.6.8) is not up to date (0.6.9 is available!)"),
	(
		"1.0.0.dev0", "0.6.9", "Your Pywinauto recorder 1.0.0.dev0 is newer than the latest published version (0.6.9).",
		"Pywinauto recorder 1.0.0.dev0"),
	(
		"0.6.9", None, "Cannot check whether a newer version of Pywinauto recorder is available.",
		"Pywinauto recorder 0.6.9"),
])
def test_version_messages(installed, latest, console_message, version_line):
	"""
	Tests the messages of the console and of the splash screen.

	Before, a development version was "not up to date" because it was not the latest published version, and "up to
	date" when the version could not be checked.
	"""
	assert app.version_messages(installed, latest) == (console_message, version_line)


class _FakeResponse:
	"""Replaces the response of urllib.request.urlopen."""

	def __init__(self, content):
		self.content = content

	def __enter__(self):
		return self

	def __exit__(self, *exc_info):
		return False

	def read(self):
		return self.content


def test_get_latest_version_reads_version_info_rc(monkeypatch):
	"""Tests that the latest version is read in bin/VersionInfo.rc of the branch master, with a timeout."""
	if not VERSION_INFO_RC.is_file():
		pytest.skip("bin/VersionInfo.rc is not next to the package")
	requests = []

	def urlopen(url, timeout=None):
		requests.append((url, timeout))
		return _FakeResponse(VERSION_INFO_RC.read_bytes())
	monkeypatch.setattr(app.urllib.request, "urlopen", urlopen)
	assert app.get_latest_version() == pywinauto_recorder.__version__
	assert requests == [(app.LATEST_VERSION_URL, app.VERSION_CHECK_TIMEOUT)]
	assert app.LATEST_VERSION_URL.endswith("/beuaaa/pywinauto_recorder/master/bin/VersionInfo.rc")
	assert 0 < app.VERSION_CHECK_TIMEOUT <= 10


@pytest.mark.parametrize("content", [
	b"", b"<html>Proxy authentication required</html>", b'VALUE "ProductVersion", ""',
	b'VALUE "ProductVersion", "unknown"', b"\xff\xfe\x00"])
def test_get_latest_version_unexpected_content(monkeypatch, content):
	"""Tests that an unexpected content, a page of a proxy for example, gives no version."""
	monkeypatch.setattr(app.urllib.request, "urlopen", lambda url, timeout=None: _FakeResponse(content))
	assert app.get_latest_version() is None


@pytest.mark.parametrize("error", [
	urllib.error.URLError("no network"), socket.timeout("timed out"), ssl.SSLError("certificate verify failed"),
	ConnectionResetError("connection reset"), ValueError("unknown url type")])
def test_get_latest_version_network_errors(monkeypatch, error):
	"""
	Tests that the errors are ignored.

	Before, only URLError was caught: another error, a connection reset while reading the response for example, stopped
	Pywinauto Recorder at startup.
	"""
	def urlopen(url, timeout=None):
		raise error
	monkeypatch.setattr(app.urllib.request, "urlopen", urlopen)
	assert app.get_latest_version() is None


def test_check_version_is_done_once(monkeypatch, capsys, version_not_checked):
	"""
	Tests that check_version() prints the message in the console and returns the line of the splash screen.

	The version is checked only once: "About" displays the splash screen again without a new request.
	"""
	requests = []
	monkeypatch.setattr(app, "get_latest_version", lambda: requests.append("request") or "0.0.1")
	version_line = app.check_version()
	assert version_line == "Pywinauto recorder " + pywinauto_recorder.__version__
	assert capsys.readouterr().out == (
		"Your Pywinauto recorder " + pywinauto_recorder.__version__ + " is newer than the latest published version (0.0.1).\n")
	assert app.check_version() == version_line
	assert capsys.readouterr().out == ""
	assert requests == ["request"]


def test_splash_screen_text_lines():
	"""Tests the lines of text of the splash screen: the titles of the actions and their keyboard shortcuts are in its
	columns."""
	text_lines = app._splash_screen_text_lines("Pywinauto recorder 1.2.3")
	assert len(text_lines) == 24
	assert text_lines[6] == "Pywinauto recorder 1.2.3"
	assert text_lines[9:17] == [''] * 8
	assert text_lines[23] == ''


def test_splash_screen_displays_the_keyboard_shortcuts():
	"""Tests that the splash screen displays the keyboard shortcuts under the titles of their actions."""
	assert app._splash_screen_columns() == [
		(9, "Record / Stop", "Smart mode On / Off"), (10, "CTRL+ALT+R", "CTRL+ALT+S"),
		(12, "Search algorithm speed", "Display / Hide information"), (13, "", "CTRL+SHIFT+D"),
		(15, "Copy python code in clipboard", 'Click on "Quit" in'), (16, "CTRL+SHIFT+F", "tray menu to quit")]
	columns = app._splash_screen_columns(dict(DEFAULT_SHORTCUTS, record="F9", smart_mode=""))
	assert columns[1] == (10, "F9", "")


class _FakeSplashOverlay:
	"""Replaces overlay_arrows_and_more.Overlay: it keeps what is displayed at each refresh, and whether it is closed."""

	def __init__(self, transparency=0.0):
		self.items = []
		self.frames = []
		self.closed = False

	def quit(self, timeout=None):
		self.closed = True

	def clear_all(self):
		self.items = []

	def add(self, **kwargs):
		self.items.append(kwargs)

	def refresh(self):
		self.frames.append(list(self.items))


def _patch_splash_screen(monkeypatch, get_cursor_pos):
	"""
	Patches the splash screen: a 1920x1080 screen, fake overlays and the given function for the position of the mouse.

	:return: The list of the overlays that the splash screen will create: the foreground, then the background
	"""
	overlays = []

	def make_overlay(transparency=0.0):
		overlays.append(_FakeSplashOverlay(transparency))
		return overlays[-1]
	monkeypatch.setattr(app.oaam, "Overlay", make_overlay)
	monkeypatch.setattr(app, "time", types.SimpleNamespace(sleep=lambda seconds: None))
	monkeypatch.setattr(app, "GetSystemMetrics", lambda index: (1920, 1080)[index])
	monkeypatch.setattr(app, "GetCursorPos", get_cursor_pos)
	monkeypatch.setattr(app, "check_version", lambda: "Pywinauto recorder 1.2.3")
	return overlays


def _display_splash_screen(monkeypatch, cursor_positions):
	"""
	Displays the splash screen on a 1920x1080 screen, with fake overlays and the given positions of the mouse cursor.

	:return: The foreground and the background overlays
	"""
	positions = iter(cursor_positions)
	overlays = _patch_splash_screen(monkeypatch, lambda: next(positions))
	app.display_splash_screen()
	return overlays


def _displayed_text_lines(frame):
	"""Returns the 24 lines of text of a frame of the splash screen: they are drawn before the icons."""
	return [item["text"] for item in frame[:24]]


IN_SPLASH_SCREEN = (960, 540)
OUT_OF_SPLASH_SCREEN = (100, 100)


def test_splash_screen_closed_when_the_mouse_cursor_moves_out_of_it(monkeypatch):
	"""Tests that the splash screen, displayed under the mouse cursor, is closed when the mouse cursor moves out of it."""
	foreground, background = _display_splash_screen(
		monkeypatch, [IN_SPLASH_SCREEN, IN_SPLASH_SCREEN, IN_SPLASH_SCREEN, OUT_OF_SPLASH_SCREEN])
	frames = [_displayed_text_lines(frame) for frame in foreground.frames]
	assert len(frames) == 3
	assert all(text_lines[6] == "Pywinauto recorder 1.2.3" for text_lines in frames)
	assert [text_lines[23] for text_lines in frames] == [
		'', 'To continue: move the mouse cursor out of this window', '']  # the message blinks
	assert foreground.closed and background.closed


def test_splash_screen_closed_when_the_mouse_cursor_moves_over_it(monkeypatch):
	"""Tests that the splash screen, displayed away from the mouse cursor, is closed when the mouse cursor moves over it."""
	foreground, background = _display_splash_screen(
		monkeypatch, [OUT_OF_SPLASH_SCREEN, OUT_OF_SPLASH_SCREEN, IN_SPLASH_SCREEN])
	frames = [_displayed_text_lines(frame) for frame in foreground.frames]
	assert [text_lines[23] for text_lines in frames] == ['', 'To continue: move the mouse cursor over this window']
	assert foreground.closed and background.closed


def test_splash_screen_draws_the_columns_without_shape(monkeypatch):
	"""
	Tests that the columns of the splash screen are drawn after its lines, as texts without shape: the rectangle of a
	shape is filled with the transparent color, and would erase the text of the other column.
	"""
	foreground, background = _display_splash_screen(
		monkeypatch, [IN_SPLASH_SCREEN, IN_SPLASH_SCREEN, OUT_OF_SPLASH_SCREEN])
	columns = [item for item in foreground.frames[0][24:] if "text" in item]
	assert [item["text"] for item in columns[:4]] == [
		"Record / Stop", "Smart mode On / Off", "CTRL+ALT+R", "CTRL+ALT+S"]
	assert all("geometry" not in item for item in columns)
	assert ["DT_LEFT" in item["text_format"] for item in columns[:2]] == [True, False]


def test_splash_screen_closed_after_an_error(monkeypatch):
	"""
	Tests that the overlays of the splash screen are closed, even after an error.

	Before, they were only cleared: two more overlays stayed open at each display of the splash screen ("About").
	"""
	def get_cursor_pos():
		raise RuntimeError("GetCursorPos failed")
	overlays = _patch_splash_screen(monkeypatch, get_cursor_pos)
	with pytest.raises(RuntimeError):
		app.display_splash_screen()
	assert len(overlays) == 2 and all(overlay.closed for overlay in overlays)


def test_splash_screen_is_centered(monkeypatch):
	monkeypatch.setattr(app, "GetSystemMetrics", lambda index: (1920, 1080)[index])
	assert app._splash_rectangle() == (640, 270, 1280, 810)


@pytest.mark.parametrize("argv, events", [
	([], ["recorder", "splash screen", "tray icon"]),
	(["--no_splash_screen"], ["recorder", "tray icon"]),
])
def test_run_interactive(monkeypatch, argv, events):
	"""
	Tests that the recorder starts with the splash screen, unless --no_splash_screen is given, then runs the tray icon.

	Its double click displays element information, except during a replay of the clipboard, and "Quit" stops the
	recorder. The recorder knows where the tray icon is, so that it does not record the clicks on it.
	"""
	happened = []
	trays = []
	fake_recorder = _FakeRecorderForMenu()
	fake_recorder.quit = lambda: fake_recorder.calls.append("quit")

	class FakeSysTrayIcon:
		def __init__(self, icon, hover_text, menu, on_quit=None, default_action=None):
			self.menu, self.on_quit, self.default_action = menu, on_quit, default_action
			trays.append(self)

		def contains(self, x, y):
			return False

		def run(self):
			happened.append("tray icon")

	monkeypatch.setattr(app, "Recorder", lambda: happened.append("recorder") or fake_recorder)
	monkeypatch.setattr(app, "load_settings", lambda: Settings(menu_click=True))
	monkeypatch.setattr(app, "display_splash_screen", lambda *args: happened.append("splash screen"))
	monkeypatch.setattr(app, "SysTrayIcon", FakeSysTrayIcon)
	assert app.run_interactive(app.parse_arguments(argv)) == app.EXIT_OK
	assert happened == events
	assert (fake_recorder.output_folder, fake_recorder.process_menu_click_mode) == (DEFAULT_OUTPUT_FOLDER, True)
	tray = trays[0]
	assert fake_recorder.is_on_tray_icon == tray.contains
	tray.default_action(tray)
	assert fake_recorder.calls == ["toggle_element_info"]
	monkeypatch.setattr(app.Replay, "is_running", lambda self: True)
	tray.default_action(tray)
	assert fake_recorder.calls == ["toggle_element_info"]
	tray.on_quit(tray)
	assert fake_recorder.calls == ["toggle_element_info", "quit"]


@pytest.mark.parametrize("alive", [False, True])
def test_element_info_tooltip_does_not_block_the_quit(alive):
	"""
	Tests that deleting the tooltip stops its process, or terminates it if it does not stop.

	The end of the process is waited for at most TOOLTIP_STOP_TIMEOUT seconds. Before, the recorder waited for it
	without a time limit.
	"""
	from pywinauto_recorder import element_observer
	calls = []

	class FakeProcess:
		def join(self, timeout=None):
			calls.append(("join", timeout))

		def is_alive(self):
			return alive

		def terminate(self):
			calls.append("terminate")

	quit_event = threading.Event()
	tooltip = object.__new__(element_observer.ElementInfoTooltip)
	tooltip.info_mode_quit = quit_event
	tooltip.process = FakeProcess()
	del tooltip
	assert quit_event.is_set()
	assert calls == [("join", element_observer.TOOLTIP_STOP_TIMEOUT)] + (["terminate"] if alive else [])
	assert element_observer.TOOLTIP_STOP_TIMEOUT == 5


def test_element_info_tooltip_process_stopped_just_after_its_start(monkeypatch):
	"""
	Tests that the process of the tooltip ends when it is stopped before its loop starts.

	quit() of its overlay is not called: quit() of overlay_arrows_and_more never returns if the window of the overlay
	is not created yet.
	"""
	from pywinauto_recorder import element_observer
	overlays = []

	class FakeOverlay:
		def __init__(self, transparency=0.0):
			self.calls = []
			overlays.append(self)

		def clear_all(self):
			self.calls.append("clear_all")

		def refresh(self):
			self.calls.append("refresh")

		def quit(self):
			raise AssertionError("quit() never returns if the window of the overlay is not created yet")

	monkeypatch.setattr(element_observer.oaam, "Overlay", FakeOverlay)
	monkeypatch.setattr(element_observer, "get_backend", lambda *args: None)
	monkeypatch.setattr(element_observer, "GetSystemMetrics", lambda index: 1920)
	quit_event = threading.Event()
	quit_event.set()
	element_observer.task(threading.Event(), quit_event)
	assert overlays[0].calls == ["clear_all", "refresh"]


################################################################################################
#                   Recorded script and search of the element under the cursor                 #
################################################################################################

class _Rectangle(tuple):
	"""Replaces the rectangle of an element: (left, top, right, bottom)."""

	left = property(lambda self: self[0])
	top = property(lambda self: self[1])
	right = property(lambda self: self[2])
	bottom = property(lambda self: self[3])

	def mid_point(self):
		"""Returns the center of the rectangle."""
		return (self.left + self.right) // 2, (self.top + self.bottom) // 2

	def width(self):
		"""Returns the width of the rectangle."""
		return self.right - self.left

	def height(self):
		"""Returns the height of the rectangle."""
		return self.bottom - self.top


@pytest.mark.parametrize("dx, dy, relative_coordinate_mode, expected", [
	(0.5, -0.25, True, "%(50.00,-25.00)"),
	(0.5, -0.25, False, ""),
	(0.00004, 0.5, True, ""),  # rounded to 0.00
	(0.0, 0.5, True, ""),
])
def test_relative_coordinates(dx, dy, relative_coordinate_mode, expected):
	"""Tests the relative coordinates written after the path of an element in the recorded scripts."""
	assert recorder._relative_coordinates(dx, dy, relative_coordinate_mode) == expected


def test_get_script():
	"""Tests the script written for each type of event, and the UIPath blocks of the window and of the region."""
	events = [
		recorder.ClickEvent("left", 1, "Calculator||Window->Number pad||Group->One||Button", 0.5, -0.25, 1.0),
		recorder.ClickEvent("left", 2, "Calculator||Window->Number pad||Group->Two||Button", 0.0, 0.0, 2.0),
		recorder.ClickEvent("right", 1, "Calculator||Window->Number pad||Group->Three||Button", 0.0, 0.0, 3.0),
		recorder.SendKeysEvent('"123"'),
		recorder.MouseWheelEvent(-2),
		recorder.FindEvent("Calculator||Window->Display||Text", 0.1, 0.2, 4.0),
		recorder.DragAndDropEvent(
			"Untitled - Paint||Window->Canvas||Pane", -0.5, -0.5, "Untitled - Paint||Window->Canvas||Pane", 0.5, 0.5),
		recorder.MenuEvent("Untitled - Paint||Window", "File->Save as")]
	assert recorder._get_script(events, relative_coordinate_mode=True) == (
		"# encoding: " + sys.getdefaultencoding() + "\n\n"
		"from pywinauto_recorder.player import *\n\n\n"
		'with UIPath(u"Calculator||Window"):\n'
		'\twith UIPath(u"Number pad||Group"):\n'
		'\t\tclick(u"One||Button%(50.00,-25.00)")\n'
		'\t\tdouble_click(u"Two||Button")\n'
		'\t\tright_click(u"Three||Button")\n'
		'\t\tsend_keys("123")\n'
		'\t\tmouse_wheel(-2)\n'
		'\twrapper = find(u"Display||Text%(10.00,20.00)")\n\n'
		'with UIPath(u"Untitled - Paint||Window"):\n'
		'\tdrag_and_drop(u"Canvas||Pane%(-50.00,-50.00)", u"Canvas||Pane%(50.00,50.00)")\n'
		'\tmenu_click(u"File->Save as")\n')


def test_get_script_of_two_windows_with_the_same_region():
	"""
	Tests that the UIPath block of the region is written in the one of each window.

	Before, it was not written in the second window when it was the same region as in the first one: the script of the
	clicks in two message boxes could not be replayed.
	"""
	events = [
		recorder.ClickEvent("left", 1, "Error||Window->||Group->OK||Button", 0.0, 0.0, 1.0),
		recorder.ClickEvent("left", 1, "Warning||Window->||Group->OK||Button", 0.0, 0.0, 2.0)]
	assert recorder._get_script(events).endswith(
		'\n\nwith UIPath(u"Error||Window"):\n'
		'\twith UIPath(u"||Group"):\n'
		'\t\tclick(u"OK||Button")\n'
		'\nwith UIPath(u"Warning||Window"):\n'
		'\twith UIPath(u"||Group"):\n'
		'\t\tclick(u"OK||Button")\n')


def test_the_clicks_of_a_script_designate_the_recorded_elements(monkeypatch):
	"""
	Tests the UIPath blocks of all the sequences of three clicks in two windows that have the same regions.

	Each script is run with a function 'click' that only notes the full path of its element.
	"""
	from pywinauto_recorder import player
	clicked = []
	monkeypatch.setattr(player, "click", lambda path: clicked.append(player.UIPath.get_full_path(path)))
	paths = [
		window + region + "->OK||Button"
		for window in ("A||Window", "B||Window") for region in ("", "->||Group", "->||Group->Options||Group")]
	for clicks in itertools.product(paths, repeat=3):
		clicked.clear()
		exec(recorder._get_script([recorder.ClickEvent("left", 1, path, 0.0, 0.0, 1.0) for path in clicks]), {})
		assert tuple(clicked) == clicks


def test_process_events_click():
	"""Tests that the press and the release of a mouse button become a ClickEvent, at the place of the release."""
	rectangle = _Rectangle((0, 0, 102, 42))
	events = [
		recorder.mouse.MoveEvent(10, 10, 0.0), recorder.ElementEvent(None, rectangle, "W||Window->A||Button"),
		recorder.mouse.ButtonEvent("down", "left", 1.0), recorder.mouse.ButtonEvent("up", "left", 1.1)]
	recorder._process_events(events)
	assert events[2:] == [recorder.ClickEvent("left", 1, "W||Window->A||Button", -0.82, -0.55, 1.1)]
	assert len(events) == 3


def test_process_events_double_click():
	"""Tests that a double click becomes a single ClickEvent, with 2 clicks."""
	rectangle = _Rectangle((0, 0, 102, 42))
	events = [
		recorder.mouse.MoveEvent(51, 21, 0.0), recorder.ElementEvent(None, rectangle, "W||Window->A||Button"),
		recorder.mouse.ButtonEvent("down", "left", 1.0), recorder.mouse.ButtonEvent("up", "left", 1.1),
		recorder.mouse.ButtonEvent("double", "left", 1.2), recorder.mouse.ButtonEvent("up", "left", 1.3)]
	recorder._process_events(events)
	assert events[2:] == [recorder.ClickEvent("left", 2, "W||Window->A||Button", 0.0, 0.0, 1.3)]


def test_process_events_drag_and_drop():
	"""Tests that a mouse move while the button is pressed makes a DragAndDropEvent, from an element to another one."""
	events = [
		recorder.mouse.MoveEvent(10, 10, 0.0),
		recorder.ElementEvent(None, _Rectangle((0, 0, 102, 42)), "W||Window->A||Button"),
		recorder.mouse.ButtonEvent("down", "left", 1.0),
		recorder.mouse.MoveEvent(150, 20, 1.2), recorder.mouse.MoveEvent(250, 21, 1.3),
		recorder.ElementEvent(None, _Rectangle((200, 0, 302, 42)), "W||Window->B||Button"),
		recorder.mouse.ButtonEvent("up", "left", 1.4)]
	recorder._process_events(events)
	assert events[2:] == [
		recorder.DragAndDropEvent("W||Window->A||Button", -0.82, -0.55, "W||Window->B||Button", -0.02, 0.0)]


def _move(x, y):
	"""Returns a mouse move event."""
	return recorder.mouse.MoveEvent(x, y, 0.0)


def _button(event_type, time_=1.0, button="left"):
	"""Returns a mouse button event: "down", "double" (a quick press, see the 'mouse' library) or "up"."""
	return recorder.mouse.ButtonEvent(event_type, button, time_)


def _element(path, left, top, right, bottom):
	"""Returns the event of an element found under the mouse cursor by the loop of the recorder."""
	return recorder.ElementEvent(None, _Rectangle((left, top, right, bottom)), path)


_A = _element("W||Window->A||Button", 0, 0, 102, 42)
_B = _element("W||Window->B||Button", 200, 0, 302, 42)
_X = _element("W||Window->X||Button", 250, 250, 350, 350)


def _clicks(events):
	"""Returns the click and drag and drop events, after the processing of the recorded events."""
	recorder._process_events(events)
	return [e for e in events if isinstance(e, (recorder.ClickEvent, recorder.DragAndDropEvent))]


@pytest.fixture
def default_mouse_thresholds(monkeypatch):
	"""Uses the default mouse thresholds of Windows, so that the tests do not depend on the settings of Windows."""
	monkeypatch.setattr(recorder, "_mouse_thresholds", lambda: recorder.DEFAULT_MOUSE_THRESHOLDS)


@pytest.mark.parametrize("x, y", [(13, 8), (14, 6), (6, 14)])
def test_process_events_click_when_the_mouse_moves_a_little(default_mouse_thresholds, x, y):
	"""
	Tests that a press and a release are a click, at the position of the press, when the mouse moves less than the drag
	threshold of Windows (4 pixels). Before, the smallest move made a drag and drop (issue #75).
	"""
	events = [_move(10, 10), _A, _button("down"), _move(x, y), _button("up", 1.1)]
	assert _clicks(events) == [recorder.ClickEvent("left", 1, "W||Window->A||Button", -0.82, -0.55, 1.1)]


@pytest.mark.parametrize("x, y, dx2, dy2", [(15, 10, -0.72, -0.55), (10, 15, -0.82, -0.3)])
def test_process_events_drag_and_drop_beyond_the_drag_threshold(default_mouse_thresholds, x, y, dx2, dy2):
	"""Tests that a move farther than the drag threshold makes a drag and drop, here from an element to itself."""
	events = [_move(10, 10), _A, _button("down"), _move(x, y), _button("up")]
	assert _clicks(events) == [
		recorder.DragAndDropEvent("W||Window->A||Button", -0.82, -0.55, "W||Window->A||Button", dx2, dy2)]


def test_mouse_thresholds_of_windows(monkeypatch):
	"""Tests that the mouse thresholds are the ones of Windows, or the default ones when Windows does not give them."""
	metrics = {
		recorder.win32con.SM_CXDRAG: 10, recorder.win32con.SM_CYDRAG: 12,
		recorder.win32con.SM_CXDOUBLECLK: 8, recorder.win32con.SM_CYDOUBLECLK: 6}
	monkeypatch.setattr(recorder.win32api, "GetSystemMetrics", lambda index: metrics[index])
	assert recorder._mouse_thresholds() == recorder.MouseThresholds(drag=(10, 12), double_click=(4, 3))
	monkeypatch.setattr(recorder.win32api, "GetSystemMetrics", lambda index: 0)
	assert recorder._mouse_thresholds() == recorder.DEFAULT_MOUSE_THRESHOLDS == ((4, 4), (2, 2))


@pytest.mark.parametrize("events", [
	[_move(300, 300), _X, _move(10, 10), _button("down"), _A, _button("up", 1.1)],
	[_move(300, 300), _X, _move(10, 10), _button("down"), _button("up", 1.1), _A],
	[_move(300, 300), _X, _move(10, 10), _button("down"), _button("up", 1.1), _move(12, 11), _A],
], ids=["found during the press", "found after the release", "found after a small move"])
def test_process_events_click_on_the_element_found_after_the_press(default_mouse_thresholds, events):
	"""
	Tests a click just after a quick move: the recorder finds the element under the mouse cursor after the press.

	The recorder needs at least 0.1 s to find the element under the mouse cursor. Before, the click was recorded on the
	previous element, here X, even if it does not contain the position of the click.
	"""
	assert _clicks(events) == [recorder.ClickEvent("left", 1, "W||Window->A||Button", -0.82, -0.55, 1.1)]


def test_process_events_click_on_an_element_inside_the_element_found_before(default_mouse_thresholds):
	"""
	Tests a click on a button just after a quick move over the pane that contains it.

	The element found before the press contains the position of the click, but it is the pane: the button, found after
	the press at this position, is inside it. Before, the click was recorded on the pane, like click(u"||Custom") in the
	Calculator of the issue #75.
	"""
	events = [
		_move(300, 200), _element("W||Window->||Custom", 0, 0, 500, 400), _move(10, 10), _button("down"),
		_button("up", 1.1), _element("W||Window->||Custom->A||Button", 0, 0, 102, 42)]
	assert _clicks(events) == [recorder.ClickEvent("left", 1, "W||Window->||Custom->A||Button", -0.82, -0.55, 1.1)]


def test_process_events_click_ignores_a_new_element_after_the_click(default_mouse_thresholds):
	"""
	Tests that an element found after the click at the same position is ignored when it is not inside the clicked
	element: the click may have opened it.
	"""
	events = [_move(10, 10), _A, _button("down"), _button("up", 1.1), _element("Dialog||Window->OK||Button", 0, 0, 90, 30)]
	assert _clicks(events) == [recorder.ClickEvent("left", 1, "W||Window->A||Button", -0.82, -0.55, 1.1)]


def test_process_events_click_on_a_previous_element_that_contains_the_press(default_mouse_thresholds):
	"""
	Tests a click when the last element found before the press does not contain its position: the mouse cursor crossed
	a small button of a list item, then went back on the text of the list item. The click is on the list item.
	"""
	events = [
		_move(50, 20), _element("W||Window->L||List->Calculator||ListItem", 0, 0, 200, 40),
		_move(190, 20), _element("W||Window->L||List->Calculator||ListItem->Delete||Button", 180, 5, 198, 35),
		_move(60, 20), _button("down"), _button("up", 1.1)]
	click, = _clicks(events)
	assert click.path == "W||Window->L||List->Calculator||ListItem"
	assert (click.dx, click.dy) == (pytest.approx(-40 / 99), 0.0)


def test_process_events_click_when_no_element_contains_the_press(default_mouse_thresholds):
	"""
	Tests that the click is on the last element found before the press, as before, when no element found around the
	press contains its position: with the relative coordinates, the replay clicks at the same position.

	The element found after the mouse moved away from the click is not used.
	"""
	events = [
		_move(300, 300), _X, _move(10, 10), _button("down"), _button("up", 1.1), _move(100, 100),
		_element("W||Window->Y||Pane", 0, 0, 500, 500)]
	click, = _clicks(events)
	assert click.path == "W||Window->X||Button"
	assert (click.dx, click.dy) == (pytest.approx(-290 / 49), pytest.approx(-290 / 49))


def test_process_events_two_quick_clicks_on_two_elements(default_mouse_thresholds):
	"""
	Tests that 2 quick clicks on 2 elements are 2 clicks.

	The 'mouse' library gives a press soon after a release as a double click ('double'), even on another element.
	Before, the 2 clicks were recorded as a drag and drop from the first element to the second one.
	"""
	events = [
		_move(10, 10), _A, _button("down", 1.0), _button("up", 1.1), _move(250, 20), _B, _button("double", 1.3),
		_button("up", 1.4)]
	assert _clicks(events) == [
		recorder.ClickEvent("left", 1, "W||Window->A||Button", -0.82, -0.55, 1.1),
		recorder.ClickEvent("left", 1, "W||Window->B||Button", -0.02, -0.05, 1.4)]


def test_process_events_double_click_after_a_small_move(default_mouse_thresholds):
	"""Tests that 2 quick clicks are a double click when the mouse moves less than the double click distance."""
	events = [
		_move(51, 21), _A, _button("down", 1.0), _button("up", 1.1), _move(53, 23), _button("double", 1.2),
		_button("up", 1.3)]
	assert _clicks(events) == [recorder.ClickEvent("left", 2, "W||Window->A||Button", 0.0, 0.0, 1.3)]


@pytest.mark.parametrize("first_click", [
	[_button("down", 1.0, "right"), _button("up", 1.1, "right")],
	[_button("down", 1.0), _move(80, 30), _button("up", 1.1), _move(51, 21)],
], ids=["with another button", "after a drag and drop"])
def test_process_events_quick_press_that_is_not_a_double_click(default_mouse_thresholds, first_click):
	"""Tests that a quick press is a click when the previous click is with another button, or a drag and drop."""
	events = [_move(51, 21), _A] + first_click + [_button("double", 1.2), _button("up", 1.3)]
	assert _clicks(events)[-1] == recorder.ClickEvent("left", 1, "W||Window->A||Button", 0.0, 0.0, 1.3)


def test_process_events_drag_and_drop_positions(default_mouse_thresholds):
	"""
	Tests a drag and drop that starts on an element found during the press, and its position at the release.

	Before, the drag and drop started on the previous element, X, and the position of the drop was the one where the
	last element was found, (200, 10), instead of the position of the release.
	"""
	events = [
		_move(300, 300), _X, _move(10, 10), _button("down"), _A, _move(200, 10),
		_element("W||Window->B||Pane", 150, 0, 302, 42), _move(250, 21), _button("up")]
	assert _clicks(events) == [
		recorder.DragAndDropEvent("W||Window->A||Button", -0.82, -0.55, "W||Window->B||Pane", 0.32, 0.0)]


def test_process_events_drop_ignores_the_elements_found_after_the_release(default_mouse_thresholds):
	"""Tests that the destination is not an element found after the drop: it may be the dragged element."""
	events = [
		_move(10, 10), _element("Desktop||Pane->D||List->A||ListItem", 0, 0, 102, 42), _button("down"), _move(250, 21),
		_element("Desktop||Pane->D||List", 0, 0, 500, 400), _button("up"),
		_element("Desktop||Pane->D||List->A||ListItem", 200, 0, 302, 42)]
	drag_and_drop, = _clicks(events)
	assert (drag_and_drop.path, drag_and_drop.path2) == ("Desktop||Pane->D||List->A||ListItem", "Desktop||Pane->D||List")


@pytest.mark.parametrize("events, nb_clicks", [
	([_move(10, 10), _A, _button("up")], 0),
	([_move(10, 10), _A, _button("down"), _button("up"), _button("up")], 1),
])
def test_process_events_ignores_a_release_without_press(default_mouse_thresholds, events, nb_clicks):
	"""
	Tests that a release without press is ignored: the button was pressed before the recording, or on the tray icon.

	Before, the processing of the recording raised an exception, or the release was merged with the previous click.
	"""
	assert len(_clicks(events)) == nb_clicks
	assert not [e for e in events if isinstance(e, recorder.mouse.ButtonEvent)]


def test_process_events_click_without_element(default_mouse_thresholds, capsys):
	"""
	Tests that a click is ignored, with a message, when no element was found under the mouse cursor.

	Before, the processing of the recording raised an exception, and the recording was lost.
	"""
	events = [_move(10, 10), _button("down"), _button("up"), _move(300, 300), _X, _button("down"), _button("up", 1.1)]
	assert _clicks(events) == [recorder.ClickEvent("left", 1, "W||Window->X||Button", 0.0, 0.0, 1.1)]
	assert capsys.readouterr().out == "A mouse click is not recorded: no element was found under the mouse cursor.\n"


@pytest.mark.parametrize("button", ["left", "middle", "right"])
@pytest.mark.parametrize("presses", [["down"], ["down", "double"], ["down", "double", "double"]])
def test_the_script_clicks_with_the_recorded_mouse_button(default_mouse_thresholds, monkeypatch, button, presses):
	"""
	Tests the replay of a click, of a double click and of a triple click with each mouse button.

	Before, the Recorder wrote functions that the Player did not have, like 'middle_click' and 'double_right_click'.
	"""
	from pywinauto_recorder import player
	events = [_move(10, 10), _A]
	for i, press in enumerate(presses):
		events += [_button(press, 1.0 + i / 5, button), _button("up", 1.1 + i / 5, button)]
	recorder._process_events(events)
	clicks = []
	monkeypatch.setattr(player, "move", lambda *args, **kwargs: None)
	monkeypatch.setattr(player, "wait_is_ready_try1", lambda *args, **kwargs: None)
	monkeypatch.setattr(player, "_win32api_mouse_click", lambda *args: clicks.append(args))
	exec(recorder._get_script(events), {})
	assert clicks == [(player.ButtonLocation[button], len(presses))]


@pytest.mark.parametrize("button", ["left", "middle", "right"])
def test_the_script_drags_with_the_recorded_mouse_button(default_mouse_thresholds, monkeypatch, button):
	"""Tests the replay of a drag and drop with each mouse button: before, the script always used the left one."""
	from pywinauto_recorder import player
	events = [_move(10, 10), _A, _button("down", 1.0, button), _move(250, 21), _B, _button("up", 1.4, button)]
	recorder._process_events(events)
	button_events = []
	monkeypatch.setattr(player, "move", lambda *args, **kwargs: None)
	monkeypatch.setattr(player, "win32api_GetCursorPos", lambda: (0, 0))
	monkeypatch.setattr(player, "_DRAG_AND_DROP_PAUSE", 0)
	monkeypatch.setattr(player, "_wait_before_the_drop", lambda *args: None)
	monkeypatch.setattr(player, "win32api_mouse_event", lambda event, x, y: button_events.append(event))
	exec(recorder._get_script(events), {})
	name = "MOUSEEVENTF_" + button.upper()
	assert button_events == [getattr(player, name + "DOWN"), getattr(player, name + "UP")]


def test_a_click_of_another_mouse_button_is_not_recorded(default_mouse_thresholds, capsys):
	"""
	Tests that a click of the button "back" of a mouse is ignored, with a message: the Player cannot press this button.

	Before, the script called the function 'x_click', which does not exist.
	"""
	events = [
		_move(10, 10), _A, _button("down", 1.0, "x"), _button("up", 1.1, "x"), _button("down", 2.0), _button("up", 2.1)]
	assert _clicks(events) == [recorder.ClickEvent("left", 1, "W||Window->A||Button", -0.82, -0.55, 2.1)]
	assert capsys.readouterr().out == "A mouse click is not recorded: the player cannot press the mouse button 'x'.\n"


_MODIFIER_SCAN_CODES = {"shift": 42, "ctrl": 29, "alt": 56, "alt gr": 541, "windows": 91}
"""The scan codes of the modifier keys in the keyboard events of Windows (541: the left ctrl sent with alt gr)."""


def _key(event_type, name, scan_code=0, is_keypad=False):
	"""Returns a keyboard event, like the 'keyboard' library gives it on Windows."""
	return recorder.keyboard.KeyboardEvent(event_type, scan_code, name=name, time=0.0, is_keypad=is_keypad)


def _press(name, scan_code=0, is_keypad=False):
	"""Returns the press and the release of a key."""
	return [_key("down", name, scan_code, is_keypad), _key("up", name, scan_code, is_keypad)]


def _typed(text):
	"""Returns the presses and the releases of the keys that type a text."""
	return [event for character in text for event in _press("space" if character == " " else character)]


def _held(modifier, events, name=None):
	"""Returns events while a modifier key is held. name: the name given by Windows in its language, like "maj"."""
	return [_key("down", name or modifier, _MODIFIER_SCAN_CODES[modifier])] + events + [
		_key("up", name or modifier, _MODIFIER_SCAN_CODES[modifier])]


_KEYBOARD_CASES = [
	pytest.param(_typed("2"), ['"2"'], id="key alone (issue #60)"),
	pytest.param(_typed("hello"), ['"hello"'], id="text without ENTER"),
	pytest.param(_held("shift", _typed("H")) + _typed("ello"), ['"Hello"'], id="shift"),
	pytest.param(_held("shift", _typed("H"), name="maj") + _typed("i"), ['"Hi"'], id="shift in French"),
	pytest.param(
		_typed("hello") + _press("tab", 15) + _typed("world") + _press("enter", 28), ['"hello{TAB}world{ENTER}"'],
		id="tab and enter"),
	pytest.param(_held("ctrl", _typed("s")), ['"{VK_CONTROL down}s{VK_CONTROL up}"'], id="ctrl+s"),
	pytest.param(_held("alt", _press("f4", 62)), ['"{VK_MENU down}{F4}{VK_MENU up}"'], id="alt+f4"),
	pytest.param(_held("shift", _press("tab", 15)), ['"{VK_SHIFT down}{TAB}{VK_SHIFT up}"'], id="shift+tab"),
	pytest.param(
		_held("ctrl", _held("shift", _press("esc", 1))),
		['"{VK_CONTROL down}{VK_SHIFT down}{ESC}{VK_SHIFT up}{VK_CONTROL up}"'], id="ctrl+shift+esc"),
	pytest.param(_typed("50%") + _press("enter", 28), ['"50{%}{ENTER}"'], id="percent"),
	pytest.param(
		_typed('{a}^b~c(d)e+f"g\\h'), ['"{{}a{}}{^}b{~}c(d)e+f\\"g\\\\h"'], id="special characters"),
	pytest.param(
		_press("suppr", 83) + _press("haut", 72) + _press("fin", 79) + _press("pg. suiv.", 81),
		['"{DELETE}{UP}{END}{PGDN}"'], id="keys named in French"),
	pytest.param(
		_typed("a") + _held("alt gr", _typed("@"), name="ctrl") + _typed("b.fr"), ['"a@b.fr"'], id="alt gr"),
	pytest.param(
		_typed("ab") + _held("ctrl", _typed("a")) + _held("shift", _typed("C")) + _typed("d"),
		['"ab{VK_CONTROL down}a{VK_CONTROL up}"', '"Cd"'], id="text after a shortcut"),
	pytest.param(_press("alt", 56) + _typed("f"), ['"{VK_MENU}f"'], id="alt alone"),
	pytest.param(_press("windows gauche", 91), ['"{LWIN}"'], id="windows alone"),
	pytest.param(
		_held("windows", _typed("e"), name="left windows"), ['"{VK_LWIN down}e{VK_LWIN up}"'], id="windows+e"),
	pytest.param(_press("ctrl", 29) + _press("shift", 42) + _typed("x"), ['"x"'], id="ctrl and shift alone"),
	pytest.param(
		_typed("a") + [_key("down", "ctrl", 29), _key("down", "alt", 56), _key("down", "s", 31), _key("up", "ctrl", 29),
		_key("up", "alt", 56)] + _typed("b"), ['"ab"'], id="shortcut of the recorder"),
	pytest.param(_typed("helo") + _press("backspace", 14) + _typed("lo"), ['"hello"'], id="backspace"),
	pytest.param(_press("backspace", 14) + _typed("ok"), ['"{BACKSPACE}ok"'], id="backspace of a previous text"),
	pytest.param(_press("caps lock", 58) + _typed("AB") + _press("verr.maj", 58), ['"AB"'], id="caps lock"),
	pytest.param(
		_press("1", 79, True) + _press("decimal", 83, True) + _press("end", 79, True), ['"1{VK_DECIMAL}{END}"'],
		id="numeric keypad"),
	pytest.param(
		_typed("a b") + _held("ctrl", _typed(" ")), ['"a b{VK_CONTROL down}{SPACE}{VK_CONTROL up}"'], id="space"),
	pytest.param(_typed("a") + _press("volume up", 48) + _typed("b"), ['"ab"'], id="unknown key"),
]
"""Keyboard events, and the strings of send_keys written in the script."""


@pytest.mark.parametrize("events, expected", _KEYBOARD_CASES)
def test_process_events_keyboard(events, expected):
	"""
	Tests the strings of send_keys written for keyboard events.

	Before, a text was lost when it was not followed by ENTER, like the keys that type no character, and the keys that
	type no character were written with names that send_keys does not know, like {f4} (issue #60).
	"""
	events = list(events)
	recorder._process_events(events, shortcut_keys=_SHORTCUT_KEYS)
	assert events == [recorder.SendKeysEvent(line) for line in expected]


def test_process_events_key_between_clicks(default_mouse_thresholds):
	"""Tests that a key pressed between 2 clicks is written, like a digit typed in the Calculator (issue #60)."""
	events = [_move(10, 10), _A, _button("down"), _button("up", 1.1)] + _typed("2") + [
		_move(210, 10), _B, _button("down", 2.0), _button("up", 2.1)]
	recorder._process_events(events)
	assert [e for e in events if isinstance(e, (recorder.ClickEvent, recorder.SendKeysEvent))] == [
		recorder.ClickEvent("left", 1, "W||Window->A||Button", -0.82, -0.55, 1.1),
		recorder.SendKeysEvent('"2"'),
		recorder.ClickEvent("left", 1, "W||Window->B||Button", -0.82, -0.55, 2.1)]


def test_process_events_ctrl_click(default_mouse_thresholds):
	"""
	Tests that CTRL stays pressed during a click, and that a shortcut typed after the click presses CTRL again.

	send_keys sends a character as a virtual key only after the press or the release of a key in the same string.
	"""
	events = [_key("down", "ctrl", 29), _move(10, 10), _A, _button("down"), _button("up", 1.1)] + _typed("c") + [
		_key("up", "ctrl", 29)]
	recorder._process_events(events)
	assert [e for e in events if isinstance(e, (recorder.ClickEvent, recorder.SendKeysEvent))] == [
		recorder.SendKeysEvent('"{VK_CONTROL down}"'),
		recorder.ClickEvent("left", 1, "W||Window->A||Button", -0.82, -0.55, 1.1),
		recorder.SendKeysEvent('"{VK_CONTROL down}c{VK_CONTROL up}"')]


def test_process_events_releases_the_modifier_keys_at_the_end(default_mouse_thresholds):
	"""Tests that a modifier key still pressed at the end of the recording is released at the end of the script."""
	events = [_key("down", "ctrl", 29), _move(10, 10), _A, _button("down"), _button("up", 1.1)]
	recorder._process_events(events)
	assert [e for e in events if isinstance(e, (recorder.ClickEvent, recorder.SendKeysEvent))] == [
		recorder.SendKeysEvent('"{VK_CONTROL down}"'),
		recorder.ClickEvent("left", 1, "W||Window->A||Button", -0.82, -0.55, 1.1),
		recorder.SendKeysEvent('"{VK_CONTROL up}"')]


def test_process_events_keyboard_with_mouse_moves():
	"""Tests that the mouse moves between keyboard events do not cut the text in several strings of send_keys."""
	events = _typed("ab") + [_move(10, 10), _A] + _typed("c")
	recorder._process_events(events)
	assert events == [recorder.SendKeysEvent('"abc"'), _move(10, 10), _A]


@pytest.mark.skipif(sys.platform != "win32", reason="pywinauto needs Windows")
def test_send_keys_strings_are_parsed_by_pywinauto(monkeypatch):
	"""Tests that pywinauto parses the strings of send_keys written by the recorder, escaped by player.send_keys."""
	import ast
	import pywinauto.keyboard
	from pywinauto_recorder import player
	sent = []
	monkeypatch.setattr(pywinauto.keyboard, "send_keys", lambda keys, **kwargs: sent.append(keys))
	for case in _KEYBOARD_CASES:
		for line in case.values[1]:
			player.send_keys(ast.literal_eval(line))
	assert len(sent) == sum(len(case.values[1]) for case in _KEYBOARD_CASES)
	for keys in sent:
		assert pywinauto.keyboard.parse_keys(keys, with_spaces=True, with_tabs=True, with_newlines=True)


def test_compute_dx_dy_in_a_thin_rectangle():
	"""Tests that a relative coordinate is 0 in a rectangle that is too thin. Before, it was a division by zero."""
	assert recorder._compute_dx_dy(7, 1, _Rectangle((0, 0, 10, 2))) == (0.5, 0.0)
	assert recorder._compute_dx_dy(0, 7, _Rectangle((0, 0, 1, 10))) == (0.0, 0.5)


@pytest.mark.parametrize("path, common_path, relative_coordinate_mode, expected", [
	("A||Window->P||Pane->X||Button", "A||Window->P||Pane", True, "X||Button%(50.00,-25.00)"),
	("A||Window->P||Pane", "A||Window->P||Pane", False, ""),
	("A||Window->X||Button", "", False, "A||Window->X||Button"),
	("B||Window->Z||Button", "A||Window->P||Pane", True, "B||Window->Z||Button%(50.00,-25.00)~Absolute_UIPath"),
	("B||Window->Z||Button", "A||Window->P||Pane", False, "B||Window->Z||Button~Absolute_UIPath"),
	("A||Window->Q||Pane->Y||Button", "A||Window->P||Pane", False, "A||Window->Q||Pane->Y||Button~Absolute_UIPath"),
	("A||Window->P||Pane2->Y||Button", "A||Window->P||Pane", False, "A||Window->P||Pane2->Y||Button~Absolute_UIPath"),
	('B "1"||Window->Z||Button', "A||Window", False, 'B \\"1\\"||Window->Z||Button~Absolute_UIPath'),
])
def test_get_element_argument(path, common_path, relative_coordinate_mode, expected):
	"""
	Tests the path of an element written in a script: relative to the UIPath blocks, or else absolute.

	Before, the beginning of a path that is not under the path of the UIPath blocks was cut wrongly: the destination of
	a drag and drop in another window was "|Pane->||Pane->Type here to search||Button" in the issue #75.
	"""
	assert recorder._get_element_argument(path, 0.5, -0.25, common_path, relative_coordinate_mode) == expected


def test_get_script_of_a_drag_and_drop_to_another_window():
	"""Tests that the destination of a drag and drop in another window is written as an absolute path."""
	events = [
		recorder.DragAndDropEvent("A||Window->P||Pane->X||Button", 0.0, 0.0, "B||Window->Z||Button", 0.0, 0.0),
		recorder.ClickEvent("left", 1, "A||Window->P||Pane->Y||Button", 0.0, 0.0, 2.0)]
	assert recorder._get_script(events) == (
		"# encoding: " + sys.getdefaultencoding() + "\n\n"
		"from pywinauto_recorder.player import *\n\n\n"
		'with UIPath(u"A||Window"):\n'
		'\twith UIPath(u"P||Pane"):\n'
		'\t\tdrag_and_drop(u"X||Button", u"B||Window->Z||Button~Absolute_UIPath")\n'
		'\t\tclick(u"Y||Button")\n')


_ROW = "W||Window->T||Table->Row||Custom"
_CELL_WITH_REFERENCE = _ROW + "->Cell||Edit#[" + _ROW + "->Name||Text,2]"


@pytest.mark.parametrize("common_path, expected", [
	("W||Window->T||Table", "Row||Custom->Cell||Edit#[Row||Custom->Name||Text,2]"),
	(_ROW, "Cell||Edit#[Name||Text,2]"),  # before: "->Cell||Edit#[Name||Text,2]"
	("W||Window->H||Pane", "W||Window->T||Table->Row||Custom->Cell||Edit#["
		"W||Window->T||Table->Row||Custom->Name||Text~Absolute_UIPath,2]~Absolute_UIPath"),
])
def test_get_element_argument_with_a_reference_element(common_path, expected):
	"""
	Tests the path of an element found with a reference element (Smart mode): the path of the reference element is
	relative, or absolute, like the path of the element.
	"""
	assert recorder._get_element_argument(_CELL_WITH_REFERENCE, 0.0, 0.0, common_path, False) == expected


def test_get_element_argument_with_a_reference_element_in_another_branch():
	"""Tests that the path is absolute when the reference element is not under the path of the UIPath blocks."""
	path = "W||Window->T||Table->Cell||Edit#[W||Window->H||Pane->Name||Text,2]"
	assert recorder._get_element_argument(path, 0.0, 0.0, "W||Window->T||Table", False) == (
		"W||Window->T||Table->Cell||Edit#[W||Window->H||Pane->Name||Text~Absolute_UIPath,2]~Absolute_UIPath")


def _strategies(monkeypatch, smart_modes, unique_wrapper_path=None):
	"""Returns the strategies of a search of the same element, with the Smart mode given for each loop."""
	monkeypatch.setattr(recorder, "find_elements", lambda path, window_handle=None: ["element 1", "element 2"])
	search = recorder._ElementSearch()
	strategies = []
	for smart_mode in smart_modes:
		strategies.append(search.next_strategy("W||Window->B||Button", smart_mode).name)
		search.unique_wrapper_path = unique_wrapper_path
	return strategies


def test_element_search_strategies(monkeypatch):
	"""Tests the strategies tried while the mouse cursor stays on the same element and no unique path is found."""
	assert _strategies(monkeypatch, [False] * 4) == ["unique_path", "array_2d", "array_2d", "array_2d"]
	assert _strategies(monkeypatch, [True] * 4) == ["unique_path", "array_2d", "array_1d", "array_1d"]


def test_element_search_when_the_smart_mode_is_switched_off(monkeypatch):
	"""Tests that the search goes back to array_2d. Before, the loop of the recorder raised an IndexError."""
	assert _strategies(monkeypatch, [True, True, True, False, False]) == [
		"unique_path", "array_2d", "array_1d", "array_2d", "array_2d"]


def test_element_search_keeps_a_unique_path(monkeypatch):
	"""Tests that the strategy does not change when a unique path is found."""
	assert _strategies(monkeypatch, [True] * 3, unique_wrapper_path="W||Window->B||Button") == ["unique_path"] * 3


def test_element_search_starts_again_on_another_element(monkeypatch):
	"""Tests that the search starts again with the first strategy, and searches the elements, on another element."""
	searched_paths = []
	monkeypatch.setattr(
		recorder, "find_elements", lambda path, window_handle=None: searched_paths.append(path) or ["a", "b"])
	search = recorder._ElementSearch()
	assert search.next_strategy("W||Window->A||Button", False) == recorder.Strategy.unique_path
	assert search.next_strategy("W||Window->A||Button", False) == recorder.Strategy.array_2d
	assert search.next_strategy("W||Window->B||Button", False) == recorder.Strategy.unique_path
	assert searched_paths == ["W||Window->A||Button", "W||Window->B||Button"]
	assert search.elements == ["a", "b"]


def test_element_search_in_the_window_under_the_mouse_cursor(monkeypatch):
	"""
	Tests that the elements are searched in the window under the mouse cursor, and searched again in another window
	that has the same title.
	"""
	searches = []
	monkeypatch.setattr(
		recorder, "find_elements", lambda path, window_handle=None: searches.append((path, window_handle)) or ["a", "b"])
	search = recorder._ElementSearch()
	assert search.next_strategy("N||Window->B||Button", False, 1) == recorder.Strategy.unique_path
	assert search.next_strategy("N||Window->B||Button", False, 1) == recorder.Strategy.array_2d
	assert search.next_strategy("N||Window->B||Button", False, 2) == recorder.Strategy.unique_path
	assert searches == [("N||Window->B||Button", 1), ("N||Window->B||Button", 2)]


def test_element_search_starts_again_when_the_window_filtering_changes(monkeypatch):
	"""
	Tests that the elements under the mouse cursor are searched again when the window filtering changes: the windows
	taken into account are not the same.
	"""
	searches = []
	monkeypatch.setattr(
		recorder, "find_elements", lambda path, window_handle=None: searches.append((path, window_handle)) or ["a"])
	search = recorder._ElementSearch()
	assert search.next_strategy("N||Window->B||Button", False, 1, 0) == recorder.Strategy.unique_path
	assert search.next_strategy("N||Window->B||Button", False, 1, 0) == recorder.Strategy.array_2d
	assert search.next_strategy("N||Window->B||Button", False, 1, 1) == recorder.Strategy.unique_path
	assert searches == [("N||Window->B||Button", 1)] * 2


class _FakeOverlayForTheLoop:
	"""Replaces the overlay of the recorder: it keeps what is drawn."""

	def __init__(self):
		self.shapes = []

	def clear_all(self):
		self.shapes = []

	def add(self, **kwargs):
		self.shapes.append(kwargs)

	def refresh(self):
		pass


def _recorder_for_the_loop(wrapper, mode=recorder.RecorderMode.RECORD):
	"""
	Returns a Recorder whose thread and tooltip are not started, to test its loop.

	:param wrapper: The element under the mouse cursor, given by its backend
	"""
	fake_recorder = object.__new__(recorder.Recorder)
	fake_recorder._mode = mode
	fake_recorder._smart_mode = False
	fake_recorder._copy_count = 0
	fake_recorder._colors = dict(recorder_colors.DEFAULT_COLORS)
	fake_recorder._window_filtering_version = 0
	fake_recorder.main_overlay = _FakeOverlayForTheLoop()
	fake_recorder.backend = types.SimpleNamespace(recorded_from_point=lambda x, y: wrapper, name="uia")
	fake_recorder.event_list = [recorder.mouse.MoveEvent(0, 0, 0.0)]
	fake_recorder.last_element_event = None
	fake_recorder._window_handle = None
	fake_recorder._cursor_position_unavailable = False
	return fake_recorder


class _SizedElement:
	"""An element found by a search: it has a rectangle, and it is visible."""

	def __init__(self, rectangle):
		self._rectangle = _Rectangle(rectangle)

	def rectangle(self):
		return self._rectangle

	def is_visible(self):
		return True


class _VanishedElement:
	"""An element found by a search that does not exist anymore: UI Automation raises UIA_E_ELEMENTNOTAVAILABLE."""

	def rectangle(self):
		raise recorder.COMError(-2147220991, "An event was unable to invoke any of the subscribers", None)

	def is_visible(self):
		return self.rectangle()


class _FakeCachedFindElements:
	"""Replaces the find_elements of the recorder: it gives its results one after the other, and has a cache."""

	def __init__(self, *results):
		self.results = list(results)
		self.calls = []
		self.cache_clears = 0

	def __call__(self, path, window_handle=None):
		self.calls.append((path, window_handle))
		return self.results.pop(0) if len(self.results) > 1 else self.results[0]

	def cache_clear(self):
		self.cache_clears += 1


def test_loop_does_not_restrict_the_searches_of_the_player(monkeypatch):
	"""
	Tests that the loop of the recorder does not set the window where the player searches the elements.

	Before, it set the window under the mouse cursor: a replay from the tray menu, or from the command line, searched
	the elements only in this window, and failed in the other windows.
	"""
	from pywinauto_recorder import core
	monkeypatch.setattr(core, "native_window_handle", None)
	monkeypatch.setattr(recorder.win32api, "GetCursorPos", lambda: (1, 2))
	monkeypatch.setattr(recorder, "get_wrapper_path", lambda wrapper, **options: "")  # no path: the loop ends at once
	monkeypatch.setattr(recorder.time, "sleep", lambda seconds: None)
	fake_recorder = _recorder_for_the_loop(types.SimpleNamespace(handle=5, parent=lambda: None))
	fake_recorder._Recorder__loop(recorder._ElementSearch(), 1)
	assert fake_recorder._window_handle == 5
	assert core.get_native_window_handle() is None


def test_loop_ignores_the_windows_of_the_recorder(monkeypatch):
	"""Tests that the loop neither colors nor records the elements of a window of the recorder, like its Settings window."""
	monkeypatch.setattr(recorder.win32api, "GetCursorPos", lambda: (1, 2))
	monkeypatch.setattr(recorder, "_is_window_of_this_process", lambda window: window == 7)
	searched = []
	monkeypatch.setattr(recorder, "get_wrapper_path", lambda wrapper, **options: searched.append(wrapper) or "")
	monkeypatch.setattr(recorder.time, "sleep", lambda seconds: None)
	fake_recorder = _recorder_for_the_loop(types.SimpleNamespace(handle=7, parent=lambda: None))
	fake_recorder._Recorder__loop(recorder._ElementSearch(), 1)
	assert searched == []
	assert fake_recorder.event_list == [recorder.mouse.MoveEvent(0, 0, 0.0)]


def test_loop_searches_again_when_the_elements_are_the_ones_of_a_previous_search(monkeypatch):
	"""
	Tests the loop of the recorder when the elements found are the ones of a previous search, kept by the cache: the
	application changed, and the element under the mouse cursor is not among them.

	The elements are searched again without the cache, and the element is found with the [] operator. Before, the path,
	which matches 2 elements, was recorded as a unique path, and the replay failed (issue #68).
	"""
	under_the_cursor = _Rectangle((60, 0, 110, 20))
	previous_page = [_SizedElement((0, 300, 50, 320)), _SizedElement((60, 300, 110, 320))]
	find_elements = _FakeCachedFindElements(previous_page, [_SizedElement((0, 0, 50, 20)), _SizedElement(under_the_cursor)])
	monkeypatch.setattr(recorder, "find_elements", find_elements)
	monkeypatch.setattr(recorder, "get_wrapper_path", lambda wrapper, **options: "W||Window->B||Button")
	monkeypatch.setattr(recorder, "_is_cursor_in", lambda rectangle: True)
	monkeypatch.setattr(recorder, "_backend_icons", {"uia": 76})
	monkeypatch.setattr(recorder.win32api, "GetCursorPos", lambda: (70, 10))
	wrapper = types.SimpleNamespace(
		handle=5, parent=lambda: None, rectangle=lambda: under_the_cursor,
		element_info=types.SimpleNamespace(control_type="Button"))
	fake_recorder = _recorder_for_the_loop(wrapper)
	search = recorder._ElementSearch()
	fake_recorder._Recorder__loop(search, 1)  # Strategy.unique_path: the elements are searched again, 2 elements
	fake_recorder._Recorder__loop(search, 2)  # Strategy.array_2d
	assert find_elements.cache_clears == 1
	assert fake_recorder.event_list[1:] == [
		recorder.ElementEvent(recorder.Strategy.array_2d, under_the_cursor, "W||Window->B||Button#[0,1]")]


def test_element_search_again_without_the_cache(monkeypatch):
	"""Tests that the elements are searched again without the cache once for each element under the mouse cursor."""
	find_elements = _FakeCachedFindElements(["old 1", "old 2"], ["new"])
	monkeypatch.setattr(recorder, "find_elements", find_elements)
	search = recorder._ElementSearch()
	search.next_strategy("W||Window->B||Button", False, 7)
	search.i_strategy = 1
	assert search.search_again(_Rectangle((0, 0, 50, 20)))
	assert (search.elements, search.i_strategy, find_elements.cache_clears) == (["new"], 0, 1)
	assert find_elements.calls == [("W||Window->B||Button", 7)] * 2
	assert not search.search_again(_Rectangle((0, 0, 50, 20)))  # once for the element under the mouse cursor
	assert search.search_again(_Rectangle((60, 0, 110, 20)))  # another element that has the same path
	search.next_strategy("W||Window->C||Button", False, 7)
	assert search.search_again(_Rectangle((60, 0, 110, 20)))  # an element that has another path
	assert find_elements.cache_clears == 3


_UNDER_THE_CURSOR = (0, 0, 50, 20)
_ELSEWHERE = (0, 30, 50, 50)
_PATH = "W||Window->B||Button"


@pytest.mark.parametrize("rectangles, strategy, expected", [
	([_UNDER_THE_CURSOR], recorder.Strategy.unique_path, (recorder.Strategy.unique_path, _PATH, True)),
	([_ELSEWHERE], recorder.Strategy.unique_path, (recorder.Strategy.unique_path, _PATH, False)),
	([], recorder.Strategy.unique_path, (recorder.Strategy.unique_path, None, False)),
	([_UNDER_THE_CURSOR, (60, 0, 110, 20)], recorder.Strategy.unique_path, (recorder.Strategy.unique_path, None, True)),
	([_ELSEWHERE, (60, 30, 110, 50)], recorder.Strategy.unique_path, (recorder.Strategy.unique_path, None, False)),
	([_UNDER_THE_CURSOR, (60, 0, 110, 20)], recorder.Strategy.array_2d, (recorder.Strategy.array_2d, _PATH + "#[0,0]", True)),
	([_ELSEWHERE, (60, 30, 110, 50)], recorder.Strategy.array_2d, (recorder.Strategy.array_2d, None, False)),
	([(0, 0, 6, 6), (10, 0, 16, 6)], recorder.Strategy.array_2d, (recorder.Strategy.array_2d, None, False)),  # too small
	([], recorder.Strategy.array_2d, (recorder.Strategy.array_2d, None, False)),
])
def test_search_unique_path(monkeypatch, rectangles, strategy, expected):
	"""
	Tests the search of a unique path, and that it tells when the element under the mouse cursor is not among the
	elements found: they may be the ones of a previous search.

	Before, the search with the [] operator gave the path itself when the element under the mouse cursor was not among
	the elements sorted in rows: a path that matches several elements was taken for a unique path (issue #68).
	"""
	monkeypatch.setattr(recorder, "_is_cursor_in", lambda rectangle: True)
	fake_recorder = _recorder_for_the_loop(None)
	elements = [_SizedElement(rectangle) for rectangle in rectangles]
	if rectangles == [(0, 0, 6, 6), (10, 0, 16, 6)]:
		under_the_cursor = _Rectangle((0, 0, 6, 6))
	else:
		under_the_cursor = _Rectangle(_UNDER_THE_CURSOR)
	assert fake_recorder._Recorder__search_unique_path(elements, strategy, _PATH, under_the_cursor) == expected


@pytest.mark.parametrize("strategy", [recorder.Strategy.unique_path, recorder.Strategy.array_2d])
def test_search_unique_path_with_a_vanished_element(monkeypatch, strategy):
	"""Tests that an element found that vanished is reported: the elements found may be the ones of a previous search."""
	monkeypatch.setattr(recorder, "_is_cursor_in", lambda rectangle: True)
	fake_recorder = _recorder_for_the_loop(None)
	elements = [_SizedElement(_UNDER_THE_CURSOR), _VanishedElement()]
	assert fake_recorder._Recorder__search_unique_path(elements, strategy, _PATH, _Rectangle(_UNDER_THE_CURSOR)) == (
		strategy, None, False)


def test_search_unique_path_when_the_mouse_cursor_left_the_element(monkeypatch):
	"""Tests that nothing is searched when the mouse cursor left the element."""
	monkeypatch.setattr(recorder, "_is_cursor_in", lambda rectangle: False)
	fake_recorder = _recorder_for_the_loop(None)
	assert fake_recorder._Recorder__search_unique_path(
		[_VanishedElement()], recorder.Strategy.array_2d, _PATH, _Rectangle(_UNDER_THE_CURSOR)) == (None, None, True)


class _FakeAncestor:
	"""An element whose parent can be asked: each call is a request to the application."""

	calls = 0

	def __init__(self, parent=None):
		self._parent = parent

	def parent(self):
		_FakeAncestor.calls += 1
		return self._parent


@pytest.mark.parametrize("depth", [0, 1, 2, 5])
def test_top_level_window(depth):
	"""
	Tests the top level window of an element: its ancestor whose parent is the desktop.

	The parent of each ancestor is asked once. Before, 4 times, at each loop of the recorder (issue #68).
	"""
	desktop = _FakeAncestor()
	window = element = _FakeAncestor(desktop)
	for _ in range(depth):
		element = _FakeAncestor(element)
	_FakeAncestor.calls = 0
	assert recorder._top_level_window(element) is window
	assert _FakeAncestor.calls == depth + 2
	assert recorder._top_level_window(desktop) is desktop


class _FakeWin32Error(Exception):
	"""Replaces pywintypes.error, raised by the functions of win32api."""


def test_loop_when_the_position_of_the_mouse_cursor_is_not_available(monkeypatch, capsys):
	"""
	Tests the loop while Windows does not give the position of the mouse cursor: locked session, UAC prompt or
	CTRL+ALT+DEL screen. A message is printed once, and the loop waits. Before, an error was printed at each loop
	(issue #68).
	"""
	positions = [_FakeWin32Error(5, "GetCursorPos", "Access is denied."), _FakeWin32Error(5, "GetCursorPos", ""), (1, 2)]

	def get_cursor_pos():
		position = positions.pop(0)
		if isinstance(position, Exception):
			raise position
		return position

	monkeypatch.setattr(recorder, "win32api", types.SimpleNamespace(GetCursorPos=get_cursor_pos, error=_FakeWin32Error))
	monkeypatch.setattr(recorder, "get_wrapper_path", lambda wrapper, **options: "")  # no path: the loop ends at once
	sleeps = []
	monkeypatch.setattr(recorder.time, "sleep", sleeps.append)
	fake_recorder = _recorder_for_the_loop(types.SimpleNamespace(handle=5, parent=lambda: None))
	for i in range(3):
		fake_recorder._Recorder__loop(recorder._ElementSearch(), i)
	assert capsys.readouterr().out == (
		"The position of the mouse cursor is not available (locked session, UAC prompt or CTRL+ALT+DEL screen): "
		"the recorder waits.\n")
	assert sleeps[:2] == [0.1, 0.1]
	assert (fake_recorder._cursor_position_unavailable, fake_recorder._window_handle) == (False, 5)


def test_is_cursor_in_when_the_position_of_the_mouse_cursor_is_not_available(monkeypatch):
	"""Tests that the mouse cursor is not in an element when Windows does not give its position."""
	def get_cursor_pos():
		raise _FakeWin32Error(5, "GetCursorPos", "Access is denied.")

	monkeypatch.setattr(recorder, "win32api", types.SimpleNamespace(GetCursorPos=get_cursor_pos, error=_FakeWin32Error))
	assert recorder._is_cursor_in(_Rectangle((0, 0, 100, 100))) is False


@pytest.mark.parametrize("error, vanished", [
	(recorder.COMError(-2147220991, "An event was unable to invoke any of the subscribers", (None, None, None, 0, None)), True),
	(recorder.COMError(0x80040201, "", None), True),
	(recorder.COMError(-2147467259, "Unspecified error", None), False),
	(RuntimeError("other error"), False),
])
def test_is_vanished_element_error(error, vanished):
	"""
	Tests the error of UI Automation for an element that vanished (UIA_E_ELEMENTNOTAVAILABLE): the loop of the recorder
	does not print it. Its message is misleading: "An event was unable to invoke any of the subscribers" (issue #68).
	"""
	assert recorder._is_vanished_element_error(error) is vanished


def _fake_recorder_for_mouse(mode=recorder.RecorderMode.RECORD, tray_icon=None):
	"""
	Returns an object that has the attributes used by Recorder.__mouse_on, without starting a recorder.

	:param tray_icon: The rectangle of the tray icon, (left, top, right, bottom), or None
	"""
	fake_recorder = types.SimpleNamespace(mode=mode, event_list=[], _mouse_position=None, _ignored_buttons=set())
	fake_recorder.is_on_tray_icon = recorder._no_tray_icon if tray_icon is None else (
		lambda x, y: tray_icon[0] <= x < tray_icon[2] and tray_icon[1] <= y < tray_icon[3])
	fake_recorder._Recorder__is_ignored = lambda event: recorder.Recorder._Recorder__is_ignored(fake_recorder, event)
	return fake_recorder


def _mouse_on(fake_recorder, events):
	"""Gives mouse events to Recorder.__mouse_on, and returns the recorded events."""
	for event in events:
		recorder.Recorder._Recorder__mouse_on(fake_recorder, event)
	return fake_recorder.event_list


def test_presses_on_the_tray_icon_are_not_recorded(monkeypatch):
	"""
	Tests that the presses on the tray icon, and their releases, are not recorded: they start or stop the recording.

	Before, the recorded script ended with a right click on the notification area, and its replay failed on it
	(issue #75).
	"""
	monkeypatch.setattr(recorder, "_is_window_of_this_process_at", lambda x, y: False)
	fake_recorder = _fake_recorder_for_mouse(tray_icon=(100, 200, 124, 240))
	events = [
		_move(110, 210), _button("down", button="right"), _move(130, 210), _button("up", button="right"),
		_button("down"), _button("up")]
	assert _mouse_on(fake_recorder, events) == [_move(130, 210), _button("down"), _button("up")]


def test_presses_on_a_window_of_the_recorder_are_not_recorded(monkeypatch):
	"""
	Tests that the presses on a window of the process of the recorder, like the menu of the tray icon or the Settings
	window, and their releases, are not recorded. Before, a click on "Stop recording" was recorded.
	"""
	monkeypatch.setattr(recorder, "_is_window_of_this_process_at", lambda x, y: (x, y) == (300, 400))
	fake_recorder = _fake_recorder_for_mouse()
	events = [_move(300, 400), _button("down"), _button("up"), _move(10, 10), _button("down"), _button("up")]
	assert _mouse_on(fake_recorder, events) == [_move(10, 10), _button("down"), _button("up")]


def test_mouse_events_are_recorded_only_in_record_mode(monkeypatch):
	"""Tests that the mouse events are not recorded outside the Record mode, and that the mouse position is kept."""
	monkeypatch.setattr(recorder, "_is_window_of_this_process_at", lambda x, y: False)
	fake_recorder = _fake_recorder_for_mouse(mode=recorder.RecorderMode.INFO)
	assert _mouse_on(fake_recorder, [_move(5, 6), _button("down"), _button("up")]) == []
	assert fake_recorder._mouse_position == (5, 6)


def test_turns_of_the_wheel_on_a_window_of_the_recorder_are_not_recorded(monkeypatch):
	"""Tests that the turns of the mouse wheel on a window of the recorder, like the Settings window, are not recorded."""
	monkeypatch.setattr(recorder, "_is_window_of_this_process_at", lambda x, y: (x, y) == (300, 400))
	fake_recorder = _fake_recorder_for_mouse()
	wheel = recorder.mouse.WheelEvent(1, 1.0)
	assert _mouse_on(fake_recorder, [_move(300, 400), wheel, _move(10, 10), wheel]) == [_move(10, 10), wheel]


@pytest.mark.parametrize("process_id, expected", [("this process", True), (1, False)])
def test_is_window_of_this_process_at(monkeypatch, process_id, expected):
	"""
	Tests the detection of the windows of the process of the recorder, like its Settings window or the menu of its
	tray icon.
	"""
	import os
	if process_id == "this process":
		process_id = os.getpid()
	monkeypatch.setattr(recorder, "win32gui", types.SimpleNamespace(
		WindowFromPoint=lambda point: 7 if point == (300, 400) else 0))
	monkeypatch.setattr(recorder, "win32process", types.SimpleNamespace(
		GetWindowThreadProcessId=lambda window: (11, process_id)))
	assert recorder._is_window_of_this_process_at(300, 400) is expected
	assert recorder._is_window_of_this_process_at(1, 2) is False  # no window at this position


def test_is_window_of_this_process_when_windows_fails(monkeypatch):
	"""Tests that a position is not on a window of the recorder when Windows cannot give the window or its process."""
	def fail(*args):
		raise OSError("Invalid window handle.")

	monkeypatch.setattr(recorder, "win32gui", types.SimpleNamespace(WindowFromPoint=fail))
	monkeypatch.setattr(recorder, "win32process", types.SimpleNamespace(GetWindowThreadProcessId=fail))
	assert recorder._is_window_of_this_process_at(300, 400) is False
	assert recorder._is_window_of_this_process(5) is False
	assert recorder._is_window_of_this_process(None) is False


def test_tray_icon_contains(monkeypatch):
	"""Tests that SysTrayIcon.contains asks Windows the rectangle of the icon, identified by its window and its id."""
	import ctypes
	identifiers = []
	results = [0, 0, 0, 0, 0x80004005]  # S_OK, then E_FAIL: Windows does not give the rectangle

	def shell_notify_icon_get_rect(identifier, rectangle):
		identifiers.append((identifier.contents.cbSize, identifier.contents.hWnd, identifier.contents.uID))
		rectangle.contents.left, rectangle.contents.top = 100, 200
		rectangle.contents.right, rectangle.contents.bottom = 124, 240
		return results.pop(0)

	monkeypatch.setattr(app, "windll", types.SimpleNamespace(shell32=types.SimpleNamespace(
		Shell_NotifyIconGetRect=shell_notify_icon_get_rect)))
	tray = object.__new__(app.SysTrayIcon)
	tray.hwnd = 42
	assert [tray.contains(100, 200), tray.contains(123, 239), tray.contains(124, 220), tray.contains(110, 199)] == [
		True, True, False, False]
	assert tray.contains(110, 210) is False
	assert identifiers[0] == (ctypes.sizeof(app._NOTIFYICONIDENTIFIER), 42, 0)


@pytest.mark.parametrize("text, char_width, expected", [
	("", 7.8, 25),
	("a\nb", 7.8, 25 + 16),
	("x" * 100, 6.8, 25 + 16),  # wrapped once: the tooltip is 500 pixels wide
	("x" * 100 + "\n" + "y" * 10, 6.8, 25 + 16 + 16),
])
def test_text_height_of_the_tooltip(text, char_width, expected):
	"""Tests the height of a box of the tooltip: a line more for each line break, and for each wrapped line."""
	from pywinauto_recorder import element_observer
	assert element_observer._text_height(text, char_width, 25) == expected


def test_tooltip_information_of_an_edit_box():
	"""Tests the text of an edit box in the tooltip, and that the tooltip works when it cannot be read."""
	from pywinauto_recorder import element_observer

	class FakeEdit:
		def __init__(self, text):
			self.text = text

		def text_block(self):
			if self.text is None:
				raise RuntimeError("UI Automation error")
			return self.text

	assert element_observer._add_type_info("info\n", FakeEdit("Hello"), "Name", "Edit") == (
		"info\n\nwrapper.text_block(): Hello\n")
	assert element_observer._add_type_info("info\n", FakeEdit("Name"), "Name", "Edit") == "info\n"
	assert element_observer._add_type_info("info\n", FakeEdit(None), "Name", "Edit") == "info\n"


# ------------------------------------------ backend win32 ------------------------------------------

from pywinauto_recorder import backends  # noqa: E402
from pywinauto_recorder.player import UIPath  # noqa: E402

_TREE_VIEW_PATH = "win32::Gestionnaire de périphériques||MMCMainFrame->||MDIClient->||MMCChildFrm->||TreeView"
"""The path of the tree view of the Device Manager, recorded with the backend win32."""

_KEYBOARD = backends.ItemAtPoint(r"*\Claviers\Clavier PS/2 standard", _Rectangle((150, 200, 270, 216)), False)
"""An item of the tree view of the Device Manager under the mouse cursor, on its text."""


def test_recorder_switches_its_backend():
	"""Tests that the recorder switches its backend between uia and win32, and gives it to the tooltip."""
	fake_recorder = recorder.Recorder.__new__(recorder.Recorder)  # without its thread and its overlays
	tooltip_backends = []
	fake_recorder.backend = backends.get_backend()
	fake_recorder.element_info_tooltip = types.SimpleNamespace(set_backend=tooltip_backends.append)
	assert (fake_recorder.backend_name, fake_recorder.next_backend_name) == ("uia", "win32")
	fake_recorder.switch_backend()
	assert (fake_recorder.backend_name, fake_recorder.backend) == ("win32", backends.get_backend("win32"))
	assert fake_recorder.next_backend_name == "uia"
	fake_recorder.switch_backend()
	assert fake_recorder.backend_name == "uia"
	assert tooltip_backends == ["win32", "uia"]
	with pytest.raises(ValueError, match="The backend 'qt' does not exist"):
		fake_recorder.backend_name = "qt"
	assert fake_recorder.backend_name == "uia"


def test_loop_frames_and_records_the_item_under_the_mouse_cursor(monkeypatch):
	"""
	Tests the loop of the recorder with the backend win32: the item of the tree view under the mouse cursor is framed,
	and kept in the event of the element. The icon of the name of the backend is drawn after the icon of the speed of
	the loop.
	"""
	monkeypatch.setattr(recorder.win32api, "GetCursorPos", lambda: (200, 208))
	monkeypatch.setattr(recorder, "get_wrapper_path", lambda wrapper, recorded: _TREE_VIEW_PATH if recorded else "")
	monkeypatch.setattr(recorder, "_is_window_of_this_process", lambda window_handle: False)
	monkeypatch.setattr(recorder.time, "sleep", lambda seconds: None)
	tree_view = types.SimpleNamespace(
		handle=103, parent=lambda: None, rectangle=lambda: _Rectangle((120, 160, 880, 680)),
		backend=types.SimpleNamespace(name="win32"))
	monkeypatch.setattr(recorder, "find_elements", lambda path, window_handle: [tree_view])
	monkeypatch.setattr(backends.get_backend("win32"), "item_from_point", lambda wrapper, x, y: _KEYBOARD if (
		wrapper, x, y) == (tree_view, 200, 208) else None)
	monkeypatch.setattr(recorder, "_backend_icons", {"uia": 76, "win32": 77})
	fake_recorder = _recorder_for_the_loop(tree_view)
	fake_recorder.backend = types.SimpleNamespace(recorded_from_point=lambda x, y: tree_view, name="win32")
	fake_recorder._Recorder__loop(recorder._ElementSearch(), 1)
	assert fake_recorder.last_element_event == recorder.ElementEvent(
		recorder.Strategy.unique_path, (120, 160, 880, 680), _TREE_VIEW_PATH, _KEYBOARD)
	assert fake_recorder.event_list[-1] == fake_recorder.last_element_event
	shapes = fake_recorder.main_overlay.shapes
	assert [(shape["x"], shape["y"], shape["width"], shape["height"], shape["color"]) for shape in shapes
	        if shape.get("thickness") == 2] == [(150, 200, 120, 16, fake_recorder._frame_color("unique_element"))]
	# The icons of the Record mode and of the speed of the loop, then the name of the backend
	assert [(shape["x"], shape["y"]) for shape in shapes if shape.get("hicon") == 77] == [(132, 12)]


def test_letter_width():
	"""
	Tests the width of the letters given to CreateFont for the name of the backend: the text is narrowed to a ratio of
	its natural width, and more when it is still too wide. The width of a text is proportional to the width of its
	letters.
	"""
	from pywinauto_recorder import text_icon
	natural_widths = {"uia": 40, "win32": 78}

	def measure(text):
		# 15: the natural width of the letters
		return lambda width: natural_widths[text] if width == 0 else round(natural_widths[text] * width / 15)

	assert text_icon.letter_width(measure("uia"), 0.6, 44) == 9  # 24 pixels: 60 % of 40
	assert text_icon.letter_width(measure("win32"), 0.6, 44) == 8  # 42 pixels: 60 % would be 46.8 pixels
	assert text_icon.letter_width(lambda width: 0, 0.6, 44) == 0  # an empty text


def test_the_icon_of_the_backend_is_drawn_like_the_icons_of_the_modes(monkeypatch):
	"""
	Tests the icon of the name of the backend: it is created once by name, and drawn in a square like the icons of the
	modes.
	"""
	created = []
	monkeypatch.setattr(recorder, "_backend_icons", {})
	monkeypatch.setattr(recorder, "text_icon", lambda text, color: created.append((text, color)) or 100 + len(created))
	shapes = []
	overlay = types.SimpleNamespace(add=lambda **shape: shapes.append(shape))
	for backend_name in ("win32", "uia", "win32"):
		recorder._overlay_add_backend_icon(overlay, backend_name, 70, 10)
	assert created == [("win32", (0, 0, 160)), ("uia", (0, 0, 160))]
	assert [(shape["hicon"], shape["x"], shape["y"]) for shape in shapes if "hicon" in shape] == [
		(101, 72, 12), (102, 72, 12), (101, 72, 12)]
	squares = [shape for shape in shapes if shape.get("geometry") is recorder.oaam.Shape.rectangle]
	assert [(square["x"], square["y"], square["width"], square["height"]) for square in squares] == [
		(70, 10, 52, 52)] * 3


def test_the_name_of_the_backend_without_its_icon(monkeypatch, capsys):
	"""
	Tests that the name of the backend is written with a font of overlay_arrows_and_more when its icon cannot be
	created: the error is printed once.
	"""
	def text_icon(text, color):
		raise OSError("[WinError 8] Not enough memory resources are available to process this command.")

	monkeypatch.setattr(recorder, "_backend_icons", {})
	monkeypatch.setattr(recorder, "text_icon", text_icon)
	shapes = []
	overlay = types.SimpleNamespace(add=lambda **shape: shapes.append(shape))
	recorder._overlay_add_backend_icon(overlay, "uia", 70, 10)
	recorder._overlay_add_backend_icon(overlay, "uia", 70, 10)
	assert [(shape["text"], shape["x"], shape["y"], shape["width"], shape["text_color"]) for shape in shapes] == [
		("uia", 70, 10, 52, (0, 0, 160))] * 2
	assert capsys.readouterr().out.count("The icon of the backend 'uia' cannot be created") == 1


def test_recorder_waits_in_stop_mode_with_the_name_of_the_backend(monkeypatch):
	"""
	Tests the Stop mode: the icon of the mode and the name of the backend are drawn, again when the backend is switched,
	until the mode changes.
	"""
	monkeypatch.setattr(recorder, "_backend_icon", lambda backend_name: {"uia": 76, "win32": 77}[backend_name])
	drawings, current, pauses = [], [], []
	fake_recorder = types.SimpleNamespace(mode="Stop", backend=backends.get_backend("uia"), main_overlay=types.SimpleNamespace(
		clear_all=current.clear, add=lambda **shape: current.append(shape.get("hicon")),
		refresh=lambda: drawings.append([hicon for hicon in current if hicon is not None])))

	def sleep(seconds):
		pauses.append(seconds)
		if len(pauses) == 2:
			fake_recorder.backend = backends.get_backend("win32")  # CTRL+ALT+W in Stop mode
		elif len(pauses) == 4:
			fake_recorder.mode = "Info"

	monkeypatch.setattr(time, "sleep", sleep)
	recorder.Recorder._Recorder__wait_in_mode(fake_recorder, "Stop", "stop icon", 0.1)
	assert drawings == [["stop icon", 76], ["stop icon", 77]]
	assert pauses == [0.1] * 4


@pytest.mark.skipif(sys.platform != "win32", reason="the icons are drawn by Windows")
def test_text_icon_draws_high_letters_narrowed_to_fit_in_the_icon():
	"""
	Tests the icons of the names of the backends, drawn by Windows: the letters are high, in the color of the text, and
	narrowed to fit in the icon.
	"""
	from pywinauto_recorder import text_icon

	def ink(text):
		"""Returns the left, the right, the top and the bottom of the pixels covered by the letters."""
		pixels = text_icon.text_pixels(text, (0, 0, 160))
		assert len(pixels) == 48 * 48
		assert {pixel & 0xFFFFFF for pixel in pixels if pixel} == {0x0000A0}
		covered = [i for i, pixel in enumerate(pixels) if pixel >> 24 >= 128]
		xs, ys = [i % 48 for i in covered], [i // 48 for i in covered]
		return min(xs), max(xs), min(ys), max(ys)

	left, right, top, bottom = ink("win32")
	assert 2 <= left and right <= 45 and right - left >= 30  # narrowed to fit in the icon, without its margins
	assert bottom - top >= 17  # the digits are 20 pixels high
	left_uia, right_uia, _, _ = ink("uia")
	assert right_uia - left_uia < right - left
	assert text_icon.text_icon("uia", (0, 0, 160))


def test_process_events_click_on_an_item():
	"""Tests that a click on an item keeps its item, and that the position of the click is in the item."""
	events = [
		_move(200, 208), recorder.ElementEvent(None, _Rectangle((120, 160, 880, 680)), _TREE_VIEW_PATH, _KEYBOARD),
		_button("down"), _button("up", 1.1)]
	recorder._process_events(events)
	assert [e for e in events if isinstance(e, recorder.ClickEvent)] == [
		recorder.ClickEvent("left", 1, _TREE_VIEW_PATH, (200 - 210) / 59, 0.0, 1.1, _KEYBOARD)]


def test_process_events_click_on_an_item_of_a_tree_found_without_item():
	"""
	Tests the item of a click when the mouse moved quickly from the empty part of a tree to an item: the last element event
	before the press is the tree, without item. The item is found after the press. An item found before the press is kept.
	"""
	tree_view = _Rectangle((120, 160, 880, 680))
	without_item = recorder.ElementEvent(None, tree_view, _TREE_VIEW_PATH)
	with_item = recorder.ElementEvent(None, tree_view, _TREE_VIEW_PATH, _KEYBOARD)
	for before, after in ((without_item, with_item), (with_item, without_item)):
		events = [_move(200, 600), before, _move(200, 208), _button("down"), after, _button("up", 1.1)]
		recorder._process_events(events)
		assert [e.item for e in events if isinstance(e, recorder.ClickEvent)] == [_KEYBOARD]


def test_script_of_a_drag_and_drop_of_items(default_mouse_thresholds):
	"""
	Tests the script of a drag and drop from an item to another one, item1= and item2=, and to an element without item.
	The positions are in the items.
	"""
	monitors = backends.ItemAtPoint(r"*\Moniteurs", _Rectangle((150, 180, 230, 196)), False)
	tree_view = _Rectangle((120, 160, 880, 680))
	events = [
		_move(200, 188), recorder.ElementEvent(None, tree_view, _TREE_VIEW_PATH, monitors), _button("down"),
		_move(230, 208), recorder.ElementEvent(None, tree_view, _TREE_VIEW_PATH, _KEYBOARD), _button("up", 2.0)]
	recorder._process_events(events)
	event, = [event for event in events if isinstance(event, recorder.DragAndDropEvent)]
	assert event == recorder.DragAndDropEvent(
		_TREE_VIEW_PATH, 10 / 39, 0.0, _TREE_VIEW_PATH, 20 / 59, 0.0, monitors, _KEYBOARD)
	check_box = "win32::Propriétés||Dialog->Activer||CheckBox"
	script = recorder._get_script([event, recorder.DragAndDropEvent(_TREE_VIEW_PATH, 0.0, 0.0, check_box, 0.0, 0.0, monitors)])
	assert script.endswith(
		'\n\nwith UIPath(u"Gestionnaire de périphériques||MMCMainFrame", backend="win32"):\n'
		'\twith UIPath(u"||MDIClient->||MMCChildFrm"):\n'
		'\t\tdrag_and_drop(u"||TreeView", u"||TreeView", item1=r"*\\Moniteurs", '
		'item2=r"*\\Claviers\\Clavier PS/2 standard")\n'
		'\t\tdrag_and_drop(u"||TreeView", u"Propriétés||Dialog->Activer||CheckBox~Absolute_UIPath", '
		'item1=r"*\\Moniteurs", backend="win32")\n')


def test_script_of_a_recording_with_the_backend_win32():
	"""
	Tests the script of a recording with the backend win32: the UIPath block of its window has backend="win32", the
	clicks on the items of a tree view have item=, and the position of a click on the button of an item is written.
	The elements of uia are in a block of their own.
	"""
	button_of_the_monitors = backends.ItemAtPoint(r"*\Moniteurs", _Rectangle((150, 100, 210, 116)), True)
	events = [
		recorder.ClickEvent("left", 1, _TREE_VIEW_PATH, 0.1, 0.2, 1.0, _KEYBOARD),
		recorder.ClickEvent("right", 1, _TREE_VIEW_PATH, 0.0, 0.0, 2.0, _KEYBOARD),
		recorder.ClickEvent("left", 1, _TREE_VIEW_PATH, -1.3, 0.0, 3.0, button_of_the_monitors),
		recorder.ClickEvent("left", 1, "Sans titre - Bloc-notes||Window->Éditeur de texte||Document", 0.0, 0.0, 4.0)]
	script = recorder._get_script(events)
	assert script.endswith(
		'\n\nwith UIPath(u"Gestionnaire de périphériques||MMCMainFrame", backend="win32"):\n'
		'\twith UIPath(u"||MDIClient->||MMCChildFrm"):\n'
		'\t\tclick(u"||TreeView", item=r"*\\Claviers\\Clavier PS/2 standard")\n'
		'\t\tright_click(u"||TreeView", item=r"*\\Claviers\\Clavier PS/2 standard")\n'
		'\t\tclick(u"||TreeView%(-130.00,0.00)", item=r"*\\Moniteurs")\n'
		'\nwith UIPath(u"Sans titre - Bloc-notes||Window"):\n'
		'\tclick(u"Éditeur de texte||Document")\n')


def test_script_of_items_in_relative_coordinate_mode():
	"""
	Tests the script of the actions on items in relative coordinate mode: the position in the item, and an item path
	that cannot be written in a raw string.
	"""
	disk = backends.ItemAtPoint('*\\Lecteurs de disque\\Disque "USB"', _Rectangle((150, 200, 270, 216)), False)
	events = [
		recorder.ClickEvent("left", 2, _TREE_VIEW_PATH, 0.25, -0.5, 1.0, disk),
		recorder.FindEvent(_TREE_VIEW_PATH, 0.0, 0.0, 2.0, _KEYBOARD)]
	script = recorder._get_script(events, relative_coordinate_mode=True)
	assert script.endswith(
		'\t\tdouble_click(u"||TreeView%(25.00,-50.00)", item=u"*\\\\Lecteurs de disque\\\\Disque \\"USB\\"")\n'
		'\t\twrapper = find(u"||TreeView", item=r"*\\Claviers\\Clavier PS/2 standard")\n')


def test_copy_the_code_that_finds_an_item_of_win32(monkeypatch):
	"""Tests the code copied for an item of win32 under the mouse cursor: the backend of its window, and item=."""
	copied = []
	monkeypatch.setattr(recorder.pyperclip, "copy", copied.append)
	monkeypatch.setattr(recorder.win32api, "GetCursorPos", lambda: (200, 208))
	fake_recorder = types.SimpleNamespace(
		last_element_event=recorder.ElementEvent(None, _Rectangle((120, 160, 880, 680)), _TREE_VIEW_PATH, _KEYBOARD),
		relative_coordinate_mode=False, event_list=[_move(1, 1)], mode="Record", _copy_count=0)
	recorder.Recorder._Recorder__display_found_element_by_key(fake_recorder)
	assert copied == [
		'with UIPath(u"Gestionnaire de périphériques||MMCMainFrame", backend="win32"):\n'
		'\twrapper = find(u"||MDIClient->||MMCChildFrm->||TreeView", item=r"*\\Claviers\\Clavier PS/2 standard")\n'
		'\twrapper.draw_outline()\n']
	find_event = fake_recorder.event_list[-1]
	assert (find_event.path, find_event.dx, find_event.dy, find_event.item) == (
		_TREE_VIEW_PATH, (200 - 210) / 59, 0.0, _KEYBOARD)


def test_relative_path_of_an_element_of_an_array_with_a_reference():
	"""
	Tests the relative path of an element of a row given by a reference element: a regular expression keeps 'RegEx: ',
	like the name of an edit box of win32, and a single entry is not written after a path separator.
	"""
	assert recorder._get_relative_path(
		"win32::Propriétés||Dialog",
		"win32::Propriétés||Dialog->RegEx: .*||Edit#[win32::Propriétés||Dialog->Nom :||Static,0]"
	) == "RegEx: .*||Edit#[Nom :||Static,0]"
	assert recorder._get_relative_path("W||Window", "W||Window->||Pane->||Edit#[W||Window->||Pane->Nom :||Text,1]") == \
		"||Pane->||Edit#[||Pane->Nom :||Text,1]"
	assert recorder._get_relative_path("W||Window", "W||Window->||Edit#[W||Window->Nom :||Text,1]") == \
		"||Edit#[Nom :||Text,1]"


def test_script_of_absolute_paths_of_win32():
	"""
	Tests the absolute paths of win32 in a script, like the destination of a drag and drop in another window: the
	function gets backend="win32" when the paths relative to the UIPath blocks have this backend too. Otherwise, the
	absolute path keeps the prefix "win32::", which gives its backend to the Player.
	"""
	dialog_check_box = "win32::Propriétés||Dialog->Activer||CheckBox"
	events = [recorder.DragAndDropEvent(_TREE_VIEW_PATH, 0.0, 0.0, dialog_check_box, 0.0, 0.0)]
	script = recorder._get_script(events)
	assert script.endswith(
		'\n\nwith UIPath(u"Gestionnaire de périphériques||MMCMainFrame", backend="win32"):\n'
		'\twith UIPath(u"||MDIClient->||MMCChildFrm"):\n'
		'\t\tdrag_and_drop(u"||TreeView", u"Propriétés||Dialog->Activer||CheckBox~Absolute_UIPath", backend="win32")\n')
	with UIPath("Gestionnaire de périphériques||MMCMainFrame", backend="win32"):
		assert UIPath.get_full_path("Propriétés||Dialog->Activer||CheckBox~Absolute_UIPath", "win32") == \
			dialog_check_box + "~Absolute_UIPath"
	events = [recorder.DragAndDropEvent(
		"Sans titre - Bloc-notes||Window->Éditeur de texte||Document", 0.0, 0.0, dialog_check_box, 0.0, 0.0)]
	assert recorder._get_script(events).endswith(
		'\n\nwith UIPath(u"Sans titre - Bloc-notes||Window"):\n'
		'\tdrag_and_drop(u"Éditeur de texte||Document", u"win32::Propriétés||Dialog->Activer||CheckBox~Absolute_UIPath")\n')
	with UIPath("Sans titre - Bloc-notes||Window"):
		assert UIPath.get_full_path("win32::Propriétés||Dialog->Activer||CheckBox~Absolute_UIPath") == \
			dialog_check_box + "~Absolute_UIPath"


def test_backend_of_the_call():
	"""Tests the backend given to a function of the Player: the one of its full or absolute paths, if it is not uia."""
	common_path = "win32::Propriétés||Dialog"
	assert recorder._backend_of_the_call(["win32::Propriétés||Dialog->OK||Button"], common_path) is None  # relative
	assert recorder._backend_of_the_call(["win32::Autre||Dialog->OK||Button"], common_path) == "win32"
	assert recorder._backend_of_the_call(["win32::Autre||Dialog->OK||Button"], "") == "win32"
	assert recorder._backend_of_the_call(["Autre||Window->OK||Button"], common_path) is None  # uia, the default backend
	assert recorder._backend_of_the_call(["win32::Autre||Dialog->A||Button", "Autre||Window->B||Button"], "") is None
	assert recorder._backend_of_the_call(
		["Calculatrice||Window->Un||Button", "win32::Autre||Dialog->OK||Button"], "Calculatrice||Window") is None
	assert recorder._without_backend_prefix(
		"win32::Propriétés||Dialog->RegEx: .*||Edit#[win32::Propriétés||Dialog->Nom :||Static,0]") == \
		"Propriétés||Dialog->RegEx: .*||Edit#[Propriétés||Dialog->Nom :||Static,0]"


def test_process_events_click_after_a_quick_move_from_an_item_to_another_one():
	"""
	Tests the item of a click when the mouse moved quickly from an item to another one: the last element event before
	the press is the one of the previous item, on another line. The item on the line of the press is found after it.
	"""
	monitors = backends.ItemAtPoint(r"*\Moniteurs", _Rectangle((150, 180, 230, 196)), False)
	tree_view = _Rectangle((120, 160, 880, 680))
	events = [
		_move(200, 188), recorder.ElementEvent(None, tree_view, _TREE_VIEW_PATH, monitors), _move(200, 208),
		_button("down"), recorder.ElementEvent(None, tree_view, _TREE_VIEW_PATH, _KEYBOARD), _button("up", 1.1)]
	recorder._process_events(events)
	assert [e.item for e in events if isinstance(e, recorder.ClickEvent)] == [_KEYBOARD]


def test_copy_the_code_that_finds_a_window_of_win32(monkeypatch):
	"""Tests the code copied for a window of win32 under the mouse cursor, like on its title bar: its path has one entry."""
	copied = []
	monkeypatch.setattr(recorder.pyperclip, "copy", copied.append)
	monkeypatch.setattr(recorder.win32api, "GetCursorPos", lambda: (200, 208))
	fake_recorder = types.SimpleNamespace(
		last_element_event=recorder.ElementEvent(None, _Rectangle((100, 100, 900, 700)), "win32::Propriétés||Dialog"),
		relative_coordinate_mode=False, event_list=[], mode="Stop", _copy_count=0)
	recorder.Recorder._Recorder__display_found_element_by_key(fake_recorder)
	assert copied == [
		'with UIPath(u"Propriétés||Dialog", backend="win32"):\n\twrapper = find(u"")\n\twrapper.draw_outline()\n']


import os
import time


################################################################################################
#                                     Tests of the settings                                    #
################################################################################################

def test_load_settings_without_configuration_file(tmp_path):
	"""Tests that the settings have their default values when the configuration file does not exist."""
	assert load_settings(tmp_path / "config.ini") == Settings(output_folder="", relative_coordinates=False, menu_click=False)


def test_settings_are_saved_and_loaded(tmp_path):
	"""Tests that the saved settings are loaded again, and that a new configuration file has the window filtering."""
	config_file = tmp_path / "Pywinauto recorder" / "config.ini"
	settings = Settings(output_folder=str(tmp_path / "scripts"), relative_coordinates=True, menu_click=False)
	save_settings(settings, config_file)
	assert load_settings(config_file) == settings
	text = config_file.read_text(encoding="utf-8")
	assert text.startswith(recorder_settings.DEFAULT_CONFIG_TEXT.rstrip())
	assert "relative_coordinates = yes\nmenu_click = no\n" in text


def test_save_settings_keeps_the_other_lines(tmp_path):
	"""Tests that the window filtering, the comments, the other sections and the line breaks of Windows are kept."""
	config_file = tmp_path / "config.ini"
	lines = [
		"[window_filtering]", "    mode = admit_windows", "    admit_windows = ['Notepad']", "    ignore_windows = []",
		"", "; my comment", "[generated_code]", "# menu_click is useful for Notepad", "menu_click = no", "",
		"[my_section]", "my_option = 1"]
	config_file.write_bytes("\r\n".join(lines).encode("utf-8") + b"\r\n")
	settings = load_settings(config_file)
	assert (settings.window_filtering_mode, settings.admit_windows, settings.ignore_windows) == (
		"admit_windows", ["Notepad"], [])
	settings.relative_coordinates = settings.menu_click = True
	save_settings(settings, config_file)
	new_lines = config_file.read_bytes().decode("utf-8").split("\r\n")
	assert new_lines == [
		"[window_filtering]", "    mode = admit_windows", "    admit_windows = ['Notepad']", "    ignore_windows = []",
		"", "; my comment", "[generated_code]", "# menu_click is useful for Notepad", "menu_click = yes",
		"relative_coordinates = yes", "", "[my_section]", "my_option = 1", "",
		"[output]", "# Folder of the recorded scripts (empty: the folder of this file)", "folder =", "",
		"[keyboard_shortcuts]", "# Keyboard shortcuts, like CTRL+ALT+R (empty: no keyboard shortcut)",
		"record = CTRL+ALT+R", "smart_mode = CTRL+ALT+S", "element_info = CTRL+SHIFT+D", "copy_code = CTRL+SHIFT+F",
		"backend = CTRL+ALT+W", "",
		"[colors]",
		"# Colors of the frames around the elements and of the outlines of the element information, like #00FF00 (red,",
		"# green and blue), and transparencies in % (0: opaque, 100: invisible)",
		"unique_element = #00FF00", "array_element = #FFC800", "reference_element = #0000FF",
		"same_path_elements = #FF0000", "frames_transparency = 40", "element_outline = #0000FF",
		"parent_outline = #FF00FF", "information_transparency = 0", ""]


def test_save_settings_replaces_the_values(tmp_path):
	"""Tests that the values of the settings are replaced, even a value written on several lines."""
	config_file = tmp_path / "config.ini"
	config_file.write_text(
		"[output]\nfolder = D:\\a\n    b\n    # comment\n[generated_code]\nMenu_Click: yes\nrelative_coordinates = no\n",
		encoding="utf-8")
	save_settings(Settings(output_folder="E:\\scripts", relative_coordinates=True, menu_click=False), config_file)
	assert config_file.read_text(encoding="utf-8").startswith(
		"[output]\nfolder = E:\\scripts\n    # comment\n[generated_code]\nMenu_Click = no\n"
		"relative_coordinates = yes\n\n[keyboard_shortcuts]\n")
	assert load_settings(config_file) == Settings(output_folder="E:\\scripts", relative_coordinates=True, menu_click=False)


@pytest.mark.parametrize("output_folder", ["", "  ", str(DEFAULT_OUTPUT_FOLDER), '"' + str(DEFAULT_OUTPUT_FOLDER) + '"'])
def test_the_default_output_folder_is_saved_as_an_empty_value(tmp_path, output_folder):
	"""Tests that the default output folder is saved as an empty value: the configuration file keeps working when the
	home folder of the user changes."""
	config_file = tmp_path / "config.ini"
	save_settings(Settings(output_folder=output_folder), config_file)
	assert "\nfolder =\n" in config_file.read_text(encoding="utf-8")
	assert load_settings(config_file).output_folder_path == DEFAULT_OUTPUT_FOLDER


def test_keyboard_shortcuts_are_saved_and_loaded(tmp_path):
	"""Tests that the keyboard shortcuts are saved in config.ini: an empty value disables a keyboard shortcut."""
	config_file = tmp_path / "config.ini"
	settings = Settings()
	assert settings.keyboard_shortcuts == DEFAULT_SHORTCUTS and settings.keyboard_shortcuts is not DEFAULT_SHORTCUTS
	settings.keyboard_shortcuts.update(record="F9", smart_mode="", copy_code="alt+ctrl+c")
	save_settings(settings, config_file)
	assert (
		"[keyboard_shortcuts]\n# Keyboard shortcuts, like CTRL+ALT+R (empty: no keyboard shortcut)\nrecord = F9\n"
		"smart_mode =\nelement_info = CTRL+SHIFT+D\ncopy_code = CTRL+ALT+C\nbackend = CTRL+ALT+W\n"
	) in config_file.read_text(encoding="utf-8")
	assert load_settings(config_file).keyboard_shortcuts == dict(
		record="F9", smart_mode="", element_info="CTRL+SHIFT+D", copy_code="CTRL+ALT+C", backend="CTRL+ALT+W")
	assert Settings().keyboard_shortcuts == DEFAULT_SHORTCUTS  # the default keyboard shortcuts are not changed


def test_load_keyboard_shortcuts_with_wrong_values(tmp_path, capsys):
	"""Tests that a keyboard shortcut that is unknown or not allowed in config.ini has its default value."""
	config_file = tmp_path / "config.ini"
	config_file.write_text(
		"[keyboard_shortcuts]\nrecord = SHIFT+R\nsmart_mode = CTRL+ALT+;\nelement_info = ctrl + num 5\n",
		encoding="utf-8")
	assert load_settings(config_file).keyboard_shortcuts == dict(DEFAULT_SHORTCUTS, element_info="CTRL+NUM 5")
	out = capsys.readouterr().out
	assert "keyboard shortcut 'record': CTRL or ALT is required" in out and "CTRL+ALT+R is used" in out
	assert "keyboard shortcut 'smart_mode': ';' is not a key of a keyboard shortcut" in out


def test_save_settings_with_a_keyboard_shortcut_not_allowed(tmp_path):
	"""Tests that a keyboard shortcut that is not allowed is not saved."""
	settings = Settings()
	settings.keyboard_shortcuts["record"] = "R"
	with pytest.raises(ValueError, match="CTRL or ALT is required"):
		save_settings(settings, tmp_path / "config.ini")
	assert not (tmp_path / "config.ini").exists()


def test_load_settings_with_wrong_values(tmp_path, capsys):
	"""Tests that a setting that cannot be read has its default value, and that the error is printed."""
	config_file = tmp_path / "config.ini"
	config_file.write_text("[generated_code]\nmenu_click = maybe\nrelative_coordinates = on\n", encoding="utf-8")
	assert load_settings(config_file) == Settings(output_folder="", relative_coordinates=True, menu_click=False)
	assert "'menu_click' must be 'yes' or 'no'" in capsys.readouterr().out
	config_file.write_text("folder = without section\n", encoding="utf-8")
	assert load_settings(config_file) == Settings()
	assert "the default settings are used" in capsys.readouterr().out


@pytest.mark.parametrize("text, color", [
	("#00FF00", (0, 255, 0)), ("00ff00", (0, 255, 0)), (" #FfC800 ", (255, 200, 0)), ("#000000", (0, 0, 0)),
	("#FFFFFF", (255, 255, 255)),
])
def test_parse_and_format_a_color(text, color):
	"""Tests that a color is written like #00FF00 in config.ini: red, green and blue, from 00 to FF."""
	assert recorder_colors.parse_color(text) == color
	assert recorder_colors.format_color(color) == "#" + text.strip().lstrip("#").upper()


@pytest.mark.parametrize("text", ["#00FF0", "green", "#00FF00FF", "", "#GG0000", "0, 255, 0"])
def test_parse_a_wrong_color(text):
	"""Tests that a text that is not a color is refused, with the way to write a color."""
	with pytest.raises(ValueError, match="is not a color: write it like #00FF00"):
		recorder_colors.parse_color(text)


@pytest.mark.parametrize("text, transparency", [("40", 40), ("40 %", 40), ("40%", 40), ("0", 0), (" 100 ", 100)])
def test_parse_a_transparency(text, transparency):
	"""Tests that a transparency is a percentage, from 0 (opaque) to 100 (invisible)."""
	assert recorder_colors.parse_transparency(text) == transparency
	assert recorder_colors.check_transparency(transparency) == transparency


@pytest.mark.parametrize("value", ["101", "-1", "4.5", "x", "", "40 %%"])
def test_parse_a_wrong_transparency(value):
	with pytest.raises(ValueError, match="is not a transparency: write a percentage from 0"):
		recorder_colors.parse_transparency(value)


@pytest.mark.parametrize("value", [101, -1, 40.5, "40", None, (40,)])
def test_check_a_wrong_transparency(value):
	with pytest.raises(ValueError, match="is not a transparency"):
		recorder_colors.check_transparency(value)


@pytest.mark.parametrize("value", [(0, 255), (0, 255, 256), (-1, 0, 0), "#00FF00", None, (0.5, 1, 2)])
def test_check_a_wrong_color(value):
	with pytest.raises(ValueError, match="is not a color"):
		recorder_colors.check_color(value)


def test_default_colors_and_transparencies():
	"""Tests the default colors and transparencies: the colors that Pywinauto Recorder has always used."""
	assert recorder_colors.DEFAULT_COLORS == dict(
		unique_element=(0, 255, 0), array_element=(255, 200, 0), reference_element=(0, 0, 255),
		same_path_elements=(255, 0, 0), element_outline=(0, 0, 255), parent_outline=(255, 0, 255))
	assert recorder_colors.DEFAULT_TRANSPARENCIES == dict(frames=40, information=0)
	assert [color.name for color in recorder_colors.COLORS] == list(recorder_colors.DEFAULT_COLORS)
	assert recorder_colors.check_color([0, 255.0, 0]) == (0, 255, 0)


def test_white_is_drawn_almost_white():
	"""Tests that pure white, the transparent color of the overlays, is drawn as #FFFFFE: it stays visible."""
	assert recorder_colors.overlay_color((255, 255, 255)) == (255, 255, 254)
	assert recorder_colors.overlay_color([0, 255, 0]) == (0, 255, 0)


def test_mix_of_a_color_with_its_transparency():
	"""Tests the color seen on the screen when a color is drawn with a transparency on another color."""
	assert recorder_colors.mix((0, 255, 0), (255, 255, 255), 40) == (102, 255, 102)
	assert recorder_colors.mix((0, 255, 0), (255, 255, 255), 0) == (0, 255, 0)
	assert recorder_colors.mix((0, 255, 0), (10, 20, 30), 100) == (10, 20, 30)
	assert recorder_colors.from_int(recorder_colors.to_int((255, 200, 1))) == (255, 200, 1)
	assert recorder_colors.to_int((255, 200, 1)) == 0xFFC801


def test_colors_are_saved_and_loaded(tmp_path):
	"""Tests that the colors and the transparencies are saved in the section [colors] of config.ini, and loaded again."""
	config_file = tmp_path / "config.ini"
	settings = Settings()
	assert settings.colors == recorder_colors.DEFAULT_COLORS and settings.colors is not recorder_colors.DEFAULT_COLORS
	settings.colors.update(unique_element=(1, 2, 3), parent_outline=(255, 255, 255))
	settings.transparencies.update(frames=25)
	save_settings(settings, config_file)
	assert (
		"[colors]\n"
		"# Colors of the frames around the elements and of the outlines of the element information, like #00FF00 (red,\n"
		"# green and blue), and transparencies in % (0: opaque, 100: invisible)\n"
		"unique_element = #010203\narray_element = #FFC800\nreference_element = #0000FF\nsame_path_elements = #FF0000\n"
		"frames_transparency = 25\nelement_outline = #0000FF\nparent_outline = #FFFFFF\ninformation_transparency = 0\n"
	) in config_file.read_text(encoding="utf-8")
	loaded = load_settings(config_file)
	assert (loaded.colors, loaded.transparencies) == (settings.colors, settings.transparencies)
	assert Settings().colors == recorder_colors.DEFAULT_COLORS  # the default colors are not changed


def test_load_colors_with_wrong_values(tmp_path, capsys):
	"""Tests that a color or a transparency that cannot be read in config.ini has its default value."""
	config_file = tmp_path / "config.ini"
	config_file.write_text(
		"[colors]\nunique_element = green\narray_element = #123456\nframes_transparency = 150\n"
		"information_transparency = 10 %\n", encoding="utf-8")
	settings = load_settings(config_file)
	assert settings.colors == dict(recorder_colors.DEFAULT_COLORS, array_element=(0x12, 0x34, 0x56))
	assert settings.transparencies == dict(frames=40, information=10)
	out = capsys.readouterr().out
	assert "color 'unique_element': 'green' is not a color" in out and "The default color #00FF00 is used." in out
	assert "'frames_transparency': '150' is not a transparency" in out and "The default transparency 40 % is used." in out


def test_save_settings_with_a_wrong_color(tmp_path):
	"""Tests that a color or a transparency that is not valid is not saved."""
	settings = Settings()
	settings.colors["unique_element"] = (0, 256, 0)
	with pytest.raises(ValueError, match="is not a color"):
		save_settings(settings, tmp_path / "config.ini")
	settings = Settings()
	settings.transparencies["frames"] = 101
	with pytest.raises(ValueError, match="is not a transparency"):
		save_settings(settings, tmp_path / "config.ini")
	assert not (tmp_path / "config.ini").exists()


def test_configuration_file_in_the_encoding_of_windows(tmp_path, monkeypatch):
	"""Tests that a configuration file written in the encoding of Windows by a text editor is read, and stays in this
	encoding."""
	monkeypatch.setattr(recorder_settings.locale, "getpreferredencoding", lambda do_setlocale=True: "cp1252")
	config_file = tmp_path / "config.ini"
	config_file.write_bytes("[output]\nfolder = C:\\Users\\Hélène\\scripts\n".encode("cp1252"))
	settings = load_settings(config_file)
	assert settings.output_folder == "C:\\Users\\Hélène\\scripts"
	settings.menu_click = True
	save_settings(settings, config_file)
	assert config_file.read_bytes().decode("cp1252").startswith("[output]\nfolder = C:\\Users\\Hélène\\scripts\n")


@pytest.mark.parametrize("output_folder, expected", [
	("", DEFAULT_OUTPUT_FOLDER),
	("scripts", DEFAULT_OUTPUT_FOLDER / "scripts"),
	(str(pathlib.Path.home() / "scripts"), pathlib.Path.home() / "scripts"),
	('"' + str(pathlib.Path.home() / "scripts") + '" ', pathlib.Path.home() / "scripts"),
	(os.path.join("~", "scripts"), pathlib.Path.home() / "scripts"),
])
def test_output_folder_path(output_folder, expected):
	"""Tests the output folder written by the user: quotes, '~', relative path..."""
	assert Settings(output_folder=output_folder).output_folder_path == expected


def test_output_folder_path_with_an_environment_variable(monkeypatch, tmp_path):
	"""Tests that the environment variables of the output folder are replaced, like %USERPROFILE%."""
	monkeypatch.setenv("MY_SCRIPTS", str(tmp_path))
	variable = "%MY_SCRIPTS%" if sys.platform == "win32" else "$MY_SCRIPTS"
	assert Settings(output_folder=os.path.join(variable, "a")).output_folder_path == tmp_path / "a"


def test_read_config_file_with_the_settings_only(tmp_path, monkeypatch, capsys):
	"""Tests that the window filtering has its default values when the configuration file has the settings only."""
	config_file = tmp_path / "config.ini"
	save_settings(Settings(menu_click=True), config_file)
	config_file.write_text(
		config_file.read_text(encoding="utf-8").replace(recorder_settings.DEFAULT_CONFIG_TEXT.rstrip(), ""),
		encoding="utf-8")
	assert "window_filtering" not in config_file.read_text(encoding="utf-8")
	from pywinauto_recorder import core
	monkeypatch.setattr(recorder_settings, "CONFIG_FILE", config_file)
	monkeypatch.setattr(core, "core_settings", core.core_settings)  # restored after the test
	core.read_config_file()
	assert core.core_settings.window_filtering.mode == "ignore_windows"
	assert core.core_settings.window_filtering.ignore_windows == []
	assert "Reading configuration file" in capsys.readouterr().out


################################################################################################
#                                Tests of the window filtering                                 #
################################################################################################

def test_window_filtering_mode():
	"""Tests the modes of the window filtering: a mode that is not ignore_windows or admit_windows is refused."""
	assert [window_filtering.parse_mode(text) for text in ("ignore_windows", " admit_windows ")] == [
		"ignore_windows", "admit_windows"]
	assert window_filtering.DEFAULT_MODE == "ignore_windows"
	with pytest.raises(ValueError, match="'admit' is not a mode of the window filtering: write ignore_windows or "):
		window_filtering.parse_mode("admit")
	with pytest.raises(ValueError):
		window_filtering.check_mode(None)


@pytest.mark.parametrize("text, texts", [
	("['Notepad', 'Google Chrome']", ["Notepad", "Google Chrome"]),
	("[]", []),
	("('Notepad',)", ["Notepad"]),
	("['Notepad', '', 'Notepad', ' - Paint']", ["Notepad", " - Paint"]),  # without empty text and duplicates
	("[\n    'Notepad',\n    'Paint']", ["Notepad", "Paint"]),  # a value written on several lines in config.ini
	('["Bob\'s window", "é"]', ["Bob's window", "é"]),
])
def test_window_texts_are_read_like_a_list_of_python(text, texts):
	"""Tests that the texts of the window titles are written in config.ini like a list of Python, and read again."""
	assert window_filtering.parse_window_texts(text) == texts
	assert window_filtering.parse_window_texts(window_filtering.format_window_texts(texts)) == texts


@pytest.mark.parametrize("text", ["Notepad", "'Notepad'", "[1]", "{'Notepad'}", "['Notepad'", "[Notepad]", ""])
def test_wrong_window_texts(text):
	"""Tests that a text that is not a list of texts is refused, with an example of a list in the message."""
	message = "is not a list of texts: write it like ['Notepad', 'Google Chrome']."
	with pytest.raises(ValueError, match=re.escape(message)):
		window_filtering.parse_window_texts(text)


def test_check_window_texts():
	"""Tests that the texts are a new list, without empty texts and duplicates, and that a text alone is refused."""
	texts = ["Notepad", "Notepad", ""]
	assert window_filtering.check_window_texts(texts) == ["Notepad"] and texts == ["Notepad", "Notepad", ""]
	for wrong_texts in ("Notepad", [b"Notepad"], [None]):
		with pytest.raises(ValueError):
			window_filtering.check_window_texts(wrong_texts)


@pytest.mark.parametrize("title, mode, expected", [
	("Untitled - Notepad", "ignore_windows", True),
	("New Tab - Google Chrome", "ignore_windows", False),
	("Program Manager", "ignore_windows", False),
	("google chrome", "ignore_windows", True),  # the uppercase and lowercase letters must be the same
	(None, "ignore_windows", True),
	("Untitled - Notepad", "admit_windows", True),
	("Untitled - Paint", "admit_windows", False),
	("untitled - notepad", "admit_windows", False),
	(None, "admit_windows", False),
])
def test_is_taken_into_account(title, mode, expected):
	"""Tests the window filtering: a window is in a list when its title contains one of its texts."""
	assert window_filtering.is_taken_into_account(
		title, mode, admit_windows=["Notepad"], ignore_windows=["Google Chrome", "Program Manager"]) is expected


def test_no_window_is_admitted_with_an_empty_list():
	"""Tests that no window is taken into account in the mode admit_windows when its list is empty."""
	assert not window_filtering.is_taken_into_account("Untitled - Notepad", "admit_windows", [], ["Notepad"])
	assert window_filtering.is_taken_into_account("Untitled - Notepad", "ignore_windows", ["Paint"], [])


def test_window_filtering_is_saved_and_loaded(tmp_path):
	"""
	Tests that the window filtering is saved in the section [window_filtering] of config.ini, with the keys of the
	previous versions, and loaded again.
	"""
	config_file = tmp_path / "config.ini"
	settings = Settings(
		window_filtering_mode="admit_windows", admit_windows=["Notepad", "Bob's window"], ignore_windows=["Chrome"])
	save_settings(settings, config_file)
	assert load_settings(config_file) == settings
	lines = config_file.read_text(encoding="utf-8").splitlines()
	start = lines.index("[window_filtering]")
	assert lines[start + 1:start + 4] == [
		"mode = admit_windows", "admit_windows = ['Notepad', \"Bob's window\"]", "ignore_windows = ['Chrome']"]
	assert Settings().window_filtering_mode == "ignore_windows"
	assert (Settings().admit_windows, Settings().ignore_windows) == ([], [])


def test_window_filtering_section_is_added_with_its_comments(tmp_path):
	"""Tests that the section [window_filtering] is added with comments when config.ini does not have it."""
	config_file = tmp_path / "config.ini"
	config_file.write_text("[output]\nfolder =\n", encoding="utf-8")
	save_settings(Settings(ignore_windows=["Google Chrome", "Program Manager"]), config_file)
	lines = config_file.read_text(encoding="utf-8").splitlines()
	start = lines.index("[window_filtering]")
	assert lines[start + 1:] == [
		"# Windows taken into account to record and to replay: all the windows except the windows of ignore_windows",
		"# (mode = ignore_windows), or only the windows of admit_windows (mode = admit_windows). A window is in a list",
		"# when its title contains one of its texts, like ['Notepad', 'Google Chrome']",
		"mode = ignore_windows", "admit_windows = []", "ignore_windows = ['Google Chrome', 'Program Manager']"]


def test_load_settings_with_a_wrong_window_filtering(tmp_path, capsys):
	"""
	Tests that a mode or a list of the window filtering that cannot be read has its default value, and that the error
	is printed.
	"""
	config_file = tmp_path / "config.ini"
	config_file.write_text(
		"[window_filtering]\nmode = admit\nadmit_windows = Notepad\nignore_windows = ['Google Chrome']\n",
		encoding="utf-8")
	settings = load_settings(config_file)
	assert (settings.window_filtering_mode, settings.admit_windows, settings.ignore_windows) == (
		"ignore_windows", [], ["Google Chrome"])
	output = capsys.readouterr().out
	assert "'admit' is not a mode of the window filtering" in output and "default mode ignore_windows is used" in output
	assert "'admit_windows': 'Notepad' is not a list of texts" in output and "The default list [] is used." in output


def test_save_settings_refuses_a_wrong_window_filtering(tmp_path):
	"""Tests that a wrong mode or a list that is not a list of texts is not saved."""
	config_file = tmp_path / "config.ini"
	wrong_settings = (
		Settings(window_filtering_mode="admit"), Settings(ignore_windows=[1]), Settings(admit_windows="Notepad"))
	for settings in wrong_settings:
		with pytest.raises(ValueError):
			save_settings(settings, config_file)
	assert not config_file.exists()


@pytest.fixture
def config_file_of_core(tmp_path, monkeypatch):
	"""The configuration file read by core.read_config_file. The window filtering of core is restored after the test."""
	config_file = tmp_path / "config.ini"
	monkeypatch.setattr(recorder_settings, "CONFIG_FILE", config_file)
	monkeypatch.setattr(core, "core_settings", core.core_settings)
	return config_file


def test_read_config_file_reads_the_window_filtering(config_file_of_core, capsys):
	"""
	Tests that core reads the window filtering of config.ini, written with tabulations like in a tutorial, and the 2
	lists whatever the mode.
	"""
	config_file_of_core.write_text(
		"[window_filtering]\n\t\tmode = admit_windows\n\t\tadmit_windows = ['Notepad']\n"
		"\t\tignore_windows = ['Google Chrome', 'Program Manager']", encoding="utf-8")
	core.read_config_file()
	window_filtering_of_core = core.core_settings.window_filtering
	assert (window_filtering_of_core.mode, window_filtering_of_core.admit_windows) == ("admit_windows", ["Notepad"])
	assert window_filtering_of_core.ignore_windows == ["Google Chrome", "Program Manager"]
	output = capsys.readouterr().out
	assert "Window filtering mode: admit_windows" in output and "Admitted windows: ['Notepad']" in output


@pytest.mark.parametrize("text, error", [
	("[window_filtering]\nmode = ignore_windows\nadmit_windows = []\nignore_windows = Notepad\n", True),
	("[window_filtering]\nmode = ignore\nadmit_windows = []\nignore_windows = []\n", True),
	("[window_filtering]\nmode = ignore_windows\n", False),  # the lists are missing: their default value
	("mode = ignore_windows\n", True),  # not an INI file: no section
	("[window_filtering]\nmode = ignore_windows\n[window_filtering]\n", True),  # 2 sections with the same name
])
def test_read_config_file_does_not_stop_on_a_wrong_window_filtering(config_file_of_core, capsys, text, error):
	"""
	Tests that core uses the default window filtering when config.ini cannot be read, and prints the error: before,
	pywinauto_recorder could not be imported, so Pywinauto Recorder and the replayed scripts stopped at once.
	"""
	core.set_window_filtering("admit_windows", ["Notepad"], [])
	config_file_of_core.write_text(text, encoding="utf-8")
	core.read_config_file()
	window_filtering_of_core = core.core_settings.window_filtering
	assert (window_filtering_of_core.mode, window_filtering_of_core.ignore_windows) == ("ignore_windows", [])
	output = capsys.readouterr().out
	assert "Window filtering mode: ignore_windows" in output
	assert ("Error in '" + str(config_file_of_core) + "'" in output) is error


def test_read_config_file_creates_the_configuration_file(config_file_of_core, capsys):
	"""Tests that core creates config.ini with the default window filtering when it does not exist."""
	core.set_window_filtering("admit_windows", ["Notepad"], [])
	core.read_config_file()
	assert config_file_of_core.read_text() == recorder_settings.DEFAULT_CONFIG_TEXT
	assert core.core_settings.window_filtering.mode == "ignore_windows"
	assert "not found" in capsys.readouterr().out


def _windows_named(*names):
	return [types.SimpleNamespace(element_info=types.SimpleNamespace(name=name)) for name in names]


def test_filter_window_candidates(monkeypatch):
	"""Tests that the windows where the elements are searched are filtered like before the Settings window."""
	monkeypatch.setattr(core, "core_settings", core.core_settings)
	windows = _windows_named("Untitled - Notepad", "New Tab - Google Chrome", "Program Manager", None)
	core.set_window_filtering("ignore_windows", ["Notepad"], ["Google Chrome", "Program Manager"])
	assert [window.element_info.name for window in core.filter_window_candidates(windows)] == [
		"Untitled - Notepad", None]
	core.set_window_filtering("admit_windows", ["Notepad"], ["Google Chrome", "Program Manager"])
	assert [window.element_info.name for window in core.filter_window_candidates(windows)] == ["Untitled - Notepad"]
	with pytest.raises(ValueError):
		core.set_window_filtering("admit", [], [])
	assert core.core_settings.window_filtering.mode == "admit_windows"  # not changed


def test_set_window_filtering_replaces_the_settings_of_core(monkeypatch):
	"""
	Tests that the window filtering of core is replaced at once: a search in another thread reads the old settings or
	the new ones, never a mix of them. The lists given are copied.
	"""
	monkeypatch.setattr(core, "core_settings", core.core_settings)
	old_settings = core.core_settings
	admit_windows = ["Notepad"]
	core.set_window_filtering("admit_windows", admit_windows, [])
	admit_windows.append("Paint")
	assert core.core_settings is not old_settings
	assert core.core_settings.window_filtering.admit_windows == ["Notepad"]


def test_recorder_set_window_filtering_searches_the_elements_again(monkeypatch):
	"""
	Tests that a new window filtering is used by the recorder at once: the elements found before are forgotten, and the
	element under the mouse cursor is searched again.
	"""
	monkeypatch.setattr(core, "core_settings", core.core_settings)
	cleared = []
	monkeypatch.setattr(recorder.find_elements, "cache_clear", lambda: cleared.append("recorder"), raising=False)
	monkeypatch.setattr(recorder, "find_cache_clear", lambda: cleared.append("player"))
	fake_recorder = types.SimpleNamespace(_window_filtering_version=0)
	recorder.Recorder.set_window_filtering(fake_recorder, "admit_windows", ["Notepad"], ["Paint"])
	window_filtering_of_core = core.core_settings.window_filtering
	assert (window_filtering_of_core.mode, window_filtering_of_core.admit_windows) == ("admit_windows", ["Notepad"])
	assert window_filtering_of_core.ignore_windows == ["Paint"]
	assert cleared == ["recorder", "player"] and fake_recorder._window_filtering_version == 1
	with pytest.raises(ValueError):
		recorder.Recorder.set_window_filtering(fake_recorder, "admit_windows", "Notepad", [])
	assert fake_recorder._window_filtering_version == 1


################################################################################################
#                                Tests of the keyboard shortcuts                               #
################################################################################################

@pytest.mark.parametrize("text, expected", [
	("CTRL+ALT+R", "CTRL+ALT+R"),
	("alt + ctrl + r", "CTRL+ALT+R"),
	("Control+Shift+f", "CTRL+SHIFT+F"),
	("ctrl+alt+shift+1", "CTRL+ALT+SHIFT+1"),
	("f9", "F9"),
	("shift+F24", "SHIFT+F24"),
	("ctrl+alt+page  up", "CTRL+ALT+PAGE UP"),
	("alt+num 5", "ALT+NUM 5"),
	("CTRL+NUM ADD", "CTRL+NUM ADD"),
	("", ""),
	("  ", ""),
])
def test_normalize_shortcut(text, expected):
	"""Tests the text of a keyboard shortcut, written like in config.ini and in the tray menu."""
	assert keyboard_shortcuts.normalize_shortcut(text) == expected


@pytest.mark.parametrize("text, message", [
	("CTRL+ALT", "'ALT' is not a key"),
	("CTRL+", "'' is not a key"),
	("WIN+R", "'WIN' is not a modifier key"),
	("CTRL+ALT+;", "';' is not a key"),
	("CTRL+NUM +", "'NUM' is not a modifier key"),
	("R", "CTRL or ALT is required"),
	("SHIFT+R", "CTRL or ALT is required"),
	("SHIFT+NUM 5", "CTRL or ALT is required"),
	("HOME", "CTRL or ALT is required"),
])
def test_normalize_shortcut_errors(text, message):
	"""Tests the keyboard shortcuts that are unknown or not allowed: CTRL or ALT is required, except with F1 to F24."""
	with pytest.raises(ValueError, match=re.escape(message)):
		keyboard_shortcuts.normalize_shortcut(text)


def test_find_problem_of_keyboard_shortcuts():
	"""Tests the problems of the keyboard shortcuts of the Settings window: not allowed, or of several actions."""
	shortcuts = {action.name: parse_shortcut(action.default) for action in keyboard_shortcuts.ACTIONS}
	assert keyboard_shortcuts.find_problem(shortcuts) is None
	assert keyboard_shortcuts.find_problem(dict(shortcuts, smart_mode=None, copy_code=None)) is None
	assert keyboard_shortcuts.find_problem(dict(shortcuts, element_info=parse_shortcut("SHIFT+A"))) == (
		["element_info"], 'The keyboard shortcut of "Display / hide element information" is not allowed',
		"SHIFT+A: CTRL or ALT is required, except with the function keys F1 to F24.")
	assert keyboard_shortcuts.find_problem(dict(shortcuts, copy_code=parse_shortcut("CTRL+ALT+R"))) == (
		["record", "copy_code"], "Several actions have the same keyboard shortcut",
		'CTRL+ALT+R: "Start / stop recording", "Copy the code that finds the element".')


@pytest.mark.parametrize("text, value", [
	("CTRL+ALT+R", 0x52 | (0x02 | 0x04) << 8),
	("SHIFT+F9", 0x78 | 0x01 << 8),
	("CTRL+HOME", 0x24 | (0x02 | 0x08) << 8),  # an extended key: not the key 7 of the numeric keypad
	("ALT+NUM 7", 0x67 | 0x04 << 8),
	("ALT+NUM DIVIDE", 0x6F | (0x04 | 0x08) << 8),
	("", 0),
])
def test_keyboard_shortcut_of_a_hotkey_control(text, value):
	"""Tests the value of the hotkey control of Windows that displays a keyboard shortcut in the Settings window."""
	shortcut = parse_shortcut(text)
	assert keyboard_shortcuts.to_hotkey(shortcut) == value
	assert keyboard_shortcuts.from_hotkey(value) == shortcut


def test_keyboard_shortcuts_of_all_the_keys_in_a_hotkey_control():
	"""Tests that the keyboard shortcuts of all the keys are given back by a hotkey control."""
	for key in keyboard_shortcuts.KEYS:
		for modifiers in ([], ["CTRL"], ["ALT", "SHIFT"], ["CTRL", "ALT", "SHIFT"]):
			shortcut = keyboard_shortcuts.Shortcut(frozenset(modifiers), key)
			assert keyboard_shortcuts.from_hotkey(keyboard_shortcuts.to_hotkey(shortcut)) == shortcut
			assert parse_shortcut(str(shortcut)) == shortcut


def test_keyboard_shortcut_of_the_numeric_keypad_without_num_lock():
	"""Tests that a key of the numeric keypad pressed without NUM LOCK is not taken for a navigation key."""
	assert str(keyboard_shortcuts.from_hotkey(0x24 | 0x02 << 8)) == "CTRL+NUM 7"  # VK_HOME, not extended
	assert str(keyboard_shortcuts.from_hotkey(0x0C | 0x02 << 8)) == "CTRL+NUM 5"  # VK_CLEAR
	assert str(keyboard_shortcuts.from_hotkey(0x2E | 0x04 << 8)) == "ALT+NUM DECIMAL"  # VK_DELETE, not extended


def test_keys_that_cannot_be_used_in_a_hotkey_control():
	"""Tests that the keys whose names depend on the keyboard layout cannot be used, like ; or the Windows keys."""
	for virtual_key in (0xBA, 0xDE, 0x5B, 0x20):  # VK_OEM_1, VK_OEM_7, VK_LWIN, VK_SPACE
		with pytest.raises(ValueError, match="This key cannot be used"):
			keyboard_shortcuts.from_hotkey(virtual_key | 0x02 << 8)


################################################################################################
#                                Tests of the output folder                                    #
################################################################################################

@pytest.fixture
def default_output_folder(tmp_path, monkeypatch):
	"""The default output folder of the recorder is a temporary folder, and the clipboard is not used."""
	folder = tmp_path / "default"
	monkeypatch.setattr(recorder, "DEFAULT_OUTPUT_FOLDER", folder)
	monkeypatch.setattr(recorder.pyperclip, "copy", lambda text: None)
	return folder


def test_the_script_is_written_in_the_output_folder(tmp_path, default_output_folder):
	"""Tests that the recorded script is written in the output folder of the settings."""
	script_file = recorder._write_in_file([], output_folder=tmp_path / "scripts")
	assert script_file.parent == tmp_path / "scripts"
	assert script_file.name.startswith("recorded ") and script_file.suffix == ".py"
	assert "from pywinauto_recorder.player import *" in script_file.read_text(encoding="utf-8")
	assert recorder._write_in_file([]).parent == default_output_folder


def test_the_script_is_written_in_the_default_folder_when_the_output_folder_cannot_be_written(
		tmp_path, default_output_folder, capsys):
	"""Tests that the recorded script is not lost when its folder cannot be created (a disconnected drive...)."""
	not_a_folder = tmp_path / "file.txt"
	not_a_folder.write_text("a file, not a folder", encoding="utf-8")
	script_file = recorder._write_in_file([], output_folder=not_a_folder / "scripts")
	assert script_file.parent == default_output_folder
	assert script_file.is_file()
	assert "Cannot write in the output folder" in capsys.readouterr().out


################################################################################################
#                               Tests of the settings in app.py                                #
################################################################################################

def test_apply_settings(tmp_path):
	"""Tests that the settings of the Settings window are applied to the recorder."""
	window_filterings = []
	fake_recorder = types.SimpleNamespace(
		output_folder=None, relative_coordinate_mode=False, process_menu_click_mode=False,
		set_window_filtering=lambda *args: window_filterings.append(args))
	settings = Settings(
		str(tmp_path), relative_coordinates=True, menu_click=True, window_filtering_mode="admit_windows",
		admit_windows=["Notepad"], ignore_windows=["Google Chrome"])
	settings.keyboard_shortcuts["record"] = "F9"
	settings.colors["unique_element"] = (1, 2, 3)
	settings.transparencies["frames"] = 25
	app.apply_settings(fake_recorder, settings)
	assert window_filterings == [("admit_windows", ["Notepad"], ["Google Chrome"])]
	assert (fake_recorder.output_folder, fake_recorder.relative_coordinate_mode, fake_recorder.process_menu_click_mode) == (
		tmp_path, True, True)
	assert fake_recorder.keyboard_shortcuts == dict(DEFAULT_SHORTCUTS, record="F9")
	assert fake_recorder.colors == dict(recorder_colors.DEFAULT_COLORS, unique_element=(1, 2, 3))
	assert fake_recorder.transparencies == dict(frames=25, information=0)
	app.apply_settings(fake_recorder, Settings())
	assert (fake_recorder.output_folder, fake_recorder.relative_coordinate_mode, fake_recorder.process_menu_click_mode) == (
		DEFAULT_OUTPUT_FOLDER, False, False)


def test_open_settings_saves_and_applies_the_new_settings(monkeypatch, tmp_path):
	"""Tests "Settings..." of the tray menu: the window displays the saved settings, and its OK button saves and
	applies the new settings."""
	saved_settings = Settings(menu_click=True)
	new_settings = Settings(str(tmp_path), relative_coordinates=True)
	windows, saves = [], []
	monkeypatch.setattr(app, "load_settings", lambda: saved_settings)
	monkeypatch.setattr(app, "save_settings", lambda settings: saves.append(settings))
	monkeypatch.setattr(
		app, "open_settings_window",
		lambda settings, on_ok, icons_folder: windows.append((settings, on_ok, icons_folder)) or "window")
	fake_recorder = types.SimpleNamespace(
		output_folder=None, relative_coordinate_mode=False, process_menu_click_mode=False,
		set_window_filtering=lambda *args: None)
	assert app.open_settings(fake_recorder, "Icons") == "window"
	(settings, on_ok, icons_folder), = windows
	assert (settings, icons_folder) == (saved_settings, "Icons")
	on_ok(new_settings)
	assert saves == [new_settings]
	assert (fake_recorder.output_folder, fake_recorder.relative_coordinate_mode) == (tmp_path, True)


################################################################################################
#                                Tests of the Settings window                                  #
################################################################################################

_windows_only = pytest.mark.skipif(sys.platform != "win32", reason="the Settings window is a window of Windows")


class _BITMAP(ctypes.Structure):
	"""The structure BITMAP of Windows: the size of a bitmap."""
	_fields_ = [
		("bmType", ctypes.c_long), ("bmWidth", ctypes.c_long), ("bmHeight", ctypes.c_long),
		("bmWidthBytes", ctypes.c_long), ("bmPlanes", ctypes.c_ushort), ("bmBitsPixel", ctypes.c_ushort),
		("bmBits", ctypes.c_void_p)]


class _DisplayedSettingsWindow:
	"""A Settings window displayed in its own thread, like with "Settings..." in the tray menu."""

	def __init__(self, settings, on_ok=None):
		from pywinauto_recorder import settings_window
		self.module = settings_window
		self.window = settings_window.SettingsWindow(settings, on_ok=on_ok)
		self.returned = "not returned"
		self.thread = threading.Thread(target=self._show, daemon=True)
		self.thread.start()
		deadline = time.time() + 20
		while not (self.window.hwnd and recorder.win32gui.IsWindowVisible(self.window.hwnd)):
			assert time.time() < deadline, "The Settings window is not displayed."
			time.sleep(0.05)

	def _show(self):
		self.returned = self.window.show()

	def item(self, control_id):
		"""Returns a control of the window or of one of the pages of its tabs."""
		control = self.window._item(control_id)
		assert control, "The control " + str(control_id) + " is not found."
		return control


	def check_box(self, name):
		option, = [option for option in self.module._CODE_OPTIONS if option.name == name]
		return self.item(option.check_box_id)

	def is_checked(self, name):
		return recorder.win32gui.SendMessage(self.check_box(name), self.module._BM_GETCHECK, 0, 0) == 1

	def check(self, name, checked):
		recorder.win32gui.SendMessage(self.check_box(name), self.module._BM_SETCHECK, 1 if checked else 0, 0)

	def toggle(self, name):
		"""Clicks on the check box of an option: its page receives the notification of the click."""
		self.check(name, not self.is_checked(name))
		self.click(recorder.win32gui.GetDlgCtrlID(self.check_box(name)))

	def code_colors(self, name):
		"""
		Returns the colors of the code sample of an option, given by its page to draw it (WM_CTLCOLORSTATIC): (text,
		background), like 0x00BBGGRR.
		"""
		option, = [option for option in self.module._CODE_OPTIONS if option.name == name]
		code = self.item(option.code_id)
		win, gdi32 = self.module._windows_functions(), ctypes.WinDLL("gdi32")
		for function in (gdi32.GetTextColor, gdi32.GetBkColor):
			function.restype, function.argtypes = ctypes.c_uint32, (ctypes.c_void_p,)
		hdc = win.CreateCompatibleDC(None)
		try:
			brush = recorder.win32gui.SendMessage(recorder.win32gui.GetParent(code), 0x0138, hdc, code)
			assert brush, "The code sample of " + name + " has no background."
			return gdi32.GetTextColor(hdc), gdi32.GetBkColor(hdc)
		finally:
			win.DeleteDC(hdc)

	def click(self, button_id, wait=True):
		"""Clicks on a button: the window, or the page of the button, receives the notification of the click."""
		send = recorder.win32gui.SendMessage if wait else recorder.win32gui.PostMessage
		button = self.item(button_id)
		send(recorder.win32gui.GetParent(button), 0x0111, button_id, button)  # WM_COMMAND, BN_CLICKED

	@property
	def tabs(self):
		return self.item(self.module.IDC_TABS)

	@property
	def selected_tab(self):
		return recorder.win32gui.SendMessage(self.tabs, self.module._TCM_GETCURSEL, 0, 0)

	def select_tab(self, index):
		"""Clicks on a tab: the window receives the notification of the change of tab (TCN_SELCHANGE)."""
		recorder.win32gui.SendMessage(self.tabs, self.module._TCM_SETCURSEL, index, 0)
		header = self.module._NMHDR(hwndFrom=self.tabs, idFrom=self.module.IDC_TABS, code=self.module._TCN_SELCHANGE)
		recorder.win32gui.SendMessage(self.window.hwnd, 0x004E, self.module.IDC_TABS, ctypes.addressof(header))

	def page_is_visible(self, index):
		return bool(recorder.win32gui.IsWindowVisible(self.window.pages[index]))

	def hotkey(self, name):
		row, = [row for row in self.module._SHORTCUT_ROWS if row.action.name == name]
		return self.item(row.hotkey_id)

	def shortcut(self, name):
		"""Returns the keyboard shortcut of an action displayed by its hotkey control, like 'CTRL+ALT+R'."""
		shortcut = keyboard_shortcuts.from_hotkey(
			recorder.win32gui.SendMessage(self.hotkey(name), self.module._HKM_GETHOTKEY, 0, 0))
		return str(shortcut) if shortcut else ""

	def type_shortcut(self, name, shortcut):
		"""Types a keyboard shortcut in the hotkey control of an action: a Shortcut, or None to remove it."""
		recorder.win32gui.SendMessage(
			self.hotkey(name), self.module._HKM_SETHOTKEY, keyboard_shortcuts.to_hotkey(shortcut), 0)


	def color_row(self, name):
		row, = [row for row in self.module._COLOR_ROWS if row.color.name == name]
		return row

	def swatch(self, name):
		"""
		Returns the rectangle displayed by the button of a color: the color of its center, (red, green, blue), and its
		size in pixels.
		"""
		win = self.module._windows_functions()
		button = self.item(self.color_row(name).button_id)
		bitmap = recorder.win32gui.SendMessage(button, 0x00F6, self.module._IMAGE_BITMAP, 0)  # BM_GETIMAGE
		assert bitmap, "The button of the color " + name + " displays no rectangle."
		size = _BITMAP()
		assert win.GetObjectW(bitmap, ctypes.sizeof(size), ctypes.byref(size))
		get_pixel = ctypes.WinDLL("gdi32").GetPixel
		get_pixel.restype, get_pixel.argtypes = ctypes.c_uint32, (ctypes.c_void_p, ctypes.c_int, ctypes.c_int)
		hdc = win.CreateCompatibleDC(None)
		try:
			deadline = time.time() + 5
			old_bitmap = win.SelectObject(hdc, bitmap)
			while not old_bitmap:  # the bitmap is in another device context while the button is drawn
				assert time.time() < deadline, "The rectangle of the color " + name + " cannot be read."
				time.sleep(0.01)
				old_bitmap = win.SelectObject(hdc, bitmap)
			pixel = get_pixel(hdc, size.bmWidth // 2, size.bmHeight // 2)
			win.SelectObject(hdc, old_bitmap)
		finally:
			win.DeleteDC(hdc)
		return (pixel & 0xFF, (pixel >> 8) & 0xFF, (pixel >> 16) & 0xFF), (size.bmWidth, size.bmHeight)

	def color(self, name):
		"""Returns the color displayed by its button: (red, green, blue)."""
		return self.swatch(name)[0]

	def transparency_row(self, name):
		row, = [row for row in self.module._TRANSPARENCY_ROWS if row.transparency.name == name]
		return row

	def transparency(self, name):
		"""Returns the position of the trackbar of a transparency, and the text of its value, like (40, '40 %')."""
		row = self.transparency_row(name)
		position = recorder.win32gui.SendMessage(self.item(row.trackbar_id), self.module._TBM_GETPOS, 0, 0)
		return position, recorder.win32gui.GetWindowText(self.item(row.value_id))

	def move_trackbar(self, name, position):
		"""Moves the trackbar of a transparency: its page receives the notification of the move (WM_HSCROLL)."""
		trackbar = self.item(self.transparency_row(name).trackbar_id)
		recorder.win32gui.SendMessage(trackbar, self.module._TBM_SETPOS, 1, position)
		recorder.win32gui.SendMessage(recorder.win32gui.GetParent(trackbar), 0x0114, 4, trackbar)  # TB_THUMBPOSITION

	def filter_mode(self):
		"""Returns the mode of the radio button checked in the tab "Window filter"."""
		modes = [
			mode for control_id, mode in self.module._FILTER_MODES
			if recorder.win32gui.SendMessage(self.item(control_id), self.module._BM_GETCHECK, 0, 0) == 1]
		assert len(modes) == 1, modes
		return modes[0]

	def choose_filter_mode(self, mode):
		"""Clicks on the radio button of a mode in the tab "Window filter"."""
		for control_id, radio_button_mode in self.module._FILTER_MODES:
			recorder.win32gui.SendMessage(
				self.item(control_id), self.module._BM_SETCHECK, 1 if radio_button_mode == mode else 0, 0)
		self.click({mode: control_id for control_id, mode in self.module._FILTER_MODES}[mode])

	def filter_texts(self):
		"""Returns the texts of the list of the tab "Window filter"."""
		win = self.module._windows_functions()
		list_box = self.item(self.module.IDC_FILTER_LIST)
		texts = []
		for index in range(win.SendMessageW(list_box, self.module._LB_GETCOUNT, 0, 0)):
			buffer = ctypes.create_unicode_buffer(win.SendMessageW(list_box, 0x018A, index, 0) + 1)  # LB_GETTEXTLEN
			win.SendMessageW(list_box, 0x0189, index, ctypes.addressof(buffer))  # LB_GETTEXT
			texts.append(buffer.value)
		return texts

	def selected_filter_text(self):
		"""Returns the index of the text selected in the list of the tab "Window filter", -1 if none."""
		return self.module._windows_functions().SendMessageW(
			self.item(self.module.IDC_FILTER_LIST), self.module._LB_GETCURSEL, 0, 0)

	def filter_field(self):
		"""Returns the edit box of the field of the tab "Window filter": a combo box."""
		edit = recorder.win32gui.FindWindowEx(self.item(self.module.IDC_FILTER_INPUT), 0, "Edit", None)
		assert edit, "The field of the tab 'Window filter' has no edit box."
		return edit

	def is_enabled(self, control_id):
		return bool(recorder.win32gui.IsWindowEnabled(self.item(control_id)))

	@staticmethod
	def post_keys(hwnd, text="", key=None):
		"""Types a text in a control, then presses a key: the messages are processed like the keys of the keyboard."""
		for character in text:
			recorder.win32gui.PostMessage(hwnd, 0x0102, ord(character), 1)  # WM_CHAR
		if key is not None:
			recorder.win32gui.PostMessage(hwnd, 0x0100, key, 1)  # WM_KEYDOWN
			recorder.win32gui.PostMessage(hwnd, 0x0101, key, 0xC0000001)  # WM_KEYUP

	@property
	def folder(self):
		return recorder.win32gui.GetWindowText(self.item(self.module.IDC_FOLDER_EDIT))

	@folder.setter
	def folder(self, text):
		recorder.win32gui.SetWindowText(self.item(self.module.IDC_FOLDER_EDIT), text)

	def close(self, button_id):
		"""Presses the OK or the Cancel button, and returns what SettingsWindow.show returns."""
		self.click(button_id)
		self.thread.join(20)
		assert not self.thread.is_alive(), "The Settings window is not closed."
		return self.returned


@_windows_only
def test_settings_window_displays_the_settings(tmp_path):
	"""Tests that the Settings window displays the settings, and that the options not implemented yet are disabled."""
	window = _DisplayedSettingsWindow(Settings(str(tmp_path), relative_coordinates=False, menu_click=True))
	try:
		assert window.folder == str(tmp_path)
		assert (window.is_checked("relative_coordinates"), window.is_checked("menu_click")) == (False, True)
		for name in ("set_text", "set_combobox"):
			assert not recorder.win32gui.IsWindowEnabled(window.check_box(name))
		assert recorder.win32gui.GetWindowText(window.window.hwnd) == window.module.TITLE
	finally:
		assert window.close(2) is None  # IDCANCEL


@_windows_only
def test_settings_window_grays_the_code_of_the_options_that_are_not_checked(tmp_path):
	"""
	Tests that the code sample of an option is gray when the option is not checked, like the code of the options that
	are not implemented yet, and that it changes with a click on the check box of the option.
	"""
	window = _DisplayedSettingsWindow(Settings(str(tmp_path), relative_coordinates=False, menu_click=True))
	try:
		module = window.module
		gray = (module._windows_functions().GetSysColor(module._COLOR_GRAYTEXT), module._rgb(236, 236, 236))
		normal = (module._rgb(51, 51, 51), module._rgb(230, 230, 230))
		names = [option.name for option in module._CODE_OPTIONS]
		assert [window.code_colors(name) for name in names] == [gray, normal, gray, gray]
		for name in ("relative_coordinates", "menu_click"):
			window.toggle(name)
		assert [window.code_colors(name) for name in names] == [normal, gray, gray, gray]
	finally:
		assert window.close(2) is None  # IDCANCEL


@_windows_only
def test_settings_window_ok_gives_the_new_settings(tmp_path):
	"""Tests that the OK button gives the new settings to on_ok, and creates the output folder."""
	given_settings = []
	window = _DisplayedSettingsWindow(Settings(menu_click=True), on_ok=given_settings.append)
	assert window.folder == str(DEFAULT_OUTPUT_FOLDER)  # the default folder is displayed
	window.check("relative_coordinates", True)
	window.check("menu_click", False)
	window.folder = str(tmp_path / "new folder")
	new_settings = window.close(1)  # IDOK
	assert new_settings == Settings(str(tmp_path / "new folder"), relative_coordinates=True, menu_click=False)
	assert given_settings == [new_settings]
	assert (tmp_path / "new folder").is_dir()


@_windows_only
def test_settings_window_cancel_does_not_give_the_settings(tmp_path):
	"""Tests that the Cancel button closes the window without giving the settings."""
	given_settings = []
	window = _DisplayedSettingsWindow(Settings(), on_ok=given_settings.append)
	window.check("menu_click", True)
	assert window.close(2) is None  # IDCANCEL
	assert given_settings == []


@_windows_only
def test_settings_window_default_button(tmp_path):
	"""Tests that the Default button displays the default output folder."""
	window = _DisplayedSettingsWindow(Settings(str(tmp_path)))
	window.click(window.module.IDC_DEFAULT)
	assert window.folder == str(DEFAULT_OUTPUT_FOLDER)
	assert window.close(2) is None


def _error_messages(window):
	"""Returns the error messages displayed by the Settings window: the other dialog boxes of its thread."""
	thread_id = recorder.win32process.GetWindowThreadProcessId(window.window.hwnd)[0]
	messages = []

	def add_error_message(hwnd, extra):
		# A dialog box is visible once its controls are created
		if hwnd != window.window.hwnd and recorder.win32gui.GetClassName(hwnd) == "#32770" and \
				recorder.win32gui.IsWindowVisible(hwnd):
			messages.append(hwnd)
		return True

	recorder.win32gui.EnumThreadWindows(thread_id, add_error_message, None)
	return messages


@_windows_only
def test_settings_window_stays_open_when_the_settings_cannot_be_saved(monkeypatch, tmp_path):
	"""
	Tests that an error of on_ok is displayed in a task dialog of Windows, with the icon error.ico, and that the window
	stays open.
	"""
	from pywinauto_recorder import settings_window
	win = settings_window._windows_functions()
	assert hasattr(win, "TaskDialogIndirect"), "The version 6 of the common controls is not loaded."
	task_dialog_indirect = win.TaskDialogIndirect
	task_dialogs, results = [], []

	def displayed_task_dialog(config, *args):
		fields = config.contents
		error_icon = bool(fields.dwFlags & settings_window._TDF_USE_HICON_MAIN and fields.hMainIcon)
		task_dialogs.append((fields.pszWindowTitle, fields.pszMainInstruction, fields.pszContent, error_icon))
		results.append(task_dialog_indirect(config, *args))
		return results[-1]

	monkeypatch.setattr(win, "TaskDialogIndirect", displayed_task_dialog)

	def on_ok(settings):
		raise OSError("The disk is full.")

	window = _DisplayedSettingsWindow(Settings(str(tmp_path)), on_ok=on_ok)
	window.click(1, wait=False)  # IDOK: the error is displayed in the thread of the window
	deadline = time.time() + 20
	while not _error_messages(window):
		assert time.time() < deadline, "The error is not displayed."
		time.sleep(0.05)
	assert task_dialogs == [(settings_window.TITLE, "The settings cannot be saved", "The disk is full.", True)]
	task_dialog, = _error_messages(window)
	recorder.win32gui.PostMessage(task_dialog, 0x0466, 1, 0)  # TDM_CLICK_BUTTON: the OK button (IDOK) is pressed
	deadline = time.time() + 20
	while _error_messages(window) or not results:
		assert time.time() < deadline, "The error is not closed."
		time.sleep(0.05)
	assert results == [0]  # S_OK: the task dialog has been displayed
	assert window.thread.is_alive()
	assert window.close(2) is None


@_windows_only
def test_settings_window_has_the_tabs_general_and_keyboard_shortcuts(tmp_path):
	"""Tests the tabs of the Settings window: a click on a tab displays its page."""
	window = _DisplayedSettingsWindow(Settings(str(tmp_path)))
	try:
		module = window.module
		assert recorder.win32gui.SendMessage(window.tabs, module._TCM_GETITEMCOUNT, 0, 0) == 4
		titles = []
		for index in range(4):
			buffer = ctypes.create_unicode_buffer(64)
			item = module._TCITEMW(mask=module._TCIF_TEXT, pszText=ctypes.cast(buffer, ctypes.c_wchar_p), cchTextMax=64)
			recorder.win32gui.SendMessage(window.tabs, 0x133C, index, ctypes.addressof(item))  # TCM_GETITEMW
			titles.append(buffer.value)
		assert titles == ["General", "Keyboard shortcuts", "Colors", "Window filter"]
		assert recorder.win32gui.SendMessage(window.tabs, 0x1302, 0, 0) == 0  # TCM_GETIMAGELIST: no icon in the tabs
		for icon_id in (
				module.IDC_CODE_ICON, module.IDC_FOLDER_ICON, module.IDC_SHORTCUTS_ICON, module.IDC_COLORS_ICON,
				module.IDC_FILTER_ICON):
			assert recorder.win32gui.SendMessage(window.item(icon_id), 0x0171, 0, 0), icon_id  # STM_GETICON
		item_rect = module._RECT()
		recorder.win32gui.SendMessage(window.tabs, 0x130A, 0, ctypes.addressof(item_rect))  # TCM_GETITEMRECT
		tabs_left, tabs_top = recorder.win32gui.ClientToScreen(window.tabs, (0, 0))
		for page in window.window.pages:  # the pages are below the tabs: a click on a tab selects it
			assert recorder.win32gui.GetWindowRect(page)[1] >= tabs_top + item_rect.bottom
		def visible_pages():
			return [index for index in range(3) if window.page_is_visible(index)]

		assert (window.selected_tab, visible_pages()) == (0, [0])
		window.select_tab(1)
		assert (window.selected_tab, visible_pages()) == (1, [1])
		window.select_tab(2)
		assert (window.selected_tab, visible_pages()) == (2, [2])
		window.select_tab(0)
		assert visible_pages() == [0]
	finally:
		assert window.close(2) is None


@_windows_only
def test_settings_window_displays_the_keyboard_shortcuts(tmp_path):
	"""Tests that the Settings window displays the keyboard shortcuts, and that its Default button restores them."""
	settings = Settings(str(tmp_path))
	settings.keyboard_shortcuts.update(record="F9", smart_mode="", copy_code="CTRL+NUM 5")
	window = _DisplayedSettingsWindow(settings)
	assert [window.shortcut(action.name) for action in keyboard_shortcuts.ACTIONS] == [
		"F9", "", "CTRL+SHIFT+D", "CTRL+NUM 5", "CTRL+ALT+W"]
	window.click(window.module.IDC_SHORTCUTS_DEFAULT)
	assert [window.shortcut(action.name) for action in keyboard_shortcuts.ACTIONS] == [
		"CTRL+ALT+R", "CTRL+ALT+S", "CTRL+SHIFT+D", "CTRL+SHIFT+F", "CTRL+ALT+W"]
	assert window.close(1).keyboard_shortcuts == DEFAULT_SHORTCUTS  # IDOK


@_windows_only
def test_settings_window_ok_gives_the_new_keyboard_shortcuts(tmp_path):
	"""Tests that the OK button gives the keyboard shortcuts typed in the hotkey controls, even an empty one."""
	given_settings = []
	window = _DisplayedSettingsWindow(Settings(str(tmp_path)), on_ok=given_settings.append)
	window.select_tab(1)
	window.type_shortcut("record", parse_shortcut("CTRL+ALT+PAGE UP"))
	window.type_shortcut("smart_mode", None)
	window.type_shortcut("copy_code", parse_shortcut("SHIFT+F2"))
	new_settings = window.close(1)  # IDOK
	assert new_settings.keyboard_shortcuts == dict(
		record="CTRL+ALT+PAGE UP", smart_mode="", element_info="CTRL+SHIFT+D", copy_code="SHIFT+F2",
		backend="CTRL+ALT+W")
	assert given_settings == [new_settings]


@_windows_only
@pytest.mark.parametrize("action, shortcut, instruction", [
	("smart_mode", "CTRL+ALT+R", "Several actions have the same keyboard shortcut"),
	("element_info", "SHIFT+A", 'The keyboard shortcut of "Display / hide element information" is not allowed'),
	("record", 0xBA | 0x06 << 8, 'The keyboard shortcut of "Start / stop recording" cannot be used'),  # CTRL+ALT+;
])
def test_settings_window_refuses_the_wrong_keyboard_shortcuts(monkeypatch, tmp_path, action, shortcut, instruction):
	"""
	Tests that a keyboard shortcut of several actions, without CTRL or ALT, or with a key whose name depends on the
	keyboard layout, is refused: the error is displayed, and the tab "Keyboard shortcuts" is selected.
	"""
	from pywinauto_recorder import settings_window
	errors = []
	monkeypatch.setattr(settings_window, "show_error", lambda owner, instruction, details, *args: errors.append(
		(owner, instruction)))
	given_settings = []
	window = _DisplayedSettingsWindow(Settings(str(tmp_path)), on_ok=given_settings.append)
	if isinstance(shortcut, int):
		recorder.win32gui.SendMessage(window.hotkey(action), window.module._HKM_SETHOTKEY, shortcut, 0)
	else:
		key, modifiers = shortcut.split("+")[-1], shortcut.split("+")[:-1]
		window.type_shortcut(action, keyboard_shortcuts.Shortcut(frozenset(modifiers), key))
	window.click(1)  # IDOK
	assert errors == [(window.window.hwnd, instruction)]
	assert window.thread.is_alive() and given_settings == []
	assert (window.selected_tab, window.page_is_visible(1)) == (1, True)
	assert window.close(2) is None


@_windows_only
def test_settings_window_displays_the_colors(tmp_path):
	"""
	Tests that the tab "Colors" displays the colors and the transparencies of the settings, and that its Default button
	gives back the default ones. Each button displays a rectangle of its color, as large as the inside of the button,
	without the code of the color: its text, not displayed, is the label of its color.
	"""
	settings = Settings(str(tmp_path))
	settings.colors.update(unique_element=(1, 2, 3), parent_outline=(255, 255, 255))
	settings.transparencies.update(frames=25)
	window = _DisplayedSettingsWindow(settings)
	window.select_tab(2)
	assert [window.color(color.name) for color in recorder_colors.COLORS] == [
		(1, 2, 3), (255, 200, 0), (0, 0, 255), (255, 0, 0), (0, 0, 255), (255, 255, 255)]
	assert (window.transparency("frames"), window.transparency("information")) == ((25, "25 %"), (0, "0 %"))
	module = window.module
	for row in module._COLOR_ROWS:
		button = window.item(row.button_id)
		left, top, right, bottom = recorder.win32gui.GetClientRect(button)
		margin_x, margin_y = (module._scaled(margin, module._window_dpi(button)) for margin in module._SWATCH_MARGINS)
		assert window.swatch(row.color.name)[1] == (right - left - 2 * margin_x, bottom - top - 2 * margin_y)
		assert recorder.win32gui.GetWindowText(button) == row.color.label
		assert recorder.win32gui.GetWindowLong(button, -16) & 0x0080  # GWL_STYLE, BS_BITMAP: the text is not displayed
	window.click(module.IDC_COLORS_DEFAULT)
	assert [window.color(color.name) for color in recorder_colors.COLORS] == [
		color.default for color in recorder_colors.COLORS]
	assert (window.transparency("frames"), window.transparency("information")) == ((40, "40 %"), (0, "0 %"))
	new_settings = window.close(1)  # IDOK
	assert (new_settings.colors, new_settings.transparencies) == (
		recorder_colors.DEFAULT_COLORS, recorder_colors.DEFAULT_TRANSPARENCIES)


@_windows_only
def test_settings_window_ok_gives_the_new_colors(monkeypatch, tmp_path):
	"""
	Tests that a color chosen in the 'Color' dialog box of Windows, and a transparency changed with its trackbar, are
	given by the OK button. A cancelled 'Color' dialog box does not change the color.
	"""
	from pywinauto_recorder import settings_window
	chosen = []

	def choose_color(owner, color):
		chosen.append((owner, color))
		return (10, 20, 30) if len(chosen) == 1 else None  # the second 'Color' dialog box is cancelled

	monkeypatch.setattr(settings_window, "choose_color", choose_color)
	given_settings = []
	window = _DisplayedSettingsWindow(Settings(str(tmp_path)), on_ok=given_settings.append)
	window.select_tab(2)
	for name in ("same_path_elements", "same_path_elements"):
		window.click(window.color_row(name).button_id)
	assert chosen == [(window.window.hwnd, (255, 0, 0)), (window.window.hwnd, (10, 20, 30))]
	assert window.color("same_path_elements") == (10, 20, 30)
	window.move_trackbar("information", 70)
	assert window.transparency("information") == (70, "70 %")
	new_settings = window.close(1)  # IDOK
	assert new_settings.colors == dict(recorder_colors.DEFAULT_COLORS, same_path_elements=(10, 20, 30))
	assert new_settings.transparencies == dict(frames=40, information=70)
	assert given_settings == [new_settings]


@_windows_only
def test_settings_window_help_of_the_tabs(monkeypatch, tmp_path):
	"""
	Tests that the Help button opens the section of the documentation of the selected tab, like "Colors" when the tab
	"Colors" is selected.
	"""
	from pywinauto_recorder import settings_window
	opened_urls = []
	monkeypatch.setattr(settings_window.webbrowser, "open", opened_urls.append)
	window = _DisplayedSettingsWindow(Settings(str(tmp_path)))
	try:
		for tab in (0, 1, 2, 3):
			window.select_tab(tab)
			window.click(settings_window.IDC_HELP)
	finally:
		assert window.close(2) is None
	assert opened_urls == [
		settings_window.HELP_URL, settings_window.HELP_URL_KEYBOARD_SHORTCUTS, settings_window.HELP_URL_COLORS,
		settings_window.HELP_URL_WINDOW_FILTER]
	assert settings_window.HELP_URL_COLORS.endswith("pywinauto_recorder_exe.html#colors")
	assert settings_window.HELP_URL_WINDOW_FILTER.endswith("pywinauto_recorder_exe.html#window-filter")


def _wait_until(condition, timeout=10):
	"""Waits until a condition is true: the messages posted to a window are processed by its thread."""
	deadline = time.time() + timeout
	while not condition():
		assert time.time() < deadline, "The condition is still false."
		time.sleep(0.05)


@_windows_only
def test_settings_window_displays_the_window_filtering(tmp_path):
	"""
	Tests that the tab "Window filter" displays the mode and the list of the mode, that the list of each mode is kept
	when the other mode is chosen, and that Default gives back all the windows, with empty lists.
	"""
	settings = Settings(
		str(tmp_path), window_filtering_mode="admit_windows", admit_windows=["Notepad"],
		ignore_windows=["Google Chrome", "Program Manager"])
	window = _DisplayedSettingsWindow(settings)
	module = window.module
	try:
		window.select_tab(3)
		assert window.page_is_visible(3)
		list_label = window.item(module.IDC_FILTER_LIST_LABEL)
		assert (window.filter_mode(), window.filter_texts()) == ("admit_windows", ["Notepad"])
		assert recorder.win32gui.GetWindowText(list_label) == "Windows taken into account:"
		# Nothing is typed in the field and no text is selected in the list
		assert not window.is_enabled(module.IDC_FILTER_ADD) and not window.is_enabled(module.IDC_FILTER_REMOVE)
		window.choose_filter_mode("ignore_windows")
		assert (window.filter_mode(), window.filter_texts()) == ("ignore_windows", ["Google Chrome", "Program Manager"])
		assert recorder.win32gui.GetWindowText(list_label) == "Windows not taken into account:"
		window.choose_filter_mode("admit_windows")
		assert window.filter_texts() == ["Notepad"]
		window.click(module.IDC_FILTER_DEFAULT)
		assert (window.filter_mode(), window.filter_texts()) == ("ignore_windows", [])
		window.choose_filter_mode("admit_windows")
		assert window.filter_texts() == []
		window.choose_filter_mode("ignore_windows")
	except BaseException:
		window.close(2)
		raise
	new_settings = window.close(1)  # IDOK
	assert (new_settings.window_filtering_mode, new_settings.admit_windows, new_settings.ignore_windows) == (
		"ignore_windows", [], [])


@_windows_only
def test_settings_window_adds_the_typed_texts_and_removes_them(tmp_path):
	"""
	Tests the list of the tab "Window filter": a text typed in the field is added by ENTER, which does not press the OK
	button, or by the button Add, without duplicates; DELETE and the button Remove remove the selected text. The OK
	button gives the lists.
	"""
	window = _DisplayedSettingsWindow(Settings(str(tmp_path), ignore_windows=["Google Chrome"]))
	module = window.module
	try:
		window.select_tab(3)
		field, combo_box = window.filter_field(), window.item(module.IDC_FILTER_INPUT)
		window.post_keys(field, "  Notepad ")
		_wait_until(lambda: recorder.win32gui.GetWindowText(combo_box) == "  Notepad ")
		assert window.is_enabled(module.IDC_FILTER_ADD)
		window.post_keys(field, key=0x0D)  # VK_RETURN
		_wait_until(lambda: window.filter_texts() == ["Google Chrome", "Notepad"])
		assert window.thread.is_alive()  # ENTER did not press the OK button
		assert recorder.win32gui.GetWindowText(combo_box) == "" and not window.is_enabled(module.IDC_FILTER_ADD)
		assert window.selected_filter_text() == 1 and window.is_enabled(module.IDC_FILTER_REMOVE)
		for text in ("Google Chrome", "Paint"):  # a text of the list is not added again
			recorder.win32gui.SetWindowText(combo_box, text)
			window.click(module.IDC_FILTER_ADD)
		assert window.filter_texts() == ["Google Chrome", "Notepad", "Paint"]
		window.post_keys(window.item(module.IDC_FILTER_LIST), key=0x2E)  # VK_DELETE removes Paint
		_wait_until(lambda: window.filter_texts() == ["Google Chrome", "Notepad"])
		assert window.selected_filter_text() == 1  # the next text, or the last one
		window.click(module.IDC_FILTER_REMOVE)
		assert window.filter_texts() == ["Google Chrome"] and window.selected_filter_text() == 0
		window.choose_filter_mode("admit_windows")
		recorder.win32gui.SetWindowText(combo_box, "Calculator")
		window.click(module.IDC_FILTER_ADD)
		assert window.filter_texts() == ["Calculator"]
	except BaseException:
		window.close(2)
		raise
	new_settings = window.close(1)  # IDOK
	assert (new_settings.window_filtering_mode, new_settings.admit_windows, new_settings.ignore_windows) == (
		"admit_windows", ["Calculator"], ["Google Chrome"])


@_windows_only
def test_settings_window_refuses_only_these_windows_with_an_empty_list(monkeypatch, tmp_path):
	"""
	Tests that "Only these windows" with an empty list is refused, because no element could be found: the error is
	displayed, and the tab "Window filter" is selected.
	"""
	from pywinauto_recorder import settings_window
	errors = []
	monkeypatch.setattr(settings_window, "show_error", lambda owner, instruction, details, *args: errors.append(
		(owner, instruction)))
	given_settings = []
	window = _DisplayedSettingsWindow(
		Settings(str(tmp_path), window_filtering_mode="admit_windows", admit_windows=["Notepad"]),
		on_ok=given_settings.append)
	try:
		window.select_tab(3)
		window.click(settings_window.IDC_FILTER_DEFAULT)
		window.choose_filter_mode("admit_windows")
		window.select_tab(0)
		window.click(1)  # IDOK
		assert errors == [(window.window.hwnd, "No window is taken into account")]
		assert window.thread.is_alive() and given_settings == []
		assert (window.selected_tab, window.page_is_visible(3)) == (3, True)
	finally:
		assert window.close(2) is None


@_windows_only
def test_settings_window_proposes_the_open_windows(tmp_path):
	"""
	Tests that the list of the field of the tab "Window filter" has the titles of the open windows, without the windows
	of Pywinauto Recorder, and that a title chosen in it is added to the list.
	"""
	import subprocess
	title = "Window of the test of the window filter " + str(os.getpid())
	code = (
		"import tkinter; root = tkinter.Tk(); root.title(%r); root.after(60000, root.destroy); root.mainloop()" % title)
	process = subprocess.Popen([sys.executable, "-c", code])
	try:
		_wait_for_window(None, title)
		window = _DisplayedSettingsWindow(Settings(str(tmp_path)))
		module = window.module
		win = module._windows_functions()
		try:
			window.select_tab(3)
			combo_box = window.item(module.IDC_FILTER_INPUT)
			recorder.win32gui.SendMessage(combo_box, 0x014F, 1, 0)  # CB_SHOWDROPDOWN: the list is filled
			recorder.win32gui.SendMessage(combo_box, 0x014F, 0, 0)
			titles = []
			for index in range(win.SendMessageW(combo_box, 0x0146, 0, 0)):  # CB_GETCOUNT
				length = win.SendMessageW(combo_box, module._CB_GETLBTEXTLEN, index, 0)
				buffer = ctypes.create_unicode_buffer(length + 1)
				win.SendMessageW(combo_box, module._CB_GETLBTEXT, index, ctypes.addressof(buffer))
				titles.append(buffer.value)
			assert title in titles and module.TITLE not in titles
			assert titles == sorted(titles, key=lambda text: (text.casefold(), text))
			# The title is chosen in the list of the field
			recorder.win32gui.SendMessage(combo_box, 0x014E, titles.index(title), 0)  # CB_SETCURSEL
			recorder.win32gui.SendMessage(
				recorder.win32gui.GetParent(combo_box), 0x0111, module.IDC_FILTER_INPUT | (module._CBN_SELCHANGE << 16),
				combo_box)
			assert window.is_enabled(module.IDC_FILTER_ADD)
			window.click(module.IDC_FILTER_ADD)
			assert window.filter_texts() == [title]
		finally:
			assert window.close(2) is None
	finally:
		process.kill()
		process.wait(10)


@_windows_only
def test_choose_color_returns_the_color_of_the_color_dialog_box():
	"""
	Tests the 'Color' dialog box of Windows: it is displayed with the color given, its OK button gives the color typed in
	its fields of red, green and blue, and its Cancel button gives None.
	"""
	from pywinauto_recorder import settings_window
	win32gui = recorder.win32gui
	results = []

	def color_dialog(thread_id):
		deadline = time.time() + 20
		while time.time() < deadline:
			found = []
			win32gui.EnumThreadWindows(
				thread_id, lambda hwnd, extra: found.append(hwnd) if win32gui.GetClassName(hwnd) == "#32770" else None,
				None)
			if found and win32gui.IsWindowVisible(found[0]):
				return found[0]
			time.sleep(0.1)
		raise AssertionError("The 'Color' dialog box is not displayed.")

	for color, typed in (((255, 200, 0), (12, 34, 56)), ((1, 2, 3), None)):
		thread = threading.Thread(target=lambda color=color: results.append(settings_window.choose_color(None, color)))
		thread.start()
		dialog = color_dialog(thread.native_id)
		fields = [win32gui.GetDlgItem(dialog, control_id) for control_id in (706, 707, 708)]  # COLOR_RED, GREEN, BLUE
		assert [int(win32gui.GetWindowText(field)) for field in fields] == list(color)
		if typed:
			for field, value in zip(fields, typed):
				win32gui.SendMessage(field, 0x000C, 0, str(value))  # WM_SETTEXT
			win32gui.PostMessage(dialog, 0x0111, 1, 0)  # IDOK
		else:
			win32gui.PostMessage(dialog, 0x0111, 2, 0)  # IDCANCEL
		thread.join(20)
		assert not thread.is_alive(), "The 'Color' dialog box is not closed."
	assert results == [(12, 34, 56), None]


@_windows_only
def test_ctrl_tab_selects_the_next_tab(monkeypatch, tmp_path):
	"""Tests that CTRL+TAB and CTRL+PAGE DOWN select the next tab, and CTRL+SHIFT+TAB the previous one."""
	from pywinauto_recorder import settings_window
	pressed = {0x11}  # VK_CONTROL
	monkeypatch.setattr(
		settings_window._windows_functions(), "GetKeyState", lambda key: -128 if key in pressed else 0)
	window = _DisplayedSettingsWindow(Settings(str(tmp_path)))
	try:
		def key_down(hwnd, key):
			return window.window._filter_message(settings_window._MSG(hwnd=hwnd, message=0x0100, wParam=key))

		ok_button = window.item(1)
		assert key_down(ok_button, 0x09) and window.selected_tab == 1  # CTRL+TAB
		assert key_down(window.hotkey("record"), 0x09) and window.selected_tab == 2  # also in a hotkey control
		assert key_down(ok_button, 0x22) and window.selected_tab == 3  # CTRL+PAGE DOWN
		assert key_down(ok_button, 0x22) and window.selected_tab == 0  # after the last tab
		assert not key_down(window.hotkey("record"), 0x22)  # CTRL+PAGE DOWN can be typed in a hotkey control
		pressed.add(0x10)  # VK_SHIFT
		assert key_down(ok_button, 0x09) and window.selected_tab == 3  # CTRL+SHIFT+TAB, before the first tab
		assert [window.page_is_visible(index) for index in range(4)] == [False, False, False, True]
		pressed.clear()
		assert not key_down(ok_button, 0x09)  # TAB alone moves the focus
		alt_r = settings_window._MSG(hwnd=window.hotkey("record"), message=0x0106, wParam=ord("r"))  # WM_SYSCHAR
		assert window.window._filter_message(alt_r)  # ALT+R in a hotkey control is not the mnemonic of a button
		assert not window.window._filter_message(settings_window._MSG(hwnd=ok_button, message=0x0106, wParam=ord("h")))
	finally:
		assert window.close(2) is None


def test_uninitialize_com_processes_the_messages_before(monkeypatch):
	"""
	Tests that COM is uninitialized after the messages of the thread are processed during a delay: the tasks of the shell
	that display the folder of a dialog box closed at once call this thread. Before, they ended with errors.
	"""
	from pywinauto_recorder import settings_window
	calls = []
	monkeypatch.setattr(settings_window, "win32gui", types.SimpleNamespace(
		PumpWaitingMessages=lambda: calls.append("messages")))
	monkeypatch.setitem(sys.modules, "comtypes", types.SimpleNamespace(CoUninitialize=lambda: calls.append("end")))
	start = time.monotonic()
	settings_window.uninitialize_com(delay=0.2)
	assert time.monotonic() - start >= 0.2
	assert calls[-1] == "end" and calls.count("messages") >= 2 and calls.count("end") == 1
	calls.clear()
	settings_window.uninitialize_com(delay=0)
	assert calls == ["end"]
	assert settings_window.SHELL_TASKS_DELAY == 0.5


def _wait_for_window(class_name, title, timeout=20):
	"""Returns the handle of a window displayed within the timeout: its class and its title."""
	deadline = time.time() + timeout
	while time.time() < deadline:
		hwnd = recorder.win32gui.FindWindow(class_name, title)
		if hwnd and recorder.win32gui.IsWindowVisible(hwnd):
			return hwnd
		time.sleep(0.1)
	raise AssertionError("The window '" + title + "' is not displayed.")


@_windows_only
def test_choose_file_returns_the_file_chosen_in_the_open_dialog_box(tmp_path):
	"""
	Tests the 'Open' dialog box of "Start replaying a file": it has the title and the OK button given, and returns the
	chosen file, or None when it is cancelled. COM is initialized in its thread, in a single-threaded apartment.
	"""
	from pywinauto_recorder import settings_window
	script = tmp_path / "recorded.py"
	script.write_text("print('replayed')", encoding="utf-8")
	results = []

	def choose():
		com_initialized = settings_window.initialize_com()
		try:
			results.append(settings_window.choose_file(
				initial_folder=tmp_path, title="Python file to replay", ok_label="Replay"))
		finally:
			if com_initialized:
				# The dialog box is closed just after it is displayed: the tasks of the shell end before COM
				settings_window.uninitialize_com()

	win32gui = recorder.win32gui

	def descendants(hwnd, class_name, control_id=None):
		found = []
		win32gui.EnumChildWindows(hwnd, lambda child, extra: found.append(child) or True, None)
		return [child for child in found if win32gui.GetClassName(child) == class_name and (
			control_id is None or win32gui.GetDlgCtrlID(child) == control_id)]

	for chosen_file in (str(script), None):
		thread = threading.Thread(target=choose, daemon=True)
		thread.start()
		dialog = _wait_for_window("#32770", "Python file to replay")
		ok_button, = descendants(dialog, "Button", 1)  # IDOK
		assert win32gui.GetWindowText(ok_button).replace("&", "") == "Replay"
		if chosen_file:
			file_name, = descendants(dialog, "ComboBoxEx32", 0x047C)  # the combo box "File name:"
			edit = descendants(file_name, "Edit")[0]
			win32gui.SendMessage(edit, 0x00B1, 0, -1)  # EM_SETSEL: all the text
			win32gui.SendMessage(edit, 0x00C2, 1, chosen_file)  # EM_REPLACESEL: like typed with the keyboard
			win32gui.PostMessage(dialog, 0x0111, 1, ok_button)  # WM_COMMAND: the OK button is clicked
		else:
			win32gui.PostMessage(dialog, 0x0111, 2, 0)  # WM_COMMAND: IDCANCEL
		thread.join(20)
		assert not thread.is_alive(), "The 'Open' dialog box is not closed."
	assert results == [str(script), None]


@_windows_only
def test_open_settings_window_displays_one_window(tmp_path):
	"""Tests that "Settings..." brings the Settings window to the foreground when it is already displayed."""
	from pywinauto_recorder import settings_window
	window = settings_window.open_settings_window(Settings())
	try:
		deadline = time.time() + 20
		while not window.hwnd:
			assert time.time() < deadline, "The Settings window is not displayed."
			time.sleep(0.05)
		assert settings_window.open_settings_window(Settings()) is window
	finally:
		settings_window.close_settings_window()
		window.thread.join(20)
	assert not window.is_open()
