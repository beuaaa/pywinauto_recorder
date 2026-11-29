"""
Temporary script (not merged): how to end COM in a thread after the 'Open' dialog box of Windows. Each variant runs in
its own process, with faulthandler: the exceptions of Windows are printed, even when they are handled.
"""
import ctypes
import re
import subprocess
import sys
import threading
import time
from ctypes import wintypes
from pathlib import Path

TITLE = "Experiment"


def pump_messages(until, timeout):
	"""Processes the messages of the thread until until() is True, or until the timeout."""
	user32 = ctypes.windll.user32
	msg = wintypes.MSG()
	deadline = time.time() + timeout
	while not until() and time.time() < deadline:
		while user32.PeekMessageW(ctypes.byref(msg), None, 0, 0, 1):  # PM_REMOVE
			user32.TranslateMessage(ctypes.byref(msg))
			user32.DispatchMessageW(ctypes.byref(msg))
		user32.MsgWaitForMultipleObjects(0, None, False, 20, 0x04FF)  # QS_ALLINPUT
	return until()


def run_variant(variant, action, delay):
	import pywinauto  # noqa: F401 (the main thread is in the MTA, like in Pywinauto Recorder)
	import comtypes
	import win32gui
	from pywinauto_recorder import settings_window as sw
	folder = Path.home() / "Pywinauto recorder"
	folder.mkdir(parents=True, exist_ok=True)
	script = folder / "experiment.py"
	script.write_text("print('experiment')", encoding="utf-8")
	log = []

	def descendants(hwnd, class_name, control_id=None):
		found = []
		win32gui.EnumChildWindows(hwnd, lambda child, extra: found.append(child) or True, None)
		return [child for child in found if win32gui.GetClassName(child) == class_name and (
			control_id is None or win32gui.GetDlgCtrlID(child) == control_id)]

	def driver():
		deadline = time.time() + 20
		dialog = 0
		while not dialog and time.time() < deadline:
			dialog = win32gui.FindWindow("#32770", TITLE)
			time.sleep(0.1)
		time.sleep(delay)  # the dialog box displays the folder: the background tasks of the shell are started
		if action == "ok":
			file_name, = descendants(dialog, "ComboBoxEx32", 0x047C)
			edit = descendants(file_name, "Edit")[0]
			win32gui.SendMessage(edit, 0x00B1, 0, -1)
			win32gui.SendMessage(edit, 0x00C2, 1, str(script))
			win32gui.PostMessage(dialog, 0x0111, 1, 0)
		else:
			win32gui.PostMessage(dialog, 0x0111, 2, 0)

	def dialog_thread():
		start = time.time()
		initialized = sw.initialize_com()
		count = ctypes.c_long(0)
		thread_ref = ctypes.POINTER(comtypes.IUnknown)()
		shlwapi = ctypes.WinDLL("shlwapi")
		if variant == "thread_ref":
			result = shlwapi.SHCreateThreadRef(ctypes.byref(count), ctypes.byref(thread_ref))
			shlwapi.SHSetThreadRef(thread_ref)
			log.append(("SHCreateThreadRef", result, count.value))
		chosen = sw.choose_file(initial_folder=folder, title=TITLE, ok_label="Replay")
		log.append(("chosen", chosen, round(time.time() - start, 2)))
		if variant == "thread_ref":
			log.append(("count after the dialog", count.value))
			counts = [count.value]
			pump_messages(lambda: counts.append(count.value) or False, 0.5)
			log.append(("max count in 0.5 s", max(counts)))
			shlwapi.SHSetThreadRef(None)
			del thread_ref  # Release
			log.append(("count after release", count.value))
			ended = pump_messages(lambda: count.value <= 0, 15)
			log.append(("count", count.value, "ended", ended, round(time.time() - start, 2)))
		elif variant == "pump":
			pump_messages(lambda: False, 3)
		if variant != "no_uninitialize" and initialized:
			comtypes.CoUninitialize()
		log.append(("end of the thread", round(time.time() - start, 2)))

	threading.Thread(target=driver, daemon=True).start()
	thread = threading.Thread(target=dialog_thread)
	thread.start()
	thread.join(60)
	time.sleep(5)  # the background tasks of the shell
	print("LOG", log, flush=True)
	sys.exit(0)


def main():
	cases = [(variant, action, "0", "-X faulthandler") for variant in ("now", "pump", "thread_ref") for action in ("ok", "cancel")]
	cases += [("now", "ok", "0", ""), ("now", "ok", "0.5", "-X faulthandler"), ("now", "cancel", "0.5", "-X faulthandler")]
	for variant, action, delay, options in cases:
			for attempt in range(3):
				start = time.time()
				try:
					process = subprocess.run(
						[sys.executable] + options.split() + [__file__, variant, action, delay], capture_output=True,
						text=True, timeout=120)
					output, code = process.stdout + process.stderr, process.returncode
				except subprocess.TimeoutExpired as error:
					output, code = str(error.stdout) + str(error.stderr), "timeout"
				codes = re.findall(r"Windows fatal exception: ([^\n]+)", output)
				log_line = [line for line in output.splitlines() if line.startswith("LOG")]
				print("RESULT", variant, action, "delay", delay, options or "no faulthandler", attempt, "exit code:", code,
				      "duration:", round(time.time() - start, 1),
				      "exceptions:", sorted(set(codes)), len(codes), log_line, flush=True)


if __name__ == "__main__":
	if len(sys.argv) == 4:
		run_variant(sys.argv[1], sys.argv[2], float(sys.argv[3]))
	else:
		main()
