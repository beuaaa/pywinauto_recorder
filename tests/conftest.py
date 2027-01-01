import pytest
import pywinauto
import time
import warnings
import win32api
from pywinauto_recorder.core import Strategy
from pywinauto_recorder.player import find_cache_clear, PlayerSettings, RepairMode


@pytest.fixture(autouse=True)
def run_around_tests():
	# Code that will run before your test, for example:
	find_cache_clear()
	# A test function will be run at this point
	yield
	# Code that will run after your test, for example:
	print("find_cache_clear")


@pytest.fixture
def start_kill_app(request, monkeypatch):
	"""
	`start_kill_app` starts an application and kills it when the test is done.

	The applications change with the versions of Windows: when an element is not found any more, the message of the error
	suggests what to change in the test.
	
	:param request: The request with the application name for the application to start and to kill.
	"""
	monkeypatch.setattr(PlayerSettings, "repair_mode", RepairMode.suggest)
	app_name = request.param
	app = pywinauto.Application(backend="win32")
	app.start(app_name)
	time.sleep(2)
	yield app
	# 'app.connect' is needed by 'app.kill'
	time.sleep(2)  # Wait for the app to start because sometimes a process is spawned before the app is ready.
	# When the sleep duration is too short, 'app.connect' fails because of a spawned process with the same title.
	# Pywinauto 0.7.0 should be able to handle this without a sleep.
	app.connect(path=app_name, timeout=10, visible=True)
	with warnings.catch_warnings():
		# pywinauto 1.0.0b1 bug: Application.kill(soft=True) itself still calls
		# self.windows(visible_only=True). Ignore only this warning raised inside pywinauto,
		# pytest.ini keeps turning renamed keywords used by our own code into errors.
		warnings.filterwarnings(
			"ignore",
			message=r'\[pywinauto>=0\.7\.0\] Keyword is renamed: "visible_only=True" -> "visible=True"',
			category=DeprecationWarning)
		app.kill(soft=True)


@pytest.fixture
def wait_recorder_ready():
	def recorder_ready(recorder, path_end, sleep=0.3):
		start_time = time.time()
		while l_e_e := recorder.get_last_element_event():
			x, y = win32api.GetCursorPos()
			if l_e_e.rectangle.top < y < l_e_e.rectangle.bottom:
				if l_e_e.rectangle.left < x < l_e_e.rectangle.right:
					if l_e_e.strategy == Strategy.unique_path:
						if path_end in l_e_e.path:
							break
			time.sleep(0.1)
		duration = time.time() - start_time
		if duration < sleep:
			time.sleep(sleep - duration)
	return recorder_ready
