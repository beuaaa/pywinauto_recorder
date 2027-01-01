# -*- coding: utf-8 -*-
"""
The Qt server: a DLL loaded in a Qt 6 application, which reads and changes its widgets from the inside.

UI Automation gives the rows that a tree of Qt displays, but it can neither expand an item nor scroll the tree. When the
Player needs it (see qt_trees), it loads the Qt server in the application, and sends it requests through a named pipe.
The Recorder never loads it.

* The DLL is the one of injectlib, the library that pywinauto 1.0 uses for its backend 'qt6', compiled with Qt 6.5.3 (see
  qt6/README.txt): Qt is backward compatible, so the DLL works with Qt 6.5.3 and the later versions of Qt 6. The DLL of
  injectlib 0.0.3 is compiled with Qt 6.9.3, and cannot be loaded with the previous versions of Qt.
* The server serves one process at a time: the connection is only open during a 'with connection(...)' block, and a
  process that finds the server busy waits. A lock protects the connection from the other threads.
* The DLL stays loaded until the end of the application. It is loaded with the rights of the script: a script without
  administrator rights cannot load it in an application that has them.
"""

import contextlib
import json
import os
import sys
import threading
import time
import pywintypes
import win32api
import win32con
import win32event
import win32file
import win32pipe
import win32process
import winerror
from pywinauto.handleprops import is64bitprocess
from pywinauto.sysinfo import is_x64_Python


__all__ = ['QtServerError', 'QtServerUnavailable', 'connection']

_DLL_PATH = os.path.join(os.path.dirname(os.path.realpath(__file__)), 'qt6', 'qt6_srv.dll')
_MINIMUM_QT_VERSION = (6, 5, 3)
"""The version of Qt used to compile the DLL: it needs functions that the previous versions may not have."""
_VISUAL_CPP_FUNCTION = b'\0?applicationPid@QCoreApplication@@SA_JXZ\0'
"""
A function of Qt6Core.dll that the DLL calls, with the name that Visual C++ gives it: a Qt compiled with MinGW, or in a
namespace, has other names. Windows would display an error message in the application when it loads the DLL.
"""

_LOADING_TIMEOUT = 10.0
"""The maximum duration, in seconds, of the loading of the DLL in the application."""
_START_TIMEOUT = 30.0
"""The maximum duration, in seconds, of the start of the server: it waits until the application runs its event loop."""
_CONNECTION_TIMEOUT = 10.0
"""The maximum duration, in seconds, of the wait for a server that serves another process."""
_REPLY_TIMEOUT = 10.0
"""The maximum duration, in seconds, of the wait for a reply: the application replies between two events."""
_ACTIVE_WAIT = 0.005
"""The duration, in seconds, of the wait for a reply without pause: most of the replies come in less than 1 ms."""
_READ_SIZE = 64 * 1024

INVALID_VALUE = 7
"""The status of the reply to a request for an item that does not exist."""


class QtServerError(RuntimeError):
	"""The Qt server of an application cannot be used for now, or its reply to a request is an error."""

	def __init__(self, message, status=None):
		super().__init__(message)
		self.status = status
		"""The status of the reply, like INVALID_VALUE, or None if there is no reply."""


class QtServerUnavailable(QtServerError, ValueError):
	"""The Qt server cannot be loaded in the application: another version of Qt, a 32-bit application..."""


def _modules(pid):
	"""Returns the paths of the DLLs loaded in a process, by their file name in lower case."""
	process = win32api.OpenProcess(win32con.PROCESS_QUERY_INFORMATION | win32con.PROCESS_VM_READ, False, pid)
	paths = {}
	for module in win32process.EnumProcessModulesEx(process, win32process.LIST_MODULES_ALL):
		try:
			path = win32process.GetModuleFileNameEx(process, module)
		except pywintypes.error:
			continue  # unloaded in the meantime
		paths[os.path.basename(path).lower()] = path
	return paths


def _check_qt(modules):
	"""
	Checks that the DLL can be loaded in an application.

	:param modules: The DLLs of the application (see _modules)
	:raises QtServerUnavailable: if the application does not have a version of Qt that the DLL can use
	"""
	path = modules.get('qt6core.dll')
	if path is None:
		raise QtServerUnavailable("The application does not use the DLLs of Qt 6.")
	version = win32api.GetFileVersionInfo(path, '\\')
	version = (version['FileVersionMS'] >> 16, version['FileVersionMS'] & 0xFFFF, version['FileVersionLS'] >> 16)
	if version < _MINIMUM_QT_VERSION:
		raise QtServerUnavailable(
			"The application uses Qt " + ".".join(map(str, version)) + ", and the Qt server needs Qt " +
			".".join(map(str, _MINIMUM_QT_VERSION)) + " or later.")
	with open(path, 'rb') as dll:
		if _VISUAL_CPP_FUNCTION not in dll.read():
			raise QtServerUnavailable("The application uses a Qt that is not compiled with Visual C++, or that has a namespace.")


def _load_library(pid, path):
	"""Loads a DLL in a process: a thread created in the process calls LoadLibraryW."""
	process = win32api.OpenProcess(
		win32con.PROCESS_CREATE_THREAD | win32con.PROCESS_QUERY_INFORMATION | win32con.PROCESS_VM_OPERATION |
		win32con.PROCESS_VM_READ | win32con.PROCESS_VM_WRITE, False, pid)
	argument = (path + '\0').encode('utf-16-le')
	address = win32process.VirtualAllocEx(
		process, 0, len(argument), win32con.MEM_COMMIT | win32con.MEM_RESERVE, win32con.PAGE_READWRITE)
	win32process.WriteProcessMemory(process, address, argument)
	# Windows loads kernel32.dll at the same address in all the processes
	load_library = win32api.GetProcAddress(win32api.GetModuleHandle('kernel32.dll'), 'LoadLibraryW')
	thread, _ = win32process.CreateRemoteThread(process, None, 0, load_library, address, 0)
	if win32event.WaitForSingleObject(thread, int(_LOADING_TIMEOUT * 1000)) != win32event.WAIT_OBJECT_0:
		# The memory is not freed: the thread may still read it
		raise QtServerError("The Qt server is still not loaded in the application after " + str(_LOADING_TIMEOUT) + " s.")
	win32process.VirtualFreeEx(process, address, 0, win32con.MEM_RELEASE)


def _load_server(pid):
	"""
	Loads the DLL of the server in an application, unless it is already loaded.

	:raises QtServerUnavailable: if it cannot be loaded
	"""
	dll_name = os.path.basename(_DLL_PATH)
	try:
		if not is_x64_Python() or not is64bitprocess(pid):
			raise QtServerUnavailable("The Qt server needs a 64-bit application and a 64-bit Python.")
		modules = _modules(pid)
		if dll_name in modules:
			return  # loaded by a previous script, or by pywinauto
		_check_qt(modules)
		_load_library(pid, _DLL_PATH)
		if dll_name not in _modules(pid):
			raise QtServerUnavailable("Windows did not load the Qt server in the application (" + _DLL_PATH + ").")
	except pywintypes.error as error:
		message = "Windows refuses to load the Qt server in the application: " + error.strerror
		if error.winerror == winerror.ERROR_ACCESS_DENIED:
			message += " Run the script as administrator if the application runs as administrator."
		raise QtServerUnavailable(message) from error


class _Pipe(object):
	"""The connection with the Qt server of an application: the requests and the replies are messages in JSON."""

	def __init__(self, handle):
		self._handle = handle

	def request(self, action, **parameters):
		"""
		Sends a request to the server.

		:param action: The name of the request, like 'GetItems'
		:param parameters: The parameters of the request
		:return: The value of the reply
		:raises QtServerError: if the reply is an error, or if there is no reply
		"""
		message = json.dumps(dict(parameters, action=action)).encode('utf-8')
		try:
			win32file.WriteFile(self._handle, message)
			reply = json.loads(self._read_message().decode('utf-8'))
		except pywintypes.error as error:
			raise QtServerError("The Qt server does not answer any more: " + error.strerror) from error
		if reply['status_code'] != 0:
			raise QtServerError("The Qt server answers to " + action + ": " + str(reply.get('message')), reply['status_code'])
		return reply.get('value')

	def _read_message(self):
		"""
		Reads a reply up to its end: it can be longer than the buffer of the pipe. The reading never blocks: the server
		replies when the application has processed its current event.
		"""
		start, parts = time.perf_counter(), []
		while True:
			if not win32pipe.PeekNamedPipe(self._handle, 0)[1]:
				duration = time.perf_counter() - start
				if duration > _REPLY_TIMEOUT:
					raise QtServerError("The application has not answered for " + str(_REPLY_TIMEOUT) + " s: it is busy.")
				time.sleep(0 if duration < _ACTIVE_WAIT else 0.001)
				continue
			error, data = win32file.ReadFile(self._handle, _READ_SIZE)
			parts.append(data)
			if error != winerror.ERROR_MORE_DATA:
				return b''.join(parts)

	def close(self):
		"""Closes the connection: the server waits for the next process."""
		win32file.CloseHandle(self._handle)


def _release_pipe_of_pywinauto(pid):
	"""
	Closes the connection with the server that the backend 'qt6' of pywinauto keeps open in this process, if there is
	one: the server would be busy until the end of the process. This backend opens it again when it needs it.
	"""
	api = sys.modules.get('injectlib.api')
	if api is None:
		return
	pipes = getattr(api.ConnectionManager(), '_pipes', {})  # injectlib 0.0.3 has no function to close a connection
	pipe = pipes.pop(pid, None)
	if pipe is not None:
		with contextlib.suppress(Exception):
			pipe.close()


def _connect(pid):
	"""Connects to the server of an application, after having loaded its DLL if needed. Returns the _Pipe."""
	_release_pipe_of_pywinauto(pid)
	deadline = time.perf_counter() + _CONNECTION_TIMEOUT
	loaded = False
	while True:
		try:
			handle = win32file.CreateFile(
				r'\\.\pipe\process_' + str(pid), win32con.GENERIC_READ | win32con.GENERIC_WRITE, 0, None,
				win32con.OPEN_EXISTING, 0, None)
			win32pipe.SetNamedPipeHandleState(handle, win32pipe.PIPE_READMODE_MESSAGE, None, None)
			return _Pipe(handle)
		except pywintypes.error as error:
			if error.winerror == winerror.ERROR_PIPE_BUSY:
				reason = "another process is connected to it, like a Python console that uses the backend 'qt6' of pywinauto"
			elif error.winerror == winerror.ERROR_FILE_NOT_FOUND and not loaded:
				# The DLL is not loaded, or the server is between two connections
				_load_server(pid)
				loaded, deadline = True, time.perf_counter() + _START_TIMEOUT
				continue
			else:
				reason = error.strerror
			if time.perf_counter() > deadline:
				raise QtServerError("Cannot connect to the Qt server of the application: " + reason) from error
		time.sleep(0.01)


_lock = threading.RLock()
_connections = {}
"""The open connections, by process id: the nested 'with connection(...)' blocks use the same one."""


@contextlib.contextmanager
def connection(pid):
	"""
	Connects to the Qt server of an application during a with statement. The DLL of the server is loaded in the
	application if it is not.

	.. code-block:: python

		with connection(pid) as server:
			texts = server.request('GetItems', element_id=12)

	:param pid: The process id of the application
	:raises QtServerUnavailable: if the DLL cannot be loaded in the application
	:raises QtServerError: if the server does not answer
	"""
	with _lock:
		if pid in _connections:
			yield _connections[pid]
			return
		pipe = _connections[pid] = _connect(pid)
		try:
			yield pipe
		finally:
			del _connections[pid]
			pipe.close()
