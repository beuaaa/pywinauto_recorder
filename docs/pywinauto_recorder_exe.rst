Pywinauto_recorder for Windows
==============================

- "pywinauto_recorder.exe_" is a standalone application, it's the compiled version of "pywinauto_recorder.py" for 64-bit Windows.

.. _pywinauto_recorder.exe: https://github.com/beuaaa/pywinauto_recorder/releases/latest/download/Pywinauto_recorder_installer.exe

.. image:: https://raw.githubusercontent.com/beuaaa/pywinauto_recorder/master/Images/Download.png?sanitize=true
    :target: https://github.com/beuaaa/pywinauto_recorder/releases/latest/download/Pywinauto_recorder_installer.exe
    :width: 200 px
    :align: center
    :alt: Download installer

- "pywinauto_recorder.py_" is the main source, you will find the Python code downloading the github clone.

.. _pywinauto_recorder.py: https://github.com/beuaaa/pywinauto_recorder/archive/master.zip

.. image:: https://raw.githubusercontent.com/beuaaa/pywinauto_recorder/master/Images/Download.png?sanitize=true
    :target: https://github.com/beuaaa/pywinauto_recorder/archive/master.zip
    :width: 200 px
    :align: center
    :alt: Download GitHub clone

Usage
-----
- Double click on "pywinauto_recorder.exe_" or run "python.exe pywinauto_recorder.py_" to start the recorder.
  If you installed the pywinauto_recorder package with "pip install pywinauto-recorder", you can also run
  "pywinauto-recorder" or "python -m pywinauto_recorder".
- The recorder is started in display information mode, a tray  icon is added in the right-side of the Windows Taskbar.
- Press CTRL+SHIFT+f to copy the code that finds the element colored green or orange to the clipboard.
- Press CTRL+ALT+r to switch to "Record" mode.
- If the element below the mouse cursor can be uniquely identified, it will turn green or orange (see Colors_).
- You can then click or perform another action on the user interface and it will be recorded in the generated Python script.
  The left, middle and right buttons of the mouse are recorded, but not the other ones, like the button "back".
- Repeat this process performing a few actions on the user interface and when you're done press CTRL+ALT+r to end recording.
- The generated Python script is saved in the output folder, by default the "Pywinauto recorder" folder in your home
  folder (see Settings_), and copied in the clipboard.
- Click on "Quit" in the tray menu.
- To replay a Python script, you can drag and drop it to "pywinauto_recorder.exe_", or click on "Start replaying a
  file" in the tray menu and choose the script. "Start replaying clipboard" replays the code of the clipboard.

These keyboard shortcuts are the default ones: you can change them in the Settings window (see `Keyboard shortcuts`_).

.. raw:: html

    <div style="position: relative; padding-bottom: 56.25%; height: 0; overflow: hidden; max-width: 100%; height: auto; margin-bottom: 24px;">
        <iframe src="https://www.youtube.com/embed/GQiT5w4dzgE" frameborder="0" allowfullscreen style="position: absolute; top: 0; left: 0; width: 100%; height: 100%;"></iframe>
    </div>


Settings
--------
Click on "Settings..." in the tray menu to open the Settings window. Press OK to save and apply the settings.
The window has 4 tabs, "General", "Keyboard shortcuts", "Colors" and "Window filter": CTRL+TAB selects the next tab.
The tab "General" has:

- **Generated code**: how your actions are written in the recorded script. Under each option, the window displays the
  code that the option writes, in gray when the option is not checked.

  - "Position of the click in the element, in %" writes where you clicked in the element, otherwise the clicks are at the
    center of the elements: ``click("...||Button%(25.00,-50.00)")`` (see :doc:`element_paths`). The code copied with
    CTRL+SHIFT+f has this position too.
  - "Menu selection in one instruction" writes the clicks on the items of a menu in one
    :func:`~pywinauto_recorder.player.menu_click`: ``menu_click("File->Save As...")``.
  - "Text typed in an edit box in one instruction" (:func:`~pywinauto_recorder.player.set_text`) and "Combo box
    selection in one instruction" (:func:`~pywinauto_recorder.player.set_combobox`) are not implemented yet.
- **Output folder**: each recording is saved in a new file "recorded <date>.py" of this folder. "Browse..." chooses
  another folder, "Open" opens it in the Explorer, and "Default" gives back the default folder, "Pywinauto recorder" in
  your home folder. If the output folder cannot be written, on a disconnected drive for example, the script is saved in
  the default folder.

The settings are saved in the file "config.ini" of the "Pywinauto recorder" folder in your home folder, in the sections
``[output]``, ``[generated_code]``, ``[keyboard_shortcuts]``, ``[colors]`` and ``[window_filtering]``. The actions
done in the Settings window are not recorded.

Keyboard shortcuts
^^^^^^^^^^^^^^^^^^
The tab "Keyboard shortcuts" changes the keyboard shortcuts of Pywinauto Recorder. They work in all the applications.

=========================================  ============
Action                                     Default
=========================================  ============
Start / stop recording                     CTRL+ALT+R
Smart mode on / off                        CTRL+ALT+S
Display / hide element information         CTRL+SHIFT+D
Copy the code that finds the element       CTRL+SHIFT+F
Switch backend                             CTRL+ALT+W
=========================================  ============

- To change a keyboard shortcut, click in its field, then press the new keyboard shortcut. Backspace removes it: the
  action has no keyboard shortcut then. "Default" gives back the default keyboard shortcuts.
- CTRL or ALT is required, except with the function keys F1 to F24, so that the keys typed in the recorded applications
  do not start the actions of Pywinauto Recorder. A keyboard shortcut cannot start 2 actions.
- The key can be a letter, a digit, a function key, a navigation key (INSERT, DELETE, HOME, END, PAGE UP, PAGE DOWN and
  the arrow keys) or a key of the numeric keypad. The other keys, like the punctuation keys, depend on the keyboard
  layout.
- A keyboard shortcut is pressed with its modifier keys only: CTRL+ALT+SHIFT+R is not CTRL+ALT+R, and ALT GR+R is not
  CTRL+ALT+R.
- The keyboard shortcuts are written in the tray menu, and the main ones on the splash screen. They do nothing while
  the Settings window is in the foreground: you can type them in its fields.

In "config.ini", the keyboard shortcuts are written like ``record = CTRL+ALT+R``, and an empty value removes a keyboard
shortcut.

Colors
^^^^^^
The tab "Colors" changes the colors of the frames that Pywinauto Recorder draws around the elements, the colors of the
outlines of the element information, and their transparencies.

=========================  ===========  =================================================================================
Color                      Default      Frame or outline of
=========================  ===========  =================================================================================
Unique element             green        the element under the mouse cursor, when its path is unique
Element in an array        orange       the element under the mouse cursor, found with the ``[]`` operator
Reference element          blue         the element on the left that finds the element in an array, in Smart mode
Same path (not unique)     red          the other elements that have the path of the element under the mouse cursor
Element outline            blue         the element under the mouse cursor, when the element information is displayed
Common parent outline      magenta      its ancestor that it has in common with the previous element
=========================  ===========  =================================================================================

- Click on a color to choose another one in the "Color" dialog box of Windows. Its custom colors are the default colors
  of Pywinauto Recorder at first. "Default" gives back the default colors and transparencies.
- A transparency goes from 0 % (opaque) to 100 % (invisible). The transparency of the frames, 40 % by default, is also
  the transparency of the icons of the modes, at the top left of the screen. The element information, its outlines and
  its tooltip, is opaque by default.
- The previews on the right show the frames and the outlines on sample elements, with their transparency.
- White is drawn as #FFFFFE: pure white is the transparent color of the drawings.

In "config.ini", the colors are written like ``unique_element = #00FF00`` (red, green and blue, from 00 to FF), and the
transparencies like ``frames_transparency = 40``.

Window filter
^^^^^^^^^^^^^
The tab "Window filter" defines the windows taken into account, or not, to record and to replay: Pywinauto Recorder
searches the elements in the windows taken into account only.

- "All the windows, except these ones", the default, takes into account all the windows except the windows of the
  list. "Only these windows" takes into account the windows of the list only: its list cannot be empty. Each choice
  has its own list, kept when the other one is chosen.
- A window is in the list when its title contains one of the texts of the list, with the same uppercase and lowercase
  letters: ``Notepad`` is in the title "Untitled - Notepad".
- Type a text in the field "Window title contains", or choose the title of an open window in its list, then press ENTER
  or click on "Add". "Remove", or the DELETE key, removes the text selected in the list. "Default" gives back all the
  windows, with empty lists.
- Pywinauto Recorder does not find the elements of the other windows: it draws no frame around them, and the replayed
  scripts cannot use them. The window filtering is read when ``pywinauto_recorder`` is imported: it is also used by the
  scripts replayed outside Pywinauto Recorder, on this computer.

In "config.ini", the lists are written like the lists of Python::

    [window_filtering]
    mode = ignore_windows
    admit_windows = ['Notepad']
    ignore_windows = ['Google Chrome', 'Program Manager']

``mode`` is ``ignore_windows`` (all the windows, except the windows of ``ignore_windows``) or ``admit_windows`` (the
windows of ``admit_windows`` only). A wrong value is replaced by its default value, and the error is printed in the
console.


Trees of the Qt applications
----------------------------
The items of a tree of a Qt application, like the ones of a tree of files or of a list of objects, are recorded with the
argument ``item``, which gives their path in the tree (see :doc:`element_paths`):

.. code-block:: python

    with UIPath(u"My Qt application||Window"):
        with UIPath(u"Explorer||Window"):
            click(u"||Tree", item=r"*\Scene\Truck")

- The recorder colors the whole tree, and frames the item under the mouse cursor. Its tooltip gives the path of the item
  under the path of the tree.
- When the script is replayed, the player expands the parents of the item and scrolls the tree, if needed. To do it, it
  loads a DLL in the application, which the recorder never does (see :doc:`element_paths`).
- ``*`` is the root of a tree that has a single root, and ``#[n]`` distinguishes the items of the same name that have the
  same parent. A click on the button that expands an item, or on its check box, is written with its position in the item.
- The recorder first reads all the items that the tree displays. In the meantime, or if it lasts more than 3 s because
  the tree is very large or because the application is always busy, the items are recorded as elements, like
  ``||Tree->Truck||TreeItem``.


Backend win32
-------------
The recorder finds the elements with UI Automation, the backend ``"uia"`` of Pywinauto. Some classic applications show
more with the backend ``"win32"``, which reads the windows of Windows: the tree of the Device Manager, for example (see
:doc:`element_paths`). Click on "Switch backend to win32" in the tray menu, or press CTRL+ALT+W, to find and record
the elements with the backend ``"win32"``: the paths of the tooltip begin with ``win32::``. "Switch backend to uia", or
CTRL+ALT+W again, comes back to UI Automation. The name of the backend, "uia" or "win32", is always written in bold
next to the icons (see Icons_). Pywinauto Recorder always starts with UI Automation.

- The recorded script gives ``backend="win32"`` to the ``UIPath`` block of the window:

  .. code-block:: python

      with UIPath(u"Device Manager||MMCMainFrame", backend="win32"):
          with UIPath(u"||MDIClient->||MMCChildFrm"):
              click(u"||TreeView", item=r"*\Keyboards\Standard PS/2 Keyboard")

  A path outside the ``UIPath`` blocks, like the destination of a drag and drop in another window, ends with
  ``~Absolute_UIPath``, and the function gets ``backend="win32"`` too. If the backend is switched during the drag
  and drop, the path of the backend that is not the one of the blocks keeps the prefix ``win32::``, which gives its
  backend to the player.
- The items of a tree view are not windows: the recorder frames the item under the mouse cursor, and records it with
  the argument ``item``. The root of a tree view that has a single root, like the name of the computer in the Device
  Manager, is written ``*``: the script works on the other computers. ``#[n]`` distinguishes the items of the same
  text. A click on the button that expands an item, or on its check box, is written with its position in the item.
- The name of an edit box, of a combo box, of a date and time picker, of an IP address or of a status bar is its
  content, which changes: the recorder writes ``RegEx: .*`` instead, and distinguishes the edit boxes of the same
  window by their positions, ``#[y,x]``.
- The classes of windows whose name changes from one run of the application to the next are written without the part
  that changes: ``Afx`` for ``Afx:00400000:8:00010003:00000000:00000000`` (MFC), ``ATL`` for ``ATL:00007FF8A1B2C3D0``,
  ``HwndWrapper`` for the windows of WPF, and ``WindowsForms10.Window.8`` for
  ``WindowsForms10.Window.8.app.0.141b42a_r6_ad1``.
- The tooltip gives the class and the control id of the window under the mouse cursor, and the path of the item under
  the mouse cursor.
- The menus are not windows: record them with UI Automation, which writes
  :func:`~pywinauto_recorder.player.menu_click`.
- The items are read in the memory of the application: a 64-bit application needs a 64-bit Python, like
  pywinauto_recorder.exe.


Icons
-----
Some transparent icons are displayed at the top left of the screen:
 - an icon corresponds to Record/Stop mode. Press CTRL+ALT+r to switch.
 - a magnifying glass icon corresponds to Display information mode.
 - a bulb icon corresponds to Smart mode. Press CTRL+ALT+S to activate it.
 - a square gives the name of the backend that finds the elements, "uia" or "win32" (see `Backend win32`_). Press
   CTRL+ALT+W to switch.
 - another icon displays a green bar at each iteration of the loop. It allows you to see how fast the loop is running.

More explanations
^^^^^^^^^^^^^^^^^
The main of "Pywinauto recorder" is an infinite loop where at each iteration it:
 (1) finds the path of the element under the mouse cursor. The path is formed by the window_text and control_type pair of the element and all its ancestors.
 (2) searches for an unambiguous path, if found, it colors the element region green or orange.
 (3) records a user action in a file involving the last recognized unique path.

.. note::  To reflect the position of the mouse cursor as closely as possible, an offset is added to the user actions recorded in the generated Python script. This offset is proportional to the size of the element and relative to the center of the element.

If the path of the element under the mouse cursor is not ambiguous, the region of the element is colored green. Otherwise two strategies are used to try to disambiguate the path in the following order:
 (1) All elements having the same path are ordered in a 2D array. The path of the element region under the mouse cursor is disambiguated by adding a row index and a column index so that it is colored orange. The other element regions are colored red
 (2) When Smart mode is enabled, an element whose path is unambiguous is searched on the same line on the left, if found its region is colored blue and the element under the mouse cursor is colored orange.


How to compile pywinauto_recorder.exe
-------------------------------------
"pywinauto_recorder.exe" is compiled with Nuitka_ from "pywinauto_recorder.py" and the "pywinauto_recorder" package.
There is no list of Python files to maintain: Nuitka follows the imports. The script ``bin\Make_ALL.bat`` does the whole build:

1. Install Python 3.12 for 64-bit Windows from `python.org <https://www.python.org/downloads/windows/>`__: the script runs it with ``py -3.12``.
2. Download the `GitHub clone <https://github.com/beuaaa/pywinauto_recorder/archive/master.zip>`__ and unzip it, or run ``git clone https://github.com/beuaaa/pywinauto_recorder.git``.
3. Double click on ``bin\Make_ALL.bat``.

The script creates its own Python environment in ``bin\venv``, installs the dependencies and Nuitka in it, compiles the executable and creates its installer.
The first build takes longer because Nuitka downloads the MinGW64 C compiler, and NSIS (the tool that creates the installer) if it is not installed.
At the end, the ``bin`` folder contains:

- ``pywinauto_recorder.dist``: ``pywinauto_recorder.exe`` and all the files it needs. Python is not needed to run it, so this folder can be copied as is to another PC.
- ``Pywinauto_recorder_installer.exe``: the installer. It installs Pywinauto Recorder for the current user without administrator rights, by default in ``%LOCALAPPDATA%\Programs\Pywinauto recorder``, and offers shortcuts in the Start menu and on the desktop.

.. note::  To build with another version of Python, delete ``bin\venv`` and run the script from a command prompt after setting ``BUILD_PYTHON``, for example ``set BUILD_PYTHON=py -3.11``.

   Nuitka does not support MinGW64 with Python 3.13 or later: with these versions, install the Visual Studio Build Tools (2022 or later) and remove ``--mingw64`` from ``bin\Make_ALL.bat``.

.. _Nuitka: https://nuitka.net
