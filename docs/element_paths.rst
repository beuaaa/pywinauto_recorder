Element paths and UIPath
========================

The functions of the player that act on an element, like :func:`~pywinauto_recorder.player.find`,
:func:`~pywinauto_recorder.player.click` or :func:`~pywinauto_recorder.player.move`, identify it with a **path**: the
names and the control types of the element and of its ancestors, from its window. The recorder writes these paths in
the scripts. This page explains all the ways to identify an element with a path: to read a recorded script, to make it
more robust, or to write a script.

The path of an element
----------------------

A path is a list of **entries** joined by ``->``. An entry gives the name and the control type of an element, separated
by ``||``:

.. code-block:: python

    click("Calculator||Window->*->Number pad||Group->One||Button")

- The first entry is the window of the element: here the window named "Calculator", whose control type is "Window".
- The last entry is the element: here the button named "One".
- The entries between them are the ancestors of the element. Here ``*`` replaces some of them (see below).

The names and the control types are the ones of UI Automation, the accessibility technology used by Pywinauto: Button,
Edit, Text, Window, Pane, Group, List, ListItem, MenuItem, and so on. They are compared exactly, with the case and the
spaces:

- an entry without name, like ``||Pane``, designates an element whose name is empty;
- an entry without ``||``, like ``One``, designates an element that has this name, whatever its control type.

To see the path of an element, move the mouse cursor over it while Pywinauto recorder is in display information mode:
the tooltip displays its path. CTRL+SHIFT+f copies the code that finds this element to the clipboard. In a script, a path
is a Python string: the recorder writes the special characters of the names with a backslash, like ``\"`` for a quote or
``\t`` for a tab.

UIPath blocks
-------------

A ``UIPath`` block gives the beginning of the paths used inside it: these paths are relative to the path of the block.
The blocks can be nested. The recorder writes the window, and the part of the paths that the next actions have in
common, in ``UIPath`` blocks:

.. code-block:: python

    from pywinauto_recorder.player import UIPath, click, find

    with UIPath("Calculator||Window"):
        with UIPath("*->Number pad||Group"):
            click("One||Button")  # Calculator||Window->*->Number pad||Group->One||Button
            click("Two||Button")
        find().set_focus()  # the element of the block: the window "Calculator"

- Without path, or with an empty path, a function designates the element of the block: here ``find()`` returns the
  window.
- A path that ends with ``~Absolute_UIPath`` is a full path: the path of the blocks is not added to it. It designates an
  element of another window inside a block, for example the destination of a drag and drop:
  ``drag_and_drop("One||Button", "Other window||Window->*->Destination||List~Absolute_UIPath")``.
- ``UIPath(path, absolute_path=True)`` starts a block whose path replaces the path of the blocks around it.

The windows and the elements found in a block are kept until the end of the block, to make the next searches faster: the
windows of the block are found by its first search, and the element of an inner block is found among the ancestors of
the first element found in this block. An element of the block is then searched among their descendants, instead of all
the windows of the desktop. When it is not found there, it is searched in all the windows of the desktop. So a window
opened after the first search of a block is searched only for the elements that are not in the windows already found,
and the element of an inner block stays the same until the end of the block, even if its name, or the name of its
window, changes. :func:`~pywinauto_recorder.player.find_all` and the ``[]`` operator always search all the windows. With
``PlayerSettings.keep_block_elements = False``, each search is done in all the windows of the desktop.

Several elements with the same path
-----------------------------------

:func:`~pywinauto_recorder.player.find`, and the functions that use it, need one element. When several elements match
a path, the search is done again until the timeout, because the user interface may be changing, and then a
``FailedSearch`` exception lists the elements found. :func:`~pywinauto_recorder.player.find_all` returns all the
elements that match a path, and :func:`~pywinauto_recorder.player.exists` returns ``None`` instead of raising an
exception when no element is found.

To designate one element among several, add ancestors to the path, use a regular expression, or use the ``[]``
operator.

Wildcards and regular expressions
---------------------------------

``*`` is an entry that replaces any number of entries, zero included:

- ``Calculator||Window->*->One||Button`` designates the button "One" anywhere in the window "Calculator";
- ``*->One||Button``: as the first entry, ``*`` designates any window;
- ``Calculator||Window->*`` designates all the elements of the window, for
  :func:`~pywinauto_recorder.player.find_all`.

An entry that begins with ``RegEx:`` and a space has a name that is a regular expression (see the module re_ of
Python):

- the regular expression must match the beginning of the name: ``RegEx: Display is||Text`` designates the text
  "Display is 3". Add ``$`` to match the whole name: ``RegEx: .* - Notepad$||Window``;
- the control type is still compared exactly: ``RegEx: .*||Button`` designates any button;
- the special characters of regular expressions are escaped with a backslash, which is doubled in a Python string,
  unless the string is a raw string: ``r"RegEx: .* - Notepad\+\+$||Window"``.

A name that changes, like the title of a window that contains the name of a file, is a typical use of a regular
expression. For example, when a recorded action changes the title of the window, the recorder writes the next actions in
another ``UIPath`` block, with the new title. A single block is enough with a regular expression that matches these
titles:

.. code-block:: python

    with UIPath("RegEx: Page .* - Application$||Window"):
        click("||Group->Next||Button")  # the title was "Page 1 - Application"
        click("||Group->Next||Button")  # the title was "Page 2 - Application"

.. _re: https://docs.python.org/3/library/re.html

The [] operator
---------------

When several elements match a path, the recorder adds the ``[]`` operator at the end of the path, to designate one of
them. It has 2 forms:

.. code-block:: python

    with UIPath("Calculator||Window->*->Number pad||Group"):
        click("RegEx: .*||Button#[0,1]")              # row 0, column 1: "Eight"
        click("RegEx: .*||Button#[Seven||Button,1]")  # column 1, row of "Seven": "Eight"

``#[row,column]``: the elements that match the path are sorted in rows, from the top, and in columns, from the left.
Here, the first row of the number pad is "Seven", "Eight", "Nine". The elements smaller than 8 pixels, and the elements
that are not visible, are not sorted. An element is in the row of the first element of the row when their tops differ
by less than 20 pixels, or by less than their height when all the elements have the same height. The indices change
when the elements move, for example when the window is resized: a reference element is more robust.

``#[path of a reference element,column]``: the element is in the row of a reference element, at the given column. The
path of the reference element must designate one element only: it is relative to the ``UIPath`` blocks too, unless it
ends with ``~Absolute_UIPath``. The recorder writes this form in Smart mode: in a table, the reference element is often
a cell whose text identifies the row.

The ``[]`` operator is always at the end of a path. When only one element matches the path, this element is
returned, and the indices are not checked.

While Pywinauto recorder displays information or records, the element under the mouse cursor is colored green when its
path is unique. Otherwise, the element designated with the ``[]`` operator is colored orange, the other elements that
match the path are colored red, and the reference element is colored blue (see :doc:`pywinauto_recorder_exe`, where
these colors can be changed).

The position in the element
---------------------------

``%(dx,dy)`` at the end of a path gives the position of the mouse cursor in the element, for
:func:`~pywinauto_recorder.player.move`, :func:`~pywinauto_recorder.player.click` and the other functions that move the
mouse. ``dx`` and ``dy`` are percentages of the half width and of the half height of the element, from its center:
``%(0,0)`` is the center, ``%(-100,-100)`` the top left corner, and ``%(100,0)`` the middle of the right side. The
recorder writes them when the option "Position of the click in the element, in %" of its Settings window is checked, to
click where the user clicked: ``click("Address and search bar||Edit%(-87.50,-20.00)")``.
:func:`~pywinauto_recorder.player.find` ignores them. In an absolute path, ``%(dx,dy)`` is before ``~Absolute_UIPath``.

Backends
--------

The elements are searched with a **backend** of Pywinauto, which gives their names and their types. The default
backend is ``"uia"``: UI Automation, the backend of all the paths above. The backend ``"win32"`` reads the windows of
Windows directly, and their classes: it sees the controls of the classic Windows applications, which are windows, but
almost nothing inside a Qt, WPF or web application. A path is searched with the backend it was written for: the
elements, their names and their types differ from one backend to the other.

``backend="win32"`` gives the backend of a ``UIPath`` block, or of a function:

.. code-block:: python

    from pywinauto_recorder.player import UIPath, click

    with UIPath("Device Manager||MMCMainFrame", backend="win32"):
        click("*->||TreeView")
    click("Device Manager||MMCMainFrame->*->||TreeView", backend="win32")

- With ``"win32"``, the type of an entry is the class of the window, as Pywinauto names it: ``Dialog`` for a dialog
  box, ``Button``, ``CheckBox``, ``RadioButton``, ``Edit``, ``ComboBox``, ``TreeView``, ``ListView``..., or the class of
  the window when Pywinauto does not know it, like ``MMCMainFrame``. The name of an entry is the text of the window: the
  title of a window, the label of a button, but also the content of an edit box, which changes when the user types:
  designate an edit box with the ``[]`` operator rather than with its name, as the recorder does with ``RegEx: .*``.
- The classes of windows whose name changes from one run of the application to the next are written without the part
  that changes: ``Afx`` for the classes ``Afx:...`` of MFC, ``ATL`` for ``ATL:...``, ``HwndWrapper`` for the windows
  of WPF, and ``WindowsForms10.Window.8`` for ``WindowsForms10.Window.8.app.0...``.
- The recorder records the elements of the backend ``"win32"`` when its backend is switched to ``"win32"`` (see
  :doc:`pywinauto_recorder_exe`).
- The nested blocks, and the paths relative to the blocks, have the backend of the blocks: giving another backend
  raises a ``ValueError``. A path that ends with ``~Absolute_UIPath`` is searched with the backend of the function,
  ``"uia"`` by default, and ``UIPath(path, absolute_path=True, backend=...)`` starts a block of another backend.
- :func:`~pywinauto_recorder.player.menu_click` and :func:`~pywinauto_recorder.player.select_file` search their
  elements with UI Automation: use them outside the blocks of another backend.
- In the messages of the player, the paths of another backend than ``"uia"`` begin with its name, like
  ``win32::Device Manager||MMCMainFrame->*->||TreeView``: this is how the player keeps the backend of a path.

The items of a tree view
^^^^^^^^^^^^^^^^^^^^^^^^

The argument ``item`` designates an item of the tree view designated by the path, in
:func:`~pywinauto_recorder.player.find`, :func:`~pywinauto_recorder.player.exists`,
:func:`~pywinauto_recorder.player.move` and :func:`~pywinauto_recorder.player.click`, with its variants like
``right_click`` or ``double_click``. It works with two kinds of tree views, whose items have no path that designates them:

- with the backend ``"win32"``, the items of a tree view are not elements, because they are not windows;
- with the backend ``"uia"``, the items of a tree of a Qt application are elements without hierarchy: two items of the
  same name have the same path, and the items of a collapsed item do not exist (see
  `The trees of the Qt applications`_).

.. code-block:: python

    from pywinauto_recorder.player import UIPath, click, right_click

    with UIPath("Device Manager||MMCMainFrame", backend="win32"):
        click("*->||TreeView", item=r"*\Network adapters")
        right_click("*->||TreeView", item=r"*\Network adapters\Intel(R) Ethernet Connection I219-LM")
    with UIPath("My Qt application||Window"):
        click("Explorer->||Tree", item=r"Project\Scene\Truck")

- The path of an item gives the texts of the item and of its ancestors, from the root, separated by ``\``: write it in
  a raw string, ``r"..."``. The list of these texts can replace it: ``item=["Project", "Scene", "Truck"]``. A text of a
  list can contain ``\``, like the regular expressions: ``item=["Project", r"RegEx: Scene \d+"]``.
- ``*`` replaces the text of an item: at the beginning, it designates the root whatever its text, like the name of the
  computer, the root of the Device Manager.
- A level that begins with ``RegEx:`` and a space is a regular expression, as in the entries of the paths.
- ``#[n]`` at the end of a level designates the n-th item, from 0, among the items of this level that match it, when
  several items have the same text: ``item=r"*\Monitors\Generic PnP Monitor#[1]"``.
- The tree view expands the parents of the item, and scrolls to show it, before the mouse moves to it.
- :func:`~pywinauto_recorder.player.drag_and_drop` has two arguments: ``item1`` for the source, and ``item2`` for the
  destination.
- The functions return the item, which has the methods ``text()``, ``is_expanded()``, ``expand()``, ``collapse()`` and
  ``children()``. ``draw_outline()`` draws a rectangle around it. With the backend ``"win32"``, the other methods of the
  items of Pywinauto can be used too, like ``select()``.
- With the backend ``"win32"``, the texts of the items are read in the memory of the application: a 64-bit application
  needs a 64-bit Python.
- The recorder writes ``item`` for the clicks and for the drags and drops on the items: ``*`` for the root of a tree view
  that has a single root, ``#[n]`` when several items of the same parent have the same text, and a regular expression for
  a text that a level would read otherwise, like a text with ``\`` or the text ``*``.

The trees of the Qt applications
^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^

UI Automation gives the items that a tree of Qt displays. When an item of the path is collapsed, or when the tree must
scroll to show the item, the player uses the **Qt server**: a DLL that it loads in the application, and that expands the
items and scrolls the tree from the inside. This DLL is the one of `injectlib`_, the library that Pywinauto uses for the
same purpose, and it is included in Pywinauto Recorder.

- The Qt server needs a 64-bit Python, and a 64-bit application that uses the DLLs of Qt 6.5.3 or of a later version of
  Qt 6, compiled with Visual C++. In the other applications, the player can use the items that are in the view, and
  raises an error for the other ones.
- The recorder never loads the DLL. With Qt 5, it records the items as elements, like ``||Tree->Truck||TreeItem``.
- The DLL stays in the application until its end. In the meantime, the other programs of the computer can send requests
  to the application through it: use it on a test computer. The application must be closed to upgrade Pywinauto
  Recorder, because Windows locks the DLLs that are loaded.
- The DLL is loaded with the rights of the script: run the script as administrator if the application runs as
  administrator.
- The items are in the first column of the tree. The cells of the other columns are elements, designated by their path.
- With ``duration=-1``, the mouse cursor goes to the item at once, because Qt cannot click on an item without it.
- The player reads all the items that the tree displays, in the view or scrolled out of it, for each action: it lasts
  from 0.1 to 0.2 s for 300 items. It lasts much longer if the interface of the application is always busy, for example
  when it displays images without pause, because Qt only answers between two images.

.. _injectlib: https://github.com/pywinauto/injectlib

Other ways to identify an element
---------------------------------

- A Pywinauto wrapper, returned by :func:`~pywinauto_recorder.player.find` for example, can replace a path:
  ``click(wrapper)``.
- Coordinates of the screen, in pixels, can replace a path in the functions that move the mouse: ``move((66, 66))``
  or ``click((66, 66))``.
- :func:`~pywinauto_recorder.player.menu_click` has its own path, made of the names of the menu items:
  ``menu_click("File->New")``.
- :func:`~pywinauto_recorder.player.focus_on_application` restricts the search to the window of an application.
- A path dictionary gives names to the paths, so that the scripts do not repeat them (see :doc:`path_dictionary`).

When an application changes
---------------------------

After a change of the application, a path can designate nothing any more: a button has another name, an element has
another type, or a new element contains it. The player then raises a ``FailedSearch`` exception after the timeout, and
the message of this exception also gives what to change in the script. For example, a script recorded with the Paint of
Windows 10 gives this message with the one of Windows 11:

.. code-block:: text

    No element found with the UIPath 'Untitled - Paint||Window->*->Resize||Button' after 10 s of searching.
    Suggestion: in the script, replace "*->Resize||Button" with "*->Resize and skew||Button".
    The closest element has the path 'Untitled - Paint||Window->*->Resize and skew||Button'.

- The action is not done, and the script is not modified: check that the closest element is the right one before
  correcting the script.
- The closest element has a name close to the searched one, or the same name and another type, and its ancestors are
  almost the same. The player finds it with the suggested path. When several elements are as close, the message gives
  their paths.
- When the title of the window changed, the message also gives a regular expression that designates the window whatever
  its document is, like ``RegEx: .* - Notepad$||Window``.
- When no element is close, the message gives the part of the path that is found, and the names of the elements that are
  there: a dialog box that did not open, or a page that is not displayed, is easy to recognize. An element that exists
  but that is not visible is reported too.
- The items of the trees (see `The items of a tree view`_) and the paths of
  :func:`~pywinauto_recorder.player.menu_click` are corrected in the same way.
- The correction is searched after the timeout. This lasts less than a second for most of the windows, a few seconds for
  a window that has thousands of elements, and it is given up after about 10 seconds. To test if an element exists, call
  :func:`~pywinauto_recorder.player.exists`, which never searches a correction, rather than catching the exception.

To only get the path that is not found, without searching a correction, write these lines at the beginning of the script,
or once for all the tests in the file ``conftest.py`` of pytest:

.. code-block:: python

    from pywinauto_recorder.player import PlayerSettings, RepairMode

    PlayerSettings.repair_mode = RepairMode.off
