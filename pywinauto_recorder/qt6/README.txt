qt6_srv.dll: the Qt server of injectlib
=======================================

Pywinauto Recorder loads this DLL in a Qt 6 application when a script needs an item of a tree that UI Automation cannot
give, because its parent is collapsed, or when the tree must be scrolled to show an item (see qt_server.py). The DLL is
neither loaded nor used otherwise.

Source       https://github.com/beuaaa/injectlib, commit d1f149b9ab73f82183ad88914cd5bc1d1e6006f1, folder
             backends/qt6/src/winmsg_listener. The source is the one of injectlib 0.0.3, the library of Pywinauto 1.0:
             https://github.com/pywinauto/injectlib, commit 8d0e641.
License      BSD 3-Clause, see LICENSE.txt
Compilation  Qt 6.5.3 (win64_msvc2019_64) and Visual Studio 2022, by GitHub Actions (windows-2022), with the commands of
             the workflow "Build Qt6 6.5.3 backend" of this source:
                 cmake -S backends/qt6/src/winmsg_listener -B build64 -G "Visual Studio 17 2022" -A x64
                       -DCMAKE_PREFIX_PATH=<folder of Qt 6.5.3>
                 cmake --build build64 --config Release --target qt6_srv
SHA-256      88a0702c28121a0573498b50a77916c663dff031254ce95a97925f459ac94f2d

Why not the DLL of the package injectlib 0.0.3? It is compiled with Qt 6.9.3, and Windows cannot load it in an application
that uses a previous version of Qt: it needs functions that these versions do not have. Qt is backward compatible, so the
DLL compiled with Qt 6.5.3 also works with the later versions of Qt 6.
