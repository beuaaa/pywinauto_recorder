"""Send every action of the Qt servers of injectlib to an application, and write the requests and the replies."""

import importlib
import json
import os
import subprocess
import sys
import time

package_dir, qt, application, output = sys.argv[1:5]
sys.path.insert(0, package_dir)
import injectlib  # noqa: E402
api = importlib.import_module('injectlib.api')
assert os.path.realpath(injectlib.__file__).startswith(os.path.realpath(package_dir)), injectlib.__file__

process = subprocess.Popen([application])
time.sleep(float(os.environ.get('START_DELAY', '2')))
manager = api.ConnectionManager()
manager.register_backend(process.pid, 'qt%s' % qt, 'qt%s_srv' % qt)
pipe = manager._get_pipe(process.pid)
records = []


def raw(text):
    reply = pipe.transact(text)
    records.append([text, json.loads(reply)])
    return records[-1][1]


def call(action, **params):
    return raw(json.dumps(dict(action=action, **params), sort_keys=True))


PROPERTY_NAMES = (
    'pBool pInt pUInt pLongLong pULongLong pDouble pFloat pShort pUShort pLong pULong pChar pUChar pString pByteArray pQChar '
    'pDate pTime pDateTime pUrl pColor pFont pKeySequence pSize pSizeF pPoint pPointF pRect pRectF pUuid pStringList '
    'pVariantList pVariantMap pVariantHash pJsonValue pJsonObject pJsonArray pVariant pEnum pFlags pAlignment pCustom pObject '
    'pReadOnly pReadOnlyText dInt dText dList dCustom').split()
COMMON_NAMES = (
    'objectName enabled visible geometry size pos font palette cursor windowTitle toolTip text title value count '
    'currentIndex currentText editable checked selected minimum maximum rowCount columnCount hasFocus focusPolicy alignment '
    'readOnly maxLength dateTime date time displayFormat orientation sizePolicy locale x y width height color opacity '
    'echoMode shortcut icon clicks unknownProperty').split()
VALUES = [
    True, False, 0, 1, -3, 7.0, 2.5, 4000000000, 9007199254740991, 1e300, '', 'text', '12', '3.75', 'true', 'x', '#ff0000',
    'red', '2027-01-02', '11:22:33', '2027-01-02T11:22:33', 'http://localhost/b', 'Ctrl+B', 'Second', 'Third', 'OptionB',
    'OptionA|OptionB', 'AlignRight', 'Sans,12', '{87654321-1234-1234-1234-123456789012}', [1, 2], ['a', 'b'], [],
    {'k': 2}, {}, None]
PATHS = [[0], [1], ['node 1'], ['node 1', 'leaf 1.2'], [2, 1], [], [9], ['unknown'], [True], [-1]]


def walk():
    """Read all the tree, with the parent and the information of each element."""
    ids = []
    roots = call('GetRoots')['value']  # in any order: Qt keeps them in a set
    pending = [element['id'] for element in sorted(roots, key=lambda e: (e['class'], e['auto_id'], e['name']))]
    while pending:
        element_id = pending.pop(0)
        if element_id in ids:
            continue
        ids.append(element_id)
        call('GetElementInfo', element_id=element_id)
        call('GetParent', element_id=element_id)
        reply = call('GetChildren', element_id=element_id)
        pending.extend(child['id'] for child in reply.get('value', []))
    return ids


def read(ids):
    """Use the actions that change nothing."""
    for element_id in ids:
        info = call('GetElementInfo', element_id=element_id).get('value', {})
        for action in 'GetValue', 'GetItems', 'GetSelection':
            call(action, element_id=element_id)
        names = COMMON_NAMES + (PROPERTY_NAMES if info.get('auto_id') == 'properties' else [])
        for name in names:
            call('GetProperty', element_id=element_id, name=name)
        for path in PATHS if info.get('auto_id') == 'tree' else PATHS[:1]:
            call('IsExpanded', element_id=element_id, path=path)
            call('GetItemText', element_id=element_id, path=path)
        for row in range(-1, 33) if info.get('auto_id') == 'table' else (0, ):
            for column in range(-1, 3) if info.get('auto_id') == 'table' else (0, ):
                call('GetCellInfo', element_id=element_id, row=row, column=column)
    call('GetFocusedElement')


def change(ids):
    """Use the actions that change the application."""
    for element_id in ids:
        info = call('GetElementInfo', element_id=element_id).get('value', {})
        call('SetFocus', element_id=element_id)
        call('GetFocusedElement')
        call('Toggle', element_id=element_id)
        for parameters in {'index': 1}, {'index': 99}, {'text': 'three'}, {'text': 'Tab 2'}, {'text': 'blue'}, {'text': '?'}, {}:
            call('Select', element_id=element_id, **parameters)
            call('GetSelection', element_id=element_id)
        for path in PATHS if info.get('auto_id') == 'tree' else PATHS[:1]:
            call('Expand', element_id=element_id, path=path)
            call('IsExpanded', element_id=element_id, path=path)
            call('Collapse', element_id=element_id, path=path)
            call('IsExpanded', element_id=element_id, path=path)
        call('Expand', element_id=element_id)
        call('Collapse', element_id=element_id)
        for name in 'slotWithoutArgument', 'slotWithArgument', 'update', 'unknown':
            call('InvokeMethod', element_id=element_id, name=name)
        for text in 'new text', '5', '2027-01-02', '2027-01-02T03:04:05':
            call('SetText', element_id=element_id, text=text)
            call('GetValue', element_id=element_id)
        for value in VALUES:
            call('SetValue', element_id=element_id, value=value)
            call('GetValue', element_id=element_id)
        call('Click', element_id=element_id)
        call('Collapse', element_id=element_id)
        for name in 'checked', 'currentIndex', 'text', 'value', 'toolTip', 'unknownProperty':
            for value in True, 1, 2.5, 'some text', None:
                call('SetProperty', element_id=element_id, name=name, value=value)
                call('GetProperty', element_id=element_id, name=name)
        if info.get('auto_id') == 'properties':
            for name in PROPERTY_NAMES:
                for value in VALUES:
                    call('SetProperty', element_id=element_id, name=name, value=value)
                    call('GetProperty', element_id=element_id, name=name)
        is_table = info.get('auto_id') == 'table'
        for row in range(-1, 33, 1) if is_table else (0, ):
            for column in range(-1, 3) if is_table else (0, ):
                call('SelectCell', element_id=element_id, row=row, column=column)
                call('ClickCell', element_id=element_id, row=row, column=column)
                for value in VALUES if is_table and column == 0 and row in (0, 1, 5, 9, 14) else VALUES[:1] + ['cell']:
                    call('SetCellValue', element_id=element_id, row=row, column=column, value=value)
                    call('GetCellInfo', element_id=element_id, row=row, column=column)


try:
    for text in '{', '[]', '"text"', '{}', '{"action": 3}', '{"action": "Unknown"}':
        raw(text)
    call('Ping')
    call('GetAppInfo')
    call('GetFocusedElement')
    for action in ('GetChildren GetElementInfo GetParent SetFocus GetProperty SetProperty InvokeMethod GetValue SetValue GetItems '
                   'Select Toggle Expand Collapse IsExpanded GetItemText GetSelection Click SetText GetCellInfo SelectCell '
                   'ClickCell SetCellValue').split():
        call(action)
        call(action, element_id=99999)
        call(action, element_id=99999, name='text', value=1, text='a', row=0, column=0, path=[0])
    elements = walk()
    read(elements)
    change(elements)
    time.sleep(0.5)
    read(walk())
    call('Ping')
    modules = None
    if sys.platform == 'win32':
        import psutil
        modules = sorted({os.path.basename(module.path) for module in psutil.Process(process.pid).memory_maps()
                          if 'quick' in module.path.lower().split(os.sep)[-1] or '_srv' in module.path.lower()})
finally:
    exit_code = process.poll()
    process.kill()
    process.wait()
with open(output, 'w', encoding='utf-8') as file:
    json.dump({'pid': process.pid, 'exit_code': exit_code, 'modules': modules, 'records': records}, file)
print('%s: %d requests, %d elements, application still running at the end: %s' % (
    os.path.basename(output), len(records), len(elements), exit_code is None))
if modules is not None:
    print('   loaded in the application: %s' % ', '.join(modules))
