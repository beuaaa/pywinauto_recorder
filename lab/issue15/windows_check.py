"""Build the old and the new servers on Windows, then compare the DLLs and their replies.

python windows_check.py <base dir> <work dir> <5|6> <x64|Win32> <dir of this script's output>
"""

import os
import pathlib
import re
import shutil
import subprocess
import sys

base, work, qt, arch, out = sys.argv[1:6]
here = pathlib.Path(__file__).resolve().parent
out = pathlib.Path(out).resolve()
out.mkdir(exist_ok=True)
package_arch = {'x64': 'x64', 'Win32': 'x86'}[arch]
server = 'qt%s_srv.dll' % qt


def run(command, log=None, **kwargs):
    result = subprocess.run(command, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, errors='replace', **kwargs)
    if log:
        (out / log).write_text(result.stdout, encoding='utf-8')
    return result.returncode, result.stdout


def build(source, build_dir, log, *options):
    """The commands of setup.py."""
    code, text = run(['cmake', '-B', str(build_dir), '-S', str(source), '-A', arch, *options], log + '_configure.txt')
    if code:
        print(text[-3000:])
        sys.exit('configuration failed: %s' % source)
    code, text = run(['cmake', '--build', str(build_dir), '--config', 'Release', '--verbose'], log + '_build.txt')
    if code:
        print(text[-6000:])
        sys.exit('build failed: %s' % source)
    warnings = sorted({re.sub(r'^.*?(\w+\.(?:cpp|h))\(\d+[,\d]*\)', r'\1', line).split(' [')[0].strip()
                       for line in text.splitlines() if ': warning ' in line})
    return warnings, sorted(set(re.findall(r'/std:\S+', text)))


def dumpbin(path):
    """Return what the DLL exports, imports and loads later."""
    finder = pathlib.Path(os.environ['ProgramFiles(x86)']) / 'Microsoft Visual Studio/Installer/vswhere.exe'
    tool = run([str(finder), '-latest', '-find', r'VC\Tools\MSVC\**\bin\Hostx64\x64\dumpbin.exe'])[1].splitlines()[-1]
    result = {}
    for option in 'exports', 'dependents', 'imports':
        text = run([tool, '/%s' % option, str(path)])[1]
        lines = [re.sub(r'\s+', ' ', re.sub(r'\b[0-9A-F]{8,16}\b', '', line)).strip() for line in text.splitlines()]
        result[option] = sorted({re.sub(r'^[0-9A-F]+ ', '', line) for line in lines if line and 'Dump of' not in line})
    return result


print('Qt %s, %s' % (qt, arch))
dumps = {}
for name, tree in ('base', base), ('work', work):
    source = pathlib.Path(tree) / 'backends' / ('qt' + qt)
    build_dir = source / ('build_' + arch)
    warnings, standards = build(source, build_dir, name)
    dll = next(build_dir.rglob(server))
    print('%s: %s, %d bytes, %s, %d warnings %s' % (
        name, dll.relative_to(tree), dll.stat().st_size, standards or 'no /std', len(warnings), warnings[:6]))
    package = out / ('pkg_' + name) / 'injectlib'
    if package.parent.exists():
        shutil.rmtree(package.parent)
    shutil.copytree(pathlib.Path(tree) / 'src' / 'injectlib', package)
    shutil.copy(dll, package / 'libs' / ('qt' + qt) / package_arch / server)
    dumps[name] = dumpbin(dll)
for option in dumps['base']:
    removed = sorted(set(dumps['base'][option]) - set(dumps['work'][option]))
    added = sorted(set(dumps['work'][option]) - set(dumps['base'][option]))
    size = re.compile(r'^\.|^[0-9A-F]+ \.| time date|Summary')
    removed, added = [x for x in removed if not size.search(x)], [x for x in added if not size.search(x)]
    print('dumpbin /%s: %d lines, removed %s, added %s' % (option, len(dumps['base'][option]), removed[:12], added[:12]))

warnings, _ = build(here, out / 'sample', 'sample', '-DQT_MAJOR_VERSION=' + qt)
environment = dict(os.environ, START_DELAY='4', PYTHONIOENCODING='utf-8')
failed = False
for application in 'qt_sample', 'qt_sample_widgets':
    path = str(next((out / 'sample').rglob(application + '.exe')))
    for name, package in ('base', 'base'), ('again', 'base'), ('work', 'work'):
        code, text = run([sys.executable, str(here / 'record.py'), str(out / ('pkg_' + package)), qt, path,
                          str(out / ('%s_%s.json' % (application, name)))], '%s_%s.txt' % (application, name), env=environment)
        lines = [line for line in text.splitlines() if 'QMetaObject::invokeMethod' not in line]
        print('\n'.join(lines[-2:] if not code else lines[-25:]))
        if code:
            sys.exit('the test failed')
    for title, name in ('old and old (noise)', 'again'), ('old and new', 'work'):
        code, text = run([sys.executable, str(here / 'compare.py'), str(out / ('%s_base.json' % application)),
                          str(out / ('%s_%s.json' % (application, name))), '12'], env=environment)
        print('== %s, %s: %s' % (application, title, text))
        failed |= bool(code) and name == 'work'
sys.exit(1 if failed else 0)
