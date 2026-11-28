import ctypes as C
import json
from pathlib import Path
import subprocess
import sys
import time
from collections import deque


def imported(library, name, returns, *args):
    function = getattr(library, name)
    function.restype = returns
    function.argtypes = args
    return function


Ax = C.CDLL('/System/Library/Frameworks/ApplicationServices.framework/ApplicationServices')
CF = C.CDLL('/System/Library/Frameworks/CoreFoundation.framework/CoreFoundation')
ref = C.c_void_p
array = imported(CF, 'CFArrayGetValueAtIndex', ref, ref, C.c_long)
count = imported(CF, 'CFArrayGetCount', C.c_long, ref)
string = imported(CF, 'CFStringCreateWithCString', ref, ref, C.c_char_p, C.c_uint32)
string_data = imported(CF, 'CFStringGetCString', C.c_bool, ref, C.c_char_p, C.c_long, C.c_uint32)
type_id = imported(CF, 'CFGetTypeID', C.c_ulong, ref)
string_id = imported(CF, 'CFStringGetTypeID', C.c_ulong)()
array_id = imported(CF, 'CFArrayGetTypeID', C.c_ulong)()
boolean_id = imported(CF, 'CFBooleanGetTypeID', C.c_ulong)()
boolean = imported(CF, 'CFBooleanGetValue', C.c_bool, ref)
create_app = imported(Ax, 'AXUIElementCreateApplication', ref, C.c_int)
copy_attr = imported(Ax, 'AXUIElementCopyAttributeValue', C.c_int, ref, ref, C.POINTER(ref))
set_attr = imported(Ax, 'AXUIElementSetAttributeValue', C.c_int, ref, ref, ref)
action = imported(Ax, 'AXUIElementPerformAction', C.c_int, ref, ref)
timeout = imported(Ax, 'AXUIElementSetMessagingTimeout', C.c_int, ref, C.c_float)
trusted = imported(Ax, 'AXIsProcessTrusted', C.c_bool)
utf8 = 0x08000100
root = Path(__file__).resolve().parent
spec = json.loads((root / 'test-spec.json').read_text())
# --plain names the fixtures without task panes, which the auto-open check
# opens, and --copy the closed file the copy check makes a PDF of.
group = next((name[2:] for name in sys.argv[2:] if name.startswith('--')), None)
targets = spec.get(group, {}) if group else spec


def ss(text):
    return string(None, text.encode(), utf8)


def attr(element, key):
    output = ref()
    if copy_attr(element, ss(key), C.byref(output)) != 0 or not output.value:
        return None
    handle = output.value
    kind = type_id(handle)
    if kind == string_id:
        buf = C.create_string_buffer(4096)
        if string_data(handle, buf, len(buf), utf8):
            return buf.value.decode()
        return ''
    if kind == array_id:
        return [array(handle, i) for i in range(min(count(handle), 400))]
    if kind == boolean_id:
        return boolean(handle)
    return handle


def window(app):
    app_name = {'excel': 'Excel', 'word': 'Word', 'powerpoint': 'PowerPoint'}[app]
    exe = f'/Applications/Microsoft {app_name}.app/Contents/MacOS/Microsoft {app_name}'
    records = subprocess.check_output(['/bin/ps','-A','-o','pid=,comm='], text=True)
    pids = [int(line.split(None, 1)[0]) for line in records.splitlines()
            if line.strip().endswith(exe)]
    if len(pids) != 1:
        raise RuntimeError(f'{app_name} does not have one running instance.')
    application = create_app(pids[0])
    timeout(application, 1.0)
    stem = Path(targets[app]['name']).stem
    windows = [item for item in attr(application, 'AXWindows') or []
               if stem in (attr(item, 'AXTitle') or '')]
    if len(windows) != 1:
        raise RuntimeError(f'{app_name} does not have one matching test window.')
    return application, windows[0]


def nodes(anchor):
    pending = deque([(anchor, 0, False)])
    visited = 0
    while pending and visited < 850:
        element, depth, web = pending.popleft()
        visited += 1
        role = attr(element, 'AXRole')
        web = web or role == 'AXWebArea'
        yield element, role, depth, web
        if depth < 18 and role not in {'AXCell', 'AXRow', 'AXScrollBar', 'AXTable', 'AXOutline', 'AXMenuBar'}:
            pending.extend((child, depth + 1, web) for child in attr(element, 'AXChildren') or [])


def names(element):
    return [attr(element, key) or '' for key in ('AXTitle', 'AXDescription', 'AXSubrole')]


def show(app):
    _, fixture = window(app)
    print(app, attr(fixture, 'AXTitle'))
    for item, role, depth, web in nodes(fixture):
        if web or role in {'AXSheet', 'AXDialog', 'AXMenuButton', 'AXPopUpButton'}:
            print(depth, role, ' | '.join(names(item)))


def pair(app):
    _, fixture = window(app)
    fields, buttons = [], []
    for item, role, _, web in nodes(fixture):
        if not web:
            continue
        title, description, subrole = names(item)
        if role == 'AXTextField' and ('Pairing code' in {title, description} or subrole == 'AXSecureTextField'):
            fields.append(item)
        if role == 'AXButton' and 'Connect' in {title, description}:
            buttons.append(item)
    if len(fields) != 1 or len(buttons) != 1:
        raise RuntimeError(f'{app} has {len(fields)} pairing inputs and {len(buttons)} connect buttons.')
    code = subprocess.check_output([str(root / 'ofrt'), 'job', 'pairing-code', '--excel',
                                    str(root / 'connection.json')], text=True, timeout=5).strip()
    if set_attr(fields[0], ss('AXValue'), ss(code)) != 0:
        raise RuntimeError(f'{app} pairing field did not accept accessibility input.')
    time.sleep(0.35)
    if not attr(buttons[0], 'AXEnabled'):
        raise RuntimeError(f'{app} pairing form still needs a native input event.')
    if action(buttons[0], ss('AXPress')) != 0:
        raise RuntimeError(f'{app} could not activate the pairing button.')
    print(app, 'submitted pairing in the test pane')


def close(app):
    """Close the test window; a changed test copy is discarded, never saved."""
    application, fixture = window(app)
    button = attr(fixture, 'AXCloseButton')
    if not button or action(button, ss('AXPress')) != 0:
        raise RuntimeError(f'{app} test window could not be closed.')
    time.sleep(1.5)
    for item in attr(application, 'AXWindows') or []:
        for element, role, _, _ in nodes(item):
            if role == 'AXButton' and (attr(element, 'AXTitle') or '').replace('\u2019', "'") == "Don't Save":
                action(element, ss('AXPress'))
                print(app, 'closed the test window without saving')
                return
    print(app, 'closed the test window')


def quit(app):
    """Quit the app through its own menu, when it has no window left open."""
    app_name = {'excel': 'Excel', 'word': 'Word', 'powerpoint': 'PowerPoint'}[app]
    exe = f'/Applications/Microsoft {app_name}.app/Contents/MacOS/Microsoft {app_name}'
    records = subprocess.check_output(['/bin/ps', '-A', '-o', 'pid=,comm='], text=True)
    pids = [int(line.split(None, 1)[0]) for line in records.splitlines() if line.strip().endswith(exe)]
    if not pids:
        print(app, 'is not running')
        return
    application = create_app(pids[0])
    timeout(application, 1.0)
    if attr(application, 'AXWindows'):
        print(app, 'still has a window open, so it keeps running')
        return
    menu_bar = attr(application, 'AXMenuBar')
    for top in (attr(menu_bar, 'AXChildren') or [])[1:2]:
        for menu in attr(top, 'AXChildren') or []:
            for item in attr(menu, 'AXChildren') or []:
                if (attr(item, 'AXTitle') or '').startswith('Quit'):
                    action(item, ss('AXPress'))
                    print(app, 'quit')
                    return
    raise RuntimeError(f'{app} has no Quit menu item to press.')


if not trusted():
    raise RuntimeError('This process has no macOS accessibility authorization.')
operations = {'show': show, 'pair': pair, 'close': close, 'quit': quit}
for app in [name for name in sys.argv[2:] if not name.startswith('--')]:
    if sys.argv[1] != 'quit' and app not in targets:
        continue
    try:
        operations[sys.argv[1]](app)
    except RuntimeError as error:
        print(error)
