"""The host side of run_mac.sh. Run each step from the staged folder:

python3 remote.py setup     sideload the test manifests and start the companion
python3 remote.py open      open the fixtures in Office
python3 remote.py pair      pair each pane with the companion
python3 remote.py checks    run the checks; each writes a receipt here
python3 remote.py cleanup   close the test windows without saving, quit the
                            apps this run started, stop the companion, and
                            remove the manifests
"""
import json
import os
import shutil
import subprocess
import sys
import time
from pathlib import Path

root = Path(__file__).resolve().parent
spec = json.loads((root / 'test-spec.json').read_text())
agent = (root / 'label.txt').read_text().strip()
apps = {'excel': 'Excel', 'word': 'Word', 'powerpoint': 'PowerPoint'}
containers = {'excel': 'com.microsoft.Excel', 'word': 'com.microsoft.Word', 'powerpoint': 'com.microsoft.Powerpoint'}
python = '/usr/bin/python3'
env = {**os.environ, 'OFRT_OFFICECLI': os.environ.get('OFRT_OFFICECLI', '/opt/homebrew/bin/officecli'),
       'OFFICECLI_NO_AUTO_RESIDENT': '1'}


def running(app):
    return subprocess.run(['/usr/bin/pgrep', '-q', '-x', f'Microsoft {apps[app]}']).returncode == 0


def setup():
    if subprocess.run(['/usr/sbin/lsof', '-nP', '-iTCP:8876', '-sTCP:LISTEN'], capture_output=True).stdout:
        sys.exit('Port 8876 is in use. Stop what listens there, then try again.')
    (root / 'was-running.json').write_text(json.dumps([app for app in apps if running(app)]))
    installed = {}
    for app in apps:
        folder = Path.home() / 'Library' / 'Containers' / containers[app] / 'Data' / 'Documents' / 'wef'
        folder.mkdir(parents=True, exist_ok=True)
        target = folder / f'OfficeRoutines-{agent.rsplit(".", 1)[-1]}-{spec[app]["manifest_id"]}.xml'
        target.write_bytes((root / 'manifests' / f'{app}.xml').read_bytes())
        installed[app] = str(target)
    (root / 'registered-panes.json').write_text(json.dumps(installed, indent=2) + '\n')
    (root / 'ofrt').chmod(0o700)
    # The companion drives PowerPoint's save through Apple Events, and macOS keys its
    # consent to the program's path and signature: one fixed path keeps that consent
    # across runs of a build signed with a stable identity.
    fixed = root.parent / 'native-checks'
    fixed.mkdir(mode=0o700, exist_ok=True)
    shutil.copy2(root / 'ofrt', fixed / 'ofrt')
    subprocess.run(['/bin/launchctl', 'bootstrap', f'gui/{os.getuid()}', str(root / 'native-gui.plist')], check=True)
    connection = root / 'connection.json'
    for _ in range(80):
        if connection.exists() and connection.stat().st_size:
            print('companion started; test manifests sideloaded for', ', '.join(installed))
            return
        time.sleep(0.25)
    sys.exit('The companion did not write its connection file.')


def open_fixtures():
    for app in apps:
        subprocess.run(['/usr/bin/open', '-a', f'Microsoft {apps[app]}', str(root / 'fixtures' / spec[app]['name'])], check=True)
    time.sleep(10)
    print('opened', ', '.join(spec[app]['name'] for app in apps))


def connected_aliases():
    probe = subprocess.run([python, 'native_driver.py', 'probe'], cwd=root, env=env, capture_output=True, text=True)
    try:
        return {document.get('alias') for document in json.loads(probe.stdout).get('documents', [])}
    except json.JSONDecodeError:
        return set()


def pair():
    # Three apps starting together can take a minute or two to load their panes,
    # so each pane is paired once its form appears.
    waiting, deadline = list(apps), time.monotonic() + 240
    while waiting and time.monotonic() < deadline:
        connected = connected_aliases()
        waiting = [app for app in waiting if spec[app]['alias'] not in connected]
        for app in waiting:
            result = subprocess.run([python, 'native_ui.py', 'pair', app], cwd=root, capture_output=True, text=True)
            if 'submitted pairing' in result.stdout:
                print(result.stdout.strip(), flush=True)
        if waiting:
            time.sleep(5)
    missing = [app for app in apps if spec[app]['alias'] not in connected_aliases()]
    if missing:
        sys.exit(f'These panes did not connect: {", ".join(missing)}')
    print('panes connected for', ', '.join(apps))


def checks():
    failed = False
    for script, args in (('native_driver.py', ['excel']), ('native_snapshots.py', []), ('native_autoopen.py', []),
                         ('native_copy.py', [])):
        failed |= subprocess.run([python, script, *args], cwd=root, env=env).returncode != 0
    receipts = sorted(root.glob('*-receipt.json'))
    results = [check for receipt in receipts for check in json.loads(receipt.read_text()).get('checks', [])]
    passed = sum(1 for check in results if check.get('passed'))
    print(f'{passed} of {len(results)} checks passed')
    if failed or passed != len(results):
        sys.exit(1)


def cleanup():
    subprocess.run([python, 'native_ui.py', 'close', *apps], cwd=root)
    subprocess.run([python, 'native_ui.py', 'close', *apps, '--plain'], cwd=root)
    subprocess.run([python, 'native_ui.py', 'close', *apps, '--copy'], cwd=root)
    time.sleep(3)
    marker = root / 'was-running.json'
    before = set(json.loads(marker.read_text())) if marker.exists() else set(apps)
    started = [app for app in apps if app not in before]
    if started:
        subprocess.run([python, 'native_ui.py', 'quit', *started], cwd=root)
    subprocess.run(['/bin/launchctl', 'bootout', f'gui/{os.getuid()}/{agent}'])
    panes = root / 'registered-panes.json'
    if panes.exists():
        for path in json.loads(panes.read_text()).values():
            Path(path).unlink(missing_ok=True)
    print('closed the test windows, stopped the companion, and removed the test manifests')


steps = {'setup': setup, 'open': open_fixtures, 'pair': pair, 'checks': checks, 'cleanup': cleanup}
if len(sys.argv) != 2 or sys.argv[1] not in steps:
    sys.exit(__doc__)
steps[sys.argv[1]]()
