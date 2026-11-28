"""Check that a closed file opens in Office with its pane when ofrt keeps a
change on screen there.

Run on the test Mac from the test folder, with the companion running, the test
manifests sideloaded and beside the pane, and the plain fixtures closed:
    python3 native_autoopen.py
Writes native-autoopen-receipt.json.
"""
import datetime
import json
from pathlib import Path
import time
import zipfile

from native_driver import MCP, digest, root, specs

cases = {
    'powerpoint': (root / 'fixtures' / specs['plain']['powerpoint']['name'], '/slide[1]/shape[1]'),
    'word': (root / 'fixtures' / specs['plain']['word']['name'], '/body/p[1]'),
}


def pane_parts(file):
    return sorted(name for name in zipfile.ZipFile(file).namelist() if 'webextensions/' in name)


mcp = MCP()
receipt = {'commit': (root / 'commit.txt').read_text().strip(), 'binary_sha256': digest(root / 'ofrt'),
           'checks': [], 'trace': mcp.trace}
try:
    for app, (file, path) in cases.items():
        name = f'{app}: a closed file opens with its pane and takes the change on screen'
        before = pane_parts(file)
        text = f'Opened with its pane {int(time.time())}'
        started = time.monotonic()
        try:
            result = mcp.call('set', file=str(file), path=path, props=[{'name': 'text', 'value': text}],
                              save=False, run_id=f'autoopen-{app}-{int(time.time())}')
            seconds = round(time.monotonic() - started, 1)
            read = mcp.call('get', file=str(file), path=path)['results'][0]['output']
            after = pane_parts(file)
            listed = [d for d in mcp.call('help').get('documents', []) if Path(d.get('file', '')).name == file.name]
            proof = {'note': result.get('note'), 'status': result.get('status'), 'saved': result.get('saved'),
                     'seconds': seconds, 'parts_before': before, 'parts_after': after,
                     'read_back': read.get('text'), 'listed': bool(listed)}
            passed = (result.get('live') is True and result.get('status') == 'verified' and result.get('saved') is False
                      and 'now opens with the OfficeRoutines pane' in (result.get('note') or '')
                      and read.get('text') == text and not before and after and listed)
            receipt['checks'].append({'name': name, 'passed': bool(passed), 'proof': proof})
        except Exception as error:  # recorded; the next app still runs
            receipt['checks'].append({'name': name, 'passed': False, 'error': f'{type(error).__name__}: {error}'})
        print('PASS' if receipt['checks'][-1]['passed'] else 'FAIL', name, flush=True)
finally:
    mcp.close()
    receipt['finished_utc'] = datetime.datetime.now(datetime.timezone.utc).isoformat()
    (root / 'native-autoopen-receipt.json').write_text(json.dumps(receipt, indent=2) + '\n')
    print(json.dumps({'passed': sum(c['passed'] for c in receipt['checks']), 'checks': len(receipt['checks'])}))
