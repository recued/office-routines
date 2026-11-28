import datetime
import hashlib
import json
import os
from pathlib import Path
import select
import subprocess
import sys
import time
from xml.etree import ElementTree as ET
from zipfile import ZipFile


root = Path(__file__).resolve().parent
specs = json.loads((root / 'test-spec.json').read_text())
PREFIX = "officeroutines_"
officecli = os.environ.get('OFRT_OFFICECLI', '/opt/homebrew/bin/officecli')


class MCP:
    def __init__(self, library='mcp-recipes'):
        self.sequence = 0
        self.trace = []
        self.process = subprocess.Popen(
            [str(root / 'ofrt'), 'job', 'mcp', '--excel', str(root / 'connection.json'),
             '--recipes', str(root / library), '--allow-folder', str(root / 'fixtures')],
            stdin=subprocess.PIPE, stdout=subprocess.PIPE, text=True,
            env={**os.environ, 'OFRT_OFFICECLI': officecli, 'OFFICECLI_NO_AUTO_RESIDENT': '1'})
        self.send('initialize', {'protocolVersion':'2025-06-18', 'capabilities':{},
                               'clientInfo':{'name':'m1max-native-office-qualification','version':'1'}})
        self.send('notifications/initialized', {}, notification=True)

    def send(self, method, params, notification=False, limit=140):
        self.sequence += 1
        request = {'jsonrpc':'2.0', 'method':method, 'params':params}
        if not notification:
            request['id'] = self.sequence
        self.process.stdin.write(json.dumps(request) + '\n')
        self.process.stdin.flush()
        if notification:
            return None
        if not select.select([self.process.stdout], [], [], limit)[0]:
            raise RuntimeError(f'No MCP reply for {method} in {limit}s')
        reply = json.loads(self.process.stdout.readline())
        if reply.get('id') != self.sequence or 'result' not in reply:
            raise RuntimeError(f'MCP protocol reply: {reply}')
        return reply['result']

    def call(self, command, expected_error=False, **arguments):
        start = time.monotonic()
        reply = self.send('tools/call', {'name': PREFIX + command, 'arguments': arguments})
        self.trace.append({'tool': PREFIX + command, 'arguments': arguments,
                           'milliseconds': round(1000 * (time.monotonic()-start)), 'reply': reply})
        if bool(reply.get('isError', False)) != expected_error:
            raise AssertionError(f'Unexpected {command} result: {reply}')
        return reply.get('structuredContent') or {}

    def close(self):
        self.process.stdin.close()
        try:
            self.process.wait(timeout=4)
        except subprocess.TimeoutExpired:
            self.process.terminate()
            self.process.wait(timeout=4)
        self.process.stdout.close()


def digest(file):
    return hashlib.sha256(file.read_bytes()).hexdigest()


def workbook_values(file):
    xs = {'x':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
    with ZipFile(file) as z:
        sheet = ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
        cells = {}
        for cell in sheet.findall('.//x:c', xs):
            value = cell.findtext('x:v', namespaces=xs)
            if cell.get('t') in (None, 'n') and value:
                value = float(value)
            cells[cell.get('r')] = [value, cell.findtext('x:f', namespaces=xs)]
        return cells


def word_fields(file):
    w = {'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
    with ZipFile(file) as z:
        document = ET.fromstring(z.read('word/document.xml'))
        fields = {}
        for control in document.findall('.//w:sdt', w):
            tag = control.find('./w:sdtPr/w:tag', w)
            if tag is not None:
                fields[tag.get(f'{{{w["w"]}}}val')] = ''.join(
                    t.text or '' for t in control.findall('./w:sdtContent//w:t', w))
        return fields


def slide_shapes(file):
    ns = {'p':'http://schemas.openxmlformats.org/presentationml/2006/main',
          'a':'http://schemas.openxmlformats.org/drawingml/2006/main'}
    with ZipFile(file) as z:
        slide = ET.fromstring(z.read('ppt/slides/slide1.xml'))
        shapes = {}
        for shape in slide.findall('.//p:sp', ns):
            name = shape.find('./p:nvSpPr/p:cNvPr', ns).get('name')
            fill = shape.find('./p:spPr/a:solidFill/a:srgbClr', ns)
            shapes[name] = {'text': ''.join(t.text or '' for t in shape.findall('.//a:t', ns)),
                            'fill': fill.get('val') if fill is not None else None}
        return shapes


def app_scope(app):
    if app == 'excel':
        return dict(path='/Sheet1/B2', prop='value', kind='number', original=11.25,
                    temporary=9876.5, first=127.25, final=241.75,
                    selector='table[name=NativeReport]', expected_name='NativeReport',
                    missing='/NoSuchSheet/B2',
                    read=lambda element: element['values'][0][0],
                    disk=lambda file: workbook_values(file)['B2'][0])
    name = {'word': 'Customer Name', 'powerpoint': 'Quarter Title'}[app]
    label = {'word': 'Word', 'powerpoint': 'PowerPoint'}[app]
    kind = {'word': 'field', 'powerpoint': 'shape'}[app]
    return dict(path='/fields/' + name.replace(' ', '%20'), prop='text', kind='value',
                original='Before ' + label, temporary='Undo me ' + label, first='Verified live ' + label,
                final='Durable ' + label, selector=f'{kind}[name={name}]', expected_name=name,
                missing='/fields/NoSuchField', read=lambda element: element['text'],
                disk=lambda file: word_fields(file)[name] if app == 'word' else slide_shapes(file)[name]['text'])


def smoke(app):
    spec = specs[app]
    file = root / 'fixtures' / spec['name']
    alias = spec['alias']
    test = app_scope(app)
    mcp = MCP()
    receipt = {'commit': (root / 'commit.txt').read_text().strip(), 'binary_sha256': digest(root / 'ofrt'),
               'host_cpu': subprocess.check_output(['/usr/sbin/sysctl', '-n', 'machdep.cpu.brand_string'], text=True).strip(),
               'office_build': subprocess.check_output(['/usr/libexec/PlistBuddy', '-c', 'Print CFBundleVersion',
                    f'/Applications/Microsoft {dict(excel="Excel", word="Word", powerpoint="PowerPoint")[app]}.app/Contents/Info.plist'], text=True).strip(),
               'app': app, 'checks': [], 'trace': mcp.trace}

    def check(name, fn):
        try:
            proof = fn()
        except Exception as error:
            receipt['checks'].append({'name': name, 'passed': False, 'error': str(error)})
            return False
        receipt['checks'].append({'name': name, 'passed': True, 'proof': proof})
        return True

    def original_from_both():
        assert test['disk'](file) == test['original'], test['disk'](file)
        read = get(str(file))
        assert read == test['original'], read
        return read

    def get(target=alias):
        response = mcp.call('get', file=target, path=test['path'])
        assert response.get('live') is True and Path(response['file']) == file, response
        return test['read'](response['results'][0]['output'])

    def update(path, new):
        return dict(command='set', path=path, props=[{'name': test['prop'], test['kind']: new}])

    def discovery():
        result = mcp.call('help')
        [doc] = [document for document in result.get('documents', []) if document.get('alias') == alias]
        assert doc['app'] == app and Path(doc['file']) == file, doc
        return doc

    def inspect():
        query = mcp.call('query', file=alias, selector=test['selector'])
        view = mcp.call('view', file=alias, mode='outline')
        assert query.get('live') and view.get('live'), (query, view)
        result = query['results'][0]['output']
        assert result['matches'] == 1 and test['expected_name'] in json.dumps(result), result
        assert view['results'][0]['output']['app'] == app, view
        return result

    run_prefix = f'm1max-{app}-{int(time.time())}'
    edit_id = run_prefix + '-draft'
    draft = {'file': alias, 'save':False, 'run_id':edit_id,
             'commands': [update(test['path'], test['first']), {'command':'get', 'path': test['path']}]}

    def rollback():
        before = digest(file)
        result = mcp.call('batch', expected_error=True, file=alias, save=False, run_id=run_prefix+'-fail',
                          commands=[update(test['path'], test['temporary']), update(test['missing'], test['temporary'])])
        assert result.get('live') and result['status'] == 'rolled_back' and result['failed_step'] == 2, result
        restored = get()
        assert restored == test['original'] and before == digest(file), restored
        return {'restored': restored, 'disk_sha256': before, 'status': result['status'], 'failed_step': result['failed_step']}

    def unsaved():
        before = digest(file)
        result = mcp.call('batch', **draft)
        assert result.get('live') and not result['saved'] and result['status'] == 'verified', result
        value = test['read'](result['results'][1]['output'])
        assert value == test['first'] == get(), value
        assert before == digest(file) and test['disk'](file) == test['original']
        return {'live': value, 'disk': test['disk'](file), 'disk_sha256': before, 'run_id': edit_id}

    def wait_saved(expected):
        expected_before = None
        for _ in range(12):
            expected_before = test['disk'](file)
            if expected_before == expected:
                return expected_before
            time.sleep(0.25)
        raise AssertionError(f'Saved file read {expected_before!r}; expected {expected!r}.')

    def explicit_save():
        result = mcp.call('save', file=alias)
        assert result.get('live') and result['saved'], result
        return {'disk': wait_saved(test['first']), 'disk_sha256': digest(file)}

    def default_save():
        command = update(test['path'], test['final'])
        result = mcp.call('set', file=str(file), path=command['path'], props=command['props'], run_id=run_prefix+'-durable')
        assert result.get('live') and result['saved'] and result['status'] == 'verified', result
        return {'disk': wait_saved(test['final']), 'disk_sha256': digest(file)}

    def dedupe():
        before = digest(file)
        result = mcp.call('batch', **draft)
        assert result.get('live') and result['status'] == 'verified' and result['run_id'] == edit_id, result
        assert get() == test['final'] and before == digest(file)
        other = MCP('mcp-receipt-probe')
        try:
            recovered = other.call('read_batch_run', run_id=edit_id)
            assert recovered['status'] == 'verified' and recovered['backend'] == 'live', recovered
        finally:
            mcp.trace.extend(other.trace)
            other.close()
        return {'recovered_run': recovered, 'final': get(), 'disk_sha256': before}

    try:
        if check('MCP discovers the native pane', discovery):
            check('Native query and outline', inspect)
            if check('Initial live value matches the independently read file', original_from_both):
                check('Later command failure rolls back the earlier live write', rollback)
                if check('Unsaved live batch is visible to MCP and leaves file bytes unchanged', unsaved):
                    if check('Explicit MCP save persists the live edit', explicit_save) and check(
                            'Default MCP set persists and verifies the edit', default_save):
                        check('Repeated run ID is inert and companion receipt survives a fresh MCP library', dedupe)
    finally:
        mcp.close()
        receipt['finished_utc'] = datetime.datetime.now(datetime.timezone.utc).isoformat()
        filename = root / f'native-{app}-receipt.json'
        filename.write_text(json.dumps(receipt, indent=2) + '\n')
        print(json.dumps({'app': app, 'checks': receipt['checks'], 'receipt': filename.name}, indent=2))


if __name__ == '__main__':
    if sys.argv[1] == 'probe':
        mcp = MCP()
        try:
            result = mcp.call('help')
            print(json.dumps({'documents': result.get('documents', []), 'note': result.get('note')}, indent=2))
        finally:
            mcp.close()
    else:
        for name in sys.argv[1:]:
            smoke(name)
