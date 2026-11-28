"""Check officeroutines_copy against desktop Office.

A copy of an open document holds what Office shows, unsaved changes
included, while the saved file does not; a PDF comes from Office; and a
closed file copies as saved, or opens with its pane for a PDF. Run from the
staged folder after the other checks: python3 native_copy.py
Writes native-copy-receipt.json.
"""
import datetime
import json
import re
import shutil
import time

from native_driver import MCP, digest, root, slide_shapes, specs, word_fields, workbook_values

# Inside the folder the MCP server allows, as any copy must be.
copies = root / 'fixtures' / 'copies'
copies.mkdir(exist_ok=True)
stamp = int(time.time())
edits = {
    'excel': ('/Sheet1/B2', {'name': 'value', 'number': 4000 + stamp % 1000 + 0.5}),
    'word': ('/fields/Customer%20Name', {'name': 'text', 'value': f'Copied on screen {stamp}'}),
    'powerpoint': ('/fields/Quarter%20Title', {'name': 'text', 'value': f'Copied on screen {stamp}'}),
}
extensions = {'excel': '.xlsx', 'word': '.docx', 'powerpoint': '.pptx'}


def marked(app, file):
    """What the edited place holds in a saved file, read without OfficeRoutines."""
    if app == 'excel':
        return workbook_values(file)['B2'][0]
    if app == 'word':
        return word_fields(file)['Customer Name']
    return slide_shapes(file)['Quarter Title']['text']


def mark(app):
    prop = edits[app][1]
    return prop.get('number', prop.get('value'))


def pages(file):
    data = file.read_bytes()
    assert data.startswith(b'%PDF-') and b'%%EOF' in data[-2048:], f'{file.name} is not a whole PDF'
    count = len(re.findall(rb'/Type\s*/Page[^s]', data))
    assert count >= 1, f'{file.name} has no pages'
    return count


mcp = MCP()
receipt = {'commit': (root / 'commit.txt').read_text().strip(), 'binary_sha256': digest(root / 'ofrt'),
           'checks': [], 'trace': mcp.trace}


def check(name, fn):
    try:
        proof = fn()
    except Exception as error:  # recorded; the next check still runs
        receipt['checks'].append({'name': name, 'passed': False, 'error': f'{type(error).__name__}: {error}'})
        print('FAIL', name, '|', str(error)[:300], flush=True)
        return
    receipt['checks'].append({'name': name, 'passed': True, 'proof': proof})
    print('PASS', name, flush=True)


def open_copy(app):
    def run():
        alias, file = specs[app]['alias'], root / 'fixtures' / specs[app]['name']
        path, prop = edits[app]
        mcp.call('set', file=alias, path=path, props=[prop], save=False, run_id=f'copy-{app}-{stamp}')
        target = copies / f'{app} on screen{extensions[app]}'
        result = mcp.call('copy', file=alias, to=str(target))
        assert result.get('live') and result['format'] == 'document' and result['bytes'] == target.stat().st_size, result
        assert marked(app, target) == mark(app), (marked(app, target), mark(app))
        assert marked(app, file) != mark(app), 'the saved file already had the change on screen'
        pdf = copies / f'{app} on screen.pdf'
        made = mcp.call('copy', file=alias, to=str(pdf))
        assert made.get('live') and made['format'] == 'pdf', made
        return {'copy_bytes': result['bytes'], 'pdf_bytes': made['bytes'], 'pdf_pages': pages(pdf)}
    return run


def closed_copy():
    source = root / 'fixtures' / specs['copy']['word']['name']
    target = copies / 'closed copy.docx'
    result = mcp.call('copy', file=str(source), to=str(target))
    assert not result.get('live') and digest(target) == digest(source), result
    pdf = copies / 'closed.pdf'
    made = mcp.call('copy', file=str(source), to=str(pdf))
    assert made.get('live') and made['format'] == 'pdf' and 'to make the PDF' in made.get('note', ''), made
    refused = mcp.call('copy', expected_error=True, file=str(source), to=str(target))
    return {'pdf_pages': pages(pdf), 'note': made.get('note'), 'refused_existing': bool(refused is not None)}


try:
    for app in ('excel', 'word', 'powerpoint'):
        check(f'{app}: a copy holds the change on screen and a PDF comes from Office', open_copy(app))
    check('a closed file copies as saved, and opens with its pane for a PDF', closed_copy)
finally:
    mcp.close()
    receipt['finished_utc'] = datetime.datetime.now(datetime.timezone.utc).isoformat()
    (root / 'native-copy-receipt.json').write_text(json.dumps(receipt, indent=2) + '\n')
    print(json.dumps({'passed': sum(c['passed'] for c in receipt['checks']), 'checks': len(receipt['checks'])}))
