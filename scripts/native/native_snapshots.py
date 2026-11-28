"""Check the pane's copy-based undo on real PowerPoint and Word.

Run on the test Mac from the test folder, with both fixtures open in Office
and their panes paired:  python3 native_snapshots.py
Each document is saved once first, so its baseline is what Office itself
writes. Every rollback then runs unsaved; a second save is compared with the
baseline by an independent OOXML reader. Writes native-snapshots-receipt.json.
"""
import datetime
import json
import subprocess
import time

from native_driver import MCP, digest, root, specs

from ooxml_read import comparable, deck_summary, word_summary


def office_build(app):
    return subprocess.check_output(['/usr/libexec/PlistBuddy', '-c', 'Print CFBundleVersion',
                                    f'/Applications/Microsoft {app}.app/Contents/Info.plist'], text=True).strip()


deck = root / 'fixtures' / specs['powerpoint']['name']
ppt = specs['powerpoint']['alias']
doc = root / 'fixtures' / specs['word']['name']
wd = specs['word']['alias']
prefix = f'snap-{int(time.time())}'
mcp = MCP()
receipt = {'commit': (root / 'commit.txt').read_text().strip(), 'binary_sha256': digest(root / 'ofrt'),
           'office_build': {'powerpoint': office_build('PowerPoint'), 'word': office_build('Word')},
           'checks': [], 'trace': mcp.trace}
state = {}


def check(name, fn):
    try:
        proof = fn()
    except Exception as error:  # a failed check is recorded, and later checks still run
        receipt['checks'].append({'name': name, 'passed': False, 'error': f'{type(error).__name__}: {error}'})
        print('FAIL', name, '|', str(error)[:300], flush=True)
        return False
    receipt['checks'].append({'name': name, 'passed': True, 'proof': proof})
    print('PASS', name, flush=True)
    return True


def output(result, index=0):
    return result['results'][index]['output']


def get(alias, path):
    return output(mcp.call('get', file=alias, path=path))


def children(alias, path):
    return get(alias, path)['children']


def failing_batch(alias, run, commands, step):
    result = mcp.call('batch', expected_error=True, file=alias, save=False, run_id=f'{prefix}-{run}', commands=commands)
    assert result.get('live') and result['status'] == 'rolled_back' and result['failed_step'] == step, result
    return {'status': result['status'], 'failed_step': result['failed_step'], 'message': result.get('message')}


def save(alias, file):
    before = digest(file)
    result = mcp.call('save', file=alias)
    assert result.get('live') and result['saved'], result
    for _ in range(40):
        if digest(file) != before:
            break
        time.sleep(0.25)
    return {'changed_on_disk': digest(file) != before, 'sha256': digest(file)}


def index_of(items, name, key='name'):
    found = [i for i, item in enumerate(items) if item.get(key) == name]
    assert len(found) == 1, (name, items)
    return found[0] + 1


def set_text(path, text):
    return {'command': 'set', 'path': path, 'props': [{'name': 'text', 'value': text}]}


# ─── PowerPoint ────────────────────────────────────────────────────────────

def deck_listed():
    [listed] = [d for d in mcp.call('help').get('documents', []) if d.get('alias') == ppt]
    assert 'remove' in listed['commands'] and 'PowerPointApi 1.8' not in listed.get('note', ''), listed
    return listed


def deck_baseline():
    title = get(ppt, '/slide[1]/shape[1]')['text']
    mcp.call('set', file=ppt, path='/slide[1]/shape[1]', props=[{'name': 'text', 'value': title}], save=False, run_id=f'{prefix}-touch')
    saved = save(ppt, deck)
    state['deck'] = deck_summary(deck)
    state['shapes'] = children(ppt, '/slide[1]')
    assert len(state['deck']['slides']) == 2, state['deck']
    return {'saved': saved, 'deck': state['deck'], 'live_shapes': state['shapes']}


def fill_rolls_back():
    proof = failing_batch(ppt, 'fill', [
        {'command': 'set', 'path': '/slide[1]/shape[2]', 'props': [{'name': 'fill', 'value': '#26C485'}]},
        {'command': 'get', 'path': '/slide[99]/shape[1]'}], 2)
    fill = get(ppt, '/slide[1]/shape[2]').get('fill')
    assert fill == 'none', fill
    return {**proof, 'fill_after': fill}


def picture_comes_back():
    logo = index_of(state['shapes'], 'Logo')
    proof = failing_batch(ppt, 'picture', [{'command': 'remove', 'path': f'/slide[1]/shape[{logo}]'},
                                           {'command': 'get', 'path': '/slide[99]'}], 2)
    after = children(ppt, '/slide[1]')
    assert [(s['name'], s['type']) for s in after] == [(s['name'], s['type']) for s in state['shapes']], after
    return {**proof, 'shapes_after': after}


def earlier_steps_find_the_slide():
    accent = index_of(state['shapes'], 'Accent Box')
    notes = index_of(state['shapes'], 'Notes')
    title = get(ppt, '/fields/Quarter%20Title')['text']
    proof = failing_batch(ppt, 'chain', [
        set_text('/fields/Quarter%20Title', 'Temporary title'),
        {'command': 'set', 'path': f'/slide[1]/shape[{accent}]', 'props': [{'name': 'fill', 'value': '#FF0000'}]},
        {'command': 'remove', 'path': f'/slide[1]/shape[{notes}]'},
        {'command': 'get', 'path': '/slide[99]'}], 4)
    after_title = get(ppt, '/fields/Quarter%20Title')['text']
    after_fill = get(ppt, f'/slide[1]/shape[{accent}]').get('fill')
    after = children(ppt, '/slide[1]')
    assert after_title == title and after_fill == '#4472C4', (after_title, after_fill)
    assert [s['name'] for s in after] == [s['name'] for s in state['shapes']], after
    return {**proof, 'title': after_title, 'accent_fill': after_fill}


def slide_comes_back():
    proof = failing_batch(ppt, 'slide', [{'command': 'remove', 'path': '/slide[2]'}, {'command': 'get', 'path': '/slide[99]'}], 2)
    slides = children(ppt, '/')
    second = children(ppt, '/slide[2]')
    assert len(slides) == 2 and [s['name'] for s in second] == ['Second Body'], (slides, second)
    return {**proof, 'slides': len(slides), 'second': second}


def deck_saved_as_before():
    saved = save(ppt, deck)
    final = deck_summary(deck)
    same = comparable(final) == comparable(state['deck'])
    ids = [[s['id'] for s in slide['shapes']] for slide in final['slides']]
    ids_before = [[s['id'] for s in slide['shapes']] for slide in state['deck']['slides']]
    assert same, {'before': comparable(state['deck']), 'after': comparable(final)}
    return {'saved': saved, 'shape_ids_kept': ids == ids_before, 'ids_before': ids_before, 'ids_after': ids}


def removal_stays_removed():
    notes = index_of(children(ppt, '/slide[1]'), 'Notes')
    result = mcp.call('batch', file=ppt, save=False, run_id=f'{prefix}-commit',
                      commands=[{'command': 'remove', 'path': f'/slide[1]/shape[{notes}]'}])
    assert result['status'] == 'verified', result
    after = [s['name'] for s in children(ppt, '/slide[1]')]
    assert 'Notes' not in after, after
    return {'status': result['status'], 'shapes_after': after}


# ─── Word ──────────────────────────────────────────────────────────────────

def doc_listed():
    [listed] = [d for d in mcp.call('help').get('documents', []) if d.get('alias') == wd]
    return listed


def doc_baseline():
    first = get(wd, '/body/p[1]')['text']
    mcp.call('set', file=wd, path='/body/p[1]', props=[{'name': 'text', 'value': first}], save=False, run_id=f'{prefix}-wtouch')
    saved = save(wd, doc)
    state['doc'] = word_summary(doc)
    state['paragraphs'] = children(wd, '/body')
    state['rich'] = index_of(state['paragraphs'], 'Bold lead italic middle plain end.', key='text')
    rich = [p for p in state['doc'] if p['text'] == 'Bold lead italic middle plain end.']
    assert len(rich) == 1 and len(rich[0]['runs']) >= 3, rich
    return {'saved': saved, 'doc': state['doc'], 'rich_index': state['rich']}


def paragraph_edit_comes_back():
    path = f"/body/p[{state['rich']}]"
    proof = failing_batch(wd, 'para', [
        {'command': 'set', 'path': path, 'props': [{'name': 'text', 'value': 'Flattened'}, {'name': 'style', 'value': 'Heading 1'}]},
        set_text('/body/p[999]', 'x')], 2)
    after = get(wd, path)
    before = state['paragraphs'][state['rich'] - 1]
    assert (after['text'], after['style']) == (before['text'], before['style']), (after, before)
    return {**proof, 'after': after}


def paragraph_removal_comes_back():
    path = f"/body/p[{state['rich']}]"
    proof = failing_batch(wd, 'para-remove', [{'command': 'remove', 'path': path}, set_text('/body/p[999]', 'x')], 2)
    after = children(wd, '/body')
    assert [(p['text'], p['style']) for p in after] == [(p['text'], p['style']) for p in state['paragraphs']], after
    return {**proof, 'paragraphs': len(after)}


def doc_saved_as_before():
    saved = save(wd, doc)
    final = word_summary(doc)
    assert final == state['doc'], {'before': state['doc'], 'after': final}
    return {'saved': saved, 'rich_runs': [p['runs'] for p in final if p['text'] == 'Bold lead italic middle plain end.']}


try:
    if check('PowerPoint lists live removals with no refusal note', deck_listed) and \
            check('PowerPoint baseline as PowerPoint saves it', deck_baseline):
        check('A fill change a later command fails is rolled back', fill_rolls_back)
        check('A removed picture comes back from the slide copy', picture_comes_back)
        check('Undo steps before a removal find the restored slide and its shapes', earlier_steps_find_the_slide)
        check('A removed slide comes back in its place', slide_comes_back)
        check('After the rollbacks the saved deck matches the baseline', deck_saved_as_before)
        check('A removal that succeeds stays removed', removal_stays_removed)
    if check('Word lists the document', doc_listed) and check('Word baseline as Word saves it', doc_baseline):
        check('A paragraph edit a later command fails comes back', paragraph_edit_comes_back)
        check('A removed paragraph comes back in its place', paragraph_removal_comes_back)
        check('After the rollbacks the saved document matches the baseline, runs included', doc_saved_as_before)
finally:
    mcp.close()
    receipt['finished_utc'] = datetime.datetime.now(datetime.timezone.utc).isoformat()
    (root / 'native-snapshots-receipt.json').write_text(json.dumps(receipt, indent=2) + '\n')
    print(json.dumps({'passed': sum(c['passed'] for c in receipt['checks']), 'checks': len(receipt['checks'])}))
