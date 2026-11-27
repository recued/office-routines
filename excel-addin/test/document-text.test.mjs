import assert from 'node:assert/strict';
import test from 'node:test';
import { applyLiveText, documentTextBatch } from '../dist/document-text.js';

test('Word checks every selected control before changing any text', async () => {
    function control(tag, bound) {
        return {
            id: tag, tag, type: 'PlainTextInline', text: 'Original',
            load() {},
            insertText(value) { this.text = value; },
            getOoxml() { return { value: tag + (bound ? ' bound' : '') }; },
        };
    }
    const title = control('Title', false);
    const customer = control('Customer', true);
    const controls = { items: [title, customer], load() {} };
    const document = { body: { getContentControls: () => controls }, changeTrackingMode: 'Off', load() {} };
    globalThis.Word = {
        run: (use) => use({ document, async sync() {} }),
    };
    globalThis.DOMParser = class {
        parseFromString(source) {
            const [tag, binding] = source.split(' ');
            const children = [{ localName: 'tag', getAttributeNS: () => tag }];
            if (binding) children.push({ localName: 'dataBinding' });
            return { getElementsByTagNameNS: () => [{ children }] };
        }
    };
    const edit = { target: 'Title', value: 'Weekly report' };
    const request = { app: 'word', edits: [edit, { target: 'Customer', value: 'North' }] };
    const guard = async () => {};
    await assert.rejects(applyLiveText('word', request, guard, 4096), /unbound content control/);
    assert.equal(title.text, 'Original');
    assert.equal(customer.text, 'Original');
    const set = { command: 'set', path: '/fields/Title', props: [{ name: 'text', value: edit.value }] };
    const blocked = await documentTextBatch('word', [set, { ...set, path: '/fields/Customer' }], guard, 4096);
    assert.equal(blocked.status, 'failed');
    assert.equal(blocked.failed_step, 2);
    assert.equal(title.text, 'Original');
    document.changeTrackingMode = 'TrackAll';
    assert.match((await documentTextBatch('word', [set], guard, 4096)).message, /Track Changes/);
    assert.equal(title.text, 'Original');
    document.changeTrackingMode = 'Off';
    assert.deepEqual(await applyLiveText('word', { app: 'word', edits: [edit] }, guard, 4096),
        [{ target: 'Title', before: 'Original', after: 'Weekly report' }]);
    assert.equal(title.text, 'Weekly report');
    const reply = await documentTextBatch('word', [
        { command: 'query', selector: 'field[name=Title]' },
        { ...set, props: [{ name: 'text', value: 'New draft' }] },
        { command: 'get', path: '/fields/Title' },
    ], guard, 4096);
    assert.equal(reply.status, 'verified');
    assert.equal(reply.results[0].matches[0].path, reply.results[2].path);
    assert.equal(reply.results[2].text, 'New draft');
});

test('PowerPoint live batches restore text and preserve conflicting edits on failure', async () => {
    for (const conflictingEdit of [false, true]) {
        const collection = (items) => ({ items, load() { return this; } });
        const title = { text: 'Q3', load() { return this; } };
        const note = { text: 'Ready', load() { return this; } };
        const shapes = collection([['1', 'Headline', title], ['2', 'Quarter note', note]].map(([id, name, textRange]) => ({
            id, name, type: 'TextBox', load() {}, textFrame: { hasText: true, textRange, load() { return this; } },
        })));
        const slides = collection([{ id: 's1', shapes }]);
        let failed = false;
        globalThis.PowerPoint = {
            run: (use) => use({
                presentation: { slides },
                async sync() {
                    if (note.text === 'Draft' && !failed) {
                        failed = true;
                        if (conflictingEdit) title.text = 'Manual update';
                        throw new Error('PowerPoint failed during the second write');
                    }
                },
            }),
        };
        const reply = await documentTextBatch('powerpoint', [
            { command: 'set', path: '/fields/Headline', props: [{ name: 'text', value: 'Q4' }] },
            { command: 'set', path: '/fields/Quarter%20note', props: [{ name: 'text', value: 'Draft' }] },
        ], async () => {}, 4096);
        assert.equal(reply.status, conflictingEdit ? 'unconfirmed' : 'rolled_back');
        assert.equal(reply.failed_step, 2);
        assert.equal(title.text, conflictingEdit ? 'Manual update' : 'Q3');
        assert.equal(note.text, 'Ready');
    }
});

test('PowerPoint preview preserves text and replay targets a unique named shape', async () => {
    function collection(items) { return { items, load() { return this; } }; }
    function textbox(id, name, text) {
        const textRange = { text, load() { return this; } };
        return { id, name, type: 'TextBox', load() {}, textFrame: { hasText: true, textRange, load() { return this; } } };
    }
    const title = textbox('1', 'Headline', 'Q3');
    const note = textbox('2', 'Note', 'Keep this');
    const other = textbox('3', 'Note', 'Other slide');
    const slides = collection([
        { id: 's1', shapes: collection([title, note]) },
        { id: 's2', shapes: collection([other]) },
    ]);
    globalThis.PowerPoint = { run: (use) => use({ presentation: { slides }, async sync() {} }) };
    const request = { app: 'powerpoint', edits: [{ target: 'Headline', value: 'Q4' }] };
    const guard = async () => {};
    const expected = [{ target: 'Headline', before: 'Q3', after: 'Q4' }];
    assert.deepEqual(await applyLiveText('powerpoint', { ...request, preview: true }, guard, 4096), expected);
    assert.equal(title.textFrame.textRange.text, 'Q3');
    const ambiguous = { ...request, edits: [...request.edits, { target: 'Note', value: 'Replace' }] };
    await assert.rejects(applyLiveText('powerpoint', ambiguous, guard, 4096), /ambiguous/);
    assert.equal(title.textFrame.textRange.text, 'Q3');
    assert.deepEqual(await applyLiveText('powerpoint', request, guard, 4096), expected);
    assert.equal(title.textFrame.textRange.text, 'Q4');
    assert.equal(note.textFrame.textRange.text, 'Keep this');
    assert.equal(other.textFrame.textRange.text, 'Other slide');
});
