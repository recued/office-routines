import assert from 'node:assert/strict';
import test from 'node:test';
import { applyLiveText } from '../dist/document-text.js';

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
    assert.deepEqual(await applyLiveText('word', { app: 'word', edits: [edit] }, guard, 4096),
        [{ target: 'Title', before: 'Original', after: 'Weekly report' }]);
    assert.equal(title.text, 'Weekly report');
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
