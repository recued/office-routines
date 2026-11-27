import assert from 'node:assert/strict';
import { test } from 'node:test';
import { applyOfficeCommands, undoOfficeCommands, commitOfficeCommands } from '../dist/office-commands.js';

const prop = (name, field, value) => ({ name, [field]: value });

function supports({ typed = true } = {}) {
    globalThis.Office = { context: { requirements: {
        isSetSupported: (set, version) => typed || !(set === 'ExcelApi' && version === '1.16'),
    } } };
}

// A workbook with one sheet. Like Excel, it reads text given as values the way
// typing it would, so "007" becomes the number 7; valuesAsJson keeps the type.
function excel({ cells = {}, typed = true, readOnly = false, tables = [] } = {}) {
    supports({ typed });
    const grid = new Map(Object.entries(cells));
    const formats = new Map();
    const font = { bold: false, italic: false, color: '#000000', load() {} };
    const fill = { color: '#FFFFFF', load() {}, clear() { this.color = '#FFFFFF'; } };
    const columnNumber = (name) => [...name].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
    const columnName = (n) => { let s = ''; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s; };
    const span = (address) => {
        const [start, end = start] = address.split(':');
        const [c1, r1] = [columnNumber(start.replace(/\d/g, '')), Number(start.replace(/\D/g, ''))];
        const [c2, r2] = [columnNumber(end.replace(/\d/g, '')), Number(end.replace(/\D/g, ''))];
        return Array.from({ length: r2 - r1 + 1 }, (_, r) => Array.from({ length: c2 - c1 + 1 }, (_, c) => `${columnName(c1 + c)}${r1 + r}`));
    };
    const typedText = (text) => (typeof text === 'string' && text.trim() !== '' && !Number.isNaN(Number(text)) ? Number(text) : text);
    const json = (cell) => {
        const value = cell?.value ?? '';
        if (value === '') return { type: 'Empty', basicValue: '' };
        if (typeof value === 'string') return { type: 'String', basicValue: value };
        if (typeof value === 'number') return { type: 'Double', basicValue: value };
        return { type: 'Boolean', basicValue: value };
    };
    const range = (address) => {
        const keys = span(address);
        const each = (write) => keys.forEach((row, r) => row.forEach((key, c) => write(key, r, c)));
        return {
            address: `Sheet1!${address}`, rowCount: keys.length, columnCount: keys[0].length, load() { return this; },
            get values() { return keys.map((row) => row.map((key) => grid.get(key)?.value ?? '')); },
            set values(v) { each((key, r, c) => grid.set(key, { value: typedText(v[r][c]) })); },
            get valuesAsJson() { return keys.map((row) => row.map((key) => json(grid.get(key)))); },
            set valuesAsJson(v) { each((key, r, c) => grid.set(key, { value: v[r][c].type === 'Empty' ? '' : v[r][c].basicValue })); },
            get formulas() { return keys.map((row) => row.map((key) => grid.get(key)?.formula ?? grid.get(key)?.value ?? '')); },
            set formulas(v) {
                each((key, r, c) => {
                    const f = v[r][c];
                    grid.set(key, typeof f === 'string' && f.startsWith('=') ? { value: 0, formula: f.toUpperCase() } : { value: typedText(f) });
                });
            },
            get text() { return this.values.map((row) => row.map(String)); },
            get numberFormat() { return keys.map((row) => row.map((key) => formats.get(key) ?? 'General')); },
            set numberFormat(v) { each((key, r, c) => formats.set(key, v[r][c])); },
            format: { font, fill },
            clear() { keys.flat().forEach((key) => grid.delete(key)); },
            getCell(r, c) { return range(keys[r][c]); },
        };
    };
    const sheet = { name: 'Sheet1', position: 0, load() { return this; }, getRange: range };
    const workbook = {
        readOnly, load() {},
        worksheets: { items: [sheet], load() {}, getItem(name) { if (name !== 'Sheet1') throw new Error(`Sheet not found: ${name}`); return sheet; } },
        tables: { load() {}, items: tables.map(({ name, address }) => ({
            name, worksheet: { name: 'Sheet1', load() { return this; } }, getRange: () => ({ address: `Sheet1!${address}`, load() { return this; } }),
        })) },
    };
    globalThis.Excel = { run: (use) => use({ sync: async () => {}, workbook }), ClearApplyTo: { contents: 'Contents' } };
    return grid;
}

test('a live edit keeps the type the caller gave, reads it back, and undoes to the original value and type', async () => {
    const grid = excel({ cells: { A1: { value: 'Branch' }, B2: { value: 125 }, C2: { value: 0, formula: '=B2*2' } } });
    const report = await applyOfficeCommands('excel', [
        { command: 'set', path: '/Sheet1/B2', props: [prop('value', 'value', '123')] },
        { command: 'get', path: '/Sheet1/A1:C2' },
    ]);
    assert.equal(report.failed, undefined, report.message);
    assert.equal(grid.get('B2').value, '123', 'text that looks like a number stays text');
    assert.deepEqual(report.results[1].output.values[1], [null, '123', 0]);
    assert.equal(report.undo.length, 1, 'only the change has an undo step');
    await undoOfficeCommands('excel', [...report.undo].reverse());
    assert.equal(grid.get('B2').value, 125);
    assert.equal(grid.get('C2').formula, '=B2*2', 'other cells keep their formulas');
});

test('a write that Excel reads back differently is undone with the commands before it', async () => {
    const grid = excel({ cells: { A1: { value: 'Pending' }, B1: { value: 'x' } }, typed: false });
    const report = await applyOfficeCommands('excel', [
        { command: 'set', path: '/Sheet1/A1', props: [prop('value', 'value', 'Reviewed')] },
        { command: 'set', path: '/Sheet1/B1', props: [prop('value', 'value', '007')] },
    ]);
    assert.equal(report.failed, 1);
    assert.match(report.message, /read back a different value/);
    assert.equal(grid.get('B1').value, 7, 'without typed cells Excel stored the text as a number');
    assert.equal(report.undo.length, 2, 'the failed write is undone too');
    await undoOfficeCommands('excel', [...report.undo].reverse());
    assert.deepEqual([grid.get('A1').value, grid.get('B1').value], ['Pending', 'x']);
});

test('a failed command stops the batch, keeps the earlier undo steps, and keeps no cleanup', async () => {
    const grid = excel({ cells: { A1: { value: 'Pending' } } });
    const report = await applyOfficeCommands('excel', [
        { command: 'set', path: '/Sheet1/A1', props: [prop('value', 'value', 'Reviewed')] },
        { command: 'set', path: '/NoSuchSheet/A1', props: [prop('value', 'value', 'x')] },
        { command: 'set', path: '/Sheet1/A1', props: [prop('value', 'value', 'never tried')] },
    ]);
    assert.equal(report.failed, 1);
    assert.match(report.message, /Sheet not found/);
    assert.equal(report.results.length, 2, 'the command after the failure is not tried');
    assert.deepEqual(report.commit, []);
    assert.equal(grid.get('A1').value, 'Reviewed');
    await undoOfficeCommands('excel', [...report.undo].reverse());
    assert.equal(grid.get('A1').value, 'Pending');
});

test('a read-only workbook, an unknown property, or a bare colour is refused before anything is written', async () => {
    let grid = excel({ cells: { A1: { value: 'Keep' } }, readOnly: true });
    const readOnly = await applyOfficeCommands('excel', [{ command: 'set', path: '/Sheet1/A1', props: [prop('value', 'value', 'x')] }]);
    assert.match(readOnly.message, /read-only/);
    assert.deepEqual(readOnly.undo, []);
    assert.equal(grid.get('A1').value, 'Keep');
    grid = excel({ cells: { A1: { value: 'Keep' } } });
    for (const [extra, pattern] of [[prop('color', 'value', '#FF0000'), /font\.color/], [prop('wobble', 'value', 'x'), /wobble cannot be set/]]) {
        const refused = await applyOfficeCommands('excel', [{ command: 'set', path: '/Sheet1/A1', props: [prop('value', 'value', 'x'), extra] }]);
        assert.match(refused.message, pattern);
        assert.deepEqual(refused.undo, []);
        assert.equal(grid.get('A1').value, 'Keep', 'the property before the refused one was not written either');
    }
    const missing = await applyOfficeCommands('excel', [{ command: 'add', parent: '/Sheet1', type: 'chart' }]);
    assert.match(missing.message, /Close the document to change the saved file instead/);
});

test('an undo leaves a cell someone changed since and reports it, restoring the rest', async () => {
    const grid = excel({ cells: { B2: { value: 1 }, B3: { value: 2 } } });
    const report = await applyOfficeCommands('excel', [{ command: 'set', path: '/Sheet1/B2:B3', props: [prop('value', 'number', 300)] }]);
    assert.equal(report.failed, undefined, report.message);
    grid.set('B3', { value: 999 });
    await assert.rejects(undoOfficeCommands('excel', report.undo), /changed after the transaction wrote it/);
    assert.deepEqual([grid.get('B2').value, grid.get('B3').value], [1, 999]);
});

test('a formula reads back in Excel\'s own case, and its undo restores the value it replaced', async () => {
    const grid = excel({ cells: { B1: { value: 125 }, C1: { value: 'note' } } });
    const report = await applyOfficeCommands('excel', [{ command: 'set', path: '/Sheet1/C1', props: [prop('formula', 'value', 'b1*2')] }]);
    assert.equal(report.failed, undefined, report.message);
    assert.equal(grid.get('C1').formula, '=B1*2');
    await undoOfficeCommands('excel', report.undo);
    assert.deepEqual(grid.get('C1'), { value: 'note' });
});

test('sheets and tables are found by type and by name, with paths their ranges can be read by', async () => {
    excel({ cells: { A1: { value: 'Branch' } }, tables: [{ name: 'Sales', address: 'A1:C4' }, { name: 'Costs', address: 'E1:F3' }] });
    const report = await applyOfficeCommands('excel', [
        { command: 'get', path: '/' },
        { command: 'query', selector: 'table[name=Sales]' },
        { command: 'query', selector: 'sheet' },
        { command: 'view', mode: 'outline' },
    ]);
    assert.equal(report.failed, undefined, report.message);
    assert.deepEqual(report.results[0].output.children.map((child) => child.path), ['/Sheet1', '/Sheet1/A1:C4', '/Sheet1/E1:F3']);
    assert.deepEqual(report.results[1].output.results, [{ type: 'table', name: 'Sales', path: '/Sheet1/A1:C4' }]);
    assert.equal(report.results[2].output.results[0].path, '/Sheet1');
    assert.equal(report.results[3].output.tables.length, 2);
    const large = await applyOfficeCommands('excel', [{ command: 'get', path: '/Sheet1/A1:Z40' }], async () => {}, 2048);
    assert.match(large.message, /exceed/, 'a reply never outgrows its frame');
});

// A document: paragraphs, and plain-text content controls named by their tags.
function word({ paragraphs = [], controls = [], tracking = 'Off' } = {}) {
    supports();
    const items = paragraphs.map((text) => ({ text, style: 'Normal' }));
    const proxy = (p) => ({
        get text() { return p.text; }, get style() { return p.style; }, set style(v) { p.style = v; }, load() {},
        insertText(text) { p.text = text; },
        insertParagraph(text, where) {
            const added = { text, style: 'Normal' };
            items.splice(items.indexOf(p) + (where === 'After' ? 1 : 0), 0, added);
            return proxy(added);
        },
        delete() { items.splice(items.indexOf(p), 1); },
    });
    const fields = controls.map(({ tag, text, bound = false }) => ({
        id: tag, tag, type: 'PlainTextInline', text, placeholderText: '', cannotEdit: false, removeWhenEdited: false,
        load() {}, insertText(value) { this.text = value; },
        getOoxml() { return { value: tag + (bound ? ' bound' : '') }; },
    }));
    const document = {
        changeTrackingMode: tracking, load() {},
        body: {
            paragraphs: { load() {}, get items() { return items.map(proxy); } },
            insertParagraph(text) { const added = { text, style: 'Normal' }; items.push(added); return proxy(added); },
            getContentControls: () => ({ items: fields, load() {} }),
        },
    };
    globalThis.Word = {
        run: (use) => use({ sync: async () => {}, document }),
        InsertLocation: { replace: 'Replace', before: 'Before', after: 'After', end: 'End' },
    };
    globalThis.DOMParser = class {
        parseFromString(source) {
            const [tag, binding] = source.split(' ');
            const children = [{ localName: 'tag', getAttributeNS: () => tag }];
            if (binding) children.push({ localName: 'dataBinding' });
            return { getElementsByTagNameNS: () => [{ children }] };
        }
    };
    return { document, items, fields };
}

test('live paragraph edits undo in reverse, and Word refuses them with Track Changes on', async () => {
    const { document, items } = word({ paragraphs: ['Second', 'Third'] });
    const report = await applyOfficeCommands('word', [
        { command: 'add', parent: '/body', type: 'paragraph', index: 0, props: [prop('text', 'value', 'First')] },
        { command: 'set', path: '/body/p[3]', props: [prop('text', 'value', 'Last'), prop('style', 'value', 'Heading 1')] },
        { command: 'remove', path: '/body/p[2]' },
        { command: 'view', mode: 'text' },
    ]);
    assert.equal(report.failed, undefined, report.message);
    assert.deepEqual(items.map((p) => p.text), ['First', 'Last']);
    assert.match(report.results[3].output, /\[\/body\/p\[2\]\] Last/);
    await undoOfficeCommands('word', [...report.undo].reverse());
    assert.deepEqual(items.map((p) => [p.text, p.style]), [['Second', 'Normal'], ['Third', 'Normal']]);
    const lines = await applyOfficeCommands('word', [{ command: 'set', path: '/body/p[1]', props: [prop('text', 'value', 'one\ntwo')] }]);
    assert.match(lines.message, /one line/);
    document.changeTrackingMode = 'TrackAll';
    const tracked = await applyOfficeCommands('word', [{ command: 'set', path: '/body/p[1]', props: [prop('text', 'value', 'x')] }]);
    assert.match(tracked.message, /Track Changes/);
    assert.deepEqual(items.map((p) => p.text), ['Second', 'Third']);
});

test('Word named text is found by name, written, read back, and undone unless someone changed it since', async () => {
    const { document, fields } = word({ controls: [{ tag: 'Title', text: 'Original' }, { tag: 'Customer', text: 'Acme', bound: true }] });
    const [title, customer] = fields;
    const report = await applyOfficeCommands('word', [
        { command: 'query', selector: 'field[name=Title]' },
        { command: 'set', path: '/fields/Title', props: [prop('text', 'value', 'New draft')] },
        { command: 'get', path: '/fields/Title' },
    ]);
    assert.equal(report.failed, undefined, report.message);
    assert.equal(report.results[0].output.results[0].path, '/fields/Title');
    assert.equal(report.results[2].output.text, 'New draft');
    await undoOfficeCommands('word', [...report.undo].reverse());
    assert.equal(title.text, 'Original');

    const again = await applyOfficeCommands('word', [{ command: 'set', path: '/fields/Title', props: [prop('text', 'value', 'Second')] }]);
    title.text = 'Typed by hand';
    await assert.rejects(undoOfficeCommands('word', again.undo), /changed after the transaction wrote it/);
    assert.equal(title.text, 'Typed by hand');

    const bound = await applyOfficeCommands('word', [{ command: 'set', path: '/fields/Customer', props: [prop('text', 'value', 'North')] }]);
    assert.match(bound.message, /unbound content control/);
    assert.equal(customer.text, 'Acme');
    document.changeTrackingMode = 'TrackAll';
    const tracked = await applyOfficeCommands('word', [{ command: 'set', path: '/fields/Title', props: [prop('text', 'value', 'x')] }]);
    assert.match(tracked.message, /Track Changes/);
    assert.equal(title.text, 'Typed by hand');
});

test('PowerPoint named text: a write that fails partway is undone, and a conflicting edit is kept', async () => {
    for (const conflictingEdit of [false, true]) {
        supports();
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
        const report = await applyOfficeCommands('powerpoint', [
            { command: 'set', path: '/fields/Headline', props: [prop('text', 'value', 'Q4')] },
            { command: 'set', path: '/fields/Quarter%20note', props: [prop('text', 'value', 'Draft')] },
        ]);
        assert.equal(report.failed, 1);
        assert.equal(report.undo.length, 2, 'the interrupted write is undone too');
        const undone = undoOfficeCommands('powerpoint', [...report.undo].reverse());
        if (conflictingEdit) await assert.rejects(undone, /changed after the transaction wrote it/);
        else await undone;
        assert.equal(note.text, 'Ready');
        assert.equal(title.text, conflictingEdit ? 'Manual update' : 'Q3');
    }
});

// A deck: slides with text shapes, addressed by position.
function powerpoint(slideTexts) {
    supports();
    let next = 1;
    const slides = slideTexts.map((texts) => ({ id: `s${next++}`, shapes: texts.map((text) => ({ id: `h${next++}`, name: 'Box', type: 'TextBox', left: 1, top: 2, width: 3, height: 4, text })) }));
    const shapeProxy = (slide, s) => ({
        get id() { return s.id; }, get name() { return s.name; }, get type() { return s.type; },
        get left() { return s.left; }, set left(v) { s.left = v; }, get top() { return s.top; }, set top(v) { s.top = v; },
        get width() { return s.width; }, set width(v) { s.width = v; }, get height() { return s.height; }, set height(v) { s.height = v; },
        textFrame: { textRange: { load() {}, get text() { return s.text; }, set text(v) { s.text = v; } } },
        load() {}, delete() { slide.shapes.splice(slide.shapes.indexOf(s), 1); },
    });
    const slideProxy = (slide) => ({
        get id() { return slide.id; },
        delete() { slides.splice(slides.indexOf(slide), 1); },
        shapes: {
            load() {}, get items() { return slide.shapes.map((s) => shapeProxy(slide, s)); },
            getItem(id) { return shapeProxy(slide, slide.shapes.find((s) => s.id === id)); },
            addTextBox(text, box) { const s = { id: `h${next++}`, name: 'Box', type: 'TextBox', text, ...box }; slide.shapes.push(s); return shapeProxy(slide, s); },
        },
    });
    globalThis.PowerPoint = {
        run: (use) => use({ sync: async () => {}, presentation: { slides: {
            load() {}, get items() { return slides.map(slideProxy); },
            add() { slides.push({ id: `s${next++}`, shapes: [] }); },
            getItem(id) { return slideProxy(slides.find((s) => s.id === id)); },
        } } }),
    };
    return slides;
}

test('live deck edits undo: shape text comes back and an added slide goes', async () => {
    const slides = powerpoint([['Totals']]);
    const report = await applyOfficeCommands('powerpoint', [
        { command: 'set', path: '/slide[1]/shape[1]', props: [prop('text', 'value', 'Q3 totals')] },
        { command: 'add', parent: '/', type: 'slide' },
        { command: 'add', parent: '/slide[2]', type: 'shape', props: [prop('text', 'value', 'New')] },
    ]);
    assert.equal(report.failed, undefined, report.message);
    assert.equal(slides.length, 2);
    assert.equal(slides[0].shapes[0].text, 'Q3 totals');
    assert.equal(slides[1].shapes[0].text, 'New');
    await undoOfficeCommands('powerpoint', [...report.undo].reverse());
    assert.equal(slides.length, 1);
    assert.equal(slides[0].shapes[0].text, 'Totals');
    await commitOfficeCommands('powerpoint', []);
});
