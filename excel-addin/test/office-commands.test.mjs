import assert from 'node:assert/strict';
import { test } from 'node:test';
import { applyOfficeCommands, undoOfficeCommands, commitOfficeCommands } from '../dist/office-commands.js';

const prop = (name, field, value) => ({ name, [field]: value });

function supports({ typed = true, slideCopies = true } = {}) {
    globalThis.Office = { context: { requirements: {
        isSetSupported: (set, version) => (typed || !(set === 'ExcelApi' && version === '1.16')) &&
            (slideCopies || !(set === 'PowerPointApi' && version === '1.8')),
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
// A paragraph may hold formatted runs, which writing its text flattens. Like
// Word, its OOXML copy keeps them; with addsParagraph, putting a copy back adds
// an empty paragraph after it, and with keepsMark the paragraph keeps its style.
// Like Word, the document's last paragraph is never deleted, only emptied.
function word({ paragraphs = [], controls = [], tracking = 'Off', addsParagraph = false, keepsMark = false, ignoresCopy = false, failsDelete = false, ignoresDelete = false } = {}) {
    supports();
    let failure = null;
    const items = paragraphs.map((p) => (typeof p === 'string' ? { text: p, style: 'Normal' } : { style: 'Normal', ...p }));
    const proxy = (p) => ({
        get text() { return p.text; }, get style() { return p.style; }, set style(v) { p.style = v; }, load() {},
        insertText(text) { p.text = text; delete p.runs; },
        getOoxml() { return { value: JSON.stringify(p) }; },
        insertOoxml(ooxml) {
            if (ignoresCopy) return;
            const style = p.style;
            for (const key of Object.keys(p)) delete p[key];
            Object.assign(p, JSON.parse(ooxml), keepsMark ? { style } : {});
            if (addsParagraph) items.splice(items.indexOf(p) + 1, 0, { text: '', style: 'Normal' });
        },
        insertParagraph(text, where) {
            const added = { text, style: 'Normal' };
            items.splice(items.indexOf(p) + (where === 'After' ? 1 : 0), 0, added);
            return proxy(added);
        },
        delete() {
            if (failsDelete) failure = new Error('Word could not delete the paragraph.');
            else if (ignoresDelete) return;
            else if (items.indexOf(p) === items.length - 1) {
                p.text = '';
                delete p.runs;
            } else items.splice(items.indexOf(p), 1);
        },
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
        run: (use) => use({
            async sync() {
                if (failure) {
                    const error = failure;
                    failure = null;
                    throw error;
                }
            },
            document,
        }),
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

// A deck: slides with text shapes, addressed by position. Like PowerPoint, a
// solid fill keeps a #RRGGBB colour and resets the transparency, a colour it
// cannot take fails at the next sync, a line takes no fill, and an item that
// is not there fails the next sync. onSync runs at every sync and may throw,
// as Office does when a batch fails partway. A slide exports a copy of itself
// (PowerPointApi 1.8 unless slideCopies is false), and a copy put back is a
// new slide: with renumbers its shapes get new IDs, with remapsLayout it lands
// on another layout, and lossy drops its last shape. With keepsDeleted a slide's
// delete does nothing; with failsDelete a removal fails at the sync and removes
// nothing. inserted records the formatting each insert asked for.
function powerpoint(slideTexts, { onSync = () => {}, slideCopies = true, renumbers = false, remapsLayout = false, lossy = false,
    keepsDeleted = false, failsDelete = false } = {}) {
    supports({ slideCopies });
    let next = 1;
    let failure = null;
    const missing = (what) => {
        failure = new Error(`ItemNotFound: ${what}`);
        return { id: '', name: '', type: 'TextBox', text: '', left: 0, top: 0, width: 0, height: 0, fill: { type: 'NoFill' }, shapes: [] };
    };
    const box = (text) => ({ id: `h${next++}`, name: 'Box', type: 'TextBox', left: 1, top: 2, width: 3, height: 4, text, fill: { type: 'NoFill' } });
    const slides = slideTexts.map((texts) => ({ id: `s${next++}`, layout: 'L1', master: 'M1', shapes: texts.map(box) }));
    slides.inserted = [];
    const htmlColours = { orange: '#FFA500', red: '#FF0000' };
    const shapeProxy = (slide, s) => {
        // A shape that fits its text grows with longer text and, at worst, never shrinks back.
        const textRange = { load() { return this; }, get text() { return s.text; }, set text(v) { s.text = v; if (s.fitsText) s.height = Math.max(s.height, v.length); } };
        return {
            get id() { return s.id; }, get name() { return s.name; }, get type() { return s.type; },
            get left() { return s.left; }, set left(v) { s.left = v; }, get top() { return s.top; }, set top(v) { s.top = v; },
            get width() { return s.width; }, set width(v) { s.width = v; }, get height() { return s.height; }, set height(v) { s.height = v; },
            textFrame: { load() { return this; }, get hasText() { return s.text !== ''; }, textRange },
            fill: {
                load() {},
                get type() { return s.fill.type; },
                get foregroundColor() { return s.fill.foregroundColor ?? ''; },
                get transparency() { return s.fill.transparency ?? 0; },
                set transparency(v) { s.fill.transparency = v; },
                clear() { s.fill = s.styleFill ? { ...s.styleFill } : { type: 'NoFill' }; },
                setSolidColor(colour) {
                    const hex = htmlColours[colour.toLowerCase()] ?? (/^#[0-9A-Fa-f]{6}$/.test(colour) ? colour.toUpperCase() : null);
                    if (hex === null) failure = new Error('The argument is invalid or missing or has an incorrect format.');
                    else if (s.type !== 'Line') s.fill = { type: 'Solid', foregroundColor: hex, transparency: 0 };
                },
            },
            load() { return this; },
            delete() {
                if (failsDelete) failure = new Error('PowerPoint could not delete the shape.');
                else slide.shapes.splice(slide.shapes.indexOf(s), 1);
            },
        };
    };
    const slideProxy = (slide) => ({
        get id() { return slide.id; },
        delete() {
            if (failsDelete) failure = new Error('PowerPoint could not delete the slide.');
            else if (!keepsDeleted) slides.splice(slides.indexOf(slide), 1);
        },
        layout: { load() { return this; }, get id() { return slide.layout; } },
        slideMaster: { load() { return this; }, get id() { return slide.master; } },
        applyLayout(layout) { slide.layout = layout.id; slide.master = layout.master; },
        exportAsBase64() { return { value: JSON.stringify({ layout: slide.layout, master: slide.master, shapes: slide.shapes }) }; },
        shapes: {
            load() { return this; }, get items() { return slide.shapes.map((s) => shapeProxy(slide, s)); },
            getItem(id) { return shapeProxy(slide, slide.shapes.find((s) => s.id === id) ?? missing(`shape ${id}`)); },
            addTextBox(text, place) { const s = { ...box(text), ...place }; slide.shapes.push(s); return shapeProxy(slide, s); },
        },
    });
    const presentation = {
        slides: {
            load() { return this; }, get items() { return slides.map(slideProxy); },
            add() { slides.push({ id: `s${next++}`, layout: 'L1', master: 'M1', shapes: [] }); },
            getItem(id) { return slideProxy(slides.find((s) => s.id === id) ?? missing(`slide ${id}`)); },
        },
        slideMasters: { getItem: (master) => ({ layouts: { getItem: (layout) => ({ id: layout, master }) } }) },
        insertSlidesFromBase64(copy, options = {}) {
            slides.inserted.push(options.formatting ?? 'KeepSourceFormatting');
            const saved = JSON.parse(copy);
            const shapes = saved.shapes.map((s) => ({ ...s, ...(renumbers ? { id: `h${next++}` } : {}) }));
            if (lossy) shapes.pop();
            const slide = { id: `s${next++}`, layout: remapsLayout ? 'L9' : saved.layout, master: remapsLayout ? 'M9' : saved.master, shapes };
            const after = options.targetSlideId === undefined ? -1 : slides.findIndex((s) => s.id === options.targetSlideId);
            if (options.targetSlideId !== undefined && after < 0) failure = new Error('SlideNotFound');
            else slides.splice(after + 1, 0, slide);
        },
    };
    globalThis.PowerPoint = {
        run: (use) => use({
            async sync() {
                if (failure) {
                    const error = failure;
                    failure = null;
                    throw error;
                }
                onSync(slides);
            },
            presentation,
        }),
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

test('a shape fill is undone to the fill it had: none, or a colour with its transparency', async () => {
    for (const original of [{ type: 'NoFill' }, { type: 'Solid', foregroundColor: '#4472C4', transparency: 0.25 }]) {
        const slides = powerpoint([['Quarter', 'Keep PowerPoint']]);
        slides[0].shapes[1].fill = { ...original };
        // The M1 Max check: a fill, then a command that fails.
        const report = await applyOfficeCommands('powerpoint', [
            { command: 'set', path: '/slide[1]/shape[2]', props: [prop('fill', 'value', '#26C485')] },
            { command: 'get', path: '/slide[99]/shape[1]' },
        ]);
        assert.equal(report.failed, 1);
        assert.match(report.message, /no slide 99/);
        assert.equal(slides[0].shapes[1].fill.foregroundColor, '#26C485');
        await undoOfficeCommands('powerpoint', [...report.undo].reverse());
        assert.deepEqual(slides[0].shapes[1].fill, original);
        const read = await applyOfficeCommands('powerpoint', [{ command: 'get', path: '/slide[1]/shape[2]' }]);
        assert.equal(read.results[0].output.fill, original.type === 'NoFill' ? 'none' : '#4472C4');
    }
});

test('a live fill takes OfficeCLI\'s colour forms, and one the pane could not undo is refused before anything is written', async () => {
    const slides = powerpoint([['A', 'B', 'C']]);
    slides[0].shapes[1].fill = { type: 'Solid', foregroundColor: '#000000', transparency: 0 };
    const report = await applyOfficeCommands('powerpoint', [
        { command: 'set', path: '/slide[1]/shape[1]', props: [prop('fill', 'value', '26c485')] },
        { command: 'set', path: '/slide[1]/shape[2]', props: [prop('fill', 'value', 'none')] },
        { command: 'set', path: '/slide[1]/shape[3]', props: [prop('fill', 'value', 'orange')] },
        { command: 'get', path: '/slide[1]/shape[1]' },
    ]);
    assert.equal(report.failed, undefined, report.message);
    assert.deepEqual(slides[0].shapes.map((s) => s.fill.type), ['Solid', 'NoFill', 'Solid']);
    assert.equal(report.results[3].output.fill, '#26C485');
    await undoOfficeCommands('powerpoint', [...report.undo].reverse());
    assert.deepEqual(slides[0].shapes.map((s) => s.fill), [{ type: 'NoFill' }, { type: 'Solid', foregroundColor: '#000000', transparency: 0 }, { type: 'NoFill' }]);

    slides[0].shapes[1].fill = { type: 'Gradient' };
    for (const [path, value, refusal] of [
        ['/slide[1]/shape[1]', 'accent1+lumMod75', /theme colour/],
        ['/slide[1]/shape[2]', '#26C485', /gradient/],
    ]) {
        const before = JSON.stringify(slides);
        const refused = await applyOfficeCommands('powerpoint', [{ command: 'set', path, props: [prop('text', 'value', 'x'), prop('fill', 'value', value)] }]);
        assert.match(refused.message, refusal);
        assert.deepEqual(refused.undo, []);
        assert.equal(JSON.stringify(slides), before, 'the text before the refused fill was not written either');
    }
});

test('a shape undo restores only what the command wrote and still holds, and reports what someone changed since', async () => {
    const slides = powerpoint([['Totals']]);
    const shape = slides[0].shapes[0];
    const report = await applyOfficeCommands('powerpoint', [
        { command: 'set', path: '/slide[1]/shape[1]', props: [prop('fill', 'value', '#26C485'), prop('left', 'number', 40)] },
        { command: 'get', path: '/slide[9]' },
    ]);
    assert.equal(report.failed, 1);
    shape.fill = { type: 'Solid', foregroundColor: '#FF0000', transparency: 0 };
    shape.top = 99;
    await assert.rejects(undoOfficeCommands('powerpoint', [...report.undo].reverse()), /changed after the transaction wrote it/);
    assert.equal(shape.fill.foregroundColor, '#FF0000', 'the colour someone gave it since stays');
    assert.equal(shape.left, 1, 'the position the command wrote is restored');
    assert.equal(shape.top, 99, 'a position the command did not write is left alone');

    const fillOnly = await applyOfficeCommands('powerpoint', [{ command: 'set', path: '/slide[1]/shape[1]', props: [prop('fill', 'value', 'none')] }]);
    shape.left = 50;
    await undoOfficeCommands('powerpoint', fillOnly.undo);
    assert.equal(shape.fill.foregroundColor, '#FF0000');
    assert.equal(shape.left, 50, 'a move made since the fill is kept, and the undo still succeeds');
});

test('a fill PowerPoint fails partway through, or does not take, is undone with the commands before it', async () => {
    let failed = false;
    const slides = powerpoint([['Totals'], ['Divider']], { onSync(deck) {
        if (!failed && deck[0].shapes[0].fill.type === 'Solid') {
            failed = true;
            throw new Error('PowerPoint failed while applying the fill');
        }
    } });
    slides[1].shapes[0].type = 'Line';
    const interrupted = await applyOfficeCommands('powerpoint', [{ command: 'set', path: '/slide[1]/shape[1]', props: [prop('fill', 'value', '#26C485')] }]);
    assert.equal(interrupted.failed, 0);
    assert.equal(interrupted.undo.length, 1, 'the interrupted write is undone too');
    await undoOfficeCommands('powerpoint', interrupted.undo);
    assert.deepEqual(slides[0].shapes[0].fill, { type: 'NoFill' });

    const ignored = await applyOfficeCommands('powerpoint', [
        { command: 'set', path: '/slide[1]/shape[1]', props: [prop('text', 'value', 'Q3')] },
        { command: 'set', path: '/slide[2]/shape[1]', props: [prop('fill', 'value', '#26C485')] },
    ]);
    assert.equal(ignored.failed, 1);
    assert.match(ignored.message, /did not read back as written/);
    await undoOfficeCommands('powerpoint', [...ignored.undo].reverse());
    assert.equal(slides[0].shapes[0].text, 'Totals');
});

test('add applies a shape\'s fill, and refuses a property it would not apply in every app', async () => {
    const slides = powerpoint([[]]);
    const added = await applyOfficeCommands('powerpoint', [{ command: 'add', parent: '/slide[1]', type: 'shape', props: [prop('text', 'value', 'New'), prop('fill', 'value', '#26C485')] }]);
    assert.equal(added.failed, undefined, added.message);
    assert.equal(slides[0].shapes[0].fill.foregroundColor, '#26C485');
    await undoOfficeCommands('powerpoint', added.undo);
    assert.equal(slides[0].shapes.length, 0);
    const shape = await applyOfficeCommands('powerpoint', [{ command: 'add', parent: '/slide[1]', type: 'shape', props: [prop('x', 'value', '2cm')] }]);
    assert.match(shape.message, /Property x cannot be set/);
    assert.equal(slides[0].shapes.length, 0, 'nothing was added');

    const { items } = word({ paragraphs: ['Only'] });
    const paragraph = await applyOfficeCommands('word', [{ command: 'add', parent: '/body', type: 'paragraph', props: [prop('text', 'value', 'x'), prop('bold', 'boolean', true)] }]);
    assert.match(paragraph.message, /Property bold cannot be set/);
    assert.deepEqual(items.map((p) => p.text), ['Only']);

    excel();
    const row = await applyOfficeCommands('excel', [{ command: 'add', parent: '/Sheet1', type: 'row', props: [prop('value', 'value', 'x')] }]);
    assert.match(row.message, /Property value cannot be set/);
});

test('an undo whose fill PowerPoint does not put back is reported instead of counted as rolled back', async () => {
    const slides = powerpoint([['Styled']]);
    // A shape whose style supplies a fill may take that fill when cleared, not none.
    slides[0].shapes[0].styleFill = { type: 'Solid', foregroundColor: '#4472C4', transparency: 0 };
    const report = await applyOfficeCommands('powerpoint', [{ command: 'set', path: '/slide[1]/shape[1]', props: [prop('fill', 'value', '#26C485')] }]);
    assert.equal(report.failed, undefined, report.message);
    await assert.rejects(undoOfficeCommands('powerpoint', report.undo), /did not read back as it was before the transaction: fill/);
});

test('an undone text change puts back the size a shape grew to fit it', async () => {
    const slides = powerpoint([['Short']]);
    const shape = slides[0].shapes[0];
    shape.fitsText = true;
    const report = await applyOfficeCommands('powerpoint', [
        { command: 'set', path: '/slide[1]/shape[1]', props: [prop('text', 'value', 'A much longer note')] },
        { command: 'get', path: '/slide[9]' },
    ]);
    assert.equal(shape.height, 18, 'the shape grew to fit the text');
    await undoOfficeCommands('powerpoint', [...report.undo].reverse());
    assert.deepEqual([shape.text, shape.height], ['Short', 4]);
});

const copy = (value) => JSON.parse(JSON.stringify(value));

test('a removed shape comes back with its slide, fill and all, where it was', async () => {
    const slides = powerpoint([['Title'], ['Keep', 'Remove me']]);
    slides[1].shapes[1].fill = { type: 'Solid', foregroundColor: '#26C485', transparency: 0 };
    const before = copy(slides[1]);
    const report = await applyOfficeCommands('powerpoint', [
        { command: 'remove', path: '/slide[2]/shape[2]' },
        { command: 'get', path: '/slide[9]' },
    ]);
    assert.equal(report.failed, 1);
    assert.equal(slides[1].shapes.length, 1);
    await undoOfficeCommands('powerpoint', [...report.undo].reverse());
    assert.equal(slides.length, 2);
    assert.deepEqual(slides[1].shapes, before.shapes, 'the shape is back with its fill');
    assert.deepEqual([slides[1].layout, slides[1].master], [before.layout, before.master]);
    assert.notEqual(slides[1].id, before.id, 'a slide put back is a new slide');
    assert.deepEqual(slides.inserted, ['UseDestinationTheme'], 'the copy brings no second master');
});

test('a removed slide comes back in its place, first slide included', async () => {
    for (const path of ['/slide[2]', '/slide[1]']) {
        const slides = powerpoint([['One'], ['Two'], ['Three']]);
        const report = await applyOfficeCommands('powerpoint', [{ command: 'remove', path }, { command: 'get', path: '/slide[9]' }]);
        assert.equal(slides.length, 2);
        await undoOfficeCommands('powerpoint', [...report.undo].reverse());
        assert.deepEqual(slides.map((s) => s.shapes[0].text), ['One', 'Two', 'Three'], path);
    }
});

test('a PowerPoint that cannot copy a slide refuses a removal it could not undo', async () => {
    const slides = powerpoint([['A', 'B']], { slideCopies: false });
    for (const path of ['/slide[1]/shape[2]', '/slide[1]']) {
        const refused = await applyOfficeCommands('powerpoint', [{ command: 'remove', path }]);
        assert.match(refused.message, /needs PowerPointApi 1\.8/);
        assert.deepEqual(refused.undo, []);
    }
    assert.deepEqual(slides[0].shapes.map((s) => s.text), ['A', 'B']);
});

test('the undo steps before a restored slide still find it and its shapes', async () => {
    for (const renumbers of [false, true]) {
        const slides = powerpoint([['Q3', 'Notes', 'Spare']], { renumbers });
        slides[0].shapes[0].name = 'Headline';
        const report = await applyOfficeCommands('powerpoint', [
            { command: 'set', path: '/fields/Headline', props: [prop('text', 'value', 'Q4')] },
            { command: 'set', path: '/slide[1]/shape[2]', props: [prop('text', 'value', 'Final notes')] },
            { command: 'remove', path: '/slide[1]/shape[3]' },
            { command: 'get', path: '/slide[9]' },
        ]);
        assert.equal(report.failed, 3, report.message);
        await undoOfficeCommands('powerpoint', [...report.undo].reverse());
        assert.deepEqual(slides[0].shapes.map((s) => s.text), ['Q3', 'Notes', 'Spare'], renumbers ? 'with new shape IDs' : 'with the same IDs');
    }
});

test('a restored slide goes back to its own layout when PowerPoint matched another', async () => {
    const slides = powerpoint([['A', 'B']], { remapsLayout: true });
    const report = await applyOfficeCommands('powerpoint', [{ command: 'remove', path: '/slide[1]/shape[2]' }, { command: 'get', path: '/slide[9]' }]);
    await undoOfficeCommands('powerpoint', [...report.undo].reverse());
    assert.deepEqual([slides[0].layout, slides[0].master], ['L1', 'M1']);
});

test('a slide changed since the removal is kept, and a copy that does not come back is reported', async () => {
    let slides = powerpoint([['A', 'B']]);
    let report = await applyOfficeCommands('powerpoint', [{ command: 'remove', path: '/slide[1]/shape[2]' }, { command: 'get', path: '/slide[9]' }]);
    slides[0].shapes[0].text = 'Edited by hand';
    await assert.rejects(undoOfficeCommands('powerpoint', [...report.undo].reverse()), /changed after the transaction wrote it/);
    assert.deepEqual(slides[0].shapes.map((s) => s.text), ['Edited by hand'], 'their edit stays');

    slides = powerpoint([['A', 'B', 'C']], { lossy: true });
    report = await applyOfficeCommands('powerpoint', [{ command: 'remove', path: '/slide[1]/shape[2]' }, { command: 'get', path: '/slide[9]' }]);
    await assert.rejects(undoOfficeCommands('powerpoint', [...report.undo].reverse()), /did not read back as it was before the transaction/);
});

test('a commit drops the copies kept to undo, so a late undo reports them gone', async () => {
    powerpoint([['A', 'B']]);
    const deck = await applyOfficeCommands('powerpoint', [{ command: 'remove', path: '/slide[1]/shape[2]' }]);
    assert.equal(deck.failed, undefined, deck.message);
    assert.deepEqual(deck.commit.map((step) => step.kind), ['drop-snapshot']);
    await commitOfficeCommands('powerpoint', deck.commit);
    await assert.rejects(undoOfficeCommands('powerpoint', deck.undo), /copy kept to undo this change is gone/);

    word({ paragraphs: ['Only'] });
    const doc = await applyOfficeCommands('word', [{ command: 'set', path: '/body/p[1]', props: [prop('text', 'value', 'x')] }]);
    await commitOfficeCommands('word', doc.commit);
    await assert.rejects(undoOfficeCommands('word', doc.undo), /copy kept to undo this change is gone/);
});

const rich = { text: 'Bold lead and the rest', runs: [{ text: 'Bold lead', bold: true }, { text: ' and the rest' }] };

test('an undone paragraph edit gets its runs and style back from the copy Word gave', async () => {
    const { items } = word({ paragraphs: [rich, 'Next'] });
    const report = await applyOfficeCommands('word', [
        { command: 'set', path: '/body/p[1]', props: [prop('text', 'value', 'Plain'), prop('style', 'value', 'Heading 1')] },
        { command: 'set', path: '/body/p[9]', props: [prop('text', 'value', 'x')] },
    ]);
    assert.equal(report.failed, 1);
    assert.deepEqual(items[0], { text: 'Plain', style: 'Heading 1' }, 'writing the text flattened the runs');
    await undoOfficeCommands('word', [...report.undo].reverse());
    assert.deepEqual(items, [{ style: 'Normal', ...rich }, { text: 'Next', style: 'Normal' }]);
});

test('Word\'s extra empty paragraph goes, a kept paragraph mark gets its style back, and a copy Word ignores is reported', async () => {
    for (const quirk of [{ addsParagraph: true }, { keepsMark: true }, { addsParagraph: true, keepsMark: true }]) {
        const { items } = word({ paragraphs: [rich, 'Next'], ...quirk });
        const report = await applyOfficeCommands('word', [{ command: 'set', path: '/body/p[1]', props: [prop('text', 'value', 'Plain'), prop('style', 'value', 'Title')] }]);
        await undoOfficeCommands('word', report.undo);
        assert.deepEqual(items, [{ style: 'Normal', ...rich }, { text: 'Next', style: 'Normal' }], JSON.stringify(quirk));
    }
    word({ paragraphs: [rich], ignoresCopy: true });
    const report = await applyOfficeCommands('word', [{ command: 'set', path: '/body/p[1]', props: [prop('text', 'value', 'Plain')] }]);
    await assert.rejects(undoOfficeCommands('word', report.undo), /did not read back as it was before the transaction/);
});

test('a removed paragraph comes back from its copy in its place, and paragraphs changed since are kept', async () => {
    // Word's extra empty paragraph on a middle paragraph; the last paragraph Word empties instead of deleting.
    for (const [path, at, quirk] of [['/body/p[2]', 1, { addsParagraph: true }], ['/body/p[3]', 2, {}]]) {
        const { items } = word({ paragraphs: ['First', rich, { ...rich, text: 'Last rich' }], ...quirk });
        const before = copy(items);
        const report = await applyOfficeCommands('word', [{ command: 'remove', path }, { command: 'remove', path: '/body/p[9]' }]);
        assert.equal(items.filter((p) => p.text !== '').length, 2, "the removed paragraph's text is gone");
        await undoOfficeCommands('word', [...report.undo].reverse());
        assert.deepEqual(items, before, `paragraph ${at + 1}`);
    }
    const { items } = word({ paragraphs: ['First', 'Second', 'Third'] });
    const report = await applyOfficeCommands('word', [{ command: 'remove', path: '/body/p[2]' }]);
    items.splice(1, 0, { text: 'Typed since', style: 'Normal' });
    await assert.rejects(undoOfficeCommands('word', report.undo), /changed after the transaction wrote it/);
    assert.deepEqual(items.map((p) => p.text), ['First', 'Typed since', 'Third']);
});

test('a slide still there after its copy went back is reported', async () => {
    powerpoint([['A', 'B']], { keepsDeleted: true });
    const report = await applyOfficeCommands('powerpoint', [{ command: 'remove', path: '/slide[1]/shape[2]' }, { command: 'get', path: '/slide[9]' }]);
    await assert.rejects(undoOfficeCommands('powerpoint', [...report.undo].reverse()), /did not read back as it was before the transaction: it holds 2 slides/);
});

test('a removal Office refuses is undone to nothing, with no second copy put back', async () => {
    for (const path of ['/slide[1]/shape[2]', '/slide[1]']) {
        const slides = powerpoint([['A', 'B'], ['C']], { failsDelete: true });
        const report = await applyOfficeCommands('powerpoint', [{ command: 'remove', path }]);
        assert.equal(report.failed, 0);
        assert.equal(report.undo.length, 1, path);
        await undoOfficeCommands('powerpoint', report.undo);
        assert.deepEqual(slides.map((s) => s.shapes.map((shape) => shape.text)), [['A', 'B'], ['C']], path);
    }
    const { items } = word({ paragraphs: ['First', 'Second'], failsDelete: true });
    const report = await applyOfficeCommands('word', [{ command: 'remove', path: '/body/p[2]' }]);
    assert.equal(report.undo.length, 1);
    await undoOfficeCommands('word', report.undo);
    assert.deepEqual(items.map((p) => p.text), ['First', 'Second']);
});

test('a paragraph style someone changed after the transaction wrote it is kept', async () => {
    const { items } = word({ paragraphs: ['Heading text'] });
    const report = await applyOfficeCommands('word', [{ command: 'set', path: '/body/p[1]', props: [prop('style', 'value', 'Heading 1')] }]);
    assert.equal(report.failed, undefined, report.message);
    items[0].style = 'Heading 2';
    await assert.rejects(undoOfficeCommands('word', report.undo), /changed after the transaction wrote it/);
    assert.equal(items[0].style, 'Heading 2');
});

test('removing the last paragraph empties it, as Word keeps that one, and the undo puts the copy back into it', async () => {
    const { items } = word({ paragraphs: ['First', rich] });
    const report = await applyOfficeCommands('word', [{ command: 'remove', path: '/body/p[2]' }, { command: 'remove', path: '/body/p[9]' }]);
    assert.equal(report.failed, 1);
    assert.match(report.results[0].output, /keeps a document's last paragraph/);
    assert.deepEqual(items.map((p) => p.text), ['First', '']);
    await undoOfficeCommands('word', [...report.undo].reverse());
    assert.deepEqual(items, [{ text: 'First', style: 'Normal' }, { style: 'Normal', ...rich }]);

    // A Word that also adds an empty paragraph after the copy leaves one it cannot delete: reported, not rolled back.
    word({ paragraphs: ['First', rich], addsParagraph: true });
    const both = await applyOfficeCommands('word', [{ command: 'remove', path: '/body/p[2]' }]);
    await assert.rejects(undoOfficeCommands('word', both.undo), /did not read back as it was before the transaction/);
});

test('a removal Word silently ignores fails instead of reporting the paragraph removed', async () => {
    const { items } = word({ paragraphs: ['First', 'Second'], ignoresDelete: true });
    const report = await applyOfficeCommands('word', [{ command: 'remove', path: '/body/p[2]' }]);
    assert.match(report.message, /did not read back as removed/);
    await undoOfficeCommands('word', report.undo);
    assert.deepEqual(items.map((p) => p.text), ['First', 'Second']);
});
