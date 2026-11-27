import assert from 'node:assert/strict';
import { test } from 'node:test';
import { applyOfficeCommands, undoOfficeCommands, commitOfficeCommands } from '../dist/office-commands.js';

const supportsEverything = () => { globalThis.Office = { context: { requirements: { isSetSupported: () => true } } }; };

// A workbook with one sheet: cells by address, values and formulas.
function excel(cells) {
    supportsEverything();
    const grid = new Map(Object.entries(cells));
    const columnNumber = (name) => [...name].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
    const columnName = (n) => { let s = ''; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s; };
    const span = (address) => {
        const [start, end = start] = address.split(':');
        const [c1, r1] = [columnNumber(start.replace(/\d/g, '')), Number(start.replace(/\D/g, ''))];
        const [c2, r2] = [columnNumber(end.replace(/\d/g, '')), Number(end.replace(/\D/g, ''))];
        return Array.from({ length: r2 - r1 + 1 }, (_, r) => Array.from({ length: c2 - c1 + 1 }, (_, c) => `${columnName(c1 + c)}${r1 + r}`));
    };
    const range = (address) => {
        const keys = span(address);
        return {
            address: `Sheet1!${address}`, rowCount: keys.length, columnCount: keys[0].length, load() {},
            get values() { return keys.map((row) => row.map((k) => grid.get(k)?.value ?? '')); },
            set values(v) { keys.forEach((row, r) => row.forEach((k, c) => grid.set(k, { value: v[r][c] }))); },
            get formulas() { return keys.map((row) => row.map((k) => grid.get(k)?.formula ?? grid.get(k)?.value ?? '')); },
            set formulas(v) { keys.forEach((row, r) => row.forEach((k, c) => {
                const f = v[r][c];
                grid.set(k, typeof f === 'string' && f.startsWith('=') ? { value: 0, formula: f } : { value: f });
            })); },
            get text() { return this.values.map((row) => row.map(String)); },
            numberFormat: keys.map((row) => row.map(() => 'General')),
            format: { font: { load() {}, bold: false, italic: false, color: '#000000' }, fill: { load() {}, color: '#FFFFFF', clear() {} } },
            clear() { keys.flat().forEach((k) => grid.delete(k)); },
        };
    };
    const sheet = { name: 'Sheet1', position: 0, load() {}, getRange: range };
    globalThis.Excel = {
        run: (use) => use({ sync: async () => {}, workbook: { worksheets: {
            items: [sheet], load() {},
            getItem(name) { if (name !== 'Sheet1') throw new Error(`Sheet not found: ${name}`); return sheet; },
        } } }),
        ClearApplyTo: { contents: 'Contents' },
    };
    return grid;
}

test('a live cell edit reports how to undo it, and the undo restores the cell', async () => {
    const grid = excel({ A1: { value: 'Branch' }, B2: { value: 125 }, C2: { value: 0, formula: '=B2*2' } });
    const report = await applyOfficeCommands('excel', [
        { command: 'set', path: '/Sheet1/B2', props: [{ name: 'value', number: 300 }] },
        { command: 'get', path: '/Sheet1/A1:C2' },
    ]);
    assert.equal(report.failed, undefined);
    assert.equal(report.results.length, 2);
    assert.equal(grid.get('B2').value, 300);
    assert.deepEqual(report.results[1].output.values[1], ['', 300, 0]);
    assert.equal(report.undo.length, 1, 'only the change has an undo step');
    await undoOfficeCommands('excel', [...report.undo].reverse());
    assert.equal(grid.get('B2').value, 125);
    assert.equal(grid.get('C2').formula, '=B2*2', 'an undo of a range keeps its formulas');
});

test('a failed command stops the batch, keeps the earlier undo steps, and keeps no cleanup', async () => {
    const grid = excel({ A1: { value: 'Pending' } });
    const report = await applyOfficeCommands('excel', [
        { command: 'set', path: '/Sheet1/A1', props: [{ name: 'value', value: 'Reviewed' }] },
        { command: 'set', path: '/NoSuchSheet/A1', props: [{ name: 'value', value: 'x' }] },
        { command: 'set', path: '/Sheet1/A1', props: [{ name: 'value', value: 'never tried' }] },
    ]);
    assert.equal(report.failed, 1);
    assert.match(report.message, /Sheet not found/);
    assert.equal(report.results.length, 2, 'the command after the failure is not tried');
    assert.deepEqual(report.commit, []);
    assert.equal(grid.get('A1').value, 'Reviewed');
    await undoOfficeCommands('excel', [...report.undo].reverse());
    assert.equal(grid.get('A1').value, 'Pending');
});

test('a command an open document cannot do says to close it instead', async () => {
    excel({});
    const report = await applyOfficeCommands('excel', [{ command: 'add', parent: '/Sheet1', type: 'chart' }]);
    assert.equal(report.failed, 0);
    assert.match(report.message, /Close the document to change the saved file instead/);
});

// A document: paragraphs with text and style.
function word(texts) {
    supportsEverything();
    const paragraphs = texts.map((text) => ({ text, style: 'Normal' }));
    const proxy = (p) => ({
        get text() { return p.text; }, get style() { return p.style; }, set style(v) { p.style = v; },
        insertText(text) { p.text = text; },
        insertParagraph(text, where) {
            const added = { text, style: 'Normal' };
            paragraphs.splice(paragraphs.indexOf(p) + (where === 'After' ? 1 : 0), 0, added);
            return proxy(added);
        },
        delete() { paragraphs.splice(paragraphs.indexOf(p), 1); },
    });
    globalThis.Word = {
        run: (use) => use({ sync: async () => {}, document: { body: {
            paragraphs: { load() {}, get items() { return paragraphs.map(proxy); } },
            insertParagraph(text) { const added = { text, style: 'Normal' }; paragraphs.push(added); return proxy(added); },
        } } }),
        InsertLocation: { replace: 'Replace', before: 'Before', after: 'After', end: 'End' },
    };
    return paragraphs;
}

test('live paragraph edits undo in reverse back to the original document', async () => {
    const paragraphs = word(['Second', 'Third']);
    const report = await applyOfficeCommands('word', [
        { command: 'add', parent: '/body', type: 'paragraph', index: 0, props: [{ name: 'text', value: 'First' }] },
        { command: 'set', path: '/body/p[3]', props: [{ name: 'text', value: 'Last' }, { name: 'style', value: 'Heading 1' }] },
        { command: 'remove', path: '/body/p[2]' },
        { command: 'view', mode: 'text' },
    ]);
    assert.equal(report.failed, undefined);
    assert.deepEqual(paragraphs.map((p) => p.text), ['First', 'Last']);
    assert.match(report.results[3].output, /\[\/body\/p\[2\]\] Last/);
    await undoOfficeCommands('word', [...report.undo].reverse());
    assert.deepEqual(paragraphs.map((p) => [p.text, p.style]), [['Second', 'Normal'], ['Third', 'Normal']]);
});

// A deck: slides with text shapes.
function powerpoint(slideTexts) {
    supportsEverything();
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
        { command: 'set', path: '/slide[1]/shape[1]', props: [{ name: 'text', value: 'Q3 totals' }] },
        { command: 'add', parent: '/', type: 'slide' },
        { command: 'add', parent: '/slide[2]', type: 'shape', props: [{ name: 'text', value: 'New' }] },
    ]);
    assert.equal(report.failed, undefined);
    assert.equal(slides.length, 2);
    assert.equal(slides[0].shapes[0].text, 'Q3 totals');
    assert.equal(slides[1].shapes[0].text, 'New');
    await undoOfficeCommands('powerpoint', [...report.undo].reverse());
    assert.equal(slides.length, 1);
    assert.equal(slides[0].shapes[0].text, 'Totals');
    await commitOfficeCommands('powerpoint', []);
});
