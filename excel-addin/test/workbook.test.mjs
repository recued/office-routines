import assert from 'node:assert/strict';
import { test } from 'node:test';
import { UnverifiedWrite, WorkbookAdapter } from '../dist/excel.js';
import { recordedChanges } from '../dist/recipes.js';

// Implements the Office proxies this adapter uses. Mutations become visible
// on sync, so the assertions exercise the adapter's separate readback step.
function workbook() {
    const data = [
        ['SKU', 'Amount', 'Note', 'Formula'],
        ['0010', 0.1, 'Before', 100],
        ['B-05', 0.2, 'Keep', 200],
        ['Total', 0.3, '', 300],
    ];
    const events = new Map();
    const event = (name) => ({ add: (callback) => { events.set(name, callback); } });
    const formulas = new Set(['1,3', '2,3', '3,3']);
    const state = { data, changes: 0, afterWrite: null, epoch: 1900, formats: new Map(), fire: (name) => events.get(name)() };
    state.totals = Object.fromEntries(['D2', 'E2', 'F2'].map((address) =>
        [address, { value: 'Previous total', formula: null, merged: false, miscalculate: false }]));
    state.summary = state.totals.D2;
    state.selected = [0, 0, 1, 1];
    state.names = new Map();
    globalThis.Office = { context: { requirements: { isSetSupported: () => true } } };
    globalThis.Excel = {
        run: async (callback) => {
            const edits = [];
            const selections = [];
            const sum = (source) => source.values.flat().reduce((total, value) => typeof value === 'number' ? total + value : total, 0);
            const typed = (value) => value === null ? { type: 'Empty' } :
                { type: typeof value === 'number' ? 'Double' : typeof value === 'boolean' ? 'Boolean' : 'String', basicValue: value };
            const sheet = {
                id: 'inventory-sheet', name: 'Inventory', visibility: 'Visible',
                activate() {}, load() {},
                getRangeByIndexes: (...args) => range(...args),
                getRange(address) {
                    if (address === 'B:B') return range(0, 1, 1_048_576, 1);
                    const match = /^([A-Z])(\d+)(?::([A-Z])(\d+))?$/.exec(address);
                    assert.ok(match, address);
                    const [, first, top, last = first, bottom = top] = match;
                    return range(Number(top) - 1, first.charCodeAt(0) - 65, Number(bottom) - Number(top) + 1,
                        last.charCodeAt(0) - first.charCodeAt(0) + 1);
                },
                getRanges(addresses) {
                    const areas = addresses.split(',').map((address) => this.getRange(address));
                    return {
                        select() {
                            selections.push(() => {
                                if (!state.ignoreSelection) state.selectedAreas = areas.map((range) =>
                                    [range.rowIndex, range.columnIndex, range.rowCount, range.columnCount]);
                            });
                        },
                    };
                },
            };
            const summary = {
                id: 'summary-sheet', name: 'Summary', load() {},
                protection: { load() {}, protected: false },
                getRange(address) {
                    const cell = state.totals[address];
                    assert.ok(cell, `Unexpected summary target ${address}`);
                    return {
                        rowIndex: 1, columnIndex: address.charCodeAt(0) - 65, rowCount: 1, columnCount: 1,
                        worksheet: summary, address: `Summary!${address}`, savedAsArray: false,
                        format: { protection: { load() {}, locked: true } },
                        load() {}, calculate() {},
                        getTables: () => ({ load() {}, items: [] }),
                        getMergedAreasOrNullObject: () => ({ isNullObject: !cell.merged }),
                        getSpillParentOrNullObject: () => ({ isNullObject: true }),
                        getSpecialCellsOrNullObject: () => ({ isNullObject: cell.formula === null }),
                        get values() { return [[cell.value]]; },
                        get valueTypes() { return [[typed(cell.value).type]]; },
                        get formulas() { return [[cell.formula ?? cell.value]]; },
                        set formulas([[formula]]) {
                            edits.push(() => {
                                const parsed = /^=SUM\((.+)\)$/.exec(formula);
                                assert.ok(parsed, formula);
                                const ranges = parsed[1].split(',').map((ref) => {
                                    assert.ok(ref.startsWith('Inventory!'), ref);
                                    return sheet.getRange(ref.slice('Inventory!'.length));
                                });
                                cell.formula = formula;
                                cell.value = cell.miscalculate ? -1 : ranges.reduce((total, range) => total + sum(range), 0);
                            });
                        },
                        get valuesAsJson() { return [[typed(cell.value)]]; },
                        set valuesAsJson([[value]]) {
                            edits.push(() => { cell.formula = null; cell.value = value.basicValue ?? null; });
                        },
                    };
                },
            };
            const letter = (column) => String.fromCharCode(65 + column);
            const range = (row, column, height, width) => ({
                rowIndex: row, columnIndex: column,
                rowCount: height, columnCount: width, worksheet: sheet,
                get address() {
                    const first = letter(column);
                    if (height === 1_048_576) return `Inventory!${first}:${letter(column + width - 1)}`;
                    const last = `${letter(column + width - 1)}${row + height}`;
                    if (height === 1 && width === 1) return `Inventory!${last}`;
                    return `Inventory!${first}${row + 1}:${last}`;
                },
                getTables() { return { load() {}, items: [table] }; },
                select() {
                    selections.push(() => {
                        if (!state.ignoreSelection) {
                            state.selected = [row, column, height, width];
                            state.selectedAreas = undefined;
                        }
                    });
                },
                load() {},
                get values() { return data.slice(row, row + height).map((values) => values.slice(column, column + width)); },
                calculate() {},
                get valuesAsJson() { return this.values.map((row) => row.map(typed)); },
                get valueTypes() {
                    return this.values.map((row) => row.map((value) => value === null ? 'Empty' :
                        typeof value === 'boolean' ? 'Boolean' : typeof value === 'number' ? 'Double' : 'String'));
                },
                get formulas() {
                    return this.values.map((fields, offset) => fields.map((value, position) =>
                        formulas.has(`${row + offset},${column + position}`) ? '=100' : value));
                },
                get numberFormat() {
                    return this.values.map((fields, offset) => fields.map((_, position) =>
                        state.formats.get(`${row + offset},${column + position}`) ?? 'General'));
                },
                getSpecialCellsOrNullObject(kind) {
                    assert.equal(kind, 'Formulas');
                    const items = [];
                    for (let r = row; r < row + height; r++) {
                        for (let c = column; c < column + width; c++) {
                            if (formulas.has(`${r},${c}`)) items.push({ rowIndex: r, columnIndex: c, rowCount: 1, columnCount: 1 });
                        }
                    }
                    return { isNullObject: items.length === 0, areas: { load() {}, items } };
                },
                set valuesAsJson(values) {
                    edits.push(() => {
                        assert.equal(values.length, height);
                        values.forEach((fields, r) => {
                            assert.equal(fields.length, width);
                            fields.forEach((cell, c) => {
                                if (cell.type === 'String') assert.equal(typeof cell.basicValue, 'string');
                                if (cell.type === 'Double') assert.equal(typeof cell.basicValue, 'number');
                                data[row + r][column + c] = cell.basicValue ?? null;
                            });
                        });
                    });
                },
            });
            const table = {
                id: 'table-1', name: 'Current', showHeaders: true, load() {},
                getHeaderRowRange: () => range(0, 0, 1, data[0].length),
                getRange: () => range(0, 0, data.length, data[0].length),
                rows: { getCount: () => ({ value: data.length - 2 }) },
                columns: {
                    load() {},
                    get items() { return data[0].map((name) => ({ name })); },
                    getItem(name) {
                        const index = data[0].indexOf(name);
                        if (index < 0) throw new Error(`Missing table column ${name}`);
                        return { getDataBodyRange: () => range(1, index, data.length - 2, 1) };
                    },
                },
                worksheet: sheet,
            };
            return callback({
                workbook: {
                    readOnly: false, load() {},
                    getSelectedRange: () => state.selectedSummary ? summary.getRange(state.selectedSummary) : range(...state.selected),
                    getSelectedRanges: () => ({ areas: { load() {}, items: state.selectedSummary ? [summary.getRange(state.selectedSummary)] :
                        (state.selectedAreas ?? [state.selected]).map((position) => range(...position)) } }),
                    names: {
                        load() {},
                        get items() { return Array.from(state.names, ([name, formula]) => ({ name, formula, scope: 'Workbook', visible: true })); },
                        getItemOrNullObject(name) {
                            return {
                                load() {},
                                get isNullObject() { return !state.names.has(name); },
                                get formula() { return state.names.get(name); },
                                scope: 'Workbook',
                            };
                        },
                    },
                    functions: {
                        date: () => ({ value: state.epoch === 1900 ? 36526 : 35064, load() {} }),
                        sum: (...ranges) => ({ value: ranges.reduce((total, range) => total + sum(range), 0), load() {} }),
                    },
                    worksheets: {
                        getItem(name) {
                            if (name === summary.name) return summary;
                            assert.equal(name, sheet.name);
                            return sheet;
                        },
                        onChanged: event('change'), onCalculated: event('calculate'),
                        onAdded: event('addSheet'), onDeleted: event('deleteSheet'),
                    },
                    tables: {
                        load() {}, items: [table],
                        onAdded: event('addTable'), onDeleted: event('deleteTable'),
                        getItem: (name) => { assert.equal(name, 'Current'); return table; },
                    },
                },
                async sync() {
                    for (const select of selections.splice(0)) select();
                    if (edits.length) {
                        for (const edit of edits.splice(0)) edit();
                        state.changes++;
                        state.afterWrite?.();
                    }
                },
            });
        },
    };
    return state;
}

test('a combined recipe resolves both targets before writing and calculates from the edited row', async () => {
    const excel = workbook();
    excel.data[1][1] = 10;
    excel.data[2][1] = 20;
    for (const row of excel.data) [row[1], row[2]] = [row[2], row[1]];
    [excel.data[1], excel.data[2]] = [excel.data[2], excel.data[1]];
    const adapter = new WorkbookAdapter(() => {});
    const patch = {
        table: 'Current', headers: ['SKU', 'Amount'], keys: ['SKU'], rows: [['0010', 42.5]],
        sum: { source: { table: 'Current', column: 'Amount' }, destination: { worksheet: 'Summary', cell: 'D2' } },
    };
    const preview = await adapter.patch({ ...patch, preview: true }, adapter.revision);
    assert.equal(excel.changes, 0);
    assert.equal(preview.cells, 2);
    assert.equal(preview.sum.formula, '=SUM(Inventory!C2:C3)');
    assert.equal(preview.sum.value, undefined);

    excel.summary.merged = true;
    await assert.rejects(adapter.patch(patch, adapter.revision), /outside tables, merged cells/);
    assert.equal(excel.changes, 0);
    assert.equal(excel.data[2][2], 10);

    excel.summary.merged = false;
    excel.summary.miscalculate = true;
    await assert.rejects(adapter.patch(patch, adapter.revision), /Excel restored the original cells/);
    assert.equal(excel.data[2][2], 10);
    assert.equal(excel.summary.value, 'Previous total');
    assert.equal(excel.summary.formula, null);

    excel.summary.miscalculate = false;
    const applied = await adapter.patch(patch, adapter.revision);
    assert.equal(applied.cells, 2);
    assert.equal(applied.sum.value, 62.5);
    assert.equal(excel.data[2][2], 42.5);
    assert.equal(excel.data[1][2], 20);
});

test('a recorded workbook name follows its moved SUM cell and preflights invalid references', async () => {
    const excel = workbook();
    const name = 'WeeklySalesTotal';
    const adapter = new WorkbookAdapter(() => {});
    excel.selectedSummary = 'D2';
    excel.totals.D2.formula = '=SUM(Inventory!B2:B3)';
    excel.names.set(name, "=Summary!$D$2");
    const sum = await adapter.recordSum();
    assert.deepEqual(sum, { source: { table: 'Current', column: 'Amount' }, destination: { name } });

    excel.totals.D2.formula = null;
    excel.totals.D2.value = 'Keep the old cell';
    excel.data[1][1] = 10;
    excel.data[2][1] = 20;
    for (const row of excel.data) [row[1], row[2]] = [row[2], row[1]];
    const patch = { table: 'Current', headers: ['SKU', 'Amount'], keys: ['SKU'], rows: [['0010', 42.5]], sum };
    excel.names.delete(name);
    await assert.rejects(adapter.patch(patch, adapter.revision), /Workbook name "WeeklySalesTotal" is missing/);
    excel.names.set(name, '=Summary!$E$2:$F$2');
    await assert.rejects(adapter.patch(patch, adapter.revision), /refer to one absolute cell/);
    assert.equal(excel.changes, 0);

    excel.names.set(name, "='Summary'!$E$2");
    const preview = await adapter.patch({ ...patch, preview: true }, adapter.revision);
    assert.deepEqual(preview.sum.destination, { worksheet: 'Summary', cell: 'E2' });
    assert.equal(preview.sum.destination_name, name);
    excel.afterWrite = () => {
        if (!excel.totals.E2.formula) return;
        excel.names.set(name, '=Summary!$F$2');
        excel.afterWrite = null;
    };
    await assert.rejects(adapter.patch(patch, adapter.revision), /changed during replay.*restored the original cells/);
    assert.equal(excel.data[1][2], 10);
    assert.equal(excel.totals.E2.value, 'Previous total');

    const applied = await adapter.patch(patch, adapter.revision);
    assert.deepEqual(applied.sum.destination, { worksheet: 'Summary', cell: 'F2' });
    assert.equal(applied.sum.destination_name, name);
    assert.equal(applied.sum.value, 62.5);
    assert.equal(excel.totals.D2.value, 'Keep the old cell');
    assert.equal(excel.totals.E2.value, 'Previous total');
});

test('recorded row totals follow a typed key and reordered headers through preview and replay', async () => {
    const excel = workbook();
    const adapter = new WorkbookAdapter(() => {});
    excel.data.splice(0, 4, ['SKU', 'Jan', 'Feb', 'Mar', 'Note'], ['007', 1, 2, 3, 9999], [7, 120, 220, 180, 9999], ['Total', 121, 222, 183, 0]);
    excel.selectedSummary = 'D2';
    excel.totals.D2.formula = '=SUM(Inventory!B2:D2)';
    excel.names.set('QuarterTotal', '=Summary!$D$2');
    const sum = await adapter.recordSum({ table: 'Current', key_column: 'SKU' });
    assert.deepEqual(sum, { row_source: { table: 'Current', key_column: 'SKU', key: '007', columns: ['Jan', 'Feb', 'Mar'] },
        destination: { name: 'QuarterTotal' } });
    excel.data.splice(0, 4, ['SKU', 'Mar', 'Feb', 'Note', 'Jan'], [7, 180, 220, 9999, 120], ['007', 14, 21, 9999, 9], ['Total', 194, 241, 0, 129]);
    excel.totals.D2.formula = null;
    excel.names.set('QuarterTotal', '=Summary!$E$2');
    const patch = { table: 'Current', headers: ['SKU', 'Jan'], keys: ['SKU'], rows: [['007', 19]], sum };
    const preview = await adapter.patch({ ...patch, preview: true }, adapter.revision);
    assert.deepEqual(preview.edit_preview, { table: 'Current', worksheet: 'Inventory', edits: [
        { cell: 'E3', column: 'Jan', key: { SKU: '007' }, before: 9, after: 19 },
    ] });
    assert.deepEqual(preview.sum.source_cells, ['E3', 'C3', 'B3']);
    assert.equal(preview.sum.formula, '=SUM(Inventory!E3,Inventory!C3,Inventory!B3)');
    assert.equal(preview.sum.value, undefined);

    const missing = { ...sum, row_source: { ...sum.row_source, key: 'missing' } };
    await assert.rejects(adapter.patch({ ...patch, sum: missing }, adapter.revision), /missing the recorded row key/);
    excel.data[1][0] = '007';
    await assert.rejects(adapter.patch(patch, adapter.revision), /duplicate row key/);
    assert.equal(excel.changes, 0);
    assert.equal(excel.totals.E2.value, 'Previous total');
    assert.equal(excel.data[2][4], 9);

    excel.data[1][0] = 7;
    excel.afterWrite = () => {
        excel.data[2][0] = 'changed';
        excel.afterWrite = null;
    };
    const standalone = { ...sum, destination: { worksheet: 'Summary', cell: 'E2' } };
    await assert.rejects(adapter.patch({ sum: standalone }, adapter.revision), /row in table.*changed during replay.*restored the original cells/);
    assert.equal(excel.totals.E2.value, 'Previous total');
    assert.equal(excel.totals.E2.formula, null);

    excel.data[2][0] = '007';
    const result = await adapter.patch(patch, adapter.revision);
    assert.deepEqual(result.sum, { ...preview.sum, value: 54 });
    assert.equal(result.edit_preview, undefined);
    assert.equal(excel.totals.D2.value, 'Previous total');
    assert.equal(excel.totals.E2.value, 54);
    assert.equal(excel.data[1][4], 120);
});

test('live previews keep exact values and count details omitted from large replies', async () => {
    const excel = workbook();
    const adapter = new WorkbookAdapter(() => {});
    const longText = '<'.repeat(32767);
    excel.data[1][1] = excel.data[2][1] = longText;
    const patch = { table: 'Current', headers: ['SKU', 'Amount'], keys: ['SKU'], rows: [['0010', null], ['B-05', false]],
        version: { binding: 'fixture', revision: 0 }, preview_recipe: 'a'.repeat(64) };
    const preview = await adapter.patch({ ...patch, preview: true }, adapter.revision);
    assert.equal(preview.cells, 2);
    assert.deepEqual(preview.edit_preview, { table: 'Current', worksheet: 'Inventory', omitted: 1, edits: [
        { cell: 'B2', column: 'Amount', key: { SKU: '0010' }, before: longText, after: null },
    ] });
    assert.equal(excel.changes, 0);
    assert.equal(excel.data[1][1], longText);
    assert.equal(excel.data[2][1], longText);
    assert.match(preview.preview_id, /^[a-f0-9]{64}$/);
    excel.data[2][1] = 'Changed after preview';
    await assert.rejects(adapter.patch({ ...patch, preview_id: preview.preview_id }, adapter.revision), /preview is out of date/);
    assert.equal(excel.changes, 0);
    assert.equal(excel.data[1][1], longText);
});

test('apply this live preview checks the current before values and named SUM destination', async () => {
    const excel = workbook();
    excel.data[1][1] = 9;
    excel.data[2][1] = 12;
    excel.names.set('QuarterTotal', '=Summary!$D$2');
    const adapter = new WorkbookAdapter(() => {});
    const patch = { version: { binding: 'fixture', revision: 0 }, table: 'Current', headers: ['SKU', 'Amount'], keys: ['SKU'],
        rows: [['0010', 19]], preview_recipe: '1'.repeat(64),
        sum: { source: { table: 'Current', column: 'Amount' }, destination: { name: 'QuarterTotal' } } };
    const preview = await adapter.patch({ ...patch, preview: true }, adapter.revision);
    assert.equal(preview.edit_preview.edits[0].before, 9);
    excel.names.set('QuarterTotal', '=Summary!$E$2');
    await assert.rejects(adapter.patch({ ...patch, preview_id: preview.preview_id }, adapter.revision), /preview is out of date/);
    excel.names.set('QuarterTotal', '=Summary!$D$2');
    excel.data[1][1] = 12;
    await assert.rejects(adapter.patch({ ...patch, preview_id: preview.preview_id }, adapter.revision), /preview is out of date/);
    assert.equal(excel.changes, 0);
    assert.equal(excel.totals.D2.value, 'Previous total');
    const fresh = await adapter.patch({ ...patch, preview: true }, adapter.revision);
    const applied = await adapter.patch({ ...patch, preview_id: fresh.preview_id }, adapter.revision);
    assert.equal(applied.preview_id, fresh.preview_id);
    assert.equal(excel.data[1][1], 19);
    assert.equal(applied.sum.value, 31);
});

test('three sums preflight as a group and a failed third readback restores the group and table edits', async () => {
    const excel = workbook();
    excel.data.splice(0, 4,
        ['SKU', 'Tax', 'Amount', 'Rebate'], ['B-05', 5, 20, 3], ['0010', 7, 10, 4], ['Total', 0, 30, 7]);
    const adapter = new WorkbookAdapter(() => {});
    const sums = [['Amount', 'D2'], ['Tax', 'E2'], ['Rebate', 'F2']].map(([column, cell]) => ({
        source: { table: 'Current', column }, destination: { worksheet: 'Summary', cell },
    }));
    const patch = { table: 'Current', headers: ['SKU', 'Amount', 'Tax'], keys: ['SKU'], rows: [['0010', 42.5, 11]], sums };
    const preview = await adapter.patch({ ...patch, preview: true }, adapter.revision);
    assert.equal(preview.cells, 5);
    assert.deepEqual(preview.sums.map(({ formula, value }) => [formula, value]), [
        ['=SUM(Inventory!C2:C3)', undefined], ['=SUM(Inventory!B2:B3)', undefined], ['=SUM(Inventory!D2:D3)', undefined],
    ]);
    assert.equal(excel.changes, 0);

    excel.totals.F2.merged = true;
    await assert.rejects(adapter.patch(patch, adapter.revision), /outside tables, merged cells/);
    assert.equal(excel.changes, 0);

    excel.totals.F2.merged = false;
    excel.totals.F2.miscalculate = true;
    for (const request of [patch, { sums }]) {
        await assert.rejects(adapter.patch(request, adapter.revision), /Excel restored the original cells/);
        assert.deepEqual(excel.data[2], ['0010', 7, 10, 4]);
        for (const { value, formula } of Object.values(excel.totals)) {
            assert.equal(value, 'Previous total');
            assert.equal(formula, null);
        }
    }

    excel.totals.F2.miscalculate = false;
    const result = await adapter.patch(patch, adapter.revision);
    assert.equal(result.cells, 5);
    assert.deepEqual(result.sums.map(({ value }) => value), [62.5, 16, 7]);
    assert.deepEqual(excel.data[1], ['B-05', 5, 20, 3]);
    assert.deepEqual(excel.data[2], ['0010', 11, 42.5, 4]);
});

test('a named table selection follows a moved column and preview leaves the workbook selection alone', async () => {
    const excel = workbook();
    const adapter = new WorkbookAdapter(() => {});
    excel.selected = [0, 1, 1_048_576, 1];
    const wholeColumn = await adapter.recordSelection();
    assert.deepEqual(wholeColumn, { worksheet: 'Inventory', range: 'B:B' });
    excel.selected = [0, 0, 1, 1];
    assert.equal((await adapter.patch({ selection: wholeColumn, rows: null }, 0)).selection, 'Inventory!B:B');
    assert.deepEqual(excel.selected, [0, 1, 1_048_576, 1]);
    excel.selected = [1, 1, 2, 1];
    const selection = await adapter.recordSelection();
    assert.deepEqual(selection, { table: 'Current', column: 'Amount' });
    for (const row of excel.data) [row[1], row[2]] = [row[2], row[1]];
    const patch = { selection, rows: null };
    const preview = await adapter.patch({ ...patch, preview: true }, 0);
    assert.equal(preview.selection, 'Inventory!C2:C3');
    assert.deepEqual(excel.selected, [1, 1, 2, 1]);
    const result = await adapter.patch(patch, 0);
    assert.equal(result.selection, 'Inventory!C2:C3');
    assert.deepEqual(excel.selected, [1, 2, 2, 1]);
    assert.equal(excel.changes, 0);
});

test('a keyed selection follows the typed row and verifies exactly the requested areas', async () => {
    const excel = workbook();
    const adapter = new WorkbookAdapter(() => {});
    [excel.data[1], excel.data[2]] = [excel.data[2], excel.data[1]];
    excel.data[1][0] = 10;
    const row = { key_column: 'SKU', value: '0010' };
    const patch = { rows: [], selection: { table: 'Current', row } };
    const preview_recipe = 'a'.repeat(64);
    const preview = await adapter.patch({ ...patch, preview_recipe, preview: true }, 0);
    assert.equal(preview.selection, 'Inventory!A3:D3');
    assert.deepEqual(excel.selected, [0, 0, 1, 1]);
    [excel.data[1], excel.data[2]] = [excel.data[2], excel.data[1]];
    await assert.rejects(adapter.patch({ ...patch, preview_recipe, preview_id: preview.preview_id }, 0), /preview is out of date/);
    assert.deepEqual(excel.selected, [0, 0, 1, 1]);
    [excel.data[1], excel.data[2]] = [excel.data[2], excel.data[1]];
    assert.equal((await adapter.patch(patch, 0)).selection, 'Inventory!A3:D3');

    const subset = { ...patch, selection: { table: 'Current', row: { ...row, columns: ['Formula', 'Amount'] } } };
    Office.context.requirements.isSetSupported = (_api, version) => version !== '1.18';
    await assert.rejects(adapter.patch(subset, 0), /nonadjacent cells requires ExcelApi 1.18/);
    assert.deepEqual(excel.selected, [2, 0, 1, 4]);
    Office.context.requirements.isSetSupported = () => true;
    assert.equal((await adapter.patch(subset, 0)).selection, 'Inventory!B3,Inventory!D3');
    assert.deepEqual(excel.selectedAreas, [[2, 1, 1, 1], [2, 3, 1, 1]]);

    excel.data[1][0] = '0010';
    await assert.rejects(adapter.patch(patch, 0), /duplicate row key/);
    assert.deepEqual(excel.selectedAreas, [[2, 1, 1, 1], [2, 3, 1, 1]]);
    assert.equal(excel.changes, 0);
});

test('a total infers a column inside a table and requires one result cell', async () => {
    const excel = workbook();
    const adapter = new WorkbookAdapter(() => {});
    excel.selected = [2, 1, 1, 1];
    assert.deepEqual(await adapter.totalSources(), {
        tables: [{ name: 'Current', columns: ['SKU', 'Amount', 'Note', 'Formula'] }],
        selected: { table: 'Current', column: 'Amount' },
    });
    excel.selected = [2, 1, 1, 2];
    assert.equal((await adapter.totalSources()).selected, undefined);
    await assert.rejects(adapter.pickTotalCell(), /Select one result cell/);
    excel.selectedAreas = [[1, 1, 1, 1], [2, 3, 1, 1]];
    assert.equal((await adapter.totalSources()).selected, undefined);
    await assert.rejects(adapter.pickTotalCell(), /Select one result cell/);

    excel.selectedSummary = 'E2';
    assert.deepEqual(await adapter.pickTotalCell(), { worksheet: 'Summary', cell: 'E2' });
    excel.totals.E2.merged = true;
    await assert.rejects(adapter.pickTotalCell(), /outside tables, merged cells/);
    assert.equal(excel.changes, 0);
});

test('a mixed recipe writes only after Excel has applied its required selection', async () => {
    const excel = workbook();
    const adapter = new WorkbookAdapter(() => {});
    const patch = { table: 'Current', headers: ['SKU', 'Amount'], keys: ['SKU'], rows: [['0010', 42]],
        selection: { table: 'Current', column: 'Amount' } };
    await assert.rejects(adapter.patch({ ...patch, selection: { ...patch.selection, column: 'Missing' } }, 0), /Missing table column/);
    excel.ignoreSelection = true;
    await assert.rejects(adapter.patch(patch, 0), UnverifiedWrite);
    assert.equal(excel.changes, 0);
    assert.equal(excel.data[1][1], 0.1);
    excel.ignoreSelection = false;
    const result = await adapter.patch(patch, adapter.revision);
    assert.equal(result.selection, 'Inventory!B2:B3');
    assert.equal(result.cells, 1);
    assert.equal(excel.data[1][1], 42);
});

test('snapshots exclude totals, retain raw values, and fail if calculation invalidates the read', async () => {
    const excel = workbook();
    const invalidations = [];
    const adapter = new WorkbookAdapter((revision) => invalidations.push(revision));
    await adapter.watch();
    const capture = async () => {
        const rows = [];
        const result = await adapter.snapshot(['Current'], async (batch) => {
            if (batch.rows) rows.push(...batch.rows);
            else assert.deepEqual([batch.table_id, batch.row_count], ['table-1', 2]);
        });
        return { rows, result };
    };
    assert.deepEqual(await capture(), {
        rows: [['0010', '0.1', 'Before', '100'], ['B-05', '0.2', 'Keep', '200']],
        result: { revision: 0, office_syncs: 3 },
    });
    excel.data[1][1] = 0.45;
    await excel.fire('change');
    assert.equal((await capture()).rows[0][1], '0.45');
    await assert.rejects(adapter.snapshot(['Current'], async () => { await excel.fire('calculate'); }), /recalculated/);
    assert.deepEqual(invalidations, [1, 2]);
});

test('the live date guard rejects a mismatched epoch and legacy numeric dates before a write', async () => {
    const excel = workbook();
    const adapter = new WorkbookAdapter(() => {});
    excel.formats.set('1,1', 'yyyy-mm-dd');
    const patch = { table: 'Current', headers: ['SKU', 'Amount'], keys: ['SKU'], rows: [['0010', 46082]] };
    const before = await adapter.recordTable('Current');
    assert.equal(before.dateSystem, 1900);
    excel.epoch = 1904;
    assert.equal((await adapter.recordTable('Current')).dateSystem, 1904);
    await assert.rejects(adapter.patch({ ...patch, preview: true, recipe_date_system: 1900 }, 0), /source date system 1900.*1904/);
    await assert.rejects(adapter.patch({ ...patch, recipe_date_system: 0 }, 0), /date_system.*numeric dates/);
    assert.equal(excel.changes, 0);
    assert.equal((await adapter.patch({ ...patch, recipe_date_system: 1904 }, 0)).cells, 1);
});

test('keyed edits preserve other rows and formulas and verify typed literal values', async () => {
    const excel = workbook();
    const adapter = new WorkbookAdapter(() => {});
    await adapter.watch();
    const patch = {
        table: 'Current', headers: ['Note', 'SKU', 'Amount'], keys: ['SKU'],
        rows: [['=literal', 'B-05', 0.55]],
    };
    const pathChanged = new Error('The selected workbook changed paths.');
    await assert.rejects(adapter.patch(patch, 0, async () => { throw pathChanged; }), pathChanged);
    assert.equal(excel.changes, 0);
    assert.deepEqual(await adapter.patch(patch, 0), { revision: 1, rows: 1, cells: 2, office_syncs: 5 });
    assert.deepEqual(excel.data.slice(1), [
        ['0010', 0.1, 'Before', 100], ['B-05', 0.55, '=literal', 200], ['Total', 0.3, '', 300],
    ]);
    await assert.rejects(adapter.patch(patch, 0), /changed/);
    await assert.rejects(adapter.patch({ ...patch, headers: ['SKU', 'Formula'], rows: [['B-05', 8]] }, 1), /replace a formula/);
    assert.equal(excel.changes, 1);
    excel.afterWrite = () => { excel.data[2][2] = 'Changed during readback'; };
    await assert.rejects(adapter.patch(patch, 1), UnverifiedWrite);
    assert.equal(adapter.revision, 2);
});

test('snapshots cross more than one Excel range read in row order', async () => {
    const excel = workbook();
    const extra = Array.from({ length: 1100 }, (_, index) => [`Extra-${index}`, index, '', index]);
    excel.data.splice(-1, 0, ...extra);
    const adapter = new WorkbookAdapter(() => {});
    await adapter.watch();
    const sizes = [];
    const seen = [];
    const result = await adapter.snapshot(['Current'], async (batch) => {
        if (batch.rows) {
            sizes.push(batch.rows.length);
            seen.push(...batch.rows.map(([key]) => key));
        }
    });
    assert.deepEqual(sizes, [512, 512, 78]);
    assert.deepEqual(seen, ['0010', 'B-05', ...extra.map(([key]) => key)]);
    assert.equal(result.office_syncs, 5);
});

test('recorded pastes and clears replay on reordered rows without filling untouched cells', async () => {
    const excel = workbook();
    const adapter = new WorkbookAdapter(() => {});
    const before = await adapter.recordTable('Current');
    excel.data[1][1] = 0.75;
    excel.data[1][2] = '=literal';
    excel.data[2][2] = null;
    const after = await adapter.recordTable('Current');
    assert.deepEqual(recordedChanges(before, after, 'SKU'), [
        { row: '0010', column: 'Amount', before: 0.1, value: 0.75 },
        { row: '0010', column: 'Note', before: 'Before', value: '=literal' },
        { row: 'B-05', column: 'Note', before: 'Keep', value: null },
    ]);
    const reversed = { ...after, rows: [...after.rows].reverse() };
    assert.deepEqual(recordedChanges(before, reversed, 'SKU'), recordedChanges(before, after, 'SKU'));
    assert.throws(() => recordedChanges(before, { ...after, rows: [['new-key', ...after.rows[0].slice(1)], after.rows[1]] }, 'SKU'), /row key changed/);
    excel.data[1][1] = 0.1;
    excel.data[1][2] = 'Before';
    excel.data[2][2] = 'Keep';
    const patch = { table: 'Current', keys: ['SKU'], headers: ['SKU', 'Amount', 'Note'],
        rows: [['B-05', null, null], ['0010', 0.75, '=literal']], mask: [[false, false, true], [false, true, true]] };
    assert.equal((await adapter.patch({ ...patch, preview: true }, 0)).cells, 3);
    assert.equal(excel.changes, 0);
    assert.equal((await adapter.patch(patch, 0)).cells, 3);
    assert.deepEqual(excel.data.slice(1, 3), [['0010', 0.75, '=literal', 100], ['B-05', 0.2, null, 200]]);
});
