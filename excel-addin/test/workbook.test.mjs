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
    const state = { data, changes: 0, afterWrite: null, epoch: 1900, formats: new Map(),
        fire: (name, changeType = 'RangeEdited') => events.get(name)({ changeType }) };
    globalThis.Office = { context: { requirements: { isSetSupported: () => true } } };
    globalThis.Excel = {
        run: async (callback) => {
            const edits = [];
            const range = (row, column, height, width) => ({
                rowIndex: row, columnIndex: column,
                rowCount: height, columnCount: width,
                load() {},
                get values() { return data.slice(row, row + height).map((values) => values.slice(column, column + width)); },
                get valueTypes() {
                    return this.values.map((row) => row.map((value) => value === null ? 'Empty' :
                        typeof value === 'boolean' ? 'Boolean' : typeof value === 'number' ? 'Double' : 'String'));
                },
                get valuesAsJson() {
                    return this.values.map((row, r) => row.map((value, c) => ({
                        type: this.valueTypes[r][c], basicValue: value,
                    })));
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
            const sheet = {
                id: 'sheet-id', name: 'Sheet1', load() { return this; }, getRangeByIndexes: range,
                getRange(address) {
                    const coordinate = (cell) => {
                        const [, letter, row] = /^([A-D])(\d+)$/.exec(cell);
                        return [Number(row) - 1, letter.charCodeAt(0) - 65];
                    };
                    const [first, last = first] = address.split(':');
                    const [row, column] = coordinate(first);
                    const [lastRow, lastColumn] = coordinate(last);
                    return range(row, column, lastRow - row + 1, lastColumn - column + 1);
                },
            };
            const table = {
                id: 'table-1', name: 'Current', showHeaders: true, load() {},
                getHeaderRowRange: () => range(0, 0, 1, data[0].length),
                getRange: () => ({ address: 'Sheet1!A1:D4', load() { return this; } }),
                rows: { getCount: () => ({ value: data.length - 2 }) },
                worksheet: sheet,
            };
            return callback({
                workbook: {
                    readOnly: false, load() {},
                    functions: { date: () => ({ value: state.epoch === 1900 ? 36526 : 35064, load() {} }) },
                    worksheets: {
                        items: [sheet], load() {}, getCount: () => ({ value: 1 }),
                        getItem(name) {
                            if (!['Sheet1', sheet.id].includes(name)) throw new Error('Missing worksheet');
                            return sheet;
                        },
                        onChanged: event('change'), onCalculated: event('calculate'),
                        onAdded: event('addSheet'), onDeleted: event('deleteSheet'),
                    },
                    tables: {
                        items: [table], load() {}, getCount: () => ({ value: 1 }),
                        onAdded: event('addTable'), onDeleted: event('deleteTable'),
                        getItem: (name) => { assert.equal(name, 'Current'); return table; },
                    },
                },
                async sync() {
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

test('live Excel discovery supplies a readable table range with the base API', async () => {
    const excel = workbook();
    Office.context.requirements.isSetSupported = (_, version) => version !== '1.16';
    const adapter = new WorkbookAdapter(() => {});
    const reply = await adapter.documentBatch([
        { command: 'view', mode: 'outline' },
        { command: 'query', selector: 'table[name=Current]' },
    ], 0, async () => {}, 4096);
    assert.equal(reply.status, 'verified');
    assert.equal(reply.results[0].sheets[0].range_path_prefix, '/Sheet1/');
    assert.deepEqual(reply.results[1].matches, [{ type: 'table', name: 'Current', sheet: 'Sheet1', path: '/Sheet1/A1:D4' }]);
    assert.equal(excel.changes, 0);
});

test('a live document batch reads its own typed writes between commands', async () => {
    const excel = workbook();
    const adapter = new WorkbookAdapter(() => {});
    const reply = await adapter.documentBatch([
        { command: 'set', path: '/Sheet1/B2:B3', props: [{ name: 'value', number: 0 }] },
        { command: 'set', path: '/Sheet1/C2', props: [{ name: 'value', value: '001' }] },
        { command: 'get', path: '/Sheet1/B2:C3' },
    ], 0, async () => {}, 4096);
    assert.equal(reply.status, 'verified');
    assert.deepEqual(reply.results[2].values, [[0, '001'], [0, 'Keep']]);
    assert.equal(excel.data[1][3], 100);
});

test('a sync failure after writes restores the original cells and verifies rollback', async () => {
    const excel = workbook();
    const adapter = new WorkbookAdapter(() => {});
    const before = structuredClone(excel.data);
    excel.afterWrite = () => {
        if (excel.changes === 2) throw new Error('Office failed while applying the second write');
    };
    const reply = await adapter.documentBatch([
        { command: 'set', path: '/Sheet1/B2:B3', props: [{ name: 'value', number: 0 }] },
        { command: 'set', path: '/Sheet1/C2', props: [{ name: 'value', boolean: false }] },
    ], 0, async () => {}, 4096);
    assert.equal(reply.status, 'rolled_back');
    assert.equal(reply.failed_step, 2);
    assert.deepEqual(excel.data, before);
});

test('live rollback preserves a conflicting user edit and reports an unconfirmed outcome', async () => {
    const excel = workbook();
    const adapter = new WorkbookAdapter(() => {});
    excel.afterWrite = () => {
        if (excel.changes !== 2) return;
        excel.data[1][1] = 0.9;
        throw new Error('Office failed after another edit');
    };
    const reply = await adapter.documentBatch([
        { command: 'set', path: '/Sheet1/B2:B3', props: [{ name: 'value', number: 0 }] },
        { command: 'set', path: '/Sheet1/C2', props: [{ name: 'value', value: 'Changed' }] },
    ], 0, async () => {}, 4096);
    assert.equal(reply.status, 'unconfirmed');
    assert.equal(excel.data[1][1], 0.9);
    assert.equal(excel.data[2][1], 0.2);
    assert.equal(excel.data[1][2], 'Before');
});

test('live batches reject any formula write target before applying the first command', async () => {
    const excel = workbook();
    const adapter = new WorkbookAdapter(() => {});
    const reply = await adapter.documentBatch([
        { command: 'set', path: '/Sheet1/B2', props: [{ name: 'value', number: 0 }] },
        { command: 'set', path: '/Sheet1/D2', props: [{ name: 'value', number: 0 }] },
    ], 0, async () => {}, 4096);
    assert.equal(reply.status, 'failed');
    assert.equal(reply.failed_step, 2);
    assert.equal(excel.changes, 0);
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
