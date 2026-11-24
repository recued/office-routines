import assert from 'node:assert/strict';
import { test } from 'node:test';
import { UnverifiedWrite, WorkbookAdapter } from '../dist/excel.js';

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
    const state = { data, changes: 0, afterWrite: null, fire: (name) => events.get(name)() };
    globalThis.Office = { context: { requirements: { isSetSupported: () => true } } };
    globalThis.Excel = {
        run: async (callback) => {
            const edits = [];
            const range = (row, column, height, width) => ({
                rowIndex: row, columnIndex: column,
                load() {},
                get values() { return data.slice(row, row + height).map((values) => values.slice(column, column + width)); },
                get valueTypes() {
                    return this.values.map((row) => row.map((value) => value === null ? 'Empty' :
                        typeof value === 'boolean' ? 'Boolean' : typeof value === 'number' ? 'Double' : 'String'));
                },
                getSpecialCellsOrNullObject(kind) {
                    assert.equal(kind, 'Formulas');
                    const count = height;
                    return { get isNullObject() {
                        for (let r = row; r < row + count; r++) {
                            for (let c = column; c < column + width; c++) if (formulas.has(`${r},${c}`)) return false;
                        }
                        return true;
                    } };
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
                id: 'table-1', showHeaders: true, load() {},
                getHeaderRowRange: () => range(0, 0, 1, data[0].length),
                rows: { getCount: () => ({ value: data.length - 2 }) },
                worksheet: { getRangeByIndexes: range },
            };
            return callback({
                workbook: {
                    readOnly: false, load() {},
                    worksheets: {
                        onChanged: event('change'), onCalculated: event('calculate'),
                        onAdded: event('addSheet'), onDeleted: event('deleteSheet'),
                    },
                    tables: {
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

test('keyed edits preserve other rows and formulas and verify typed literal values', async () => {
    const excel = workbook();
    const adapter = new WorkbookAdapter(() => {});
    await adapter.watch();
    const patch = {
        table: 'Current', headers: ['Note', 'SKU', 'Amount'], keys: ['SKU'],
        rows: [['=literal', 'B-05', 0.55]],
    };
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
