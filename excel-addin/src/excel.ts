type Cell = string | number | boolean | null;

export interface Batch {
    table: string;
    table_id?: string;
    headers?: string[];
    row_count?: number;
    rows?: string[][];
}

export interface Patch {
    workbook: string;
    table: string;
    version: { binding: string; revision: number };
    headers: string[];
    keys: string[];
    rows: Cell[][];
}

interface TableInfo {
    id: string;
    firstRow: number;
    firstColumn: number;
    headers: string[];
    rows: number;
}

interface Update {
    range: Excel.Range;
    formulas: Excel.RangeAreas;
    want: Cell[][];
    typed: Excel.CellValue[][];
}

const cellsPerRead = 2048;

export class UnverifiedWrite extends Error {}

function tableProperties(table: Excel.Table) {
    table.load(['id', 'showHeaders']);
    const header = table.getHeaderRowRange();
    header.load(['values', 'rowIndex', 'columnIndex']);
    return { header, count: table.rows.getCount() };
}

function describe(table: Excel.Table, properties: ReturnType<typeof tableProperties>): TableInfo {
    const { header, count } = properties;
    const names: unknown[] = header.values[0];
    if (!table.showHeaders || !names?.length || !names.every((name): name is string => typeof name === 'string' && name.trim() !== '')) {
        throw new Error('The named table needs a visible header row.');
    }
    return { id: table.id, firstRow: header.rowIndex + 1, firstColumn: header.columnIndex, headers: names, rows: count.value };
}

function stableTable(before: TableInfo, after: TableInfo) {
    if (before.id !== after.id || before.firstRow !== after.firstRow || before.firstColumn !== after.firstColumn ||
        before.rows !== after.rows || JSON.stringify(before.headers) !== JSON.stringify(after.headers)) {
        throw new Error('The Excel table changed during the operation. Start a fresh job.');
    }
}

function cellValue(value: unknown, type: string, row: number, column: string): Cell {
    if (type === 'Empty') return null;
    if (type !== 'Error' && (typeof value === 'string' || typeof value === 'boolean' ||
        (typeof value === 'number' && Number.isFinite(value)))) return value;
    throw new Error(`Unsupported Excel value in table row ${row}, column ${column}.`);
}

function excelValue(value: Cell): Excel.CellValue {
    if (value === null) return { type: 'Empty' };
    if (typeof value === 'string' && value.length <= 32767) return { type: 'String', basicValue: value };
    if (typeof value === 'number' && Number.isFinite(value)) return { type: 'Double', basicValue: value };
    if (typeof value === 'boolean') return { type: 'Boolean', basicValue: value };
    throw new Error('The patch contains a value Excel cannot represent.');
}

function keyOf(values: Cell[]): string | undefined {
    if (values.some((value) => value === null || value === '')) return undefined;
    return JSON.stringify(values);
}

export class WorkbookAdapter {
    #revision = 0;

    constructor(private reportChange: (revision: number) => void) {}

    get revision() { return this.#revision; }

    private changed = async () => {
        this.reportChange(++this.#revision);
    };

    async watch() {
        await Excel.run(async (context) => {
            const { worksheets, tables } = context.workbook;
            worksheets.onChanged.add(this.changed);
            worksheets.onCalculated.add(this.changed);
            worksheets.onAdded.add(this.changed);
            worksheets.onDeleted.add(this.changed);
            tables.onAdded.add(this.changed);
            tables.onDeleted.add(this.changed);
            await context.sync();
        });
    }

    private requireRevision(expected: number) {
        if (this.revision !== expected) throw new Error('The workbook changed or recalculated. Start a fresh job.');
    }

    async snapshot(names: string[], emit: (batch: Batch) => Promise<void>) {
        const start = this.revision;
        let syncs = 0;
        await Excel.run(async (context) => {
            const sync = async () => { syncs++; await context.sync(); this.requireRevision(start); };
            const tables = names.map((name) => context.workbook.tables.getItem(name));
            const props = tables.map(tableProperties);
            await sync();
            const bounds = tables.map((table, i) => describe(table, props[i]));
            for (const [index, table] of tables.entries()) {
                const name = names[index];
                const { id, headers, rows, firstRow, firstColumn } = bounds[index];
                const width = headers.length;
                await emit({ table: name, table_id: id, headers, row_count: rows });
                const take = Math.max(1, Math.floor(cellsPerRead / width));
                for (let row = 0; row < rows; row += take) {
                    const count = Math.min(take, rows - row);
                    const range = table.worksheet.getRangeByIndexes(firstRow + row, firstColumn, count, width);
                    range.load(['values', 'valueTypes']);
                    await sync();
                    if (range.values?.length !== count) throw new Error('Excel returned an incomplete range.');
                    const values = range.values.map((fields, offset) => {
                        if (fields.length !== width) throw new Error('Excel returned a range of a different width.');
                        return fields.map((value, column) => {
                            const cell = cellValue(value, range.valueTypes[offset][column], row + offset + 1, headers[column]);
                            return cell === null ? '' : String(cell);
                        });
                    });
                    await emit({ table: name, rows: values });
                }
            }
            const current = tables.map(tableProperties);
            await sync();
            for (const [i, table] of tables.entries()) stableTable(bounds[i], describe(table, current[i]));
        });
        this.requireRevision(start);
        return { revision: start, office_syncs: syncs };
    }

    async patch(patch: Patch, expectedRevision: number) {
        this.requireRevision(expectedRevision);
        if (!Office.context.requirements.isSetSupported('ExcelApi', '1.16')) {
            throw new Error('Typed table updates require ExcelApi 1.16.');
        }
        let attempted = false;
        let syncs = 0;
        let cells = 0;
        try {
            await Excel.run(async (context) => {
                const sync = async () => { syncs++; await context.sync(); this.requireRevision(expectedRevision); };
                const book = context.workbook;
                book.load('readOnly');
                const table = book.tables.getItem(patch.table);
                const props = tableProperties(table);
                await sync();
                const before = describe(table, props);
                if (book.readOnly) throw new Error('The workbook is read-only.');
                if (!before.rows) throw new Error('The live table has no rows to match.');
                const width = patch.headers.length;
                if (!patch.rows.length || !patch.keys.length || patch.keys.length >= width ||
                    patch.rows.length * width > 2000 || new Set(patch.headers).size !== width ||
                    new Set(patch.keys).size !== patch.keys.length) throw new Error('Invalid live table patch.');
                const positions = patch.headers.map((header) => before.headers.indexOf(header));
                const keys = patch.keys.map((key) => patch.headers.indexOf(key));
                if (positions.includes(-1) || keys.includes(-1)) throw new Error('A live output column is missing from the target table.');
                if (before.rows * keys.length > 100000) throw new Error('The live table exceeds the key scan budget.');
                const sheet = table.worksheet;
                const keyRanges = keys.map((key) => {
                    const range = sheet.getRangeByIndexes(before.firstRow, before.firstColumn + positions[key], before.rows, 1);
                    range.load(['values', 'valueTypes']);
                    return range;
                });
                const targetKey = (row: number) => keyOf(keyRanges.map((range, index) =>
                    cellValue(range.values[row][0], range.valueTypes[row][0], row + 1, patch.keys[index])));
                await sync();
                const lookup = new Map<string, number>();
                for (let row = 0; row < before.rows; row++) {
                    const key = targetKey(row);
                    if (key === undefined) continue;
                    if (lookup.has(key)) throw new Error('The live target has duplicate keys.');
                    lookup.set(key, row);
                }
                const updates = new Map<number, { row: Cell[]; key: string }>();
                for (const row of patch.rows) {
                    if (row.length !== width) throw new Error('The patch row width differs from the headers.');
                    const key = keyOf(keys.map((index) => row[index]));
                    const index = key === undefined ? undefined : lookup.get(key);
                    if (index === undefined || key === undefined) throw new Error('A patch key is missing from the live target.');
                    if (updates.has(index)) throw new Error('The live output contains duplicate keys.');
                    updates.set(index, { row, key });
                }
                const order = Array.from(updates.keys()).sort((a, b) => a - b);
                const changes: Update[] = [];
                for (let column = 0; column < width; column++) {
                    if (keys.includes(column)) continue;
                    for (let start = 0, end: number; start < order.length; start = end) {
                        end = start + 1;
                        while (end < order.length && order[end] === order[end - 1] + 1) end++;
                        const values = order.slice(start, end).map((index) => [updates.get(index)!.row[column]]);
                        const range = sheet.getRangeByIndexes(before.firstRow + order[start], before.firstColumn + positions[column], values.length, 1);
                        const formulas = range.getSpecialCellsOrNullObject('Formulas');
                        changes.push({ range, formulas, want: values, typed: values.map((row) => row.map(excelValue)) });
                        cells += values.length;
                    }
                }
                const current = tableProperties(table);
                for (const range of keyRanges) range.load(['values', 'valueTypes']);
                await sync();
                stableTable(before, describe(table, current));
                for (const [index, entry] of updates) {
                    if (targetKey(index) !== entry.key) throw new Error('A live target key moved during the update.');
                }
                if (changes.some(({ formulas }) => !formulas.isNullObject)) throw new Error('The live output would replace a formula.');

                attempted = true;
                for (const change of changes) change.range.valuesAsJson = change.typed;
                syncs++;
                await context.sync();
                const verified = tableProperties(table);
                for (const range of keyRanges) range.load(['values', 'valueTypes']);
                for (const change of changes) {
                    change.range.load(['values', 'valueTypes']);
                    change.formulas = change.range.getSpecialCellsOrNullObject('Formulas');
                }
                syncs++;
                await context.sync();
                stableTable(before, describe(table, verified));
                for (const [index, entry] of updates) {
                    if (targetKey(index) !== entry.key) throw new Error('Readback found a different live target key.');
                }
                for (const { range, want, formulas } of changes) {
                    if (!formulas.isNullObject || range.values?.length !== want.length ||
                        want.some(([value], row) => (value ?? '') !== (cellValue(range.values[row][0], range.valueTypes[row][0], row+1, 'readback') ?? ''))) {
                        throw new Error('Readback differed from the requested table cells.');
                    }
                }
            });
        } catch (error) {
            if (attempted) throw new UnverifiedWrite(error instanceof Error ? error.message : String(error));
            throw error;
        } finally {
            if (attempted) await this.changed();
        }
        return { revision: this.revision, rows: patch.rows.length, cells, office_syncs: syncs };
    }
}
