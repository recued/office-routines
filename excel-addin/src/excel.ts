export type Cell = string | number | boolean | null;
export type RecordedCell = Cell | { formula: string };
export type DateSystem = 1900 | 1904;

export interface RecordedTable {
    id: string;
    name: string;
    headers: string[];
    rows: RecordedCell[][];
    dateSystem: DateSystem;
}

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
    mask?: boolean[][];
    preview?: boolean;
    recipe_date_system?: DateSystem | 0;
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

function dateProbe(book: Excel.Workbook) {
    const output = book.functions.date(2000, 1, 1);
    output.load('value');
    return output;
}

function dateSystem(value: number): DateSystem {
    if (value === 36526) return 1900;
    if (value === 35064) return 1904;
    throw new Error('OfficeRoutines could not identify this workbook’s Excel date system.');
}

function checkLegacyDate(value: Cell, format: unknown) {
    if (typeof value !== 'number') return;
    if (typeof format !== 'string') throw new Error('OfficeRoutines could not verify the target cell’s number format.');
    const code = format.toLowerCase();
    const tokens = code.replace(/"[^"]*"|\\.|[_*].|\[[^\]]*\]/g, '');
    if (/[ymdhs]/.test(tokens) || code.includes('[$-f800]') || code.includes('[$-f400]')) {
        throw new Error('Record the recipe again or confirm and set its date_system before replaying numeric dates.');
    }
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

    async recordTable(name: string): Promise<RecordedTable> {
        const revision = this.revision;
        const encoder = new TextEncoder();
        return Excel.run(async (context) => {
            const sync = async () => { await context.sync(); this.requireRevision(revision); };
            const book = context.workbook;
            const table = book.tables.getItem(name);
            const properties = tableProperties(table);
            const originalDate = dateProbe(book);
            await sync();
            const info = describe(table, properties);
            const width = info.headers.length;
            if (!info.rows || info.rows * width > 10000) {
                throw new Error('Choose a named table with up to 10,000 data cells.');
            }
            const rows: RecordedCell[][] = [];
            let bytes = 0;
            const take = Math.max(1, Math.floor(cellsPerRead / width));
            for (let offset = 0; offset < info.rows; offset += take) {
                const count = Math.min(take, info.rows - offset);
                const firstRow = info.firstRow + offset;
                const range = table.worksheet.getRangeByIndexes(firstRow, info.firstColumn, count, width);
                range.load(['values', 'valueTypes', 'formulas']);
                const formulas = range.getSpecialCellsOrNullObject('Formulas');
                await sync();
                const formulaCells = new Set<number>();
                if (!formulas.isNullObject) {
                    formulas.areas.load('items/rowIndex,items/columnIndex,items/rowCount,items/columnCount');
                    await sync();
                    for (const area of formulas.areas.items) {
                        for (let y = area.rowIndex; y < area.rowIndex + area.rowCount; y++) {
                            for (let x = area.columnIndex; x < area.columnIndex + area.columnCount; x++) {
                                formulaCells.add((y - firstRow) * width + x - info.firstColumn);
                            }
                        }
                    }
                }
                if (range.values.length !== count || range.values.some((row) => row.length !== width)) {
                    throw new Error('Excel returned an incomplete recording range.');
                }
                for (const [row, fields] of range.values.entries()) {
                    const values = fields.map((value, column) => formulaCells.has(row * width + column) ?
                        { formula: String(range.formulas[row][column]) } :
                        cellValue(value, range.valueTypes[row][column], offset + row + 1, info.headers[column]));
                    bytes += encoder.encode(JSON.stringify(values)).length;
                    if (bytes > 2 * 1024 * 1024) throw new Error('The recording table exceeds 2 MiB.');
                    rows.push(values);
                }
            }
            const current = tableProperties(table);
            const currentDate = dateProbe(book);
            await sync();
            stableTable(info, describe(table, current));
            const system = dateSystem(originalDate.value);
            if (dateSystem(currentDate.value) !== system) throw new Error('The workbook date system changed during the recording.');
            return { id: info.id, name, headers: info.headers, rows, dateSystem: system };
        });
    }

    async tablesForRecording(): Promise<string[]> {
        return Excel.run(async (context) => {
            const tables = context.workbook.tables;
            tables.load('items/name');
            await context.sync();
            return tables.items.map((table) => table.name);
        });
    }

    async headersForRecording(name: string): Promise<string[]> {
        return Excel.run(async (context) => {
            const table = context.workbook.tables.getItem(name);
            const properties = tableProperties(table);
            await context.sync();
            return describe(table, properties).headers;
        });
    }

    async patch(patch: Patch, expectedRevision: number, checkWorkbook?: () => Promise<void>) {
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
                const recipeDate = patch.recipe_date_system;
                const hasNumbers = recipeDate !== undefined && patch.rows.some((row) => row.some((value) => typeof value === 'number'));
                const legacyNumbers = hasNumbers && recipeDate === 0;
                const checkDate = (result?: Excel.FunctionResult<number>) => {
                    if (!result) return;
                    const target = dateSystem(result.value);
                    if (target !== recipeDate) throw new Error(`Numeric recipe values require the source date system ${recipeDate}, and the target uses ${target}.`);
                };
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
                const updates = new Map<number, { row: Cell[]; key: string; input: number }>();
                for (const [input, row] of patch.rows.entries()) {
                    if (row.length !== width) throw new Error('The patch row width differs from the headers.');
                    const key = keyOf(keys.map((index) => row[index]));
                    const index = key === undefined ? undefined : lookup.get(key);
                    if (index === undefined || key === undefined) throw new Error('A patch key is missing from the live target.');
                    if (updates.has(index)) throw new Error('The live output contains duplicate keys.');
                    updates.set(index, { row, key, input });
                }
                const order = Array.from(updates.keys()).sort((a, b) => a - b);
                const changes: Update[] = [];
                for (let column = 0; column < width; column++) {
                    if (keys.includes(column)) continue;
                    const selected = patch.mask ? order.filter((row) => patch.mask![updates.get(row)!.input][column]) : order;
                    for (let start = 0, end: number; start < selected.length; start = end) {
                        end = start + 1;
                        while (end < selected.length && selected[end] === selected[end - 1] + 1) end++;
                        const values = selected.slice(start, end).map((index) => [updates.get(index)!.row[column]]);
                        const range = sheet.getRangeByIndexes(before.firstRow + selected[start], before.firstColumn + positions[column], values.length, 1);
                        const formulas = range.getSpecialCellsOrNullObject('Formulas');
                        changes.push({ range, formulas, want: values, typed: values.map((row) => row.map(excelValue)) });
                        cells += values.length;
                    }
                }
                const current = tableProperties(table);
                for (const range of keyRanges) range.load(legacyNumbers ? ['values', 'valueTypes', 'numberFormat'] : ['values', 'valueTypes']);
                if (legacyNumbers) for (const { range } of changes) range.load('numberFormat');
                const targetDate = hasNumbers && recipeDate ? dateProbe(book) : undefined;
                await sync();
                stableTable(before, describe(table, current));
                checkDate(targetDate);
                for (const [index, entry] of updates) {
                    if (targetKey(index) !== entry.key) throw new Error('A live target key moved during the update.');
                    if (legacyNumbers) keys.forEach((key, column) => checkLegacyDate(entry.row[key], keyRanges[column].numberFormat[index][0]));
                }
                if (legacyNumbers) {
                    for (const { range, want } of changes) want.forEach(([value], row) => checkLegacyDate(value, range.numberFormat[row][0]));
                }
                if (changes.some(({ formulas }) => !formulas.isNullObject)) throw new Error('The live output would replace a formula.');

                if (checkWorkbook) {
                    await checkWorkbook();
                    this.requireRevision(expectedRevision);
                }
                if (changes.length === 0) throw new Error('The live patch contains no value updates.');
                if (patch.preview) return;
                attempted = true;
                for (const change of changes) change.range.valuesAsJson = change.typed;
                syncs++;
                await context.sync();
                const verified = tableProperties(table);
                const verifiedDate = targetDate ? dateProbe(book) : undefined;
                for (const range of keyRanges) range.load(['values', 'valueTypes']);
                for (const change of changes) {
                    change.range.load(['values', 'valueTypes']);
                    change.formulas = change.range.getSpecialCellsOrNullObject('Formulas');
                }
                syncs++;
                await context.sync();
                await checkWorkbook?.();
                stableTable(before, describe(table, verified));
                checkDate(verifiedDate);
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
