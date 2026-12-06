export type Cell = string | number | boolean | null;
export type RecordedCell = Cell | { formula: string };
export type DateSystem = 1900 | 1904;
export interface ExcelTableColumn { table: string; column: string }
type ExcelRangeSelection = { worksheet: string; range: string } | ExcelTableColumn;
export type ExcelSelection = ExcelRangeSelection | { table: string; row: ExcelRowSelection };
export interface ExcelCellRef { worksheet: string; cell: string }
export interface ExcelTotalSources {
    tables: { name: string; columns: string[] }[];
    selected?: ExcelTableColumn;
}
export type ExcelSumDestination = ExcelCellRef | { name: string };
interface RowBinding { table: string; key_column: string }
type ExcelRowSelection = { key_column: string; columns?: string[]; date_system?: DateSystem } &
    ({ value: string } | { number: number } | { boolean: boolean });
interface ExcelRowSource extends RowBinding { key: Exclude<Cell, null>; columns: string[]; date_system?: DateSystem }
export type ExcelSum = ({ source: ExcelRangeSelection; row_source?: never } | { row_source: ExcelRowSource; source?: never }) & {
    destination: ExcelSumDestination;
};
export interface ExcelSumResult {
    source: { worksheet: string; range?: string };
    source_cells?: string[];
    destination: ExcelCellRef;
    destination_name?: string;
    formula: string;
    value?: number;
}

interface ExcelCellEdit {
    cell: string;
    column: string;
    key: Record<string, Cell>;
    before: Cell;
    after: Cell;
}

export interface ExcelEditPreview {
    table: string;
    worksheet: string;
    edits: ExcelCellEdit[];
    omitted?: number;
}

type PlannedCell = Omit<ExcelCellEdit, 'cell' | 'before'> & { rowIndex: number; columnIndex: number };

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
    preview_id?: string;
    preview_recipe?: string;
    recipe_date_system?: DateSystem | 0;
    selection?: ExcelSelection;
    sum?: ExcelSum;
    sums?: ExcelSum[];
}

interface PatchResult {
    revision: number;
    rows: number;
    cells: number;
    office_syncs: number;
    selection?: string;
    sum?: ExcelSumResult;
    sums?: ExcelSumResult[];
    edit_preview?: ExcelEditPreview;
    preview_id?: string;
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
const previewCellsPerRead = 16;
const editPreviewBytes = 256 << 10;
const keyScanLimit = 100_000;
const maxSumArguments = 255;
const selectionProperties = ['address', 'rowIndex', 'rowCount', 'columnIndex', 'columnCount'];
const a1Range = /^(?:\$?[A-Z]{1,3}\$?[1-9]\d{0,6}(?::\$?[A-Z]{1,3}\$?[1-9]\d{0,6})?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?[1-9]\d{0,6}:\$?[1-9]\d{0,6})$/i;

export class UnverifiedWrite extends Error {}

export function supportsRecipeSum() {
    return Office.context.requirements.isSetSupported('ExcelApi', '1.13');
}

export function supportsRecipePreview() {
    return typeof globalThis.crypto?.subtle?.digest === 'function';
}

async function hashPreview(value: unknown) {
    const bytes = new TextEncoder().encode(JSON.stringify(value));
    const hash = await globalThis.crypto.subtle.digest('SHA-256', bytes);
    return Array.from(new Uint8Array(hash), (byte) => byte.toString(16).padStart(2, '0')).join('');
}

async function checkRecipePreview(patch: Patch, plan: unknown) {
    if (!patch.preview_recipe) return;
    const id = await hashPreview({ recipe: patch.preview_recipe, version: patch.version, plan });
    if (patch.preview_id && id !== patch.preview_id) {
        throw new Error('This recipe preview is out of date. Preview the targets again.');
    }
    return id;
}

function rangeAddress(range: Excel.Range) {
    return range.address.slice(range.address.lastIndexOf('!') + 1);
}

function absoluteNamedCell(formula: string): ExcelCellRef | undefined {
    const reference = formula.trim().replace(/^=/, '').trim();
    const end = reference.lastIndexOf('!');
    if (end < 1) return;
    const sheet = reference.slice(0, end);
    const [first, last, ...rest] = reference.slice(end + 1).toUpperCase().split(':');
    if (rest.length || !/^\$[A-Z]{1,3}\$[1-9]\d{0,6}$/.test(first) || (last !== undefined && last !== first)) return;
    const worksheet = /^'([^']|'')+'$/.test(sheet) ? sheet.slice(1, -1).replaceAll("''", "'") :
        /^[\p{L}\p{M}\p{N}_.]+$/u.test(sheet) ? sheet : '';
    if (worksheet && !/[\[\]:]/.test(worksheet)) return { worksheet, cell: first.replaceAll('$', '') };
}

function sameCellAddress(left: ExcelCellRef, right: ExcelCellRef) {
    return left.worksheet.toUpperCase() === right.worksheet.toUpperCase() && left.cell === right.cell;
}

function excelRange(book: Excel.Workbook, target: ExcelRangeSelection) {
    return 'table' in target
        ? book.tables.getItem(target.table).columns.getItem(target.column).getDataBodyRange()
        : book.worksheets.getItem(target.worksheet).getRange(target.range);
}

function sumSource(formula: unknown, worksheet: string): ExcelRangeSelection {
    const argument = (typeof formula === 'string' ? /^=SUM\s*\(([\s\S]+)\)$/i.exec(formula)?.[1] : undefined)?.trim();
    if (argument) {
        const named = /^([^\s[\]!(),]+)\[([^\[\]#@']+)\]$/.exec(argument) ??
            /^([^\s[\]!(),]+)\[\[#Data\],\[([^\[\]#@']+)\]\]$/i.exec(argument);
        if (named) return { table: named[1], column: named[2] };
        const qualifier = /^(?:'((?:[^']|'')+)'|([^\s'!:\[\],()+*/^]+))!/.exec(argument);
        const range = qualifier ? argument.slice(qualifier[0].length) : argument;
        const sheet = qualifier ? qualifier[1]?.replaceAll("''", "'") ?? qualifier[2] : worksheet;
        if (!/[\[\]]/.test(sheet) && a1Range.test(range)) return { worksheet: sheet, range };
    }
    throw new Error('Select a cell with SUM over one range or named table column.');
}

function sumDestinationChecks(range: Excel.Range) {
    range.load('savedAsArray');
    const tables = range.getTables(false);
    tables.load('items/name');
    const merges = range.getMergedAreasOrNullObject();
    const spill = range.getSpillParentOrNullObject();
    return () => {
        if (tables.items.length || !merges.isNullObject || !spill.isNullObject || range.savedAsArray) {
            throw new Error('Choose a single SUM destination outside tables, merged cells, and multi-cell formulas.');
        }
    };
}

interface NamedSumDestination { name: string; item: Excel.NamedItem }

function namedSumCell({ name, item }: NamedSumDestination) {
    if (item.isNullObject || item.scope !== 'Workbook') throw new Error(`Workbook name "${name}" is missing.`);
    const cell = absoluteNamedCell(item.formula);
    if (!cell) throw new Error(`Workbook name "${name}" must refer to one absolute cell in this workbook.`);
    return cell;
}

async function resolveSums(book: Excel.Workbook, specs: ExcelSum[], sync: () => Promise<void>) {
    const named = specs.map(({ destination }) => {
        if (!('name' in destination)) return undefined;
        const { name } = destination;
        const item = book.names.getItemOrNullObject(name);
        item.load(['scope', 'formula']);
        return { name, item };
    });
    const tables = new Map<string, { table: Excel.Table; props: ReturnType<typeof tableProperties> }>();
    for (const { row_source: row } of specs) {
        if (!row || tables.has(row.table)) continue;
        const table = book.tables.getItem(row.table);
        tables.set(row.table, { table, props: tableProperties(table) });
    }
    if (named.some(Boolean) || tables.size) await sync();
    const keys = new Map<string, ReturnType<typeof loadRowKeys>>();
    const rows = specs.map(({ row_source: row }) => {
        if (!row) return;
        const { table, props } = tables.get(row.table)!;
        const info = describe(table, props);
        const id = JSON.stringify([row.table, row.key_column]);
        let read = keys.get(id);
        if (!read) {
            read = loadRowKeys(table, info, row);
            keys.set(id, read);
        }
        return { row, table, info, id };
    });
    const calendar = rows.some((entry) => typeof entry?.row.key === 'number' && entry.row.date_system)
        ? dateProbe(book) : undefined;
    if (keys.size) await sync();
    const keyValues = new Map([...keys].map(([id, read]) => [id, read()]));
    return specs.map(({ source, destination }, i) => {
        const binding = rows[i];
        const row = binding && resolveRow(binding.table, binding.info, binding.row, keyValues.get(binding.id)!, calendar);
        const sources = row ? row.columns.map((column) => row.sheet.getRangeByIndexes(row.index, column, 1, 1)) : [excelRange(book, source!)];
        return resolveSum(book, sources,
            'name' in destination ? namedSumCell(named[i]!) : destination, named[i], row?.loadCheck);
    });
}

function resolveSum(book: Excel.Workbook, sources: Excel.Range[], destination: ExcelCellRef, named?: NamedSumDestination,
    loadRowCheck?: () => () => void) {
    const target = book.worksheets.getItem(destination.worksheet).getRange(destination.cell);
    for (const range of [...sources, target]) {
        range.load(selectionProperties);
        range.worksheet.load(['name', 'id']);
    }
    const check = sumDestinationChecks(target);
    const protection = target.worksheet.protection;
    const cellProtection = target.format.protection;
    protection.load('protected');
    cellProtection.load('locked');
    named?.item.load(['scope', 'formula']);
    const checkName = () => {
        if (named && !sameCellAddress(namedSumCell(named), destination)) {
            throw new Error(`Workbook name "${named.name}" changed during replay.`);
        }
    };
    const checkRow = loadRowCheck?.();
    return { sources, target, named, checkName, loadRowCheck, describe(): ExcelSumResult {
        checkName();
        checkRow?.();
        if (target.rowCount !== 1 || target.columnCount !== 1) throw new Error('SUM needs a single destination cell.');
        check();
        if (protection.protected && cellProtection.locked) throw new Error('The SUM destination is locked on a protected worksheet.');
        const source = sources[0];
        const references = sources.map((range) => range.worksheet.id === target.worksheet.id ? rangeAddress(range) : range.address);
        return {
            source: loadRowCheck ? { worksheet: source.worksheet.name } : { worksheet: source.worksheet.name, range: rangeAddress(source) },
            ...(loadRowCheck ? { source_cells: sources.map(rangeAddress) } : {}),
            destination: { worksheet: target.worksheet.name, cell: rangeAddress(target) },
            ...(named ? { destination_name: named.name } : {}),
            formula: `=SUM(${references.join(',')})`,
        };
    } };
}

type ResolvedSum = ReturnType<typeof resolveSum>;

function loadSumPreviewCell({ target }: ResolvedSum) {
    target.load(['values', 'valueTypes', 'formulas']);
    const formulas = target.getSpecialCellsOrNullObject('Formulas');
    return () => ({
        sheet: target.worksheet.id,
        value: target.values[0][0],
        type: target.valueTypes[0][0],
        formula: formulas.isNullObject ? null : target.formulas[0][0],
    });
}

function sameRange(left: Excel.Range, right: Excel.Range) {
    return left.address === right.address && left.worksheet.id === right.worksheet.id;
}

function describeSums(resolved: ResolvedSum[]) {
    const results = resolved.map((sum) => sum.describe());
    const destinations = new Set<string>();
    const sources = resolved.flatMap((sum) => sum.sources);
    for (const [index, { target }] of resolved.entries()) {
        const location = JSON.stringify([target.worksheet.id, target.rowIndex, target.columnIndex]);
        const dest = results[index].destination;
        if (destinations.has(location)) throw new Error(`The recipe writes more than one SUM to ${dest.worksheet}!${dest.cell}.`);
        destinations.add(location);
        for (const source of sources) {
            if (source.worksheet.id === target.worksheet.id &&
                target.rowIndex >= source.rowIndex && target.rowIndex < source.rowIndex + source.rowCount &&
                target.columnIndex >= source.columnIndex && target.columnIndex < source.columnIndex + source.columnCount) {
                throw new Error(`SUM destination ${dest.worksheet}!${dest.cell} is inside a SUM source range.`);
            }
        }
    }
    return results;
}

function sumReceipt(patch: Patch, results: ExcelSumResult[]) {
    if (patch.sum && results.length) return { sum: results[0] };
    return results.length ? { sums: results } : {};
}

function sumProbe(book: Excel.Workbook, sources: Excel.Range[]) {
    const total = book.functions.sum(...sources);
    total.load(['value', 'error']);
    return total;
}

function numericSum(total: Excel.FunctionResult<number>) {
    if (total.error || typeof total.value !== 'number' || !Number.isFinite(total.value)) {
        throw new Error('Excel could not calculate a numeric SUM from the source range.');
    }
    return total.value;
}

interface SumWrite extends Pick<ResolvedSum, 'target' | 'named' | 'checkName' | 'loadRowCheck'> { result: ExcelSumResult; value: number }

async function writeLiveSums(writes: SumWrite[], sync: () => Promise<void>) {
    for (const { target, result } of writes) target.formulas = [[result.formula]];
    const checks = writes.map(({ target, named, loadRowCheck }) => {
        target.calculate();
        target.load(['formulas', 'values']);
        named?.item.load(['scope', 'formula']);
        return loadRowCheck?.();
    });
    await sync();
    for (const [index, { target, result, value, checkName }] of writes.entries()) {
        checkName();
        checks[index]?.();
        if (target.formulas[0][0] !== result.formula || target.values[0][0] !== value) {
            throw new Error(`Excel readback differed for the SUM at ${target.address}.`);
        }
        result.value = value;
    }
}

type CellContents = { formula: string } | { value: Excel.CellValue };

function loadSingleCell(range: Excel.Range) {
    range.load(['formulas', 'valuesAsJson']);
    const formulas = range.getSpecialCellsOrNullObject('Formulas');
    return (): CellContents => formulas.isNullObject
        ? { value: range.valuesAsJson[0][0] }
        : { formula: range.formulas[0][0] };
}

function sameContents(left: CellContents, right: CellContents) {
    if ('formula' in left) return 'formula' in right && left.formula === right.formula;
    return 'value' in right && JSON.stringify(left.value) === JSON.stringify(right.value);
}

function sumUndo(writes: SumWrite[], originals: CellContents[]) {
    return originals.map((before, i) => {
        const { target, result } = writes[i];
        return { target, before, formula: result.formula, address: target.address, sheet: target.worksheet.id };
    });
}

function loadSumUndo(undo: ReturnType<typeof sumUndo>) {
    return undo.map((entry) => {
        const { target, address, sheet } = entry;
        target.load('address');
        target.worksheet.load('id');
        const read = loadSingleCell(target);
        return { ...entry, read: () => {
            if (target.address !== address || target.worksheet.id !== sheet) throw new Error(`The SUM target ${address} moved during replay.`);
            return read();
        } };
    });
}

function restoreSums(loaded: ReturnType<typeof loadSumUndo>) {
    const changed = loaded.filter(({ read, before, formula, address }) => {
        const current = read();
        if (sameContents(current, before)) return false;
        if (!sameContents(current, { formula })) throw new Error(`The SUM destination ${address} changed after replay began.`);
        return true;
    });
    for (const { target, before } of changed) {
        if ('formula' in before) target.formulas = [[before.formula]];
        else target.valuesAsJson = [[before.value]];
    }
}

function verifyRestoredSums(loaded: ReturnType<typeof loadSumUndo>) {
    for (const { read, before, address } of loaded) {
        if (!sameContents(read(), before)) throw new Error(`Excel could not verify the restored SUM destination ${address}.`);
    }
}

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

function updatedValues({ range, formulas, want }: Update) {
    if (!formulas.isNullObject || range.values?.length !== want.length) {
        throw new Error('Readback differed from the requested table cells.');
    }
    return range.values.map(([value], row) => cellValue(value, range.valueTypes[row][0], row + 1, 'readback'));
}

async function readTablePreview(table: Excel.Table, cells: PlannedCell[], patch: Patch, sync: () => Promise<void>) {
    const sheet = table.worksheet;
    const edits: ExcelCellEdit[] = [];
    const hashes: string[] = [];
    const encoder = new TextEncoder();
    let bytes = 0;
    for (let start = 0; start < cells.length; start += previewCellsPerRead) {
        // Limit each Office read even when the target cells contain long text.
        const batch = cells.slice(start, start + previewCellsPerRead).map((cell) => {
            const range = sheet.getRangeByIndexes(cell.rowIndex, cell.columnIndex, 1, 1);
            range.load(['address', 'values', 'valueTypes']);
            return { cell, range };
        });
        await sync();
        const resolved = batch.map(({ cell: { rowIndex, column, key, after }, range }) => {
            const type = range.valueTypes[0][0];
            if (type === 'RichValue') throw new Error(`Preview requires a plain value at ${range.address}.`);
            const before = cellValue(range.values[0][0], type, rowIndex + 1, column);
            return { cell: rangeAddress(range), column, key, before, after };
        });
        // The preview check covers complete values even when the display omits some edits.
        if (patch.preview_recipe) hashes.push(await hashPreview(resolved));
        if (!patch.preview || bytes > editPreviewBytes) continue;
        for (const edit of resolved) {
            // Count the escapes used when the companion encodes its JSON reply.
            const encoded = JSON.stringify(edit).replace(/[<>&\u2028\u2029]/g, (char) => `\\u${char.charCodeAt(0).toString(16).padStart(4, '0')}`);
            bytes += encoder.encode(encoded).length + 1;
            if (bytes > editPreviewBytes) break;
            edits.push(edit);
        }
        if (bytes > editPreviewBytes && !patch.preview_recipe) break;
    }
    const omitted = cells.length - edits.length;
    const preview: ExcelEditPreview | undefined = patch.preview
        ? { table: table.name, worksheet: sheet.name, edits, ...(omitted ? { omitted } : {}) } : undefined;
    return { preview, hashes };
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

function rowColumn(info: TableInfo, column: string, table: string) {
    const index = info.headers.indexOf(column);
    if (index < 0) throw new Error(`Missing source header "${column}" in table "${table}".`);
    return info.firstColumn + index;
}

function readRowKey(value: unknown, type: string, row: number, column: string) {
    if (type === 'RichValue') throw new Error('A row key must be a plain Excel value.');
    return cellValue(value, type, row, column);
}

function loadRowKeys(table: Excel.Table, info: TableInfo, binding: RowBinding) {
    if (!info.rows) throw new Error(`The source table "${binding.table}" has no data rows.`);
    if (info.rows > keyScanLimit) throw new Error('The live source table exceeds the key scan budget.');
    const column = rowColumn(info, binding.key_column, binding.table);
    const range = table.worksheet.getRangeByIndexes(info.firstRow, column, info.rows, 1);
    range.load(['values', 'valueTypes']);
    const formulas = range.getSpecialCellsOrNullObject('Formulas');
    return () => {
        if (!formulas.isNullObject) throw new Error('A row key column must contain plain values.');
        return range.values.map(([value], row) => readRowKey(value, range.valueTypes[row][0], row + 1, binding.key_column));
    };
}

function matchingRow(values: Cell[], key: Exclude<Cell, null>, table: string) {
    const index = values.indexOf(key);
    if (index < 0) throw new Error(`The source table "${table}" is missing the recorded row key.`);
    if (values.lastIndexOf(key) !== index) throw new Error(`The source table "${table}" has a duplicate row key.`);
    return index;
}

function resolveRow(table: Excel.Table, info: TableInfo, source: ExcelRowSource, values: Cell[], calendar?: Excel.FunctionResult<number>) {
    const offset = matchingRow(values, source.key, source.table);
    const row = info.firstRow + offset;
    const numeric = typeof source.key === 'number';
    if (numeric && source.date_system && calendar && dateSystem(calendar.value) !== source.date_system) {
        throw new Error(`The numeric row key requires the source date system ${source.date_system}.`);
    }
    const columns = source.columns.map((header) => rowColumn(info, header, source.table));
    const keyCell = table.worksheet.getRangeByIndexes(row, rowColumn(info, source.key_column, source.table), 1, 1);
    const checkFormat = numeric && !source.date_system;
    return { sheet: table.worksheet, index: row, columns, loadCheck() {
        const props = tableProperties(table);
        keyCell.load(checkFormat ? ['values', 'valueTypes', 'numberFormat'] : ['values', 'valueTypes']);
        const formulas = keyCell.getSpecialCellsOrNullObject('Formulas');
        return () => {
            stableTable(info, describe(table, props));
            if (!formulas.isNullObject || readRowKey(keyCell.values[0][0], keyCell.valueTypes[0][0], offset + 1, source.key_column) !== source.key) {
                throw new Error(`The row in table "${source.table}" moved or changed during replay.`);
            }
            if (checkFormat) checkLegacyDate(source.key, keyCell.numberFormat[0][0]);
        };
    } };
}

function rowSpans(sheet: Excel.Worksheet, row: number, columns: number[]) {
    const spans: { first: number; last: number }[] = [];
    for (const column of [...columns].sort((a, b) => a - b)) {
        const span = spans.at(-1);
        if (span && column === span.last + 1) span.last = column;
        else spans.push({ first: column, last: column });
    }
    return spans.map(({ first, last }) => sheet.getRangeByIndexes(row, first, 1, last - first + 1));
}

async function planSelection(book: Excel.Workbook, target: ExcelSelection, sync: () => Promise<void>) {
    let ranges: Excel.Range[];
    let loadRowCheck: (() => () => void) | undefined;
    if ('row' in target) {
        if (!Office.context.requirements.isSetSupported('ExcelApi', '1.16')) {
            throw new Error('Selecting a keyed row requires ExcelApi 1.16.');
        }
        const { row, table: name } = target;
        const key = 'value' in row ? row.value : 'number' in row ? row.number : row.boolean;
        const source = { table: name, key, key_column: row.key_column, columns: row.columns ?? [], date_system: row.date_system };
        const table = book.tables.getItem(name);
        const props = tableProperties(table);
        await sync();
        const info = describe(table, props);
        const keys = loadRowKeys(table, info, source);
        const calendar = typeof key === 'number' && row.date_system ? dateProbe(book) : undefined;
        await sync();
        const resolved = resolveRow(table, info, source, keys(), calendar);
        ranges = resolved.columns.length ? rowSpans(resolved.sheet, resolved.index, resolved.columns) :
            [resolved.sheet.getRangeByIndexes(resolved.index, info.firstColumn, 1, info.headers.length)];
        loadRowCheck = resolved.loadCheck;
    } else {
        ranges = [excelRange(book, target)];
    }
    const sheet = ranges[0].worksheet;
    ranges.forEach((range) => range.load(selectionProperties));
    sheet.load(['visibility', 'id']);
    const checkRow = loadRowCheck?.();
    await sync();
    checkRow?.();
    if (sheet.visibility !== 'Visible') throw new Error('The selection needs a visible worksheet.');
    return { ranges, sheet, loadRowCheck, address: ranges.map((range) => range.address).join(',') };
}

async function recordRowSource(context: Excel.RequestContext, range: Excel.Range, binding: RowBinding): Promise<ExcelRowSource | undefined> {
    const book = context.workbook;
    const table = book.tables.getItem(binding.table);
    const props = tableProperties(table);
    table.worksheet.load('id');
    range.worksheet.load('id');
    range.load(selectionProperties);
    await context.sync();
    const info = describe(table, props);
    const first = range.columnIndex - info.firstColumn;
    const end = first + range.columnCount;
    const row = range.rowIndex - info.firstRow;
    if (table.worksheet.id !== range.worksheet.id || range.rowCount !== 1 || row < 0 || row >= info.rows ||
        first < 0 || end > info.headers.length) return;
    if (!Office.context.requirements.isSetSupported('ExcelApi', '1.16')) throw new Error('Recording a keyed SUM row requires ExcelApi 1.16.');
    if (range.columnCount > maxSumArguments) throw new Error(`A keyed SUM can include up to ${maxSumArguments} columns.`);
    const read = loadRowKeys(table, info, binding);
    const calendar = dateProbe(book);
    await context.sync();
    const values = read();
    const key = values[row];
    if (key == null || key === '') throw new Error(`Choose a SUM source row with a nonblank ${binding.key_column} key.`);
    matchingRow(values, key, binding.table);
    return { ...binding, key, columns: info.headers.slice(first, end),
        ...(typeof key === 'number' ? { date_system: dateSystem(calendar.value) } : {}) };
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

    async recordSelection(): Promise<ExcelRangeSelection> {
        return Excel.run((context) => this.describeSelection(context, context.workbook.getSelectedRange()));
    }

    async totalSources(): Promise<ExcelTotalSources> {
        return Excel.run(async (context) => {
            const tables = context.workbook.tables;
            tables.load({ name: true, columns: { name: true } });
            const areas = Office.context.requirements.isSetSupported('ExcelApi', '1.9')
                ? context.workbook.getSelectedRanges().areas : undefined;
            areas?.load('items/columnCount');
            await context.sync();
            const sources: ExcelTotalSources = {
                tables: tables.items.map(({ name, columns }) => ({ name, columns: columns.items.map((column) => column.name) })),
            };
            if (areas?.items.length === 1 && areas.items[0].columnCount === 1) {
                const selection = await this.describeSelection(context, areas.items[0], true);
                if ('table' in selection) sources.selected = selection;
            }
            return sources;
        });
    }

    private async selectedCell(context: Excel.RequestContext, noun = 'cell'): Promise<Excel.Range> {
        const areas = context.workbook.getSelectedRanges().areas;
        areas.load({ address: true, rowCount: true, columnCount: true, worksheet: { name: true } });
        await context.sync();
        const [range] = areas.items;
        if (areas.items.length !== 1 || range.rowCount !== 1 || range.columnCount !== 1) {
            throw new Error(`Select one ${noun} in Excel.`);
        }
        return range;
    }

    async pickTotalCell(): Promise<ExcelCellRef> {
        return Excel.run(async (context) => {
            const range = await this.selectedCell(context, 'result cell');
            if (supportsRecipeSum()) {
                const check = sumDestinationChecks(range);
                await context.sync();
                check();
            }
            return { worksheet: range.worksheet.name, cell: rangeAddress(range).replaceAll('$', '') };
        });
    }

    async pickTemplateCell(): Promise<{ target: string; text: string }> {
        return Excel.run(async (context) => {
            const range = await this.selectedCell(context);
            range.load('values');
            await context.sync();
            const value = range.values[0]?.[0];
            return { target: `${range.worksheet.name}!${rangeAddress(range)}`, text: typeof value === 'string' ? value : '' };
        });
    }

    private async describeSelection(context: Excel.RequestContext, range: Excel.Range, insideColumn = false): Promise<ExcelRangeSelection> {
        range.load(selectionProperties);
        range.worksheet.load('name');
        await context.sync();
        const literal = { worksheet: range.worksheet.name, range: rangeAddress(range) };
        if (range.columnCount !== 1 || range.rowCount === 1_048_576 ||
            !Office.context.requirements.isSetSupported('ExcelApi', '1.9')) return literal;

        const tables = range.getTables(false);
        tables.load('items/name');
        await context.sync();
        if (tables.items.length !== 1) return literal;

        const table = tables.items[0];
        table.load('showHeaders');
        const bounds = table.getRange();
        bounds.load(['rowIndex', 'rowCount', 'columnIndex']);
        const rows = table.rows.getCount();
        table.columns.load('items/name');
        await context.sync();
        const column = table.columns.items[range.columnIndex - bounds.columnIndex];
        const matches = insideColumn
            ? range.rowIndex >= bounds.rowIndex && range.rowIndex + range.rowCount <= bounds.rowIndex + bounds.rowCount
            : table.showHeaders && range.rowIndex === bounds.rowIndex + 1 && range.rowCount === rows.value;
        if (column && matches) return { table: table.name, column: column.name };
        return literal;
    }

    async recordSum(binding?: RowBinding): Promise<ExcelSum> {
        if (!supportsRecipeSum()) throw new Error('Recording SUM requires ExcelApi 1.13.');
        const revision = this.revision;
        return Excel.run(async (context) => {
            const book = context.workbook;
            const selected = book.getSelectedRange();
            selected.load(selectionProperties);
            selected.worksheet.load('name');
            await context.sync();
            if (selected.rowCount !== 1 || selected.columnCount !== 1) throw new Error('Select the single cell that contains the SUM formula.');
            selected.load('formulas');
            const check = sumDestinationChecks(selected);
            const names = book.names;
            names.load(['items/name', 'items/scope', 'items/visible', 'items/formula']);
            await context.sync();
            check();
            const literal = { worksheet: selected.worksheet.name, cell: rangeAddress(selected) };
            const matches = names.items.filter(({ name, scope, visible, formula }) => {
                if (scope !== 'Workbook' || !visible || name.toLowerCase().startsWith('_xlnm.')) return false;
                const reference = absoluteNamedCell(formula);
                return reference !== undefined && sameCellAddress(reference, literal);
            });
            const destination = matches.length === 1 ? { name: matches[0].name } : literal;
            const source = sumSource(selected.formulas[0][0], literal.worksheet);
            const range = excelRange(book, source);
            const row = binding && 'range' in source ? await recordRowSource(context, range, binding) : undefined;
            const result: ExcelSum = row ? { row_source: row, destination } : {
                source: 'table' in source ? source : await this.describeSelection(context, range), destination,
            };
            this.requireRevision(revision);
            return result;
        });
    }

    private async patchSums(patch: Patch, specs: ExcelSum[], expectedRevision: number, checkWorkbook?: () => Promise<void>) {
        let attempted = false;
        let restored = false;
        let syncs = 0;
        let results: ExcelSumResult[];
        let previewID: string | undefined;
        try {
            results = await Excel.run(async (context) => {
                const readback = async () => { syncs++; await context.sync(); await checkWorkbook?.(); };
                const book = context.workbook;
                const resolved = await resolveSums(book, specs, readback);
                const previewCells = patch.preview_recipe ? resolved.map(loadSumPreviewCell) : [];
                const originals = !patch.preview && (patch.sums?.length || resolved.some(({ named, loadRowCheck }) => named || loadRowCheck))
                    ? resolved.map(({ target }) => loadSingleCell(target)) : [];
                book.load('readOnly');
                const totals = resolved.map(({ sources }) => sumProbe(book, sources));
                await readback();
                if (book.readOnly) throw new Error('The workbook is read-only.');
                const results = describeSums(resolved);
                const writes = resolved.map((sum, i) => ({ ...sum, result: results[i], value: numericSum(totals[i]) }));
                if (patch.preview_recipe) {
                    previewID = await checkRecipePreview(patch, { sums: results, targets: previewCells.map((read) => read()),
                        totals: writes.map(({ value }) => value) });
                    await checkWorkbook?.();
                }
                this.requireRevision(expectedRevision);
                if (patch.preview) return results;
                const undo = sumUndo(writes, originals.map((read) => read()));
                try {
                    attempted = true;
                    await writeLiveSums(writes, readback);
                } catch (error) {
                    if (undo.length === 0) throw error;
                    try {
                        await checkWorkbook?.();
                        const loaded = loadSumUndo(undo);
                        await readback();
                        restoreSums(loaded);
                        await readback();
                        const verify = loadSumUndo(undo);
                        await readback();
                        verifyRestoredSums(verify);
                        restored = true;
                    } catch (failure) {
                        throw new UnverifiedWrite(`SUM replay failed and Excel could not verify rollback. ${String(failure)}`);
                    }
                    throw new Error(`${error instanceof Error ? error.message : String(error)} Excel restored the original cells.`);
                }
                return results;
            });
        } catch (error) {
            if (attempted && !restored && !(error instanceof UnverifiedWrite)) {
                throw new UnverifiedWrite(error instanceof Error ? error.message : String(error));
            }
            throw error;
        } finally {
            if (attempted) await this.changed();
        }
        return { revision: this.revision, rows: 1, cells: results.length, office_syncs: syncs, ...sumReceipt(patch, results),
            ...(previewID ? { preview_id: previewID } : {}) };
    }

    async patch(patch: Patch, expectedRevision: number, checkWorkbook?: () => Promise<void>): Promise<PatchResult> {
        this.requireRevision(expectedRevision);
        if ((patch.preview_recipe && !supportsRecipePreview()) || (patch.preview_id && !patch.preview_recipe)) {
            throw new Error('Reopen the workbook with the updated OfficeRoutines pane and preview the targets again.');
        }
        const hasEdits = !!patch.rows?.length;
        if (patch.sum && patch.sums?.length) throw new Error('Use either sum or sums in the recipe.');
        const requestedSums = patch.sum ? [patch.sum] : patch.sums ?? [];
        if (requestedSums.length) {
            if (patch.selection) throw new Error('Remove the final Excel selection to include SUM formulas.');
            if (!supportsRecipeSum()) throw new Error('Replaying SUM requires ExcelApi 1.13.');
        }
        if ((hasEdits || patch.sums?.length || requestedSums.some(({ destination, row_source }) => 'name' in destination || row_source)) &&
            !Office.context.requirements.isSetSupported('ExcelApi', '1.16')) {
            throw new Error('Typed table updates, named or keyed SUMs, and multiple SUMs require ExcelApi 1.16.');
        }
        if (!hasEdits && requestedSums.length) return this.patchSums(patch, requestedSums, expectedRevision, checkWorkbook);
        if (!hasEdits && !patch.selection) throw new Error('Invalid live table patch.');
        let attempted = false;
        let restored = false;
        let syncs = 0;
        let cells = 0;
        let selection: string | undefined;
        let sums: ExcelSumResult[] = [];
        let editPreview: ExcelEditPreview | undefined;
        let previewID: string | undefined;
        const readPreview = patch.preview || !!patch.preview_recipe;
        try {
            await Excel.run(async (context) => {
                const sync = async () => { syncs++; await context.sync(); this.requireRevision(expectedRevision); };
                const readback = async () => { syncs++; await context.sync(); await checkWorkbook?.(); };
                const book = context.workbook;
                const plannedSelection = patch.selection && await planSelection(book, patch.selection, sync);
                selection = plannedSelection?.address;
                const multipleAreas = (plannedSelection?.ranges.length ?? 0) > 1;
                if (multipleAreas && !patch.preview && !Office.context.requirements.isSetSupported('ExcelApi', '1.18')) {
                    throw new Error('Selecting nonadjacent cells requires ExcelApi 1.18.');
                }
                const verifySelection = async () => {
                    if (!plannedSelection) return;
                    const areas = multipleAreas ? book.getSelectedRanges().areas : undefined;
                    const range = areas ? undefined : book.getSelectedRange();
                    areas?.load([...selectionProperties.map((property) => `items/${property}`), 'items/worksheet/id']);
                    range?.load(selectionProperties);
                    range?.worksheet.load('id');
                    syncs++;
                    await context.sync();
                    await checkWorkbook?.();
                    const selected = areas?.items ?? [range!];
                    const geometry = (ranges: Excel.Range[]) => JSON.stringify(ranges.map((range) =>
                        JSON.stringify([range.worksheet.id, range.rowIndex, range.columnIndex, range.rowCount, range.columnCount])).sort());
                    if (geometry(selected) !== geometry(plannedSelection.ranges)) {
                        throw new Error('Excel selected a different range than requested.');
                    }
                    selection = selected.map((range) => range.address).join(',');
                };
                const selectAndVerify = async () => {
                    if (!plannedSelection || patch.preview) return;
                    const { ranges, sheet, loadRowCheck } = plannedSelection;
                    const checkRow = loadRowCheck?.();
                    if (checkRow) {
                        await sync();
                        checkRow();
                    }
                    attempted = true;
                    sheet.activate();
                    if (multipleAreas) sheet.getRanges(ranges.map(rangeAddress).join(',')).select();
                    else ranges[0].select();
                    syncs++;
                    await context.sync();
                    await verifySelection();
                };
                if (!hasEdits) {
                    if (patch.preview_recipe) previewID = await checkRecipePreview(patch, { selection, sheet: plannedSelection?.sheet.id });
                    await checkWorkbook?.();
                    this.requireRevision(expectedRevision);
                    await selectAndVerify();
                    return;
                }
                book.load('readOnly');
                const table = book.tables.getItem(patch.table);
                if (readPreview) table.load('name');
                const plannedSums = await resolveSums(book, requestedSums, sync);
                const previewSums = patch.preview_recipe ? plannedSums.map(loadSumPreviewCell) : [];
                const props = tableProperties(table);
                const readOriginalSums = patch.preview ? [] : plannedSums.map(({ target }) => loadSingleCell(target));
                await sync();
                const before = describe(table, props);
                if (book.readOnly) throw new Error('The workbook is read-only.');
                sums = describeSums(plannedSums);
                if (!before.rows) throw new Error('The live table has no rows to match.');
                const width = patch.headers.length;
                if (!patch.keys.length || patch.keys.length >= width ||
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
                if (before.rows * keys.length > keyScanLimit) throw new Error('The live table exceeds the key scan budget.');
                const sheet = table.worksheet;
                if (readPreview) sheet.load(['name', 'id']);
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
                const previewRows = new Map<number, PlannedCell[]>();
                for (let column = 0; column < width; column++) {
                    if (keys.includes(column)) continue;
                    const selected = patch.mask ? order.filter((row) => patch.mask![updates.get(row)!.input][column]) : order;
                    for (let start = 0, end: number; start < selected.length; start = end) {
                        end = start + 1;
                        while (end < selected.length && selected[end] === selected[end - 1] + 1) end++;
                        const rows = selected.slice(start, end);
                        const values = rows.map((index) => [updates.get(index)!.row[column]]);
                        const range = sheet.getRangeByIndexes(before.firstRow + selected[start], before.firstColumn + positions[column], values.length, 1);
                        const formulas = range.getSpecialCellsOrNullObject('Formulas');
                        changes.push({ range, formulas, want: values, typed: values.map((row) => row.map(excelValue)) });
                        cells += values.length;
                        if (readPreview) {
                            for (const index of rows) {
                                const { row } = updates.get(index)!;
                                const key = Object.fromEntries(keys.map((position) => [patch.headers[position], row[position]]));
                                const rowEdits = previewRows.get(index) ?? [];
                                rowEdits.push({ rowIndex: before.firstRow + index, columnIndex: before.firstColumn + positions[column],
                                    column: patch.headers[column], key, after: row[column] });
                                previewRows.set(index, rowEdits);
                            }
                        }
                    }
                }
                const current = tableProperties(table);
                for (const range of keyRanges) range.load(legacyNumbers ? ['values', 'valueTypes', 'numberFormat'] : ['values', 'valueTypes']);
                if (legacyNumbers) for (const { range } of changes) range.load('numberFormat');
                if (readOriginalSums.length) for (const { range } of changes) range.load(['values', 'valueTypes', 'valuesAsJson']);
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
                if (readPreview) {
                    const { preview, hashes } = await readTablePreview(table, order.flatMap((row) => previewRows.get(row) ?? []), patch, sync);
                    editPreview = preview;
                    if (patch.preview_recipe) {
                        previewID = await checkRecipePreview(patch, { table: before.id, sheet: sheet.id,
                            selection, selectionSheet: plannedSelection?.sheet.id, sums, targets: previewSums.map((read) => read()), edits: hashes });
                    }
                    await checkWorkbook?.();
                    this.requireRevision(expectedRevision);
                    if (patch.preview) return;
                }
                if (plannedSelection) {
                    await selectAndVerify();
                    this.requireRevision(expectedRevision);
                }
                const beforeSums = readOriginalSums.map((read) => read());
                const beforeEdits = beforeSums.length ? changes.map((change) => ({
                    values: updatedValues(change), typed: change.range.valuesAsJson,
                })) : undefined;
                const loadTableReadback = () => {
                    const verified = tableProperties(table);
                    const verifiedDate = targetDate ? dateProbe(book) : undefined;
                    for (const range of keyRanges) range.load(['values', 'valueTypes']);
                    for (const change of changes) {
                        change.range.load(['values', 'valueTypes']);
                        change.formulas = change.range.getSpecialCellsOrNullObject('Formulas');
                    }
                    return () => {
                        stableTable(before, describe(table, verified));
                        checkDate(verifiedDate);
                        for (const [index, entry] of updates) {
                            if (targetKey(index) !== entry.key) throw new Error('Readback found a different live target key.');
                        }
                    };
                };
                const checkTableValues = (expected: Cell[][]) => {
                    for (const [index, change] of changes.entries()) {
                        if (updatedValues(change).some((value, row) => (value ?? '') !== (expected[index][row] ?? ''))) {
                            throw new Error('Readback differed from the requested table cells.');
                        }
                    }
                };
                let writtenSums: ReturnType<typeof sumUndo> = [];
                try {
                    attempted = true;
                    for (const change of changes) change.range.valuesAsJson = change.typed;
                    syncs++;
                    await context.sync();
                    const updatedSums = await resolveSums(book, requestedSums, readback);
                    const verifyTable = loadTableReadback();
                    const readSumTargets = updatedSums.map(({ target }) => loadSingleCell(target));
                    const totals = updatedSums.map(({ sources }) => {
                        for (const source of sources) source.calculate();
                        return sumProbe(book, sources);
                    });
                    await readback();
                    verifyTable();
                    checkTableValues(changes.map(({ want }) => want.map(([value]) => value)));
                    if (updatedSums.length) {
                        const results = describeSums(updatedSums);
                        const writes = updatedSums.map((updated, i) => {
                            const { sources, target } = updated;
                            if (sources.some((source, j) => !sameRange(source, plannedSums[i].sources[j])) || !sameRange(target, plannedSums[i].target) ||
                                results[i].formula !== sums[i].formula || !sameContents(readSumTargets[i](), beforeSums[i])) {
                                throw new Error(`The source or destination for SUM at ${target.address} changed during the table edits.`);
                            }
                            return { ...updated, result: sums[i], value: numericSum(totals[i]) };
                        });
                        writtenSums = sumUndo(writes, beforeSums);
                        await writeLiveSums(writes, readback);
                    }
                    if (plannedSelection) await verifySelection();
                } catch (error) {
                    if (!beforeEdits) throw error;
                    // Restore only while the same keyed cells still hold the old or intended contents.
                    try {
                        await checkWorkbook?.();
                        const verifyTable = loadTableReadback();
                        const sumsToRestore = loadSumUndo(writtenSums);
                        await readback();
                        verifyTable();
                        for (const [index, change] of changes.entries()) {
                            if (updatedValues(change).some((value, row) => value !== beforeEdits[index].values[row] &&
                                (value ?? '') !== (change.want[row][0] ?? ''))) {
                                throw new Error('A table cell changed after replay began.');
                            }
                        }
                        restoreSums(sumsToRestore);
                        for (const [index, change] of changes.entries()) change.range.valuesAsJson = beforeEdits[index].typed;
                        await readback();
                        const verifyRestored = loadTableReadback();
                        const readRestoredSums = loadSumUndo(writtenSums);
                        await readback();
                        verifyRestored();
                        checkTableValues(beforeEdits.map(({ values }) => values));
                        verifyRestoredSums(readRestoredSums);
                        restored = true;
                    } catch (failure) {
                        throw new UnverifiedWrite(`SUM recipe failed and Excel could not verify rollback. ${String(failure)}`);
                    }
                    throw new Error(`${error instanceof Error ? error.message : String(error)} Excel restored the original cells.`);
                }
            });
        } catch (error) {
            if (attempted && !restored && !(error instanceof UnverifiedWrite)) {
                throw new UnverifiedWrite(error instanceof Error ? error.message : String(error));
            }
            throw error;
        } finally {
            if (attempted && hasEdits) await this.changed();
        }
        return { revision: this.revision, rows: patch.rows?.length ?? 0, cells: cells + sums.length, office_syncs: syncs,
            ...(selection ? { selection } : {}), ...sumReceipt(patch, sums), ...(editPreview ? { edit_preview: editPreview } : {}),
            ...(previewID ? { preview_id: previewID } : {}) };
    }
}
