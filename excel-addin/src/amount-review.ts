export interface AmountSource {
    path?: string;
    sheet: string;
    column: string;
    first_row: number;
    last_row?: number;
}

export interface AmountJob {
    version: 1;
    kind: 'compare_amounts';
    scale: number;
    left: AmountSource;
    right: AmountSource;
}

export interface AmountCell { row: number; value: string }
export type AmountInputs = [AmountCell[], AmountCell[]];
export interface AmountGroup { amount: string; left: number; right: number }
export interface AmountReview {
    digest: string;
    differences: number;
    groups: AmountGroup[];
    left_rows: number[];
    right_rows: number[];
}

const rowLimit = 10_000;
const sheetRows = 1_048_576;
const marker = 'N("OfficeRoutines amount review v1")=0';
const legacyMarker = 'N("OfficeRelay amount review v1")=0';

function columnName(zeroBased: number) {
    let result = '';
    for (let value = zeroBased + 1; value > 0; value = Math.floor((value - 1) / 26)) {
        result = String.fromCharCode(65 + (value - 1) % 26) + result;
    }
    return result;
}

export async function amountSelection(): Promise<AmountSource> {
    return Excel.run(async (context) => {
        const range = context.workbook.getSelectedRange();
        range.load(['rowIndex', 'columnIndex', 'rowCount', 'columnCount']);
        range.worksheet.load('name');
        await context.sync();
        if (range.columnCount !== 1) throw new Error('Select a single column of amounts in Excel.');
        const wholeColumn = range.rowCount === sheetRows;
        return {
            sheet: range.worksheet.name,
            column: columnName(range.columnIndex),
            first_row: wholeColumn ? 2 : range.rowIndex + 1,
            last_row: wholeColumn || range.rowCount === 1 ? undefined : range.rowIndex + range.rowCount,
        };
    });
}

async function readAmounts(context: Excel.RequestContext, job: AmountJob): Promise<AmountInputs> {
    const selections = [job.left, job.right].map((source) => {
        if (source.path) return undefined;
        const sheet = context.workbook.worksheets.getItem(source.sheet);
        const range = sheet.getRange(`${source.column}${source.first_row}:${source.column}${source.last_row || sheetRows}`);
        return range.getUsedRangeOrNullObject(true).load(['rowCount', 'rowIndex']);
    });
    await context.sync();
    for (const range of selections) {
        if (range?.isNullObject === false) {
            if (range.rowCount > rowLimit) throw new Error(`Choose up to ${rowLimit.toLocaleString()} amount cells per live column.`);
            range.load('values');
        }
    }
    await context.sync();
    const read = (range: Excel.Range | undefined): AmountCell[] => {
        if (!range || range.isNullObject) return [];
        const cells: AmountCell[] = [];
        for (const [i, [value]] of range.values.entries()) {
            if (value === '' || value === null || value === undefined) continue;
            cells.push({ row: range.rowIndex + i + 1, value: String(value) });
        }
        return cells;
    };
    return [read(selections[0]), read(selections[1])];
}

export async function liveAmounts(job: AmountJob): Promise<AmountInputs> {
    if (job.left.path && job.right.path) return [[], []];
    return Excel.run((context) => readAmounts(context, job));
}

export function reviewLocations(job: AmountJob, review: AmountReview) {
    const cells = new Map<string, { sheet: string; column: string; row: number }>();
    for (const [side, rows] of [[job.left, review.left_rows], [job.right, review.right_rows]] as const) {
        if (side.path) continue;
        for (const row of rows) {
            const cell = { sheet: side.sheet, column: side.column, row };
            cells.set(JSON.stringify(cell), cell);
        }
    }
    return [...cells.values()];
}

function groupAddresses(cells: ReturnType<typeof reviewLocations>) {
    const bySheet = new Map<string, Map<string, number[]>>();
    for (const { sheet, column, row } of cells) {
        if (!bySheet.has(sheet)) bySheet.set(sheet, new Map());
        const columns = bySheet.get(sheet)!;
        if (!columns.has(column)) columns.set(column, []);
        columns.get(column)!.push(row);
    }
    return [...bySheet.entries()].map(([name, columns]) => {
        const addresses: string[] = [];
        for (const [column, rows] of columns) {
            rows.sort((a, b) => a - b);
            for (let i = 0; i < rows.length;) {
                const first = rows[i++];
                let last = first;
                while (rows[i] === last + 1) last = rows[i++];
                addresses.push(first === last ? column + first : `${column}${first}:${column}${last}`);
            }
        }
        return { name, addresses };
    });
}

async function reviewRules(context: Excel.RequestContext) {
    const sheets = context.workbook.worksheets.load('items/name');
    await context.sync();
    const collections = sheets.items.map((sheet) => ({
        sheet, formats: sheet.getRange().conditionalFormats.load('items/type'),
    }));
    await context.sync();
    const custom = collections.flatMap(({ sheet, formats }) =>
        formats.items.filter((rule) => rule.type === 'Custom').map((rule) => ({ sheet, rule })));
    for (const { rule } of custom) rule.custom.rule.load('formula');
    await context.sync();
    return custom.filter(({ rule }) => {
        const formula = rule.custom.rule.formula.trim().replace(/^=/, '');
        return formula === marker || formula === legacyMarker;
    });
}

export async function updateReviewMarks(
    change: { job: AmountJob; inputs: AmountInputs; review: AmountReview } | undefined,
    assertCurrent: () => Promise<void>,
) {
    return Excel.run(async (context) => {
        const old = await reviewRules(context);
        if (change && JSON.stringify(await readAmounts(context, change.job)) !== JSON.stringify(change.inputs)) {
            throw new Error('The live amounts changed. Preview the comparison again.');
        }
        await assertCurrent();
        for (const { rule } of old) rule.delete();
        const locations = change ? reviewLocations(change.job, change.review) : [];
        for (const { name, addresses } of groupAddresses(locations)) {
            const sheet = context.workbook.worksheets.getItem(name);
            // Each call applies one rule to sparse ranges. Bound the address
            // string sent to the host even for a large, alternating column.
            for (let i = 0; i < addresses.length; i += 400) {
                const target = sheet.getRanges(addresses.slice(i, i + 400).join(','));
                const rule = target.conditionalFormats.add(Excel.ConditionalFormatType.custom);
                rule.custom.rule.formula = '=' + marker;
                rule.custom.format.fill.color = '#FFD789';
                rule.stopIfTrue = false;
                rule.priority = 0;
            }
        }
        try {
            await context.sync();
            const current = await reviewRules(context);
            const expected = new Map<string, number>();
            for (const cell of locations) expected.set(cell.sheet, (expected.get(cell.sheet) ?? 0) + 1);
            const written = current.map(({ sheet, rule }) => ({ sheet, areas: rule.getRanges().load('cellCount') }));
            await context.sync();
            for (const { sheet, areas } of written) {
                expected.set(sheet.name, (expected.get(sheet.name) ?? 0) - areas.cellCount);
            }
            if ([...expected.values()].some((count) => count !== 0)) throw new Error('Excel read back different review ranges.');
        } catch (error) {
            throw new Error('Check the workbook before retrying. Excel could not verify the review marks.', { cause: error });
        }
        return locations.length;
    });
}

export async function goToReviewCell(cell: { sheet: string; column: string; row: number }) {
    return Excel.run(async (context) => {
        const sheet = context.workbook.worksheets.getItem(cell.sheet);
        sheet.activate();
        sheet.getRange(cell.column + cell.row).select();
        await context.sync();
    });
}
