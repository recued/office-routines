import { slideTargets, wordTargets, type OfficeApp, type TextTarget } from './document-text.js';

// Live document commands: the command set ofrt runs on saved files through
// OfficeCLI, applied to the open document through Office.js. The companion
// owns the transaction: this module applies commands in order, reports how to
// undo each one it applied, applies undo steps the companion sends back, and
// removes what it kept for undoing once the companion commits.
//
// Every value and text a command writes is read back before the command counts
// as applied. An undo step restores only what still holds the transaction's own
// change: an edit someone made in the meantime is left in place and the step
// fails, so the companion reports the outcome as needing a check instead of
// overwriting that edit.

export interface OfficeProp { name: string; value?: string; number?: number; boolean?: boolean }
export interface OfficeCommand {
    command: string; path?: string; parent?: string; type?: string; selector?: string; from?: string;
    to?: string; path2?: string; index?: number; after?: string; before?: string; mode?: string;
    depth?: number; props?: OfficeProp[];
}
export interface CommandResult { index: number; success: boolean; output?: unknown; error?: string }
export interface OfficeReport {
    results: CommandResult[]; undo: unknown[]; commit: unknown[]; failed?: number; message?: string;
}

type Step = { output: unknown; undo?: unknown; commit?: unknown };
type Undo = { kind: string; [key: string]: unknown };
type Scalar = string | number | boolean;

const viewLimit = 200_000;
const encoder = new TextEncoder();

export class LiveCommandError extends Error {}

/** A command that changed the document and then failed its readback. */
class AppliedError extends LiveCommandError {
    constructor(message: string, readonly undo: unknown) {
        super(message);
    }
}

// Copies an undo restores from: a slide or a paragraph as Office exported it.
// They stay in the pane, since one can outgrow a companion frame, and an undo
// step carries only the key. The undo that uses a copy, or the commit of its
// transaction, drops it. The prefix keeps a key from an earlier load of the
// pane from naming a copy this one made.
const snapshots = new Map<string, string>();
const snapshotPrefix = `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`;
let snapshotCount = 0;

function keepSnapshot(data: string): string {
    const key = `${snapshotPrefix}-${++snapshotCount}`;
    snapshots.set(key, data);
    return key;
}

function snapshot(key: unknown): string {
    const data = snapshots.get(String(key));
    if (data === undefined) {
        throw new LiveCommandError('The copy kept to undo this change is gone, so the change was left as it is. The pane may have been reloaded.');
    }
    return data;
}

/** Undo from a copy, dropping the copy whether or not the undo succeeds. */
async function fromSnapshot(key: unknown, restore: (copy: () => string) => Promise<void>) {
    try {
        await restore(() => snapshot(key));
    } finally {
        snapshots.delete(String(key));
    }
}

function propValue(prop: OfficeProp): Scalar {
    if (prop.number !== undefined) return prop.number;
    if (prop.boolean !== undefined) return prop.boolean;
    if (prop.value !== undefined) return prop.value;
    throw new LiveCommandError(`Property ${prop.name} has no value.`);
}

function props(command: OfficeCommand): Map<string, Scalar> {
    return new Map((command.props ?? []).map((prop) => [prop.name.toLowerCase(), propValue(prop)]));
}

function unsupported(app: OfficeApp, command: OfficeCommand): never {
    const where = { excel: 'Excel', word: 'Word', powerpoint: 'PowerPoint' }[app];
    throw new LiveCommandError(`${command.command} ${command.path ?? command.parent ?? command.selector ?? ''} is not available for a document open in ${where}. ` +
        'Close the document to change the saved file instead.');
}

function supported(set: string, version: string): boolean {
    return Office.context.requirements.isSetSupported(set, version);
}

/** A type selector, optionally narrowed to one name: shape or shape[name=Title]. */
function selector(command: OfficeCommand, kinds: string[], app: OfficeApp): { kind: string; name?: string } {
    const match = /^([a-z]+)(?:\[name=(.+)\])?$/.exec(command.selector ?? '');
    if (!match || !kinds.includes(match[1]!)) unsupported(app, command);
    return { kind: match[1]!, ...(match[2] !== undefined ? { name: match[2] } : {}) };
}

function selects(wanted: { kind: string; name?: string }, element: { type: string; name?: string }) {
    return element.type === wanted.kind && (wanted.name === undefined || element.name === wanted.name);
}

/** The name in a /fields/<name> path, or undefined for any other path. */
function fieldName(path: string | undefined): string | undefined {
    if (!path?.startsWith('/fields/')) return undefined;
    let name = '';
    try {
        name = decodeURIComponent(path.slice('/fields/'.length));
    } catch {
        // A malformed escape is reported below with the expected form.
    }
    if (!name.trim() || name.includes('/')) {
        throw new LiveCommandError(`${path} is not a named text path such as /fields/Customer%20Name.`);
    }
    return name;
}

function fieldPath(name: string) {
    return `/fields/${encodeURIComponent(name)}`;
}

/** Refuse unknown properties before anything is written, so no write is left queued. */
function known(values: Map<string, Scalar>, allowed: string[], where: string) {
    for (const name of values.keys()) {
        if (name === 'color' && where === 'a range') throw new LiveCommandError('Name the colour as font.color for the text or fill for the cell.');
        if (!allowed.includes(name)) throw new LiveCommandError(`Property ${name} cannot be set on ${where} in an open document.`);
    }
}

function singleLine(text: string, what: string) {
    if (/[\u0000-\u001f]/.test(text) || encoder.encode(text).length > 4096) {
        throw new LiveCommandError(`${what} takes one line of text up to 4096 bytes.`);
    }
}

// ─── Excel ─────────────────────────────────────────────────────────────────

const excelAddress = /^[A-Z]{1,3}[0-9]{1,7}(?::[A-Z]{1,3}[0-9]{1,7})?$/;
type ExcelTarget = { kind: 'root' } | { kind: 'sheet'; sheet: string } |
    { kind: 'range'; sheet: string; address: string } | { kind: 'row'; sheet: string; row: number };

/** A range's contents and formats, as an undo step or its readback keeps them. */
interface RangeState {
    formulas: unknown[][];
    json?: Excel.CellValue[][];
    numberFormat: unknown[][];
    bold: boolean | null;
    italic: boolean | null;
    color: string | null;
    fill: string | null;
}

function excelTarget(path: string | undefined): ExcelTarget {
    const match = /^\/([^/]+)(?:\/(.+))?$/.exec(path ?? '/');
    if (path === '/' || path === undefined) return { kind: 'root' };
    if (!match) throw new LiveCommandError(`${path} is not a workbook path such as /Sheet1/A1.`);
    const sheet = match[1]!;
    const rest = match[2];
    if (rest === undefined) return { kind: 'sheet', sheet };
    const row = /^row\[(\d+)\]$/.exec(rest);
    if (row) return { kind: 'row', sheet, row: Number(row[1]) };
    if (excelAddress.test(rest.toUpperCase())) return { kind: 'range', sheet, address: rest.toUpperCase() };
    throw new LiveCommandError(`${path} is not a cell, range, row, or sheet path.`);
}

/** ExcelApi 1.16 writes and reads a value with its type, so text stays text. */
function typedCells() {
    return supported('ExcelApi', '1.16');
}

function cellJson(value: Scalar): Excel.CellValue {
    if (value === '') return { type: 'Empty' } as Excel.CellValue;
    if (typeof value === 'string') return { type: 'String', basicValue: value } as Excel.CellValue;
    if (typeof value === 'number') return { type: 'Double', basicValue: value } as Excel.CellValue;
    return { type: 'Boolean', basicValue: value } as Excel.CellValue;
}

function plainJson(value: Excel.CellValue): Scalar | null {
    switch (value.type) {
    case 'Empty': return null;
    case 'String':
    case 'Double':
    case 'Boolean': return (value as { basicValue: Scalar }).basicValue;
    default: throw new LiveCommandError('The range holds a value other than text, a number, or a boolean.');
    }
}

function isFormula(value: unknown) {
    return typeof value === 'string' && value.startsWith('=');
}

/** Excel normalizes a formula's case, so formulas compare without it. */
function sameCell(a: unknown, b: unknown) {
    return isFormula(a) && isFormula(b) ? String(a).toUpperCase() === String(b).toUpperCase() : a === b;
}

/** What an undo finds in a place the transaction wrote. */
function found<T>(current: T, written: T, original: T, same: (a: T, b: T) => boolean = sameCell): 'written' | 'original' | 'changed' {
    if (same(current, written)) return 'written';
    return same(current, original) ? 'original' : 'changed';
}

function loadState(range: Excel.Range, typed: boolean) {
    range.load(typed ? 'formulas,numberFormat,valuesAsJson' : 'formulas,numberFormat');
    range.format.font.load('bold,italic,color');
    range.format.fill.load('color');
}

function readState(range: Excel.Range, typed: boolean): RangeState {
    return {
        formulas: range.formulas, numberFormat: range.numberFormat, ...(typed ? { json: range.valuesAsJson } : {}),
        bold: range.format.font.bold, italic: range.format.font.italic, color: range.format.font.color, fill: range.format.fill.color,
    };
}

/** Restore a range's contents, or only the cells keep marks. */
function restoreContents(range: Excel.Range, state: RangeState, keep?: boolean[][]) {
    const formulas = state.formulas.some((row) => row.some(isFormula));
    if (!keep && (!state.json || !formulas)) {
        if (state.json) range.valuesAsJson = state.json;
        else range.formulas = state.formulas as string[][];
        return;
    }
    state.formulas.forEach((row, r) => row.forEach((formula, c) => {
        if (keep && !keep[r]![c]) return;
        const cell = range.getCell(r, c);
        if (isFormula(formula) || !state.json) cell.formulas = [[formula as string]];
        else cell.valuesAsJson = [[state.json[r]![c]!]];
    }));
}

async function requireEditable(context: Excel.RequestContext) {
    if (!supported('ExcelApi', '1.8')) return;
    context.workbook.load('readOnly');
    await context.sync();
    if (context.workbook.readOnly) {
        throw new LiveCommandError('The workbook is open read-only in Excel. Open it for editing there before changing it.');
    }
}

async function excelOverview(context: Excel.RequestContext) {
    const { worksheets, tables } = context.workbook;
    worksheets.load('items/name');
    tables.load('items/name');
    await context.sync();
    const placed = tables.items.map((table) => ({
        name: table.name, sheet: table.worksheet.load('name'), range: table.getRange().load('address'),
    }));
    if (placed.length) await context.sync();
    return {
        sheets: worksheets.items.map((sheet) => ({ type: 'sheet', name: sheet.name, path: `/${sheet.name}` })),
        tables: placed.map(({ name, sheet, range }) => ({
            type: 'table', name, path: `/${sheet.name}/${range.address.slice(range.address.lastIndexOf('!') + 1)}`,
        })),
    };
}

async function excelStep(context: Excel.RequestContext, command: OfficeCommand): Promise<Step> {
    const sheets = context.workbook.worksheets;
    const values = props(command);
    switch (command.command) {
    case 'get':
    case 'set':
    case 'remove': {
        const target = excelTarget(command.path);
        if (target.kind === 'root') {
            if (command.command !== 'get') unsupported('excel', command);
            const { sheets: children, tables } = await excelOverview(context);
            return { output: { path: '/', type: 'workbook', children: [...children, ...tables] } };
        }
        if (command.command !== 'get') await requireEditable(context);
        const sheet = sheets.getItem(target.sheet);
        if (target.kind === 'sheet') {
            if (command.command === 'get') {
                const used = sheet.getUsedRangeOrNullObject(true);
                used.load('address,values');
                await context.sync();
                return { output: { path: command.path, type: 'sheet', used: used.isNullObject ? null : used.address, values: used.isNullObject ? [] : used.values } };
            }
            if (command.command === 'remove') {
                if (!supported('ExcelApi', '1.10')) unsupported('excel', command);
                sheet.load('name,position');
                await context.sync();
                const backup = sheet.copy(Excel.WorksheetPositionType.end);
                backup.visibility = Excel.SheetVisibility.hidden;
                backup.load('name');
                await context.sync();
                const name = sheet.name;
                const position = sheet.position;
                sheet.delete();
                await context.sync();
                return { output: `Removed ${command.path}`, undo: { kind: 'restore-sheet', backup: backup.name, name, position },
                    commit: { kind: 'drop-sheet', name: backup.name } };
            }
            unsupported('excel', command);
        }
        if (target.kind === 'row') {
            const row = sheet.getRange(`${target.row}:${target.row}`);
            if (command.command === 'get') {
                const used = row.getUsedRangeOrNullObject(true);
                used.load('address,values');
                await context.sync();
                return { output: { path: command.path, type: 'row', values: used.isNullObject ? [] : used.values } };
            }
            if (command.command === 'remove') {
                const used = row.getUsedRangeOrNullObject();
                used.load('address,formulas');
                await context.sync();
                const saved = used.isNullObject ? null : { address: used.address.split('!').pop(), formulas: used.formulas };
                row.delete(Excel.DeleteShiftDirection.up);
                await context.sync();
                return { output: `Removed ${command.path}`, undo: { kind: 'insert-row', sheet: target.sheet, row: target.row, saved } };
            }
            unsupported('excel', command);
        }
        const typed = typedCells();
        const range = sheet.getRange(target.address);
        range.load('address,values,text,rowCount,columnCount');
        loadState(range, typed);
        await context.sync();
        if (command.command === 'get') {
            const single = range.rowCount === 1 && range.columnCount === 1;
            return { output: { path: command.path, type: single ? 'cell' : 'range', text: single ? range.text[0]![0] : undefined,
                values: typed ? range.valuesAsJson.map((row) => row.map(plainJson)) : range.values,
                formulas: range.formulas, numberFormat: range.numberFormat } };
        }
        known(values, ['value', 'formula', 'numberformat', 'bold', 'font.bold', 'italic', 'font.italic', 'font.color', 'fill'], 'a range');
        const before = readState(range, typed);
        const fill = <T>(value: T) => Array.from({ length: range.rowCount }, () => Array.from({ length: range.columnCount }, () => value));
        const aspects = new Set<string>();
        // What the command means to leave, which an undo can compare with if
        // Office fails partway through applying it.
        const intended: RangeState = { ...before, formulas: before.formulas.map((row) => [...row]),
            numberFormat: before.numberFormat.map((row) => [...row]) };
        if (command.command === 'remove') {
            range.clear(Excel.ClearApplyTo.contents);
            aspects.add('contents');
            intended.formulas = fill('');
        }
        for (const [name, value] of values) {
            switch (name) {
            case 'value':
                if (typed) range.valuesAsJson = fill(cellJson(value));
                else range.values = fill(value);
                aspects.add('contents');
                intended.formulas = fill(value);
                break;
            case 'formula': {
                const formula = String(value).startsWith('=') ? String(value) : `=${value}`;
                range.formulas = fill(formula);
                aspects.add('contents');
                intended.formulas = fill(formula);
                break;
            }
            case 'numberformat': range.numberFormat = fill(String(value)); aspects.add('numberFormat'); intended.numberFormat = fill(String(value)); break;
            case 'bold': case 'font.bold': intended.bold = range.format.font.bold = value === true || value === 'true'; aspects.add('font'); break;
            case 'italic': case 'font.italic': intended.italic = range.format.font.italic = value === true || value === 'true'; aspects.add('font'); break;
            case 'font.color': intended.color = range.format.font.color = String(value); aspects.add('font'); break;
            case 'fill': intended.fill = range.format.fill.color = String(value); aspects.add('fill'); break;
            }
        }
        const step = { kind: 'range', sheet: target.sheet, address: target.address, aspects: [...aspects], before };
        try {
            await context.sync();
        } catch (error) {
            throw new AppliedError(message(error), { ...step, after: intended });
        }
        loadState(range, typed);
        if (!typed) range.load('values');
        await context.sync();
        const undo = { ...step, after: readState(range, typed) };
        // Read back what this command wrote before it counts as applied.
        const value = values.get('value');
        const formula = values.get('formula');
        const differs = value !== undefined && (typed
            ? range.valuesAsJson.some((row) => row.some((cell) => plainJson(cell) !== (value === '' ? null : value)))
            : range.values.some((row) => row.some((cell) => String(cell) !== String(value)))) ||
            formula !== undefined && range.formulas.some((row) => row.some((cell) =>
                String(cell).toUpperCase() !== (String(formula).startsWith('=') ? String(formula) : `=${formula}`).toUpperCase()));
        if (differs) throw new AppliedError(`Excel read back a different value in ${command.path} than the command wrote.`, undo);
        const output = command.command === 'remove' ? `Removed ${command.path}` : `Updated ${command.path}: ${[...values.keys()].join(', ')}`;
        return { output, undo };
    }
    case 'add': {
        await requireEditable(context);
        const parent = excelTarget(command.parent);
        if (parent.kind === 'root' && command.type === 'sheet') {
            known(values, ['name'], 'a new sheet');
            const name = values.get('name');
            const sheet = sheets.add(name === undefined ? undefined : String(name));
            sheet.load('name');
            await context.sync();
            return { output: `Added sheet at /${sheet.name}`, undo: { kind: 'delete-sheet', name: sheet.name } };
        }
        if (parent.kind === 'sheet' && command.type === 'row') {
            known(values, [], 'a new row');
            const row = (command.index ?? 0) + 1;
            context.workbook.worksheets.getItem(parent.sheet).getRange(`${row}:${row}`).insert(Excel.InsertShiftDirection.down);
            await context.sync();
            return { output: `Added row at /${parent.sheet}/row[${row}]`, undo: { kind: 'delete-row', sheet: parent.sheet, row } };
        }
        return unsupported('excel', command);
    }
    case 'move':
    case 'swap': {
        await requireEditable(context);
        const first = excelTarget(command.path);
        if (first.kind !== 'sheet') unsupported('excel', command);
        const sheet = sheets.getItem(first.sheet);
        sheet.load('position');
        if (command.command === 'swap') {
            const second = excelTarget(command.path2);
            if (second.kind !== 'sheet') unsupported('excel', command);
            const other = sheets.getItem(second.sheet);
            other.load('position');
            await context.sync();
            const [a, b] = [sheet.position, other.position];
            sheet.position = b;
            await context.sync();
            other.position = a;
            await context.sync();
            return { output: `Swapped ${command.path} <-> ${command.path2}`,
                undo: { kind: 'swap-sheets', first: first.sheet, second: second.sheet } };
        }
        if (command.index === undefined || command.to !== undefined || command.after !== undefined || command.before !== undefined) {
            unsupported('excel', command);
        }
        await context.sync();
        const before = sheet.position;
        sheet.position = command.index;
        await context.sync();
        return { output: `Moved ${command.path} to position ${command.index}`, undo: { kind: 'position', sheet: first.sheet, position: before } };
    }
    case 'query': {
        const wanted = selector(command, ['sheet', 'table'], 'excel');
        const { sheets: children, tables } = await excelOverview(context);
        const results = [...children, ...tables].filter((element) => selects(wanted, element));
        return { output: { matches: results.length, results } };
    }
    case 'view': {
        if (command.mode === 'outline') return { output: { app: 'excel', ...await excelOverview(context) } };
        if (command.mode !== 'text') unsupported('excel', command);
        sheets.load('items/name');
        await context.sync();
        const used = sheets.items.map((sheet) => ({ sheet: sheet.name, range: sheet.getUsedRangeOrNullObject(true) }));
        for (const item of used) item.range.load('address,values');
        await context.sync();
        const lines: string[] = [];
        for (const { sheet, range } of used) {
            if (range.isNullObject) continue;
            const start = range.address.split('!').pop()!.split(':')[0]!;
            const column = start.replace(/[0-9]/g, '');
            const row = Number(start.replace(/[A-Z]/g, ''));
            range.values.forEach((fields, r) => fields.forEach((value, c) => {
                if (value !== '' && value !== null) lines.push(`[/${sheet}/${columnName(columnNumber(column) + c)}${row + r}] ${value}`);
            }));
        }
        return { output: lines.join('\n').slice(0, viewLimit) };
    }
    }
    return unsupported('excel', command);
}

function columnNumber(name: string): number {
    return [...name].reduce((total, letter) => total * 26 + letter.charCodeAt(0) - 64, 0);
}

function columnName(number: number): string {
    let name = '';
    for (let n = number; n > 0; n = Math.floor((n - 1) / 26)) name = String.fromCharCode(65 + (n - 1) % 26) + name;
    return name;
}

const changedOutside = (what: string) => new LiveCommandError(`${what} changed after the transaction wrote it and was left as it is.`);

async function excelUndo(context: Excel.RequestContext, step: Undo) {
    const sheets = context.workbook.worksheets;
    switch (step.kind) {
    case 'range': {
        const before = step.before as RangeState;
        const after = step.after as RangeState;
        const aspects = step.aspects as string[];
        const range = sheets.getItem(String(step.sheet)).getRange(String(step.address));
        loadState(range, false);
        await context.sync();
        let kept = false;
        if (aspects.includes('contents')) {
            // A cell is restored only while it still holds what the transaction
            // wrote; one still holding its original needs nothing.
            const state = range.formulas.map((row, r) => row.map((formula, c) => found(formula, after.formulas[r]![c], before.formulas[r]![c])));
            kept ||= state.some((row) => row.includes('changed'));
            const keep = state.map((row) => row.map((cell) => cell === 'written'));
            restoreContents(range, before, keep.every((row) => row.every(Boolean)) ? undefined : keep);
        }
        if (aspects.includes('numberFormat')) {
            range.numberFormat.forEach((row, r) => row.forEach((format, c) => {
                const state = found(format, after.numberFormat[r]![c], before.numberFormat[r]![c]);
                if (state === 'changed') kept = true;
                if (state === 'written') range.getCell(r, c).numberFormat = [[before.numberFormat[r]![c] as string]];
            }));
        }
        if (aspects.includes('font')) {
            const font = range.format.font;
            const states = [found(font.bold, after.bold, before.bold), found(font.italic, after.italic, before.italic), found(font.color, after.color, before.color)];
            if (states.includes('changed')) kept = true;
            else {
                // A range whose original font was mixed keeps the uniform font.
                if (before.bold !== null) font.bold = before.bold;
                if (before.italic !== null) font.italic = before.italic;
                if (before.color !== null) font.color = before.color;
            }
        }
        if (aspects.includes('fill')) {
            const state = found(range.format.fill.color, after.fill, before.fill);
            if (state === 'changed') kept = true;
            else if (state === 'written' && (before.fill === null || before.fill === '#FFFFFF')) range.format.fill.clear();
            else if (state === 'written') range.format.fill.color = before.fill!;
        }
        await context.sync();
        if (kept) throw changedOutside(`Part of ${step.address}`);
        return;
    }
    case 'delete-sheet': {
        const sheet = sheets.getItem(String(step.name));
        const used = sheet.getUsedRangeOrNullObject();
        await context.sync();
        if (!used.isNullObject) throw changedOutside(`The added sheet ${step.name}`);
        sheet.delete();
        break;
    }
    case 'delete-row': {
        const row = sheets.getItem(String(step.sheet)).getRange(`${step.row}:${step.row}`);
        const used = row.getUsedRangeOrNullObject();
        await context.sync();
        if (!used.isNullObject) throw changedOutside(`The added row ${step.row}`);
        row.delete(Excel.DeleteShiftDirection.up);
        break;
    }
    case 'insert-row': {
        const sheet = sheets.getItem(String(step.sheet));
        sheet.getRange(`${step.row}:${step.row}`).insert(Excel.InsertShiftDirection.down);
        const saved = step.saved as { address: string; formulas: unknown[][] } | null;
        if (saved) sheet.getRange(saved.address).formulas = saved.formulas as string[][];
        break;
    }
    case 'restore-sheet': {
        const backup = sheets.getItem(String(step.backup));
        backup.name = String(step.name);
        backup.visibility = Excel.SheetVisibility.visible;
        backup.position = Number(step.position);
        break;
    }
    case 'position': sheets.getItem(String(step.sheet)).position = Number(step.position); break;
    case 'swap-sheets': {
        const first = sheets.getItem(String(step.first));
        const second = sheets.getItem(String(step.second));
        first.load('position');
        second.load('position');
        await context.sync();
        const [a, b] = [first.position, second.position];
        first.position = b;
        await context.sync();
        second.position = a;
        break;
    }
    default: throw new LiveCommandError(`Unknown undo step ${step.kind}.`);
    }
    await context.sync();
}

// ─── Word and PowerPoint named text ────────────────────────────────────────

function onlyTarget(targets: TextTarget[], name: string) {
    const target = targets.find((candidate) => candidate.name === name);
    if (!target) throw new LiveCommandError(`Named text "${name}" is missing, ambiguous, or not plain editable text.`);
    return target;
}

async function readTarget(target: TextTarget, sync: () => Promise<unknown>, writable: boolean) {
    target.load();
    const check = target.checkSource?.(writable);
    await sync();
    check?.();
    return target.value();
}

async function fieldStep(targets: TextTarget[], sync: () => Promise<unknown>, command: OfficeCommand, type: string): Promise<Step> {
    const name = fieldName(command.path)!;
    const target = onlyTarget(targets, name);
    if (command.command === 'get') {
        return { output: { path: command.path, type, name, text: await readTarget(target, sync, false) } };
    }
    const values = props(command);
    const text = values.get('text');
    if (command.command !== 'set' || values.size !== 1 || typeof text !== 'string') {
        throw new LiveCommandError(`Set the text of ${command.path} with one text property.`);
    }
    singleLine(text, `The text of ${command.path}`);
    const before = await readTarget(target, sync, true);
    const undo = { kind: 'field', name, id: target.id, text: before, written: text };
    target.set(text);
    try {
        await sync();
    } catch (error) {
        throw new AppliedError(message(error), undo);
    }
    if (await readTarget(target, sync, true) !== text) throw new AppliedError(`The text of "${name}" did not read back as written.`, undo);
    return { output: `Updated ${command.path}: text`, undo };
}

async function fieldUndo(targets: TextTarget[], sync: () => Promise<unknown>, step: Undo) {
    const target = targets.find((candidate) => candidate.name === step.name && candidate.id === step.id);
    if (!target) throw new LiveCommandError(`Named text "${step.name}" is gone.`);
    const state = found(await readTarget(target, sync, true), step.written, step.text);
    if (state === 'changed') throw changedOutside(`"${step.name}"`);
    if (state === 'original') return;
    target.set(String(step.text));
    await sync();
}

// ─── Word ──────────────────────────────────────────────────────────────────

function wordParagraph(path: string | undefined): number | null {
    if (path === '/body') return null;
    const match = /^\/body\/p\[(\d+)\]$/.exec(path ?? '');
    if (!match || Number(match[1]) < 1) throw new LiveCommandError(`${path} is not a paragraph path such as /body/p[1].`);
    return Number(match[1]);
}

/** With Track Changes on, each change becomes a revision an undo cannot take back. */
async function refuseTrackedChanges(context: Word.RequestContext) {
    if (!supported('WordApi', '1.4')) return;
    context.document.load('changeTrackingMode');
    await context.sync();
    if (context.document.changeTrackingMode !== 'Off') {
        throw new LiveCommandError('Turn off Track Changes in Word before changing the open document.');
    }
}

interface ParagraphState { text: string; style: string }

function sameParagraph(a: ParagraphState, b: ParagraphState): boolean {
    return a.text === b.text && a.style === b.style;
}

/** Check that a paragraph put back from its copy reads as it was. Some Word
 * versions add an empty paragraph after OOXML they insert; one found right
 * after it, ahead of the paragraph that followed it, is removed. */
async function settleParagraph(context: Word.RequestContext, index: number, step: Undo) {
    const paragraphs = context.document.body.paragraphs;
    const read = async () => {
        paragraphs.load('items/text,items/style');
        await context.sync();
        return paragraphs.items;
    };
    const count = Number(step.count);
    const before = step.before as ParagraphState;
    let items = await read();
    const extra = items[index];
    const followed = step.next === null ? items.length === index + 1 : items[index + 1]?.text === step.next;
    if (items.length === count + 1 && extra?.text === '' && followed) {
        extra.delete();
        await context.sync();
        items = await read();
    }
    const restored = items[index - 1];
    if (restored && restored.text === before.text && restored.style !== before.style) {
        // A Word that keeps the paragraph's own mark keeps its style too.
        restored.style = before.style;
        await context.sync();
        items = await read();
    }
    const back = items[index - 1];
    if (items.length !== count || !back || !sameParagraph(back, before)) {
        throw new LiveCommandError(`Paragraph ${index} did not read back as it was before the transaction.`);
    }
}

async function wordStep(context: Word.RequestContext, command: OfficeCommand): Promise<Step> {
    const sync = () => context.sync();
    if (fieldName(command.path) !== undefined) {
        return fieldStep(await wordTargets(context, true), sync, command, 'field');
    }
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load('items/text,items/style');
    await context.sync();
    const at = (index: number) => {
        const paragraph = paragraphs.items[index - 1];
        if (!paragraph) throw new LiveCommandError(`The document has no paragraph ${index}.`);
        return paragraph;
    };
    const values = props(command);
    if (['set', 'add', 'remove'].includes(command.command)) await refuseTrackedChanges(context);
    switch (command.command) {
    case 'get': {
        const index = wordParagraph(command.path ?? '/body');
        if (index === null) {
            return { output: { path: '/body', type: 'body', children: paragraphs.items.map((p, i) => ({ path: `/body/p[${i + 1}]`, type: 'paragraph', text: p.text, style: p.style })) } };
        }
        const paragraph = at(index);
        return { output: { path: command.path, type: 'paragraph', text: paragraph.text, style: paragraph.style } };
    }
    case 'set': {
        const index = wordParagraph(command.path);
        if (index === null) unsupported('word', command);
        const paragraph = at(index);
        known(values, ['text', 'style'], 'a paragraph');
        const text = values.get('text');
        if (text !== undefined) singleLine(String(text), 'A paragraph');
        // The paragraph as Word holds it, runs and formatting included, which
        // an undo puts back: rewriting its text alone would flatten them.
        const copy = paragraph.getOoxml();
        await context.sync();
        const key = keepSnapshot(copy.value);
        const before: ParagraphState = { text: paragraph.text, style: paragraph.style };
        const step = { kind: 'paragraph', index, key, before, count: paragraphs.items.length, next: paragraphs.items[index]?.text ?? null };
        const intended: ParagraphState = { text: text === undefined ? before.text : String(text),
            style: values.has('style') ? String(values.get('style')) : before.style };
        for (const [name, value] of values) {
            if (name === 'text') paragraph.insertText(String(value), Word.InsertLocation.replace);
            else paragraph.style = String(value);
        }
        try {
            await context.sync();
        } catch (error) {
            throw new AppliedError(message(error), { ...step, after: intended });
        }
        paragraph.load('text,style');
        await context.sync();
        const undo = { ...step, after: { text: paragraph.text, style: paragraph.style } };
        if (text !== undefined && paragraph.text !== String(text)) {
            throw new AppliedError(`Paragraph ${index} did not read back as written.`, undo);
        }
        return { output: `Updated ${command.path}: ${[...values.keys()].join(', ')}`, undo, commit: { kind: 'drop-snapshot', key } };
    }
    case 'add': {
        if (command.parent !== '/body' || (command.type ?? 'paragraph') !== 'paragraph') unsupported('word', command);
        known(values, ['text', 'style'], 'a new paragraph');
        const text = String(values.get('text') ?? '');
        singleLine(text, 'A paragraph');
        const count = paragraphs.items.length;
        let index: number;
        let added: Word.Paragraph;
        if (command.before !== undefined) {
            index = wordParagraph(command.before) ?? 1;
            added = at(index).insertParagraph(text, Word.InsertLocation.before);
        } else if (command.after !== undefined) {
            const after = wordParagraph(command.after) ?? count;
            added = at(after).insertParagraph(text, Word.InsertLocation.after);
            index = after + 1;
        } else if (command.index !== undefined && command.index < count) {
            index = command.index + 1;
            added = at(index).insertParagraph(text, Word.InsertLocation.before);
        } else {
            added = context.document.body.insertParagraph(text, Word.InsertLocation.end);
            index = count + 1;
        }
        const style = values.get('style');
        if (style !== undefined) added.style = String(style);
        await context.sync();
        return { output: `Added paragraph at /body/p[${index}]`, undo: { kind: 'delete-paragraph', index, written: text } };
    }
    case 'remove': {
        const index = wordParagraph(command.path);
        if (index === null) unsupported('word', command);
        const paragraph = at(index);
        const copy = paragraph.getOoxml();
        await context.sync();
        const key = keepSnapshot(copy.value);
        const record = { kind: 'insert-paragraph', index, key, before: { text: paragraph.text, style: paragraph.style },
            count: paragraphs.items.length, next: paragraphs.items[index]?.text ?? null };
        paragraph.delete();
        try {
            await context.sync();
        } catch (error) {
            throw new AppliedError(message(error), record);
        }
        // Word never deletes a document's last paragraph; it empties it instead.
        paragraphs.load('items/text');
        await context.sync();
        const emptied = paragraphs.items.length === record.count;
        const undo = { ...record, emptied };
        if (emptied && paragraphs.items[index - 1]?.text !== '') {
            throw new AppliedError(`Paragraph ${index} did not read back as removed.`, undo);
        }
        const output = emptied ? `Removed the text of ${command.path}: Word keeps a document's last paragraph, now empty.` : `Removed ${command.path}`;
        return { output, undo, commit: { kind: 'drop-snapshot', key } };
    }
    case 'query': {
        const wanted = selector(command, ['paragraph', 'field'], 'word');
        if (wanted.kind === 'field') {
            const targets = await wordTargets(context, false);
            const results = targets.filter((target) => selects(wanted, { type: 'field', name: target.name }))
                .map((target) => ({ path: fieldPath(target.name), type: 'field', name: target.name, text: target.value() }));
            return { output: { matches: results.length, results } };
        }
        if (wanted.name !== undefined) unsupported('word', command);
        return { output: { matches: paragraphs.items.length, results: paragraphs.items.map((p, i) => ({ path: `/body/p[${i + 1}]`, type: 'paragraph', text: p.text })) } };
    }
    case 'view': {
        if (command.mode === 'outline') {
            const fields = await wordTargets(context, false);
            return { output: {
                app: 'word',
                headings: paragraphs.items.flatMap((p, i) => /^(Heading|Title)/i.test(p.style) ? [{ path: `/body/p[${i + 1}]`, style: p.style, text: p.text }] : []),
                fields: fields.map((target) => ({ path: fieldPath(target.name), name: target.name })),
            } };
        }
        if (command.mode !== 'text') unsupported('word', command);
        return { output: paragraphs.items.map((p, i) => `[/body/p[${i + 1}]] ${p.text}`).join('\n').slice(0, viewLimit) };
    }
    }
    return unsupported('word', command);
}

async function wordUndo(context: Word.RequestContext, step: Undo) {
    if (step.kind === 'field') {
        await fieldUndo(await wordTargets(context, true), () => context.sync(), step);
        return;
    }
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load('items/text,items/style');
    await context.sync();
    const index = Number(step.index);
    const paragraph = paragraphs.items[index - 1];
    switch (step.kind) {
    case 'paragraph':
        await fromSnapshot(step.key, async (copy) => {
            if (!paragraph) throw new LiveCommandError(`Paragraph ${index} is gone.`);
            const state = found({ text: paragraph.text, style: paragraph.style }, step.after as ParagraphState, step.before as ParagraphState, sameParagraph);
            if (state === 'changed') throw changedOutside(`Paragraph ${index}`);
            if (state === 'original') return;
            paragraph.insertOoxml(copy(), Word.InsertLocation.replace);
            await context.sync();
            await settleParagraph(context, index, step);
        });
        return;
    case 'delete-paragraph':
        if (!paragraph) throw new LiveCommandError(`Paragraph ${index} is gone.`);
        if (paragraph.text !== step.written) throw changedOutside(`The added paragraph ${index}`);
        paragraph.delete();
        break;
    case 'insert-paragraph':
        await fromSnapshot(step.key, async (copy) => {
            const count = Number(step.count);
            const before = step.before as ParagraphState;
            // A paragraph still in its place was never removed.
            if (paragraphs.items.length === count && paragraph && sameParagraph(paragraph, before)) return;
            const removed = paragraphs.items.length === count - 1 && (paragraph?.text ?? null) === step.next;
            // A last paragraph Word emptied rather than deleted; unknown when the removal failed partway.
            const emptied = step.emptied !== false && paragraphs.items.length === count && paragraph?.text === '' && before.text !== '';
            if (!removed && !emptied) throw changedOutside(`The paragraphs around paragraph ${index}`);
            const placeholder = emptied ? paragraph! : paragraph
                ? paragraph.insertParagraph('', Word.InsertLocation.before)
                : context.document.body.insertParagraph('', Word.InsertLocation.end);
            placeholder.insertOoxml(copy(), Word.InsertLocation.replace);
            await context.sync();
            await settleParagraph(context, index, step);
        });
        return;
    default: throw new LiveCommandError(`Unknown undo step ${step.kind}.`);
    }
    await context.sync();
}

// ─── PowerPoint ────────────────────────────────────────────────────────────

function deckTarget(path: string | undefined): { slide: number; shape?: number } | null {
    if (path === '/') return null;
    const match = /^\/slide\[(\d+)\](?:\/shape\[(\d+)\])?$/.exec(path ?? '');
    if (!match) throw new LiveCommandError(`${path} is not a slide or shape path such as /slide[1]/shape[1].`);
    return { slide: Number(match[1]), ...(match[2] !== undefined ? { shape: Number(match[2]) } : {}) };
}

const shapeFields = 'items/id,items/name,items/type,items/left,items/top,items/width,items/height';

/** A shape's fill: its type, with the colour and transparency of a solid fill. */
interface FillState { type: string; color?: string; transparency?: number | null }

/** What a shape set can change, as it reads before and after the write. */
interface ShapeState { text: string; left: number; top: number; width: number; height: number; fill?: FillState }

const geometry = ['left', 'top', 'width', 'height'] as const;

/** Fill types as OfficeCLI reads them. An undo can put back only none or a
 * solid colour: Office.js sets no gradient, pattern, or picture fill. */
const fillNames: Record<string, string> = { NoFill: 'none', Gradient: 'gradient', Pattern: 'pattern', PictureAndTexture: 'picture', SlideBackground: 'background' };
const restorableFills = new Set(['NoFill', 'Solid']);

/** Theme colours spelled without a digit; accent1, tx1 and the rest fail the colour-name pattern. */
const themeColourNames = new Set(['hlink', 'folhlink', 'phclr']);

/** A colour as PowerPoint reads it back: #RRGGBB, or an HTML colour name. */
function colour(text: string | undefined): string {
    const hex = /^#?([0-9a-f]{6})$/i.exec(text ?? '');
    return hex ? `#${hex[1]!.toUpperCase()}` : (text ?? '').toLowerCase();
}

/** The fill a command asks for, in OfficeCLI's forms: a colour such as #26C485, 26C485, or red, or none. */
function requestedFill(value: Scalar): FillState {
    const text = String(value).trim();
    if (/^none$/i.test(text)) return { type: 'NoFill' };
    if (/^#?[0-9a-f]{6}$/i.test(text) || (/^[a-z]+$/i.test(text) && !themeColourNames.has(text.toLowerCase()))) {
        return { type: 'Solid', color: colour(text) };
    }
    throw new LiveCommandError(`The fill ${text} is not a colour such as #26C485 or red, or none. ` +
        'Close the presentation to give a shape a theme colour such as accent1.');
}

/** Whether two fills match. A transparency either side did not record matches any. */
function sameFill(a: FillState | undefined, b: FillState | undefined): boolean {
    if (!a || !b || a.type !== b.type) return false;
    if (a.type !== 'Solid') return true;
    const opacity = a.transparency == null || b.transparency == null || Math.abs(a.transparency - b.transparency) < 0.001;
    return colour(a.color) === colour(b.color) && opacity;
}

/** Whether PowerPoint took the fill a command asked for. A colour name reads back as #RRGGBB. */
function tookFill(read: FillState | undefined, asked: FillState): boolean {
    if (read?.type !== asked.type) return false;
    return asked.type !== 'Solid' || !asked.color!.startsWith('#') || colour(read.color) === asked.color;
}

/** Positions PowerPoint keeps in EMUs compare to a hundredth of a point. */
function nearly(a: number, b: number): boolean {
    return Math.abs(a - b) < 0.01;
}

function putFill(shape: PowerPoint.Shape, fill: FillState) {
    if (fill.type === 'NoFill') {
        shape.fill.clear();
        return;
    }
    shape.fill.setSolidColor(fill.color!);
    if (typeof fill.transparency === 'number') shape.fill.transparency = fill.transparency;
}

/** Read what a shape set can change. A shape with no text, such as a picture, reads as empty text. */
async function shapeState(context: PowerPoint.RequestContext, shape: PowerPoint.Shape, withFill: boolean): Promise<ShapeState> {
    shape.load('left,top,width,height');
    if (withFill) shape.fill.load('type,foregroundColor,transparency');
    await context.sync();
    const range = shape.textFrame.textRange;
    range.load('text');
    let text = '';
    try {
        await context.sync();
        text = range.text;
    } catch {
        // The shape has no text frame.
    }
    const state: ShapeState = { text, left: shape.left, top: shape.top, width: shape.width, height: shape.height };
    if (withFill) {
        const { type, foregroundColor, transparency } = shape.fill;
        state.fill = type === 'Solid' ? { type, color: colour(foregroundColor), transparency } : { type };
    }
    return state;
}

/** A shape's fill as OfficeCLI reads it: none, #RRGGBB, or the kind of fill. */
async function fillOf(context: PowerPoint.RequestContext, shape: PowerPoint.Shape): Promise<{ fill?: string }> {
    if (!supported('PowerPointApi', '1.4')) return {};
    shape.fill.load('type,foregroundColor');
    try {
        await context.sync();
    } catch {
        return {};
    }
    const { type, foregroundColor } = shape.fill;
    return { fill: type === 'Solid' ? colour(foregroundColor) : fillNames[type] ?? String(type).toLowerCase() };
}

/** Shapes with no text frame; loading one's text fails the whole batch. */
const textless = new Set(['Image', 'Line', 'Group', 'Table', 'Chart', 'Media', 'Ink', 'Model3D', 'Ole', 'SmartArt', 'ContentApp', 'Graphic', 'Diagram', 'Unsupported']);

/** Each shape's text, empty for a shape without any. The shapes' types must be loaded. */
async function shapeTexts(context: PowerPoint.RequestContext, shapes: PowerPoint.Shape[]): Promise<string[]> {
    const ranges = shapes.map((shape) => {
        if (textless.has(shape.type)) return undefined;
        const range = shape.textFrame.textRange;
        range.load('text');
        return range;
    });
    await context.sync().catch(() => undefined);
    return ranges.map((range) => {
        try {
            return range?.text ?? '';
        } catch {
            return '';
        }
    });
}

/** A shape on a slide, as the check that a slide came back compares it. */
interface ShapeEntry { id: string; name: string; type: string; text: string; left: number; top: number; width: number; height: number }

async function slideShapes(context: PowerPoint.RequestContext, slide: PowerPoint.Slide): Promise<ShapeEntry[]> {
    slide.shapes.load(shapeFields);
    await context.sync();
    const shapes = slide.shapes.items;
    const texts = await shapeTexts(context, shapes);
    return shapes.map((shape, i) => ({ id: shape.id, name: shape.name, type: String(shape.type), text: texts[i]!,
        left: shape.left, top: shape.top, width: shape.width, height: shape.height }));
}

/** Whether two slides hold the same shapes, compared by what they show,
 * since a slide put back from a copy may give its shapes new IDs. */
function sameShapes(a: ShapeEntry[], b: ShapeEntry[]): boolean {
    return a.length === b.length && a.every((shape, i) => {
        const other = b[i]!;
        return shape.name === other.name && shape.type === other.type && shape.text === other.text &&
            geometry.every((name) => nearly(shape[name], other[name]));
    });
}

/** A slide's place in the deck's design: its layout and that layout's master. */
interface SlideDesign { layout: string; master: string }

async function slideDesign(context: PowerPoint.RequestContext, slide: PowerPoint.Slide): Promise<SlideDesign> {
    slide.layout.load('id');
    slide.slideMaster.load('id');
    await context.sync();
    return { layout: slide.layout.id, master: slide.slideMaster.id };
}

/** A slide put back from a copy comes back under a new ID, and its shapes
 * may too. The undo steps after it find them through this. */
class MovedSlides {
    private readonly slides = new Map<string, string>();
    private readonly shapes = new Map<string, string>();

    slide(id: string): string {
        let current = id;
        for (let hops = 0; this.slides.has(current) && hops < 10_000; hops++) current = this.slides.get(current)!;
        return current;
    }

    shape(slideId: string, id: string): string {
        return this.shapes.get(`${slideId}\n${id}`) ?? id;
    }

    /** A named shape's target ID: its slide's ID, a colon, and its own ID. */
    target(id: string): string {
        const colon = id.indexOf(':');
        if (colon < 0) return id;
        const slide = this.slide(id.slice(0, colon));
        return `${slide}:${this.shape(slide, id.slice(colon + 1))}`;
    }

    record(from: string, to: string, before: ShapeEntry[], now: ShapeEntry[]) {
        if (from !== to) this.slides.set(from, to);
        before.forEach((shape, i) => this.shapes.set(`${to}\n${shape.id}`, now[i]!.id));
    }
}

/** Put a slide back from its copy as slide `index`, in place of `replacing`
 * when given, and check it came back as it was before the transaction. */
async function putSlide(context: PowerPoint.RequestContext, slides: PowerPoint.SlideCollection, copy: string, index: number,
    step: Undo, moved: MovedSlides, from: string, replacing?: PowerPoint.Slide) {
    const previous = index > 1 ? slides.items[index - 2] : undefined;
    // The deck's own theme, so the copy brings no second master with it.
    context.presentation.insertSlidesFromBase64(copy, { formatting: 'UseDestinationTheme', ...(previous ? { targetSlideId: previous.id } : {}) });
    await context.sync();
    if (replacing) {
        replacing.delete();
        await context.sync();
    }
    slides.load('items/id');
    await context.sync();
    const restored = slides.items[index - 1];
    if (!restored || slides.items.length !== Number(step.count)) {
        throw new LiveCommandError(`The deck did not read back as it was before the transaction: it holds ${slides.items.length} slides.`);
    }
    const design = step.design as SlideDesign;
    let now = await slideDesign(context, restored);
    if (now.layout !== design.layout || now.master !== design.master) {
        // A deck with several masters can match the copy to another layout.
        restored.applyLayout(context.presentation.slideMasters.getItem(design.master).layouts.getItem(design.layout));
        await context.sync();
        now = await slideDesign(context, restored);
    }
    const before = step.before as ShapeEntry[];
    const shapes = await slideShapes(context, restored);
    if (now.layout !== design.layout || now.master !== design.master || !sameShapes(shapes, before)) {
        throw new LiveCommandError(`Slide ${index} did not read back as it was before the transaction.`);
    }
    moved.record(from, restored.id, before, shapes);
}

async function deckStep(context: PowerPoint.RequestContext, command: OfficeCommand): Promise<Step> {
    const sync = () => context.sync();
    if (fieldName(command.path) !== undefined) {
        return fieldStep(await slideTargets(context), sync, command, 'shape');
    }
    const slides = context.presentation.slides;
    slides.load('items/id');
    await context.sync();
    const slideAt = (index: number) => {
        const slide = slides.items[index - 1];
        if (!slide) throw new LiveCommandError(`The deck has no slide ${index}.`);
        return slide;
    };
    const shapesOf = async (slide: PowerPoint.Slide) => {
        slide.shapes.load(shapeFields);
        await context.sync();
        return slide.shapes.items;
    };
    const texts = (shapes: PowerPoint.Shape[]) => shapeTexts(context, shapes);
    const values = props(command);
    switch (command.command) {
    case 'get': {
        const target = deckTarget(command.path ?? '/');
        if (target === null) return { output: { path: '/', type: 'presentation', children: slides.items.map((_, i) => ({ path: `/slide[${i + 1}]`, type: 'slide' })) } };
        const shapes = await shapesOf(slideAt(target.slide));
        const text = await texts(shapes);
        if (target.shape === undefined) {
            return { output: { path: command.path, type: 'slide', children: shapes.map((s, i) => ({ path: `${command.path}/shape[${i + 1}]`, type: s.type, name: s.name, text: text[i] })) } };
        }
        const shape = shapes[target.shape - 1];
        if (!shape) throw new LiveCommandError(`Slide ${target.slide} has no shape ${target.shape}.`);
        return { output: { path: command.path, type: shape.type, name: shape.name, text: text[target.shape - 1],
            left: shape.left, top: shape.top, width: shape.width, height: shape.height, ...await fillOf(context, shape) } };
    }
    case 'set': {
        const target = deckTarget(command.path);
        if (target?.shape === undefined) unsupported('powerpoint', command);
        const shapes = await shapesOf(slideAt(target.slide));
        const shape = shapes[target.shape - 1];
        if (!shape) throw new LiveCommandError(`Slide ${target.slide} has no shape ${target.shape}.`);
        known(values, ['text', 'left', 'top', 'width', 'height', 'fill'], 'a shape');
        const fill = values.has('fill') ? requestedFill(values.get('fill')!) : undefined;
        if (fill && !supported('PowerPointApi', '1.4')) unsupported('powerpoint', command);
        const before = await shapeState(context, shape, fill !== undefined);
        if (fill && !restorableFills.has(before.fill!.type)) {
            throw new LiveCommandError(`${command.path} has a ${fillNames[before.fill!.type] ?? before.fill!.type} fill, which an undo could not put back. ` +
                'Close the presentation to change the saved file instead.');
        }
        // What the command means to leave, which an undo compares with if
        // Office fails partway through applying it.
        const intended: ShapeState = { ...before };
        for (const [name, value] of values) {
            switch (name) {
            case 'text': intended.text = shape.textFrame.textRange.text = String(value); break;
            case 'left': intended.left = shape.left = Number(value); break;
            case 'top': intended.top = shape.top = Number(value); break;
            case 'width': intended.width = shape.width = Number(value); break;
            case 'height': intended.height = shape.height = Number(value); break;
            default: putFill(shape, fill!); intended.fill = fill; break;
            }
        }
        // Text can resize a shape that fits its text, so a text change also
        // compares and puts back the shape's size and position.
        const aspects = new Set(values.keys());
        if (aspects.has('text')) for (const name of geometry) aspects.add(name);
        const step = { kind: 'shape', slide: target.slide, id: shape.id, aspects: [...aspects], before };
        try {
            await context.sync();
        } catch (error) {
            throw new AppliedError(message(error), { ...step, after: intended });
        }
        const undo = { ...step, after: await shapeState(context, shape, fill !== undefined) };
        const written = values.get('text');
        if (written !== undefined && undo.after.text !== String(written)) {
            throw new AppliedError(`The text of ${command.path} did not read back as written.`, undo);
        }
        if (fill && !tookFill(undo.after.fill, fill)) throw new AppliedError(`The fill of ${command.path} did not read back as written.`, undo);
        return { output: `Updated ${command.path}: ${[...values.keys()].join(', ')}`, undo };
    }
    case 'add': {
        if (command.parent === '/' && command.type === 'slide') {
            known(values, [], 'a new slide');
            slides.add();
            await context.sync();
            slides.load('items/id');
            await context.sync();
            const added = slides.items[slides.items.length - 1]!;
            const shapes = (await shapesOf(added)).length;
            return { output: `Added slide at /slide[${slides.items.length}]`, undo: { kind: 'delete-slide', id: added.id, shapes } };
        }
        const target = deckTarget(command.parent);
        if (target === null || target.shape !== undefined || !['shape', 'textbox'].includes(command.type ?? '')) unsupported('powerpoint', command);
        known(values, ['text', 'left', 'top', 'width', 'height', 'fill'], 'a new shape');
        const fill = values.has('fill') ? requestedFill(values.get('fill')!) : undefined;
        if (fill && !supported('PowerPointApi', '1.4')) unsupported('powerpoint', command);
        const slide = slideAt(target.slide);
        const text = String(values.get('text') ?? '');
        const shape = slide.shapes.addTextBox(text, {
            left: Number(values.get('left') ?? 50), top: Number(values.get('top') ?? 50),
            width: Number(values.get('width') ?? 300), height: Number(values.get('height') ?? 60),
        });
        shape.load('id');
        await context.sync();
        const undo = { kind: 'delete-shape', slide: target.slide, id: shape.id, written: text };
        if (fill) {
            // The shape exists before its fill is applied, so a fill Office
            // refuses still has the shape removed with the rest.
            putFill(shape, fill);
            try {
                await context.sync();
            } catch (error) {
                throw new AppliedError(message(error), undo);
            }
            if (!tookFill((await shapeState(context, shape, true)).fill, fill)) {
                throw new AppliedError(`The fill of the shape added to slide ${target.slide} did not read back as written.`, undo);
            }
        }
        const count = (await shapesOf(slide)).length;
        return { output: `Added shape at /slide[${target.slide}]/shape[${count}]`, undo };
    }
    case 'remove': {
        const target = deckTarget(command.path);
        if (target === null) unsupported('powerpoint', command);
        const slide = slideAt(target.slide);
        const shapes = await shapesOf(slide);
        const shape = target.shape === undefined ? undefined : shapes[target.shape - 1];
        if (target.shape !== undefined && !shape) throw new LiveCommandError(`Slide ${target.slide} has no shape ${target.shape}.`);
        // Office.js copies no single shape, so a removal is undone from a copy
        // of its whole slide, and a PowerPoint that cannot export one refuses it.
        if (!supported('PowerPointApi', '1.8') || typeof slide.exportAsBase64 !== 'function') {
            throw new LiveCommandError(`Removing a ${shape ? 'shape' : 'slide'} from an open presentation needs PowerPointApi 1.8 ` +
                '(PowerPoint 16.96 or later on a Mac, 2504 or later on Windows), so the removal can be undone. ' +
                'Close the presentation to change the saved file instead.');
        }
        const before = await slideShapes(context, slide);
        const design = await slideDesign(context, slide);
        const copy = slide.exportAsBase64();
        await context.sync();
        const key = keepSnapshot(copy.value);
        const record = { key, slide: target.slide, id: slide.id, before, design, count: slides.items.length };
        const commit = { kind: 'drop-snapshot', key };
        if (!shape) {
            const undo = { kind: 'insert-slide', ...record };
            slide.delete();
            try {
                await context.sync();
            } catch (error) {
                throw new AppliedError(message(error), undo);
            }
            return { output: `Removed ${command.path}`, undo, commit };
        }
        shape.delete();
        try {
            await context.sync();
        } catch (error) {
            throw new AppliedError(message(error), { kind: 'restore-slide', ...record, left: before.filter((_, i) => i !== target.shape! - 1) });
        }
        // What the removal left, which the undo checks the slide still holds.
        return { output: `Removed ${command.path}`, undo: { kind: 'restore-slide', ...record, left: await slideShapes(context, slide) }, commit };
    }
    case 'query': {
        const wanted = selector(command, ['slide', 'shape'], 'powerpoint');
        if (wanted.kind === 'slide') {
            if (wanted.name !== undefined) unsupported('powerpoint', command);
            return { output: { matches: slides.items.length, results: slides.items.map((_, i) => ({ path: `/slide[${i + 1}]`, type: 'slide' })) } };
        }
        const results: unknown[] = [];
        for (const [i, slide] of slides.items.entries()) {
            const shapes = await shapesOf(slide);
            const text = await texts(shapes);
            shapes.forEach((shape, j) => {
                if (selects(wanted, { type: 'shape', name: shape.name })) {
                    results.push({ path: `/slide[${i + 1}]/shape[${j + 1}]`, type: 'shape', name: shape.name, text: text[j] });
                }
            });
        }
        return { output: { matches: results.length, results } };
    }
    case 'view': {
        if (command.mode !== 'text' && command.mode !== 'outline') unsupported('powerpoint', command);
        const lines: string[] = [];
        const outline: unknown[] = [];
        for (const [i, slide] of slides.items.entries()) {
            const shapes = await shapesOf(slide);
            const text = await texts(shapes);
            outline.push({ path: `/slide[${i + 1}]`, shapes: shapes.map((shape, j) => ({ path: `/slide[${i + 1}]/shape[${j + 1}]`, name: shape.name })) });
            text.forEach((value, j) => { if (value) lines.push(`[/slide[${i + 1}]/shape[${j + 1}]] ${value}`); });
        }
        if (command.mode === 'outline') return { output: { app: 'powerpoint', slides: outline } };
        return { output: lines.join('\n').slice(0, viewLimit) };
    }
    }
    return unsupported('powerpoint', command);
}

async function deckUndo(context: PowerPoint.RequestContext, step: Undo, moved: MovedSlides) {
    if (step.kind === 'field') {
        await fieldUndo(await slideTargets(context), () => context.sync(), { ...step, id: moved.target(String(step.id)) });
        return;
    }
    const slides = context.presentation.slides;
    slides.load('items/id');
    await context.sync();
    const shapeText = async (shape: PowerPoint.Shape) => {
        const range = shape.textFrame.textRange;
        range.load('text');
        await context.sync();
        return range.text;
    };
    const shapeOn = (index: unknown, id: unknown) => {
        const slide = slides.items[Number(index) - 1];
        if (!slide) throw new LiveCommandError(`The deck has no slide ${index}.`);
        return slide.shapes.getItem(moved.shape(slide.id, String(id)));
    };
    switch (step.kind) {
    case 'shape': {
        const shape = shapeOn(step.slide, step.id);
        const aspects = step.aspects as string[];
        const before = step.before as ShapeState;
        const after = step.after as ShapeState;
        const withFill = aspects.includes('fill');
        const current = await shapeState(context, shape, withFill);
        // Each property the command wrote is restored only while it still
        // holds what the command left; one someone changed since is kept.
        const restored: string[] = [];
        let kept = false;
        if (aspects.includes('text')) {
            const state = found(current.text, after.text, before.text);
            kept ||= state === 'changed';
            if (state === 'written') {
                shape.textFrame.textRange.text = before.text;
                restored.push('text');
            }
        }
        for (const name of geometry) {
            if (!aspects.includes(name)) continue;
            const state = found(current[name], after[name], before[name], nearly);
            kept ||= state === 'changed';
            if (state === 'written') {
                shape[name] = before[name];
                restored.push(name);
            }
        }
        if (withFill) {
            const state = found(current.fill, after.fill, before.fill, sameFill);
            kept ||= state === 'changed';
            if (state === 'written') {
                putFill(shape, before.fill!);
                restored.push('fill');
            }
        }
        await context.sync();
        // An undo that reports success has put each property back.
        const now = restored.length ? await shapeState(context, shape, withFill) : current;
        const back = (name: string) => name === 'text' ? now.text === before.text
            : name === 'fill' ? sameFill(now.fill, before.fill) : nearly(now[name as typeof geometry[number]], before[name as typeof geometry[number]]);
        const missed = restored.filter((name) => !back(name));
        if (missed.length) throw new LiveCommandError(`Shape ${step.id} did not read back as it was before the transaction: ${missed.join(', ')}.`);
        if (kept) throw changedOutside(`Part of shape ${step.id}`);
        return;
    }
    case 'delete-slide': {
        const slide = slides.getItem(moved.slide(String(step.id)));
        slide.shapes.load('items');
        await context.sync();
        if (slide.shapes.items.length !== step.shapes) throw changedOutside('The added slide');
        slide.delete();
        break;
    }
    case 'delete-shape': {
        const shape = shapeOn(step.slide, step.id);
        if (await shapeText(shape) !== step.written) throw changedOutside('The added shape');
        shape.delete();
        break;
    }
    case 'insert-slide':
        await fromSnapshot(step.key, async (copy) => {
            // A slide still there was never removed.
            if (slides.items.some((slide) => slide.id === moved.slide(String(step.id)))) return;
            if (slides.items.length !== Number(step.count) - 1) throw changedOutside('The slides around the removed one');
            await putSlide(context, slides, copy(), Number(step.slide), step, moved, String(step.id));
        });
        return;
    case 'restore-slide':
        await fromSnapshot(step.key, async (copy) => {
            const id = moved.slide(String(step.id));
            const index = slides.items.findIndex((slide) => slide.id === id);
            if (index < 0) throw new LiveCommandError('The slide the transaction changed is gone.');
            const slide = slides.items[index]!;
            const now = await slideShapes(context, slide);
            // A slide that still holds the shape was never changed.
            if (sameShapes(now, step.before as ShapeEntry[])) return;
            if (!sameShapes(now, step.left as ShapeEntry[])) throw changedOutside(`Slide ${index + 1}`);
            await putSlide(context, slides, copy(), index + 1, step, moved, id, slide);
        });
        return;
    default: throw new LiveCommandError(`Unknown undo step ${step.kind}.`);
    }
    await context.sync();
}

// ─── Transactions ──────────────────────────────────────────────────────────

function message(error: unknown): string {
    return error instanceof Error ? error.message : String(error);
}

async function applyEach<C>(context: C, commands: OfficeCommand[], step: (context: C, command: OfficeCommand) => Promise<Step>,
    check: () => Promise<void>, maxBytes: number): Promise<OfficeReport> {
    const report: OfficeReport = { results: [], undo: [], commit: [] };
    for (const [index, command] of commands.entries()) {
        try {
            const done = await step(context, command);
            report.results.push({ index, success: true, output: done.output });
            if (done.undo !== undefined) report.undo.push(done.undo);
            if (done.commit !== undefined) report.commit.push(done.commit);
            if (encoder.encode(JSON.stringify(report)).length > maxBytes) {
                throw new LiveCommandError('The results exceed the size one reply can carry. Read less at a time.');
            }
            await check();
        } catch (error) {
            // A command that changed the document before failing is undone with the others.
            if (error instanceof AppliedError) report.undo.push(error.undo);
            report.results.splice(index);
            report.results.push({ index, success: false, error: message(error) });
            report.failed = index;
            report.message = message(error);
            // Nothing is kept for a transaction that will be rolled back.
            report.commit = [];
            return report;
        }
    }
    return report;
}

/** Apply commands in order; stop at the first that fails. */
export function applyOfficeCommands(app: OfficeApp, commands: OfficeCommand[], check: () => Promise<void> = async () => {},
    maxBytes = 512 * 1024): Promise<OfficeReport> {
    if (app === 'excel') return Excel.run((context) => applyEach(context, commands, excelStep, check, maxBytes));
    if (app === 'word') return Word.run((context) => applyEach(context, commands, wordStep, check, maxBytes));
    return PowerPoint.run((context) => applyEach(context, commands, deckStep, check, maxBytes));
}

/** Apply undo steps in the order given (the companion sends them newest first). */
export function undoOfficeCommands(app: OfficeApp, undo: Undo[]): Promise<void> {
    if (app === 'excel') return Excel.run(async (context) => { for (const step of undo) await excelUndo(context, step); });
    if (app === 'word') return Word.run(async (context) => { for (const step of undo) await wordUndo(context, step); });
    return PowerPoint.run(async (context) => {
        const moved = new MovedSlides();
        for (const step of undo) await deckUndo(context, step, moved);
    });
}

/** Remove what was kept to undo a transaction that succeeded. */
export async function commitOfficeCommands(app: OfficeApp, commit: Undo[]): Promise<void> {
    const sheets: Undo[] = [];
    for (const step of commit) {
        if (step.kind === 'drop-snapshot') snapshots.delete(String(step.key));
        else if (app === 'excel' && step.kind === 'drop-sheet') sheets.push(step);
        else throw new LiveCommandError(`Unknown cleanup ${step.kind}.`);
    }
    if (sheets.length === 0) return;
    await Excel.run(async (context) => {
        for (const step of sheets) context.workbook.worksheets.getItem(String(step.name)).delete();
        await context.sync();
    });
}

/** Save the open document. PowerPoint add-ins cannot save, so the companion does. */
export async function saveOfficeDocument(app: OfficeApp): Promise<void> {
    if (app === 'excel') {
        if (!supported('ExcelApi', '1.11')) throw new LiveCommandError('This Excel version cannot save from an add-in. Save the workbook in Excel.');
        await Excel.run(async (context) => { context.workbook.save(Excel.SaveBehavior.save); await context.sync(); });
        return;
    }
    if (app === 'word') {
        await Word.run(async (context) => { context.document.save(); await context.sync(); });
        return;
    }
    throw new LiveCommandError('PowerPoint cannot save from an add-in.');
}
