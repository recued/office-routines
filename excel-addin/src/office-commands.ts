import type { OfficeApp } from './document-text.js';

// Live document commands: the command set ofrt runs on saved files through
// OfficeCLI, applied to the open document through Office.js. The companion
// owns the transaction: this module applies commands in order, reports how to
// undo each one it applied, applies undo steps the companion sends back, and
// removes what it kept for undoing once the companion commits.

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

const viewLimit = 200_000;

export class LiveCommandError extends Error {}

function propValue(prop: OfficeProp): string | number | boolean {
    if (prop.number !== undefined) return prop.number;
    if (prop.boolean !== undefined) return prop.boolean;
    if (prop.value !== undefined) return prop.value;
    throw new LiveCommandError(`Property ${prop.name} has no value.`);
}

function props(command: OfficeCommand): Map<string, string | number | boolean> {
    return new Map((command.props ?? []).map((prop) => [prop.name.toLowerCase(), propValue(prop)]));
}

function unsupported(app: OfficeApp, command: OfficeCommand): never {
    const where = { excel: 'Excel', word: 'Word', powerpoint: 'PowerPoint' }[app];
    throw new LiveCommandError(`${command.command} ${command.path ?? command.parent ?? ''} is not available for a document open in ${where}. ` +
        'Close the document to change the saved file instead.');
}

function supported(set: string, version: string): boolean {
    return Office.context.requirements.isSetSupported(set, version);
}

// ─── Excel ─────────────────────────────────────────────────────────────────

const excelAddress = /^[A-Z]{1,3}[0-9]{1,7}(?::[A-Z]{1,3}[0-9]{1,7})?$/;
type ExcelTarget = { kind: 'root' } | { kind: 'sheet'; sheet: string } |
    { kind: 'range'; sheet: string; address: string } | { kind: 'row'; sheet: string; row: number };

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
            sheets.load('items/name,items/position');
            await context.sync();
            return { output: { path: '/', type: 'workbook', children: sheets.items.map((item) => ({ path: `/${item.name}`, type: 'sheet' })) } };
        }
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
        const range = sheet.getRange(target.address);
        range.load('address,values,formulas,numberFormat,text,rowCount,columnCount');
        range.format.font.load('bold,italic,color');
        range.format.fill.load('color');
        await context.sync();
        if (command.command === 'get') {
            const single = range.rowCount === 1 && range.columnCount === 1;
            return { output: { path: command.path, type: single ? 'cell' : 'range', text: single ? range.text[0]![0] : undefined,
                values: range.values, formulas: range.formulas, numberFormat: range.numberFormat } };
        }
        const undo = { kind: 'range', sheet: target.sheet, address: target.address, formulas: range.formulas, numberFormat: range.numberFormat,
            bold: range.format.font.bold, italic: range.format.font.italic, color: range.format.font.color, fill: range.format.fill.color };
        if (command.command === 'remove') {
            range.clear(Excel.ClearApplyTo.contents);
            await context.sync();
            return { output: `Removed ${command.path}`, undo };
        }
        const fill = <T>(value: T) => Array.from({ length: range.rowCount }, () => Array.from({ length: range.columnCount }, () => value));
        for (const [name, value] of values) {
            switch (name) {
            case 'value': range.values = fill(value); break;
            case 'formula': range.formulas = fill(String(value).startsWith('=') ? String(value) : `=${value}`); break;
            case 'numberformat': range.numberFormat = fill(String(value)); break;
            case 'bold': range.format.font.bold = value === true || value === 'true'; break;
            case 'italic': range.format.font.italic = value === true || value === 'true'; break;
            case 'color': case 'fontcolor': range.format.font.color = String(value); break;
            case 'fill': case 'fillcolor': range.format.fill.color = String(value); break;
            default: throw new LiveCommandError(`Property ${name} cannot be set on a range in an open workbook.`);
            }
        }
        await context.sync();
        return { output: `Updated ${command.path}: ${[...values.keys()].join(', ')}`, undo };
    }
    case 'add': {
        const parent = excelTarget(command.parent);
        if (parent.kind === 'root' && command.type === 'sheet') {
            const name = values.get('name');
            const sheet = sheets.add(name === undefined ? undefined : String(name));
            sheet.load('name');
            await context.sync();
            return { output: `Added sheet at /${sheet.name}`, undo: { kind: 'delete-sheet', name: sheet.name } };
        }
        if (parent.kind === 'sheet' && command.type === 'row') {
            const row = (command.index ?? 0) + 1;
            context.workbook.worksheets.getItem(parent.sheet).getRange(`${row}:${row}`).insert(Excel.InsertShiftDirection.down);
            await context.sync();
            return { output: `Added row at /${parent.sheet}/row[${row}]`, undo: { kind: 'delete-row', sheet: parent.sheet, row } };
        }
        return unsupported('excel', command);
    }
    case 'move':
    case 'swap': {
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
        if (command.selector !== 'sheet') unsupported('excel', command);
        sheets.load('items/name');
        await context.sync();
        return { output: { matches: sheets.items.length, results: sheets.items.map((item) => ({ path: `/${item.name}`, type: 'sheet' })) } };
    }
    case 'view': {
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

async function excelUndo(context: Excel.RequestContext, step: Undo) {
    const sheets = context.workbook.worksheets;
    switch (step.kind) {
    case 'range': {
        const range = sheets.getItem(String(step.sheet)).getRange(String(step.address));
        range.formulas = step.formulas as string[][];
        range.numberFormat = step.numberFormat as string[][];
        if (step.bold !== null) range.format.font.bold = step.bold as boolean;
        if (step.italic !== null) range.format.font.italic = step.italic as boolean;
        if (step.color !== null) range.format.font.color = String(step.color);
        if (step.fill === null || step.fill === '#FFFFFF') range.format.fill.clear(); else range.format.fill.color = String(step.fill);
        break;
    }
    case 'delete-sheet': sheets.getItem(String(step.name)).delete(); break;
    case 'delete-row': sheets.getItem(String(step.sheet)).getRange(`${step.row}:${step.row}`).delete(Excel.DeleteShiftDirection.up); break;
    case 'insert-row': {
        const sheet = sheets.getItem(String(step.sheet));
        sheet.getRange(`${step.row}:${step.row}`).insert(Excel.InsertShiftDirection.down);
        const saved = step.saved as { address: string; formulas: unknown[][] } | null;
        if (saved) sheet.getRange(saved.address).formulas = saved.formulas;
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

// ─── Word ──────────────────────────────────────────────────────────────────

function wordParagraph(path: string | undefined): number | null {
    if (path === '/body') return null;
    const match = /^\/body\/p\[(\d+)\]$/.exec(path ?? '');
    if (!match || Number(match[1]) < 1) throw new LiveCommandError(`${path} is not a paragraph path such as /body/p[1].`);
    return Number(match[1]);
}

async function wordStep(context: Word.RequestContext, command: OfficeCommand): Promise<Step> {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load('items/text,items/style');
    await context.sync();
    const at = (index: number) => {
        const paragraph = paragraphs.items[index - 1];
        if (!paragraph) throw new LiveCommandError(`The document has no paragraph ${index}.`);
        return paragraph;
    };
    const values = props(command);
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
        const undo = { kind: 'paragraph', index, text: paragraph.text, style: paragraph.style };
        for (const [name, value] of values) {
            if (name === 'text') paragraph.insertText(String(value), Word.InsertLocation.replace);
            else if (name === 'style') paragraph.style = String(value);
            else throw new LiveCommandError(`Property ${name} cannot be set on a paragraph in an open document.`);
        }
        await context.sync();
        return { output: `Updated ${command.path}: ${[...values.keys()].join(', ')}`, undo };
    }
    case 'add': {
        if (command.parent !== '/body' || (command.type ?? 'paragraph') !== 'paragraph') unsupported('word', command);
        const text = String(values.get('text') ?? '');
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
        return { output: `Added paragraph at /body/p[${index}]`, undo: { kind: 'delete-paragraph', index } };
    }
    case 'remove': {
        const index = wordParagraph(command.path);
        if (index === null) unsupported('word', command);
        const paragraph = at(index);
        const undo = { kind: 'insert-paragraph', index, text: paragraph.text, style: paragraph.style };
        paragraph.delete();
        await context.sync();
        return { output: `Removed ${command.path}`, undo };
    }
    case 'query': {
        if (command.selector !== 'paragraph') unsupported('word', command);
        return { output: { matches: paragraphs.items.length, results: paragraphs.items.map((p, i) => ({ path: `/body/p[${i + 1}]`, type: 'paragraph', text: p.text })) } };
    }
    case 'view': {
        if (command.mode !== 'text') unsupported('word', command);
        return { output: paragraphs.items.map((p, i) => `[/body/p[${i + 1}]] ${p.text}`).join('\n').slice(0, viewLimit) };
    }
    }
    return unsupported('word', command);
}

async function wordUndo(context: Word.RequestContext, step: Undo) {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load('items');
    await context.sync();
    const index = Number(step.index);
    const paragraph = paragraphs.items[index - 1];
    switch (step.kind) {
    case 'paragraph':
        if (!paragraph) throw new LiveCommandError(`Paragraph ${index} is gone.`);
        paragraph.insertText(String(step.text), Word.InsertLocation.replace);
        paragraph.style = String(step.style);
        break;
    case 'delete-paragraph':
        if (!paragraph) throw new LiveCommandError(`Paragraph ${index} is gone.`);
        paragraph.delete();
        break;
    case 'insert-paragraph': {
        const restored = paragraph
            ? paragraph.insertParagraph(String(step.text), Word.InsertLocation.before)
            : context.document.body.insertParagraph(String(step.text), Word.InsertLocation.end);
        restored.style = String(step.style);
        break;
    }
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

async function deckStep(context: PowerPoint.RequestContext, command: OfficeCommand): Promise<Step> {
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
    const texts = async (shapes: PowerPoint.Shape[]) => {
        const frames = shapes.map((shape) => {
            const range = shape.textFrame.textRange;
            range.load('text');
            return range;
        });
        await context.sync().catch(() => undefined);
        return frames.map((range) => { try { return range.text; } catch { return ''; } });
    };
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
            left: shape.left, top: shape.top, width: shape.width, height: shape.height } };
    }
    case 'set': {
        const target = deckTarget(command.path);
        if (target?.shape === undefined) unsupported('powerpoint', command);
        const shapes = await shapesOf(slideAt(target.slide));
        const shape = shapes[target.shape - 1];
        if (!shape) throw new LiveCommandError(`Slide ${target.slide} has no shape ${target.shape}.`);
        const [text] = await texts([shape]);
        const undo = { kind: 'shape', slide: target.slide, id: shape.id, text, left: shape.left, top: shape.top, width: shape.width, height: shape.height };
        for (const [name, value] of values) {
            switch (name) {
            case 'text': shape.textFrame.textRange.text = String(value); break;
            case 'left': shape.left = Number(value); break;
            case 'top': shape.top = Number(value); break;
            case 'width': shape.width = Number(value); break;
            case 'height': shape.height = Number(value); break;
            case 'fill': shape.fill.setSolidColor(String(value)); break;
            default: throw new LiveCommandError(`Property ${name} cannot be set on a shape in an open deck.`);
            }
        }
        await context.sync();
        return { output: `Updated ${command.path}: ${[...values.keys()].join(', ')}`, undo };
    }
    case 'add': {
        if (command.parent === '/' && command.type === 'slide') {
            slides.add();
            await context.sync();
            slides.load('items/id');
            await context.sync();
            const added = slides.items[slides.items.length - 1]!;
            return { output: `Added slide at /slide[${slides.items.length}]`, undo: { kind: 'delete-slide', id: added.id } };
        }
        const target = deckTarget(command.parent);
        if (target === null || target.shape !== undefined || !['shape', 'textbox'].includes(command.type ?? '')) unsupported('powerpoint', command);
        const slide = slideAt(target.slide);
        const shape = slide.shapes.addTextBox(String(values.get('text') ?? ''), {
            left: Number(values.get('left') ?? 50), top: Number(values.get('top') ?? 50),
            width: Number(values.get('width') ?? 300), height: Number(values.get('height') ?? 60),
        });
        shape.load('id');
        await context.sync();
        const count = (await shapesOf(slide)).length;
        return { output: `Added shape at /slide[${target.slide}]/shape[${count}]`, undo: { kind: 'delete-shape', slide: target.slide, id: shape.id } };
    }
    case 'remove': {
        const target = deckTarget(command.path);
        if (target === null) unsupported('powerpoint', command);
        const slide = slideAt(target.slide);
        if (target.shape === undefined) {
            const exportable = slide as unknown as { exportAsBase64?: () => OfficeExtension.ClientResult<string> };
            if (!supported('PowerPointApi', '1.8') || !exportable.exportAsBase64) unsupported('powerpoint', command);
            const saved = exportable.exportAsBase64();
            const previous = target.slide > 1 ? slides.items[target.slide - 2]!.id : undefined;
            await context.sync();
            slide.delete();
            await context.sync();
            return { output: `Removed ${command.path}`, undo: { kind: 'insert-slide', base64: saved.value, after: previous } };
        }
        const shapes = await shapesOf(slide);
        const shape = shapes[target.shape - 1];
        if (!shape) throw new LiveCommandError(`Slide ${target.slide} has no shape ${target.shape}.`);
        const [text] = await texts([shape]);
        const undo = { kind: 'insert-shape', slide: target.slide, text, left: shape.left, top: shape.top, width: shape.width, height: shape.height };
        shape.delete();
        await context.sync();
        return { output: `Removed ${command.path}`, undo };
    }
    case 'query': {
        if (command.selector === 'slide') {
            return { output: { matches: slides.items.length, results: slides.items.map((_, i) => ({ path: `/slide[${i + 1}]`, type: 'slide' })) } };
        }
        if (command.selector !== 'shape') unsupported('powerpoint', command);
        const results: unknown[] = [];
        for (const [i, slide] of slides.items.entries()) {
            const shapes = await shapesOf(slide);
            const text = await texts(shapes);
            shapes.forEach((shape, j) => results.push({ path: `/slide[${i + 1}]/shape[${j + 1}]`, type: shape.type, text: text[j] }));
        }
        return { output: { matches: results.length, results } };
    }
    case 'view': {
        if (command.mode !== 'text') unsupported('powerpoint', command);
        const lines: string[] = [];
        for (const [i, slide] of slides.items.entries()) {
            const text = await texts(await shapesOf(slide));
            text.forEach((value, j) => { if (value) lines.push(`[/slide[${i + 1}]/shape[${j + 1}]] ${value}`); });
        }
        return { output: lines.join('\n').slice(0, viewLimit) };
    }
    }
    return unsupported('powerpoint', command);
}

async function deckUndo(context: PowerPoint.RequestContext, step: Undo) {
    const slides = context.presentation.slides;
    slides.load('items/id');
    await context.sync();
    switch (step.kind) {
    case 'shape': {
        const shape = slides.items[Number(step.slide) - 1]!.shapes.getItem(String(step.id));
        shape.textFrame.textRange.text = String(step.text ?? '');
        shape.left = Number(step.left);
        shape.top = Number(step.top);
        shape.width = Number(step.width);
        shape.height = Number(step.height);
        break;
    }
    case 'delete-slide': slides.getItem(String(step.id)).delete(); break;
    case 'delete-shape': slides.items[Number(step.slide) - 1]!.shapes.getItem(String(step.id)).delete(); break;
    case 'insert-shape':
        slides.items[Number(step.slide) - 1]!.shapes.addTextBox(String(step.text ?? ''), {
            left: Number(step.left), top: Number(step.top), width: Number(step.width), height: Number(step.height) });
        break;
    case 'insert-slide':
        context.presentation.insertSlidesFromBase64(String(step.base64), step.after === undefined ? {} : { targetSlideId: String(step.after) });
        break;
    default: throw new LiveCommandError(`Unknown undo step ${step.kind}.`);
    }
    await context.sync();
}

// ─── Transactions ──────────────────────────────────────────────────────────

function message(error: unknown): string {
    return error instanceof Error ? error.message : String(error);
}

async function applyEach<C>(context: C, commands: OfficeCommand[], step: (context: C, command: OfficeCommand) => Promise<Step>,
    check: () => Promise<void>): Promise<OfficeReport> {
    const report: OfficeReport = { results: [], undo: [], commit: [] };
    for (const [index, command] of commands.entries()) {
        try {
            const done = await step(context, command);
            report.results.push({ index, success: true, output: done.output });
            if (done.undo !== undefined) report.undo.push(done.undo);
            if (done.commit !== undefined) report.commit.push(done.commit);
        } catch (error) {
            report.results.push({ index, success: false, error: message(error) });
            report.failed = index;
            report.message = message(error);
            // Nothing is kept for a transaction that will be rolled back.
            report.commit = [];
            return report;
        }
        await check();
    }
    return report;
}

/** Apply commands in order; stop at the first that fails. */
export function applyOfficeCommands(app: OfficeApp, commands: OfficeCommand[], check: () => Promise<void> = async () => {}): Promise<OfficeReport> {
    if (app === 'excel') return Excel.run((context) => applyEach(context, commands, excelStep, check));
    if (app === 'word') return Word.run((context) => applyEach(context, commands, wordStep, check));
    return PowerPoint.run((context) => applyEach(context, commands, deckStep, check));
}

/** Apply undo steps in the order given (the companion sends them newest first). */
export function undoOfficeCommands(app: OfficeApp, undo: Undo[]): Promise<void> {
    if (app === 'excel') return Excel.run(async (context) => { for (const step of undo) await excelUndo(context, step); });
    if (app === 'word') return Word.run(async (context) => { for (const step of undo) await wordUndo(context, step); });
    return PowerPoint.run(async (context) => { for (const step of undo) await deckUndo(context, step); });
}

/** Remove what was kept to undo a transaction that succeeded. */
export function commitOfficeCommands(app: OfficeApp, commit: Undo[]): Promise<void> {
    if (app !== 'excel' || commit.length === 0) return Promise.resolve();
    return Excel.run(async (context) => {
        for (const step of commit) {
            if (step.kind !== 'drop-sheet') throw new LiveCommandError(`Unknown cleanup ${step.kind}.`);
            context.workbook.worksheets.getItem(String(step.name)).delete();
        }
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
