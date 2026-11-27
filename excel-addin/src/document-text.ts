import { matchesDocumentSelector, UnverifiedWrite, type BatchOutcome, type DocumentBatchCommand } from './excel.js';

export type DocumentApp = 'word' | 'powerpoint';
export type OfficeApp = 'excel' | DocumentApp;

export interface TextEdit { target: string; value: string }
export interface TextPreview { target: string; before: string; after: string }
export interface LiveTextRequest { app: DocumentApp; edits: TextEdit[]; preview?: boolean }
export interface TextSnapshot { name: string; id: string; value: string }

interface TextTarget {
    name: string;
    id: string;
    value(): string;
    set(value: string): void;
    load(): void;
    checkSource?(writable?: boolean): () => void;
}

interface TextBatchChange {
    name: string;
    id: string;
    original: string;
    current: string;
    pending?: string;
    touched: boolean;
}

const encoder = new TextEncoder();
const wordNamespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export const maxTextTargets = 64;

function validText(value: string) {
    return !/[\u0000-\u001f\ufffe\uffff]/.test(value) && encoder.encode(value).length <= 4096;
}

export function nameWordSelection(input: string, guard: () => Promise<void>): Promise<string> {
    const name = input.trim();
    if (!name || name.length > 64 || !validText(name)) {
        throw new Error('Enter a field name up to 64 characters.');
    }
    return Word.run(async (context) => {
        const body = context.document.body;
        const selection = context.document.getSelection().load('text');
        const location = selection.compareLocationWith(body.getRange('Content'));
        const parent = selection.parentContentControlOrNullObject.load('id');
        const existing = body.getContentControls().load('items/tag');
        const source = selection.getOoxml();
        await context.sync();

        const selectedText = selection.text;
        if (!selectedText.trim() || !validText(selectedText) ||
            !['Inside', 'InsideStart', 'InsideEnd', 'Equal'].includes(location.value)) {
            throw new Error('Select text within one paragraph in the document body.');
        }
        if (!parent.isNullObject) throw new Error('Select text outside an existing field.');
        if (existing.items.some((control) => control.tag === name)) {
            throw new Error(`The field name "${name}" is already in use.`);
        }
        const xml = new DOMParser().parseFromString(source.value, 'application/xml');
        const fragment = xml.getElementsByTagNameNS(wordNamespace, 'body').item(0);
        const structuredElements = ['sdt', 'fldSimple', 'fldChar', 'drawing', 'pict', 'object', 'hyperlink', 'ins', 'del'];
        if (!fragment || fragment.getElementsByTagNameNS(wordNamespace, 'p').length !== 1 ||
            structuredElements.some((element) => fragment.getElementsByTagNameNS(wordNamespace, element).length > 0)) {
            throw new Error('Select ordinary text within one paragraph.');
        }

        const current = context.document.getSelection().compareLocationWith(selection);
        selection.load('text');
        await context.sync();
        if (current.value !== 'Equal' || selection.text !== selectedText) throw new Error('The selection changed. Select the text again.');
        await guard();
        try {
            const control = selection.insertContentControl('PlainText');
            control.tag = name;
            control.title = name;
            control.load(['tag', 'title', 'text']);
            await context.sync();
            await guard();
            if (control.tag !== name || control.title !== name || control.text !== selectedText) {
                throw new Error('The field or its text did not verify.');
            }
            return name;
        } catch (error) {
            throw new UnverifiedWrite(`Inspect the selection before retrying. ${error instanceof Error ? error.message : String(error)}`);
        }
    });
}

async function wordTargets(context: Word.RequestContext, transactional: boolean): Promise<TextTarget[]> {
    const controls = context.document.body.getContentControls();
    controls.load(['items/id', 'items/tag', 'items/type', 'items/text',
        'items/placeholderText', 'items/cannotEdit', 'items/removeWhenEdited']);
    await context.sync();
    return uniqueTargets(controls.items.map((control) => control.tag), controls.items.flatMap((control) => {
        const plain = ['PlainText', 'PlainTextInline', 'PlainTextParagraph'].includes(control.type);
        if (!plain || control.cannotEdit || control.removeWhenEdited) return [];
        const name = control.tag;
        let showingPlaceholder: boolean | undefined;
        return [{
            name,
            id: String(control.id),
            value: () => {
                if (control.tag !== name || control.cannotEdit || control.removeWhenEdited) {
                    throw new Error(`Text target "${name}" changed identity or became unavailable.`);
                }
                return (showingPlaceholder ?? control.text === control.placeholderText) ? '' : control.text;
            },
            set: (value) => {
                control.insertText(value, 'Replace');
                showingPlaceholder = undefined;
            },
            load: () => { control.load(['text', 'tag', 'cannotEdit', 'removeWhenEdited']); },
            checkSource: (writable = true) => {
                if (writable && transactional) context.document.load('changeTrackingMode');
                const source = control.getOoxml();
                return () => {
                    if (writable && transactional && context.document.changeTrackingMode !== 'Off') {
                        throw new Error('Live text batches require Track Changes to be off.');
                    }
                    const document = new DOMParser().parseFromString(source.value, 'application/xml');
                    const properties = Array.from(document.getElementsByTagNameNS(wordNamespace, 'sdtPr'));
                    const owner = properties.find((props) => Array.from(props.children).some((field) =>
                        field.localName === 'tag' && field.getAttributeNS(wordNamespace, 'val') === control.tag));
                    if (!owner || writable && Array.from(owner.children).some((field) =>
                        field.localName === 'dataBinding' || field.localName === 'temporary')) {
                        throw new Error(`Text target "${control.tag}" must be a standalone, unbound content control.`);
                    }
                    showingPlaceholder = Array.from(owner.children).some((field) => field.localName === 'showingPlcHdr');
                };
            },
        }];
    }));
}

async function slideTargets(context: PowerPoint.RequestContext): Promise<TextTarget[]> {
    const slides = context.presentation.slides.load('items/id');
    await context.sync();
    const collections = slides.items.map((slide) => ({
        slide, shapes: slide.shapes.load(['items/name', 'items/type', 'items/id']),
    }));
    await context.sync();
    const shapes = collections.flatMap(({ slide, shapes }) => shapes.items.map((shape) => ({ slide, shape })));
    const candidates = shapes.filter(({ shape }) => ['TextBox', 'GeometricShape', 'Placeholder'].includes(shape.type));
    const frames = candidates.map(({ slide, shape }) => ({ slide, shape, frame: shape.textFrame.load('hasText') }));
    await context.sync();
    const targets = frames.flatMap(({ slide, shape, frame }) => {
        if (!frame.hasText && shape.type !== 'TextBox') return [];
        const name = shape.name;
        const range = frame.textRange.load('text');
        return [{
            name,
            id: slide.id + ':' + shape.id,
            value: () => {
                if (shape.name !== name) throw new Error(`Text target "${name}" was renamed.`);
                return range.text;
            },
            set: (value: string) => { range.text = value; },
            load: () => { shape.load('name'); range.load('text'); },
        }];
    });
    await context.sync();
    return uniqueTargets(shapes.map(({ shape }) => shape.name), targets);
}

function uniqueTargets(names: string[], available: TextTarget[]) {
    const counts = new Map<string, number>();
    for (const name of names) counts.set(name, (counts.get(name) ?? 0) + 1);
    return available.filter((target) => target.name.trim() && counts.get(target.name) === 1 &&
        validText(target.name) && validText(target.value()));
}

function withTargets<T>(app: DocumentApp, use: (targets: TextTarget[], sync: () => Promise<unknown>) => Promise<T>, transactional = false) {
    if (app === 'word') {
        return Word.run(async (context) => use(await wordTargets(context, transactional), () => context.sync()));
    }
    return PowerPoint.run(async (context) => use(await slideTargets(context), () => context.sync()));
}

export function readTextTargets(app: DocumentApp): Promise<TextSnapshot[]> {
    return withTargets(app, async (targets) => targets.map(({ name, id, value }) => ({ name, id, value: value() })));
}

function targetName(command: DocumentBatchCommand): string | undefined {
    if (command.command !== 'set' && (command.command !== 'get' || !command.path || command.path === '/')) return;
    if (!command.path?.startsWith('/fields/')) throw new Error('Choose a named text path under /fields/.');
    return decodeURIComponent(command.path.slice('/fields/'.length));
}

function textOverview(app: DocumentApp, command: DocumentBatchCommand, targets: TextTarget[]) {
    const type = app === 'word' ? 'field' : 'shape';
    const entries = targets.map((target) => ({
        type, name: target.name, path: `/fields/${encodeURIComponent(target.name)}`,
        ...(command.command === 'view' && command.mode === 'text' ? { text: target.value() } : {}),
    }));
    if (command.command === 'query') {
        return { matches: entries.filter((entry) => matchesDocumentSelector(command.selector, entry)) };
    }
    return { app, targets: entries };
}

async function loadText(target: TextTarget, sync: () => Promise<unknown>, guard: () => Promise<void>, writable: boolean) {
    target.load();
    const check = target.checkSource?.(writable);
    await sync();
    check?.();
    await guard();
    return target.value();
}

async function finishTextChanges(app: DocumentApp, changes: TextBatchChange[], guard: () => Promise<void>, restore: boolean) {
    return withTargets(app, async (targets, sync) => {
        const byName = new Map(targets.map((target) => [target.name, target]));
        let complete = true;
        for (const change of changes) {
            const target = byName.get(change.name);
            if (!target || target.id !== change.id) {
                complete = false;
                continue;
            }
            try {
                const current = await loadText(target, sync, guard, true);
                const want = restore ? change.original : change.current;
                if (current === want) continue;
                if (!restore || current !== change.current && current !== change.pending) {
                    complete = false;
                    continue;
                }
                target.set(want);
                if (await loadText(target, sync, guard, true) !== want) complete = false;
            } catch (error) {
                if (!restore) throw error;
                complete = false;
            }
        }
        return complete;
    }, true);
}

export async function documentTextBatch(app: DocumentApp, commands: DocumentBatchCommand[], guard: () => Promise<void>, maxBytes: number): Promise<BatchOutcome> {
    const changes = new Map<string, TextBatchChange>();
    let step = 0;
    try {
        const results = await withTargets(app, async (targets, sync) => {
            const names = new Map(targets.map((target) => [target.name, target]));
            const plan = [];
            const checks = [];
            for (const [index, command] of commands.entries()) {
                step = index + 1;
                const name = targetName(command);
                const target = name === undefined ? undefined : names.get(name);
                if (name !== undefined && !target) throw new Error(`Named text "${name}" is missing or ambiguous.`);
                if (target && command.command === 'set' && !changes.has(target.name)) {
                    const value = target.value();
                    changes.set(target.name, { name: target.name, id: target.id, original: value, current: value, touched: false });
                    const check = target.checkSource?.();
                    if (check) checks.push({ step, target, check });
                }
                plan.push({ command, target });
            }
            if (checks.length) {
                await sync();
                for (const entry of checks) {
                    step = entry.step;
                    entry.check();
                    const change = changes.get(entry.target.name)!;
                    change.original = change.current = entry.target.value();
                }
            }
            await guard();
            const results: unknown[] = [];
            for (const [index, { command, target }] of plan.entries()) {
                step = index + 1;
                if (!target) {
                    results.push(textOverview(app, command, targets));
                } else if (command.command === 'get') {
                    const text = await loadText(target, sync, guard, changes.has(target.name));
                    results.push({ path: command.path, name: target.name, text });
                } else if (command.command === 'set') {
                    const change = changes.get(target.name)!;
                    const before = await loadText(target, sync, guard, true);
                    if (before !== change.current) throw new Error(`"${target.name}" changed outside the batch.`);
                    const text = command.props[0].value!;
                    if (text !== before) {
                        change.pending = text;
                        change.touched = true;
                        target.set(text);
                        if (await loadText(target, sync, guard, true) !== text) {
                            throw new Error(`The updated text of "${target.name}" did not verify.`);
                        }
                        change.current = text;
                        delete change.pending;
                    }
                    results.push({ path: command.path, name: target.name, text });
                }
                if (encoder.encode(JSON.stringify(results)).length > maxBytes) {
                    throw new Error('The batch result exceeds the response size limit.');
                }
            }
            return results;
        }, true);
        if (changes.size && !await finishTextChanges(app, [...changes.values()], guard, false)) {
            throw new Error('A named text target changed before the batch could be verified.');
        }
        return { status: 'verified', results };
    } catch (error) {
        const message = error instanceof Error ? error.message : String(error);
        const touched = [...changes.values()].filter((change) => change.touched);
        if (!touched.length) return { status: 'failed', failed_step: step || undefined, message };
        try {
            if (await finishTextChanges(app, touched, guard, true)) {
                return { status: 'rolled_back', failed_step: step || undefined, message };
            }
        } catch {
            // A lost document or failed Office request prevents verified rollback.
        }
        return { status: 'unconfirmed', failed_step: step || undefined, message: `${message} Some text could not be safely restored.` };
    }
}

export function applyLiveText(app: DocumentApp, request: LiveTextRequest, guard: () => Promise<void>, maxResultBytes: number) {
    if (request.app !== app || request.edits.length === 0 || request.edits.length > maxTextTargets ||
        new Set(request.edits.map((edit) => edit.target)).size !== request.edits.length ||
        request.edits.some((edit) => !validText(edit.value))) {
        throw new Error('Choose unique single-line text edits for this Office app.');
    }
    return withTargets(app, async (targets, sync) => {
        const names = new Map(targets.map((target) => [target.name, target]));
        const plan = request.edits.map((edit) => {
            const target = names.get(edit.target);
            if (!target) throw new Error(`Text target "${edit.target}" is missing, ambiguous, locked, or needs single-paragraph text.`);
            return { target, change: { target: edit.target, before: target.value(), after: edit.value } };
        });
        const changes = plan.map(({ change }) => change);
        if (encoder.encode(JSON.stringify(changes)).length > maxResultBytes) {
            throw new Error('The text result exceeds the connection limit. Choose fewer targets.');
        }
        const checks = plan.flatMap(({ target }) => target.checkSource ? [target.checkSource()] : []);
        if (checks.length) {
            await sync();
            for (const check of checks) check();
        }
        await guard();
        if (!request.preview) {
            try {
                for (const { target, change } of plan) {
                    if (change.before !== change.after) target.set(change.after);
                    target.load();
                }
                await sync();
                await guard();
                if (plan.some(({ target, change }) => target.value() !== change.after)) {
                    throw new Error('The saved values differ from their intended text.');
                }
            } catch (error) {
                throw new UnverifiedWrite(`Inspect the document before retrying. ${error instanceof Error ? error.message : String(error)}`);
            }
        }
        return changes;
    });
}
