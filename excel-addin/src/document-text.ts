import { UnverifiedWrite } from './excel.js';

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
    checkSource?(): () => void;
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

async function wordTargets(context: Word.RequestContext): Promise<TextTarget[]> {
    const controls = context.document.body.getContentControls();
    controls.load(['items/id', 'items/tag', 'items/type', 'items/text',
        'items/placeholderText', 'items/cannotEdit', 'items/removeWhenEdited']);
    await context.sync();
    return uniqueTargets(controls.items.map((control) => control.tag), controls.items.flatMap((control) => {
        const plain = ['PlainText', 'PlainTextInline', 'PlainTextParagraph'].includes(control.type);
        if (!plain || control.cannotEdit || control.removeWhenEdited) return [];
        return [{
            name: control.tag,
            id: String(control.id),
            value: () => control.text === control.placeholderText ? '' : control.text,
            set: (value) => { control.insertText(value, 'Replace'); },
            load: () => { control.load('text'); },
            checkSource: () => {
                const source = control.getOoxml();
                return () => {
                    const document = new DOMParser().parseFromString(source.value, 'application/xml');
                    const properties = Array.from(document.getElementsByTagNameNS(wordNamespace, 'sdtPr'));
                    const owner = properties.find((props) => Array.from(props.children).some((field) =>
                        field.localName === 'tag' && field.getAttributeNS(wordNamespace, 'val') === control.tag));
                    if (!owner || Array.from(owner.children).some((field) =>
                        field.localName === 'dataBinding' || field.localName === 'temporary')) {
                        throw new Error(`Text target "${control.tag}" must be a standalone, unbound content control.`);
                    }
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
        const range = frame.textRange.load('text');
        return [{
            name: shape.name,
            id: slide.id + ':' + shape.id,
            value: () => range.text,
            set: (value: string) => { range.text = value; },
            load: () => { range.load('text'); },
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

function withTargets<T>(app: DocumentApp, use: (targets: TextTarget[], sync: () => Promise<unknown>) => Promise<T>) {
    if (app === 'word') {
        return Word.run(async (context) => use(await wordTargets(context), () => context.sync()));
    }
    return PowerPoint.run(async (context) => use(await slideTargets(context), () => context.sync()));
}

export function readTextTargets(app: DocumentApp): Promise<TextSnapshot[]> {
    return withTargets(app, async (targets) => targets.map(({ name, id, value }) => ({ name, id, value: value() })));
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
