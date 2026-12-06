import {
    amountSelection, goToReviewCell, liveAmounts, reviewLocations, updateReviewMarks,
    type AmountInputs, type AmountJob, type AmountReview, type AmountSource,
} from './amount-review.js';

export type WorkbookRequest = <T>(request: Record<string, unknown>) => Promise<T>;
type Mode = 'amounts' | 'fill' | 'refresh' | 'template';
type WorksheetSource = { sheet?: string; table?: string };
type ValueType = 'text' | 'integer' | 'decimal' | 'date' | 'boolean';
type Mapping = { source: string; target: string; type: ValueType; scale?: number };
interface ReportDraft {
    version: 1;
    kind: 'table_report';
    mode: Exclude<Mode, 'amounts'>;
    inputs: string;
    workbook_input?: WorksheetSource;
    table: string;
    key?: Mapping;
    values: Mapping[];
}
interface ReportInputs {
    headers: string[];
    tables: { name: string; sheet: string; columns: string[]; calculated?: string[] }[];
    source_choices?: { title: string; selection: WorksheetSource }[];
    source_issue?: string;
}
interface ReportPreview {
    input_rows: number;
    matched_rows: number;
    result_rows?: number;
    changed_cells: number;
    unmatched: unknown[];
    changes: { sheet: string; cell: string; before: string; after: string }[];
}
type CopyReceipt = { output: string; rows: number };

const types: [ValueType, string][] = [
    ['text', 'Text'], ['integer', 'Whole number'], ['decimal', 'Decimal (2 places)'],
    ['date', 'Date'], ['boolean', 'True or false'],
];

function counted(count: number, unit: string) {
    return `${count} ${unit}${count === 1 ? '' : 's'}`;
}

function node<T extends HTMLElement>(root: ParentNode, selector: string) {
    return root.querySelector<T>(selector)!;
}

export function options(select: HTMLSelectElement, values: [string, string][], selected = '') {
    select.replaceChildren(...values.map(([value, title]) => {
        const option = document.createElement('option');
        option.value = value;
        option.textContent = title;
        return option;
    }));
    if (values.some(([value]) => value === selected)) select.value = selected;
}

export function names(values: string[]): [string, string][] {
    return values.map((value) => [value, value]);
}

export function label(text: string, input: HTMLElement) {
    const result = document.createElement('label');
    result.className = 'field';
    result.append(text, input);
    return result;
}

function mapping(source: string, target: string, type: ValueType, previous?: Mapping): Mapping {
    return { source, target, type, scale: type === 'decimal' ? previous?.scale ?? 2 : undefined };
}

class CompareSide {
    readonly path: HTMLInputElement;
    readonly sheet: HTMLInputElement;
    readonly column: HTMLInputElement;
    readonly first: HTMLInputElement;
    readonly last: HTMLInputElement;
    readonly pick: HTMLButtonElement;
    readonly selection: HTMLButtonElement;
    readonly details: HTMLDetailsElement;
    private sheetNames: HTMLDataListElement;
    private file: HTMLElement;
    private summary: HTMLElement;

    constructor(parent: HTMLElement, template: HTMLTemplateElement, title: string, index: number) {
        const copy = template.content.cloneNode(true) as DocumentFragment;
        node(copy, 'legend').textContent = title;
        this.path = node(copy, '[data-source-path]');
        this.sheet = node(copy, '[data-source-sheet]');
        this.column = node(copy, '[data-source-column]');
        this.first = node(copy, '[data-first-row]');
        this.last = node(copy, '[data-last-row]');
        this.pick = node(copy, '[data-pick-workbook]');
        this.selection = node(copy, '[data-use-selection]');
        this.details = node(copy, 'details');
        this.file = node(copy, '[data-source-file]');
        this.summary = node(copy, '[data-source-summary]');
        this.sheetNames = node(copy, '[data-sheet-names]');
        this.sheetNames.id = 'amount-sheets-' + index;
        this.sheet.setAttribute('list', this.sheetNames.id);
        parent.append(copy);
    }

    apply(source: AmountSource) {
        this.path.value = source.path ?? '';
        this.sheet.value = source.sheet;
        this.column.value = source.column;
        this.first.value = String(source.first_row);
        this.last.value = source.last_row ? String(source.last_row) : '';
        this.describe();
    }

    sheets(values: string[]) {
        this.sheetNames.replaceChildren(...values.map((value) => {
            const option = document.createElement('option');
            option.value = value;
            return option;
        }));
    }

    describe() {
        const source = this.source();
        const selected = !!source.sheet && !!source.column;
        this.file.hidden = !source.path && !selected;
        this.file.textContent = source.path?.split(/[\\/]/).at(-1) || 'This workbook';
        this.file.title = source.path ?? '';
        this.summary.textContent = selected
            ? `${source.sheet}!${source.column}${source.first_row}:${source.column}${source.last_row ?? ''}`
            : 'Select an amount column.';
    }

    source(): AmountSource {
        return { path: this.path.value.trim() || undefined, sheet: this.sheet.value.trim(), column: this.column.value.trim().toUpperCase(),
            first_row: Number(this.first.value), last_row: this.last.value ? Number(this.last.value) : undefined };
    }
}

export class WorkbookJobsPane {
    private readonly get = <T extends HTMLElement>(id: string) => node<T>(document, '#' + id);
    private readonly controls = this.get<HTMLFieldSetElement>('workbook-job-controls');
    private readonly mode = this.get<HTMLSelectElement>('workbook-job-mode');
    private readonly status = this.get('workbook-job-status');
    private readonly results = this.get('workbook-job-results');
    private readonly path = this.get<HTMLInputElement>('workbook-job-path');
    private readonly scale = this.get<HTMLInputElement>('amount-scale');
    private readonly mark = this.get<HTMLButtonElement>('amount-mark');
    private readonly copy = this.get<HTMLButtonElement>('amount-copy');
    private readonly next = this.get<HTMLButtonElement>('amount-next');
    private readonly sides = ['First list', 'Second list'].map((title, index) => new CompareSide(
        this.get('amount-sides'), this.get<HTMLTemplateElement>('amount-side'), title, index));
    private readonly reportInputs = this.get<HTMLInputElement>('report-inputs');
    private readonly reportSource = this.get<HTMLSelectElement>('report-source-choice');
    private readonly reportTarget = this.get<HTMLSelectElement>('report-target');
    private readonly keyTarget = this.get<HTMLSelectElement>('report-key-target');
    private readonly keySource = this.get<HTMLSelectElement>('report-key-source');
    private readonly keyType = this.get<HTMLSelectElement>('report-key-type');
    private readonly reportFields = this.get('report-mappings');
    private metadata?: ReportInputs;
    private inspectedPath = '';
    private fields = new Map<string, { source: HTMLSelectElement; type: HTMLSelectElement; previous?: Mapping }>();
    private key?: Mapping;
    private preview?: AmountReview;
    private marked: ReturnType<typeof reviewLocations> = [];
    private markIndex = 0;
    private available = false;
    private picker = false;
    private working = false;

    constructor(
        private readonly root: HTMLElement,
        private readonly request: WorkbookRequest,
        private readonly currentWorkbook: () => string,
        private readonly guard: (writing?: boolean) => Promise<() => Promise<void>>,
    ) {
        this.mode.addEventListener('change', () => {
            this.resetPreview();
            this.showMode();
            if (this.metadata) this.renderMappings(this.reportDraft());
        });
        this.get('amount-job').addEventListener('input', () => {
            this.sides.forEach((side) => side.describe());
            this.resetPreview();
        });
        for (const side of this.sides) {
            side.selection.addEventListener('click', () => this.work(async () => {
                side.apply(await amountSelection());
                side.sheets([]);
                this.resetPreview();
            }));
            side.pick.addEventListener('click', () => this.work(async () => {
                const path = await this.choose('pick-workbook');
                if (!path) return;
                const sheets = await this.request<string[]>({ action: 'amount-sheets', path });
                side.path.value = path;
                side.sheets(sheets);
                if (!sheets.includes(side.sheet.value)) side.sheet.value = sheets[0] ?? '';
                side.details.open = true;
                side.describe();
                this.resetPreview();
            }));
        }
        this.click('workbook-job-open', () => this.openJob());
        this.click('workbook-job-save', () => this.saveJob());
        this.click('amount-preview', () => this.previewAmounts(), 'Comparing amounts…');
        this.click('amount-mark', () => this.markAmounts(), 'Applying and checking review marks…');
        this.click('amount-copy', () => this.copyAmounts(), 'Preparing highlighted copies…');
        this.click('amount-export', () => this.exportAmounts());
        this.click('amount-next', () => this.nextCell());
        this.click('amount-clear', async () => {
            await updateReviewMarks(undefined, await this.guard(true));
            this.marked = [];
            this.status.textContent = 'Review marks cleared.';
        });
        this.click('report-pick-source', async () => {
            const path = await this.choose('pick-source');
            if (!path) return;
            this.reportInputs.value = path;
            await this.inspectReport(this.reportDraft());
        });
        const inspect = () => this.work(() => this.inspectReport(this.reportDraft()), 'Reading source columns…');
        this.reportInputs.addEventListener('change', inspect);
        this.reportSource.addEventListener('change', inspect);
        this.reportTarget.addEventListener('change', () => this.renderMappings(this.reportDraft()));
        this.keyTarget.addEventListener('change', () => this.renderMappings(this.reportDraft()));
        this.get('report-job').addEventListener('input', () => {
            this.describeReportSource();
            this.showResults([]);
            this.buttons();
        });
        this.click('report-preview', () => this.previewReport(), 'Preparing report preview…');
        this.click('report-copy', () => this.copyReport(), 'Creating the verified copy…');
        this.showMode();
    }

    get busy() { return this.working; }

    connection(available: boolean, picker: boolean) {
        const sourcePath = this.get<HTMLDetailsElement>('report-source-path');
        if (!this.available || this.picker !== picker) {
            sourcePath.open = !picker;
        }
        sourcePath.dataset.manual = String(!picker);
        this.available = available;
        this.picker = picker;
        this.root.hidden = !available;
        this.get('workbook-job-path-label').hidden = picker;
        this.get('report-pick-source').hidden = !picker;
        this.sides.forEach((side) => { side.pick.hidden = !picker; });
        if (!available) this.resetPreview();
    }

    private click(id: string, action: () => Promise<void>, activity?: string) {
        this.get(id).addEventListener('click', () => this.work(action, activity));
    }

    private async work(action: () => Promise<void>, activity = 'Working…') {
        if (!this.available || this.working) return;
        this.working = this.controls.disabled = true;
        this.status.dataset.tone = 'busy';
        this.status.textContent = activity;
        try {
            await this.guard();
            await action();
            if (this.status.textContent === activity) this.status.textContent = '';
            this.status.dataset.tone = 'info';
        } catch (error) {
            this.status.dataset.tone = 'error';
            this.status.textContent = error instanceof Error ? error.message : String(error);
            this.status.scrollIntoView({ block: 'nearest' });
        } finally {
            this.working = this.controls.disabled = false;
            this.buttons();
        }
    }

    private async choose(action: string) {
        if (this.picker) return (await this.request<string[]>({ action }))[0] ?? '';
        if (this.path.value.trim()) return this.path.value.trim();
        this.get<HTMLDetailsElement>('workbook-job-file-options').open = true;
        requestAnimationFrame(() => this.path.focus());
        throw new Error('Enter a full local file or output path.');
    }

    private showMode() {
        const amounts = this.mode.value === 'amounts';
        this.get('amount-job').hidden = !amounts;
        this.get('report-job').hidden = amounts;
        this.get('report-key').hidden = this.mode.value === 'fill';
        this.buttons();
    }

    private buttons() {
        const amounts = this.mode.value === 'amounts';
        const amountDraft = this.amountDraft();
        const amountReady = this.amountReady(amountDraft);
        const reportReady = !amounts && this.reportReady();
        const hasLive = this.sides.some((side) => !side.path.value.trim());
        this.get<HTMLButtonElement>('amount-preview').disabled = !amountReady;
        this.get<HTMLButtonElement>('workbook-job-save').disabled = amounts ? !amountReady : !reportReady;
        this.get<HTMLButtonElement>('report-preview').disabled = !reportReady;
        this.get<HTMLButtonElement>('report-copy').disabled = !reportReady;
        this.get('amount-review-actions').hidden = !amounts || (!this.preview && !this.marked.length);
        this.mark.disabled = !this.preview || !hasLive;
        this.mark.hidden = !this.preview || !hasLive;
        this.copy.disabled = !this.preview;
        this.copy.classList.toggle('primary', !!this.preview && !hasLive);
        this.get('amount-file-actions').hidden = !this.preview;
        this.get<HTMLButtonElement>('amount-export').disabled = !this.preview;
        this.next.disabled = this.marked.length === 0;
        this.next.hidden = this.marked.length === 0;
    }

    private resetPreview() {
        this.preview = undefined;
        this.showResults([]);
        if (!this.working) this.status.textContent = '';
        this.buttons();
    }

    private showResults(lines: string[], review?: AmountReview, note = '') {
        const groups = review?.groups ?? [];
        this.results.hidden = !lines.length && !groups.length;
        this.get('job-results-heading').textContent = review ? 'Amounts to review' : 'Preview changes';
        this.get('job-result-note').textContent = note;
        this.get('amount-result-table').hidden = !groups.length;
        this.get('report-result-rows').hidden = !lines.length;
        this.get('report-result-rows').replaceChildren(...lines.map((line) => {
            const row = document.createElement('li');
            row.textContent = line;
            return row;
        }));
        this.get('amount-result-rows').replaceChildren(...groups.map((group) => {
            const row = document.createElement('tr');
            for (const value of [group.amount, group.left, group.right]) {
                const cell = document.createElement('td');
                cell.textContent = String(value);
                row.append(cell);
            }
            return row;
        }));
        if (!this.results.hidden) this.results.scrollIntoView({ block: 'nearest' });
    }

    private amountDraft(): AmountJob {
        const [left, right] = this.sides.map((side) => side.source());
        return { version: 1, kind: 'compare_amounts', scale: Number(this.scale.value), left, right };
    }

    private amountReady(draft: AmountJob) {
        return this.scale.value !== '' && this.scale.validity.valid &&
            [draft.left, draft.right].every((source) => source.sheet && /^[A-Z]{1,3}$/.test(source.column) &&
                Number.isInteger(source.first_row) && source.first_row > 0 &&
                (!source.last_row || source.last_row >= source.first_row));
    }

    private async compare(draft: AmountJob, live: AmountInputs) {
        return this.request<AmountReview>({ action: 'amount-preview', draft, live });
    }

    private async previewAmounts() {
        this.resetPreview();
        const draft = this.amountDraft();
        if (!this.amountReady(draft)) {
            throw new Error('Choose a sheet, amount column, and data rows for both lists.');
        }
        const validate = await this.guard();
        const preview = await this.compare(draft, await liveAmounts(draft));
        await validate();
        this.preview = preview;
        this.status.textContent = preview.differences
            ? `${counted(preview.differences, 'amount group')} to review · ${counted(preview.left_rows.length, 'first-list cell')} and ${counted(preview.right_rows.length, 'second-list cell')}.`
            : 'Amount counts agree.';
        const note = preview.groups.length < preview.differences
            ? `Showing ${preview.groups.length} of ${preview.differences} amount groups.` : '';
        this.showResults([], preview, note);
    }

    private async markAmounts() {
        const validate = await this.guard(true);
        const draft = this.amountDraft();
        const inputs = await liveAmounts(draft);
        const review = await this.compare(draft, inputs);
        if (review.digest !== this.preview?.digest) {
            this.resetPreview();
            throw new Error('The amounts changed. Preview the comparison again.');
        }
        const count = await updateReviewMarks({ job: draft, inputs, review }, validate);
        this.marked = reviewLocations(draft, review);
        this.markIndex = 0;
        this.status.textContent = `Highlighted ${counted(count, 'amount cell')} in this workbook. Save in Excel to keep the marks.`;
    }

    private async nextCell() {
        if (!this.marked.length) return;
        const cell = this.marked[this.markIndex];
        await goToReviewCell(cell);
        this.status.textContent = `Mark ${this.markIndex + 1} of ${this.marked.length} · ${cell.sheet}!${cell.column}${cell.row}`;
        this.markIndex = (this.markIndex + 1) % this.marked.length;
    }

    private async copyAmounts() {
        if (!this.preview) return;
        const path = await this.choose('save-review-path');
        if (!path) return;
        const receipt = await this.request<CopyReceipt>({
            action: 'amount-copy', draft: this.amountDraft(), path, digest: this.preview.digest,
        });
        this.status.textContent = `Verified highlighted copies in ${receipt.output}`;
    }

    private async exportAmounts() {
        if (!this.preview) return;
        const path = await this.choose('save-review-list-path');
        if (!path) return;
        const draft = this.amountDraft();
        const live = await liveAmounts(draft);
        await this.request({ action: 'amount-export', draft, live, path, digest: this.preview.digest });
        this.status.textContent = `Saved the review list to ${path}`;
    }

    private async openJob() {
        const path = await this.choose('pick-job');
        if (!path) return;
        const draft = await this.request<ReportDraft | AmountJob>({ action: 'open-job', path });
        this.resetPreview();
        if (draft.kind === 'compare_amounts') {
            this.mode.value = 'amounts';
            this.scale.value = String(draft.scale ?? 2);
            [draft.left, draft.right].forEach((source, i) => {
                this.sides[i].apply({ ...source, path: source.path === this.currentWorkbook() ? undefined : source.path });
            });
        } else {
            this.mode.value = draft.mode;
            this.reportInputs.value = draft.inputs;
            await this.inspectReport(draft);
        }
        this.showMode();
        this.status.textContent = 'Saved job opened.';
    }

    private async saveJob() {
        const amounts = this.mode.value === 'amounts';
        const path = await this.choose('save-job-path');
        if (!path) return;
        await this.request({
            action: amounts ? 'amount-save' : 'report-save', path, draft: amounts ? this.amountDraft() : this.reportDraft(),
        });
        this.status.textContent = `Saved job to ${path}`;
    }

    private reportDraft(): ReportDraft {
        const mode = this.mode.value as Mode;
        const key = mode === 'fill' ? undefined :
            mapping(this.keySource.value, this.keyTarget.value, this.keyType.value as ValueType, this.key);
        const values = [...this.fields.entries()].flatMap(([target, field]) =>
            field.source.value && target !== key?.target ? [mapping(field.source.value, target, field.type.value as ValueType, field.previous)] : []);
        return {
            version: 1, kind: 'table_report', mode: mode === 'amounts' ? 'fill' : mode,
            inputs: this.reportInputs.value.trim(), table: this.reportTarget.value, key, values,
            workbook_input: this.reportSource.value ? JSON.parse(this.reportSource.value) as WorksheetSource : undefined,
        };
    }

    private reportReady() {
        if (!this.metadata || this.inspectedPath !== this.reportInputs.value.trim()) return false;
        const draft = this.reportDraft();
        return !!draft.table && draft.values.length > 0 &&
            (draft.mode === 'fill' || !!draft.key?.target && !!draft.key.source);
    }

    private describeReportSource() {
        const name = this.get('report-source-file');
        const path = this.reportInputs.value.trim();
        name.textContent = path.split(/[\\/]/).filter(Boolean).at(-1) ?? '';
        name.title = path;
    }

    private async inspectReport(draft: ReportDraft) {
        this.describeReportSource();
        this.showResults([]);
        this.inspectedPath = '';
        if (!draft.inputs) {
            this.metadata = undefined;
            this.renderMappings(draft);
            return;
        }
        try {
            this.metadata = await this.request<ReportInputs>({
                action: 'report-inspect', inputs: draft.inputs, source: draft.workbook_input,
            });
            this.inspectedPath = draft.inputs;
        } catch (error) {
            this.metadata = undefined;
            this.renderMappings(draft);
            throw error;
        }
        this.renderMappings(draft);
        if (this.metadata.source_issue) this.status.textContent = this.metadata.source_issue;
    }

    private renderMappings(draft: ReportDraft) {
        const meta = this.metadata;
        const choices: [string, string][] = (meta?.source_choices ?? []).map(({ selection, title }) => [JSON.stringify(selection), title]);
        const configured = draft.workbook_input ? JSON.stringify(draft.workbook_input) : '';
        if (configured && !choices.some(([value]) => value === configured) && choices.length) {
            choices.push([configured, draft.workbook_input?.table || draft.workbook_input?.sheet || 'Saved source']);
        }
        this.get('report-source-select').hidden = !choices.length;
        options(this.reportSource, [['', 'Choose a source'], ...choices], configured);
        const available = meta?.tables ?? [];
        options(this.reportTarget, available.map((table) => [table.name, `${table.name} · ${table.sheet}`]), draft.table);
        const table = available.find(({ name }) => name === this.reportTarget.value);
        const headers = names(meta?.headers ?? []);
        const keyColumns = headers.length ? table?.columns ?? [] : [];
        this.get('report-destination').hidden = !available.length || !headers.length;
        this.get('report-columns').hidden = !keyColumns.length;
        this.get('report-mapping-title').textContent = this.mode.value === 'fill' ? 'Columns to fill' : 'Columns to update';
        this.key = draft.key;
        options(this.keyTarget, [['', 'Choose a target key'], ...names(keyColumns)], draft.key?.target);
        options(this.keySource, [['', 'Choose a source key'], ...headers], draft.key?.source);
        options(this.keyType, types, draft.key?.type);
        this.fields.clear();
        this.reportFields.replaceChildren();
        for (const target of keyColumns) {
            if (target === this.keyTarget.value && this.mode.value !== 'fill') continue;
            if (this.mode.value === 'fill' && table?.calculated?.includes(target)) continue;
            const previous = draft.values.find((field) => field.target === target);
            const source = document.createElement('select');
            const type = document.createElement('select');
            options(source, [['', 'Skip column'], ...headers], previous?.source);
            options(type, types, previous?.type);
            this.fields.set(target, { source, type, previous });
            const group = document.createElement('div');
            group.className = 'mapping-row';
            group.setAttribute('role', 'group');
            group.setAttribute('aria-label', target);
            const title = document.createElement('p');
            title.className = 'mapping-name';
            title.textContent = target;
            const controls = document.createElement('div');
            controls.className = 'mapping-fields';
            controls.append(label('Source column', source), label('Value type', type));
            group.append(title, controls);
            this.reportFields.append(group);
        }
        this.buttons();
    }

    private async previewReport() {
        const preview = await this.request<ReportPreview>({ action: 'report-preview', draft: this.reportDraft() });
        this.status.textContent = preview.result_rows !== undefined ? `${preview.result_rows} rows to fill · ${preview.changed_cells} mapped cells.` :
            `${preview.matched_rows} of ${preview.input_rows} rows matched · ${preview.unmatched.length} to review.`;
        const samples = preview.changes.slice(0, 8).map(({ sheet, cell, before, after }) =>
            `${sheet}!${cell} · ${before ? before + ' → ' : ''}${after || '(blank)'}`);
        this.showResults(samples, undefined, samples.length < preview.changed_cells
            ? `Showing ${samples.length} of ${preview.changed_cells} changes.` : '');
    }

    private async copyReport() {
        const path = await this.choose('save-report-path');
        if (!path) return;
        const receipt = await this.request<CopyReceipt>({ action: 'report-copy', path, draft: this.reportDraft() });
        this.status.textContent = `Verified ${counted(receipt.rows, 'row')} in ${receipt.output}`;
    }
}
