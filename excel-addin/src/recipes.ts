import type { Cell, DateSystem, ExcelCellRef, ExcelEditPreview, ExcelSelection, ExcelSum, ExcelSumDestination, ExcelSumResult, ExcelTableColumn, RecordedCell, RecordedTable, WorkbookAdapter } from './excel.js';
import { bindCopyRecipePrompt, recipePrompt } from './recipe-prompt.js';

type RowKey = Exclude<Cell, null>;
type RowKeyKind = 'text' | 'number' | 'boolean';
interface RecordedRow { table: string; key_column: string; key: RowKey }
interface RowParameter extends RecordedRow { name: string }
interface RowParameterField { row: RecordedRow; label: HTMLLabelElement; input: HTMLInputElement }
interface RecipeInput { input: HTMLInputElement; kind?: RowKeyKind }
interface Change { row: RowKey; column: string; value?: Cell; parameter?: string }
interface Recipe {
    version: 1;
    description?: string;
    table?: string;
    key?: string;
    date_system?: DateSystem;
    changes?: Change[];
    row_parameters?: RowParameter[];
    final_selection?: ExcelSelection;
    sum?: ExcelSum;
    sums?: ExcelSum[];
}
interface ReviewedChange { row: RowKey; column: string; before: Cell; value: Cell }
interface Capture { document: string; before: RecordedTable; key: string }
interface Draft {
    document?: string;
    table?: string;
    key?: string;
    dateSystem?: DateSystem;
    selection?: ExcelSelection;
    sums?: ExcelSum[];
    changes: ReviewedChange[];
    parameters: HTMLInputElement[];
    rowParameters: Map<string, RowParameterField>;
}

interface TotalRequest {
    source: ExcelSelection;
    destination: ExcelSumDestination;
}

export interface Request {
    action: 'list' | 'get' | 'save' | 'delete' | 'apply' | 'runs' | 'pick-files' | 'pick-folder' | 'write-total' | 'draft-total';
    name?: string;
    draft?: Recipe;
    total?: TotalRequest;
    options?: { name: string; files?: string[]; output?: string; preview: boolean; preview_id?: string; parameters: Record<string, Cell> };
}

interface TargetResult {
    workbook: string;
    output?: string;
    rows: number;
    cells: number;
    selection?: string;
    sum?: ExcelSumResult;
    sums?: ExcelSumResult[];
    edit_preview?: ExcelEditPreview;
}
export interface Reply {
    names?: string[];
    draft?: Recipe;
    receipt?: { targets: TargetResult[]; preview_id?: string };
    runs?: { recipe: string; status: string; started: string; output?: string; workbook?: string; cells?: number; selection?: string; message?: string }[];
    paths?: string[];
}

function formula(cell: RecordedCell): cell is { formula: string } {
    return cell !== null && typeof cell === 'object';
}

function keyedRows(table: RecordedTable, key: string) {
    const index = table.headers.indexOf(key);
    if (index === -1 || new Set(table.headers).size !== table.headers.length) {
        throw new Error('Choose a key column in a table with distinct headers.');
    }
    const rows = new Map<RowKey, RecordedCell[]>();
    for (const row of table.rows) {
        const value = row[index];
        if (value === null || value === '' || formula(value) || rows.has(value)) {
            throw new Error(`Every ${key} cell must have a unique, nonblank value.`);
        }
        rows.set(value, row);
    }
    return rows;
}

export function recordedChanges(before: RecordedTable, after: RecordedTable, key: string): ReviewedChange[] {
    if (before.dateSystem !== after.dateSystem) throw new Error('The workbook date system changed. Start a fresh recording.');
    if (before.id !== after.id || before.name !== after.name || before.rows.length !== after.rows.length ||
        JSON.stringify(before.headers) !== JSON.stringify(after.headers)) {
        throw new Error('The recorded table or its headers changed. Start a fresh recording.');
    }
    const initial = keyedRows(before, key);
    const current = keyedRows(after, key);
    const changes: ReviewedChange[] = [];
    for (const [row, fields] of initial) {
        const values = current.get(row);
        if (!values) throw new Error('A row key changed during recording. Keep the key column fixed.');
        for (const [index, previous] of fields.entries()) {
            const value = values[index];
            if (formula(previous) || formula(value)) {
                if (!formula(previous) || !formula(value) || previous.formula !== value.formula) {
                    throw new Error('A formula changed during recording. Record value edits and clears.');
                }
            } else if (value !== previous) {
                changes.push({ row, column: before.headers[index], before: previous, value });
            }
        }
    }
    const rowCount = new Set(changes.map(({ row }) => row)).size;
    const columnCount = new Set(changes.map(({ column }) => column)).size;
    if (rowCount * (columnCount + 1) > 2000) throw new Error('Record a smaller set of rows or columns.');
    return changes;
}

function element<T extends HTMLElement>(id: string) { return document.querySelector<T>('#' + id)!; }

function display(value: Cell) { return value === null ? '(blank)' : JSON.stringify(value); }

function rowParameterInput() {
    const input = document.createElement('input');
    input.placeholder = 'Parameter name (optional)';
    input.pattern = '[A-Za-z0-9][A-Za-z0-9_\\-]{0,63}';
    input.maxLength = 64;
    return input;
}

function readRecipeInput(name: string, { input, kind }: RecipeInput): Cell {
    if (kind === 'text') {
        if (input.value === '') throw new Error(`Enter a text row key for ${name}.`);
        return input.value;
    }
    let value: Cell;
    try {
        value = JSON.parse(input.value) as Cell;
    } catch {
        throw new Error(kind ? `Enter a ${kind} row key for ${name}.` : `Enter a JSON value for ${name}.`);
    }
    if (kind && (typeof value !== kind || (typeof value === 'number' && !Number.isFinite(value)))) {
        throw new Error(`Enter a ${kind} row key for ${name}.`);
    }
    return value;
}

function selectionLabel(selection: ExcelSelection) {
    if ('row' in selection) {
        const { row, table } = selection;
        const key = 'value' in row ? row.value : 'number' in row ? row.number : row.boolean;
        return `${row.columns?.length ? row.columns.join(', ') + ' in ' : ''}${table} where ${row.key_column} is ${display(key)}`;
    }
    return 'table' in selection ? `${selection.table}[${selection.column}]` : `${selection.worksheet}!${selection.range}`;
}

function destinationLabel(destination: ExcelSumDestination) {
    return 'name' in destination ? destination.name : `${destination.worksheet}!${destination.cell}`;
}

function sumLabel({ source, row_source: row, destination }: ExcelSum) {
    const from = row ? `${row.columns.join(', ')} in ${row.table} where ${row.key_column} is ${display(row.key)}` : selectionLabel(source);
    return `Sum ${from} into ${destinationLabel(destination)}`;
}

function sumResultLabel({ destination, destination_name, formula, value }: ExcelSumResult) {
    const location = destinationLabel(destination);
    const label = destination_name ? `${destination_name} (${location})` : location;
    return `${label} · ${formula}${value === undefined ? '' : ` → ${value}`}`;
}

function fillOptions(select: HTMLSelectElement, values: string[], placeholder: string, label = (value: string) => value) {
    const previous = select.value;
    const option = (value: string, label: string) => {
        const item = document.createElement('option');
        item.value = value;
        item.textContent = label;
        return item;
    };
    select.replaceChildren(option('', placeholder), ...values.map((value) => option(value, label(value))));
    select.value = values.includes(previous) ? previous : '';
}

class WriteTotalPane {
    private panel = element<HTMLDetailsElement>('recipe-write-total');
    private form = element<HTMLFormElement>('total-form');
    private fields = element<HTMLFieldSetElement>('total-fields');
    private table = element<HTMLSelectElement>('total-table');
    private refresh = element<HTMLButtonElement>('total-refresh');
    private sourceMode = element<HTMLSelectElement>('total-source-mode');
    private columnGroup = element('total-column-source');
    private column = element<HTMLSelectElement>('total-column');
    private rowGroup = element<HTMLFieldSetElement>('total-row-source');
    private key = element<HTMLSelectElement>('total-key-column');
    private kind = element<HTMLSelectElement>('total-key-kind');
    private value = element<HTMLInputElement>('total-key-value');
    private columns = element('total-row-columns');
    private rangeGroup = element('total-range-source');
    private pickRange = element<HTMLButtonElement>('total-pick-range');
    private rangeChoice = element('total-range-choice');
    private destinationMode = element<HTMLSelectElement>('total-destination-mode');
    private nameGroup = element<HTMLFieldSetElement>('total-name-target');
    private name = element<HTMLInputElement>('total-name');
    private cellGroup = element('total-cell-target');
    private pickCell = element<HTMLButtonElement>('total-pick-cell');
    private cellChoice = element('total-cell-choice');
    private addressGroup = element<HTMLFieldSetElement>('total-address-target');
    private worksheet = element<HTMLInputElement>('total-worksheet');
    private cell = element<HTMLInputElement>('total-cell');
    private runButton = element<HTMLButtonElement>('total-run');
    private attach = element<HTMLButtonElement>('total-attach');
    private result = element('total-result');
    private tables = new Map<string, string[]>();
    private columnSources = new Map<string, ExcelTableColumn>();
    private columnChoices: { name: string; input: HTMLInputElement }[] = [];
    private selectedCell?: ExcelCellRef;
    private selectedRange?: ExcelSelection;
    private canAttach = false;

    constructor(private adapter: WorkbookAdapter, private canRead: () => boolean, run: (task: () => Promise<void>) => Promise<void>,
        apply: (total: TotalRequest, attach: boolean) => Promise<void>) {
        this.panel.addEventListener('toggle', async () => {
            if (this.panel.open && !this.fields.disabled) await run(() => this.refreshTables());
        });
        this.refresh.addEventListener('click', () => run(() => this.refreshTables()));
        this.column.addEventListener('change', () => this.updateFields());
        this.table.addEventListener('change', () => {
            this.refreshRowColumns();
            this.showResult('');
        });
        this.sourceMode.addEventListener('change', () => {
            if (this.sourceMode.value === 'row') {
                const previous = this.table.value;
                if (!previous) this.table.value = this.columnSources.get(this.column.value)?.table ?? '';
                this.refreshRowColumns(previous === this.table.value);
            }
            this.updateFields();
        });
        this.kind.addEventListener('change', () => this.updateFields());
        this.destinationMode.addEventListener('change', () => this.updateFields());
        this.pickRange.addEventListener('click', () => run(() => this.selectRange()));
        this.pickCell.addEventListener('click', () => run(() => this.selectCell()));
        this.form.addEventListener('input', () => this.showResult(''));
        this.form.addEventListener('submit', async (event) => {
            event.preventDefault();
            if (!this.runButton.disabled && this.form.reportValidity()) await run(() => apply(this.read(), false));
        });
        this.attach.addEventListener('click', () => {
            if (!this.attach.disabled && this.form.reportValidity()) return run(() => apply(this.read(), true));
        });
        this.updateFields();
    }

    setEnabled(enabled: boolean, canAttach: boolean) {
        this.fields.disabled = !enabled;
        this.canAttach = canAttach;
        this.updateActions();
    }

    get open() { return this.panel.open; }
    close() { this.panel.open = false; }
    showResult(result: string) { this.result.textContent = result; }

    async refreshTables() {
        if (!this.canRead()) throw new Error('Wait for the workbook to finish its current operation.');
        const { tables, selected } = await this.adapter.totalSources();
        this.tables = new Map(tables.map(({ name, columns }) => [name, columns]));
        this.columnSources.clear();
        for (const { name: table, columns } of tables) {
            for (const column of columns) this.columnSources.set(JSON.stringify([table, column]), { table, column });
        }
        fillOptions(this.column, [...this.columnSources.keys()], tables.length ? 'Choose a column' : 'Create an Excel table',
            (key) => {
                const { table, column } = this.columnSources.get(key)!;
                return `${table} · ${column}`;
            });
        if (!this.column.value && selected) {
            const key = JSON.stringify([selected.table, selected.column]);
            if (this.columnSources.has(key)) this.column.value = key;
        }
        const previousTable = this.table.value;
        fillOptions(this.table, [...this.tables.keys()], 'Choose a table');
        if (this.sourceMode.value === 'row') this.refreshRowColumns(previousTable === this.table.value);
        this.updateActions();
    }

    private async selectCell() {
        if (!this.canRead()) throw new Error('Wait for the workbook to finish its current operation.');
        this.selectedCell = undefined;
        this.cellChoice.textContent = 'Select one result cell in Excel.';
        this.showResult('');
        this.selectedCell = await this.adapter.pickTotalCell();
        this.cellChoice.textContent = destinationLabel(this.selectedCell);
    }

    private async selectRange() {
        if (!this.canRead()) throw new Error('Wait for the workbook to finish its current operation.');
        this.selectedRange = undefined;
        this.rangeChoice.textContent = 'Select the source cells in Excel.';
        this.updateActions();
        this.showResult('');
        this.selectedRange = await this.adapter.recordSelection();
        this.rangeChoice.textContent = selectionLabel(this.selectedRange);
        this.updateActions();
    }

    private refreshRowColumns(keepChoices = false) {
        const names = this.tables.get(this.table.value) ?? [];
        const checked = keepChoices ? new Set(this.columnChoices.filter(({ input }) => input.checked).map(({ name }) => name)) : new Set<string>();
        if (!keepChoices) this.key.value = '';
        fillOptions(this.key, names, 'Choose an ID column');
        const labels = names.map((name) => {
            const label = document.createElement('label');
            const input = document.createElement('input');
            input.type = 'checkbox';
            input.checked = checked.has(name);
            const header = document.createElement('span');
            header.textContent = name;
            label.append(input, header);
            return { name, input, label };
        });
        this.columnChoices = labels;
        this.columns.replaceChildren(...labels.map(({ label }) => label));
    }

    private updateFields() {
        const oneRow = this.sourceMode.value === 'row';
        const range = this.sourceMode.value === 'range';
        this.rowGroup.hidden = this.rowGroup.disabled = !oneRow;
        this.columnGroup.hidden = this.column.disabled = oneRow || range;
        this.rangeGroup.hidden = this.pickRange.disabled = !range;
        this.value.placeholder = this.kind.value === 'boolean' ? 'true or false' : '';
        this.value.inputMode = this.kind.value === 'number' ? 'decimal' : 'text';
        const mode = this.destinationMode.value;
        this.nameGroup.hidden = this.nameGroup.disabled = mode !== 'name';
        this.addressGroup.hidden = this.addressGroup.disabled = mode !== 'address';
        this.cellGroup.hidden = this.pickCell.disabled = mode === 'name' || mode === 'address';
        this.updateActions();
        this.showResult('');
    }

    private destination(): ExcelSumDestination | undefined {
        if (this.destinationMode.value === 'name') return { name: this.name.value.trim() };
        if (this.destinationMode.value === 'address') return { worksheet: this.worksheet.value.trim(), cell: this.cell.value.trim() };
        return this.selectedCell;
    }

    private updateActions() {
        const mode = this.sourceMode.value;
        const missingSource = mode === 'range' ? !this.selectedRange : mode !== 'row' && !this.columnSources.has(this.column.value);
        this.runButton.disabled = this.fields.disabled || missingSource || !this.destination();
        this.attach.disabled = this.runButton.disabled || !this.canAttach;
    }

    private read(): TotalRequest {
        const destination = this.destination();
        if (!destination) throw new Error('Choose a result cell.');
        if (this.sourceMode.value === 'range') {
            if (!this.selectedRange) throw new Error('Choose the source range to total.');
            return { source: this.selectedRange, destination };
        }
        if (this.sourceMode.value !== 'row') {
            const source = this.columnSources.get(this.column.value);
            if (!source) throw new Error('Choose a column to total.');
            return { source, destination };
        }
        const table = this.table.value;
        const columns = this.columnChoices.filter(({ input }) => input.checked).map(({ name }) => name);
        if (!columns.length) throw new Error('Choose at least one column to add.');
        const key_column = this.key.value;
        const key = readRecipeInput(key_column, { input: this.value, kind: this.kind.value as RowKeyKind });
        const typed = typeof key === 'number' ? { number: key } : typeof key === 'boolean' ? { boolean: key } : { value: key as string };
        return { source: { table, row: { key_column, columns, ...typed } }, destination };
    }
}

export class RecipePane {
    private recordPanel = element<HTMLDetailsElement>('recipe-record');
    private setup = element<HTMLFormElement>('record-setup');
    private table = element<HTMLSelectElement>('record-table');
    private key = element<HTMLSelectElement>('record-key');
    private start = element<HTMLButtonElement>('record-start');
    private selectionOnly = element<HTMLButtonElement>('record-selection');
    private sum = element<HTMLButtonElement>('record-sum');
    private keepSelection = element<HTMLInputElement>('record-keep-selection');
    private refreshTablesButton = element<HTMLButtonElement>('record-refresh');
    private recordingControls = element('record-in-progress');
    private finish = element<HTMLButtonElement>('record-stop');
    private cancel = element<HTMLButtonElement>('record-cancel');
    private review = element<HTMLFormElement>('record-review');
    private changes = element('record-changes');
    private attachedSums = element('record-attached-sums');
    private addSum = element<HTMLButtonElement>('record-add-sum');
    private rowParameterPanel = element<HTMLDetailsElement>('record-row-parameters');
    private rowParameterFields = element('record-row-fields');
    private name = element<HTMLInputElement>('record-name');
    private description = element<HTMLInputElement>('record-description');
    private save = element<HTMLButtonElement>('record-save');
    private status = element('recipe-status');
    private library = element<HTMLDetailsElement>('recipe-library');
    private refresh = element<HTMLButtonElement>('recipe-refresh');
    private recipeList = element<HTMLUListElement>('recipe-list');
    private empty = element('recipe-empty');
    private loadedControls = element('recipe-loaded');
    private activeName = element('recipe-active-name');
    private liveRequired = element('recipe-live-required');
    private activeDescription = element('recipe-description');
    private copyPrompt = element<HTMLButtonElement>('recipe-copy-prompt');
    private readonly resetPromptCopy: () => void;
    private showJSON = element<HTMLButtonElement>('recipe-show-json');
    private json = element<HTMLTextAreaElement>('recipe-json');
    private remove = element<HTMLButtonElement>('recipe-delete');
    private route = element<HTMLFieldSetElement>('recipe-route');
    private liveRoute = element<HTMLInputElement>('recipe-route-live');
    private savedRoute = element<HTMLInputElement>('recipe-route-saved');
    private savedTarget = element('recipe-saved-target');
    private nativePicker = element('recipe-native-picker');
    private pickFilesButton = element<HTMLButtonElement>('recipe-pick-files');
    private pickFolderButton = element<HTMLButtonElement>('recipe-pick-folder');
    private files = element<HTMLTextAreaElement>('recipe-files');
    private output = element<HTMLInputElement>('recipe-output');
    private parameters = element('recipe-parameters');
    private preview = element<HTMLButtonElement>('recipe-preview');
    private applyPreview = element<HTMLButtonElement>('recipe-apply-preview');
    private apply = element<HTMLButtonElement>('recipe-apply');
    private results = element('recipe-results');
    private history = element<HTMLDetailsElement>('recipe-run-history');
    private runs = element('recipe-runs');
    private refreshRunsButton = element<HTMLButtonElement>('recipe-refresh-runs');
    private connected = false;
    private canPick = false;
    private busy = false;
    private reading = false;
    private capture?: Capture;
    private draft?: Draft;
    private loaded?: { name: string; recipe: Recipe; parameters: Map<string, RecipeInput> };
    private checkedPreview?: { id: string; inputs: string };
    private inputRevision = 0;
    private confirmDelete = false;
    private total: WriteTotalPane;

    constructor(private adapter: WorkbookAdapter, private request: (message: Request) => Promise<Reply>,
        private documentURL: () => Promise<string>, private canRecord: () => boolean) {
        this.total = new WriteTotalPane(adapter, canRecord, (task) => this.run(task), (total, attach) => this.useTotal(total, attach));
        this.recordPanel.addEventListener('toggle', () => {
            if (this.recordPanel.open && this.connected && !this.capture && !this.draft) void this.run(() => this.refreshTables());
        });
        this.refreshTablesButton.addEventListener('click', () => this.run(() => this.refreshTables()));
        this.table.addEventListener('change', () => this.run(() => this.refreshKeys()));
        this.key.addEventListener('change', () => this.update());
        this.setup.addEventListener('submit', async (event) => {
            event.preventDefault();
            if (this.setup.reportValidity()) await this.run(() => this.begin());
        });
        this.selectionOnly.addEventListener('click', () => this.run(() => this.captureOperation('selection')));
        this.sum.addEventListener('click', () => this.run(() => this.captureOperation('sum')));
        this.finish.addEventListener('click', () => this.run(() => this.end()));
        this.cancel.addEventListener('click', () => {
            this.capture = undefined;
            this.status.textContent = 'Recording canceled.';
            this.update();
        });
        this.review.addEventListener('submit', async (event) => {
            event.preventDefault();
            if (this.review.reportValidity()) await this.run(() => this.saveDraft());
        });
        this.addSum.addEventListener('click', () => this.run(() => this.addDraftSum()));
        element<HTMLButtonElement>('record-discard').addEventListener('click', () => {
            if (this.busy) return;
            this.draft = undefined;
            this.status.textContent = 'Draft discarded.';
            this.update();
        });
        this.library.addEventListener('toggle', () => {
            if (this.library.open) void this.run(() => this.refreshNames());
        });
        this.refresh.addEventListener('click', () => this.run(() => this.refreshNames()));
        this.resetPromptCopy = bindCopyRecipePrompt(
            this.copyPrompt, element<HTMLTextAreaElement>('recipe-ai-prompt'), element('recipe-copy-status'), () => {
                if (!this.loaded) return;
                const saved = this.savedRoute.checked && !this.loaded.recipe.final_selection;
                return recipePrompt(this.loaded.name, 'excel', saved, this.loaded.parameters.keys());
            },
        );
        this.showJSON.addEventListener('click', () => {
            if (!this.loaded) return;
            this.json.value = JSON.stringify(this.loaded.recipe, null, 2);
            this.json.hidden = false;
            this.json.select();
        });
        this.remove.addEventListener('click', () => this.run(() => this.deleteRecipe()));
        this.route.addEventListener('change', () => {
            this.resetPromptCopy();
            this.invalidatePreview();
            this.results.replaceChildren();
            this.status.textContent = '';
            this.update();
        });
        this.files.addEventListener('input', () => this.invalidatePreview());
        this.parameters.addEventListener('input', () => this.invalidatePreview());
        this.preview.addEventListener('click', () => this.run(() => this.replay(true)));
        this.applyPreview.addEventListener('click', () => this.run(() => this.replay(false, true)));
        this.apply.addEventListener('click', () => this.run(() => this.replay(false)));
        this.pickFilesButton.addEventListener('click', () => this.run(() => this.pick(false)));
        this.pickFolderButton.addEventListener('click', () => this.run(() => this.pick(true)));
        this.history.addEventListener('toggle', () => {
            if (this.history.open && this.connected) void this.run(() => this.refreshRuns());
        });
        this.refreshRunsButton.addEventListener('click', () => this.run(() => this.refreshRuns()));
        this.update();
    }

    get recording() { return !!this.capture || this.reading; }

    setConnected(value: boolean, picker = false) {
        const reconnected = value && !this.connected;
        this.connected = value;
        this.canPick = picker;
        if (!value) {
            this.resetPromptCopy();
            this.invalidatePreview();
        }
        this.update();
        if (reconnected && this.total.open) void this.run(() => this.total.refreshTables());
        else if (reconnected && this.recordPanel.open && !this.capture && !this.draft) void this.run(() => this.refreshTables());
        else if (reconnected && this.history.open) void this.run(() => this.refreshRuns());
    }

    private update() {
        const disabled = !this.connected || this.busy;
        this.setup.hidden = !!this.capture || !!this.draft;
        this.start.disabled = disabled || !this.table.value || !this.key.value;
        this.selectionOnly.disabled = disabled;
        this.sum.disabled = disabled;
        this.table.disabled = disabled;
        this.key.disabled = disabled || !this.table.value;
        this.refreshTablesButton.disabled = disabled;
        this.recordingControls.hidden = !this.capture;
        this.finish.disabled = this.busy;
        this.cancel.disabled = this.busy;
        this.keepSelection.disabled = this.busy;
        this.review.hidden = !this.draft;
        const draft = this.draft;
        const attached = draft?.sums ?? [];
        this.attachedSums.hidden = attached.length === 0;
        this.attachedSums.replaceChildren(...attached.map((sum, index) => {
            const item = document.createElement('li');
            item.textContent = sumLabel(sum) + ' ';
            const remove = document.createElement('button');
            remove.type = 'button';
            remove.textContent = 'Remove';
            remove.setAttribute('aria-label', `Remove ${destinationLabel(sum.destination)}`);
            remove.disabled = disabled;
            remove.addEventListener('click', () => {
                if (!this.connected || this.busy || draft !== this.draft) return;
                draft?.sums?.splice(index, 1);
                if (draft) this.showRowParameters(draft);
                this.status.textContent = 'SUM removed.';
                this.update();
            });
            item.append(remove);
            return item;
        }));
        this.addSum.hidden = !draft || !!draft.selection;
        this.addSum.disabled = disabled;
        this.save.disabled = disabled || !(attached.length || draft?.changes.length || draft?.selection);
        this.refresh.disabled = disabled;
        this.refreshRunsButton.disabled = disabled;
        this.recipeList.querySelectorAll<HTMLButtonElement>('button').forEach((button) => {
            button.disabled = disabled;
            button.setAttribute('aria-pressed', String(button.value === this.loaded?.name));
        });
        this.loadedControls.hidden = !this.loaded;
        this.activeName.textContent = this.loaded?.name ?? '';
        const requiresLive = !!this.loaded?.recipe.final_selection;
        this.liveRequired.hidden = !requiresLive;
        const description = this.loaded?.recipe.description ?? '';
        this.activeDescription.textContent = description;
        this.activeDescription.hidden = !description;
        this.copyPrompt.disabled = disabled || !this.loaded;
        this.remove.disabled = disabled;
        this.remove.textContent = this.confirmDelete ? 'Confirm deletion' : 'Delete recipe';
        this.route.disabled = disabled || this.recording;
        this.route.hidden = requiresLive;
        if (requiresLive) {
            this.savedRoute.checked = false;
            this.liveRoute.checked = true;
        }
        this.savedTarget.hidden = !this.savedRoute.checked;
        this.nativePicker.hidden = !this.canPick;
        this.pickFilesButton.disabled = this.pickFolderButton.disabled = disabled;
        this.apply.textContent = this.savedRoute.checked ? 'Run on saved files' : 'Run in this workbook';
        this.apply.className = this.checkedPreview ? '' : 'primary';
        this.applyPreview.className = 'primary';
        this.preview.disabled = this.apply.disabled = disabled || this.recording || !this.loaded;
        this.applyPreview.hidden = !this.checkedPreview;
        this.applyPreview.disabled = this.apply.disabled || !this.checkedPreview;
        this.total.setEnabled(!disabled && !this.recording, !this.draft?.selection);
    }

    private async refreshTables() {
        if (!this.canRecord()) throw new Error('Wait for the workbook to finish its current operation.');
        const tables = await this.adapter.tablesForRecording();
        fillOptions(this.table, tables, tables.length ? 'Choose a table' : 'Create an Excel table to record');
        await this.refreshKeys();
    }

    private async refreshKeys() {
        const names = this.table.value ? await this.adapter.headersForRecording(this.table.value) : [];
        fillOptions(this.key, names, 'Choose a key column');
    }

    private async pick(folder: boolean) {
        const { paths = [] } = await this.request({ action: folder ? 'pick-folder' : 'pick-files' });
        if (!paths.length) return;
        if (folder) {
            const stamp = new Date().toISOString().replace(/[:.]/g, '-');
            this.output.value = `${paths[0].replace(/\/$/, '')}/OfficeRoutines Results ${stamp}`;
        } else {
            if (paths.some((path) => /[\r\n]/.test(path) || path.trim() !== path)) {
                throw new Error('Choose file paths without leading or trailing whitespace or line breaks.');
            }
            this.files.value = paths.join('\n');
            this.invalidatePreview();
        }
    }

    private async run(task: () => Promise<void>) {
        if (this.busy) return;
        this.busy = true;
        this.status.setAttribute('data-tone', 'busy');
        this.status.textContent = 'Working…';
        this.update();
        try {
            await task();
            this.status.setAttribute('data-tone', 'info');
            if (this.status.textContent === 'Working…') this.status.textContent = '';
        } catch (error) {
            this.status.setAttribute('data-tone', 'error');
            this.status.textContent = error instanceof Error ? error.message : String(error);
        } finally {
            this.busy = false;
            this.update();
        }
    }

    private async begin() {
        if (!this.connected || !this.canRecord()) throw new Error('Wait for the workbook to finish its current operation.');
        const table = this.table.value.trim();
        const key = this.key.value.trim();
        this.reading = true;
        try {
            const document = await this.documentURL();
            const before = await this.adapter.recordTable(table);
            if (await this.documentURL() !== document) throw new Error('The workbook changed paths. Start a fresh recording.');
            keyedRows(before, key);
            this.capture = { document, before, key };
            this.draft = undefined;
            this.keepSelection.checked = false;
            this.status.textContent = `Recording edits to ${table}.`;
        } finally {
            this.reading = false;
        }
    }

    private async captureOperation(operation: 'selection' | 'sum') {
        if (!this.connected || !this.canRecord() || this.capture) throw new Error('Wait for the workbook to finish its current operation.');
        this.reading = true;
        try {
            const document = await this.documentURL();
            const target = operation === 'selection'
                ? { selection: await this.adapter.recordSelection() }
                : { sums: [await this.adapter.recordSum(this.sumRowBinding())] };
            if (await this.documentURL() !== document) throw new Error('The workbook changed paths. Start a fresh recording.');
            this.reviewDraft([], { ...target, document });
        } finally {
            this.reading = false;
        }
    }

    private async end() {
        const capture = this.capture;
        if (!capture) return;
        if (await this.documentURL() !== capture.document) throw new Error('The workbook changed paths. Cancel and start a fresh recording.');
        const selection = this.keepSelection.checked ? await this.adapter.recordSelection() : undefined;
        const after = await this.adapter.recordTable(capture.before.name);
        if (await this.documentURL() !== capture.document) throw new Error('The workbook changed paths. Cancel and start a fresh recording.');
        const changes = recordedChanges(capture.before, after, capture.key);
        this.capture = undefined;
        if (!changes.length && !selection) {
            this.status.textContent = 'No cell values changed.';
            return;
        }
        this.reviewDraft(changes, {
            document: capture.document, table: capture.before.name, key: capture.key, dateSystem: capture.before.dateSystem, selection,
        });
    }

    private async addDraftSum() {
        const draft = this.draft;
        if (!draft || draft.selection) return;
        if (!this.connected || !this.canRecord()) throw new Error('Wait for the workbook to finish its current operation.');
        this.reading = true;
        try {
            if (await this.documentURL() !== draft.document) throw new Error('The workbook changed paths. Start a fresh recording.');
            const binding = draft.table && draft.key ? { table: draft.table, key_column: draft.key } : this.sumRowBinding();
            const sum = await this.adapter.recordSum(binding);
            if (await this.documentURL() !== draft.document) throw new Error('The workbook changed paths. Start a fresh recording.');
            this.attachSum(draft, sum);
        } finally {
            this.reading = false;
        }
    }

    private attachSum(draft: Draft, sum: ExcelSum) {
        const location = destinationLabel(sum.destination);
        if (draft.sums?.some(({ destination }) => destinationLabel(destination).toUpperCase() === location.toUpperCase())) {
            throw new Error(`A SUM is already recorded for ${location}.`);
        }
        (draft.sums ??= []).push(sum);
        this.showRowParameters(draft);
        this.status.textContent = 'SUM added.';
    }

    private async useTotal(total: TotalRequest, attach: boolean) {
        if (!this.connected || this.recording || !this.canRecord()) throw new Error('Wait for the workbook to finish its current operation.');
        if (attach) {
            const document = await this.documentURL();
            const draft = this.draft;
            if (draft?.selection) throw new Error('Finish the selection recipe before adding a total.');
            if (draft && draft.document !== document) throw new Error('The workbook changed paths. Start a fresh recording.');
            const { draft: compiled } = await this.request({ action: 'draft-total', total });
            if (!compiled?.sum) throw new Error('The companion did not return a SUM step.');
            if (await this.documentURL() !== document) throw new Error('The workbook changed paths. Start a fresh recording.');
            if (draft) this.attachSum(draft, compiled.sum);
            else this.reviewDraft([], { document, sums: [compiled.sum] });
            this.total.close();
            this.recordPanel.open = true;
            return;
        }
        this.total.showResult('');
        const { receipt } = await this.request({ action: 'write-total', total });
        const sum = receipt?.targets[0]?.sum;
        if (!sum || sum.value === undefined) throw new Error('The companion did not return a verified total.');
        this.total.showResult(sumResultLabel(sum));
        this.status.textContent = 'Total verified. Save in Excel to keep it.';
    }

    private sumRowBinding() {
        if (this.table.value && this.key.value) return { table: this.table.value, key_column: this.key.value };
    }

    private showRowParameters(draft: Draft) {
        const fields = new Map<string, RowParameterField>();
        const add = (row: RecordedRow) => {
            const id = JSON.stringify([row.table.toUpperCase(), row.key_column, row.key]);
            if (fields.has(id)) return;
            const existing = draft.rowParameters.get(id);
            if (existing) {
                fields.set(id, existing);
                return;
            }
            const label = document.createElement('label');
            label.textContent = `${row.table}[${row.key_column}] ${display(row.key)}`;
            const input = rowParameterInput();
            input.addEventListener('invalid', () => { this.rowParameterPanel.open = true; });
            label.append(input);
            fields.set(id, { row, label, input });
        };
        const { table, key: column } = draft;
        if (table && column) {
            for (const { row: key } of draft.changes) add({ table, key_column: column, key });
        }
        for (const { row_source: row } of draft.sums ?? []) {
            if (row) add({ table: row.table, key_column: row.key_column, key: row.key });
        }
        draft.rowParameters = fields;
        this.rowParameterPanel.hidden = fields.size === 0;
        this.rowParameterFields.replaceChildren(...[...fields.values()].map(({ label }) => label));
    }

    private reviewDraft(changes: ReviewedChange[], target: Omit<Draft, 'changes' | 'parameters' | 'rowParameters'>) {
        this.changes.replaceChildren();
        const parameters = changes.map(({ row, column, before, value }) => {
            const item = document.createElement('li');
            item.textContent = `${display(row)} · ${column} · ${display(before)} → ${display(value)}`;
            const input = rowParameterInput();
            input.setAttribute('aria-label', `Optional parameter for ${column} in row ${display(row)}`);
            item.append(input);
            this.changes.append(item);
            return input;
        });
        if (target.selection) {
            const item = document.createElement('li');
            item.textContent = `Select ${selectionLabel(target.selection)} · Requires live Excel`;
            this.changes.append(item);
        }
        this.draft = { ...target, changes, parameters, rowParameters: new Map() };
        this.rowParameterPanel.open = false;
        this.showRowParameters(this.draft);
        this.description.value = '';
        this.status.textContent = target.selection || target.sums?.length ? 'Review the recipe.' : `Review ${changes.length} captured cell changes.`;
    }

    private async saveDraft() {
        const draft = this.draft;
        if (!draft || !(draft.changes.length || draft.sums?.length || draft.selection)) return;
        const name = this.name.value.trim();
        const description = this.description.value.trim() || undefined;
        const changes = draft.changes.map(({ row, column, value }, index) => {
            const parameter = draft.parameters[index].value.trim();
            return parameter ? { row, column, parameter } : { row, column, value };
        });
        const rowParameters = [...draft.rowParameters.values()].flatMap(({ row, input }) => {
            const name = input.value.trim();
            return name ? [{ ...row, name }] : [];
        });
        await this.request({
            action: 'save', name,
            draft: {
                version: 1, description,
                ...(changes.length ? { table: draft.table, key: draft.key, date_system: draft.dateSystem, changes } : {}),
                ...(rowParameters.length ? { row_parameters: rowParameters } : {}),
                ...(draft.selection ? { final_selection: draft.selection } : {}),
                ...(draft.sums?.length === 1 ? { sum: draft.sums[0] } : {}),
                ...(draft.sums && draft.sums.length > 1 ? { sums: draft.sums } : {}),
            },
        });
        this.draft = undefined;
        this.status.textContent = `Saved ${name}.`;
        this.library.open = true;
        try {
            await this.refreshNames(name);
        } catch {
            this.status.textContent = `Saved ${name}. Select Refresh list to load it.`;
        }
    }

    private async refreshNames(selected = this.loaded?.name ?? '') {
        const { names = [] } = await this.request({ action: 'list' });
        const entries = names.map((name) => {
            const item = document.createElement('li');
            const button = document.createElement('button');
            button.type = 'button';
            button.value = name;
            button.textContent = name;
            button.addEventListener('click', () => this.run(() => this.loadRecipe(name)));
            item.append(button);
            return item;
        });
        this.recipeList.replaceChildren(...entries);
        this.empty.hidden = names.length > 0;
        await this.loadRecipe(names.includes(selected) ? selected : '');
    }

    private async loadRecipe(name: string) {
        this.resetPromptCopy();
        this.checkedPreview = undefined;
        this.loaded = undefined;
        this.confirmDelete = false;
        this.json.hidden = true;
        this.results.replaceChildren();
        this.parameters.replaceChildren();
        if (!name) return;
        const { draft } = await this.request({ action: 'get', name });
        if (!draft) throw new Error('Recipe could not be loaded.');
        const parameters = new Map<string, RecipeInput>();
        const addInput = (parameter: string, kind?: RowKeyKind) => {
            if (parameters.has(parameter)) return;
            const label = document.createElement('label');
            label.textContent = kind ? `${parameter} (${kind} row key)` : `${parameter} (JSON value)`;
            const input = document.createElement('input');
            input.autocomplete = 'off';
            if (kind === 'number') input.inputMode = 'decimal';
            if (kind === 'boolean') input.placeholder = 'true or false';
            label.append(input);
            this.parameters.append(label);
            parameters.set(parameter, { input, kind });
        };
        for (const { name, key } of draft.row_parameters ?? []) {
            addInput(name, typeof key === 'string' ? 'text' : typeof key === 'number' ? 'number' : 'boolean');
        }
        for (const { parameter } of draft.changes ?? []) {
            if (parameter) addInput(parameter);
        }
        this.loaded = { name, recipe: draft, parameters };
    }

    private async deleteRecipe() {
        if (!this.loaded) return;
        if (!this.confirmDelete) {
            this.confirmDelete = true;
            this.status.textContent = `Confirm deletion of ${this.loaded.name}.`;
            return;
        }
        const name = this.loaded.name;
        await this.request({ action: 'delete', name });
        await this.refreshNames('');
        this.status.textContent = `Deleted ${name}.`;
    }

    private invalidatePreview() {
        this.inputRevision++;
        if (!this.checkedPreview) return;
        this.checkedPreview = undefined;
        this.results.replaceChildren();
        this.status.textContent = '';
        this.update();
    }

    private async replay(preview: boolean, applyPreview = false) {
        if (!this.loaded || this.recording) return;
        const parameters = Object.fromEntries([...this.loaded.parameters].map(([name, field]) => [name, readRecipeInput(name, field)]));
        const options: Request['options'] = { name: this.loaded.name, preview, parameters };
        if (this.savedRoute.checked && !this.loaded.recipe.final_selection) {
            options.files = this.files.value.split(/\r?\n/).map((file) => file.trim()).filter(Boolean);
            options.output = this.output.value.trim();
            if (!options.files.length || options.files.some((file) => !file.startsWith('/')) ||
                (!preview && !options.output.startsWith('/'))) {
                throw new Error('Enter full paths to the saved XLSX files and a new results folder.');
            }
        }
        const inputs = JSON.stringify([options.name, options.files, parameters]);
        if (applyPreview) {
            if (!this.checkedPreview || this.checkedPreview.inputs !== inputs) throw new Error('Preview the current targets again.');
            options.preview_id = this.checkedPreview.id;
        }
        const revision = this.inputRevision;
        this.checkedPreview = undefined;
        this.results.replaceChildren();
        this.status.textContent = preview ? 'Checking targets…' : 'Applying recipe…';
        const { receipt } = await this.request({ action: 'apply', options });
        if (!receipt) throw new Error('The companion did not return a replay receipt.');
        if (preview && revision !== this.inputRevision) throw new Error('The inputs changed. Preview the targets again.');
        if (preview && receipt.preview_id) this.checkedPreview = { id: receipt.preview_id, inputs };
        for (const target of receipt.targets) {
            const item = document.createElement('li');
            const result = [target.output || target.workbook];
            const sums = target.sum ? [target.sum] : target.sums ?? [];
            if (sums.length) {
                if (target.cells > sums.length) result.push(`${target.cells - sums.length} table edits`);
            } else if (target.cells) {
                result.push(`${target.rows} rows`, `${target.cells} cells`);
            }
            if (target.selection) result.push(`Selection ${target.selection}`);
            item.textContent = result.join(' · ');
            if (preview && target.edit_preview) {
                const { table, worksheet, edits, omitted } = target.edit_preview;
                const details = document.createElement('ul');
                details.setAttribute('aria-label', `Planned edits in ${table}`);
                for (const { cell, column, key, before, after } of edits) {
                    const row = document.createElement('li');
                    const match = Object.entries(key).map(([header, value]) => `${header} ${display(value)}`).join(', ');
                    row.textContent = `${match} · ${column} (${worksheet}!${cell}) · ${display(before)} → ${display(after)}`;
                    details.append(row);
                }
                if (omitted) {
                    const notice = document.createElement('li');
                    notice.textContent = `${omitted} more ${omitted === 1 ? 'edit' : 'edits'} beyond the preview limit`;
                    details.append(notice);
                }
                item.append(details);
            }
            if (sums.length) {
                const totals = document.createElement('ul');
                for (const sum of sums) {
                    const row = document.createElement('li');
                    row.textContent = sumResultLabel(sum);
                    totals.append(row);
                }
                item.append(totals);
            }
            this.results.append(item);
        }
        this.status.textContent = preview ? 'Targets checked.' : options.files ? 'Verified copies saved.' :
            receipt.targets.some((target) => target.cells) ? 'Live edits verified. Save in Excel to keep them.' : 'Selection verified.';
    }

    private async refreshRuns() {
        const { runs = [] } = await this.request({ action: 'runs' });
        const entries = runs.map((run) => {
            const item = document.createElement('li');
            const status = run.status === 'verified' && run.cells ? `Verified ${run.cells} cells` : run.status;
            item.textContent = [run.recipe, new Date(run.started).toLocaleString(), status,
                run.selection && `Selection ${run.selection}`, run.output || run.workbook, run.message]
                .filter(Boolean).join(' · ');
            return item;
        });
        if (!entries.length) {
            const empty = document.createElement('li');
            empty.textContent = 'No recipe runs yet.';
            entries.push(empty);
        }
        this.runs.replaceChildren(...entries);
    }
}
