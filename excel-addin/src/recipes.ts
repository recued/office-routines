import type { Cell, DateSystem, RecordedCell, RecordedTable, WorkbookAdapter } from './excel.js';

type RowKey = Exclude<Cell, null>;
interface Change { row: RowKey; column: string; value?: Cell; parameter?: string }
interface Recipe {
    version: 1;
    description?: string;
    table: string;
    key: string;
    date_system?: DateSystem;
    changes: Change[];
}
interface ReviewedChange { row: RowKey; column: string; before: Cell; value: Cell }
interface Capture { document: string; before: RecordedTable; key: string }

export interface Request {
    action: 'list' | 'get' | 'save' | 'delete' | 'apply' | 'runs' | 'pick-files' | 'pick-folder';
    name?: string;
    draft?: Recipe;
    options?: { name: string; files?: string[]; output?: string; preview: boolean; parameters: Record<string, Cell> };
}

interface TargetResult { workbook: string; output?: string; rows: number; cells: number }
export interface Reply {
    names?: string[];
    draft?: Recipe;
    receipt?: { targets: TargetResult[] };
    runs?: { recipe: string; status: string; started: string; output?: string; workbook?: string; cells?: number; message?: string }[];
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

export class RecipePane {
    private recordPanel = element<HTMLDetailsElement>('recipe-record');
    private setup = element<HTMLFormElement>('record-setup');
    private table = element<HTMLSelectElement>('record-table');
    private key = element<HTMLSelectElement>('record-key');
    private start = element<HTMLButtonElement>('record-start');
    private refreshTablesButton = element<HTMLButtonElement>('record-refresh');
    private recordingControls = element('record-in-progress');
    private finish = element<HTMLButtonElement>('record-stop');
    private cancel = element<HTMLButtonElement>('record-cancel');
    private review = element<HTMLFormElement>('record-review');
    private changes = element('record-changes');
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
    private activeDescription = element('recipe-description');
    private showJSON = element<HTMLButtonElement>('recipe-show-json');
    private json = element<HTMLTextAreaElement>('recipe-json');
    private remove = element<HTMLButtonElement>('recipe-delete');
    private route = element<HTMLFieldSetElement>('recipe-route');
    private savedRoute = element<HTMLInputElement>('recipe-route-saved');
    private savedTarget = element('recipe-saved-target');
    private nativePicker = element('recipe-native-picker');
    private pickFilesButton = element<HTMLButtonElement>('recipe-pick-files');
    private pickFolderButton = element<HTMLButtonElement>('recipe-pick-folder');
    private files = element<HTMLTextAreaElement>('recipe-files');
    private output = element<HTMLInputElement>('recipe-output');
    private parameters = element('recipe-parameters');
    private preview = element<HTMLButtonElement>('recipe-preview');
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
    private draft?: { table: string; key: string; dateSystem: DateSystem; changes: ReviewedChange[]; parameters: HTMLInputElement[] };
    private loaded?: { name: string; recipe: Recipe; parameters: Map<string, HTMLInputElement> };
    private confirmDelete = false;

    constructor(private adapter: WorkbookAdapter, private request: (message: Request) => Promise<Reply>,
        private documentURL: () => Promise<string>, private canRecord: () => boolean) {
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
        this.showJSON.addEventListener('click', () => {
            if (!this.loaded) return;
            this.json.value = JSON.stringify(this.loaded.recipe, null, 2);
            this.json.hidden = false;
            this.json.select();
        });
        this.remove.addEventListener('click', () => this.run(() => this.deleteRecipe()));
        this.route.addEventListener('change', () => {
            this.results.replaceChildren();
            this.status.textContent = '';
            this.update();
        });
        this.preview.addEventListener('click', () => this.run(() => this.replay(true)));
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
        this.update();
        if (reconnected && this.recordPanel.open && !this.capture && !this.draft) void this.run(() => this.refreshTables());
        else if (reconnected && this.history.open) void this.run(() => this.refreshRuns());
    }

    private update() {
        const disabled = !this.connected || this.busy;
        this.setup.hidden = !!this.capture || !!this.draft;
        this.start.disabled = disabled || !this.table.value || !this.key.value;
        this.table.disabled = disabled;
        this.key.disabled = disabled || !this.table.value;
        this.refreshTablesButton.disabled = disabled;
        this.recordingControls.hidden = !this.capture;
        this.finish.disabled = this.busy;
        this.cancel.disabled = this.busy;
        this.review.hidden = !this.draft;
        this.save.disabled = disabled;
        this.refresh.disabled = disabled;
        this.refreshRunsButton.disabled = disabled;
        this.recipeList.querySelectorAll<HTMLButtonElement>('button').forEach((button) => {
            button.disabled = disabled;
            button.setAttribute('aria-pressed', String(button.value === this.loaded?.name));
        });
        this.loadedControls.hidden = !this.loaded;
        this.activeName.textContent = this.loaded?.name ?? '';
        const description = this.loaded?.recipe.description ?? '';
        this.activeDescription.textContent = description;
        this.activeDescription.hidden = !description;
        this.remove.disabled = disabled;
        this.remove.textContent = this.confirmDelete ? 'Confirm deletion' : 'Delete recipe';
        this.route.disabled = disabled || this.recording;
        this.savedTarget.hidden = !this.savedRoute.checked;
        this.nativePicker.hidden = !this.canPick;
        this.pickFilesButton.disabled = this.pickFolderButton.disabled = disabled;
        this.apply.textContent = this.savedRoute.checked ? 'Run on saved files' : 'Run in this workbook';
        this.preview.disabled = this.apply.disabled = disabled || this.recording || !this.loaded;
    }

    private fillOptions(select: HTMLSelectElement, values: string[], placeholder: string) {
        const previous = select.value;
        const option = (value: string, label: string) => {
            const item = document.createElement('option');
            item.value = value;
            item.textContent = label;
            return item;
        };
        select.replaceChildren(option('', placeholder), ...values.map((value) => option(value, value)));
        select.value = values.includes(previous) ? previous : '';
    }

    private async refreshTables() {
        if (!this.canRecord()) throw new Error('Wait for the workbook to finish its current operation.');
        const tables = await this.adapter.tablesForRecording();
        this.fillOptions(this.table, tables, tables.length ? 'Choose a table' : 'Create an Excel table to record');
        await this.refreshKeys();
    }

    private async refreshKeys() {
        const names = this.table.value ? await this.adapter.headersForRecording(this.table.value) : [];
        this.fillOptions(this.key, names, 'Choose a key column');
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
            this.status.textContent = `Recording edits to ${table}.`;
        } finally {
            this.reading = false;
        }
    }

    private async end() {
        const capture = this.capture;
        if (!capture) return;
        if (await this.documentURL() !== capture.document) throw new Error('The workbook changed paths. Cancel and start a fresh recording.');
        const after = await this.adapter.recordTable(capture.before.name);
        if (await this.documentURL() !== capture.document) throw new Error('The workbook changed paths. Cancel and start a fresh recording.');
        const changes = recordedChanges(capture.before, after, capture.key);
        this.capture = undefined;
        if (!changes.length) {
            this.status.textContent = 'No cell values changed.';
            return;
        }
        this.changes.replaceChildren();
        const parameters = changes.map(({ row, column, before, value }) => {
            const item = document.createElement('li');
            item.textContent = `${display(row)} · ${column} · ${display(before)} → ${display(value)}`;
            const input = document.createElement('input');
            input.placeholder = 'Parameter name (optional)';
            input.pattern = '[A-Za-z0-9][A-Za-z0-9_\\-]{0,63}';
            input.maxLength = 64;
            input.setAttribute('aria-label', `Optional parameter for ${column} in row ${display(row)}`);
            item.append(input);
            this.changes.append(item);
            return input;
        });
        this.draft = { table: capture.before.name, key: capture.key, dateSystem: capture.before.dateSystem, changes, parameters };
        this.description.value = '';
        this.status.textContent = `Review ${changes.length} captured cell changes.`;
    }

    private async saveDraft() {
        const draft = this.draft;
        if (!draft) return;
        const name = this.name.value.trim();
        const description = this.description.value.trim() || undefined;
        const changes = draft.changes.map(({ row, column, value }, index) => {
            const parameter = draft.parameters[index].value.trim();
            return parameter ? { row, column, parameter } : { row, column, value };
        });
        await this.request({
            action: 'save', name,
            draft: { version: 1, description, table: draft.table, key: draft.key, date_system: draft.dateSystem, changes },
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
        this.loaded = undefined;
        this.confirmDelete = false;
        this.json.hidden = true;
        this.results.replaceChildren();
        this.parameters.replaceChildren();
        if (!name) return;
        const { draft } = await this.request({ action: 'get', name });
        if (!draft) throw new Error('Recipe could not be loaded.');
        const parameters = new Map<string, HTMLInputElement>();
        for (const { parameter } of draft.changes) {
            if (!parameter || parameters.has(parameter)) continue;
            const label = document.createElement('label');
            label.textContent = `${parameter} (JSON value)`;
            const input = document.createElement('input');
            input.autocomplete = 'off';
            label.append(input);
            this.parameters.append(label);
            parameters.set(parameter, input);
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

    private async replay(preview: boolean) {
        if (!this.loaded || this.recording) return;
        const parameters = Object.fromEntries([...this.loaded.parameters].map(([name, input]) => {
            try {
                return [name, JSON.parse(input.value) as Cell];
            } catch {
                throw new Error(`Enter a JSON value for ${name}.`);
            }
        }));
        const options: Request['options'] = { name: this.loaded.name, preview, parameters };
        if (this.savedRoute.checked) {
            options.files = this.files.value.split(/\r?\n/).map((file) => file.trim()).filter(Boolean);
            options.output = this.output.value.trim();
            if (!options.files.length || options.files.some((file) => !file.startsWith('/')) ||
                (!preview && !options.output.startsWith('/'))) {
                throw new Error('Enter full paths to the saved XLSX files and a new results folder.');
            }
        }
        this.results.replaceChildren();
        this.status.textContent = preview ? 'Checking targets…' : 'Applying recipe…';
        const { receipt } = await this.request({ action: 'apply', options });
        if (!receipt) throw new Error('The companion did not return a replay receipt.');
        for (const target of receipt.targets) {
            const item = document.createElement('li');
            item.textContent = `${target.output || target.workbook} · ${target.rows} rows · ${target.cells} cells`;
            this.results.append(item);
        }
        this.status.textContent = preview ? 'Targets checked.' : options.files ? 'Verified copies saved.' : 'Live edits verified. Save in Excel to keep them.';
    }

    private async refreshRuns() {
        const { runs = [] } = await this.request({ action: 'runs' });
        const entries = runs.map((run) => {
            const item = document.createElement('li');
            const status = run.status === 'verified' ? `Verified ${run.cells ?? 0} cells` : run.status;
            item.textContent = [run.recipe, new Date(run.started).toLocaleString(), status, run.output || run.workbook, run.message]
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
