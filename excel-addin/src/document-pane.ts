import { nameWordSelection, readTextTargets, maxTextTargets, type DocumentApp, type TextPreview, type TextSnapshot } from './document-text.js';
import { label, names, options, type WorkbookRequest } from './workbook-jobs.js';
import { bindCopyRecipePrompt, recipePrompt } from './recipe-prompt.js';

type TextRecipe = {
    version: 1;
    app: DocumentApp;
    description?: string;
    text_changes: { target: string; value?: string; parameter?: string }[];
};
export interface DocumentRecipeRequest {
    action: 'list' | 'get' | 'save' | 'apply' | 'pick-files' | 'pick-folder';
    name?: string;
    draft?: TextRecipe;
    options?: { name: string; preview: boolean; files?: string[]; output?: string; parameters?: Record<string, string> };
}
interface DocumentRecipeReply {
    names?: string[];
    draft?: TextRecipe;
    paths?: string[];
    receipt?: { targets: { workbook: string; output?: string; text: TextPreview[] }[] };
}

type DataSource = { file: string; sheet?: string; table?: string };
type DataBinding = { target: string; source: string };
type DocumentJob = { version: 1; source: DataSource } & (
    { kind: 'fill_office_template'; app: DocumentApp; name_column: string; fields: DataBinding[] } |
    { kind: 'repeat_powerpoint_slide'; slide_id: number; fields: DataBinding[] } |
    { kind: 'refresh_powerpoint_chart'; chart: string; series: string; category_column: string; value_column: string }
);
interface Inputs {
    fields: string[];
    slides?: { id: number; number: number; title: string; fields: string[] }[];
    charts?: { name: string; series: string[] }[];
    headers: string[];
    source_choices?: { title: string; selection: Omit<DataSource, 'file'> }[];
    source_issue?: string;
}
interface DocumentPreview { rows: number; slides?: number; file?: string; sample?: TextPreview[] }

function control<T extends HTMLElement>(id: string) {
    return document.querySelector<T>('#doc-' + id)!;
}

function changesList(list: HTMLElement, changes: TextPreview[], prefix = '') {
    list.hidden = changes.length === 0;
    list.replaceChildren(...changes.map(({ target, before, after }) => {
        const row = document.createElement('li');
        const name = document.createElement('strong');
        name.textContent = prefix + target;
        row.append(name, document.createElement('br'), `${before || '(blank)'} → ${after || '(blank)'}`);
        return row;
    }));
}

const chooseColumn: [string, string] = ['', 'Choose a column'];

export class DocumentPane {
    private readonly jobMode = control<HTMLSelectElement>('job-mode');
    private readonly sourceFile = control<HTMLInputElement>('source-file');
    private readonly sourceChoice = control<HTMLSelectElement>('source-choice');
    private readonly nameColumn = control<HTMLSelectElement>('name-column');
    private readonly repeatSlide = control<HTMLSelectElement>('repeat-slide');
    private readonly chart = control<HTMLSelectElement>('chart');
    private readonly series = control<HTMLSelectElement>('series');
    private readonly category = control<HTMLSelectElement>('category');
    private readonly value = control<HTMLSelectElement>('value');
    private readonly mappings = new Map<string, HTMLSelectElement>();
    private readonly slideMappings = new Map<string, HTMLSelectElement>();
    private readonly recipeList = control<HTMLSelectElement>('recipe-list');
    private readonly recipeRoute = control<HTMLSelectElement>('recipe-route');
    private readonly recipeFiles = control<HTMLTextAreaElement>('recipe-paths');
    private readonly recipeOutput = control<HTMLInputElement>('recipe-output');
    private readonly recipeName = control<HTMLInputElement>('recipe-name');
    private readonly recordDescription = control<HTMLInputElement>('record-description');
    private readonly recipeDescription = control('recipe-description');
    private readonly copyPrompt = control<HTMLButtonElement>('recipe-copy-prompt');
    private readonly resetPromptCopy: () => void;
    private readonly parameters = new Map<string, HTMLInputElement>();
    private readonly targets = new Map<string, HTMLInputElement>();
    private inputs?: Inputs;
    private capture?: { selected: TextSnapshot[]; verify: () => Promise<void> };
    private capturing = false;
    private draft?: TextRecipe;
    private loaded?: TextRecipe;
    private connected = false;
    private picker = false;
    private busy = false;

    constructor(
        private readonly app: DocumentApp,
        private readonly job: WorkbookRequest,
        private readonly recipe: (request: DocumentRecipeRequest) => Promise<DocumentRecipeReply>,
        private readonly guard: () => Promise<() => Promise<void>>,
        private readonly liveOperation: () => boolean,
    ) {
        const word = app === 'word';
        control('fill-mode').textContent = word ? 'Fill a Word template' : 'Populate a deck template';
        control('job-title').hidden = !word;
        control('job-type').hidden = word;
        if (word) {
            control('chart-mode').remove();
            control('repeat-mode').remove();
        }
        control('target-help').textContent = word
            ? 'Select text in Word to name a field, or find fields already in the document.'
            : 'Give each text shape a unique name in PowerPoint’s Selection Pane.';
        if (word) {
            control('name-field').hidden = false;
            this.bind('add-field', 'recipe', () => this.nameSelection());
        }
        this.jobMode.addEventListener('change', () => {
            this.clearJobPreview();
            this.renderMode();
        });
        this.bind('job-open', 'job', () => this.openJob());
        this.bind('job-save', 'job', () => this.saveJob());
        this.bind('job-preview', 'job', () => this.runJob(true));
        this.bind('job-run', 'job', () => this.runJob(false));
        this.bind('pick-source', 'job', async () => {
            const path = (await this.job<string[]>({ action: 'pick-data' }))[0];
            if (!path) return;
            const draft = this.jobDraft();
            draft.source.file = this.sourceFile.value = path;
            if (!path.toLowerCase().endsWith('.xlsx')) {
                draft.source.sheet = undefined;
                draft.source.table = undefined;
            }
            await this.inspect(draft);
        });
        const inspect = () => this.work('job', () => this.inspect(this.jobDraft()));
        this.sourceFile.addEventListener('change', inspect);
        this.sourceChoice.addEventListener('change', inspect);
        this.chart.addEventListener('change', () => this.renderSeries());
        this.repeatSlide.addEventListener('change', () => {
            this.clearJobPreview();
            this.renderSlideMappings();
            this.update();
        });
        control('job-controls').addEventListener('input', (event) => {
            if ((event.target as HTMLElement).id === 'doc-job-path') return;
            this.clearJobPreview();
            this.update();
        });

        this.bind('find-targets', 'recipe', () => this.findTargets());
        this.bind('record-start', 'recipe', () => this.startRecording());
        this.bind('record-stop', 'recipe', () => this.stopRecording());
        this.bind('record-cancel', 'recipe', async () => { this.capture = undefined; });
        this.bind('record-discard', 'recipe', async () => { this.draft = undefined; });
        this.bind('recipe-save', 'recipe', () => this.saveRecording());
        const refresh = () => this.work('recipe', () => this.refreshRecipes());
        control<HTMLDetailsElement>('recipe-library').addEventListener('toggle', () => {
            if (this.connected && control<HTMLDetailsElement>('recipe-library').open) void refresh();
        });
        this.bind('recipe-refresh', 'recipe', () => this.refreshRecipes());
        this.recipeList.addEventListener('change', () => this.work('recipe', () => this.loadRecipe()));
        this.resetPromptCopy = bindCopyRecipePrompt(
            this.copyPrompt, control<HTMLTextAreaElement>('recipe-ai-prompt'), control('recipe-copy-status'), () => {
                if (!this.loaded) return;
                return recipePrompt(this.recipeList.value, this.app, this.recipeRoute.value === 'files', this.parameters.keys());
            },
        );
        this.recipeRoute.addEventListener('change', () => {
            this.resetPromptCopy();
            changesList(control('recipe-result'), []);
            this.update();
        });
        this.bind('recipe-pick-files', 'recipe', async () => {
            const { paths = [] } = await this.recipe({ action: 'pick-files' });
            if (paths.length) this.recipeFiles.value = paths.join('\n');
        });
        this.bind('recipe-pick-output', 'recipe', async () => {
            const { paths = [] } = await this.recipe({ action: 'pick-folder' });
            if (paths.length) this.recipeOutput.value = paths[0].replace(/\/$/, '') + '/OfficeRoutines ' + new Date().toISOString().replace(/[:.]/g, '-');
        });
        this.bind('recipe-preview', 'recipe', () => this.replay(true));
        this.bind('recipe-run', 'recipe', () => this.replay(false));
        this.update();
    }

    get recording() { return this.capturing || !!this.capture; }

    connection(connected: boolean, picker: boolean) {
        const sourceDetails = control<HTMLDetailsElement>('source-details');
        if (!this.connected || picker !== this.picker) sourceDetails.open = !picker;
        sourceDetails.dataset.manual = String(!picker);
        if (this.connected && !connected) {
            this.resetPromptCopy();
            control('recipe-status').textContent = this.capture ? 'Connection interrupted. Reconnect before reviewing the recording.' : '';
        }
        this.connected = connected;
        this.picker = picker;
        control('pick-source').hidden = !picker;
        control('job-path-label').hidden = picker;
        control('recipe-picker').hidden = !picker;
        this.update();
    }

    private bind(id: string, area: 'job' | 'recipe', action: () => Promise<void>) {
        control(id).addEventListener('click', () => this.work(area, action));
    }

    private async work(area: 'job' | 'recipe', action: () => Promise<void>) {
        if (!this.connected || this.busy) return;
        this.busy = true;
        this.update();
        const status = control(area + '-status');
        status.dataset.tone = 'busy';
        status.textContent = 'Working…';
        try {
            const verify = await this.guard();
            await action();
            await verify();
            status.dataset.tone = 'info';
            if (status.textContent === 'Working…') status.textContent = '';
        } catch (error) {
            status.dataset.tone = 'error';
            status.textContent = error instanceof Error ? error.message : String(error);
            if (area === 'job') status.scrollIntoView({ block: 'nearest' });
        } finally {
            this.busy = false;
            this.update();
        }
    }

    private update() {
        control<HTMLFieldSetElement>('job-controls').disabled = !this.connected || this.busy;
        control<HTMLFieldSetElement>('recipe-controls').disabled = !this.connected || this.busy;
        const ready = this.validJob();
        for (const name of ['job-save', 'job-preview', 'job-run']) control<HTMLButtonElement>(name).disabled = !ready;
        control('record-select').hidden = !!this.capture || !!this.draft;
        control('recording').hidden = !this.capture;
        control('record-review').hidden = !this.draft;
        control<HTMLButtonElement>('record-start').disabled = ![...this.targets.values()].some((target) => target.checked);
        control('recipe-loaded').hidden = !this.loaded;
        const description = this.loaded?.description ?? '';
        this.recipeDescription.textContent = description;
        this.recipeDescription.hidden = !description;
        this.copyPrompt.disabled = !this.connected || this.busy || !this.loaded;
        control('recipe-files').hidden = this.recipeRoute.value !== 'files';
        control<HTMLButtonElement>('recipe-run').disabled = this.recording || !this.loaded;
        control<HTMLButtonElement>('recipe-preview').disabled = this.recording || !this.loaded;
    }

    private async findTargets() {
        const snapshots = await readTextTargets(this.app);
        this.targets.clear();
        control('targets').replaceChildren(...snapshots.map(({ name }) => {
            const input = document.createElement('input');
            input.type = 'checkbox';
            input.addEventListener('change', () => this.update());
            this.targets.set(name, input);
            const item = document.createElement('label');
            item.append(input, name);
            return item;
        }));
        if (!snapshots.length) control('recipe-status').textContent = 'Give the text targets unique names, then find targets again.';
    }

    private async nameSelection() {
        if (this.recording || this.liveOperation()) throw new Error('Finish the current operation before naming a field.');
        const input = control<HTMLInputElement>('field-name');
        this.capturing = true;
        try {
            const guard = await this.guard();
            const name = await nameWordSelection(input.value, guard);
            input.value = '';
            await this.findTargets();
            const target = this.targets.get(name);
            if (target) target.checked = true;
            control('recipe-status').textContent = `Named the selection "${name}". Save the document to use it in a template job.`;
        } finally {
            this.capturing = false;
        }
    }

    private async startRecording() {
        const names = [...this.targets].filter(([, input]) => input.checked).map(([name]) => name);
        if (!names.length || names.length > maxTextTargets) throw new Error(`Choose up to ${maxTextTargets} text targets.`);
        if (this.liveOperation()) throw new Error('Wait for the current live operation to finish.');
        this.capturing = true;
        try {
            const verify = await this.guard();
            const snapshots = await readTextTargets(this.app);
            const selected = names.map((name) => {
                const target = snapshots.find((snapshot) => snapshot.name === name);
                if (!target) throw new Error(`Text target "${name}" is no longer available.`);
                return target;
            });
            await verify();
            this.capture = { selected, verify };
        } finally {
            this.capturing = false;
        }
        control('recipe-status').textContent = 'Recording. Edit the selected text in Office, then stop and review.';
    }

    private async stopRecording() {
        if (!this.capture) return;
        const active = this.capture;
        await active.verify();
        const snapshots = await readTextTargets(this.app);
        await active.verify();
        const changes: TextPreview[] = [];
        for (const prior of active.selected) {
            const after = snapshots.find((target) => target.name === prior.name && target.id === prior.id);
            if (!after) throw new Error(`Text target "${prior.name}" changed structure. Cancel the recording and select the current targets.`);
            if (after.value !== prior.value) changes.push({ target: prior.name, before: prior.value, after: after.value });
        }
        this.capture = undefined;
        if (!changes.length) {
            control('recipe-status').textContent = 'The selected text is unchanged.';
            return;
        }
        this.draft = { version: 1, app: this.app, text_changes: changes.map(({ target, after }) => ({ target, value: after })) };
        this.recipeName.value = '';
        this.recordDescription.value = '';
        changesList(control('record-changes'), changes);
        control('recipe-status').textContent = 'Review the changes and name the recipe.';
    }

    private async saveRecording() {
        if (!this.draft) return;
        const name = this.recipeName.value.trim();
        const description = this.recordDescription.value.trim() || undefined;
        await this.recipe({ action: 'save', name, draft: { ...this.draft, description } });
        this.draft = undefined;
        control('recipe-status').textContent = `Saved ${name}.`;
        await this.refreshRecipes(name);
    }

    private async refreshRecipes(selected = this.recipeList.value) {
        const { names: recipes = [] } = await this.recipe({ action: 'list' });
        options(this.recipeList, [['', recipes.length ? 'Choose a recipe' : 'No saved recipes yet'], ...names(recipes)], selected);
        await this.loadRecipe();
    }

    private async loadRecipe() {
        this.resetPromptCopy();
        this.loaded = undefined;
        this.parameters.clear();
        control('recipe-parameters').replaceChildren();
        changesList(control('recipe-result'), []);
        if (!this.recipeList.value) return;
        const { draft } = await this.recipe({ action: 'get', name: this.recipeList.value });
        if (!draft || draft.app !== this.app) throw new Error('Open a recipe for this Office app.');
        this.loaded = draft;
        for (const change of draft.text_changes) {
            if (!change.parameter || this.parameters.has(change.parameter)) continue;
            const input = document.createElement('input');
            this.parameters.set(change.parameter, input);
            control('recipe-parameters').append(label(change.parameter, input));
        }
    }

    private async replay(preview: boolean) {
        if (!this.loaded || this.recording) return;
        const saved = this.recipeRoute.value === 'files';
        const files = saved ? this.recipeFiles.value.split(/\r?\n/).map((path) => path.trim()).filter(Boolean) : undefined;
        const output = saved ? this.recipeOutput.value.trim() : undefined;
        if (saved && (!files?.length || !preview && !output)) throw new Error('Choose saved files and a new results folder.');
        changesList(control('recipe-result'), []);
        const { receipt } = await this.recipe({ action: 'apply', options: {
            name: this.recipeList.value, preview, files, output,
            parameters: Object.fromEntries([...this.parameters].map(([key, input]) => [key, input.value])),
        }});
        if (!receipt) throw new Error('The companion did not return a result.');
        changesList(control('recipe-result'), receipt.targets[0]?.text ?? []);
        control('recipe-status').textContent = preview ? `Checked ${receipt.targets.length} target file(s). Showing the first file.`
            : saved ? `Verified copies saved to ${output}.` : 'Text verified. Save the document in Office to keep the edits.';
    }

    private clearJobPreview() {
        changesList(control('job-result'), []);
        if (!this.busy) control('job-status').textContent = '';
    }

    private jobDraft(): DocumentJob {
        const source = { file: this.sourceFile.value.trim(), ... (this.sourceChoice.value ? JSON.parse(this.sourceChoice.value) : {}) } as DataSource;
        switch (this.jobMode.value) {
            case 'chart':
                return { version: 1, kind: 'refresh_powerpoint_chart', source, chart: this.chart.value, series: this.series.value,
                    category_column: this.category.value, value_column: this.value.value };
            case 'deck':
                return { version: 1, kind: 'repeat_powerpoint_slide', source, slide_id: Number(this.repeatSlide.value),
                    fields: this.readMappings(this.slideMappings) };
            default:
                return { version: 1, kind: 'fill_office_template', app: this.app, source, name_column: this.nameColumn.value,
                    fields: this.readMappings(this.mappings) };
        }
    }

    private readMappings(controls: Map<string, HTMLSelectElement>): DataBinding[] {
        return [...controls].flatMap(([target, select]) => select.value ? [{ target, source: select.value }] : []);
    }

    private validJob() {
        const draft = this.jobDraft();
        if (!draft.source.file || !this.inputs?.headers.length) return false;
        if (draft.kind === 'fill_office_template') return !!draft.name_column && draft.fields.length > 0;
        if (draft.kind === 'repeat_powerpoint_slide') return draft.slide_id > 0 && draft.fields.length > 0;
        return !!draft.chart && !!draft.series && !!draft.category_column && !!draft.value_column && draft.category_column !== draft.value_column;
    }

    private async inspect(draft: DocumentJob) {
        this.clearJobPreview();
        this.inputs = undefined;
        const name = control('source-name');
        name.textContent = draft.source.file.split(/[\\/]/).at(-1) ?? '';
        name.title = draft.source.file;
        this.inputs = await this.job<Inputs>({ action: 'document-inspect', source: draft.source });
        const { source_choices = [], headers, fields, slides = [], charts = [], source_issue } = this.inputs;
        const selected = JSON.stringify({ sheet: draft.source.sheet, table: draft.source.table });
        const choice = source_choices.map(({ selection, title }): [string, string] => [JSON.stringify(selection), title]);
        control('source-choice-label').hidden = choice.length === 0;
        options(this.sourceChoice, [['', 'Choose a worksheet or table'], ...choice], selected);
        const columns = [chooseColumn, ...names(headers)];
        this.renderMappings('mappings', this.mappings, fields, draft.kind === 'fill_office_template' ? draft.fields : []);
        const eligible = slides.filter((slide) => slide.id > 0 && slide.fields.length > 0);
        options(this.repeatSlide, [['', eligible.length ? 'Choose a slide' : 'No slides with named text'],
            ...eligible.map((slide): [string, string] => [String(slide.id),
                `Slide ${slide.number}${slide.title ? ' · ' + slide.title.slice(0, 80) : ''}`])],
            draft.kind === 'repeat_powerpoint_slide' ? String(draft.slide_id) : '');
        this.renderSlideMappings(draft.kind === 'repeat_powerpoint_slide' ? draft.fields : []);
        options(this.nameColumn, columns, draft.kind === 'fill_office_template' ? draft.name_column : '');
        options(this.chart, [['', 'Choose a chart'], ...names(charts.map((chart) => chart.name))],
            draft.kind === 'refresh_powerpoint_chart' ? draft.chart : '');
        this.renderSeries(draft.kind === 'refresh_powerpoint_chart' ? draft.series : '');
        options(this.category, columns, draft.kind === 'refresh_powerpoint_chart' ? draft.category_column : '');
        options(this.value, columns, draft.kind === 'refresh_powerpoint_chart' ? draft.value_column : '');
        this.renderMode();
        if (source_issue) control('job-status').textContent = source_issue;
        else if (headers.length && !fields.length && this.jobMode.value === 'fill') control('job-status').textContent =
            'Give the template editable named text targets, then save it in Office.';
    }

    private renderMappings(container: string, controls: Map<string, HTMLSelectElement>, targets: string[], selected: DataBinding[]) {
        const columns = [['', 'Skip field'] as [string, string], ...names(this.inputs?.headers ?? [])];
        controls.clear();
        control(container).replaceChildren(...targets.map((target) => {
            const select = document.createElement('select');
            options(select, columns, selected.find((field) => field.target === target)?.source);
            controls.set(target, select);
            return label(target, select);
        }));
    }

    private renderSlideMappings(selected: DataBinding[] = []) {
        const slide = this.inputs?.slides?.find(({ id }) => String(id) === this.repeatSlide.value);
        this.renderMappings('slide-mappings', this.slideMappings, slide?.fields ?? [], selected);
    }

    private renderSeries(selected = '') {
        const series = this.inputs?.charts?.find(({ name }) => name === this.chart.value)?.series ?? [];
        options(this.series, [['', 'Choose a series'], ...names(series)], selected);
        this.update();
    }

    private renderMode() {
        const fill = this.jobMode.value === 'fill';
        const deck = this.jobMode.value === 'deck';
        control('fill-fields').hidden = !fill || !this.inputs?.headers.length || !this.inputs.fields.length;
        control('repeat-fields').hidden = !deck || !this.inputs?.headers.length;
        control('chart-fields').hidden = this.jobMode.value !== 'chart' || !this.inputs?.headers.length;
        control('job-run').textContent = deck ? 'Create verified deck' : 'Create verified copies';
        this.update();
    }

    private async choose(action: string) {
        if (this.picker) return (await this.job<string[]>({ action }))[0] ?? '';
        const input = control<HTMLInputElement>('job-path');
        if (input.value.trim()) return input.value.trim();
        control<HTMLDetailsElement>('job-file-options').open = true;
        requestAnimationFrame(() => input.focus());
        throw new Error('Enter a full local path.');
    }

    private async openJob() {
        const path = await this.choose('pick-job');
        if (!path) return;
        const draft = await this.job<DocumentJob>({ action: 'document-open', path });
        this.jobMode.value = draft.kind === 'fill_office_template' ? 'fill' : draft.kind === 'repeat_powerpoint_slide' ? 'deck' : 'chart';
        this.sourceFile.value = draft.source.file;
        await this.inspect(draft);
    }

    private async saveJob() {
        const path = await this.choose('save-job-path');
        if (!path) return;
        await this.job({ action: 'document-save', path, draft: this.jobDraft() });
        control('job-status').textContent = `Saved ${path.split(/[\\/]/).at(-1)}.`;
    }

    private async runJob(preview: boolean) {
        this.clearJobPreview();
        const draft = this.jobDraft();
        const deck = draft.kind === 'repeat_powerpoint_slide';
        const path = preview ? '' : await this.choose(deck ? 'save-deck-path' : 'save-document-output');
        if (!preview && !path) return;
        const result = await this.job<DocumentPreview>({ action: preview ? 'document-preview' : 'document-run', path, draft });
        changesList(control('job-result'), result.sample ?? []);
        let message = `Verified results saved to ${path}.`;
        if (preview) {
            if (deck) message = `${result.rows} generated slides, ${result.slides} total. Previewing the first generated slide.`;
            else if (draft.kind === 'refresh_powerpoint_chart') message = `${result.rows} chart categories to update.`;
            else message = `${result.rows} documents to create. Previewing ${result.file}.`;
        }
        control('job-status').textContent = message;
    }
}
