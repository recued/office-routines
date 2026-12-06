import { WorkbookAdapter, UnverifiedWrite, supportsRecipePreview, supportsRecipeSum, type Batch, type Patch } from './excel.js';
import { RecipePane, type Request, type Reply } from './recipes.js';
import { WorkbookJobsPane, type WorkbookRequest } from './workbook-jobs.js';
import { DocumentPane, type DocumentRecipeRequest } from './document-pane.js';
import { applyLiveText, type LiveTextRequest, type OfficeApp } from './document-text.js';
import { applyOfficeCommands, commitOfficeCommands, saveOfficeDocument, undoOfficeCommands, type OfficeCommand } from './office-commands.js';
import { base64, exportOfficeDocument, type ExportFormat } from './office-export.js';

type Connection = { code: string } | { enrollment: string };
interface Link { socket: WebSocket; binding: string; base: number; document: string; workbook: string; pendingAlias?: string; picker?: boolean; workbookJobs?: boolean; desktopApp?: boolean }
interface WorkbookPreferences { alias?: string; disconnected?: boolean }
type Command = { id: string } & ({ type: 'snapshot'; tables: string[] } | { type: 'patch'; patch: Patch } |
    { type: 'document-text'; text: LiveTextRequest } |
    { type: 'office'; office: { commands: OfficeCommand[] } } |
    { type: 'office-undo'; office: { undo: { kind: string }[] } } |
    { type: 'office-commit'; office: { commit: { kind: string }[] } } |
    { type: 'office-save' } |
    { type: 'office-export'; office: { format: ExportFormat } });

const form = document.querySelector<HTMLFormElement>('#connection')!;
const code = document.querySelector<HTMLInputElement>('#pair-code')!;
const status = document.querySelector<HTMLElement>('#status')!;
const openDesktop = document.querySelector<HTMLButtonElement>('#open-desktop')!;
const desktopStatus = document.querySelector<HTMLElement>('#desktop-status')!;
const identity = document.querySelector<HTMLElement>('#identity')!;
const workbookID = document.querySelector<HTMLElement>('#workbook-id')!;
const connect = document.querySelector<HTMLButtonElement>('#connect')!;
const disconnect = document.querySelector<HTMLButtonElement>('#disconnect')!;
const reconnect = document.querySelector<HTMLButtonElement>('#reconnect')!;
const aliasForm = document.querySelector<HTMLFormElement>('#workbook-alias')!;
const alias = document.querySelector<HTMLInputElement>('#alias')!;
const aliasStatus = document.querySelector<HTMLElement>('#alias-status')!;
const saveAlias = document.querySelector<HTMLButtonElement>('#save-alias')!;
const connectionSettings = document.querySelector<HTMLDetailsElement>('#connection-settings')!;
const connectionOptions = document.querySelector<HTMLDetailsElement>('#connection-options')!;
const connectionState = document.querySelector<HTMLElement>('#connection-state')!;
const activeWorkbook = document.querySelector<HTMLElement>('#active-workbook')!;
const tabs = document.querySelector<HTMLElement>('#pane-tabs')!;
const jobsTab = document.querySelector<HTMLButtonElement>('#jobs-tab')!;
const recipesTab = document.querySelector<HTMLButtonElement>('#recipes-tab')!;
const jobsPanel = document.querySelector<HTMLElement>('#workbook-jobs')!;
const recipesPanel = document.querySelector<HTMLElement>('#recipes-pane')!;
const documentJobs = document.querySelector<HTMLElement>('#document-jobs')!;
const documentRecipes = document.querySelector<HTMLElement>('#document-recipes')!;
const encoder = new TextEncoder();
const frameLimit = 1024 * 1024;
const enrollmentKey = 'officeroutines.excel-enrollment.v1';
const workbookPreferenceKey = 'officeroutines.workbook-connection.v1:';
const legacyEnrollmentKey = 'officerelay.excel-enrollment.v1';
const legacyWorkbookPreferenceKey = 'officerelay.workbook-connection.v1:';

let officeReady = false;
let officeApp: OfficeApp = 'excel';
let enrollmentToken = migrateStorage(enrollmentKey, legacyEnrollmentKey);
let selectedDocument: string | undefined;
let savedAlias = '';
let pairing: Connection | undefined;
let link: Link | undefined;
let operation: Promise<void> | undefined;
let recipeID = 0;
let pendingRecipe: { id: string; resolve: (reply: unknown) => void; reject: (error: Error) => void } | undefined;
let pendingWorkbookJob: { id: string; resolve: (reply: unknown) => void; reject: (error: Error) => void } | undefined;
let workbookJobs: WorkbookJobsPane | undefined;
let documentPane: DocumentPane | undefined;
let selectedTab: 'jobs' | 'recipes' = 'jobs';
let wasConnected = false;
let retry = 500;

const adapter = new WorkbookAdapter((revision) => {
    const current = link;
    if (current?.binding && current.socket.readyState === WebSocket.OPEN) {
        try {
            current.socket.send(JSON.stringify({ type: 'invalidate', revision: revision - current.base }));
        } catch {
            current.socket.close();
        }
    }
});
const recipePane = new RecipePane(adapter, requestRecipe, workbookURL, () => !operation && !workbookJobs?.busy);
const documentNoun = () => officeApp === 'excel' ? 'workbook' : officeApp === 'word' ? 'document' : 'presentation';

const requestWorkbookJob: WorkbookRequest = <T>(request: Record<string, unknown>) => {
    const current = link;
    if (!current?.binding || !current.workbookJobs || current.socket.readyState !== WebSocket.OPEN) {
        return Promise.reject(new Error(`Connect the ${documentNoun()} to use jobs.`));
    }
    if (pendingWorkbookJob) return Promise.reject(new Error('A workbook job request is already running.'));
    const id = `workbook-job-${++recipeID}`;
    const payload = JSON.stringify({ type: 'workbook-job', id, job: request });
    if (encoder.encode(payload).length > frameLimit) {
        return Promise.reject(new Error('This request exceeds the pane limit. Narrow the selection.'));
    }
    return new Promise<T>((resolve, reject) => {
        pendingWorkbookJob = { id, resolve: (reply) => resolve(reply as T), reject };
        try {
            current.socket.send(payload);
        } catch (error) {
            pendingWorkbookJob = undefined;
            reject(error);
        }
    });
};

async function guardWorkbookJob(writing = false) {
    const current = link;
    const revision = adapter.revision;
    const check = async () => {
        const document = await workbookURL();
        if (!current?.binding || current !== link || document !== current.document ||
            current.socket.readyState !== WebSocket.OPEN) {
            throw new Error(`Reconnect the current ${documentNoun()} before running this job.`);
        }
        if (writing && (operation || recipePane.recording || adapter.revision !== revision)) {
            throw new Error('Finish any active Excel edits or recording, then preview again.');
        }
    };
    await check();
    return check;
}

function requestRecipe<T = Reply>(request: Request | DocumentRecipeRequest): Promise<T> {
    const current = link;
    if (!current?.binding || current.socket.readyState !== WebSocket.OPEN) {
        return Promise.reject(new Error(`Connect the ${documentNoun()} to use saved recipes.`));
    }
    if (pendingRecipe) return Promise.reject(new Error('A recipe request is already running.'));
    const id = `recipe-${++recipeID}`;
    return new Promise<T>((resolve, reject) => {
        pendingRecipe = { id, resolve: (reply) => resolve(reply as T), reject };
        try {
            current.socket.send(JSON.stringify({ type: 'recipe', id, recipe: request }));
        } catch (error) {
            pendingRecipe = undefined;
            reject(error);
        }
    });
}

function show(message: string, tone: 'error' | 'info' = 'info') {
    status.dataset.tone = tone;
    status.textContent = message;
    if (tone === 'error') connectionSettings.open = true;
}

function displayWorkbook(path: string) {
    let name = `Unsaved ${documentNoun()}`;
    if (path && !path.startsWith('session:')) {
        let location = path;
        try {
            if (path.includes('://')) location = new URL(path).pathname || path;
        } catch {
            // The identifier can be a literal workbook path.
        }
        const segment = location.split(/[\\/]/).filter(Boolean).at(-1) ?? '';
        try {
            name = decodeURIComponent(segment);
        } catch {
            name = segment;
        }
    }
    activeWorkbook.textContent = name || 'Office document';
    activeWorkbook.title = path;
}

function showTools() {
    const connected = !!link?.binding;
    const excel = officeApp === 'excel';
    const recipesAvailable = connected || recipePane.recording || !!documentPane?.recording;
    const canShowJobs = connected && link?.workbookJobs === true;
    const showJobs = canShowJobs && selectedTab === 'jobs';
    tabs.hidden = !recipesAvailable;
    jobsTab.hidden = !canShowJobs;
    jobsTab.setAttribute('aria-selected', String(showJobs));
    recipesTab.setAttribute('aria-selected', String(recipesAvailable && !showJobs));
    jobsTab.tabIndex = showJobs ? 0 : -1;
    recipesTab.tabIndex = showJobs ? -1 : 0;
    jobsTab.setAttribute('aria-controls', excel ? 'workbook-jobs' : 'document-jobs');
    recipesTab.setAttribute('aria-controls', excel ? 'recipes-pane' : 'document-recipes');
    jobsPanel.hidden = !excel || !showJobs;
    recipesPanel.hidden = !excel || !recipesAvailable || showJobs;
    documentJobs.hidden = excel || !showJobs;
    documentRecipes.hidden = excel || !recipesAvailable || showJobs;
}

function selectTool(tab: 'jobs' | 'recipes', focus = false) {
    if (!link?.binding || (tab === 'jobs' && !link.workbookJobs)) return;
    const changed = selectedTab !== tab;
    selectedTab = tab;
    showTools();
    if (focus) (tab === 'jobs' ? jobsTab : recipesTab).focus({ preventScroll: true });
    if (changed) window.scrollTo(0, 0);
}

jobsTab.addEventListener('click', () => selectTool('jobs'));
recipesTab.addEventListener('click', () => selectTool('recipes'));
tabs.addEventListener('keydown', (event) => {
    if (event.key === 'Home' && !jobsTab.hidden) selectTool('jobs', true);
    else if (event.key === 'End') selectTool('recipes', true);
    else if ((event.key === 'ArrowLeft' || event.key === 'ArrowRight') && !jobsTab.hidden) {
        selectTool(selectedTab === 'jobs' ? 'recipes' : 'jobs', true);
    } else return;
    event.preventDefault();
});

function readStorage(key: string): string | undefined {
    try {
        return localStorage.getItem(key) || undefined;
    } catch {
        return undefined;
    }
}

function store(key: string, value: string | undefined, legacyKey: string) {
    try {
        if (value === undefined) localStorage.removeItem(key);
        else localStorage.setItem(key, value);
        localStorage.removeItem(legacyKey);
    } catch {
        // The active pane can still use the enrollment to reconnect.
    }
}

function migrateStorage(key: string, legacyKey: string): string | undefined {
    const saved = readStorage(key);
    if (saved !== undefined) return saved;
    const previous = readStorage(legacyKey);
    if (previous !== undefined) store(key, previous, legacyKey);
    return previous;
}

function preferences(documentURL: string): WorkbookPreferences {
    try {
        const value = documentURL && migrateStorage(workbookPreferenceKey + documentURL, legacyWorkbookPreferenceKey + documentURL);
        return value ? JSON.parse(value) || {} : {};
    } catch {
        return {};
    }
}

function rememberWorkbook(disconnected: boolean) {
    if (!selectedDocument) return;
    const saved = savedAlias || disconnected ? JSON.stringify({ alias: savedAlias, disconnected }) : undefined;
    store(workbookPreferenceKey + selectedDocument, saved, legacyWorkbookPreferenceKey + selectedDocument);
}

function selectDocument(documentURL: string) {
    if (selectedDocument === documentURL) return;
    selectedDocument = documentURL;
    displayWorkbook(documentURL);
    savedAlias = preferences(documentURL).alias ?? '';
    alias.value = savedAlias;
    aliasStatus.textContent = '';
}

function workbookURL(): Promise<string> {
    const document = Office.context.document;
    if (typeof document.getFilePropertiesAsync !== 'function') return Promise.resolve(document.url || '');
    return new Promise((resolve, reject) => {
        document.getFilePropertiesAsync((result) => {
            if (result.status === Office.AsyncResultStatus.Succeeded) resolve(result.value.url || '');
            else reject(new Error(result.error?.message || `Office could not read the ${documentNoun()} path.`));
        });
    });
}

function updateControls() {
    const connected = !!link?.binding;
    openDesktop.hidden = !(connected && link?.desktopApp && link.workbookJobs);
    if (openDesktop.hidden) desktopStatus.hidden = true;
    if (connected !== wasConnected) {
        connectionSettings.open = !connected;
        wasConnected = connected;
    }
    connectionState.dataset.connected = String(connected);
    connectionState.textContent = connected ? 'Connected' : pairing ? 'Connecting' :
        !officeReady ? 'Starting' : enrollmentToken ? 'Disconnected' : `Pair ${documentNoun()}`;
    form.hidden = !officeReady || !!enrollmentToken || !!pairing;
    connectionOptions.hidden = !officeReady;
    connect.disabled = form.hidden;
    disconnect.hidden = !pairing;
    disconnect.textContent = link?.binding ? 'Disconnect' : 'Cancel';
    reconnect.hidden = !officeReady || !enrollmentToken || !!pairing;
    alias.disabled = !officeReady;
    saveAlias.disabled = !officeReady || (!!pairing && !link?.binding) || link?.pendingAlias !== undefined ||
        alias.value.trim() === savedAlias;
    recipePane.setConnected(connected && officeApp === 'excel', link?.picker === true);
    if (officeApp === 'excel' && link?.workbookJobs && !workbookJobs) {
        workbookJobs = new WorkbookJobsPane(jobsPanel, requestWorkbookJob, () => link?.workbook ?? '', guardWorkbookJob, () => adapter.pickTemplateCell());
    }
    workbookJobs?.connection(link?.workbookJobs === true, link?.picker === true);
    documentPane?.connection(connected, link?.picker === true);
    showTools();
}

function clearLink() {
    const current = link;
    link = undefined;
    pendingRecipe?.reject(new Error('The connection closed before the recipe request returned.'));
    pendingRecipe = undefined;
    pendingWorkbookJob?.reject(new Error('The connection closed before the workbook job returned.'));
    pendingWorkbookJob = undefined;
    identity.hidden = true;
    if (current?.pendingAlias !== undefined) aliasStatus.textContent = 'The connection closed before the alias was saved.';
    return current;
}

function release() {
    pairing = undefined;
    clearLink()?.socket.close();
    updateControls();
}

function showIdentity(workbook: string, shortcut?: string) {
    workbookID.textContent = shortcut && workbook !== shortcut ? `${workbook} (${shortcut})` : workbook;
    identity.hidden = !workbook;
    displayWorkbook(selectedDocument || workbook);
}

async function open(settings: Connection) {
    let documentURL: string;
    try {
        documentURL = await workbookURL();
    } catch (error) {
        if (pairing === settings) {
            release();
            show(error instanceof Error ? error.message : String(error), 'error');
        }
        return;
    }
    if (pairing !== settings || link) return;
    selectDocument(documentURL);
    const automatic = 'enrollment' in settings;
    const shortcut = savedAlias;
    const socketScheme = location.protocol === 'http:' ? 'ws' : 'wss';
    const socket = new WebSocket(`${socketScheme}://${location.host}/bridge`);
    const current: Link = { socket, binding: '', base: 0, document: documentURL, workbook: '' };
    link = current;
    socket.onopen = () => {
        const credential = automatic ? { enrollment: settings.enrollment } :
            { pair_code: settings.code };
        const app = officeApp === 'excel' ? {} : { app: officeApp };
        const cellValues = officeApp === 'excel' && Office.context.requirements.isSetSupported('ExcelApi', '1.16');
        const recipeSum = officeApp === 'excel' && supportsRecipeSum();
        // A PowerPoint that copies slides can undo a removal; one that cannot refuses it.
        const slideCopies = officeApp === 'powerpoint' ? { slide_copies: Office.context.requirements.isSetSupported('PowerPointApi', '1.8') } : {};
        socket.send(JSON.stringify({
            protocol: 1, document: documentURL, workbook: shortcut, office_commands: true, cell_values: cellValues,
            recipe_selection: officeApp === 'excel', recipe_row_selection: cellValues,
            recipe_sum: recipeSum, recipe_sum_edits: recipeSum && cellValues,
            recipe_sums: recipeSum && cellValues, recipe_named_sums: recipeSum && cellValues,
            recipe_row_sums: recipeSum && cellValues,
            recipe_preview: officeApp === 'excel' && supportsRecipePreview(),
            ...slideCopies, ...app, ...credential,
        }));
    };
    socket.onmessage = (event) => {
        if (link !== current) return;
        const message = JSON.parse(event.data);
        if (!current.binding) {
            if (message.type === 'ready' && typeof message.binding === 'string' && message.binding) {
                current.binding = message.binding;
                current.picker = message.picker === true;
                current.desktopApp = message.desktop_app === true;
                current.workbookJobs = message.workbook_jobs === true;
                current.base = adapter.revision;
                const enrollment: unknown = message.enrollment;
                if (typeof enrollment === 'string' && enrollment) {
                    enrollmentToken = enrollment;
                    store(enrollmentKey, enrollment, legacyEnrollmentKey);
                    pairing = { enrollment };
                }
                rememberWorkbook(false);
                retry = 500;
                current.workbook = message.workbook || shortcut;
                showIdentity(current.workbook, message.alias);
                show(documentURL ? 'Connected.' : `Connected to an unsaved ${documentNoun()}.`);
                updateControls();
            } else if (automatic && message.code === 'workbook_connected') {
                socket.close();
            } else {
                if (automatic && message.code === 'pairing_required') {
                    enrollmentToken = undefined;
                    store(enrollmentKey, undefined, legacyEnrollmentKey);
                }
                release();
                show(message.message || 'Could not connect to OfficeRoutines.', 'error');
            }
            return;
        }
        if (message.type === 'alias') {
            const requested = current.pendingAlias;
            if (requested === undefined) return;
            current.pendingAlias = undefined;
            if (!message.message) {
                savedAlias = requested;
                rememberWorkbook(false);
                showIdentity(current.workbook, message.alias);
            }
            aliasStatus.textContent = message.message || 'Alias saved.';
            updateControls();
            return;
        }
        if (message.type === 'recipe') {
            const pending = pendingRecipe;
            if (!pending || pending.id !== message.id) return;
            pendingRecipe = undefined;
            if (message.message) pending.reject(new Error(message.message));
            else pending.resolve(message.recipes ?? {});
            return;
        }
        if (message.type === 'workbook-job') {
            const pending = pendingWorkbookJob;
            if (!pending || pending.id !== message.id) return;
            pendingWorkbookJob = undefined;
            if (message.message) pending.reject(new Error(message.message));
            else pending.resolve(message.job);
            return;
        }
        if (operation) {
            socket.close(1002, 'An operation is already running');
            return;
        }
        operation = execute(current, message as Command).catch(() => { socket.close(); }).finally(() => { operation = undefined; });
    };
    socket.onclose = () => {
        const reconnect = pairing;
        if (link !== current || !reconnect) return;
        clearLink();
        show(`Reconnecting ${documentNoun()}…`);
        updateControls();
        window.setTimeout(async () => {
            // An Excel call can outlive the socket. Wait for its actual outcome.
            await operation;
            if (pairing === reconnect && !link) await open(reconnect);
        }, retry);
        retry = Math.min(retry * 2, 5000);
    };
}

async function send(socket: WebSocket, payload: string) {
    while (socket.readyState === WebSocket.OPEN && socket.bufferedAmount > frameLimit) {
        await new Promise<void>((resolve) => window.setTimeout(resolve, 20));
    }
    if (socket.readyState !== WebSocket.OPEN) throw new Error('Connection to OfficeRoutines closed.');
    socket.send(payload);
}

async function sendBatch(socket: WebSocket, id: string, revision: number, batch: Batch) {
    const payload = JSON.stringify({ type: 'batch', id, revision, batch });
    if (encoder.encode(payload).length <= frameLimit) {
        await send(socket, payload);
        return;
    }
    if (!batch.rows || batch.rows.length <= 1) throw new Error('A table row exceeds the live snapshot frame limit.');
    const middle = Math.ceil(batch.rows.length / 2);
    await sendBatch(socket, id, revision, { table: batch.table, rows: batch.rows.slice(0, middle) });
    await sendBatch(socket, id, revision, { table: batch.table, rows: batch.rows.slice(middle) });
}

async function execute(current: Link, command: Command) {
    const { socket, base, binding } = current;
    const id = command.id;
    const checkWorkbook = async () => {
        const documentURL = await workbookURL();
        if (link !== current || socket.readyState !== WebSocket.OPEN) {
            throw new Error(`The ${documentNoun()} was disconnected.`);
        }
        if (documentURL !== current.document) {
            throw new Error(`The selected ${documentNoun()} changed paths.`);
        }
    };
    try {
        if (await workbookURL() !== current.document) {
            socket.close(1008, 'The workbook path changed');
            return;
        }
        if (command.type === 'snapshot') {
            const revision = adapter.revision - base;
            const result = await adapter.snapshot(command.tables, (batch) => sendBatch(socket, id, revision, batch));
            await checkWorkbook();
            await send(socket, JSON.stringify({ type: 'done', id, ...result, revision: result.revision - base }));
        } else if (command.type === 'patch') {
            if (!command.patch.preview && workbookJobs?.busy) throw new Error('Finish the workbook job before writing to Excel.');
            if (!command.patch.preview && recipePane.recording) throw new Error('Finish or cancel the current recording before writing.');
            if (command.patch.version.binding !== binding) throw new Error('The workbook connection changed. Start a fresh job.');
            const result = await adapter.patch(command.patch, base + command.patch.version.revision, checkWorkbook);
            const reply = { type: 'done', id, ...result, revision: result.revision - base };
            let payload = JSON.stringify(reply);
            if (reply.edit_preview && encoder.encode(payload).length > frameLimit) {
                const preview = reply.edit_preview;
                preview.omitted = (preview.omitted ?? 0) + preview.edits.length;
                preview.edits = [];
                payload = JSON.stringify(reply);
            }
            await send(socket, payload);
        } else if (command.type === 'office') {
            const reading = command.office.commands.every((item) => ['get', 'query', 'view'].includes(item.command));
            if (!reading && workbookJobs?.busy) throw new Error('Finish the workbook job before changing the document.');
            if (!reading && (recipePane.recording || documentPane?.recording)) throw new Error('Finish or cancel the current recording before writing.');
            const office = await applyOfficeCommands(officeApp, command.office.commands, checkWorkbook, frameLimit / 2);
            await send(socket, JSON.stringify({ type: 'done', id, office }));
        } else if (command.type === 'office-undo') {
            await undoOfficeCommands(officeApp, command.office.undo);
            await send(socket, JSON.stringify({ type: 'done', id }));
        } else if (command.type === 'office-commit') {
            await commitOfficeCommands(officeApp, command.office.commit);
            await send(socket, JSON.stringify({ type: 'done', id }));
        } else if (command.type === 'office-save') {
            await saveOfficeDocument(officeApp);
            await send(socket, JSON.stringify({ type: 'done', id }));
        } else if (command.type === 'office-export') {
            // Each slice is its own frame: 512 KiB of bytes is about 700 KB of base64.
            const office = await exportOfficeDocument(command.office.format, 512 * 1024, (slice, index, count) =>
                send(socket, JSON.stringify({ type: 'export', id, slice_index: index, slice_count: count, data: base64(slice) })));
            await send(socket, JSON.stringify({ type: 'done', id, export: office }));
        } else if (command.type === 'document-text' && officeApp !== 'excel') {
            if (!command.text.preview && documentPane?.recording) throw new Error('Finish or cancel the current recording before writing.');
            const text = await applyLiveText(officeApp, command.text, checkWorkbook, frameLimit - 1024);
            await send(socket, JSON.stringify({ type: 'done', id, text }));
        } else {
            throw new Error('Unsupported companion command.');
        }
    } catch (error) {
        if (socket.readyState === WebSocket.OPEN) {
            const message = error instanceof Error ? error.message : String(error);
            await send(socket, JSON.stringify({ type: 'error', id, message, uncertain: error instanceof UnverifiedWrite }));
        }
    }
}

async function start(settings: Connection) {
    pairing = settings;
    updateControls();
    retry = 500;
    show(`Connecting ${documentNoun()}…`);
    await operation;
    if (pairing === settings && !link) await open(settings);
}

openDesktop.addEventListener('click', async () => {
    if (openDesktop.hidden || openDesktop.disabled) return;
    const current = link;
    openDesktop.disabled = true;
    desktopStatus.hidden = true;
    try {
        await requestWorkbookJob({ action: 'open-desktop' });
    } catch (error) {
        if (link === current) {
            desktopStatus.textContent = error instanceof Error ? error.message : String(error);
            desktopStatus.hidden = false;
        }
    } finally {
        openDesktop.disabled = false;
    }
});

form.addEventListener('submit', async (event) => {
    event.preventDefault();
    if (pairing || connect.disabled || !form.reportValidity()) return;
    const settings = { code: code.value.trim() };
    code.value = '';
    await start(settings);
});

disconnect.addEventListener('click', () => {
    rememberWorkbook(true);
    release();
    show('Disconnected.');
});

reconnect.addEventListener('click', async () => {
    if (!officeReady || pairing) return;
    enrollmentToken = readStorage(enrollmentKey) || enrollmentToken;
    if (!enrollmentToken) return;
    rememberWorkbook(false);
    await start({ enrollment: enrollmentToken });
});

alias.addEventListener('input', () => {
    aliasStatus.textContent = '';
    updateControls();
});

aliasForm.addEventListener('submit', (event) => {
    event.preventDefault();
    if (saveAlias.disabled || !aliasForm.reportValidity()) return;
    const requested = alias.value.trim();
    const current = link;
    if (current?.binding) {
        current.pendingAlias = requested;
        aliasStatus.textContent = 'Saving alias…';
        try {
            current.socket.send(JSON.stringify({ type: 'alias', alias: requested }));
        } catch {
            current.socket.close();
        }
    } else {
        savedAlias = requested;
        rememberWorkbook(preferences(selectedDocument ?? '').disconnected === true);
        aliasStatus.textContent = 'Alias saved.';
    }
    updateControls();
});

window.addEventListener('storage', async (event) => {
    if (event.key !== enrollmentKey || !event.newValue || event.newValue === enrollmentToken) return;
    enrollmentToken = event.newValue;
    updateControls();
    if (officeReady && !pairing && !preferences(selectedDocument ?? '').disconnected) {
        await start({ enrollment: enrollmentToken });
    }
});

Office.onReady(async ({ host }) => {
    const profile = host === Office.HostType.Excel ? { app: 'excel', api: 'ExcelApi', version: '1.9' } as const :
        host === Office.HostType.Word ? { app: 'word', api: 'WordApi', version: '1.5' } as const :
        host === Office.HostType.PowerPoint ? { app: 'powerpoint', api: 'PowerPointApi', version: '1.4' } as const : undefined;
    if (!profile || !Office.context.requirements.isSetSupported(profile.api, profile.version)) {
        show(profile ? `This Office app needs ${profile.api} ${profile.version} or later.` :
            'Open the OfficeRoutines pane in Excel, Word, or PowerPoint.', 'error');
        return;
    }
    try {
        officeApp = profile.app;
        if (officeApp === 'excel') {
            await adapter.watch();
        } else {
            document.querySelector<HTMLElement>('#document-id-label')!.textContent =
                officeApp === 'word' ? 'Document ID' : 'Presentation ID';
            documentPane = new DocumentPane(officeApp, requestWorkbookJob, requestRecipe, guardWorkbookJob, () => !!operation);
        }
        const documentURL = await workbookURL();
        selectDocument(documentURL);
        officeReady = true;
        updateControls();
        if (enrollmentToken && !preferences(documentURL).disconnected) {
            await start({ enrollment: enrollmentToken });
        } else if (enrollmentToken) {
            show('Disconnected.');
        } else {
            show('Enter the pairing code from the companion.');
        }
    } catch (error) {
        show(`Could not set up the ${documentNoun()}. ${error instanceof Error ? error.message : String(error)}`, 'error');
    }
});
