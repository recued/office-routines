import { WorkbookAdapter, UnverifiedWrite, type Batch, type Patch } from './excel.js';

interface Pairing { workbook: string; code: string }
interface Link { socket: WebSocket; binding: string; base: number }
type Command = { id: string } & ({ type: 'snapshot'; tables: string[] } | { type: 'patch'; patch: Patch });

const form = document.querySelector<HTMLFormElement>('#connection')!;
const alias = document.querySelector<HTMLInputElement>('#workbook')!;
const code = document.querySelector<HTMLInputElement>('#pair-code')!;
const status = document.querySelector<HTMLElement>('#status')!;
const connect = document.querySelector<HTMLButtonElement>('#connect')!;
const disconnect = document.querySelector<HTMLButtonElement>('#disconnect')!;
const encoder = new TextEncoder();
const frameLimit = 1024 * 1024;

let pairing: Pairing | undefined;
let link: Link | undefined;
let operation: Promise<void> | undefined;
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

function show(message: string) { status.textContent = message; }

function release() {
    pairing = undefined;
    link?.socket.close();
    link = undefined;
    connect.disabled = false;
    disconnect.disabled = true;
}

function open(settings: Pairing) {
    const socket = new WebSocket(`wss://${location.host}/bridge`);
    const current = { socket, binding: '', base: 0 };
    link = current;
    socket.onopen = () => {
        socket.send(JSON.stringify({ protocol: 1, workbook: settings.workbook, pair_code: settings.code }));
    };
    socket.onmessage = (event) => {
        if (link !== current) return;
        const message = JSON.parse(event.data);
        if (!current.binding) {
            if (message.type === 'ready' && typeof message.binding === 'string' && message.binding) {
                current.binding = message.binding;
                current.base = adapter.revision;
                retry = 500;
                show(`Connected as ${settings.workbook}.`);
            } else {
                release();
                show(message.message || 'Could not connect to OfficeRelay.');
            }
            return;
        }
        if (operation) {
            socket.close(1002, 'An operation is already running');
            return;
        }
        operation = execute(current, message as Command).catch(() => { socket.close(); }).finally(() => { operation = undefined; });
    };
    socket.onclose = () => {
        if (link !== current || pairing !== settings) return;
        link = undefined;
        show(`Reconnecting ${settings.workbook}…`);
        window.setTimeout(async () => {
            // An Excel call can outlive the socket. Wait for its actual outcome.
            await operation;
            if (pairing === settings && !link) open(settings);
        }, retry);
        retry = Math.min(retry * 2, 5000);
    };
}

async function send(socket: WebSocket, payload: string) {
    while (socket.readyState === WebSocket.OPEN && socket.bufferedAmount > frameLimit) {
        await new Promise<void>((resolve) => window.setTimeout(resolve, 20));
    }
    if (socket.readyState !== WebSocket.OPEN) throw new Error('Connection to OfficeRelay closed.');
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
    try {
        if (command.type === 'snapshot') {
            const revision = adapter.revision - base;
            const result = await adapter.snapshot(command.tables, (batch) => sendBatch(socket, id, revision, batch));
            await send(socket, JSON.stringify({ type: 'done', id, ...result, revision: result.revision - base }));
        } else if (command.type === 'patch') {
            if (command.patch.version.binding !== binding) throw new Error('The workbook connection changed. Start a fresh job.');
            const result = await adapter.patch(command.patch, base + command.patch.version.revision);
            await send(socket, JSON.stringify({ type: 'done', id, ...result, revision: result.revision - base }));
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

form.addEventListener('submit', async (event) => {
    event.preventDefault();
    if (pairing || connect.disabled || !form.reportValidity()) return;
    const settings = { workbook: alias.value.trim(), code: code.value.trim() };
    code.value = '';
    pairing = settings;
    connect.disabled = true;
    disconnect.disabled = false;
    retry = 500;
    show(`Connecting ${settings.workbook}…`);
    await operation;
    if (pairing === settings && !link) open(settings);
});

disconnect.addEventListener('click', () => {
    release();
    show('Disconnected.');
});

Office.onReady(async ({ host }) => {
    if (host !== Office.HostType.Excel || !Office.context.requirements.isSetSupported('ExcelApi', '1.9')) {
        show('Open this add-in in Excel with ExcelApi 1.9 or later.');
        return;
    }
    try {
        await adapter.watch();
        connect.disabled = false;
        show('Enter the pairing code from the companion.');
    } catch (error) {
        show(`Could not watch workbook changes. ${error instanceof Error ? error.message : String(error)}`);
    }
});
