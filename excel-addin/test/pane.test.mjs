import assert from 'node:assert/strict';
import test from 'node:test';

test('saved enrollment reconnects workbooks by path and remembers a deliberate disconnect', async () => {
    const storage = new Map();
    const pending = [];
    const sockets = [];
    class Socket {
        static OPEN = 1;
        readyState = Socket.OPEN;
        sent = [];
        constructor() { sockets.push(this); }
        send(message) { this.sent.push(JSON.parse(message)); }
        close() {
            this.readyState = 3;
            this.onclose?.();
        }
        hello() {
            this.onopen();
            return this.sent[0];
        }
        receive(message) { this.onmessage({ data: JSON.stringify(message) }); }
    }
    globalThis.WebSocket = Socket;
    globalThis.location = { host: 'localhost:8765' };
    globalThis.localStorage = {
        getItem: (key) => storage.get(key) ?? null,
        setItem: (key, value) => storage.set(key, value),
        removeItem: (key) => storage.delete(key),
    };
    globalThis.window = { setTimeout: (callback) => pending.push(callback), addEventListener() {} };
    const events = { add() {} };
    globalThis.Excel = {
        async run(callback) {
            return callback({
                workbook: {
                    worksheets: { onChanged: events, onCalculated: events, onAdded: events, onDeleted: events },
                    tables: { onAdded: events, onDeleted: events },
                },
                async sync() {},
            });
        },
    };

    async function loadPane(name, file, { host = 'Excel', isSetSupported = () => true } = {}) {
        const elements = new Map();
        globalThis.document = {
            querySelector(selector) {
                const element = {
                    disabled: true,
                    value: '',
                    dataset: {},
                    setAttribute() {},
                    replaceChildren(...children) { this.children = children; },
                    addEventListener(event, handler) { this[event] = handler; },
                    reportValidity() { return true; },
                    querySelectorAll() { return []; },
                };
                elements.set(selector, element);
                return element;
            },
        };
        let ready;
        globalThis.Office = {
            HostType: { Excel: 'Excel', Word: 'Word', PowerPoint: 'PowerPoint' },
            AsyncResultStatus: { Succeeded: 'succeeded' },
            context: {
                document: {
                    url: file.url,
                    getFilePropertiesAsync(callback) { callback({ status: 'succeeded', value: { url: file.url } }); },
                },
                requirements: { isSetSupported },
            },
            onReady: (handler) => { ready = handler; },
        };
        await import(`../dist/pane.js?${name}`);
        await ready({ host });
        return elements;
    }

    const catalog = 'file:///tmp/catalog.xlsx';
    const first = await loadPane('catalog', { url: catalog });
    assert.equal(first.get('#connection').hidden, false);
    assert.equal(first.get('#disconnect').hidden, true);
    assert.equal(first.get('#reconnect').hidden, true);
    first.get('#pair-code').value = 'initial-code';
    await first.get('#connection').submit({ preventDefault() {} });
    const paired = sockets.at(-1);
    const documentTools = {
        office_commands: true, cell_values: true, recipe_selection: true, recipe_row_selection: true, recipe_sum: true, recipe_sum_edits: true,
        recipe_sums: true, recipe_named_sums: true, recipe_row_sums: true, recipe_preview: true,
    };
    assert.deepEqual(paired.hello(), { protocol: 1, document: catalog, workbook: '', pair_code: 'initial-code', ...documentTools });
    paired.receive({ type: 'ready', binding: 'first', workbook: '/tmp/catalog.xlsx', enrollment: 'saved-credential' });
    assert.equal(first.get('#pair-code').value, '');
    assert.equal(first.get('#connection').hidden, true);
    assert.equal(first.get('#disconnect').hidden, false);
    assert.equal(first.get('#reconnect').hidden, true);
    assert.equal(first.get('#workbook-id').textContent, '/tmp/catalog.xlsx');
    paired.close();
    await pending.shift()();
    const reconnected = sockets.at(-1);
    assert.notEqual(reconnected, paired);
    assert.deepEqual(reconnected.hello(), { protocol: 1, document: catalog, workbook: '', enrollment: 'saved-credential', ...documentTools });

    const report = 'file:///tmp/report.xlsx';
    const file = { url: report };
    const second = await loadPane('report', file);
    const automatic = sockets.at(-1);
    assert.notEqual(automatic, reconnected);
    assert.deepEqual(automatic.hello(), { protocol: 1, document: report, workbook: '', enrollment: 'saved-credential', ...documentTools });
    automatic.receive({ type: 'ready', binding: 'report', workbook: '/tmp/report.xlsx' });
    second.get('#alias').value = 'report';
    second.get('#alias').input();
    second.get('#workbook-alias').submit({ preventDefault() {} });
    assert.deepEqual(automatic.sent.at(-1), { type: 'alias', alias: 'report' });
    automatic.receive({ type: 'alias', alias: 'report' });
    assert.equal(automatic.readyState, Socket.OPEN);
    assert.equal(sockets.at(-1), automatic);
    assert.equal(second.get('#workbook-id').textContent, '/tmp/report.xlsx (report)');
    second.get('#alias').value = 'unsubmitted';
    second.get('#alias').input();
    second.get('#disconnect').click();
    const enrollment = 'officeroutines.excel-enrollment.v1';
    const preference = 'officeroutines.workbook-connection.v1:' + report;
    storage.set('officerelay.excel-enrollment.v1', storage.get(enrollment));
    storage.set('officerelay.workbook-connection.v1:' + report, storage.get(preference));
    storage.delete(enrollment);
    storage.delete(preference);
    const reopened = await loadPane('report-reopened', file);
    assert.equal(sockets.at(-1), automatic);
    assert.equal(reopened.get('#status').textContent, 'Disconnected.');
    assert.equal(reopened.get('#alias').value, 'report');
    assert.equal(reopened.get('#disconnect').hidden, true);
    assert.equal(reopened.get('#reconnect').hidden, false);
    assert.equal(storage.get(enrollment), 'saved-credential');
    assert.equal(storage.has('officerelay.workbook-connection.v1:' + report), false);
    await reopened.get('#reconnect').click();
    const restored = sockets.at(-1);
    assert.deepEqual(restored.hello(), { protocol: 1, document: report, workbook: 'report', enrollment: 'saved-credential', ...documentTools });
    restored.receive({ type: 'ready', binding: 'new-report', workbook: '/tmp/report.xlsx', alias: 'report' });
    assert.equal(reopened.get('#workbook-id').textContent, '/tmp/report.xlsx (report)');

    file.url = 'file:///tmp/report-copy.xlsx';
    restored.receive({ type: 'snapshot', id: 'old-path', tables: ['Totals'] });
    await new Promise(setImmediate);
    assert.equal(restored.readyState, 3);
    await pending.shift()();
    assert.deepEqual(sockets.at(-1).hello(), { protocol: 1, document: file.url, workbook: '', enrollment: 'saved-credential', ...documentTools });

    // A PowerPoint pane says whether it can copy a slide, which undoing a removal needs.
    for (const copies of [true, false]) {
        const deck = { url: `file:///tmp/deck-${copies}.pptx` };
        await loadPane(`deck-${copies}`, deck, {
            host: 'PowerPoint', isSetSupported: (set, version) => copies || !(set === 'PowerPointApi' && version === '1.8'),
        });
        assert.deepEqual(sockets.at(-1).hello(), { protocol: 1, document: deck.url, workbook: '', enrollment: 'saved-credential',
            office_commands: true, cell_values: false, recipe_selection: false, recipe_row_selection: false, recipe_sum: false, recipe_sum_edits: false,
            recipe_sums: false, recipe_named_sums: false, recipe_row_sums: false, recipe_preview: false, slide_copies: copies, app: 'powerpoint' });
    }
});
