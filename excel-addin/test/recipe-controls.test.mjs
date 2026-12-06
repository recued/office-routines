import assert from 'node:assert/strict';
import test from 'node:test';
import { DocumentPane } from '../dist/document-pane.js';
import { RecipePane } from '../dist/recipes.js';

function recipeControls() {
    const elements = new Map();
    function element(tag) {
        return {
            tag, children: [], value: '', checked: false, dataset: {},
            addEventListener(event, handler) { this[event] = handler; },
            reportValidity() { return true; },
            remove() {},
            focus() { this.focused = true; },
            select() { this.selected = true; },
            setAttribute(key, value) { this[key] = value; },
            append(node) { this.children.push(node); },
            replaceChildren(...nodes) { this.children = nodes; },
            querySelectorAll(tag) { return this.children.flatMap((node) => node.tag === tag ? [node] : node.querySelectorAll(tag)); },
        };
    }
    globalThis.document = {
        createElement: element,
        querySelector(id) {
            if (!elements.has(id)) elements.set(id, element(id));
            return elements.get(id);
        },
    };
    return (id) => elements.get('#' + id);
}

function mockClipboard(t, writeText) {
    const previous = Object.getOwnPropertyDescriptor(globalThis, 'navigator');
    Object.defineProperty(globalThis, 'navigator', { configurable: true, value: { clipboard: { writeText } } });
    t.after(() => {
        if (previous) Object.defineProperty(globalThis, 'navigator', previous);
        else delete globalThis.navigator;
    });
}

test('copies the selected Excel recipe and offers the prompt for manual copying when clipboard access fails', async (t) => {
    const get = recipeControls();
    const copied = [];
    let clipboardDenied = false;
    mockClipboard(t, async (prompt) => {
        if (clipboardDenied) throw new Error('Clipboard access denied');
        copied.push(prompt);
    });
    const requests = [];
    const pane = new RecipePane(null, async (request) => {
        requests.push(request);
        if (request.action === 'list') return { names: ['weekly-review'] };
        if (request.action === 'get') return { draft: {
            version: 1, table: 'Sales', key: 'Branch', changes: [{ row: 'North', column: 'Status', parameter: 'status' }],
        } };
        throw new Error('unexpected recipe request');
    }, async () => '', () => true);
    pane.setConnected(true);
    const copy = get('recipe-copy-prompt');
    assert.equal(copy.disabled, true);
    await get('recipe-refresh').click();
    await get('recipe-list').querySelectorAll('button')[0].click();
    get('recipe-parameters').querySelectorAll('input')[0].value = 'Reviewed';
    await copy.click();
    assert.deepEqual(copied, [
        'Apply my saved OfficeRoutines recipe `weekly-review` to the open Excel workbook at [connected file path or alias].\n'
        + 'Set recipe parameter `status` to [value for status].',
    ]);
    assert.equal(get('recipe-copy-status').textContent, 'AI prompt copied.');

    clipboardDenied = true;
    get('recipe-route-saved').checked = true;
    get('recipe-route').change();
    await copy.click();
    const fallback = get('recipe-ai-prompt');
    assert.equal(fallback.hidden, false);
    assert.equal(fallback.selected, true);
    assert.equal(fallback.value,
        'Apply my saved OfficeRoutines recipe `weekly-review` to [full paths to saved XLSX files]. '
        + 'Save verified copies in [full path to a new output folder].\n'
        + 'Set recipe parameter `status` to [value for status].');
    get('recipe-route-saved').checked = false;
    get('recipe-route').change();
    assert.equal(fallback.hidden, true);
    assert.equal(fallback.value, '');
    assert.deepEqual(requests, [{ action: 'list' }, { action: 'get', name: 'weekly-review' }]);
});

test('copies the matching saved-file prompt in the Word and PowerPoint panes', async (t) => {
    const copied = [];
    mockClipboard(t, async (prompt) => { copied.push(prompt); });
    for (const [app, extension] of [['word', 'DOCX'], ['powerpoint', 'PPTX']]) {
        const get = recipeControls();
        const name = `${app}-review`;
        const requests = [];
        const pane = new DocumentPane(app, async () => { throw new Error('unexpected job request'); }, async (request) => {
            requests.push(request);
            if (request.action === 'list') return { names: [name] };
            if (request.action === 'get') return { draft: {
                version: 1, app, text_changes: [{ target: 'Title', parameter: 'title' }],
            } };
            throw new Error('unexpected recipe request');
        }, async () => async () => {}, () => false);
        pane.connection(true, false);
        await get('doc-recipe-refresh').click();
        const recipes = get('doc-recipe-list');
        assert.ok(recipes.children.some((option) => option.value === name));
        recipes.value = name;
        await recipes.change();
        get('doc-recipe-route').value = 'files';
        get('doc-recipe-route').change();
        await get('doc-recipe-copy-prompt').click();
        assert.equal(copied.at(-1),
            'Apply my saved OfficeRoutines recipe `' + name + '` to [full paths to saved ' + extension + ' files]. '
            + 'Save verified copies in [full path to a new output folder].\n'
            + 'Set recipe parameter `title` to [value for title].');
        assert.deepEqual(requests, [{ action: 'list' }, { action: 'get', name }]);
    }
    assert.equal(copied.length, 2);
});

test('choosing a recipe and its target leaves replay to the explicit run action', async () => {
    const get = recipeControls();
    const requests = [];
    const pane = new RecipePane(null, async (request) => {
        requests.push(request);
        switch (request.action) {
        case 'list':
            return { names: ['week-end'] };
        case 'get':
            return { draft: { version: 1, table: 'Totals', key: 'branch', changes: [{ row: 'North', column: 'Reviewed', value: true }] } };
        case 'apply':
            return { receipt: { targets: [{ workbook: '/tmp/north.xlsx', rows: 1, cells: 1 }],
                preview_id: request.options.preview ? 'a'.repeat(64) : request.options.preview_id } };
        default:
            throw new Error('unexpected recipe request');
        }
    }, async () => '', () => true);
    pane.setConnected(true);

    await get('recipe-refresh').click();
    const choice = get('recipe-list').querySelectorAll('button')[0];
    await choice.click();
    assert.deepEqual(requests, [{ action: 'list' }, { action: 'get', name: 'week-end' }]);
    assert.equal(get('recipe-apply').textContent, 'Run in this workbook');
    assert.equal(get('recipe-apply-preview').hidden, true);
    await get('recipe-preview').click();
    assert.deepEqual(requests.at(-1).options, { name: 'week-end', preview: true, parameters: {} });
    await get('recipe-apply-preview').click();
    assert.deepEqual(requests.at(-1).options, { name: 'week-end', preview: false, preview_id: 'a'.repeat(64), parameters: {} });
    assert.equal(get('recipe-apply-preview').hidden, true);
    await get('recipe-apply').click();
    assert.deepEqual(requests.at(-1).options, { name: 'week-end', preview: false, parameters: {} });

    const count = requests.length;
    get('recipe-route-saved').checked = true;
    get('recipe-route').change();
    assert.equal(requests.length, count);
    assert.equal(get('recipe-apply').textContent, 'Run on saved files');
    get('recipe-files').value = '/tmp/north.xlsx\n/tmp/south.xlsx';
    await get('recipe-preview').click();
    assert.equal(get('recipe-apply-preview').hidden, false);
    get('recipe-files').value = '/tmp/west.xlsx';
    get('recipe-files').input();
    assert.equal(get('recipe-apply-preview').hidden, true);
    get('recipe-files').value = '/tmp/north.xlsx\n/tmp/south.xlsx';
    get('recipe-output').value = '/tmp/checked';
    await get('recipe-apply').click();
    assert.deepEqual(requests.at(-1).options, {
        name: 'week-end', preview: false, parameters: {}, files: ['/tmp/north.xlsx', '/tmp/south.xlsx'], output: '/tmp/checked',
    });
});

test('recording review saves the optional description with the recipe', async () => {
    const get = recipeControls();
    const table = { id: 'sales', name: 'Sales', headers: ['SKU', 'Amount'], dateSystem: 1900 };
    const snapshots = [
        { ...table, rows: [['007', 3]] },
        { ...table, rows: [['007', 4]] },
    ];
    const saved = new Map();
    const pane = new RecipePane({
        recordTable: async () => snapshots.shift(),
    }, async (request) => {
        switch (request.action) {
        case 'save':
            saved.set(request.name, request.draft);
            return {};
        case 'list':
            return { names: [...saved.keys()] };
        case 'get':
            return { draft: saved.get(request.name) };
        default:
            throw new Error('unexpected recipe request');
        }
    }, async () => '/tmp/sales.xlsx', () => true);
    pane.setConnected(true);
    get('record-table').value = 'Sales';
    get('record-key').value = 'SKU';
    const event = { preventDefault() {} };
    await get('record-setup').submit(event);
    await get('record-stop').click();
    get('record-name').value = 'weekly';
    get('record-description').value = '  Update the weekly sales totals.  ';
    await get('record-review').submit(event);

    assert.deepEqual(saved.get('weekly'), {
        version: 1, description: 'Update the weekly sales totals.', table: 'Sales', key: 'SKU', date_system: 1900,
        changes: [{ row: '007', column: 'Amount', value: 4 }],
    });
    assert.equal(get('recipe-description').textContent, 'Update the weekly sales totals.');
});

test('recording a selection alone saves a live recipe and replaces a stale file target', async () => {
    const get = recipeControls();
    const selection = { table: 'Sales', column: 'Amount' };
    const saved = new Map();
    const calls = [];
    const pane = new RecipePane({ recordSelection: async () => selection }, async (request) => {
        switch (request.action) {
        case 'save':
            saved.set(request.name, request.draft);
            return {};
        case 'list':
            return { names: [...saved.keys()] };
        case 'get':
            return { draft: saved.get(request.name) };
        case 'apply':
            calls.push(request.options);
            return { receipt: { targets: [{ workbook: '/tmp/sales.xlsx', rows: 0, cells: 0, selection: 'Sales!B2:B4' }] } };
        default:
            throw new Error('unexpected recipe request');
        }
    }, async () => '/tmp/sales.xlsx', () => true);
    pane.setConnected(true);
    get('recipe-route-saved').checked = true;
    await get('record-selection').click();
    assert.match(get('record-changes').children[0].textContent, /Sales\[Amount\].*Requires live Excel/);
    get('record-name').value = 'review-sales';
    await get('record-review').submit({ preventDefault() {} });

    assert.deepEqual(saved.get('review-sales'), { version: 1, description: undefined, final_selection: selection });
    assert.equal(get('recipe-live-required').hidden, false);
    assert.equal(get('recipe-route-saved').checked, false);
    assert.equal(get('recipe-apply').textContent, 'Run in this workbook');
    await get('recipe-apply').click();
    assert.deepEqual(calls, [{ name: 'review-sales', preview: false, parameters: {} }]);
    assert.equal(get('recipe-status').textContent, 'Selection verified.');
});

test('a recorded SUM can be reviewed, saved, and replayed on a closed file', async () => {
    const get = recipeControls();
    const sum = { source: { table: 'Sales', column: 'Amount' }, destination: { name: 'WeeklySalesTotal' } };
    let saved;
    let replay;
    const pane = new RecipePane({ recordSum: async () => sum }, async (request) => {
        switch (request.action) {
        case 'save':
            saved = request.draft;
            return {};
        case 'list':
            return { names: ['weekly-total'] };
        case 'get':
            return { draft: saved };
        case 'apply':
            replay = request.options;
            return { receipt: { targets: [{ workbook: '/tmp/sales.xlsx', rows: 1, cells: 1,
                sum: { source: { worksheet: 'Data', range: 'C2:C9' }, destination: { worksheet: 'Summary', cell: 'E3' },
                    destination_name: 'WeeklySalesTotal', formula: '=SUM(Data!C2:C9)', value: 0 } }] } };
        default:
            throw new Error('unexpected recipe request');
        }
    }, async () => '/tmp/report.xlsx', () => true);
    pane.setConnected(true);
    await get('record-sum').click();
    assert.equal(saved, undefined);
    assert.match(get('record-attached-sums').children[0].textContent, /Sum Sales\[Amount\] into WeeklySalesTotal/);
    get('record-name').value = 'weekly-total';
    await get('record-review').submit({ preventDefault() {} });
    assert.deepEqual(saved, { version: 1, description: undefined, sum });
    assert.equal(get('recipe-live-required').hidden, true);
    get('recipe-route-saved').checked = true;
    get('recipe-files').value = '/tmp/sales.xlsx';
    get('recipe-output').value = '/tmp/weekly';
    await get('recipe-apply').click();
    assert.deepEqual(replay, { name: 'weekly-total', preview: false, parameters: {}, files: ['/tmp/sales.xlsx'], output: '/tmp/weekly' });
    assert.match(get('recipe-results').children[0].children[0].children[0].textContent,
        /WeeklySalesTotal \(Summary!E3\).*\=SUM\(Data!C2:C9\) → 0/);
});

test('a recorded row shares one typed input across edits and SUMs in the pane', async () => {
    const get = recipeControls();
    const table = { id: 'sales', name: 'Sales', headers: ['SKU', 'Amount'], dateSystem: 1900 };
    const snapshots = [{ ...table, rows: [['007', 3]] }, { ...table, rows: [['007', 7]] }];
    const sums = [['Amount', 'D2'], ['Tax', 'E2'], ['Rebate', 'F2']].map(([column, cell]) => ({
        source: { table: 'Sales', column }, destination: { worksheet: 'Summary', cell },
    }));
    sums[0] = { row_source: { table: 'Sales', key_column: 'SKU', key: '007', columns: ['Amount'] }, destination: sums[0].destination };
    const selected = [...sums, sums[0], sums[1]];
    let saved;
    let replay;
    const pane = new RecipePane({
        recordTable: async () => snapshots.shift(),
        recordSum: async (binding) => {
            assert.deepEqual(binding, { table: 'Sales', key_column: 'SKU' });
            return selected.shift();
        },
    }, async ({ action, draft, options }) => {
        if (action === 'save') saved = draft;
        if (action === 'list') return { names: ['weekly-total'] };
        if (action === 'get') return { draft: saved };
        if (action === 'apply') {
            replay = options;
            return { receipt: { targets: [{ workbook: '/tmp/sales.xlsx', rows: 1, cells: 4,
                edit_preview: { table: 'Sales', worksheet: 'Current', edits: [
                    { cell: 'E3', column: 'Amount', key: { SKU: '019' }, before: 9, after: 19 },
                ], omitted: 1 },
            }] } };
        }
        return {};
    }, async () => '/tmp/sales.xlsx', () => true);
    pane.setConnected(true);
    get('record-table').value = 'Sales';
    get('record-key').value = 'SKU';
    const event = { preventDefault() {} };
    await get('record-setup').submit(event);
    await get('record-stop').click();
    const parameter = get('record-changes').children[0].children[0];
    parameter.value = 'new-amount';
    const rowParameter = get('record-row-fields').children[0].children[0];
    rowParameter.value = 'sku';
    for (let i = 0; i < 4; i++) await get('record-add-sum').click();
    const list = get('record-attached-sums');
    assert.equal(list.children.length, 3);
    assert.match(list.children[0].textContent, /Sum Amount in Sales where SKU is "007"/);
    assert.equal(get('record-row-fields').children.length, 1);
    assert.equal(get('record-row-fields').children[0].children[0].value, 'sku');
    assert.match(get('recipe-status').textContent, /already recorded for Summary!D2/);
    list.children[1].children[0].click();
    assert.equal(list.children.length, 2);
    await get('record-add-sum').click();

    get('record-name').value = 'weekly-total';
    await get('record-review').submit(event);
    assert.deepEqual(saved, {
        version: 1, description: undefined, table: 'Sales', key: 'SKU', date_system: 1900,
        changes: [{ row: '007', column: 'Amount', parameter: 'new-amount' }], sums: [sums[0], sums[2], sums[1]],
        row_parameters: [{ name: 'sku', table: 'Sales', key_column: 'SKU', key: '007' }],
    });
    assert.equal(get('recipe-route').hidden, false);
    const [sku, amount] = get('recipe-parameters').children;
    amount.children[0].value = '19';
    await get('recipe-preview').click();
    assert.equal(replay, undefined);
    assert.match(get('recipe-status').textContent, /Enter a text row key for sku/);
    sku.children[0].value = '019';
    await get('recipe-preview').click();
    assert.deepEqual(replay, { name: 'weekly-total', preview: true, parameters: { sku: '019', 'new-amount': 19 } });
    const planned = get('recipe-results').children[0].children[0].children;
    assert.equal(planned[0].textContent, 'SKU "019" · Amount (Current!E3) · 9 → 19');
    assert.match(planned[1].textContent, /1 more edit beyond the preview limit/);
});

test('Write total suggests the selected column and writes to the explicitly picked cell', async () => {
    const get = recipeControls();
    const requests = [];
    let selectedCell = { worksheet: 'Summary', cell: 'B6' };
    let selectedRange = { worksheet: 'Data', range: 'B:D' };
    const pane = new RecipePane({
        totalSources: async () => ({
            tables: [{ name: 'Returns', columns: ['Amount'] }, { name: 'Sales', columns: ['Amount'] }],
            selected: { table: 'Sales', column: 'Amount' },
        }),
        pickTotalCell: async () => {
            if (!selectedCell) throw new Error('Select one result cell in Excel.');
            return selectedCell;
        },
        recordSelection: async () => selectedRange,
    }, async (request) => {
        requests.push(request);
        return { receipt: { targets: [{ workbook: '/tmp/sales.xlsx', cells: 1, rows: 1,
            sum: { destination: request.total.destination, formula: '=SUM(Data!E2:E6)', value: 41 },
        }] } };
    }, async () => '/tmp/sales.xlsx', () => true);
    pane.setConnected(true);
    get('recipe-write-total').open = true;
    await get('recipe-write-total').toggle();
    const column = get('total-column');
    assert.equal(column.children.find(({ value }) => value === column.value).textContent, 'Sales · Amount');
    assert.equal(get('total-row-source').hidden, true);
    assert.equal(get('total-name-target').hidden, true);
    const event = { preventDefault() {} };
    await get('total-form').submit(event);
    assert.deepEqual(requests, []);

    await get('total-pick-cell').click();
    assert.equal(get('total-cell-choice').textContent, 'Summary!B6');
    selectedCell = { worksheet: 'Review', cell: 'H9' };
    await get('total-form').submit(event);
    assert.deepEqual(requests, [{ action: 'write-total', total: {
        source: { table: 'Sales', column: 'Amount' }, destination: { worksheet: 'Summary', cell: 'B6' },
    } }]);

    selectedCell = undefined;
    await get('total-pick-cell').click();
    assert.equal(get('total-run').disabled, true);
    await get('total-form').submit(event);
    assert.equal(requests.length, 1);

    get('total-source-mode').value = 'range';
    get('total-source-mode').change();
    await get('total-pick-range').click();
    assert.equal(get('total-range-choice').textContent, 'Data!B:D');
    selectedRange = { worksheet: 'Summary', range: 'C6' };
    selectedCell = { worksheet: 'Summary', cell: 'C6' };
    await get('total-pick-cell').click();
    await get('total-form').submit(event);
    assert.deepEqual(requests.at(-1), { action: 'write-total', total: {
        source: { worksheet: 'Data', range: 'B:D' }, destination: { worksheet: 'Summary', cell: 'C6' },
    } });
});

test('Write total can run an ID-based total and add it to a portable recipe', async () => {
    const get = recipeControls();
    const total = { source: { table: 'Sales', row: { key_column: 'SKU', value: '019', columns: ['Jan', 'Feb', 'Mar'] } },
        destination: { name: 'QuarterTotal' } };
    const sum = { row_source: { table: 'Sales', key_column: 'SKU', key: '019', columns: total.source.row.columns },
        destination: total.destination };
    const requests = [];
    let saved;
    const pane = new RecipePane({
        totalSources: async () => ({ tables: [{ name: 'Sales', columns: ['SKU', 'Jan', 'Feb', 'Mar'] }] }),
    }, async (request) => {
        requests.push(request);
        switch (request.action) {
        case 'write-total':
            return { receipt: { targets: [{ workbook: 'sales', cells: 1, rows: 1,
                sum: { destination: { worksheet: 'Sheet1', cell: 'H4' }, destination_name: 'QuarterTotal', formula: '=SUM(B3,C3,D3)', value: 44 },
            }] } };
        case 'draft-total': return { draft: { version: 1, sum } };
        case 'save': saved = request.draft; return {};
        case 'list': return { names: ['quarter-total'] };
        case 'get': return { draft: saved };
        default: throw new Error('unexpected recipe request');
        }
    }, async () => '/tmp/sales.xlsx', () => true);
    pane.setConnected(true);
    await get('total-refresh').click();
    get('total-source-mode').value = 'row';
    get('total-source-mode').change();
    get('total-table').value = 'Sales';
    get('total-table').change();
    get('total-key-column').value = 'SKU';
    get('total-key-kind').value = 'text';
    get('total-key-value').value = '019';
    for (const label of get('total-row-columns').children.slice(1)) label.children[0].checked = true;
    get('total-destination-mode').value = 'name';
    get('total-destination-mode').change();
    get('total-name').value = 'QuarterTotal';

    const event = { preventDefault() {} };
    await get('total-form').submit(event);
    assert.deepEqual(requests, [{ action: 'write-total', total }]);
    assert.equal(get('total-result').textContent, 'QuarterTotal (Sheet1!H4) · =SUM(B3,C3,D3) → 44');
    await get('total-attach').click();
    assert.deepEqual(requests[1], { action: 'draft-total', total });
    assert.equal(get('record-review').hidden, false);
    get('record-name').value = 'quarter-total';
    await get('record-review').submit(event);
    assert.deepEqual(saved, { version: 1, description: undefined, sum });
});
