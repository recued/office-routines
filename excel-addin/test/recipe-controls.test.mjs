import assert from 'node:assert/strict';
import test from 'node:test';
import { RecipePane } from '../dist/recipes.js';

function recipeControls() {
    const elements = new Map();
    function element(tag) {
        return {
            tag, children: [], value: '',
            addEventListener(event, handler) { this[event] = handler; },
            reportValidity() { return true; },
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
            return { receipt: { targets: [{ workbook: '/tmp/north.xlsx', rows: 1, cells: 1 }] } };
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
    await get('recipe-preview').click();
    assert.deepEqual(requests.at(-1).options, { name: 'week-end', preview: true, parameters: {} });
    await get('recipe-apply').click();
    assert.deepEqual(requests.at(-1).options, { name: 'week-end', preview: false, parameters: {} });

    const count = requests.length;
    get('recipe-route-saved').checked = true;
    get('recipe-route').change();
    assert.equal(requests.length, count);
    assert.equal(get('recipe-apply').textContent, 'Run on saved files');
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
