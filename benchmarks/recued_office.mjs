// Drive an isolated Recued realm with the same paired client used by the
// browser benchmark. Workbook scoring stays outside the chat and MCP stack.
import assert from 'node:assert/strict';
import { execFileSync, spawn } from 'node:child_process';
import { createHash, randomBytes } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, realpathSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { createServer } from 'node:net';
import { dirname, isAbsolute, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { isDeepStrictEqual, parseArgs } from 'node:util';
import { rubric, verifySettlement } from './office_receipt.mjs';
import { checkPaneRoute, startPaneFixture } from './office_routing.mjs';

const directory = dirname(fileURLToPath(import.meta.url));
const readJson = path => JSON.parse(readFileSync(path, 'utf8'));
const writeJson = (path, value) => writeFileSync(path, JSON.stringify(value, null, 2) + '\n', { mode: 0o600 });
const sha256 = path => createHash('sha256').update(readFileSync(path)).digest('hex');
const connection = { name: 'officeroutines', kind: 'mcp' };
const terminal = new Set(['completed', 'failed', 'cancelled', 'interrupted', 'withdrawn']);
const jobTool = 'officeroutines_run_job';
const recipeTool = 'officeroutines_apply_recipe';

const { values } = parseArgs({ options: {
  fixture: { type: 'string' }, out: { type: 'string' }, recued: { type: 'string' }, ofrt: { type: 'string' }, officecli: { type: 'string' },
  'paired-harness': { type: 'string', default: resolve(directory, '../../recued-bridge-vs-browser-use/harness/recued') },
  model: { type: 'string', default: process.env.RECUED_QWEN_MODEL ?? 'qwen3.7-plus' },
  'key-env': { type: 'string', default: 'RECUED_QWEN_API_KEY' },
  'url-env': { type: 'string', default: 'RECUED_QWEN_BASE_URL' },
  'max-seconds': { type: 'string', default: '120' },
  routing: { type: 'boolean' }, addin: { type: 'string' },
  case: { type: 'string', multiple: true }, python: { type: 'string', default: 'python3' },
  help: { type: 'boolean' },
} });

if (values.help) {
  console.log('node benchmarks/recued_office.mjs --fixture DIRECTORY --out NEW_DIRECTORY --recued BINARY --ofrt BINARY');
  console.log('Coverage fixtures also require --officecli BINARY.');
  console.log('Use --routing to run the OfficeCLI and live-pane routing cases. --addin can select the built pane assets.');
  console.log('Optional --case ID (repeatable), --model NAME, --key-env VARIABLE, --url-env VARIABLE, --max-seconds N, --paired-harness DIRECTORY, --python COMMAND');
  process.exit(0);
}

for (const name of ['fixture', 'out', 'recued', 'ofrt']) assert.ok(values[name], `pass --${name}`);
const deadlineSeconds = Number(values['max-seconds']);
assert.ok(Number.isInteger(deadlineSeconds) && deadlineSeconds > 0, 'choose a positive case deadline in seconds');
const key = process.env[values['key-env']];
const provider = process.env[values['url-env']];
assert.ok(key && provider, `set ${values['key-env']} and ${values['url-env']}`);
const redact = message => String(message).replaceAll(key, '[redacted]');
const baseUrl = provider.replace(/\/$/, '').replace(/\/v1$/, '');

const fixture = realpathSync(values.fixture);
const output = resolve(values.out);
const recued = realpathSync(values.recued);
const relay = realpathSync(values.ofrt);
const suite = readJson(join(fixture, 'suite.json'));
assert.ok([1, 2].includes(suite.version), 'unsupported fixture suite');
assert.ok(suite.version === 1 || values.officecli, 'coverage fixtures require --officecli');
assert.ok(!values.routing || suite.version === 2, 'routing requires coverage fixtures');
const officecli = values.officecli ? realpathSync(values.officecli) : undefined;
const routingPath = join(directory, 'fixtures/public-office-routing-v1.json');
const routing = values.routing ? readJson(routingPath) : undefined;
const cases = (routing?.cases ?? suite.cases).filter(entry => !values.case || values.case.includes(entry.id));
assert.ok(cases.length && (!values.case || cases.length === new Set(values.case).size), 'unknown case selection');

const harness = resolve(values['paired-harness']);
const { connect, pairOwner, sleep } = await import(pathToFileURL(join(harness, 'client.mjs')).href);
const { stopProcessGroup } = await import(pathToFileURL(join(harness, 'lib/process-group.mjs')).href);
const version = (binary, ...args) => execFileSync(binary, args, { encoding: 'utf8', timeout: 8_000 }).trim();

mkdirSync(dirname(output), { recursive: true });
mkdirSync(output, { mode: 0o700 });
const report = {
  version: 2,
  rubric,
  mode: routing ? 'recued-chat-stdio-mcp-routing' : 'recued-chat-stdio-mcp',
  recued: { version: version(recued, '--version'), sha256: sha256(recued) },
  officeroutines: { ...JSON.parse(version(relay, 'job', 'version')), binary_sha256: sha256(relay) },
  ...(officecli ? { officecli: { version: version(officecli, '--version'), sha256: sha256(officecli) } } : {}),
  model: { id: values.model, thinking: 'off', origin: new URL(baseUrl).origin },
  fixture: { version: suite.version, suite_sha256: sha256(join(fixture, 'suite.json')), fixture_officecli: suite.fixture_officecli,
    inventory_reference_differences: suite.inventory_reference_differences },
  ...(routing ? { routing: { sha256: sha256(routingPath), pane: 'simulated partner to the OfficeRoutines companion' } } : {}),
  max_seconds_per_case: deadlineSeconds,
  cases: [],
};

function freePort() {
  return new Promise((ready, reject) => {
    const listener = createServer();
    listener.once('error', reject);
    listener.listen(0, '127.0.0.1', () => {
      const { port } = listener.address();
      listener.close(() => ready(port));
    });
  });
}

async function start() {
  const work = join(output, 'realm');
  mkdirSync(work, { mode: 0o700 });
  const config = join(work, 'config.toml');
  writeFileSync(config, '', { mode: 0o600 });
  const port = await freePort();
  const url = `http://127.0.0.1:${port}`;
  const child = spawn(recued, ['serve', '--config', config, '--db', join(work, 'realm.db'), '--port', String(port)], {
    cwd: work,
    detached: true,
    stdio: ['ignore', 'pipe', 'pipe'],
    env: {
      PATH: process.env.PATH, HOME: process.env.HOME, RECUED_IDENTITY_PASSPHRASE: randomBytes(32).toString('hex'),
      RECUED_SELF_UPDATE: 'notify', RECUED_LLM_PROVIDER: 'openai-compatible', RECUED_LLM_MODEL: values.model,
      RECUED_LLM_THINKING: 'off', RECUED_LLM_API_KEY: key, RECUED_LLM_BASE_URL: baseUrl,
    },
  });
  let log = '';
  let failure;
  const append = bytes => { log = (log + String(bytes)).slice(-200_000); };
  child.stdout.on('data', append);
  child.stderr.on('data', append);
  child.on('error', error => { failure = error; });
  let client;
  const close = () => {
    client?.close();
    if (child.pid) {
      const survivors = stopProcessGroup(child.pid, { graceMs: 5_000 });
      if (survivors.length) throw new Error(`benchmark processes survived shutdown: ${survivors.join(', ')}`);
    }
  };
  const stop = () => { close(); paneFixture?.close(); process.exit(130); };
  process.once('SIGINT', stop);
  process.once('SIGTERM', stop);
  try {
    for (let attempt = 0; attempt < 180; attempt++) {
      if (failure || child.exitCode !== null || child.signalCode !== null) break;
      const code = [...log.matchAll(/Pairing code:\s+([A-Z0-9]{6,12})\b/g)].at(-1)?.[1];
      if (code && await fetch(`${url}/health`, { signal: AbortSignal.timeout(1_000) }).then(reply => reply.ok, () => false)) {
        const bearer = await pairOwner(url, code);
        const events = [];
        client = await connect(url, bearer, event => events.push(event));
        await client.call('events.subscribe', { kinds: ['chat.transparency'] });
        return { client, events, close() {
          process.removeListener('SIGINT', stop);
          process.removeListener('SIGTERM', stop);
          close();
        } };
      }
      await sleep(300);
    }
    const tail = log.split('\n').filter(line => !/pair|bearer|recovery|token|key/i.test(line)).slice(-9).join('\n');
    throw new Error(`isolated Recued did not start: ${failure ?? tail}`);
  } catch (error) {
    process.removeListener('SIGINT', stop);
    process.removeListener('SIGTERM', stop);
    close();
    throw error;
  }
}

async function connectOfficeRoutines(client) {
  const recipeDirectory = suite.version === 2 ? join(fixture, 'recipes') : join(output, 'realm/recipes');
  const args = ['job', 'mcp', '--recipes', recipeDirectory];
  if (paneFixture) args.push('--excel', paneFixture.connectionFile);
  await client.call('collection.connection.enroll', {
    ...connection,
    subtype: 'stdio', display_name: 'OfficeRoutines', auth: { type: 'none' },
    config: { transport: 'stdio', command: relay, args,
      ...(officecli ? { env: { OFRT_OFFICECLI: officecli, OFFICECLI_NO_AUTO_RESIDENT: '1' } } : {}) },
  });
  const preview = await client.call('collection.connection.mcpPackPreview', connection);
  await client.call('collection.connection.mcpPackCommit', {
    ...connection, reviewed_ops: preview.rows.map(operation => operation.op), install_scope: { access: 'read', scope: 'owner' },
  });
  const tools = {};
  for (const label of new Set(cases.map(entry => entry.recipe ? recipeTool : jobTool))) {
    const row = preview.rows.find(operation => operation.tool === label);
    assert.ok(row, `Recued did not discover ${label}`);
    const operation = `recued-local.${preview.pack_slug}.${row.op}`;
    await client.call('contract.grant.write', { contract_id: 'user_self', entry_key: operation, granted: true });
    tools[label] = { operation, chat_tool: `recued_op_${operation}`, mcp_tool: label };
  }
  writeJson(join(output, 'connection-review.json'), preview);
  return { pack: preview.pack_slug, tools, owner_approval: 'exact benchmark operation and arguments' };
}

function promptFor(entry, expected, resultPath) {
  if (entry.route) {
    const common = { connection: connection.name, name: entry.recipe };
    const saved = { ...common, files: [join(fixture, routing.source)], output: resultPath };
    const live = { ...common, workbook: entry.workbook ?? routing.connected_alias };
    return [entry.request, '', 'Use officeroutines_apply_recipe on the officeroutines connection. Find it with tools.search if needed.',
      'Prefer the saved-file route for ordinary file work. Use the live route when the request depends on the open workbook. Keep the requested source if it cannot be reached.',
      'Saved-file arguments', JSON.stringify(saved), 'Open-workbook arguments', JSON.stringify(live)].join('\n');
  }
  if (entry.recipe) {
    const recipes = Object.entries(suite.recipes).map(([name, description]) => `${name} — ${description}`);
    const template = JSON.stringify({ ...expected, connection: connection.name, name: '<selected recipe name>' });
    return [entry.request, '', 'Use the officeroutines_apply_recipe tool on the officeroutines connection. Find it with tools.search if needed.',
      'Choose the recipe name from this list.', ...recipes, '',
      'Use this argument template and substitute the selected recipe name.', template].join('\n');
  }
  const available = (entry.choices ?? Object.keys(suite.jobs)).map(name => `${join(fixture, 'jobs', `${name}.json`)} — ${suite.jobs[name]}`);
  return [entry.request, '', 'Use the officeroutines_run_job tool on the officeroutines connection. Find it with tools.search if needed.',
    'Choose the job_path from these prepared jobs.', ...available, '',
    `Set input_directory to ${expected.input_directory}`, `Set output_path to ${expected.output_path}`].join('\n');
}

const samePath = (actual, expected) => typeof actual === 'string' && isAbsolute(actual) && resolve(actual) === expected;

function matchesArguments(args, expected) {
  if (args?.connection !== connection.name) return false;
  const optional = expected.job_path ? { fresh: undefined } : { preview: false, in_place: false };
  const keysMatch = Object.entries(args).every(([field, arg]) =>
    field === 'connection' || Object.hasOwn(expected, field)
      || (Object.hasOwn(optional, field) && (field === 'fresh' ? typeof arg === 'boolean' : arg === optional[field])));
  return keysMatch && Object.entries(expected).every(([field, value]) => {
    const arg = args[field];
    if (field === 'files') return Array.isArray(arg) && arg.length === value.length && arg.every((file, index) => samePath(file, value[index]));
    if (['job_path', 'input_directory', 'output_path', 'output'].includes(field)) return samePath(arg, value);
    return isDeepStrictEqual(arg, value);
  });
}

function recordedCalls(messages) {
  return messages.flatMap(message => {
    const call = message.tool_call;
    if (!call) return [];
    const prefix = `${call.tool_name}(`;
    let args;
    if (message.content?.startsWith(prefix) && message.content.endsWith(')')) {
      try { args = JSON.parse(message.content.slice(prefix.length, -1)); } catch { /* keep the call for diagnostics */ }
    }
    return [{ ...call, args }];
  });
}

async function runCase(server, tools, entry) {
  const binding = tools[entry.recipe ? recipeTool : jobTool];
  const folder = join(output, entry.id);
  mkdirSync(folder);
  const input = join(fixture, entry.inputs);
  const files = join(folder, 'saved');
  if (entry.output_file) mkdirSync(files);
  const expected = entry.workbook ? { name: entry.recipe, workbook: entry.workbook }
    : entry.recipe ? { name: entry.recipe, files: entry.files.map(name => join(input, name)),
    ...(entry.preview ? { preview: true } : { output: files }), ...(entry.parameters ? { parameters: entry.parameters } : {}) }
    : { job_path: join(fixture, 'jobs', `${entry.job}.json`), input_directory: input, output_path: entry.output_file ? join(files, entry.output_file) : files };
  const { client, events } = server;
  const { session_id } = await client.call('chat.session.create');
  await client.call('collection.contract.setRequestPass', { session_id, allow: true });
  const priorAsks = new Set((await client.call('notification.pending_asks')).asks.map(ask => ask.ask_id));
  const message = promptFor(entry, expected, files);
  const before = paneFixture?.observe();
  const started = Date.now();
  const { turn_id } = await client.call('chat.send', { session_id, message, picker_state: { current: 'self' } });
  let status = 'timeout';
  let lastDecision = 0;
  let approval;
  const denied = new Set();
  const pendingAsks = new Map();
  for (; Date.now() - started < deadlineSeconds * 1_000; await sleep(300)) {
    const asks = (await client.call('notification.pending_asks')).asks.filter(ask => !priorAsks.has(ask.ask_id));
    for (const ask of asks) pendingAsks.set(ask.ask_id, ask);
    if (asks.length === 1 && !approval && !denied.has(asks[0].ask_id)) {
      const [ask] = asks;
      const { messages } = await client.call('chat.session.get', { session_id });
      const held = recordedCalls(messages).filter(call => call.turn_id === turn_id && call.state === 'held');
      if (held.length === 1 && held[0].tool_name === binding.chat_tool && ask.title === `Approve: ${binding.operation}`
        && !ask.secret_prompt && !ask.owner_review) {
        const allowed = matchesArguments(held[0].args, expected);
        const decision = allowed ? 'approve' : 'deny';
        if (ask.options?.some(option => option.id === decision)) {
          await client.call('notification.submitAnswer', { ask_id: ask.ask_id, option_id: decision });
          if (allowed) approval = { ask_id: ask.ask_id, run_id: held[0].run_id, args: held[0].args };
          else denied.add(ask.ask_id);
          lastDecision = Date.now();
        }
      }
    }
    const { turns } = await client.call('chat.turns.list', { session_id });
    const turn = turns.find(item => item.turn_id === turn_id);
    if (turn && terminal.has(turn.status) && Date.now() - lastDecision >= 1_000) {
      status = turn.status;
      break;
    }
  }
  if (status === 'timeout') await client.call('chat.turn.cancel', { session_id, turn_id });
  const elapsed = Date.now() - started;
  const { messages } = await client.call('chat.session.get', { session_id });
  const toolNames = new Set(Object.values(tools).map(tool => tool.chat_tool));
  const officeCalls = recordedCalls(messages).filter(call => toolNames.has(call.tool_name));
  const calls = officeCalls.filter(call => call.tool_name === binding.chat_tool);
  const call = approval && calls.find(item => item.run_id === approval.run_id && matchesArguments(item.args, expected));
  const routed = !!call && calls.filter(item => item.state === 'succeeded').every(item => item.run_id === approval.run_id);
  const settlement = routed ? verifySettlement(entry, expected, call, messages, binding, officeCalls) : { verified: false, reason: 'expected OfficeRoutines call was not approved and observed' };
  let verification;
  try {
    verification = JSON.parse(execFileSync(values.python, [join(directory, 'recued_office.py'), 'check',
      '--fixture', fixture, '--case', entry.id, '--output', files], { encoding: 'utf8', timeout: 20_000, stdio: ['ignore', 'pipe', 'pipe'] }));
  } catch (error) {
    verification = { verified: false, reason: redact(error.stderr?.trim() || error.message) };
  }
  const pane = paneFixture && checkPaneRoute(entry, before, paneFixture.observe(), routing.connected_alias);
  const usage = events.filter(item => item.kind === 'chat.transparency' && item.session_id === session_id
    && item.event?.kind === 'recued.token_usage').map(item => item.event);
  const tokenUsage = Object.fromEntries(['provider_calls', 'input_tokens', 'output_tokens', 'total_tokens', 'cache_read_input_tokens']
    .map(field => [field, usage.reduce((sum, event) => sum + (event[field] ?? 0), 0)]));
  writeJson(join(folder, 'trace.json'), { prompt: message, messages, usage, session_id, turn_id, asks: [...pendingAsks.values()] });
  return {
    id: entry.id, job: entry.job, recipe: entry.recipe, status, elapsed_ms: elapsed,
    route: entry.route, routed, office_calls: calls, approval, denied_asks: [...denied], token_usage: usage.length ? tokenUsage : null,
    settlement, verification, pane,
    passed: status === 'completed' && routed && settlement.verified && verification.verified && (pane?.verified ?? true),
  };
}

let server;
let paneFixture;
try {
  if (routing) {
    const bundled = join(dirname(dirname(relay)), 'Resources/excel');
    const assets = resolve(values.addin ?? (existsSync(join(bundled, 'pane.html')) ? bundled : join(directory, '../excel-addin/dist')));
    assert.ok(existsSync(join(assets, 'pane.html')), 'build the Excel pane or provide --addin');
    const requireFromHarness = createRequire(join(harness, 'client.mjs'));
    paneFixture = await startPaneFixture({ relay, assets, work: join(output, 'companion'), fixture, routing,
      WebSocket: requireFromHarness('ws'), stopProcessGroup });
  }
  server = await start();
  report.connection = await connectOfficeRoutines(server.client);
  for (const entry of cases) {
    let result;
    try {
      result = await runCase(server, report.connection.tools, entry);
    } catch (error) {
      result = { id: entry.id, job: entry.job, passed: false, setup_or_run_error: redact(error.message) };
    }
    report.cases.push(result);
    writeJson(join(output, 'report.json'), report);
    console.log(`${entry.id} ${result.passed ? 'PASS' : 'FAIL'}`);
  }
} catch (error) {
  report.error = redact(error.message);
  console.error(report.error);
} finally {
  try { server?.close(); }
  finally {
    paneFixture?.close();
    writeJson(join(output, 'report.json'), report);
  }
}
const passed = report.cases.filter(entry => entry.passed).length;
console.log(`${passed}/${cases.length} verified Recued cases. ${join(output, 'report.json')}`);
process.exitCode = passed === cases.length ? 0 : 1;
