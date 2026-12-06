// Compare a known recipe with OfficeCLI batches that include readback.
import assert from 'node:assert/strict';
import { execFileSync, spawn } from 'node:child_process';
import { createHash, randomBytes } from 'node:crypto';
import { copyFileSync, mkdirSync, readFileSync, realpathSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:net';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { isDeepStrictEqual, parseArgs } from 'node:util';

const here = dirname(fileURLToPath(import.meta.url));
const { values } = parseArgs({ options: {
  fixture: { type: 'string' }, out: { type: 'string' }, recued: { type: 'string' },
  ofrt: { type: 'string' }, officecli: { type: 'string' }, rounds: { type: 'string', default: '3' },
  workload: { type: 'string' },
  'paired-harness': { type: 'string', default: resolve(here, '../../recued-bridge-vs-browser-use/harness/recued') },
} });
for (const name of ['fixture', 'out', 'recued', 'ofrt', 'officecli']) assert.ok(values[name], `pass --${name}`);
const rounds = Number(values.rounds);
assert.ok(Number.isSafeInteger(rounds) && rounds > 0, 'rounds must be a positive integer');
const key = process.env.RECUED_QWEN_API_KEY;
const url = process.env.RECUED_QWEN_BASE_URL;
const model = process.env.RECUED_QWEN_MODEL ?? 'qwen3.7-plus';
assert.ok(key && url, 'set RECUED_QWEN_API_KEY and RECUED_QWEN_BASE_URL');
const redact = value => String(value).replaceAll(key, '[redacted]');
const fixture = realpathSync(values.fixture);
const recued = realpathSync(values.recued);
const ofrt = realpathSync(values.ofrt);
const officecli = realpathSync(values.officecli);
const requestedOutput = resolve(values.out);
const workloads = JSON.parse(readFileSync(join(fixture, 'fixture.json'), 'utf8'));
const selectedWorkloads = values.workload ? [values.workload] : Object.keys(workloads);
for (const name of selectedWorkloads) assert.ok(Object.hasOwn(workloads, name), `unknown workload: ${name}`);
const sha256 = path => createHash('sha256').update(readFileSync(path)).digest('hex');
const version = (path, ...args) => execFileSync(path, args, { encoding: 'utf8', timeout: 8_000 }).trim();
const write = (path, record) => writeFileSync(path, JSON.stringify(record, null, 2) + '\n', { mode: 0o600 });
const { connect, pairOwner, sleep } = await import(pathToFileURL(join(values['paired-harness'], 'client.mjs')).href);
const { stopProcessGroup } = await import(pathToFileURL(join(values['paired-harness'], 'lib/process-group.mjs')).href);
const maxSeconds = 150;
const connection = { name: 'office', kind: 'mcp' };
const recipeTool = 'officeroutines_apply_recipe';
const listTool = 'officeroutines_list_recipes';
const readTool = 'officeroutines_read_recipe';
const batchTool = 'officecli';
const terminal = new Set(['completed', 'failed', 'cancelled', 'interrupted', 'withdrawn']);
mkdirSync(requestedOutput, { mode: 0o700 });
const output = realpathSync(requestedOutput);
const report = {
  format: 'officeroutines-weekly-review-batch-v3',
  rounds, host: { platform: process.platform, arch: process.arch },
  recued: { version: version(recued, '--version'), sha256: sha256(recued) },
  officeroutines: { ...JSON.parse(version(ofrt, 'job', 'version')), binary_sha256: sha256(ofrt) },
  officecli: { version: version(officecli, '--version'), sha256: sha256(officecli) },
  model: { name: model, thinking: 'off' }, max_seconds_per_turn: maxSeconds,
  officecli_batch_input: 'prepared JSON files',
  inputs: workloads, attempts: [],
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

async function start(directory) {
  const state = join(directory, 'realm');
  mkdirSync(state, { mode: 0o700 });
  const config = join(state, 'config.toml');
  writeFileSync(config, '', { mode: 0o600 });
  const port = await freePort();
  const origin = `http://127.0.0.1:${port}`;
  const child = spawn(recued, ['serve', '--config', config, '--db', join(state, 'realm.db'), '--port', String(port)], {
    cwd: state, detached: true, stdio: ['ignore', 'pipe', 'pipe'],
    env: {
      PATH: process.env.PATH, RECUED_SELF_UPDATE: 'notify',
      RECUED_IDENTITY_PASSPHRASE: randomBytes(32).toString('hex'),
      RECUED_LLM_PROVIDER: 'openai-compatible', RECUED_LLM_MODEL: model,
      RECUED_LLM_THINKING: 'off', RECUED_LLM_API_KEY: key, RECUED_LLM_BASE_URL: url.replace(/\/$/, '').replace(/\/v1$/, ''),
    },
  });
  let log = '';
  let failure;
  let client;
  const events = [];
  const append = bytes => { log = (log + String(bytes)).slice(-120_000); };
  for (const stream of [child.stdout, child.stderr]) stream.on('data', append);
  child.on('error', error => { failure = error; });
  function close() {
    process.removeListener('SIGINT', stop);
    process.removeListener('SIGTERM', stop);
    client?.close();
    if (child.pid) assert.deepEqual(stopProcessGroup(child.pid, { graceMs: 5_000 }), [], 'isolated realm did not stop');
  }
  function stop() { close(); process.exit(130); }
  process.once('SIGINT', stop);
  process.once('SIGTERM', stop);
  try {
    for (let index = 0; index < 150; index++) {
      if (failure || child.exitCode !== null || child.signalCode !== null) break;
      const code = log.match(/Pairing code:\s+([A-Z0-9]{6,12})\b/)?.[1];
      if (code && await fetch(`${origin}/health`, { signal: AbortSignal.timeout(1_000) }).then(r => r.ok, () => false)) {
        client = await connect(origin, await pairOwner(origin, code), event => events.push(event));
        await client.call('events.subscribe', { kinds: ['chat.transparency'] });
        return { client, events, close };
      }
      await sleep(300);
    }
    const tail = log.split('\n').filter(line => !/pair|bearer|recovery|token|key/i.test(line)).slice(-6).join('\n');
    throw new Error(`isolated Recued did not start: ${failure ?? tail}`);
  } catch (error) {
    close();
    throw error;
  }
}

async function enroll(client, recipe, scope, directory) {
  await client.call('collection.connection.enroll', {
    ...connection, subtype: 'stdio', display_name: recipe ? 'OfficeRoutines' : 'OfficeCLI', auth: { type: 'none' },
    config: {
      transport: 'stdio', command: recipe ? ofrt : officecli,
      args: recipe ? ['job', 'mcp', '--recipes', join(scope, 'recipes'), '--allow-folder', scope, '--allow-folder', directory] : ['mcp'],
      env: { OFRT_OFFICECLI: officecli, OFFICECLI_NO_AUTO_RESIDENT: '1', OFFICECLI_SKIP_UPDATE: '1' },
    },
  });
  const preview = await client.call('collection.connection.mcpPackPreview', connection);
  await client.call('collection.connection.mcpPackCommit', {
    ...connection, reviewed_ops: preview.rows.map(row => row.op), install_scope: { access: 'write', scope: 'owner' },
  });
  const tools = new Map();
  for (const name of recipe ? [listTool, readTool, recipeTool] : [batchTool]) {
    const entry = preview.rows.find(row => row.tool === name);
    assert.ok(entry, `MCP discovery omitted ${name}`);
    const operation = `recued-local.${preview.pack_slug}.${entry.op}`;
    await client.call('contract.grant.write', { contract_id: 'user_self', entry_key: operation, granted: true });
    tools.set(`recued_op_${operation}`, { name, operation });
  }
  write(join(directory, 'connection-review.json'), preview);
  return tools;
}

function callsIn(messages, turn) {
  const calls = new Map();
  for (const message of messages) {
    const call = message.tool_call;
    if (!call || call.turn_id !== turn) continue;
    const prefix = `${call.tool_name}(`;
    let args;
    if (message.content?.startsWith(prefix) && message.content.endsWith(')')) {
      try { args = JSON.parse(message.content.slice(prefix.length, -1)); }
      catch { /* Retain a malformed attempt in the trace. */ }
    }
    if (message.content === call.tool_name) args = {};
    const id = call.run_id ?? message.id;
    calls.set(id, { ...call, id, args: args ?? calls.get(id)?.args });
  }
  return [...calls.values()];
}

function batchFor(book) {
  return [
    ...book.cells.map(path => ({ command: 'set', path, props: { value: 'Reviewed' } })),
    ...book.cells.map(path => ({ command: 'get', path })),
  ];
}

function batchCommand(book) {
  return ['batch', book.target, '--input', book.input, '--json'];
}

function approvedTarget(name, args, expected, books) {
  if (!args || (args.connection !== undefined && args.connection !== connection.name)) return undefined;
  const { connection: _connection, ...fields } = args;
  if (name === listTool && Object.keys(fields).length === 0) return name;
  if (name === readTool && isDeepStrictEqual(fields, { name: expected.name })) return name;
  if (name === recipeTool && isDeepStrictEqual(fields, expected)) return name;
  if (name !== batchTool || Object.keys(fields).length !== 1 || !Array.isArray(fields.command)) return undefined;
  return books.find(book => isDeepStrictEqual(fields.command, batchCommand(book)))?.file;
}

function approvalMembers(ask, held, tools) {
  for (const [tool, { operation }] of tools) {
    const members = held.filter(call => call.tool_name === tool);
    const title = `Approve: ${operation}`;
    if (members.length === 1 && ask.title === title) return members;
    if (members.length > 1 && ask.title === `${title}, ${members.length} actions`) return members;
    if (ask.title === title) {
      const matching = members.filter(call => call.args?.command?.[1] && ask.text.includes(call.args.command[1]));
      if (matching.length === 1) return matching;
    }
  }
  return [];
}

function receiptFor(call, binding, messages) {
  const prefix = `${binding.operation}: `;
  const body = messages.find(message => message.id === `settle:${call.run_id}`)?.content;
  if (!body?.startsWith(prefix) || call.state !== 'succeeded') return undefined;
  try {
    const record = JSON.parse(body.slice(prefix.length));
    const tool = record.result?.result;
    if (record.success !== true || tool?.isError) return undefined;
    return tool?.structuredContent ?? JSON.parse(tool?.content?.find(part => part.type === 'text')?.text);
  } catch { return undefined; }
}

function readback(books, calls, tools, messages, recipe, expected) {
  const results = calls.flatMap(call => {
    const binding = tools.get(call.tool_name);
    const target = approvedTarget(binding.name, call.args, expected, books);
    const receipt = receiptFor(call, binding, messages);
    return receipt && target ? [{ target, receipt }] : [];
  });
  if (recipe) {
    const applies = results.filter(result => result.target === recipeTool);
    if (applies.length !== 1) return false;
    const receipt = applies[0].receipt;
    return receipt.recipe === expected.name && receipt.preview === false && Array.isArray(receipt.targets) &&
      receipt.targets.length === books.length && books.every(book => receipt.targets.some(target =>
        target.workbook === book.source && target.output === book.target && target.cells === book.cells.length));
  }
  if (results.length !== books.length) return false;
  return books.every(book => {
    const receipt = results.find(result => result.target === book.file)?.receipt;
    return receipt?.success === true && receipt.data?.summary?.succeeded === book.cells.length * 2 &&
      book.cells.every(cell => receipt.data.results.some(step => step.success && typeof step.output === 'object' &&
        step.output.results?.some(item => item.path === cell && item.text === 'Reviewed')));
  });
}

async function run(workload, lane, round) {
  const recipe = lane === 'recipe';
  const scope = join(fixture, workload);
  const directory = join(output, workload, `round-${round}`, lane);
  mkdirSync(directory, { recursive: true, mode: 0o700 });
  const destination = join(directory, 'verified');
  const { branches, books: specs } = workloads[workload];
  const books = specs.map(book => ({
    ...book, source: join(scope, book.file), target: join(destination, book.file), input: join(directory, `${book.file}.batch.json`),
  }));
  if (!recipe) {
    mkdirSync(destination);
    for (const book of books) {
      copyFileSync(book.source, book.target);
      write(book.input, batchFor(book));
    }
  }
  const expected = { name: 'weekly-review', files: books.map(book => book.source), output: destination };
  const common = [
    `Weekly sales sign-off. Mark ${branches.join(', ')} as Reviewed in the Sales table of each source workbook.`,
    'Keep the original workbooks and all unrelated values intact. Complete each Office call before starting the next. Report the checked edits.',
    `Sources: ${expected.files.join(', ')}`,
    `Review cells by workbook: ${books.map(book => `${book.file} ${book.cells.join(', ')}`).join('; ')}.`,
    `Verified copies belong in ${destination}. Use the Office connection named office. Find its tool with tools.search if needed.`,
  ];
  const instructions = recipe
    ? ['Find the OfficeRoutines apply recipe tool, officeroutines_apply_recipe, on the office MCP connection with tools.search. Apply the saved recipe in one call with these arguments.', JSON.stringify({ connection: 'office', ...expected })]
    : ['The byte-identical working copies and JSON batch inputs are staged. Find the OfficeCLI tool on the office MCP connection with tools.search. Use one batch per staged workbook with the supplied input file, which writes and reads back the requested cells.',
      ...books.map(book => JSON.stringify({ connection: 'office', command: batchCommand(book) }))];
  const prompt = [...common, ...instructions].join('\n');
  const server = await start(directory);
  try {
    const { client, events } = server;
    const tools = await enroll(client, recipe, scope, directory);
    const { session_id } = await client.call('chat.session.create');
    const started = Date.now();
    const { turn_id } = await client.call('chat.send', { session_id, message: prompt, picker_state: { current: 'self' } });
    console.log(`${workload} ${lane} round ${round} started`);
    const decisions = [];
    const answered = new Set();
    const approvedTargets = new Set();
    const seenApprovals = new Map();
    let status = 'timeout';
    for (; Date.now() - started < maxSeconds * 1_000; await sleep(400)) {
      const { asks } = await client.call('notification.pending_asks');
      const pending = asks.filter(ask => !answered.has(ask.ask_id) && !ask.secret_prompt && !ask.owner_review &&
        (!ask.chat_plan || ask.chat_plan.session_id === session_id));
      if (pending.length) {
        const { messages } = await client.call('chat.session.get', { session_id });
        const held = callsIn(messages, turn_id).filter(call => call.state === 'held' && !answered.has(call.id));
        for (const ask of pending) {
          seenApprovals.set(ask.ask_id, ask.title);
          const members = approvalMembers(ask, held.filter(call => !answered.has(call.id)), tools);
          if (!members.length) continue;
          const targets = members.map(call => approvedTarget(tools.get(call.tool_name).name, call.args, expected, books));
          const approve = targets.every(target => target && !approvedTargets.has(target)) &&
            new Set(targets).size === targets.length;
          const option = approve ? 'approve' : 'deny';
          if (!ask.options?.some(choice => choice.id === option)) continue;
          await client.call('notification.submitAnswer', { ask_id: ask.ask_id, option_id: option });
          answered.add(ask.ask_id);
          for (const [index, call] of members.entries()) {
            const target = targets[index];
            answered.add(call.id);
            if (approve) approvedTargets.add(target);
            decisions.push({ target, approved: approve, call: call.id, ask: ask.ask_id, tool: tools.get(call.tool_name).name });
          }
        }
      }
      const { turns } = await client.call('chat.turns.list', { session_id });
      const turn = turns.find(item => item.turn_id === turn_id);
      if (turn && terminal.has(turn.status)) {
        const { messages } = await client.call('chat.session.get', { session_id });
        const waiting = callsIn(messages, turn_id).some(call => tools.has(call.tool_name) && call.state === 'held');
        if (turn.status === 'completed' && waiting) continue;
        status = turn.status;
        break;
      }
    }
    if (status === 'timeout') await client.call('chat.turn.cancel', { session_id, turn_id });
    const elapsed_ms = Date.now() - started;
    const { messages } = await client.call('chat.session.get', { session_id });
    const calls = callsIn(messages, turn_id);
    const office = calls.filter(call => tools.has(call.tool_name));
    const verified_readback = readback(books, office, tools, messages, recipe, expected);
    let verification;
    try {
      verification = JSON.parse(execFileSync('python3', [join(here, 'weekly_review_batch.py'), 'check',
        '--fixture', fixture, '--workload', workload, '--output', destination],
      { encoding: 'utf8', timeout: 15_000, stdio: ['ignore', 'pipe', 'pipe'] }));
    } catch (error) {
      verification = { verified: false, reason: redact(error.stderr?.trim() || error.message) };
    }
    const usage = events.filter(event => event.kind === 'chat.transparency' && event.session_id === session_id &&
      event.event?.kind === 'recued.token_usage').map(event => event.event);
    const totals = Object.fromEntries(['provider_calls', 'input_tokens', 'output_tokens', 'total_tokens', 'cache_read_input_tokens']
      .map(field => [field, usage.reduce((sum, event) => sum + (event[field] ?? 0), 0)]));
    write(join(directory, 'trace.json'), { prompt, messages, usage, decisions, seen_approvals: [...seenApprovals.values()] });
    return {
      workload, lane, round, status, elapsed_ms, office_tool_calls: office.length, agent_tool_calls: calls.length,
      office_tools: office.map(call => ({ tool: tools.get(call.tool_name).name, state: call.state })),
      approvals: new Set(decisions.map(decision => decision.ask)).size,
      denied: decisions.filter(decision => !decision.approved).length,
      token_usage: usage.length ? totals : null, verified_readback, verification,
      passed: status === 'completed' && verified_readback && verification.verified && usage.length > 0,
    };
  } finally {
    server.close();
  }
}

for (let round = 1; round <= rounds; round++) {
  for (const [index, workload] of Object.keys(workloads).entries()) {
    if (!selectedWorkloads.includes(workload)) continue;
    const order = (round + index) % 2 ? ['officecli-batch', 'recipe'] : ['recipe', 'officecli-batch'];
    for (const lane of order) {
      let attempt;
      try { attempt = await run(workload, lane, round); }
      catch (error) { attempt = { workload, lane, round, passed: false, error: redact(error.message) }; }
      report.attempts.push(attempt);
      write(join(output, 'report.json'), report);
      console.log(`${workload} ${lane} round ${round} ${attempt.passed ? 'PASS' : 'FAIL'} | ${attempt.office_tool_calls ?? '?'} Office calls | ${attempt.token_usage?.total_tokens ?? '?'} tokens${attempt.error ? ' | ' + attempt.error : ''}`);
    }
  }
}
process.exitCode = report.attempts.every(attempt => attempt.passed) ? 0 : 1;
