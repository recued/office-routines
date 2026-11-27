// The signed companion handles the real loopback and MCP traffic. The pane
// fixture supplies distinct in-memory values and records the patches it gets.
import assert from 'node:assert/strict';
import { execFileSync, spawn } from 'node:child_process';
import { once } from 'node:events';
import { existsSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { setTimeout as sleep } from 'node:timers/promises';

const initialRows = {
  '0017': { Reviewed: false, 'Review date': 45992, Note: 'Unsaved note from the open workbook' },
  '0024': { Reviewed: true, 'Review date': 45993, Note: 'Superseded' },
};

export async function startPaneFixture({ relay, assets, work, fixture, routing, WebSocket, stopProcessGroup }) {
  mkdirSync(work, { mode: 0o700 });
  const tls = join(work, 'tls');
  const cert = join(tls, 'localhost.crt');
  const connectionFile = join(work, 'connection.json');
  execFileSync(relay, ['job', 'local-cert', '--directory', tls], { timeout: 10_000 });
  const child = spawn(relay, ['job', 'serve', '--port', '0', '--cert', cert, '--key', join(tls, 'localhost.key'),
    '--addin', assets, '--connection', connectionFile, '--enrollment', join(work, 'enrollment'),
    '--recipes', join(fixture, 'recipes'), '--private-pairing-code'], { stdio: ['ignore', 'ignore', 'pipe'], detached: true });
  let diagnostic = '';
  child.stderr.on('data', data => { diagnostic = (diagnostic + String(data)).slice(-1_000); });
  child.on('error', error => { diagnostic = error.message; });
  let pane;
  let closed = false;
  const close = () => {
    if (closed) return;
    closed = true;
    pane?.terminate();
    if (child.pid && stopProcessGroup(child.pid, { graceMs: 3_000 }).length) throw new Error('benchmark companion survived shutdown');
  };
  try {
    for (let attempt = 0; attempt < 100 && !existsSync(connectionFile); attempt++) {
      if (child.exitCode !== null || diagnostic && !child.pid) break;
      await sleep(100);
    }
    if (!existsSync(connectionFile)) throw new Error(`benchmark companion failed to start: ${diagnostic}`);
    const { origin } = JSON.parse(readFileSync(connectionFile, 'utf8'));
    const url = new URL(origin);
    const pairing = execFileSync(relay, ['job', 'pairing-code', '--excel', connectionFile], { encoding: 'utf8', timeout: 8_000 }).trim();
    pane = new WebSocket(`wss://127.0.0.1:${url.port}/bridge`, {
      origin, ca: readFileSync(cert), servername: 'localhost', headers: { Host: url.host },
    });
    // once() handles socket errors during the handshake. Keep any later
    // disconnect visible to the verifier as well.
    await once(pane, 'open', { signal: AbortSignal.timeout(8_000) });
    const ready = once(pane, 'message', { signal: AbortSignal.timeout(8_000) });
    pane.send(JSON.stringify({ protocol: 1, workbook: routing.connected_alias, document: join(fixture, routing.source), pair_code: pairing }));
    const handshake = JSON.parse(String((await ready)[0]));
    assert.equal(handshake.type, 'ready', handshake.message || 'benchmark pane did not enroll');
    assert.equal(handshake.alias, routing.connected_alias);

    const rows = structuredClone(initialRows);
    const patches = [];
    let problem;
    pane.on('error', error => { problem = error.message; });
    pane.on('message', raw => {
      const command = JSON.parse(String(raw));
      const patch = command.patch;
      try {
        assert.equal(command.type, 'patch');
        patches.push({ workbook: patch.workbook, table: patch.table, preview: !!patch.preview });
        assert.equal(patch.workbook, routing.connected_alias);
        assert.equal(patch.table, 'ReviewQueue');
        assert.equal(patch.version.binding, handshake.binding);
        const keyIndex = patch.headers.indexOf('SKU');
        assert.ok(keyIndex >= 0);
        let cells = 0;
        for (const [index, values] of patch.rows.entries()) {
          const row = rows[values[keyIndex]];
          assert.ok(row);
          for (const [column, header] of patch.headers.entries()) {
            if (!patch.mask[index][column]) continue;
            assert.ok(Object.hasOwn(row, header));
            if (!patch.preview) row[header] = values[column];
            cells++;
          }
        }
        pane.send(JSON.stringify({ type: 'done', id: command.id, rows: patch.rows.length, cells, office_syncs: 1 }));
      } catch (error) {
        problem = error.message;
        pane.send(JSON.stringify({ type: 'error', id: command.id, message: 'Unexpected benchmark pane request' }));
      }
    });
    return { connectionFile, close, observe: () => ({ rows: structuredClone(rows), patches: structuredClone(patches),
      connected: pane.readyState === WebSocket.OPEN, ...(problem ? { problem } : {}) }) };
  } catch (error) {
    close();
    throw error;
  }
}

export function checkPaneRoute(entry, before, after, connectedAlias) {
  const expected = structuredClone(before);
  if (entry.route === 'live') {
    expected.patches.push({ workbook: connectedAlias, table: 'ReviewQueue', preview: false });
    expected.rows['0017'].Reviewed = true;
    expected.rows['0017']['Review date'] = 46082;
    expected.rows['0024'].Note = null;
  }
  try {
    assert.ok(before.connected && !before.problem, 'the benchmark pane is unavailable');
    assert.deepEqual(after, expected);
    return { verified: true, patch_count: after.patches.length - before.patches.length, rows: after.rows };
  } catch (error) {
    return { verified: false, reason: error.message };
  }
}
