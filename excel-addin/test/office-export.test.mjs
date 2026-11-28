import assert from 'node:assert/strict';
import { test } from 'node:test';
import { base64, exportOfficeDocument } from '../dist/office-export.js';

// Office's file API: getFileAsync hands over a file in slices, and only one
// file may be open at a time.
function office({ bytes, sliceSize, failAt, fail } = {}) {
    const calls = { types: [], closed: 0, open: 0 };
    globalThis.Office = {
        FileType: { Compressed: 'compressed', Pdf: 'pdf' },
        AsyncResultStatus: { Succeeded: 'succeeded', Failed: 'failed' },
        context: { document: {
            getFileAsync(type, options, callback) {
                calls.types.push(type);
                if (fail) return callback({ status: 'failed', error: { message: fail } });
                if (calls.open) return callback({ status: 'failed', error: { message: 'Only one file can be open' } });
                calls.open++;
                const size = options.sliceSize ?? sliceSize;
                const count = Math.ceil(bytes.length / size);
                callback({ status: 'succeeded', value: {
                    sliceCount: count,
                    getSliceAsync(index, done) {
                        if (index === failAt) return done({ status: 'failed', error: { message: 'slice lost' } });
                        done({ status: 'succeeded', value: { data: Array.from(bytes.subarray(index * size, (index + 1) * size)) } });
                    },
                    closeAsync(done) { calls.closed++; calls.open--; done({ status: 'succeeded' }); },
                } });
            },
        } },
    };
    return calls;
}

test('an export sends every slice of the open document in order, then closes the file', async () => {
    const bytes = Uint8Array.from({ length: 2500 }, (_, i) => i % 251);
    const calls = office({ bytes });
    const received = [];
    const result = await exportOfficeDocument('document', 1000, async (slice, index, count) => { received.push({ index, count, length: slice.length, first: slice[0] }); });
    assert.deepEqual(result, { bytes: 2500, slices: 3 });
    assert.deepEqual(received.map((r) => [r.index, r.count, r.length]), [[0, 3, 1000], [1, 3, 1000], [2, 3, 500]]);
    assert.equal(received[1].first, 1000 % 251);
    assert.deepEqual(calls.types, ['compressed']);
    assert.equal(calls.closed, 1);
});

test('a PDF asks Office for a PDF, and a failure closes the file and says why', async () => {
    let calls = office({ bytes: Uint8Array.from([37, 80, 68, 70]) });
    await exportOfficeDocument('pdf', 1000, async () => {});
    assert.deepEqual(calls.types, ['pdf']);

    calls = office({ bytes: Uint8Array.from({ length: 3000 }, () => 7), failAt: 1 });
    await assert.rejects(exportOfficeDocument('document', 1000, async () => {}), /part 2 of the file: slice lost/);
    assert.equal(calls.closed, 1, 'a failed slice still closes the file');

    calls = office({ bytes: Uint8Array.from({ length: 3000 }, () => 7) });
    await assert.rejects(exportOfficeDocument('document', 1000, async () => { throw new Error('socket closed'); }), /socket closed/);
    assert.equal(calls.closed, 1, 'a failed send still closes the file');
    await exportOfficeDocument('document', 1000, async () => {});

    office({ fail: 'The document is protected' });
    await assert.rejects(exportOfficeDocument('pdf', 1000, async () => {}), /could not make a PDF of the document: The document is protected/);
    office({ bytes: new Uint8Array(0) });
    await assert.rejects(exportOfficeDocument('document', 1000, async () => {}), /empty file/);
});

test('base64 matches Node for a slice larger than one piece', () => {
    const bytes = Uint8Array.from({ length: 100_000 }, (_, i) => (i * 7) % 256);
    assert.equal(base64(bytes), Buffer.from(bytes).toString('base64'));
});
