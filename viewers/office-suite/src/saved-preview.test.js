import assert from 'node:assert/strict';
import test from 'node:test';
import { previewReader } from './saved-preview.js';

const file = { id: 'minutes', kind: 'docx', name: 'Notes.docx', size: 3, revision: 1 };
const doc = { ...file, bytes: Uint8Array.of(4, 5, 6), cloud: { id: 'local' } };
const data = {
	preview: { items: [{ location: 'Paragraph 1', excerpt: 'Welcome' }], partial: false },
};

function setup(get) {
	const workers = [],
		results = [];
	const reader = previewReader(() => {
		const worker = {
			postMessage(message) {
				this.message = message;
			},
			terminate() {
				this.stopped = true;
			},
		};
		workers.push(worker);
		return worker;
	});
	return {
		workers,
		results,
		read: (info = file) => reader.saved({ get }, info, (view) => results.push(view)),
		converted: (load) => reader.converted('xlsx', load, (view) => results.push(view)),
		cancel: reader.cancel,
	};
}

test('a preview passes only type and saved bytes to the worker, then closes it', async () => {
	const { workers, results, read } = setup(() => doc);
	await read();
	const worker = workers[0];
	assert.deepEqual(worker.message, { kind: 'docx', bytes: doc.bytes, preview: true });
	worker.onmessage({ data });
	assert.deepEqual(results, [data.preview]);
	assert.equal(worker.stopped, true);
});

test('conversion preview uses the proposed copy in memory and ignores late work after cancellation', async () => {
	const { workers, results, converted, cancel } = setup(() =>
		assert.fail('A copy has no stored record.'),
	);
	const pending = Promise.withResolvers();
	const late = converted(() => pending.promise);
	cancel();
	pending.resolve(doc.bytes);
	await late;
	assert.equal(workers.length, 0);
	await converted(() => doc.bytes);
	assert.deepEqual(workers[0].message, { kind: 'xlsx', bytes: doc.bytes, preview: true });
	cancel();
	assert.equal(workers[0].stopped, true);
	workers[0].onmessage({ data });
	assert.deepEqual(results, []);
	await converted(() => new Uint8Array());
	await converted(() => {
		throw new Error('conversion failed');
	});
	assert.deepEqual(results, [null, null]);
});

test('late reads and parser replies cannot replace a different file or reopen a preview', async () => {
	const pending = Promise.withResolvers();
	let get = () => pending.promise;
	const { workers, results, read, cancel } = setup(() => get());
	const late = read();
	get = () => doc;
	await read();
	pending.resolve(doc);
	await late;
	assert.equal(workers.length, 1);
	await read();
	assert.equal(workers[0].stopped, true);
	workers[0].onmessage({ data });
	cancel();
	assert.equal(workers[1].stopped, true);
	workers[1].onmessage({ data });
	assert.deepEqual(results, []);
});

test('embedded, changed and oversized copies never enter the preview worker', async () => {
	let count = 0;
	const { workers, results, read } = setup(() => {
		count++;
		return doc;
	});
	await read({ ...file, parent: { id: 'p' } });
	await read({ ...file, size: 32 * 1024 * 1024 + 1 });
	await read({ ...file, revision: 2 });
	await read({ ...file, id: 'different' });
	assert.equal(count, 2);
	assert.deepEqual(results, [null, null, null, null]);
	assert.equal(workers.length, 0);
});

test('search matches can be reused only for the same saved revision', async () => {
	let current = doc;
	const result = [];
	const read = previewReader(() => {
		throw new Error('No new parser should be needed');
	});
	const open = () =>
		read.saved({ get: () => current }, file, (view) => result.push(view), data.preview);
	await open();
	current = { ...doc, revision: 2 };
	await open();
	assert.deepEqual(result, [data.preview, null]);
});

test('a failed read, a blocked worker and a slow parser leave Open available', async (t) => {
	t.mock.timers.enable({ apis: ['setTimeout'] });
	let failed = true;
	const { workers, results, read } = setup(() => {
		if (failed) throw new Error('storage details');
		return doc;
	});
	await read();
	failed = false;
	await read();
	workers[0].onerror({ preventDefault() {} });
	await read();
	t.mock.timers.tick(20000);
	workers[1].onmessage({ data });
	assert.equal(
		workers.every((w) => w.stopped),
		true,
	);
	assert.deepEqual(results, [null, null, null]);
});
