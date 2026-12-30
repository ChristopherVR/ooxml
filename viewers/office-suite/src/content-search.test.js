import assert from 'node:assert/strict';
import test from 'node:test';
import { createContentSearch } from './content-search.js';

const file = (id, extra = {}) => ({ id, kind: 'docx', size: 2, revision: 1, ...extra });
const saved = (id, extra) => ({ ...file(id, extra), bytes: Uint8Array.of(4, 2) });
const hit = { match: { location: 'Document text', excerpt: 'Example' }, partial: false };

function setup(t, get = saved) {
	t.mock.timers.enable({ apis: ['setTimeout'] });
	const reads = [],
		workers = [],
		updates = [];
	const search = createContentSearch(
		{
			get(id) {
				reads.push(id);
				return get(id);
			},
		},
		() => {
			const worker = {
				requests: [],
				terminated: false,
				postMessage(data) {
					this.requests.push(data);
				},
				terminate() {
					this.terminated = true;
				},
			};
			workers.push(worker);
			return worker;
		},
	);
	const run = (files, term = 'Example') => search.run(files, term, (state) => updates.push(state));
	const tick = async (ms) => {
		t.mock.timers.tick(ms);
		await new Promise((resolve) => setImmediate(resolve));
	};
	return {
		run,
		cancel: search.cancel,
		interrupt: search.interrupt,
		tick,
		reads,
		workers,
		updates,
		latest: () => updates.at(-1),
	};
}

test('empty and out-of-scope searches never read bytes or start a worker', async (t) => {
	const { run, tick, reads, workers, latest } = setup(t);
	run([file('a')], '   ');
	assert.deepEqual(latest(), {
		matches: new Map(),
		total: 0,
		checked: 0,
		partial: 0,
		skipped: 0,
		done: true,
	});
	run([file('b')], 'x'.repeat(257));
	assert.equal(latest().skipped, 1);
	run([
		file('child', { parent: { id: 'd' } }),
		file('other', { kind: 'unknown' }),
		file('oversize', { size: 32 * 1024 * 1024 + 1 }),
		file('invalid', { size: -1 }),
	]);
	assert.equal(latest().total, 3);
	assert.equal(latest().skipped, 3);
	await tick(500);
	assert.deepEqual(reads, []);
	assert.deepEqual(workers, []);
});

test('only the last query reads files and a late storage response cannot replace its results', async (t) => {
	const pending = Promise.withResolvers();
	const { run, tick, reads, workers, latest, updates } = setup(t, (id) =>
		id === 'pending' ? pending.promise : saved(id),
	);
	run([file('abandoned')], 'Ex');
	await tick(200);
	run([file('pending')], 'Exa');
	await tick(250);
	run([file('kept')], '  Example  ');
	await tick(250);
	assert.deepEqual(reads, ['pending', 'kept']);
	assert.equal(workers.length, 1);
	assert.deepEqual(workers[0].requests, [
		{ kind: 'docx', bytes: Uint8Array.of(4, 2), term: 'Example' },
	]);
	workers[0].onmessage({ data: hit });
	const count = updates.length;
	pending.resolve(saved('pending'));
	await tick(0);
	assert.equal(updates.length, count);
	assert.equal(latest().done, true);
	assert.deepEqual([...latest().matches], [['kept', hit.match]]);
});

test('typing reuses an idle worker but immediately stops an active scan', async (t) => {
	const { run, tick, interrupt, workers, updates } = setup(t);
	run([file('one')]);
	await tick(250);
	workers[0].onmessage({ data: hit });
	interrupt();
	run([file('two')], 'new');
	await tick(250);
	assert.equal(workers.length, 1);
	assert.equal(workers[0].requests.length, 2);
	const count = updates.length;
	interrupt();
	assert.equal(workers[0].terminated, true);
	workers[0].onmessage({ data: hit });
	assert.equal(updates.length, count);
});

test('only the matching saved revision reaches a worker, with no cloud details or file name', async (t) => {
	const { run, tick, workers, latest } = setup(t, (id) => {
		if (id === 'removed') throw new Error('gone');
		if (id === 'changed') return saved(id, { revision: 2 });
		if (id === 'unexpected') return saved('wrong-id');
		if (id === 'child') return saved(id, { parent: { id: 'd' } });
		return saved(id, { name: 'Private.docx', cloud: { baseline: Uint8Array.of(99) } });
	});
	run(
		['removed', 'changed', 'unexpected', 'child', 'bad', 'partial', 'good'].map((id) => file(id)),
	);
	await tick(250);
	const worker = workers[0];
	assert.equal(worker.requests.length, 1);
	assert.deepEqual(Object.keys(worker.requests[0]).sort(), ['bytes', 'kind', 'term']);
	worker.onmessage({ data: null });
	await tick(0);
	worker.onmessage({ data: { partial: true } });
	await tick(0);
	worker.onmessage({ data: hit });
	assert.deepEqual(latest(), {
		matches: new Map([['good', hit.match]]),
		total: 7,
		checked: 2,
		skipped: 5,
		partial: 1,
		done: true,
	});
});

test('successful scans briefly reuse reader modules and cancel always releases the worker', async (t) => {
	const { run, tick, workers, updates, cancel } = setup(t);
	run([file('a')]);
	await tick(250);
	const first = workers[0];
	first.onmessage({ data: hit });
	assert.equal(first.onmessage, null);
	run([file('b')]);
	await tick(250);
	assert.equal(workers.length, 1);
	first.onmessage({ data: {} });
	await tick(20_000);
	assert.equal(first.terminated, true);
	run([file('c')]);
	await tick(250);
	const stale = workers[1].onmessage;
	cancel();
	const count = updates.length;
	stale({ data: hit });
	await tick(60_000);
	assert.equal(workers[1].terminated, true);
	assert.equal(updates.length, count);
});

test('a stalled file is skipped and the next file uses a fresh worker', async (t) => {
	const { run, tick, workers, latest } = setup(t);
	run([file('stalled'), file('good')]);
	await tick(250);
	const stale = workers[0].onmessage;
	await tick(20_000);
	assert.equal(workers[0].terminated, true);
	stale({ data: hit });
	workers[1].onmessage({ data: hit });
	assert.deepEqual([...latest().matches], [['good', hit.match]]);
	assert.equal(latest().skipped, 1);
	assert.equal(latest().done, true);
});

test('a query deadline ends repeated stalls and a blocked worker leaves all files skipped', async (t) => {
	const { run, tick, workers, latest } = setup(t);
	const files = [file('a'), file('b'), file('c'), file('d')];
	run(files);
	await tick(250);
	for (let i = 0; i < 3; i++) await tick(20_000);
	assert.equal(latest().done, true);
	assert.equal(latest().skipped, 4);
	assert.equal(
		workers.every((worker) => worker.terminated),
		true,
	);
	run(files);
	await tick(250);
	workers.at(-1).onerror({ preventDefault() {} });
	assert.equal(latest().skipped, 4);
	assert.equal(latest().done, true);
});

test('work is bounded by file count and aggregate saved size before reading a file', async (t) => {
	const { run, tick, reads, latest } = setup(t, () => undefined);
	run(Array.from({ length: 101 }, (_, i) => file(String(i))));
	await tick(250);
	assert.equal(reads.length, 100);
	assert.equal(latest().skipped, 101);
	run(Array.from({ length: 6 }, (_, i) => file(String(i), { size: 32 * 1024 * 1024 })));
	await tick(250);
	assert.equal(reads.length, 104);
	assert.equal(latest().skipped, 6);
});
