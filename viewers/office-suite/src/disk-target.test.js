import assert from 'node:assert/strict';
import { test } from 'node:test';

import { askToWrite, DiskChangedError, sameTarget, writeTarget } from './disk-target.js';

const bytes = (text) => new TextEncoder().encode(text);

/** A file handle whose swap file takes its place only when the stream closes. */
function handleOf(content, { fail, race } = {}) {
	let current = { data: bytes(content), modified: 1 };
	const log = [];
	return {
		log,
		get text() {
			return new TextDecoder().decode(current.data);
		},
		getFile: async () => ({ size: current.data.length, lastModified: current.modified }),
		async createWritable() {
			let swap;
			return {
				async write(data) {
					if (fail === 'write') throw new DOMException('full', 'QuotaExceededError');
					swap = data;
					if (race) current = { data: bytes(race), modified: 2 };
				},
				async close() {
					if (fail === 'close') throw new DOMException('blocked', 'AbortError');
					current = { data: swap, modified: current.modified + 1 };
					log.push('close');
				},
				abort: async () => void log.push('abort'),
			};
		},
	};
}

test('a write replaces the file and returns its new stamp', async () => {
	const handle = handleOf('one');
	const stamp = await writeTarget({ type: 'browser', handle }, bytes('three'), {
		size: 3,
		modified: 1,
	});
	assert.equal(handle.text, 'three');
	assert.deepEqual(stamp, { size: 5, modified: 2 });
});

for (const fail of ['write', 'close'])
	test(`a failed ${fail} leaves the file as it was`, async () => {
		const handle = handleOf('one', { fail });
		await assert.rejects(writeTarget({ type: 'browser', handle }, bytes('two')));
		assert.equal(handle.text, 'one');
		assert.deepEqual(handle.log, ['abort']);
	});

test('a file that changes while the new one is written is not replaced', async () => {
	const handle = handleOf('one', { race: 'theirs' });
	await assert.rejects(
		writeTarget({ type: 'browser', handle }, bytes('two'), { size: 3, modified: 1 }),
		DiskChangedError,
	);
	assert.equal(handle.text, 'theirs');
	assert.deepEqual(handle.log, ['abort']);
});

test('permission is asked for only when it is missing, and no gesture means no answer', async () => {
	const handle = (state, request) => ({
		type: 'browser',
		handle: { queryPermission: async () => state, requestPermission: request },
	});
	assert.equal(await askToWrite(handle('granted', assert.fail)), 'granted');
	assert.equal(await askToWrite(handle('prompt', async () => 'denied')), 'denied');
	const refuse = async () => {
		throw new DOMException('User activation is required', 'SecurityError');
	};
	assert.equal(await askToWrite(handle('prompt', refuse)), 'prompt');
});

test('two targets are the same file only when their kind agrees', async () => {
	const handle = { isSameEntry: async (other) => other === handle };
	assert.equal(await sameTarget({ type: 'browser', handle }, { type: 'browser', handle }), true);
	assert.equal(await sameTarget({ type: 'browser', handle }, { type: 'native', path: 'x' }), false);
	assert.equal(
		await sameTarget({ type: 'native', path: 'x' }, { type: 'native', path: 'x' }),
		true,
	);
});

test('the desktop app writes raw bytes with the path and the expected version in headers', async (t) => {
	const calls = [];
	let answer = async () => ({ size: 3, modified: 9 });
	globalThis.window = {
		__TAURI_INTERNALS__: {
			invoke: (command, args, options) => {
				calls.push([command, args, options?.headers]);
				return answer();
			},
		},
	};
	t.after(() => delete globalThis.window);
	const target = { type: 'native', path: 'C:\\Résumé #1.docx' };
	const expected = { size: 1, modified: 2 };
	assert.deepEqual(await writeTarget(target, bytes('one'), expected), { size: 3, modified: 9 });
	const [[command, body, headers]] = calls;
	assert.equal(command, 'disk_file_write');
	assert.deepEqual([...body], [...bytes('one')]);
	assert.equal(decodeURIComponent(headers['x-disk-path']), target.path);
	assert.equal(Number(headers['x-disk-size']), 1);
	assert.equal(Number(headers['x-disk-modified']), 2);
	answer = () => Promise.reject('changed');
	await assert.rejects(writeTarget(target, bytes('one'), expected), DiskChangedError);
	answer = () => Promise.reject('missing');
	assert.equal(await askToWrite(target), 'missing');
});
