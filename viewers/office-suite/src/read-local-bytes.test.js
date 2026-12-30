import assert from 'node:assert/strict';
import test from 'node:test';
import { readLocalBytes } from './read-local-bytes.js';

test('a transient missing file can recover from the same selection', async () => {
	let calls = 0;
	const file = new File(['ready'], 'Report.txt');
	const read = file.arrayBuffer.bind(file);
	file.arrayBuffer = async () => {
		calls++;
		if (calls < 3) throw new DOMException('Unavailable', 'NotFoundError');
		return read();
	};
	assert.deepEqual(await readLocalBytes(file), new TextEncoder().encode('ready'));
	assert.equal(calls, 3);
});

test('a missing file has bounded retries and every other error stops at once', async () => {
	for (const name of [
		'NotFoundError',
		'AbortError',
		'NotAllowedError',
		'NotReadableError',
		'SecurityError',
	]) {
		const error = new DOMException('Unavailable', name);
		let calls = 0;
		const file = {
			async arrayBuffer() {
				calls++;
				throw error;
			},
		};
		await assert.rejects(readLocalBytes(file), (failure) => failure === error);
		if (name === 'NotFoundError') assert.ok(calls > 0 && calls <= 10);
		else assert.equal(calls, 1);
	}
});
