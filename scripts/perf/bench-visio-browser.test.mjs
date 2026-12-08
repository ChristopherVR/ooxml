import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { changedArchiveParts } from './bench-visio-browser.mjs';

const script = fileURLToPath(new URL('./bench-visio-browser.mjs', import.meta.url));

test('invalid sample counts fail before building the suite or launching Chromium', () => {
	for (const value of ['0', '31', '1e1']) {
		const result = spawnSync(process.execPath, [script, '--runs', value], { encoding: 'utf8' });
		assert.equal(result.status, 1);
		assert.match(result.stderr, /--runs must be an integer/u);
	}
});

test('measures changed compressed parts without treating object identity as a change', () => {
	const part = (text, metadata = {}) => ({
		crc: 1,
		uncompressedSize: text.length,
		method: 0,
		compressedData: Buffer.from(text),
		...metadata,
	});
	const before = {
		order: ['page1', 'page2'],
		entries: new Map([
			['page1', part('xyz')],
			['page2', part('old')],
		]),
	};
	const untouched = {
		order: before.order,
		entries: new Map([
			['page1', part('xyz')],
			['page2', part('old')],
		]),
	};
	assert.deepEqual(changedArchiveParts(before, untouched), []);
	untouched.entries.set('page2', part('new'));
	assert.deepEqual(changedArchiveParts(before, untouched), ['page2']);
	untouched.entries.set('page1', part('xyz', { method: 8 }));
	assert.deepEqual(changedArchiveParts(before, untouched), ['page1', 'page2']);
	assert.throws(
		() => changedArchiveParts(before, { ...untouched, order: ['page2'] }),
		/ZIP parts/u,
	);
	assert.throws(() => changedArchiveParts(before, null), /readable VSDX/u);
});
