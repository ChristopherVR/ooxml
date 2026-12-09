import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { readPrefix } from './bench-opc-worksheet-stream.mjs';

test('the preview finds a split row marker and cancels the source without losing UTF-8', async () => {
	const xml = '<worksheet><sheetData><row><c>Ü</c></row><row>next</row></sheetData></worksheet>';
	const bytes = Buffer.from(xml);
	const utf8Split = bytes.indexOf(0xc3) + 1;
	const rowEnd = Buffer.byteLength(xml.slice(0, xml.indexOf('</row>'))) + 6;
	let cancelled = false;
	async function* chunks() {
		try {
			yield bytes.subarray(0, utf8Split);
			yield bytes.subarray(utf8Split, rowEnd - 3);
			yield bytes.subarray(rowEnd - 3, rowEnd + 1);
			throw new Error('The reader went past the requested row');
		} finally {
			cancelled = true;
		}
	}
	assert.deepEqual(await readPrefix(chunks(), 1), {
		text: bytes.subarray(0, rowEnd).toString('utf8'),
		rows: 1,
		deliveredBytes: rowEnd + 1,
		chunkCount: 3,
	});
	assert.equal(cancelled, true);
});

test('the preview reports a short stream rather than claiming the requested rows', async () => {
	async function* chunks() {
		yield Buffer.from('<worksheet><sheetData><row/></sheetData></worksheet>');
	}
	await assert.rejects(readPrefix(chunks(), 2), /before the requested row count/);
});

test('checks profiles and repetitions before loading the built package', () => {
	const script = fileURLToPath(new URL('./bench-opc-worksheet-stream.mjs', import.meta.url));
	for (const [flag, value, error] of [
		['--fixture', 'unknown', /--fixture must be small or large/],
		['--runs', '0', /--runs must be an integer/],
		['--runs', '21', /--runs must be an integer/],
	]) {
		const result = spawnSync(process.execPath, [script, flag, value], { encoding: 'utf8' });
		assert.equal(result.status, 1);
		assert.match(result.stderr, error);
	}
});
