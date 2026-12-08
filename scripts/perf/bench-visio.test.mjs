import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { assertDrawing, verifySavedParts } from './bench-visio.mjs';

test('checks the reopened edit and catches dropped connectors', () => {
	const page = (id, name, shapes, connectors) => ({
		id,
		name,
		shapes: Array.from({ length: shapes }, () => ({ id: '1' })),
		connectors: new Array(connectors),
	});
	const drawing = {
		pages: [
			page('0', 'Logical architecture', 48, 40),
			page('1', 'Deployment network', 61, 34),
			page('2', 'Title block', 13, 0),
		],
		diagnostics: [{ code: 'cached-values-only' }],
	};
	drawing.pages[1].shapes[2] = { id: '3', text: { plainText: 'Approved & live' } };
	assert.doesNotThrow(() => assertDrawing(drawing, 'Approved & live'));
	assert.throws(() => assertDrawing(drawing, 'Reviewed'), /label did not round-trip/);
	drawing.pages[0].connectors.pop();
	assert.throws(() => assertDrawing(drawing, 'Approved & live'), /connectors changed/);
});

test('checks that a save rewrites only the target ZIP payload', () => {
	const part = 'visio/pages/page2.xml';
	const other = '_rels/.rels';
	const order = [other, part];
	const entry = (crc, contents) => ({
		crc,
		method: 0,
		uncompressedSize: contents.length,
		compressedSize: contents.length,
		compressedData: Buffer.from(contents),
	});
	const archive = (textCrc, relationships) => ({
		order,
		entries: new Map([
			[other, entry(1, relationships)],
			[part, entry(textCrc, 'text')],
		]),
	});
	const before = archive(10, 'links');
	assert.deepEqual(verifySavedParts(before, archive(11, 'links'), [part]), {
		retainedParts: 1,
		retainedCompressedBytes: 5,
	});
	assert.throws(() => verifySavedParts(before, before, [part]), /page bytes did not change/);
	assert.throws(() => verifySavedParts(before, archive(11, 'other'), [part]), /Payload changed/);
	assert.throws(
		() => verifySavedParts(before, archive(11, 'links'), [part, other]),
		/only write the target page/,
	);
});

test('rejects invalid run counts before loading the built engine', () => {
	const script = fileURLToPath(new URL('./bench-visio.mjs', import.meta.url));
	for (const value of ['0', '2.5', '51']) {
		const result = spawnSync(process.execPath, [script, '--runs', value], { encoding: 'utf8' });
		assert.equal(result.status, 1);
		assert.match(result.stderr, /--runs must be an integer/);
	}
});
