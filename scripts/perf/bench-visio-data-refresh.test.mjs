import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';
import { inventory, verifiedZipChanges } from './bench-visio-data-refresh.mjs';

test('refresh input reorders retained keys and replaces removed linked devices', () => {
	const fixture = inventory(48, 12);
	assert.equal(fixture.rows.length, 48);
	assert.equal(fixture.links.length, 12);
	assert.deepEqual([...fixture.removed], ['1', '12']);
	assert.deepEqual(fixture.refreshed[0], ['Device-0048', '79', 'Verified & active']);
	assert.deepEqual(fixture.refreshed.at(-1), ['New-0002', '50', 'À installer']);
	assert.equal(fixture.refreshed.length, 48);
	assert.equal(new Set(fixture.refreshed.map(([id]) => id)).size, 48);
	const removedKeys = [...fixture.removed].map((id) => fixture.rows[Number(id) - 1][0]);
	assert.ok(fixture.refreshed.every(([id]) => !removedKeys.includes(id)));
});

test('ZIP verification fails if reported changes hide untouched or rewritten members', async () => {
	const original = new JSZip();
	original.file('expected.xml', 'before');
	original.file('retained.xml', 'still present');
	const modified = new JSZip();
	modified.file('expected.xml', 'after');
	modified.file('retained.xml', 'still present');
	const saved = await modified.generateAsync({ type: 'nodebuffer' });
	assert.equal(await verifiedZipChanges(original, saved, ['expected.xml']), 1);
	await assert.rejects(verifiedZipChanges(original, saved, []), /expected\.xml/);
	await assert.rejects(
		verifiedZipChanges(original, saved, ['expected.xml', 'retained.xml']),
		/retained\.xml/,
	);
});

test('validates fixture and repetition count before importing built Visio', () => {
	const script = fileURLToPath(new URL('./bench-visio-data-refresh.mjs', import.meta.url));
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
