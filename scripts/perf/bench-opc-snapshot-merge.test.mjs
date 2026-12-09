import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { replaceUnique, verifyConflict, verifyPayloads } from './bench-opc-snapshot-merge.mjs';

const script = fileURLToPath(new URL('./bench-opc-snapshot-merge.mjs', import.meta.url));

test('requires a deterministic edit to one authored value', () => {
	assert.equal(replaceUnique('<t>before</t>', 'before', 'after'), '<t>after</t>');
	assert.throws(() => replaceUnique('<t></t>', 'before', 'after'), /exactly one/u);
	assert.throws(() => replaceUnique('before before', 'before', 'after'), /exactly one/u);
	assert.throws(() => replaceUnique('before', 'before', 'before'), /must change/u);
});

test('requires the two merged XML payloads and every untouched Office file', () => {
	const slide = 'ppt/slides/slide1.xml';
	const core = 'docProps/core.xml';
	const media = 'ppt/media/illustration.png';
	const expected = new Map([
		[slide, 'both edits'],
		[core, 'title + subject'],
		[media, 'original media'],
	]);
	const reordered = new Map([...expected].reverse());
	assert.equal(verifyPayloads(expected, reordered), verifyPayloads(expected, expected));
	assert.throws(
		() => verifyPayloads(expected, new Map(expected).set(slide, 'local only')),
		/slide1/u,
	);
	assert.throws(
		() => verifyPayloads(expected, new Map(expected).set(core, 'title only')),
		/core\.xml/u,
	);
	assert.throws(
		() => verifyPayloads(expected, new Map(expected).set(media, 'tampered')),
		/illustration/u,
	);
	reordered.delete(media);
	assert.throws(() => verifyPayloads(expected, reordered), /inventory changed/u);
});

test('does not count an unrelated failure, an overlap with output, or a success as a title refusal', () => {
	const issues = ['root/|title: overlapping text changes'];
	assert.doesNotThrow(() => verifyConflict({ status: 'unresolved', issues }));
	assert.throws(() => verifyConflict({ status: 'merged', bytes: new Uint8Array() }), /should not/u);
	assert.throws(
		() => verifyConflict({ status: 'unresolved', issues, bytes: new Uint8Array() }),
		/must not/u,
	);
	assert.throws(
		() => verifyConflict({ status: 'unresolved', issues: ['Invalid Office package'] }),
		/title/u,
	);
});

test('rejects invalid run counts before requiring production bundles', () => {
	const result = spawnSync(process.execPath, [script, '--runs', '0'], { encoding: 'utf8' });
	assert.equal(result.status, 1);
	assert.match(result.stderr, /--runs must be an integer between 1 and 30/u);
});
