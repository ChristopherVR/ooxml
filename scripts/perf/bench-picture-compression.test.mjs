import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { posix } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { checkRewriteReport, verifyRelationships } from './bench-picture-compression.mjs';

const script = fileURLToPath(new URL('./bench-picture-compression.mjs', import.meta.url));
const report = {
	rewritten: [
		{
			partName: 'word/media/photo.png',
			newPartName: 'word/media/photo.jpg',
			bytesBefore: 20_000,
			bytesAfter: 6_000,
			widthBefore: 1_200,
			heightBefore: 800,
			widthAfter: 600,
			heightAfter: 400,
			deletedCrop: false,
		},
	],
	skipped: [{ partName: 'word/media/logo.png', reason: 'not-smaller' }],
};
const fixture = { rewrites: [['word/media/photo.png', 1_200, 800, 600, 400]], skipped: 1 };

test('refuses a no-op or different workload, and requires the crop to be preserved', () => {
	checkRewriteReport(report, fixture);
	assert.throws(
		() => checkRewriteReport({ ...report, rewritten: [] }, fixture),
		/expected pictures/u,
	);
	assert.throws(
		() => checkRewriteReport({ ...report, skipped: [] }, fixture),
		/number of skipped pictures/u,
	);
	for (const [change, message] of [
		[{ widthAfter: 599 }, /expected dimensions/u],
		[{ bytesAfter: 30_000 }, /got bigger/u],
		[{ newPartName: 'word/media/photo.png' }, /Expected a JPEG/u],
		[{ deletedCrop: true }, /leave crop rectangles/u],
	]) {
		const changed = { ...report, rewritten: [{ ...report.rewritten[0], ...change }] };
		assert.throws(() => checkRewriteReport(changed, fixture), message);
	}
});

test('allows only verified redirects of the same internal relationships', () => {
	const owner = 'word/document.xml';
	const resolve = (source, target) => posix.normalize(posix.join(posix.dirname(source), target));
	const redirect = new Map([['word/media/photo.png', 'word/media/photo.jpg']]);
	const relationships = (target) =>
		new Map([
			['r1', { id: 'r1', type: 'image', target, mode: 'Internal' }],
			['r2', { id: 'r2', type: 'link', target: 'media/photo.png', mode: 'External' }],
		]);
	const before = relationships('media/photo.png');
	const after = relationships('media/photo.jpg');
	assert.deepEqual(
		verifyRelationships(before, after, redirect, owner, resolve),
		new Set(redirect.keys()),
	);
	assert.throws(
		() => verifyRelationships(before, before, redirect, owner, resolve),
		/target not redirected/u,
	);
	after.set('r2', { ...after.get('r2'), target: 'media/photo.jpg' });
	assert.throws(
		() => verifyRelationships(before, after, redirect, owner, resolve),
		/Unrelated relationship changed/u,
	);
	after.delete('r1');
	assert.throws(
		() => verifyRelationships(before, after, redirect, owner, resolve),
		/Relationship IDs changed/u,
	);
});

test('rejects unknown workloads and invalid sample counts before loading built packages', () => {
	for (const args of [
		['--fixture', 'bogus'],
		['--runs', '0'],
		['--runs', '31'],
		['--runs', '1e1'],
	]) {
		const result = spawnSync(process.execPath, [script, ...args], { encoding: 'utf8' });
		assert.equal(result.status, 1);
		assert.match(result.stderr, /--fixture must|--runs must/u);
	}
});
