import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { verifyVisibleHits } from './bench-teams-browser.mjs';

const script = fileURLToPath(new URL('./bench-teams-browser.mjs', import.meta.url));

test('rejects invalid run counts and oversized workspaces before building the suite or launching Chromium', () => {
	for (const [option, value] of [
		['--runs', '0'],
		['--runs', '1e1'],
		['--rows', '951'],
	]) {
		const result = spawnSync(process.execPath, [script, option, value], { encoding: 'utf8' });
		assert.equal(result.status, 1);
		assert.match(result.stderr, new RegExp(option + ' must be an integer', 'u'));
	}
});

test('validates all rendered names, channels and snippets in order', () => {
	const expected = [
		['bench-2', 'Operations', 'ada', 'Ada Reyes', 'A'.repeat(110)],
		['bench-1', 'Field support', 'lin', 'Lin Zhao', 'Revised proposal'],
	];
	const labels = [
		'Ada Reyes in # Operations ' + 'A'.repeat(100),
		'Lin Zhao in # Field support Revised proposal',
	];
	assert.equal(verifyVisibleHits(labels, expected).hits, 2);
	assert.equal(verifyVisibleHits([], []).hits, 0);
	for (const bad of [
		[...labels].reverse(),
		labels.slice(1),
		[labels[0], labels[1].replace('Field support', 'Operations')],
		[labels[0] + 'A', labels[1]],
	])
		assert.throws(() => verifyVisibleHits(bad, expected), /results differed/u);
});
