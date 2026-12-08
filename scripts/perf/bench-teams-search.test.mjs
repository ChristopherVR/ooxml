import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import {
	expectedSearchResults,
	searchWorkload,
	verifySearchResults,
} from './bench-teams-search.mjs';

const script = fileURLToPath(new URL('./bench-teams-search.mjs', import.meta.url));

test('produces searchable messages across twelve channels, one archived', () => {
	const messages = searchWorkload(60);
	assert.deepEqual(searchWorkload(60), messages);
	assert.equal(messages.length, 720);
	assert.equal(messages.filter(({ archived }) => archived).length, 60);
	assert.equal(messages.filter(({ deleted }) => deleted).length, 1);
	const results = expectedSearchResults(messages);
	assert.equal(results.broad.length, 50);
	assert.equal(results.author.length, 50);
	assert.ok(results.narrow.length > 1 && results.narrow.length < 50);
	assert.deepEqual(results.broad[0].slice(0, 2), ['bench-9', 'Payments']);
	assert.ok(results.author.every(([, , id]) => id === 'jordan'));
	assert.deepEqual(results.miss, []);
	assert.deepEqual(results.clear, []);
});

test('fails the benchmark on stale, dropped, wrongly ordered or incorrectly included search hits', () => {
	const messages = [...searchWorkload(1).map((view) => ({ ...view, tag: 'amber' }))];
	const expected = expectedSearchResults(messages).broad;
	const searchResults = expected.map(([channelId, channelName, authorId, authorName, text]) => ({
		channelId,
		channelName,
		message: { authorId, authorName, text },
	}));
	assert.equal(expected.length, 10);
	assert.equal(searchResults[0].channelId, 'bench-10');
	const searchQuery = 'DEPLOYMENT';
	const state = { searchQuery, searchResults };
	assert.equal(verifySearchResults(state, searchQuery, expected).results, 10);
	assert.throws(() => verifySearchResults(state, 'deployment', expected), /not updated/u);
	assert.throws(
		() => verifySearchResults({ ...state, searchResults: [] }, searchQuery, expected),
		/output differed/u,
	);
	assert.throws(
		() =>
			verifySearchResults(
				{ ...state, searchResults: [...searchResults].reverse() },
				searchQuery,
				expected,
			),
		/output differed/u,
	);
	const archived = { ...searchResults[0], channelId: 'bench-11' };
	assert.throws(
		() =>
			verifySearchResults(
				{ ...state, searchResults: [archived, ...searchResults.slice(1)] },
				searchQuery,
				expected,
			),
		/output differed/u,
	);
});

test('rejects a zero run count or an oversized fixture before importing the engine', () => {
	for (const [option, value] of [
		['--runs', '0'],
		['--rows', '951'],
	]) {
		const result = spawnSync(process.execPath, [script, option, value], { encoding: 'utf8' });
		assert.equal(result.status, 1);
		assert.match(result.stderr, new RegExp(`${option} must be an integer`, 'u'));
	}
});
