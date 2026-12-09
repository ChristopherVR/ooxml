import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import {
	assertComparison,
	makeComparisonFixture,
	normalizeBodyRuns,
} from './bench-docx-compare.mjs';

const delta = {
	summary: { insertions: 1, deletions: 1, formatChanges: 0 },
	warnings: [],
	notCompared: ['moves'],
};
const changes = [
	{ kind: 'delete', text: 'pending' },
	{ kind: 'insert', text: 'confirmed' },
];

test('changes one word in the revised main part and nothing else in the input fixture', () => {
	const { original, revised } = makeComparisonFixture((_, parts) => parts, 12);
	const unchanged = [...original.keys()].filter((name) => name !== 'word/document.xml');
	assert.equal(unchanged.length, 4);
	assert.deepEqual([...original.keys()], [...revised.keys()]);
	for (const name of unchanged) assert.equal(original.get(name), revised.get(name));
	const raw = revised.get('word/document.xml');
	assert.equal(raw.match(/Customer window confirmed\./gu).length, 1);
	assert.equal(
		raw.replace('Customer window confirmed.', 'Customer window pending.'),
		original.get('word/document.xml'),
	);
});

test('requires the exact edit instead of no work or an unrelated change', () => {
	assert.doesNotThrow(() => assertComparison(delta, changes));
	assert.throws(() => assertComparison(delta, []), { code: 'ERR_ASSERTION' });
	assert.throws(() => assertComparison(delta, [changes[0], { kind: 'insert', text: 'approved' }]), {
		code: 'ERR_ASSERTION',
	});
});

test('rejects unsupported or incomplete coverage of the benign fixture', () => {
	assert.throws(
		() => assertComparison({ ...delta, warnings: ['comparison warning'] }, changes),
		/warning/u,
	);
	assert.throws(
		() => assertComparison({ ...delta, notCompared: ['headersAndFooters'] }, changes),
		/unsupported/u,
	);
});

test('keeps adjacent formatting distinct without depending on equivalent run splits', () => {
	const table = { type: 'table' };
	const original = {
		blocks: [
			{
				type: 'paragraph',
				runs: [
					{ text: 'Dispatch ' },
					{ text: 'record: ' },
					{ text: 'Window ', bold: true },
					{ text: 'confirmed', bold: true },
					{ text: '.' },
				],
			},
			table,
		],
	};
	const normalized = normalizeBodyRuns(original);
	assert.deepEqual(normalized.blocks[0].runs, [
		{ text: 'Dispatch record: ', bold: false },
		{ text: 'Window confirmed', bold: true },
		{ text: '.', bold: false },
	]);
	assert.equal(normalized.blocks[1], table);
	assert.equal(original.blocks[0].runs.length, 5);
});

test('rejects invalid workload shapes before importing packaged code', () => {
	const result = spawnSync(
		process.execPath,
		[fileURLToPath(new URL('./bench-docx-compare.mjs', import.meta.url)), '--paragraphs=1'],
		{ encoding: 'utf8' },
	);
	assert.equal(result.status, 1);
	assert.match(result.stderr, /--paragraphs must be an integer/u);
});
