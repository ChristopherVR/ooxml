import assert from 'node:assert/strict';
import { test } from 'node:test';
import { verifyPagination } from './bench-docx-incremental-layout.mjs';

function page(...lines) {
	return {
		columns: [
			{
				blocks: lines.map((text) => ({ kind: 'paragraph', lines: [{ fragments: [{ text }] }] })),
			},
		],
	};
}

function observed() {
	const prefix = page('Dispatch record 1: Customer window pending.');
	const suffix = page('Dispatch record 3: Customer window pending.');
	const before = {
		pages: [prefix, page('Dispatch record 2: Customer window pending.'), suffix],
	};
	const edited = {
		pages: [prefix, page('Dispatch record 2: Customer window confirmed.'), suffix],
	};
	return {
		count: 3,
		before,
		edited,
		fullBefore: structuredClone(before),
		fullEdited: structuredClone(edited),
		repeated: { pages: edited.pages.slice() },
		initial: { mode: 'full', placed: 4, fromPage: 0 },
		edit: { mode: 'incremental', placed: 1, fromPage: 1 },
		idle: { mode: 'unchanged', placed: 0, fromPage: 3 },
	};
}

test('reports verified placement and page reuse independent of timing', () => {
	const result = verifyPagination(observed());
	assert.equal(result.edit.placed, 1);
	assert.equal(result.idle.placed, 0);
	assert.equal(result.sharedPages, 2);
	assert.notEqual(result.initialLayoutSha256, result.editedLayoutSha256);
	assert.deepEqual(result, verifyPagination(observed()));
});

test('rejects visible divergence on a supposedly equivalent edited page', () => {
	const sample = observed();
	sample.fullEdited.pages[1].columns[0].blocks[0].lines[0].fragments[0].text = 'Wrong value';
	assert.throws(() => verifyPagination(sample), /Edited pagination differs/);
});

test('rejects an apparent incremental pass that does all the work', () => {
	const sample = observed();
	sample.edit.placed = sample.initial.placed;
	assert.throws(() => verifyPagination(sample), /did not reuse layout work/);
});

test('rejects unchanged pass copies that do not reuse the result pages', () => {
	const sample = observed();
	sample.repeated = structuredClone(sample.edited);
	assert.throws(() => verifyPagination(sample), /Idle page reuse/);
});

test('rejects equal layout results when both still show the old text', () => {
	const sample = observed();
	sample.edited = sample.before;
	sample.fullEdited = sample.fullBefore;
	sample.repeated = sample.before;
	assert.throws(() => verifyPagination(sample), /edited text did not reach/);
});
