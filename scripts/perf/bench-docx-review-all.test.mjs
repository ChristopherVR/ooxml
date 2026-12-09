import assert from 'node:assert/strict';
import { test } from 'node:test';

import {
	makeDenseReviewFixture,
	verifyPackageParts,
	verifyReviewedBody,
	verifyReviewInput,
} from './bench-docx-review-all.mjs';

const paragraph = (line, status) => ({
	type: 'paragraph',
	runs: [
		{ text: 'Dispatch record ' + line + ': ' },
		{ text: 'Customer window ' + status + '.', bold: true },
	],
});

const table = {
	type: 'table',
	rows: Array.from({ length: 4 }, (_, row) =>
		Array.from({ length: 3 }, (_, col) => ({
			paragraphs: [{ runs: [{ text: 'Summary ' + (row + 1) + '.' + (col + 1) }] }],
		})),
	),
};

test('dense review authors explicit replacement pairs only in alternating paragraphs', () => {
	const parts = makeDenseReviewFixture((_, parts) => parts, 3);
	const main = parts.get('word/document.xml');
	assert.deepEqual(
		[...main.matchAll(/<w:del w:id="(\d+)"/gu)].map((match) => match[1]),
		['1', '3'],
	);
	assert.deepEqual(
		[...main.matchAll(/<w:ins w:id="(\d+)"/gu)].map((match) => match[1]),
		['2', '4'],
	);
	assert.equal([...main.matchAll(/<w:delText>Customer window pending\.<\/w:delText>/gu)].length, 2);
	assert.match(parts.get('word/header1.xml'), /Dispatch review/u);
});

test('proof distinguishes each review outcome and checks unchanged text and formatting', () => {
	const accepted = { blocks: [paragraph(1, 'confirmed'), paragraph(2, 'pending'), table] };
	const rejected = { blocks: [paragraph(1, 'pending'), paragraph(2, 'pending'), table] };
	assert.notEqual(
		verifyReviewedBody(accepted, 2, 'accept'),
		verifyReviewedBody(rejected, 2, 'reject'),
	);
	assert.throws(() => verifyReviewedBody(rejected, 2, 'accept'), /dispatch record 1/u);
	assert.throws(() => verifyReviewedBody(accepted, 2, 'reject'), /dispatch record 1/u);
	const damaged = { blocks: [...accepted.blocks] };
	damaged.blocks[1] = paragraph(2, 'pending');
	damaged.blocks[1].runs[1].bold = false;
	assert.throws(() => verifyReviewedBody(damaged, 2, 'accept'), /dispatch record 2/u);
	const alteredTable = structuredClone(accepted);
	alteredTable.blocks[2].rows[0][0].paragraphs[0].runs[0].text = 'Different summary';
	assert.throws(() => verifyReviewedBody(alteredTable, 2, 'accept'), /Summary 1.1/u);
});

test('proof rejects missing revision pairs and duplicate IDs', () => {
	const revision = { author: 'Dispatch reviewer', date: '2000-01-01T12:00:00Z', id: '1' };
	assert.equal(
		verifyReviewInput({ listRevisions: () => [revision, { ...revision, id: '2' }] }, {}, 2),
		2,
	);
	assert.throws(() => verifyReviewInput({ listRevisions: () => [revision] }, {}, 2), /pair count/u);
	assert.throws(() => verifyReviewInput({ listRevisions: () => [revision, revision] }, {}, 2));
});

test('proof rejects lost, unchanged or unrelated altered package parts', () => {
	const before = { 'word/document.xml': 'prior', 'word/header1.xml': 'header' };
	const after = { ...before, 'word/document.xml': 'reviewed' };
	assert.equal(verifyPackageParts(before, after), 'reviewed');
	assert.throws(() => verifyPackageParts(before, before), /did not persist/u);
	assert.throws(
		() => verifyPackageParts(before, { ...after, 'word/header1.xml': 'changed' }),
		/Unrelated part changed/u,
	);
	assert.throws(
		() => verifyPackageParts(before, { 'word/document.xml': 'reviewed' }),
		/part list/u,
	);
});
