import assert from 'node:assert/strict';
import { test } from 'node:test';
import {
	editDispatchStatus,
	makeDispatchDocument,
	verifyDispatchDocument,
} from './bench-docx-open-edit-save.mjs';

const paragraph = (text) => ({ type: 'paragraph', runs: [{ text }] });
const record = (number) => ({
	type: 'paragraph',
	runs: [
		{ text: 'Dispatch record ' + number + ': ' },
		{ text: 'Customer window pending.', bold: true },
	],
});
function document() {
	return {
		blocks: [
			record(1),
			record(2),
			record(3),
			{
				type: 'table',
				rows: Array.from({ length: 4 }, (_, row) =>
					Array.from({ length: 3 }, (_, column) => ({
						paragraphs: [paragraph('Summary ' + (row + 1) + '.' + (column + 1))],
					})),
				),
			},
		],
		sections: [{ headers: { default: { blocks: [paragraph('Dispatch review')] } } }],
	};
}

test('generates deterministic Word XML, with a header relationship and a 4x3 summary', () => {
	const fixture = makeDispatchDocument((_, entries) => entries, 3);
	assert.deepEqual(
		fixture,
		makeDispatchDocument((_, entries) => entries, 3),
	);
	assert.equal(fixture.size, 5);
	assert.match(fixture.get('word/_rels/document.xml.rels'), /Target="header1.xml"/u);
	assert.match(fixture.get('word/header1.xml'), /Dispatch review/u);
	assert.match(fixture.get('word/document.xml'), /<w:b\/>/u);
	assert.equal((fixture.get('word/document.xml').match(/<w:tc>/gu) ?? []).length, 12);
});

test('edits the middle status with formatting and object identity for untouched blocks', () => {
	const input = document();
	const prior = structuredClone(input);
	const output = editDispatchStatus(input, 3);
	assert.deepEqual(input, prior);
	assert.equal(output.blocks[0], input.blocks[0]);
	assert.equal(output.blocks[2], input.blocks[2]);
	assert.equal(output.blocks[3], input.blocks[3]);
	assert.equal(output.blocks[1].runs[0], input.blocks[1].runs[0]);
	assert.deepEqual(output.blocks[1].runs[1], { text: 'Customer window confirmed.', bold: true });
	assert.notEqual(verifyDispatchDocument(input, 3), verifyDispatchDocument(output, 3, true));
});

test('validation rejects a lost formatting run, reordered table content, and a missing header', () => {
	const doc = document();
	doc.blocks[0].runs[1].bold = false;
	assert.throws(() => verifyDispatchDocument(doc, 3), /formatting changed/u);
	const changedTable = document();
	changedTable.blocks[3].rows[0].reverse();
	assert.throws(() => verifyDispatchDocument(changedTable, 3), /Summary 1\.1/u);
	const missingHeader = document();
	delete missingHeader.sections[0].headers;
	assert.throws(() => verifyDispatchDocument(missingHeader, 3), /Header changed/u);
});
