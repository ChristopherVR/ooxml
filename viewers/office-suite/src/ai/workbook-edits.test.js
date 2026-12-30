import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createXlsxFromSheets, readXlsxRange } from 'ooxml-core/automation';
import {
	checkFormulas,
	checkRanges,
	inspect,
	prepareChanges,
	reviewSpreadsheet,
	validateChanges,
} from '../ai-operations.js';
import { choiceNote, choose, orderMatters, prerequisites } from './edit-order.js';
import { describeChanges } from './diff.js';
import { cellsBefore, stepNotes } from './step-notes.js';
import { workbookTitle } from './workbook-edits.js';

const ref = { id: 'd1', kind: 'xlsx', name: 'budget.xlsx', revision: 1 };
const op = (name, rest) => ({
	documentId: 'd1',
	type: 'workbook',
	op: name,
	sheetIndex: 0,
	...rest,
});
const cells = (sheetIndex, ...list) => ({
	documentId: 'd1',
	type: 'cells',
	sheetIndex,
	cells: list.map(([address, input]) => ({ address, input })),
});
const budget = async () => ({
	...ref,
	bytes: await createXlsxFromSheets([
		{
			name: 'Budget',
			rows: [
				['Item', 'Cost'],
				['Venue', 100],
				['Food', 50],
				['Total', '=SUM(B2:B3)'],
			],
		},
		{ name: 'Summary', rows: [['=Budget!B4']] },
	]),
});
const values = async (doc, sheet, range) =>
	(await readXlsxRange(doc.bytes, sheet, range)).cells.map((cell) => cell.value);

test('every allowed workbook edit is accepted, applied and has a plain line', async () => {
	const doc = await budget();
	const changes = [
		op('insertRows', { row: 1, count: 2 }),
		cells(0, ['A1', 'Offsite']),
		op('format', {
			range: 'A1:B1',
			style: {
				bold: true,
				size: 14,
				color: '#ffffff',
				fill: '#1F4E78',
				align: 'center',
				border: 'thin',
				wrap: false,
				numberFormat: '#,##0.00 "kr";[Red]-#,##0.00',
			},
		}),
		op('merge', { range: 'A1:B1', mode: 'center' }),
		op('unmerge', { range: 'A1:B1' }),
		op('insertColumns', { column: 'b', count: 1 }),
		op('deleteColumns', { column: 'B', count: 1 }),
		op('deleteRows', { row: 2, count: 1 }),
		op('clear', { range: 'A3', what: 'formats' }),
		op('addSheet', { name: 'Notes', sheetIndex: undefined }),
		cells(2, ['A1', '=Budget!B5']),
		op('renameSheet', { name: 'Costs' }),
		op('setName', { name: 'GrandTotal', formula: 'Costs!$B$5', sheetIndex: undefined }),
	];
	validateChanges(changes, [ref]);
	await checkFormulas({ changes });
	await checkRanges(changes);
	assert.deepEqual(changes.filter((c) => c.type === 'workbook').map(workbookTitle), [
		'Insert 2 rows above row 1',
		'Format A1:B1: bold, size 14, text colour #ffffff, fill #1F4E78, centred, thin borders, no text wrapping, number format #,##0.00 "kr";[Red]-#,##0.00',
		'Merge A1:B1 into one cell and centre it',
		'Split the merged cells in A1:B1',
		'Insert 1 column left of column B',
		'Delete column B',
		'Delete row 2',
		'Clear the formatting of A3',
		'Add a sheet named Notes at the end',
		'Rename the sheet to Costs',
		'Define the name GrandTotal as =Costs!$B$5',
	]);
	const review = await reviewSpreadsheet(changes, doc);
	assert.equal(review.steps.length, changes.length);
	assert.deepEqual(review.effects, []);
	const [next] = await prepareChanges(changes, [doc], { d1: review.proposal });
	assert.equal(next.revision, 2);
	assert.deepEqual(await values(next, 0, 'A1:A5'), ['Offsite', 'Item', 'Venue', 'Food', 'Total']);
	assert.deepEqual(await values(next, 2, 'A1'), [150]);
	const { sheets } = await inspect(next);
	assert.deepEqual(
		sheets.map((sheet) => sheet.name),
		['Costs', 'Summary', 'Notes'],
	);
});

test('edits outside the list, too large or badly formed are refused with a reason', async () => {
	const refused = [
		[op('deleteSheet'), /cannot delete sheets/],
		[op('deleteName', { name: 'X' }), /not one the assistant can make/],
		[op('constructor'), /not one the assistant can make/],
		[op('insertRows', { row: 0, count: 1 }), /its row is not valid/],
		[op('insertRows', { row: 1, count: 5000 }), /1 to 1000 rows/],
		[op('deleteColumns', { column: 'A', count: 101 }), /1 to 100 columns/],
		[op('insertRows', { row: 1, count: 1, sheetIndex: -1 }), /its sheet is not valid/],
		[op('format', { range: 'A:A', style: { bold: true } }), /its range is not valid/],
		[op('format', { range: 'A1', style: {} }), /sets no formatting/],
		[op('format', { range: 'A1', style: { font: { name: 'X' } } }), /sets font, which is not/],
		[op('format', { range: 'A1', style: { fill: 'red' } }), /its fill is not valid/],
		[op('format', { range: 'A1', style: { numberFormat: '0"kr' } }), /its numberFormat is not/],
		[op('clear', { range: 'A1', what: 'all' }), /only contents or formats/],
		[op('merge', { range: 'A1:B2', mode: 'toString' }), /merge mode/],
		[op('addSheet', { name: '' }), /1 to 31 characters/],
		[op('setName', { name: 'X' }), /its formula is not valid/],
	];
	for (const [change, why] of refused) assert.throws(() => validateChanges([change], [ref]), why);
	await assert.rejects(
		checkRanges([op('clear', { range: 'A1:Z1000' })]),
		/Clear the contents of A1:Z1000: an edit covers at most 10,000 cells/,
	);
	// The review names the edit, not its number in a list the user may have shortened.
	await assert.rejects(
		reviewSpreadsheet([op('renameSheet', { name: 'Summary' })], await budget()),
		/^Error: Rename the sheet to Summary: /,
	);
});

test('the formula policy covers defined names, with or without the equals sign', async () => {
	for (const formula of ['=WEBSERVICE("x")', 'WEBSERVICE("x")', "'[b.xlsx]S'!A1"]) {
		const change = op('setName', { name: 'Leak', formula, sheetIndex: undefined });
		await assert.rejects(checkFormulas({ changes: [change] }), /in the name Leak was rejected/);
		await assert.rejects(prepareChanges([change], [await budget()]), /refused/);
	}
});

test('the review shows what is lost and what cells hold when their edit runs', async () => {
	const doc = await budget();
	const changes = [op('deleteRows', { row: 2, count: 1 }), cells(0, ['B2', '70'])];
	const { steps, effects } = await reviewSpreadsheet(changes, doc);
	assert.deepEqual(stepNotes(changes[0], steps[0]), [
		'Removes 2 filled cells: A2 "Venue", B2 "100".',
	]);
	assert.deepEqual(cellsBefore(steps[1]), ['50']);
	assert.deepEqual(steps[1].at, { sheet: 0, ranges: ['B2'] });
	assert.deepEqual(effects, [
		{ where: 'Budget', address: 'B3', before: '150', after: '70' },
		{ where: 'Summary', address: 'A1', before: '150', after: '70' },
	]);
	const [next] = await prepareChanges(changes, [doc]);
	assert.deepEqual(await values(next, 0, 'A2:B3'), ['Food', 70, 'Total', 70]);
});

test('a card names the sheet each edit means and leaves moved values to the review', async () => {
	const doc = await budget();
	const content = await inspect(doc);
	assert.equal(content.sheetCount, 2);
	const details = describeChanges(
		[
			cells(0, ['b2', '1']),
			op('insertRows', { row: 1, count: 1 }),
			cells(0, ['B2', '2']),
			op('renameSheet', { name: 'Costs' }),
			op('addSheet', { name: 'Notes', sheetIndex: undefined }),
			cells(2, ['A1', '3']),
			op('format', { range: 'A1', style: { bold: true } }),
		],
		[{ id: 'd1', content }],
	);
	assert.deepEqual(details, [
		{ where: 'Budget', cells: [{ address: 'b2', before: '100', after: '1' }] },
		{ where: 'Budget' },
		{ where: 'Budget', cells: [{ address: 'B2', after: '2' }] },
		{ where: 'Budget', before: 'Budget' },
		{ where: 'Workbook', fixed: true, adds: 2 },
		{ where: 'Notes', cells: [{ address: 'A1', after: '3' }] },
		{ where: 'Costs' },
	]);
});

test('leaving out an edit leaves out those that need it, and including one brings what it needs', () => {
	const changes = [
		op('insertRows', { row: 1, count: 1 }),
		cells(0, ['A1', 'Title']),
		cells(1, ['A1', 'Elsewhere']),
		op('addSheet', { name: 'Notes', sheetIndex: undefined }),
		cells(2, ['A1', 'Text']),
		cells(1, ['A2', '=Budget!B5']),
		{ ...cells(0, ['A1', 'x']), documentId: 'd2' },
		op('renameSheet', { name: 'Costs' }),
	];
	const needs = prerequisites(changes, [undefined, undefined, undefined, 2]);
	assert.deepEqual(
		needs.map((set) => [...set]),
		[[], [0], [], [], [3], [0, 3], [], [3]],
	);
	const all = changes.map(() => true);
	const off = choose(needs, all, 0, false);
	assert.deepEqual(off.chosen, [false, false, true, true, true, false, true, true]);
	assert.equal(
		choiceNote(off.also, false),
		'Edits 2 and 6 are also left out, because they depend on this edit.',
	);
	const on = choose(needs, off.chosen, 1, true);
	assert.deepEqual(on.chosen, [true, true, true, true, true, false, true, true]);
	assert.equal(
		choiceNote(on.also, true),
		'Edit 1 is also included, because this edit depends on it.',
	);
	assert.equal(orderMatters(changes, 'd1'), true);
	assert.equal(orderMatters(changes, 'd2'), false);
});
