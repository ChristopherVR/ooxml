import { getCell } from '../xlsx/cells';
import { loadXlsx } from '../xlsx/read/load';
import { createXlsxFromSheets } from './outline';
import { reviewXlsxEdits } from './xlsx-edit-review';
import type { XlsxEdit } from './xlsx-edits';
import { applyXlsxProposal } from './xlsx-proposal';

/** Items with costs and a total, and a second sheet that reads the total. */
const budget = () =>
	createXlsxFromSheets([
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
	]);

test('cells that only move are not effects, and typed cells are found where they end up', async () => {
	const edits: XlsxEdit[] = [
		{ op: 'setCells', sheet: 0, cells: [{ address: 'B3', input: '60' }] },
		{ op: 'insertRows', sheet: 0, row: 1, count: 2 },
		{ op: 'setCells', sheet: 0, cells: [{ address: 'A1', input: 'Offsite' }] },
		{ op: 'insertColumns', sheet: 0, column: 'A', count: 1 },
	];
	const bytes = await budget();
	const { steps, effects, proposal, truncated } = await reviewXlsxEdits(bytes, edits);
	expect(truncated).toBe(false);
	expect(effects).toEqual([
		{ sheet: 'Budget', address: 'C6', before: 150, after: 160 },
		{ sheet: 'Summary', address: 'A1', before: 150, after: 160 },
	]);
	expect(steps[0]).toMatchObject({
		sheet: 'Budget',
		cells: [{ address: 'B3', value: 50 }],
		at: { sheet: 0, ranges: ['C5'] },
	});
	// Row 1 was the headings before the insertion; the edit runs after it, on an empty row.
	expect(steps[2]).toMatchObject({
		cells: [{ address: 'A1', value: null }],
		at: { ranges: ['B1'] },
	});
	expect(steps[1]!.at).toEqual({ sheet: 0, ranges: ['B1:XFD2'] });
	const saved = await loadXlsx((await applyXlsxProposal(bytes, proposal)).bytes);
	expect(getCell(saved.sheets[0]!, 0, 1)?.value).toBe('Offsite');
	expect(getCell(saved.sheets[0]!, 5, 2)).toMatchObject({ value: 160, formula: 'SUM(C4:C5)' });
});

test('a deletion lists what is lost and what it changes elsewhere', async () => {
	const { steps, effects } = await reviewXlsxEdits(
		await budget(),
		[{ op: 'deleteRows', sheet: 0, row: 3, count: 2 }],
		{ maxLost: 3 },
	);
	expect(steps[0]).toMatchObject({
		lostCount: 4,
		lost: [
			{ address: 'A3', value: 'Food' },
			{ address: 'B3', value: 50 },
			{ address: 'A4', text: 'Total' },
		],
		at: { sheet: 0, ranges: ['A3:XFD3'] },
	});
	expect(effects).toEqual([
		{ sheet: 'Summary', address: 'A1', before: 150, after: { error: '#REF!' } },
	]);
});

test('recalculated cells inside a formatted range are still effects; cleared ones are not', async () => {
	const { steps, effects } = await reviewXlsxEdits(await budget(), [
		{ op: 'clear', sheet: 0, range: 'A2:B2' },
		{ op: 'format', sheet: 0, range: 'A1:B4', style: { font: { bold: true } } },
	]);
	expect(steps.map((step) => step.lostCount)).toEqual([2, 0]);
	expect(effects.map((effect) => [effect.address, effect.after])).toEqual([
		['B4', 50],
		['A1', 50],
	]);
});

test('a merge lists only the values it discards', async () => {
	const { steps } = await reviewXlsxEdits(await budget(), [
		{ op: 'merge', sheet: 0, range: 'A1:B2', mode: 'across' },
	]);
	expect(steps[0]!.lost.map((cell) => cell.address)).toEqual(['B1', 'B2']);
});

test('sheets are followed through additions and names that swap', async () => {
	const { steps, effects } = await reviewXlsxEdits(await budget(), [
		{ op: 'renameSheet', sheet: 0, name: 'Costs' },
		{ op: 'addSheet', name: 'Budget', at: 0 },
		{ op: 'setCells', sheet: 0, cells: [{ address: 'A1', input: '=Costs!B4*2' }] },
		{ op: 'setCells', sheet: 1, cells: [{ address: 'B2', input: '200' }] },
		{ op: 'setName', name: 'Total', formula: '=Costs!$B$4' },
		{ op: 'setName', name: 'Total', formula: '=Costs!$B$3' },
	]);
	expect(steps.map((step) => step.sheet)).toEqual([
		'Budget',
		'Budget',
		'Budget',
		'Costs',
		undefined,
		undefined,
	]);
	expect(steps[0]!.at).toEqual({ sheet: 1, ranges: ['A1'] });
	expect(steps[5]!.previousFormula).toBe('Costs!$B$4');
	expect(effects.map((effect) => [effect.sheet, effect.address, effect.after])).toEqual([
		['Costs', 'B4', 250],
		['Summary', 'A1', 250],
	]);
});

test('a deletion that breaks a name says so', async () => {
	const { steps } = await reviewXlsxEdits(await budget(), [
		{ op: 'setName', name: 'Venue', formula: '=Budget!$B$2' },
		{ op: 'deleteRows', sheet: 0, row: 2, count: 1 },
	]);
	expect(steps[1]!.brokenNames).toEqual(['Venue']);
});

test('formulas the policy refuses and invalid edits are refused, naming the edit', async () => {
	const bytes = await budget();
	await expect(
		reviewXlsxEdits(bytes, [{ op: 'setName', name: 'X', formula: '=WEBSERVICE("x")' }]),
	).rejects.toThrow('Edit 1: The name');
	await expect(
		reviewXlsxEdits(bytes, [{ op: 'insertColumns', sheet: 0 } as unknown as XlsxEdit]),
	).rejects.toThrow('Edit 1: Invalid column');
});
