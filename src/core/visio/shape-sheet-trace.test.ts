import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { listVisioStoredSheets, readVisioShapeSheet, traceVisioShapeSheet } from './index';
import type { VisioShapeSheet } from './shape-sheet';

const file = readFileSync(new URL('./__fixtures__/sheet-values-original.vsdx', import.meta.url));
const sheetOf = (cells: Record<string, string>): VisioShapeSheet => ({
	sections: [
		{
			title: 'User-defined Cells',
			rows: [],
			cells: Object.entries(cells).map(([reference, formula]) => ({
				name: reference,
				reference,
				formula,
				value: '0',
				inherited: false,
			})),
		},
	],
});

it('follows formulas in both directions, however they write a cell', async () => {
	const sheet = sheetOf({
		Width: '2 in',
		'User.Rate': 'Width*2+ThePage!PageWidth+Sheet.5!Height+TRUE',
		'User.Out': 'User.Rate.Value+1',
		'Controls.Row_1': 'Width*0.5',
		'Scratch.A1': 'Controls.X1*2',
		'User.Text': '"User.Rate"',
	});
	expect(await traceVisioShapeSheet(sheet, 'User.Rate')).toEqual({
		precedents: [
			{ reference: 'Width', inside: true },
			{ reference: 'ThePage!PageWidth', inside: false },
			{ reference: 'Sheet.5!Height', inside: false },
		],
		dependents: ['User.Out'],
		partial: false,
	});
	expect((await traceVisioShapeSheet(sheet, 'Width')).dependents).toEqual([
		'User.Rate',
		'Controls.Row_1',
	]);
	expect((await traceVisioShapeSheet(sheet, 'Controls.Row_1')).dependents).toEqual(['Scratch.A1']);
});

it('says when a formula may read more, and stays bounded', async () => {
	const sheet = sheetOf({ 'User.A': 'INDIRECT("User."&User.B)', 'User.B': '1' });
	expect((await traceVisioShapeSheet(sheet, 'User.A')).partial).toBe(true);
	const long = sheetOf(
		Object.fromEntries(
			Array.from({ length: 3000 }, (_, i) => [
				`User.R${i}`,
				`${'(1+'.repeat(1300)}Width${')'.repeat(1300)}`,
			]),
		),
	);
	const start = performance.now();
	expect((await traceVisioShapeSheet(long, 'Width')).partial).toBe(true);
	expect(performance.now() - start).toBeLessThan(5000);
});

it('lists and reads the sheets of styles and masters', async () => {
	const { styles, masters, more } = await listVisioStoredSheets(file);
	expect(more).toBe(false);
	expect(styles.map((style) => style.name)).toContain('Normal');
	expect(masters.map((master) => [master.name, master.shapes.length])).toEqual([['Card', 1]]);
	const [master] = masters;
	const shape = await readVisioShapeSheet(file, {
		masterId: master!.id,
		shapeId: master!.shapes[0]!.id,
	});
	expect(JSON.stringify(shape.sections)).toContain('"reference":"User.Note"');
	expect(shape.sections.some((section) => section.title === 'Shape Transform')).toBe(true);
	const page = await readVisioShapeSheet(file, { masterId: master!.id });
	expect(JSON.stringify(page.sections)).toContain('"reference":"PageWidth"');
	const style = await readVisioShapeSheet(file, { styleId: styles[0]!.id });
	expect(style.sections.length).toBeGreaterThan(0);
	await expect(readVisioShapeSheet(file, { styleId: '999' })).rejects.toThrow(/no such/);
});
