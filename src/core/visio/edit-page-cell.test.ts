import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { readVisioShapeSheet } from './shape-sheet';
import { cell, fixture, rectangle, shape } from './test-fixtures';

const f = (name: string, value: string | number, formula: string) =>
	`<Cell N="${name}" V="${value}" F="${formula}"/>`;
const user = (name: string, value: string) =>
	`<Row N="${name}">${value}${cell('Prompt', '')}</Row>`;
const pageCells =
	cell('PageScale', 1) +
	cell('DrawingScale', 1) +
	cell('XGridSpacing', 0) +
	cell('LineJumpStyle', 0) +
	f('ShdwOffsetX', 0.125, 'GUARD(0.125 in)') +
	`<Section N="User">${user('Rate', cell('Value', 2))}${user('Own', cell('Value', 1))}${user('Twice', f('Value', 2, 'User.Own*2'))}${user('msvThing', cell('Value', 1))}</Section>` +
	`<Section N="Property"><Row N="Owner">${cell('Value', 'Ann')}${cell('Label', 'Owner')}${cell('Type', 0)}</Row></Section>` +
	`<Section N="Layer"><Row IX="0">${cell('Name', 'Base')}${cell('Visible', 1)}${cell('Lock', 0)}</Row></Section>`;
const box = `${cell('PinX', 2)}${cell('PinY', 2)}${cell('Width', 1)}${cell('Height', 1)}${f('LocPinX', 0.5, 'Width*0.5')}${f('LocPinY', 0.5, 'Height*0.5')}${rectangle}`;
const source = (reader = 'ThePage!User.Rate*2') =>
	fixture({
		pages: [
			{
				id: '0',
				pageCells,
				contents: `<Shapes>${shape('1', `${box}<Section N="User">${user('Total', f('Value', 4, reader))}</Section>`)}</Shapes>`,
			},
		],
	});
const set = (name: string, formula: string): VisioEdit => ({
	type: 'set-page-cell',
	pageId: '0',
	cell: name,
	formula,
});
const cells = async (bytes: Uint8Array, target: Parameters<typeof readVisioShapeSheet>[1]) => {
	const { sections } = await readVisioShapeSheet(bytes, target);
	return Object.fromEntries(
		sections
			.flatMap((section) => [...section.cells, ...section.rows.flatMap((row) => row.cells)])
			.map((item) => [item.reference, item.formula]),
	);
};
const refusal = async (edit: VisioEdit, reader?: string) =>
	editVsdx(await source(reader), [edit]).then(
		() => 'accepted',
		(error: Error) => error.message,
	);

it('stores values with their unit and text in the sheet of the page', async () => {
	const { bytes, changedParts } = await editVsdx(await source(), [
		set('XGridSpacing', '=12.7 mm'),
		set('LineJumpStyle', '2'),
		set('User.Rate.Prompt', '"How fast"'),
		set('Prop.Owner', '"Bob"'),
		set('Prop.Owner.Label', '"Lead"'),
	]);
	expect(changedParts).toEqual(['visio/pages/pages.xml']);
	expect(await cells(bytes, { pageId: '0' })).toMatchObject({
		XGridSpacing: '12.7 mm',
		LineJumpStyle: '2',
		'User.Rate.Prompt': '"How fast"',
		'Prop.Owner': '"Bob"',
		'Prop.Owner.Label': '"Lead"',
	});
	const xml = await (await JSZip.loadAsync(bytes)).file('visio/pages/pages.xml')!.async('string');
	expect(Number(/N="XGridSpacing" V="([^"]+)" U="MM"/.exec(xml)?.[1])).toBeCloseTo(0.5, 12);
});

it('recalculates the shapes that read the cell', async () => {
	const { bytes } = await editVsdx(await source(), [set('User.Rate', '5')]);
	const page = await (await JSZip.loadAsync(bytes)).file('visio/pages/page1.xml')!.async('string');
	expect(page).toContain('<Cell N="Value" V="10" F="ThePage!User.Rate*2"/>');
});

it('follows the named values of the page and what the shapes read of them', async () => {
	const { bytes } = await editVsdx(await source('ThePage!User.Twice+1'), [set('User.Own', '3')]);
	const zip = await JSZip.loadAsync(bytes);
	expect(await zip.file('visio/pages/pages.xml')!.async('string')).toContain(
		'<Cell N="Value" V="6" F="User.Own*2"/>',
	);
	expect(await zip.file('visio/pages/page1.xml')!.async('string')).toContain(
		'V="7" F="ThePage!User.Twice+1"',
	);
});

it('refuses a cell whose reader would keep its old result', async () => {
	expect(await refusal(set('User.Rate', '"fast"'))).toMatch(/A formula reads this cell/);
	// The index of the page knows the cell by its short name only.
	expect(await refusal(set('User.Rate', '5'), 'ThePage!User.Rate.Value*2')).toMatch(/reads this/);
});

it.each([
	['PageWidth', '9 in', /Page Setup/],
	['DrawingScale', '2 in', /Page Setup/],
	['Layer.0.Name', '"Top"', /Layer Properties/],
	['User.msvThing', '2', /tells Visio what the page is/],
	['ShdwOffsetX', '0.2 in', /GUARD/],
	['XGridSpacing', 'PageWidth/20', /Type a value/],
	['XGridSpacing', '45 deg', /Give the length a unit/],
	['Missing', '1', /no such ShapeSheet cell/],
])('refuses %s = %s with the reason', async (name, formula, reason) => {
	expect(await refusal(set(name, formula))).toMatch(reason);
});

it('stays out of a transaction that also changes shapes', async () => {
	const move: VisioEdit = { type: 'move-shape', pageId: '0', shapeId: '1', x: 3, y: 3 };
	await expect(editVsdx(await source(), [set('XGridSpacing', '1 in'), move])).rejects.toThrow(
		/separate transactions/,
	);
});
