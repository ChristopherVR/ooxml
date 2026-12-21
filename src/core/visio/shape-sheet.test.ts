import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { snapshotSheetCellEdit } from './edit-sheet-cell';
import { fixture, shape } from './test-fixtures';
import { readVisioShapeSheet, type VisioShapeSheet } from './shape-sheet';

const PAGE = 'visio/pages/page1.xml';
const c = (name: string, value: string | number, formula = '', unit = '') =>
	`<Cell N="${name}" V="${value}"${unit ? ` U="${unit}"` : ''}${formula ? ` F="${formula}"` : ''}/>`;
const row = (index: number, type: string, cells: string) =>
	`<Row T="${type}" IX="${index}">${cells}</Row>`;
const body = (extra = '') =>
	c('PinX', 2, '', 'IN') +
	c('PinY', 2) +
	c('Width', 2, '', 'IN') +
	c('Height', 1) +
	c('LocPinX', 1, 'Width*0.5') +
	c('LocPinY', 0.5, 'Height*0.5') +
	c('Angle', Math.PI / 4, '', 'DEG') +
	c('LineWeight', 1 / 72, '', 'PT') +
	c('LinePattern', 1) +
	extra +
	`<Section N="User"><Row N="Ratio">${c('Value', 0.25)}${c('Prompt', 'A &quot;ratio&quot;', '', 'STR')}</Row></Section>` +
	`<Section N="Geometry" IX="0">${c('NoFill', 0, '', 'BOOL')}${row(1, 'MoveTo', c('X', 0, 'Width*0') + c('Y', 0))}${row(2, 'LineTo', c('X', 2, 'Width*1') + c('Y', 1, 'Height*1'))}</Section>`;
const source = (extra = '', page = '') =>
	fixture({
		masters: [{ id: '2', shapes: shape('6', body(extra), 'Type="Shape"') }],
		pages: [
			{
				id: '0',
				contents: `<Shapes><Shape ID="1" Type="Shape" Master="2">${c('PinX', 5)}</Shape>${page}</Shapes>`,
			},
		],
	});
const set = (cell: string, formula: string, shapeId = '1'): VisioEdit => ({
	type: 'set-sheet-cell',
	pageId: '0',
	shapeId,
	cell,
	formula,
});
const page = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file(PAGE)!.async('string');
const refusal = async (edit: VisioEdit, extra = '', other = '') =>
	(
		await editVsdx(await source(extra, other), [edit]).then(
			() => undefined,
			(caught: { code?: string }) => caught,
		)
	)?.code;
const cellOf = (sheet: VisioShapeSheet, reference: string) =>
	sheet.sections
		.flatMap((section) => [...section.cells, ...section.rows.flatMap((item) => item.cells)])
		.find((cell) => cell.reference === reference);

describe('reading a ShapeSheet', () => {
	it('lists inherited and local cells by section, in their own units', async () => {
		const sheet = await readVisioShapeSheet(await source(), { pageId: '0', shapeId: '1' });
		expect(sheet.sections.map((section) => [section.title, section.number])).toEqual([
			['Shape Transform', undefined],
			['Line Format', undefined],
			['User-defined Cells', undefined],
			['Geometry', 1],
		]);
		expect(cellOf(sheet, 'PinX')).toMatchObject({ formula: '5 in', inherited: false });
		expect(cellOf(sheet, 'LocPinX')).toMatchObject({
			formula: 'Width*0.5',
			value: '1 in',
			inherited: true,
		});
		expect(cellOf(sheet, 'Angle')).toMatchObject({ formula: '45 deg' });
		expect(cellOf(sheet, 'LineWeight')).toMatchObject({ value: '1 pt' });
		expect(cellOf(sheet, 'LinePattern')).toMatchObject({ value: '1' });
		expect(cellOf(sheet, 'User.Ratio.Prompt')).toMatchObject({ value: '"A ""ratio"""' });
		expect(cellOf(sheet, 'Geometry1.NoFill')).toMatchObject({ value: 'FALSE' });
		expect(sheet.sections.at(-1)!.rows.map((item) => item.type)).toEqual(['MoveTo', 'LineTo']);
	});

	it('reads the page and document sheets, and refuses a missing shape', async () => {
		const bytes = await source();
		await expect(readVisioShapeSheet(bytes, { pageId: '0' })).resolves.toHaveProperty('sections');
		await expect(readVisioShapeSheet(bytes, { document: true })).resolves.toHaveProperty(
			'sections',
		);
		await expect(readVisioShapeSheet(bytes, { pageId: '0', shapeId: '99' })).rejects.toMatchObject({
			code: 'EDIT_TARGET_NOT_FOUND',
		});
	});
});

describe('editing a ShapeSheet cell', () => {
	it('stores a constant in its unit and recalculates what follows it', async () => {
		const saved = await editVsdx(await source(), [set('Width', '101.6 mm')]);
		expect(saved.changedParts).toEqual([PAGE]);
		const xml = await page(saved.bytes);
		expect(xml).toMatch(/<Cell N="Width" V="(?:4|3\.9{10,}\d*)" U="MM"\/>/);
		const sheet = await readVisioShapeSheet(saved.bytes, { pageId: '0', shapeId: '1' });
		expect(cellOf(sheet, 'Width')).toMatchObject({ value: '101.6 mm', inherited: false });
		expect(cellOf(sheet, 'LocPinX')).toMatchObject({ formula: 'Width*0.5', value: '2 in' });
		expect(cellOf(sheet, 'Geometry1.X2')).toMatchObject({ value: '4 in' });
	});

	it('stores a formula with its result', async () => {
		const saved = await editVsdx(await source(), [set('Geometry1.X2', '=Width*User.Ratio')]);
		const sheet = await readVisioShapeSheet(saved.bytes, { pageId: '0', shapeId: '1' });
		expect(cellOf(sheet, 'Geometry1.X2')).toMatchObject({
			formula: 'Width*User.Ratio',
			value: '0.5 in',
			inherited: false,
		});
		const next = await editVsdx(saved.bytes, [set('User.Ratio', '0.75')]);
		const after = await readVisioShapeSheet(next.bytes, { pageId: '0', shapeId: '1' });
		expect(cellOf(after, 'Geometry1.X2')).toMatchObject({ value: '1.5 in' });
	});

	it('refuses what it cannot store or prove, with the reason', async () => {
		expect(await refusal(set('Width', '3'))).toBe('INVALID_FORMULA');
		expect(await refusal(set('Width', '0 in'))).toBe('INVALID_FORMULA');
		expect(await refusal(set('Width', 'LocPinX*2'))).toBe('INVALID_FORMULA');
		expect(await refusal(set('Width', 'Width+1 in'))).toBe('INVALID_FORMULA');
		expect(await refusal(set('Width', '2 in +'))).toBe('INVALID_FORMULA');
		expect(await refusal(set('LinePattern', '2 in'))).toBe('INVALID_FORMULA');
		expect(await refusal(set('Width', 'Sheet.2!Width'))).toBe('UNSUPPORTED_FORMULA');
		expect(await refusal(set('Width', 'NoSuchCell*1 in'))).toBe('UNSUPPORTED_FORMULA');
		expect(await refusal(set('User.Ratio.Prompt', '1'))).toBe('UNSUPPORTED_SHEET_CELL');
		expect(await refusal(set('Nope', '1'))).toBe('EDIT_TARGET_NOT_FOUND');
		expect(await refusal(set('Rounding', '1 in'), c('Rounding', 0, 'GUARD(0)'))).toBe(
			'EDIT_PROTECTED_CELL',
		);
		expect(await refusal(set('PinX', '1 in'), c('ObjType', 2))).toBe('EDIT_UNSUPPORTED_DEPENDENCY');
	});

	it('refuses a cell another shape reads', async () => {
		const reader = shape(
			'3',
			c('PinX', 1) + c('PinY', 1) + c('Width', 2, 'Sheet.1!Width') + c('Height', 1),
		);
		expect(await refusal(set('Width', '3 in'), '', reader)).toBeDefined();
	});

	it('bounds the command', () => {
		const edit = set('Width', ' = 2 in ') as Parameters<typeof snapshotSheetCellEdit>[0];
		expect(snapshotSheetCellEdit(edit).formula).toBe('2 in');
		for (const bad of [{ formula: 'x'.repeat(5000) }, { formula: '=' }, { cell: 'a b' }])
			expect(() => snapshotSheetCellEdit({ ...edit, ...bad })).toThrow();
	});
});
