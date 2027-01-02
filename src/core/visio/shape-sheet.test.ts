import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { picture } from './collab/test-support/random-edits';
import { createVsdx } from './create-document';
import { snapshotSheetCellEdit } from './edit-sheet-cell';
import { parseVsdx } from './parser';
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
			['Events', undefined],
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

describe('reading a member of a group', () => {
	const box = (id: string, attributes: string, x: number, inner = '') =>
		`<Shape ID="${id}" ${attributes}>${c('PinX', x)}${inner}</Shape>`;
	const members = (inner: string) => `<Shapes>${inner}</Shapes>`;
	const grouped = () =>
		fixture({
			masters: [
				{
					id: '2',
					shapes: shape(
						'6',
						body() +
							members(shape('7', body(), 'Type="Shape"') + shape('8', body(c('Rounding', 0.1)))),
						'Type="Group"',
					),
				},
			],
			pages: [
				{
					id: '0',
					contents: members(
						box('9', 'Type="Shape"', 1) +
							box(
								'10',
								'Type="Group"',
								2,
								members(
									box('11', 'Type="Shape"', 3) +
										box(
											'12',
											'Type="Group" Master="2"',
											4,
											members(box('13', 'MasterShape="8"', 6)),
										),
								),
							),
					),
				},
			],
		});

	it('inherits from the master of the group it is in', async () => {
		const bytes = await grouped();
		const read = (shapeId: string) => readVisioShapeSheet(bytes, { pageId: '0', shapeId });
		const local = await read('13');
		expect(cellOf(local, 'PinX')).toMatchObject({ value: '6 in', inherited: false });
		expect(cellOf(local, 'Rounding')).toMatchObject({ value: '0.1 in', inherited: true });
		expect(cellOf(await read('11'), 'PinX')).toMatchObject({ value: '3 in', inherited: false });
		expect(cellOf(await read('12'), 'Width')).toMatchObject({ value: '2 in', inherited: true });
		// A member the instance does not override is named after it and is wholly inherited.
		const inherited = await read('12:master:7');
		expect(cellOf(inherited, 'PinX')).toMatchObject({ value: '2 in', inherited: true });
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
		expect(await refusal(set('User.Ratio.Prompt', '1'))).toBe('INVALID_FORMULA');
		expect(await refusal(set('Nope', '1'))).toBe('EDIT_TARGET_NOT_FOUND');
		expect(await refusal(set('Rounding', '1 in'), c('Rounding', 0, 'GUARD(0)'))).toBe(
			'EDIT_PROTECTED_CELL',
		);
		expect(await refusal(set('PinX', '1 in'), c('ObjType', 2))).toBe('EDIT_UNSUPPORTED_DEPENDENCY');
	});

	const data =
		`<Section N="Property"><Row N="Owner">${c('Value', 'Ann', '', 'STR')}${c('Label', 'Owner')}${c('Type', 0)}</Row>` +
		`<Row N="Cost">${c('Value', 5)}${c('Label', 'Cost')}${c('Type', 2)}${c('Invisible', 0)}</Row>` +
		`<Row N="Done">${c('Value', 0, '', 'BOOL')}${c('Label', 'Done')}${c('Type', 3)}</Row>` +
		`<Row N="Size">${c('Value', 'M', '', 'STR')}${c('Format', 'S;M;Extra large')}${c('Type', 1)}</Row></Section>`;
	const action = `<Section N="Actions"><Row IX="0">${c('Menu', 'Reset')}${c('Action', 0, 'SETF(GetRef(Width),2)')}</Row></Section>`;
	const colors = c('FillForegnd', '#112233') + c('LineColor', 0);
	const rest = c('EventDblClick', 0, 'OPENTEXTWIN()') + colors + data + action;

	it('stores text, colours, Shape Data, events and actions as Visio saves them', async () => {
		const typed: [cell: string, formula: string, saved: string][] = [
			['User.Ratio.Prompt', '"a ""new"" one"', '<Cell N="Prompt" V="a &quot;new&quot; one"/>'],
			['User.Ratio', '"wide"', '<Cell N="Value" V="wide" U="STR"/>'],
			['Prop.Owner', '"12"', '<Cell N="Value" V="12" U="STR"/>'],
			['Prop.Owner.Label', '"Lead"', '<Cell N="Label" V="Lead"/>'],
			['Prop.Cost', '7.50', '<Cell N="Value" V="7.5"/>'],
			['Prop.Cost.Invisible', '1', '<Cell N="Invisible" V="1"/>'],
			['Prop.Size', '"Extra large"', '<Cell N="Value" V="Extra large" U="STR"/>'],
			['Prop.Done', 'TRUE', '<Cell N="Value" V="1" U="BOOL"/>'],
			['FillForegnd', 'RGB(255, 0, 16)', '<Cell N="FillForegnd" V="#ff0010" F="RGB(255, 0, 16)"/>'],
			['LineColor', '3', '<Cell N="LineColor" V="3"/>'],
			['EventDblClick', 'DEFAULTEVENT()', '<Cell N="EventDblClick" V="0" F="DEFAULTEVENT()"/>'],
			['Actions.0.Menu', '"Back"', '<Cell N="Menu" V="Back"/>'],
			['Actions.0.Action', 'SETF(GetRef(Height),1)', 'V="0" F="SETF(GetRef(Height),1)"/>'],
		];
		for (const [name, formula, saved] of typed) {
			const result = await editVsdx(await source(rest), [set(name, formula)]);
			expect(await page(result.bytes), name).toContain(saved);
			const sheet = await readVisioShapeSheet(result.bytes, { pageId: '0', shapeId: '1' });
			expect(sheet.sections.length, name).toBeGreaterThan(0);
		}
	});

	it('refuses text, colours and commands it cannot keep right', async () => {
		const field = `<Section N="Field"><Row IX="0">${c('Value', 'Ann', 'Prop.Owner', 'STR')}</Row></Section>`;
		const code = (name: string, formula: string, extra = '') =>
			refusal(set(name, formula), rest + extra);
		expect(await code('Prop.Owner', 'Lead')).toBe('INVALID_FORMULA');
		expect(await code('Prop.Cost', '"seven"')).toBe('INVALID_FORMULA');
		expect(await code('Prop.Size', '"Tiny"')).toBe('INVALID_FORMULA');
		expect(await code('Prop.Cost', '7 in')).toBe('INVALID_FORMULA');
		expect(await code('Prop.Owner', '"Bo"', field)).toBe('EDIT_UNSUPPORTED_DEPENDENCY');
		expect(await code('Prop.Owner.Type', '2')).toBe('UNSUPPORTED_SHEET_CELL');
		expect(await code('FillForegnd', 'RGB(1 in,0,0)')).toBe('UNSUPPORTED_FORMULA');
		expect(await code('FillForegnd', 'THEMEVAL()')).toBe('UNSUPPORTED_FORMULA');
		expect(await code('EventDblClick', 'RUNMACRO("Go")')).toBe('UNSUPPORTED_SHEET_CELL');
		expect(await code('Actions.0.Action', 'SETF(GetRef(Nope),1)')).toBe('INVALID_FORMULA');
		const reader = shape(
			'3',
			c('PinX', 1) +
				`<Section N="User"><Row N="A">${c('Value', 0, 'Sheet.1!Prop.Owner')}</Row></Section>`,
		);
		expect(await refusal(set('Prop.Owner', '"Bo"'), rest, reader)).toBe(
			'EDIT_UNSUPPORTED_DEPENDENCY',
		);
	});

	it('works out the shapes that read a cell, or refuses', async () => {
		const reader = (formula: string) =>
			shape('3', c('PinX', 1) + c('PinY', 1) + c('Width', 2, formula) + c('Height', 1));
		const { bytes } = await editVsdx(await source('', reader('Sheet.1!Width')), [
			set('Width', '3 in'),
		]);
		expect(
			cellOf((await readVisioShapeSheet(bytes, { pageId: '0', shapeId: '3' }))!, 'Width'),
		).toMatchObject({ formula: 'Sheet.1!Width', value: '3 in' });
		expect(await refusal(set('Width', '3 in'), '', reader('NOSUCH(Sheet.1!Width)'))).toBeDefined();
	});

	it('changes a group and a picture drawn on the page', async () => {
		let bytes = await createVsdx();
		const at = { pageId: '0', y: 2, width: 1, height: 1 } as const;
		for (const edit of [
			{ ...at, type: 'create-rectangle', shapeId: '1', x: 2 },
			{ ...at, type: 'create-rectangle', shapeId: '2', x: 4 },
			{ ...at, type: 'insert-picture', shapeId: '3', x: 7, image: picture('a') },
			{ type: 'group-shapes', pageId: '0', shapeId: '4', memberIds: ['1', '2'] },
		] satisfies VisioEdit[])
			bytes = (await editVsdx(bytes, [edit])).bytes;
		bytes = (
			await editVsdx(bytes, [
				set('PinX', '5 in', '4'),
				set('Angle', '30 deg', '4'),
				set('Width', '2 in', '3'),
				set('PinY', 'Height*4', '3'),
			])
		).bytes;
		const [picked, group] = (await parseVsdx(bytes)).pages[0]!.shapes.sort(
			(a, b) => Number(a.id) - Number(b.id),
		);
		expect(group!.rotation).toMatchObject({ pinX: 5, pinY: 2 });
		expect(group!.rotation!.angle).toBeCloseTo(Math.PI / 6);
		expect(group!.children.map((item) => item.rotation!.pinX)).toEqual([0.5, 2.5]);
		expect(picked).toMatchObject({ width: 2, rotation: { pinX: 7, pinY: 4 } });
		expect(picked!.image).toBeDefined();
		// The shapes in it would not follow: the reason says what to do instead.
		await expect(editVsdx(bytes, [set('Width', '9 in', '4')])).rejects.toThrow(
			/resize the group on the drawing/,
		);
	});

	it('bounds the command', () => {
		const edit = set('Width', ' = 2 in ') as Parameters<typeof snapshotSheetCellEdit>[0];
		expect(snapshotSheetCellEdit(edit).formula).toBe('2 in');
		for (const bad of [{ formula: 'x'.repeat(5000) }, { formula: '=' }, { cell: 'a b' }])
			expect(() => snapshotSheetCellEdit({ ...edit, ...bad })).toThrow();
	});
});
