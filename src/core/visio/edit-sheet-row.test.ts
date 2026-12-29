import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { readVisioShapeSheet } from './shape-sheet';
import { cell, fixture, rectangle, shape } from './test-fixtures';

const f = (name: string, value: string | number, formula: string, unit = '') =>
	`<Cell N="${name}" V="${value}"${unit && ` U="${unit}"`} F="${formula}"/>`;
const section = (name: string, rows: string) => `<Section N="${name}">${rows}</Section>`;
const row = (name: string, cells: string) => `<Row N="${name}">${cells}</Row>`;
const box = `${cell('PinX', 2)}${cell('PinY', 2)}${cell('Width', 1)}${cell('Height', 1)}${f('LocPinX', 0.5, 'Width*0.5')}${f('LocPinY', 0.5, 'Height*0.5')}${rectangle}`;
const source = (extra = '', pageCells = '') =>
	fixture({
		pages: [{ id: '0', pageCells, contents: `<Shapes>${shape('1', box + extra)}</Shapes>` }],
	});
const at = { pageId: '0', shapeId: '1' };
const page = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('visio/pages/page1.xml')!.async('string');
const edit = async (bytes: Uint8Array, ...edits: VisioEdit[]) =>
	(await editVsdx(bytes, edits)).bytes;
const refusal = (bytes: Uint8Array, ...edits: VisioEdit[]) =>
	editVsdx(bytes, edits).then(
		() => 'accepted',
		(error: Error) => error.message,
	);
const set = (name: string, formula: string): VisioEdit => ({
	type: 'set-sheet-cell',
	...at,
	cell: name,
	formula,
});
const resize = (width: number): VisioEdit => ({ type: 'resize-shape', ...at, width, height: 1 });

describe('rows of a ShapeSheet', () => {
	it('adds a row that the next edits of the same step can use', async () => {
		const bytes = await edit(
			await source(),
			{ type: 'insert-sheet-row', ...at, section: 'User', name: 'Cost' },
			set('User.Cost', '4.5'),
		);
		expect(await page(bytes)).toContain(
			'<Section N="User"><Row N="Cost"><Cell N="Value" V="4.5"/><Cell N="Prompt" V=""/></Row></Section>',
		);
	});

	it('numbers rows without a name after the others and refuses a name twice', async () => {
		const bytes = await source(section('User', row('Row_2', cell('Value', 1))));
		const added: VisioEdit = { type: 'insert-sheet-row', ...at, section: 'User' };
		expect(await page(await edit(bytes, added))).toContain('<Row N="Row_3">');
		expect(await refusal(bytes, { ...added, name: 'row_2' } as VisioEdit)).toMatch(/Name the row/);
		expect(
			await refusal(await source(section('User', row('Cost', cell('Value', 1)))), {
				...added,
				name: 'COST',
			} as VisioEdit),
		).toMatch(/already has/);
	});

	it('removes a row, and its section with the last one', async () => {
		const bytes = await source(section('User', row('Cost', cell('Value', 1))));
		const gone = await edit(bytes, {
			type: 'delete-sheet-row',
			...at,
			cell: 'User.Cost.Prompt',
		}).catch(() => edit(bytes, { type: 'delete-sheet-row', ...at, cell: 'User.Cost' }));
		expect(await page(gone)).not.toContain('Section N="User"');
	});

	it.each([
		['of the shape', section('Scratch', `<Row IX="0">${f('A', 1, 'User.Cost*1')}</Row>`)],
		['by its long name', section('Scratch', `<Row IX="0">${f('A', 1, 'User.Cost.Value*1')}</Row>`)],
		['in an action', f('EventDblClick', 0, 'SETF(GetRef(User.Cost),2)')],
	])('keeps a row that a formula %s reads', async (_, reader) => {
		const bytes = await source(section('User', row('Cost', cell('Value', 1))) + reader);
		expect(await refusal(bytes, { type: 'delete-sheet-row', ...at, cell: 'User.Cost' })).toMatch(
			/reads this row/,
		);
	});

	it('leaves handles and connection points of pages and documents alone', async () => {
		const bytes = await source();
		for (const section of ['Controls', 'Connections'] as const)
			expect(await refusal(bytes, { type: 'insert-sheet-row', pageId: '0', section })).toMatch(
				/Only a shape/,
			);
		expect(
			await refusal(bytes, {
				type: 'insert-sheet-row',
				shapeId: '1',
				section: 'User',
			} as unknown as VisioEdit),
		).toMatch(/target/);
	});
});

describe('named handles', () => {
	it('works on shapes with several named handles', async () => {
		const handle = (name: string) => row(name, cell('X', 0.5) + cell('Y', 0.5));
		const bytes = await source(section('Control', handle('One') + handle('Two')));
		expect(await page(await edit(bytes, set('Controls.Two', 'Width*0.25')))).toContain(
			'<Cell N="X" V="0.25" F="Width*0.25"/>',
		);
	});
});

describe('formulas that give text or a colour', () => {
	const typed = [
		{ type: 'insert-sheet-row', ...at, section: 'User', name: 'Size' } as const,
		set('User.Size', 'IF(Width>2 in,"big","small")'),
	];

	it('refuses a loop, an open end and what it cannot work out', async () => {
		const bytes = await edit(await source(), ...typed);
		expect(await refusal(bytes, set('User.Size', 'User.Size&"x"'))).not.toBe('accepted');
		expect(await refusal(bytes, set('User.Size', '"a"&NOPE(1)'))).not.toBe('accepted');
		// A length joined to text needs the unit names of Visio's language.
		expect(await refusal(bytes, set('User.Size', '"w "&Width'))).not.toBe('accepted');
		expect(await refusal(bytes, resize(3))).toBe('accepted');
	});

	it('bounds text that grows and long chains', async () => {
		const start = performance.now();
		const count = 60;
		const rows = Array.from({ length: count }, (_, i) =>
			row(
				`T${i}`,
				f(
					'Value',
					'a',
					i ? `User.T${i - 1}&amp;User.T${i - 1}` : 'IF(Width&gt;2 in,&quot;b&quot;,&quot;a&quot;)',
					'STR',
				),
			),
		).join('');
		const { bytes, diagnostics } = await editVsdx(await source(section('User', rows)), [resize(3)]);
		expect(await page(bytes)).toContain('V="bbbb"');
		expect(JSON.stringify(diagnostics)).toContain('FORMULA_STALE');
		expect(performance.now() - start).toBeLessThan(4000);
	});

	it('bounds a text that replaces every letter of another', async () => {
		const text = 'a'.repeat(8000);
		const rows =
			row('S', f('Value', 'a', 'IF(Width&gt;2 in,REPT(&quot;a&quot;,8000),&quot;a&quot;)', 'STR')) +
			row('R', f('Value', 'a', 'SUBSTITUTE(User.S,&quot;a&quot;,User.S)', 'STR'));
		const { bytes, diagnostics } = await editVsdx(await source(section('User', rows)), [resize(3)]);
		const xml = await page(bytes);
		expect(xml).toContain(`V="${text}"`);
		expect(xml.length).toBeLessThan(20_000);
		expect(JSON.stringify(diagnostics)).toContain('FORMULA_STALE');
	});
});

it('shows the events of a shape that nobody has set, and stores one', async () => {
	const bytes = await edit(
		await source(section('User', row('Mode', cell('Value', 1)))),
		set('EventMultiDrop', 'SETF(GetRef(User.Mode),2)'),
	);
	const { sections } = await readVisioShapeSheet(bytes, at);
	expect(
		sections
			.find(({ title }) => title === 'Events')!
			.cells.map((item) => [item.name, item.formula]),
	).toEqual([
		['EventDblClick', ''],
		['EventDrop', ''],
		['EventMultiDrop', 'SETF(GetRef(User.Mode),2)'],
	]);
	expect(await refusal(bytes, set('EventXFMod', 'SETF(GetRef(User.Mode),2)'))).not.toBe('accepted');
});
