import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseXml } from '../xml/index';
import { editVsdx, type VisioEdit } from './edit';
import { attribute, children } from './sheet';
import { cell, fixture, rectangle, section, shape } from './test-fixtures';

/**
 * `replaced-formulas-native.vsdx` is drawn by Visio 16, and the JSON next to it holds what its
 * `Shape.SetCenter`, `Shape.Resize` (the east handle) and `Selection.Rotate` left in each edited
 * shape and in the shape that reads the edited cell
 * (`scripts/office/visio/record-visio-replaced-formulas.ps1`).
 */
interface Recorded {
	readonly [cell: string]: { readonly formula: string; readonly value: number };
}
interface Case {
	readonly operation: 'move' | 'resize' | 'rotate';
	readonly name: string;
	readonly cell: 'PinX' | 'Width' | 'Angle';
	readonly shapeId: string;
	readonly readerId: string;
	readonly x?: number;
	readonly y?: number;
	readonly grow?: number;
	readonly before: Recorded;
	readonly after: Recorded;
	readonly readerAfter: Recorded;
}
const url = (name: string) => new URL(`./__fixtures__/${name}`, import.meta.url);
const native = () => new Uint8Array(readFileSync(url('replaced-formulas-native.vsdx')));
const { cases } = JSON.parse(readFileSync(url('replaced-formulas-native.json'), 'utf8')) as {
	cases: Case[];
};
const value = (cells: Recorded, name: string) => cells[name]!.value;
function command(item: Case): VisioEdit {
	const target = { pageId: '0', shapeId: item.shapeId };
	if (item.operation === 'move') return { type: 'move-shape', ...target, x: item.x!, y: item.y! };
	if (item.operation === 'rotate') return { type: 'rotate-shape', ...target, angle: Math.PI / 4 };
	return {
		type: 'resize-shape',
		...target,
		width: value(item.before, 'Width') + item.grow!,
		height: value(item.before, 'Height'),
		anchor: { x: 0, y: 0.5 },
	};
}

async function read(bytes: Uint8Array, shapeId: string, name: string, page = 1) {
	const zip = await JSZip.loadAsync(bytes);
	const root = parseXml(
		await zip.file(`visio/pages/page${page}.xml`)!.async('string'),
	).documentElement;
	const found = Array.from(root.getElementsByTagName('*')).find(
		(node) => node.localName === 'Shape' && attribute(node, 'ID') === shapeId,
	)!;
	const [first, rowName] = name.split('.') as [string, string | undefined];
	const cells = rowName
		? children(
				children(
					children(found, 'Section').find((node) => attribute(node, 'N') === first),
					'Row',
				).find((node) => attribute(node, 'N') === rowName),
				'Cell',
			).filter((node) => attribute(node, 'N') === 'Value')
		: children(found, 'Cell').filter((node) => attribute(node, 'N') === first);
	return { value: Number(attribute(cells[0]!, 'V')), formula: attribute(cells[0]!, 'F') };
}
async function refused(bytes: Uint8Array, edits: VisioEdit[], code = 'EDIT_PROTECTED_CELL') {
	const before = bytes.slice();
	await expect(editVsdx(bytes, edits)).rejects.toMatchObject({ code });
	expect(bytes).toEqual(before);
}

const title = (item: Case) => `${item.operation} ${item.name}`;
const named = (items: Case[]) => items.map((item) => [title(item), item] as const);
/** Visio keeps these formulas: as they are, redirected, or with the value inside the limits. */
const kept = (item: Case) => /^(guard|setatref|bound-(inside|outside|constant))$/.test(item.name);

describe('a plain edit of a cell that holds a formula', () => {
	const bounded = cases.filter((item) => item.name.startsWith('bound-'));
	const replaced = cases.filter(
		(item) => !kept(item) && !bounded.includes(item) && item.operation !== 'rotate',
	);
	it('has a recorded case for each formula kind', () => {
		expect(replaced.map(title)).toEqual([
			'move own-cell',
			'move other-sheet',
			'move page-sheet',
			'move lookup',
			'move guard-factor',
			'move guard-branch',
			'move guard-term',
			'resize own-cell',
			'resize other-sheet',
			'resize page-sheet',
			'resize lookup',
			'resize guard-factor',
			'resize guard-branch',
		]);
		for (const item of replaced) expect(item.after[item.cell]!.formula).toMatch(/^[\d.]+ in$/);
	});
	it.each(named(replaced))('%s: saves what Visio saves', async (_, item) => {
		const { bytes } = await editVsdx(native(), [command(item)]);
		for (const name of ['PinX', 'PinY', 'Width', 'Height', 'LocPinX', 'LocPinY'])
			expect((await read(bytes, item.shapeId, name)).value, name).toBeCloseTo(
				value(item.after, name),
				9,
			);
		for (const name of ['User.Follow', 'User.Next']) {
			const saved = await read(bytes, item.readerId, name);
			expect(saved.value, name).toBeCloseTo(value(item.readerAfter, name), 9);
			expect(saved.formula, name).toBeTruthy();
		}
		if (value(item.before, item.cell) !== value(item.after, item.cell))
			expect((await read(bytes, item.shapeId, item.cell)).formula).toBeUndefined();
	});
	it.each(named(cases.filter((item) => kept(item) && !bounded.includes(item))))(
		'%s: refuses, as Visio keeps the formula',
		async (_, item) => {
			expect(item.after[item.cell]!.formula).toBe(item.before[item.cell]!.formula);
			await refused(native(), [command(item)]);
		},
	);
	it.each(named(bounded))('%s: refuses rather than drop the limits', async (_, item) => {
		if (kept(item)) expect(item.after[item.cell]!.formula).toMatch(/^BOUND\((?:4\.25|3|55) /);
		await refused(native(), [command(item)]);
	});

	const sheet = (cells: Record<string, string> = {}, rows = '') =>
		Object.entries({ PinX: 3, PinY: 3, Width: 2, Height: 1, LocPinX: 1, LocPinY: 0.5 })
			.map(([name, number]) => cell(name, number, cells[name]))
			.join('') +
		(cells['Angle'] ? cell('Angle', 0.5, cells['Angle']) : '') +
		(rows ? section('User', rows) : '') +
		rectangle;
	const user = (name: string, number: number, formula?: string) =>
		`<Row N="${name}">${cell('Value', number, formula).replace('<Cell', '<Cell U="IN"')}</Row>`;
	const page = (...contents: string[]) =>
		fixture({ pages: [{ id: '0', contents: `<Shapes>${contents.join('')}</Shapes>` }] });
	const move: VisioEdit = { type: 'move-shape', pageId: '0', shapeId: '1', x: 5, y: 4 };
	const resize: VisioEdit = {
		type: 'resize-shape',
		pageId: '0',
		shapeId: '1',
		width: 4,
		height: 2,
	};

	it.each([
		['PinX', 'BOUND(Width*1.5,0,FALSE,0,Width*4)', move],
		['PinX', 'BOUND(3,0,FALSE,0,6)', move],
		['PinY', 'ABS(BOUND(3,0,FALSE,0,6))', move],
		['Width', 'BOUND(2,0,FALSE,0,3)', resize],
		['Height', 'BOUND(Width*0.5,0,FALSE,0,3)', resize],
		['Width', 'BOUND(2,0,FALSE,0,3)', { ...resize, anchor: { x: 0, y: 0 } }],
		['LocPinX', 'BOUND(Width*0.5,0,FALSE,0 IN,9 IN)', { ...resize, anchor: { x: 0, y: 0 } }],
		['LocPinY', 'BOUND(0.5,0,FALSE,0,9)', { ...resize, anchor: { x: 0, y: 0 } }],
		[
			'Angle',
			'BOUND(0.5 rad,0,FALSE,0 rad,1 rad)',
			{ type: 'rotate-shape', pageId: '0', shapeId: '1', angle: 2 },
		],
	] as [string, string, VisioEdit][])(
		'keeps %s F="%s" under its limits',
		async (name, formula, edit) => {
			await refused(await page(shape('1', sheet({ [name]: formula }))), [edit]);
		},
	);
	it('refuses to move a stencil shape whose own pin has limits', async () => {
		const bytes = await fixture({
			pages: [
				{
					id: '0',
					contents: `<Shapes>${shape(
						'1',
						sheet({ PinX: 'BOUND(3,0,FALSE,0,6)' }),
						'Type="Shape" Master="4"',
					)}</Shapes>`,
				},
			],
			masters: [{ id: '4', shapes: shape('1', sheet(), 'Type="Shape"') }],
		});
		await refused(bytes, [move]);
	});
	it('resizes over a formula and recalculates what reads the size', async () => {
		const bytes = await page(
			shape(
				'1',
				sheet(
					{ Width: 'User.Size*2', LocPinX: 'Width*0.5', LocPinY: 'Height*0.5' },
					user('Size', 1),
				),
			),
		);
		const saved = await editVsdx(bytes, [resize]);
		expect(await read(saved.bytes, '1', 'Width')).toEqual({ value: 4, formula: undefined });
		expect(await read(saved.bytes, '1', 'LocPinX')).toEqual({ value: 2, formula: 'Width*0.5' });
		expect((await read(saved.bytes, '1', 'User.Size')).value).toBe(1);
	});

	it.each([
		['move', move, 'PinX', 5],
		['resize', resize, 'Width', 4],
		['handle resize', { ...resize, anchor: { x: 0, y: 0 } }, 'Width', 4],
	] as [string, VisioEdit, string, number][])(
		'a %s recalculates readers on another page',
		async (_, edit, name, expected) => {
			const reader = (sheetName: string) => `Pages[${sheetName}]!Sheet.1!${name}*2`;
			const bytes = await fixture({
				pages: [
					{
						id: '0',
						contents: `<Shapes>${shape('1', sheet({ [name]: 'Sheet.2!User.Source*1' }))}${shape('2', sheet({}, user('Source', name === 'PinX' ? 3 : 2)))}</Shapes>`,
					},
					{
						id: '1',
						contents: `<Shapes>${shape('1', sheet({}, user('Follow', name === 'PinX' ? 6 : 4, reader('Page 1')) + user('Next', name === 'PinX' ? 7 : 5, 'User.Follow+1 IN')))}</Shapes>`,
					},
				],
			});
			const result = await editVsdx(bytes, [edit]);
			expect((await read(result.bytes, '1', 'User.Follow', 2)).value).toBe(expected * 2);
			expect((await read(result.bytes, '1', 'User.Next', 2)).value).toBe(expected * 2 + 1);
		},
	);
	it('refuses a handle resize when a pin that stays may follow the new size', async () => {
		const bytes = await page(shape('1', sheet({ PinY: 'IF(CONTAINERCOUNT()&gt;9,Width,3 IN)' })));
		await refused(
			bytes,
			[{ ...resize, height: 1, anchor: { x: 0, y: 0.5 } } as VisioEdit],
			'EDIT_UNSUPPORTED_DEPENDENCY',
		);
	});
	it('breaks a cycle that runs through the replaced formula', async () => {
		const bytes = await page(
			shape('1', sheet({ PinX: 'Sheet.2!PinX' })),
			shape('2', sheet({ PinX: 'Sheet.1!PinX' })),
		);
		const saved = await editVsdx(bytes, [move]);
		expect(await read(saved.bytes, '1', 'PinX')).toEqual({ value: 5, formula: undefined });
		expect(await read(saved.bytes, '2', 'PinX')).toEqual({ value: 5, formula: 'Sheet.1!PinX' });
	});
	it('refuses when the cells that read the replaced one form a cycle', async () => {
		const bytes = await page(
			shape('1', sheet({ PinX: 'User.Home*1' }, user('Home', 3))),
			shape('2', sheet({}, user('A', 3, 'User.B+Sheet.1!PinX') + user('B', 0, 'User.A-3 IN'))),
		);
		await refused(bytes, [move], 'EDIT_FORMULA_CYCLE');
	});

	const selection = (second: string) =>
		page(
			shape('1', sheet({ PinX: 'Sheet.3!User.Base*1' })),
			shape('2', sheet({ PinX: second })),
			shape('3', sheet({}, user('Base', 3) + user('Sum', 6, 'Sheet.1!PinX+Sheet.2!PinX'))),
		);
	it('moves a selection together and recalculates what reads both shapes', async () => {
		const saved = await editVsdx(await selection('Sheet.3!User.Base'), [
			move,
			{ ...move, shapeId: '2', x: 6 },
		]);
		expect(await read(saved.bytes, '1', 'PinX')).toEqual({ value: 5, formula: undefined });
		expect(await read(saved.bytes, '2', 'PinX')).toEqual({ value: 6, formula: undefined });
		expect((await read(saved.bytes, '3', 'User.Sum')).value).toBe(11);
	});
	it.each([
		['GUARD(3)', [move, { ...move, shapeId: '2' }]],
		['BOUND(3,0,FALSE,0,4)', [move, { ...move, shapeId: '2' }]],
		['GUARD(3)', [{ ...move, shapeId: '2' }, move]],
	] as [string, VisioEdit[]][])(
		'moves nothing of a selection when %s holds one of its shapes',
		async (formula, edits) => {
			await refused(await selection(formula), edits);
		},
	);
});
