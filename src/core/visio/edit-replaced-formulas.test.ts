import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseXml } from '../xml/index';
import { editVsdx, type VisioEdit } from './edit';
import { replaceFirstArgument } from './edit-formula-text';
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
/** Visio keeps these formulas and writes the value into them, or into the cell they name. */
const takes = (item: Case) => /^(setatref|bound-(inside|outside|constant))$/.test(item.name);
/** A formula as either side spells it: `4.25 in` and `4.25IN` are one value. */
const plain = (formula: string | undefined) =>
	formula?.replace(/\s+(?=(?:in|deg)\b)/gi, '').toUpperCase();

describe('a plain edit of a cell that holds a formula', () => {
	const replaced = cases.filter(
		(item) => !takes(item) && item.name !== 'guard' && item.operation !== 'rotate',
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
			'move bound-nested',
			'resize own-cell',
			'resize other-sheet',
			'resize page-sheet',
			'resize lookup',
			'resize guard-factor',
			'resize guard-branch',
			'resize bound-nested',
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
	it('resize guard: refuses, as Visio keeps the formula', async () => {
		const item = cases.find((entry) => title(entry) === 'resize guard')!;
		expect(item.after.Width!.formula).toBe(item.before.Width!.formula);
		await refused(native(), [command(item)]);
	});
	it('move guard: slides along the other axis, as Visio does', async () => {
		const item = cases.find((entry) => title(entry) === 'move guard')!;
		const { bytes } = await editVsdx(native(), [command(item)]);
		for (const name of ['PinX', 'PinY'])
			expect((await read(bytes, item.shapeId, name)).value, name).toBeCloseTo(
				value(item.after, name),
				9,
			);
		expect((await read(bytes, item.shapeId, 'PinX')).formula).toBeTruthy();
		await refused(native(), [
			{
				type: 'move-shape',
				pageId: '0',
				shapeId: item.shapeId,
				x: 5,
				y: value(item.before, 'PinY'),
			},
		]);
	});
	it.each(named(cases.filter((item) => takes(item) && item.operation !== 'rotate')))(
		'%s: writes the value where Visio writes it',
		async (_, item) => {
			const { bytes, diagnostics } = await editVsdx(native(), [command(item)]);
			for (const name of ['PinX', 'PinY', 'Width', 'Height', 'LocPinX', 'LocPinY'])
				expect((await read(bytes, item.shapeId, name)).value, name).toBeCloseTo(
					value(item.after, name),
					9,
				);
			expect(plain((await read(bytes, item.shapeId, item.cell)).formula)).toBe(
				plain(item.after[item.cell]!.formula),
			);
			if (item.after['User.Target'])
				expect(await read(bytes, item.shapeId, 'User.Target')).toEqual({
					value: value(item.after, 'User.Target'),
					formula: undefined,
				});
			for (const name of ['User.Follow', 'User.Next'])
				expect((await read(bytes, item.readerId, name)).value, name).toBeCloseTo(
					value(item.readerAfter, name),
					9,
				);
			expect(diagnostics.filter((entry) => entry.code === 'FORMULA_STALE')).toEqual([]);
		},
	);
	it('rotate bound-outside: turns as far as the limits allow', async () => {
		const item = cases.find((entry) => title(entry) === 'rotate bound-outside')!;
		const { bytes } = await editVsdx(native(), [command(item)]);
		const saved = await read(bytes, item.shapeId, 'Angle');
		expect(saved.value).toBeCloseTo(value(item.after, 'Angle'), 9);
		expect(saved.formula).toBe(`BOUND(${Math.PI / 4}RAD,0,FALSE,0DEG,20DEG)`);
		expect((await read(bytes, item.readerId, 'User.Follow')).value).toBeCloseTo(
			value(item.readerAfter, 'User.Follow'),
			9,
		);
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
		['PinX', 'BOUND(3,0,FALSE,0,6)', move],
		['PinX', 'BOUND(3 IN,0,FALSE,0 IN,User.Missing)', move],
		['PinX', 'BOUND(3 IN,0,FALSE,SETATREF(User.X),6 IN)', move],
		['Width', 'BOUND(2,0,FALSE,0,3)', resize],
		['Height', 'BOUND(Width*0.5,0,FALSE,0,3)', resize],
		['Width', 'BOUND(2,0,FALSE,0,3)', { ...resize, anchor: { x: 0, y: 0 } }],
		['LocPinX', 'BOUND(Width*0.5,0,FALSE,0 IN,9 IN)', { ...resize, anchor: { x: 0, y: 0 } }],
		['LocPinY', 'BOUND(0.5,0,FALSE,0,9)', { ...resize, anchor: { x: 0, y: 0 } }],
	] as [string, string, VisioEdit][])(
		'refuses %s F="%s" when its limits cannot be applied',
		async (name, formula, edit) => {
			const bytes = await page(shape('1', sheet({ [name]: formula })));
			const before = bytes.slice();
			await expect(editVsdx(bytes, [edit])).rejects.toThrow();
			expect(bytes).toEqual(before);
		},
	);
	/** Limits that cannot be applied, around the value the cell was saved with. */
	const unreadable = (value: number) => `BOUND(${value},0,FALSE,0,6)`;
	const saved: Record<string, number> = { PinX: 3, PinY: 3, Width: 2, Height: 1 };
	it.each([
		['PinY', { ...move, y: 3 }, 'PinX', 5],
		['PinX', { ...move, x: 3 }, 'PinY', 4],
		['Height', { ...resize, height: 1 }, 'Width', 4],
		['Width', { ...resize, width: 2 }, 'Height', 2],
		['Height', { ...resize, height: 1, anchor: { x: 0, y: 0 } }, 'Width', 4],
	] as [string, VisioEdit, string, number][])(
		'never asks the limits of %s when the edit leaves it alone',
		async (name, edit, changed, expected) => {
			const formula = unreadable(saved[name]!);
			const { bytes } = await editVsdx(await page(shape('1', sheet({ [name]: formula }))), [edit]);
			expect((await read(bytes, '1', changed)).value).toBe(expected);
			expect((await read(bytes, '1', name)).formula).toBe(formula);
		},
	);
	// A corner puts the pin where the full size would, a side where the size it gets does
	// (recorded in `edit-limits-native.json`).
	it.each([
		['side', { ...resize, height: 1, anchor: { x: 0, y: 0.5 } }, 3.5],
		['corner', { ...resize, anchor: { x: 0, y: 0 } }, 4],
	])('places the pin of a %s resize whose size meets its limit', async (_, edit, pinX) => {
		const bytes = await page(
			shape('1', sheet({ Width: 'BOUND(2 IN,0,FALSE,0 IN,3 IN)', LocPinX: 'Width*0.5' })),
		);
		const saved = await editVsdx(bytes, [edit as VisioEdit]);
		expect(await read(saved.bytes, '1', 'Width')).toEqual({
			value: 3,
			formula: 'BOUND(4IN,0,FALSE,0 IN,3 IN)',
		});
		expect((await read(saved.bytes, '1', 'PinX')).value).toBe(pinX);
		expect((await read(saved.bytes, '1', 'LocPinX')).value).toBe(1.5);
	});
	it('lets limits hold the pin away from the anchor of a handle resize, as Visio does', async () => {
		const bytes = await page(shape('1', sheet({ PinX: 'BOUND(3 IN,0,FALSE,0 IN,3.5 IN)' })));
		const edit = { ...resize, width: 5, height: 1, anchor: { x: 0, y: 0 } } as VisioEdit;
		expect(await read((await editVsdx(bytes, [edit])).bytes, '1', 'PinX')).toEqual({
			value: 3.5,
			formula: 'BOUND(4.5IN,0,FALSE,0 IN,3.5 IN)',
		});
	});
	it('takes a size limit that grows with another changed cell only when it still holds', async () => {
		const bytes = await page(shape('1', sheet({ Width: 'BOUND(2 IN,0,FALSE,0 IN,Height*2)' })));
		// The limit was 2 inches when the edit began and is 4 inches after it.
		await refused(bytes, [resize], 'EDIT_UNSUPPORTED_DEPENDENCY');
	});

	// The example of Microsoft's SETATREF reference: a child that keeps its distance to a parent.
	const follows = 'SETATREF(User.Delta,SETATREFEVAL(SETATREFEXPR()-Sheet.2!PinX))+Sheet.2!PinX';
	it('redirects a value through the set expression of SETATREF', async () => {
		const bytes = await page(
			shape('1', sheet({ PinX: follows }, user('Delta', 0))),
			shape('2', sheet()),
		);
		const { bytes: saved } = await editVsdx(bytes, [move]);
		expect(await read(saved, '1', 'User.Delta')).toEqual({ value: 2, formula: undefined });
		expect(await read(saved, '1', 'PinX')).toEqual({
			value: 5,
			formula: follows.replace('SETATREFEXPR()', 'SETATREFEXPR(5IN)'),
		});
		// The child then follows the parent.
		const { bytes: later } = await editVsdx(saved, [{ ...move, shapeId: '2', x: 6 }]);
		expect((await read(later, '1', 'PinX')).value).toBe(8);
	});
	it.each([
		['PinX', 'SETATREF(User.To)', 'GUARD(3 IN)'],
		['PinY', 'SETATREF(User.To)', 'GUARD(3 IN)'],
		['PinX', 'GUARD(SETATREF(User.To))', undefined],
		['PinY', 'GUARD(SETATREF(User.To))', undefined],
	] as const)(
		'retains %s = %s and updates only the other readers',
		async (pin, formula, target) => {
			const other = pin === 'PinX' ? 'PinY' : 'PinX';
			const original = await page(
				shape('1', sheet({ [pin]: formula }, user('To', 3, target))),
				shape('2', sheet({}, user('Total', 6, 'Sheet.1!PinX+Sheet.1!PinY'))),
			);
			const { bytes } = await editVsdx(original, [move]);
			const value = pin === 'PinX' ? 4 : 5;
			expect(await read(bytes, '1', pin)).toEqual({ formula, value: 3 });
			expect(await read(bytes, '1', 'User.To')).toEqual({ formula: target, value: 3 });
			expect((await read(bytes, '1', other)).value).toBe(value);
			expect((await read(bytes, '2', 'User.Total')).value).toBe(value + 3);
		},
	);
	it.each([
		['SETATREF(User.To)', 'GUARD(4 IN)'],
		['GUARD(SETATREF(User.To))', undefined],
	] as const)(
		'refuses %s when the protected pin or its target has a stale cache',
		async (formula, target) => {
			const local = sheet({ PinX: formula }, user('To', target ? 3 : 4, target));
			await refused(await page(shape('1', local)), [move], 'EDIT_FORMULA_CACHE');
		},
	);
	it('refuses two guarded pins without changing an earlier shape in the same transaction', async () => {
		const local = sheet(
			{ PinX: 'SETATREF(User.To)', PinY: 'GUARD(SETATREF(User.Next))' },
			user('To', 3, 'GUARD(3 IN)') + user('Next', 3),
		);
		await refused(await page(shape('1', local), shape('2', sheet())), [
			{ ...move, shapeId: '2' },
			move,
		]);
	});
	it.each(['LockMoveX', 'LockMoveY'])(
		'does not ignore %s while moving past a guard',
		async (lock) => {
			const local = sheet({ PinX: 'SETATREF(User.To)' }, user('To', 3, 'GUARD(3 IN)'));
			await refused(await page(shape('1', cell(lock, 1) + local)), [move]);
		},
	);
	it('refuses a request to change only a guarded axis', async () => {
		const local = sheet({ PinX: 'GUARD(SETATREF(User.To))' }, user('To', 3));
		await refused(await page(shape('1', local)), [{ ...move, y: 3 }]);
	});
	it('replaces a second pin formula when one pin is guarded, unless it is inherited', async () => {
		const local = (PinY: string) =>
			page(shape('1', sheet({ PinX: 'SETATREF(User.To)', PinY }, user('To', 3, 'GUARD(3 IN)'))));
		const { bytes } = await editVsdx(await local('Width + 1 IN'), [move]);
		expect(await read(bytes, '1', 'PinX')).toEqual({ value: 3, formula: 'SETATREF(User.To)' });
		expect(await read(bytes, '1', 'PinY')).toEqual({ value: 4, formula: undefined });
		await refused(await local('Inh'), [move]);
	});
	it.each([
		['with an expression', 'GUARD(SETATREF(User.To,SETATREFEXPR()))', user('To', 3)],
		['that is a limit instead', 'GUARD(BOUND(3 IN,0,FALSE,0 IN,6 IN))', user('To', 3)],
		[
			'at the end of a chain',
			'SETATREF(User.To)',
			user('To', 3, 'SETATREF(User.Next)') + user('Next', 3, 'GUARD(3 IN)'),
		],
	])('slides past a guarded redirect %s', async (_, PinX, rows) => {
		const { bytes } = await editVsdx(await page(shape('1', sheet({ PinX }, rows))), [move]);
		expect(await read(bytes, '1', 'PinX')).toEqual({ value: 3, formula: PinX });
		expect((await read(bytes, '1', 'PinY')).value).toBe(4);
		expect((await read(bytes, '1', 'User.To')).value).toBe(3);
	});
	it.each([
		['a missing cell', 'SETATREF(User.Missing)', ''],
		['another shape', 'SETATREF(Sheet.2!PinX)', ''],
		['a missing guarded redirect', 'GUARD(SETATREF(User.Missing))', ''],
		['a guarded redirect to another shape', 'GUARD(SETATREF(Sheet.2!User.Missing))', ''],
		[
			'a guarded cell with an unresolved reference',
			'SETATREF(User.To)',
			user('To', 3, 'GUARD(Sheet.19!Width)'),
		],
		['a circle', 'SETATREF(User.To)', user('To', 3, 'SETATREF(User.To)')],
		['itself', 'SETATREF(PinX)', ''],
		[
			'a formula in a cell that has one',
			'SETATREF(User.To,SETATREFEXPR()-1 IN)+1 IN',
			user('To', 2, 'BOUND(2 IN,0,FALSE,0 IN,9 IN)'),
		],
		['no value', 'SETATREF(User.To,,1)', user('To', 3)],
		[
			'one cell twice, with two values',
			'SETATREF(User.To)*0.5+SETATREF(User.To,SETATREFEVAL(SETATREFEXPR()*2))*0.5',
			user('To', 3),
		],
	])('refuses to redirect a value to %s', async (_, formula, rows) => {
		await refused(
			await page(shape('1', sheet({ PinX: formula }, rows)), shape('2', sheet())),
			[move],
			// A guarded pin stays where it is, unless what it reads cannot be found.
			expect.stringMatching(/^EDIT_(PROTECTED_CELL|UNSUPPORTED_DEPENDENCY)$/),
		);
	});
	it('replaces an argument past quotes, nested calls and other calls', () => {
		expect(replaceFirstArgument('BOUND(MAX(1,2),0,BOUND(1,0))', 'BOUND', '5IN', true)).toBe(
			'BOUND(5IN,0,BOUND(1,0))',
		);
		expect(replaceFirstArgument('"F(1)"&F()+F( "a),b" ,2)+GF(1)', 'F', '9')).toBe(
			'"F(1)"&F(9)+F(9,2)+GF(1)',
		);
		expect(replaceFirstArgument('F(', 'F', '9')).toBe('F(9');
	});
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
		['GUARD(3)', [move, { ...move, shapeId: '2', y: 3 }]],
		['BOUND(3,0,FALSE,0,4)', [move, { ...move, shapeId: '2' }]],
		['GUARD(3)', [{ ...move, shapeId: '2', y: 3 }, move]],
	] as [string, VisioEdit[]][])(
		'moves nothing of a selection when %s holds one of its shapes',
		async (formula, edits) => {
			await refused(await selection(formula), edits);
		},
	);
});
