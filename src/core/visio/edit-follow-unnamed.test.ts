import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { savedCells } from './followed-edit-test-fixtures';
import { attribute } from './sheet';
import { cell, fixture, rectangle, section, shape } from './test-fixtures';

/**
 * Formulas that follow more of a shape than the cells they name. The values are those of Visio 16
 * for a 2 by 1 in shape at (3, 7) that `Sheet.2`, 2 by 1 in at (7, 3), reads.
 */
const size = (width = '') =>
	cell('Width', 2, width) +
	cell('Height', 1) +
	cell('LocPinX', 1, 'Width*0.5') +
	cell('LocPinY', 0.5, 'Height*0.5') +
	cell('Angle', 0) +
	cell('FlipX', 0) +
	cell('FlipY', 0);
const inches = (name: string, value: number, formula = '') =>
	section(
		'User',
		`<Row N="${name}">${cell('Value', value, formula).replace('/>', ' U="IN"/>')}</Row>`,
	);
const plain = (id: string, x: number, y: number, extra = '') =>
	shape(id, cell('PinX', x) + cell('PinY', y) + size() + extra + rectangle);
const stencil = (id: string, x: number, y: number, extra = '') =>
	shape(id, cell('PinX', x) + cell('PinY', y) + extra, 'Type="Shape" Master="4"');
const drawing = (...shapes: string[]) =>
	fixture({
		pages: [{ id: '0', contents: `<Shapes>${shapes.join('')}</Shapes>` }],
		masters: [
			{
				id: '4',
				shapes: shape('5', cell('PinX', 1) + cell('PinY', 1) + size() + rectangle, 'Type="Shape"'),
			},
		],
	});
const own = { pageId: '0', shapeId: '1' };
const move: VisioEdit = { type: 'move-shape', ...own, x: 8, y: 7 };
const turn: VisioEdit = { type: 'rotate-shape', ...own, angle: Math.PI / 9 };
const flip: VisioEdit = { type: 'flip-shape', ...own, axis: 'horizontal' };
const wide: VisioEdit = {
	type: 'resize-shape',
	...own,
	width: 3,
	height: 1,
	anchor: { x: 0.5, y: 0.5 },
};
const typed: VisioEdit = { type: 'set-sheet-cell', ...own, cell: 'Width', formula: '3 in' };

const PAR = 'PNTY(PAR(PNT(Sheet.1!Width*0.5,0 in)))';
const LOCTOPAR = 'PNTX(LOCTOPAR(PNT(0 in,0 in),Sheet.1!Width,Width))';
const LOCTOLOC = 'PNTX(LOCTOLOC(PNT(0 in,0 in),Sheet.1!Width,Width))';
const LENGTH = 'PATHLENGTH(Sheet.1!Geometry1.Path)';
const ALONG = 'PNTX(POINTALONGPATH(Sheet.1!Geometry1.Path,0.2))';
/** The formula, its value before the edit, the edit, and the value Visio 16 saves after it. */
const stale: [string, number, VisioEdit, number][] = [
	[PAR, 6.5, turn, 6.5302],
	[LOCTOLOC, -4, move, 1],
	[LOCTOLOC, -4, turn, -3.7687],
	[LOCTOLOC, -4, flip, -2],
	[LENGTH, 6, wide, 8],
	[LENGTH, 6, typed, 8],
	[ALONG, 1.2, wide, 1.6],
];
const title = (item: (typeof stale)[number]) =>
	[`${item[2].type}: ${item[0]} becomes ${item[3]}`, ...item] as const;

async function edited(bytes: Uint8Array, edit: VisioEdit) {
	const { bytes: saved, diagnostics } = await editVsdx(bytes, [edit]);
	const found = (await savedCells(saved, '0')).get('2|User:0|A|Value');
	return {
		value: Number(attribute(found, 'V')),
		stale: diagnostics.some(({ code }) => code === 'FORMULA_STALE'),
	};
}

describe('a formula that follows more of a stencil shape than it names', () => {
	it.each(stale.map(title))('refuses %s', async (_, formula, value, edit) => {
		for (const follower of [plain, stencil]) {
			const bytes = await drawing(
				stencil('1', 3, 7),
				follower('2', 7, 3, inches('A', value, formula)),
			);
			await expect(editVsdx(bytes, [edit])).rejects.toMatchObject({
				code: 'EDIT_UNSUPPORTED_DEPENDENCY',
			});
		}
	});
	it('refuses one that follows a follower', async () => {
		const bytes = await drawing(
			stencil('1', 3, 7),
			stencil('3', 9, 6, size('Sheet.1!Width*1')),
			plain('2', 7, 3, inches('A', 6, 'PATHLENGTH(Sheet.3!Geometry1.Path)')),
		);
		await expect(editVsdx(bytes, [wide])).rejects.toMatchObject({
			code: 'EDIT_UNSUPPORTED_DEPENDENCY',
		});
	});
	it.each([
		[LENGTH, 6, turn],
		[ALONG, 1.2, turn],
		['DEPENDSON(Sheet.1!Width,Sheet.1!Angle)*1 in+2 in', 2, turn],
		['IF(FORMULAEXISTS(Sheet.1!Angle),2 in,1 in)', 2, wide],
		['IF(CELLISTHEMED(Sheet.1!FillForegnd),1 in,2 in)', 2, wide],
		['TEXTWIDTH(Sheet.1!TheText)', 1.3341, wide],
	] as const)('leaves %s alone when Visio does', async (formula, value, edit) => {
		const bytes = await drawing(
			stencil('1', 3, 7),
			stencil('2', 7, 3, inches('A', value, formula)),
		);
		expect((await edited(bytes, edit)).value).toBeCloseTo(value, 4);
	});
	it('works out EVALCELL of a cell, which is the value of the cell', async () => {
		const bytes = await drawing(
			stencil('1', 3, 7),
			stencil('2', 7, 3, inches('A', 2, 'EVALCELL(Sheet.1!Width)')),
		);
		expect((await edited(bytes, typed)).value).toBe(3);
	});
	it('refuses EVALCELL with arguments, whose formula is written elsewhere', async () => {
		const bytes = await drawing(
			stencil('1', 3, 7, inches('Arg', 2, 'Width*ARG(&quot;k&quot;)')),
			stencil('2', 7, 3, inches('A', 2, 'EVALCELL(Sheet.1!User.Arg,&quot;k&quot;,1)')),
		);
		await expect(editVsdx(bytes, [turn])).rejects.toMatchObject({
			code: 'EDIT_UNSUPPORTED_DEPENDENCY',
		});
	});
});

describe('a formula that follows more of a plain shape than it names', () => {
	it.each([PAR, LOCTOPAR, LOCTOLOC, 'ANGLETOLOC(0 deg,Sheet.1!Width,Width)*1 in/1 deg'])(
		'says that %s is stale on a plain shape',
		async (formula) => {
			for (const edit of [turn, flip]) {
				const bytes = await drawing(plain('1', 3, 7), plain('2', 7, 3, inches('A', 4, formula)));
				expect(await edited(bytes, edit)).toEqual({ value: 4, stale: true });
			}
		},
	);
	it.each([PAR, LOCTOPAR, LOCTOLOC])('refuses %s on a stencil shape', async (formula) => {
		const bytes = await drawing(plain('1', 3, 7), stencil('2', 7, 3, inches('A', 4, formula)));
		await expect(editVsdx(bytes, [turn])).rejects.toMatchObject({
			code: 'EDIT_UNSUPPORTED_DEPENDENCY',
		});
	});
	it('refuses a typed width that the length of its path follows', async () => {
		const bytes = await drawing(plain('1', 3, 7), plain('2', 7, 3, inches('A', 6, LENGTH)));
		await expect(editVsdx(bytes, [typed])).rejects.toMatchObject({
			code: 'EDIT_UNSUPPORTED_DEPENDENCY',
		});
	});
});

describe('a formula that looks up the shape it follows', () => {
	const related = (kind: number, id: string) =>
		cell('Relationships', 0, `SUM(DEPENDSON(${kind},Sheet.${id}!SheetRef()))`);
	const contained = (value: number, formula: string) =>
		drawing(
			plain('1', 3, 7, related(1, '2')),
			stencil('2', 7, 3, related(4, '1') + inches('A', value, formula)),
		);
	it('is refused when it takes the length of a path that changes', async () => {
		const bytes = await contained(6, 'PATHLENGTH(CONTAINERSHEETREF(1)!Geometry1.Path)');
		await expect(editVsdx(bytes, [typed])).rejects.toMatchObject({
			code: 'EDIT_UNSUPPORTED_DEPENDENCY',
		});
	});
	it('is worked out when it takes a cell through EVALCELL', async () => {
		const bytes = await contained(2, 'EVALCELL(CONTAINERSHEETREF(1)!Width)');
		expect((await edited(bytes, typed)).value).toBe(3);
	});
});

describe('what an edited stencil shape reads of another one', () => {
	it('is worked out with the value that one holds', async () => {
		const bytes = await drawing(
			plain('1', 2, 7),
			stencil('2', 5, 7, inches('A', 3, 'ABS(Sheet.1!PinX-PinX)')),
		);
		const wider: VisioEdit = { ...wide, shapeId: '2', anchor: { x: 0, y: 0.5 } } as VisioEdit;
		expect((await edited(bytes, wider)).value).toBe(3.5);
	});
});

describe('a circle of followers', () => {
	it('is refused after a few rounds, however long it is', async () => {
		const length = 120;
		const ring = Array.from({ length }, (_, index) =>
			stencil(
				String(index + 2),
				5,
				5,
				inches('A', 2, `Sheet.${index ? index + 1 : length + 1}!User.A+Sheet.1!Width`),
			),
		);
		const bytes = await drawing(stencil('1', 3, 7), ...ring);
		await expect(editVsdx(bytes, [typed])).rejects.toMatchObject({
			code: 'EDIT_UNSUPPORTED_DEPENDENCY',
			message: expect.stringContaining('in a circle'),
		});
	});
});
