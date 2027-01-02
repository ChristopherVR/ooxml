import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { cell, fixture, rectangle, section, shape } from './test-fixtures';

/** What an edit says of the cells of the edited shape that it cannot work out. */
const size =
	cell('Width', 2) +
	cell('Height', 1) +
	cell('LocPinX', 1, 'Width*0.5') +
	cell('LocPinY', 0.5, 'Height*0.5') +
	cell('Angle', 0) +
	cell('FlipX', 0) +
	cell('FlipY', 0);
const at = (x: number, y: number) => cell('PinX', x) + cell('PinY', y);
/** The rows are written in the master, on the stencil shape that is made of it, or on a drawn one. */
const drawing = (where: 'master' | 'stencil' | 'drawn', rows: string) =>
	fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${
					where === 'drawn'
						? shape('2', at(5, 5) + size + rows + rectangle)
						: shape('2', at(5, 5) + (where === 'stencil' ? rows : ''), 'Type="Shape" Master="4"')
				}</Shapes>`,
			},
		],
		masters: [
			{
				id: '4',
				shapes: shape(
					'5',
					at(1, 1) + size + (where === 'master' ? rows : '') + rectangle,
					'Type="Shape"',
				),
			},
		],
	});
const user = (value: number, formula: string) =>
	section('User', `<Row N="A">${cell('Value', value, formula).replace('/>', ' U="IN"/>')}</Row>`);
const target = { pageId: '0', shapeId: '2' };
const move: VisioEdit = { type: 'move-shape', ...target, x: 7, y: 5 };
const turn: VisioEdit = { type: 'rotate-shape', ...target, angle: 0.4 };
const wide: VisioEdit = { type: 'resize-shape', ...target, width: 4, height: 1 };
const typed: VisioEdit = { type: 'set-sheet-cell', ...target, cell: 'Width', formula: '4 in' };
const stale = async (bytes: Uint8Array, edit: VisioEdit) =>
	(await editVsdx(bytes, [edit])).diagnostics.flatMap(({ code, message }) =>
		code === 'FORMULA_STALE' ? [/^Kept the cached value of (.*) \(/.exec(message)![1]] : [],
	);

describe('a data cell that follows the frame or outline of its own shape', () => {
	const corner = user(4, 'PNTX(PAR(PNT(0 in,0 in)))');
	const length = user(6, 'PATHLENGTH(Geometry1.Path)');
	it.each([
		['a moved', 'master', corner, move],
		['a turned', 'master', corner, turn],
		['a turned', 'stencil', corner, turn],
		['a resized', 'stencil', length, wide],
		['a resized', 'master', length, wide],
		['a typed', 'drawn', length, typed],
		['a moved', 'drawn', corner, move],
	] as const)('is named after %s shape (%s)', async (_, where, rows, edit) => {
		expect(await stale(await drawing(where, rows), edit)).toEqual(['User.A on shape 2']);
	});
	it.each([
		['a move', length, move],
		['a turn', length, turn],
	] as const)('is not named after %s that leaves the path as it is', async (_, rows, edit) => {
		expect(await stale(await drawing('master', rows), edit)).toEqual([]);
	});
});

it('does not name a menu command, which is worked out when it is chosen', async () => {
	const rows = section(
		'Actions',
		`<Row N="Reset">${cell('Menu', 0)}${cell('Action', 0, 'SETF(GetRef(Width),Width*2)')}</Row>`,
	);
	expect(await stale(await drawing('master', rows), wide)).toEqual([]);
});
