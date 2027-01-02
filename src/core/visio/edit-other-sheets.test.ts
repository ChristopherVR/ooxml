import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { savedCells } from './followed-edit-test-fixtures';
import { attribute } from './sheet';
import { cell, fixture, rectangle, section, shape } from './test-fixtures';

/**
 * Data cells that read another shape. In Visio 16, `Sheet.1` and `Sheet.3` were dropped from a
 * master, `Sheet.2` was one or was drawn on the page, and its width was set from 2 to 5 in. The
 * values are those Visio saved.
 */
const inches = (source: string) => source.replaceAll('/>', ' U="IN"/>');
const user = (rows: Record<string, [value: number, formula?: string]>) =>
	section(
		'User',
		Object.entries(rows)
			.map(([name, [value, formula]]) => `<Row N="${name}">${cell('Value', value, formula)}</Row>`)
			.join(''),
	);
const size =
	cell('Width', 2) +
	cell('Height', 1) +
	cell('LocPinX', 1, 'Width*0.5') +
	cell('LocPinY', 0.5, 'Height*0.5') +
	cell('Angle', 0) +
	cell('FlipX', 0) +
	cell('FlipY', 0);
const at = (x: number, y: number) => cell('PinX', x) + cell('PinY', y);
const stencil = (id: string, x: number, y: number, extra: string) =>
	shape(id, at(x, y) + inches(extra), 'Type="Shape" Master="4"');
const plain = (id: string, x: number, y: number, extra: string) =>
	shape(id, at(x, y) + size + inches(extra) + rectangle);
const master = {
	id: '4',
	shapes: shape(
		'5',
		at(1, 1) +
			size +
			inches(user({ Gap: [5, 'Width*2+1 in'] })) +
			inches(section('Property', `<Row N="Cost">${cell('Value', 6, 'Width*3')}</Row>`)) +
			section('Connection', `<Row IX="0">${cell('X', 0.5, 'Width*0.25')}${cell('Y', 0)}</Row>`) +
			rectangle,
		'Type="Shape"',
	),
};
const drawing = (second: typeof plain, formula: string, value: number) =>
	fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${[
					stencil('1', 3, 8, user({ Own: [1] })),
					second('2', 5, 5, user({ A: [value, formula] })),
					stencil('3', 6, 2, user({ A: [value, 'Sheet.2!User.A*1'] })),
				].join('')}</Shapes>`,
			},
		],
		masters: [master],
	});
const target = { pageId: '0', shapeId: '2' };
const resized: VisioEdit = { type: 'resize-shape', ...target, width: 5, height: 1 };
const typed: VisioEdit = { type: 'set-sheet-cell', ...target, cell: 'Width', formula: '5 in' };
/** The edits that reach the sheet of `Sheet.2` as a whole. */
const ways = [
	['a resized stencil shape', stencil, resized],
	['a stencil shape with a typed width', stencil, typed],
	['a drawn shape with a typed width', plain, typed],
] as const;

async function edited(bytes: Uint8Array, edit: VisioEdit) {
	const saved = await editVsdx(bytes, [edit]);
	const cells = await savedCells(saved.bytes, '0');
	return {
		values: ['2', '3'].map((id) => Number(attribute(cells.get(`${id}|User:0|A|Value`), 'V'))),
		stale: saved.diagnostics.flatMap(({ code, message }) =>
			code === 'FORMULA_STALE' ? [/^Kept the cached value of (.*) \(/.exec(message)![1]] : [],
		),
	};
}

describe.each(ways)('a data cell of %s', (_, second, edit) => {
	it.each([
		['Width*2+Sheet.1!User.Own', 5, 11],
		['Width*2+Sheet.1!PinX', 7, 13],
		// Held by the master of Sheet.1 alone.
		['Width*2+Sheet.1!User.Gap', 9, 15],
		['Width+Sheet.1!Prop.Cost', 8, 11],
		['Width+Sheet.1!Connections.X1', 2.5, 5.5],
		['Width+Sheet.1!LocPinX', 3, 6],
	])('follows %s, and the shape that reads it does', async (formula, before, after) => {
		const result = await edited(await drawing(second, formula, before), edit);
		expect(result).toEqual({ values: [after, after], stale: [] });
	});
	it('is named with what follows it when it cannot be worked out', async () => {
		// Visio saves 10 in both.
		const bytes = await drawing(second, 'Width*2+RAND()*0 in', 4);
		expect(await edited(bytes, edit)).toEqual({
			values: [4, 4],
			stale: ['User.A on shape 2', 'User.A on shape 3'],
		});
	});
});
