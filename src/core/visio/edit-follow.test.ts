import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import {
	recordedCommand,
	savedCells,
	unlikeVisio,
	type RecordedEdit,
} from './followed-edit-test-fixtures';
import { attribute } from './sheet';
import { cell, fixture, rectangle, section, shape } from './test-fixtures';

/**
 * `followed-formulas-native.json` holds every cell that Visio 16 saved differently after one edit,
 * for the drawings next to it (`scripts/office/visio/record-visio-followed-formulas.ps1`): a line
 * weight of 4 pt, a fill of RGB(200,40,60), a move by 2.25 and 1 inches, an east handle dragged one
 * inch and a turn by 20 degrees.
 */
const file = (name: string) =>
	new Uint8Array(readFileSync(new URL(`./__fixtures__/${name}`, import.meta.url)));
const recorded = JSON.parse(new TextDecoder().decode(file('followed-formulas-native.json'))) as {
	cases: RecordedEdit[];
	charts: RecordedEdit[];
};
const title = (item: RecordedEdit) =>
	[item.operation, item.kind, item.name, item.drawing, item.shapeId].filter(Boolean).join(' ');
const named = (items: readonly RecordedEdit[]) => items.map((item) => [title(item), item] as const);

describe('what follows an edit by formula is saved as Visio 16 saves it', () => {
	const native = () => file('followed-formulas-native.vsdx');
	it('has a recording of each kind of edit', () => {
		expect(recorded.cases).toHaveLength(41);
		expect(recorded.charts).toHaveLength(31);
	});
	it.each(named(recorded.cases.filter(({ name }) => name !== 'guarded-both')))(
		'%s',
		async (_, item) => expect(await unlikeVisio(native(), item)).toEqual([]),
	);
	it('refuses a move that two guarded pins stop, where Visio changes nothing', async () => {
		const item = recorded.cases.find(({ name }) => name === 'guarded-both')!;
		expect(item.changed).toEqual({});
		await expect(editVsdx(native(), [await recordedCommand(native(), item)])).rejects.toMatchObject(
			{
				code: 'EDIT_PROTECTED_CELL',
			},
		);
	});
	it.each(named(recorded.charts))('%s', async (_, item) =>
		expect(await unlikeVisio(file(`${item.drawing!}.vsdx`), item)).toEqual([]),
	);
});

const size = cell('Width', 2) + cell('Height', 1);
const box = (id: string, x: number, extra = '', pin?: string) =>
	shape(id, cell('PinX', x, pin) + cell('PinY', 2) + size + extra + rectangle);
const stencil = (id: string, extra: string) => shape(id, extra, 'Type="Shape" Master="4"');
const definition = (extra = '') =>
	shape(
		'5',
		cell('PinX', 1) +
			cell('PinY', 1) +
			cell('Width', 2) +
			cell('Height', 1, 'Width*0.5') +
			cell('LocPinX', 1, 'Width*0.5') +
			cell('LocPinY', 0.5, 'Height*0.5') +
			extra +
			rectangle,
		'Type="Shape"',
	);
const user = (name: string, value: number, formula?: string) =>
	`<Row N="${name}">${cell('Value', value, formula)}</Row>`;
const drawing = (...shapes: string[]) =>
	fixture({
		pages: [{ id: '0', contents: `<Shapes>${shapes.join('')}</Shapes>` }],
		masters: [{ id: '4', shapes: definition() }],
	});
const move: VisioEdit = { type: 'move-shape', pageId: '0', shapeId: '1', x: 5, y: 2 };
const resize: VisioEdit = {
	type: 'resize-shape',
	pageId: '0',
	shapeId: '1',
	width: 3,
	height: 1,
	anchor: { x: 0, y: 0.5 },
};
const values = async (bytes: Uint8Array, ...names: string[]) => {
	const found = await savedCells(bytes, '0');
	return names.map((name) => Number(attribute(found.get(name), 'V')));
};

describe('shapes that follow an edit by formula', () => {
	it('passes a size through a stencil shape to an ordinary one', async () => {
		const bytes = await drawing(
			box('1', 2),
			stencil('2', cell('PinX', 5) + cell('PinY', 5) + cell('Width', 3, 'Sheet.1!Width*1.5')),
			box('3', 3.5, '', 'Sheet.2!Height+2'),
		);
		const saved = await editVsdx(bytes, [resize]);
		expect(await values(saved.bytes, '2|Width', '2|Height', '3|PinX')).toEqual([4.5, 2.25, 4.25]);
		expect(saved.changedParts).toEqual(['visio/pages/page1.xml']);
	});
	it('follows the size of a stencil shape and a size typed in the ShapeSheet window', async () => {
		const stencils = await drawing(
			stencil('1', cell('PinX', 5) + cell('PinY', 5)),
			stencil('2', cell('PinX', 3, 'Sheet.1!Width+1') + cell('PinY', 1)),
		);
		expect(await values((await editVsdx(stencils, [resize])).bytes, '2|PinX')).toEqual([4]);
		const typed = await editVsdx(await drawing(box('1', 2), box('2', 3, '', 'Sheet.1!Width+1')), [
			{ type: 'set-sheet-cell', pageId: '0', shapeId: '1', cell: 'Width', formula: '4 in' },
		]);
		expect(await values(typed.bytes, '2|PinX')).toEqual([5]);
	});
	it('works out each edit of a transaction on the one before it', async () => {
		const bytes = await drawing(
			box('1', 2),
			stencil('2', cell('PinX', 4, 'Sheet.1!PinX*2') + cell('PinY', 5)),
		);
		const saved = await editVsdx(bytes, [move, { ...move, x: 3 }]);
		expect(await values(saved.bytes, '1|PinX', '2|PinX')).toEqual([3, 6]);
	});
	it.each([
		[
			'a connector',
			[
				box('1', 2),
				stencil(
					'2',
					cell('PinX', 4, 'Sheet.1!PinX*2') +
						cell('BeginX', 1) +
						cell('BeginY', 1) +
						cell('EndX', 2) +
						cell('EndY', 2),
				),
			],
		],
		[
			'a container',
			[
				box('1', 2),
				stencil(
					'2',
					cell('PinX', 4, 'Sheet.1!PinX*2') +
						section(
							'User',
							'<Row N="msvStructureType"><Cell N="Value" V="Container" U="STR"/></Row>',
						),
				),
			],
		],
		[
			'a function this editor does not know',
			[box('1', 2), stencil('2', cell('PinX', 4) + cell('Width', 2, 'NOSUCH(Sheet.1!PinX)'))],
		],
		[
			'a shape that the moved one follows in turn',
			[
				shape('1', cell('PinX', 2) + cell('PinY', 2, 'Sheet.2!PinX-1') + size + rectangle),
				stencil('2', cell('PinX', 3, 'Sheet.1!PinX+1') + cell('PinY', 5)),
			],
		],
		[
			'a circle',
			[
				box('1', 2),
				stencil('2', cell('PinX', 4, 'Sheet.1!PinX+Sheet.3!PinY-1') + cell('PinY', 5)),
				stencil('3', cell('PinX', 1) + cell('PinY', 3, 'Sheet.2!PinX-1')),
			],
		],
	])('refuses a move that %s follows, and writes nothing', async (_, shapes) => {
		const bytes = await drawing(...shapes);
		const before = bytes.slice();
		await expect(editVsdx(bytes, [move])).rejects.toMatchObject({
			code: expect.stringMatching(/^(EDIT_|UNSUPPORTED_)/),
		});
		expect(bytes).toEqual(before);
	});
	it('refuses when a circle of line weights follows the edited one', async () => {
		const weight = (formula: string) => cell('LineWeight', 0.01, formula);
		const bytes = await drawing(
			box('1', 2, cell('LineWeight', 0.01)),
			box('2', 4, weight('Sheet.1!LineWeight+Sheet.3!LineWeight')),
			box('3', 6, weight('Sheet.2!LineWeight*2')),
		);
		await expect(
			editVsdx(bytes, [{ type: 'format-shape', pageId: '0', shapeId: '1', lineWeight: 3 }]),
		).rejects.toMatchObject({ code: 'EDIT_UNSUPPORTED_FORMAT_DEPENDENCY' });
	});
	it('still refuses what another page or the page sheet reads', async () => {
		const weight: VisioEdit = { type: 'format-shape', pageId: '0', shapeId: '1', lineWeight: 3 };
		const own = `<Shapes>${box('1', 2, cell('LineWeight', 0.01))}</Shapes>`;
		const reader = (formula: string) => section('User', user('W', 0.01, formula));
		for (const pages of [
			[{ id: '0', contents: own, pageCells: reader('Sheet.1!LineWeight') }],
			[
				{ id: '0', contents: own },
				{
					id: '1',
					contents: `<Shapes>${box('1', 2, reader('Pages[Page 1]!Sheet.1!LineWeight'))}</Shapes>`,
				},
			],
		])
			await expect(editVsdx(await fixture({ pages }), [weight])).rejects.toMatchObject({
				code: 'EDIT_UNSUPPORTED_FORMAT_DEPENDENCY',
			});
	});
	it('works out a part of a stencil shape that the master ties to the format', async () => {
		const bytes = await fixture({
			pages: [
				{
					id: '0',
					contents: `<Shapes>${stencil('1', cell('PinX', 5) + cell('PinY', 5))}</Shapes>`,
				},
			],
			masters: [
				{
					id: '4',
					shapes: definition(
						cell('FillForegnd', '#ffffff') +
							cell('FillPattern', 1) +
							cell('LineColor', '#ffffff', 'FillForegnd'),
					),
				},
			],
		});
		const saved = await editVsdx(bytes, [
			{ type: 'format-shape', pageId: '0', shapeId: '1', fillColor: '#ff0000' },
		]);
		const line = (await savedCells(saved.bytes, '0')).get('1|LineColor');
		expect([attribute(line, 'V'), attribute(line, 'F')]).toEqual(['#ff0000', 'Inh']);
	});
});
