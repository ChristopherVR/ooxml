import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { savedCells } from './followed-edit-test-fixtures';
import { attribute } from './sheet';
import { cell, fixture, rectangle, section, shape } from './test-fixtures';

/**
 * A stencil line glued to a connection point of a stencil shape that was resized (Visio marks what
 * follows from that `F="Inh"`). Neither of them has to do with the other shapes of the drawing.
 */
const size =
	cell('Width', 2) +
	cell('Height', 1) +
	cell('LocPinX', 1, 'Width*0.5') +
	cell('LocPinY', 0.5, 'Height*0.5') +
	cell('Angle', 0) +
	cell('FlipX', 0) +
	cell('FlipY', 0);
const points = section(
	'Connection',
	`<Row T="Connection" IX="0">${cell('X', 0, 'Width*0')}${cell('Y', 0.5, 'Height*0.5')}</Row>`,
);
const at = (x: number, y: number) => cell('PinX', x) + cell('PinY', y);
const glue = 'PAR(PNT(Sheet.2!Connections.X1,Sheet.2!Connections.Y1))';
const neighbour = shape(
	'2',
	at(7, 5) + cell('Width', 3) + cell('LocPinX', 1.5, 'Inh'),
	'Type="Shape" Master="4"',
);
const line = shape(
	'9',
	at(4.75, 4) +
		cell('Width', 1.5) +
		cell('Height', 2) +
		cell('BeginX', 4) +
		cell('BeginY', 3) +
		cell('EndX', 5.5, glue) +
		cell('EndY', 5, glue),
	'Type="Shape" Master="6"',
);
const connects =
	'<Connects><Connect FromSheet="9" FromCell="EndX" FromPart="12" ToSheet="2" ToCell="Connections.X1" ToPart="100"/></Connects>';
const drawn = shape('1', at(2, 7) + size + rectangle);
const masters = [
	{ id: '4', shapes: shape('5', at(1, 1) + size + points + rectangle, 'Type="Shape"') },
	{ id: '6', shapes: shape('5', at(1, 1) + size + rectangle, 'Type="Shape"') },
];
const target = { pageId: '0', shapeId: '1' };
const edits: VisioEdit[] = [
	{ type: 'move-shape', ...target, x: 2.5, y: 8 },
	{ type: 'resize-shape', ...target, width: 3, height: 1 },
	{ type: 'rotate-shape', ...target, angle: 0.3 },
	{ type: 'flip-shape', ...target, axis: 'horizontal' },
	{ type: 'delete-shape', ...target },
];
const sheetsOf = async (bytes: Uint8Array) => {
	const cells = await savedCells(bytes, '0');
	return [...cells].flatMap(([name, node]) =>
		/^[29]\|/.test(name) ? [[name, attribute(node, 'V'), attribute(node, 'F')]] : [],
	);
};

describe('a drawn shape beside a stencil line glued to a resized stencil shape', () => {
	it.each(edits.map((edit) => [edit.type, edit] as const))('takes %s', async (_, edit) => {
		const bytes = await fixture({
			pages: [{ id: '0', contents: `<Shapes>${drawn}${neighbour}${line}</Shapes>${connects}` }],
			masters,
		});
		const saved = await editVsdx(bytes, [edit]);
		expect(saved.changedParts).not.toEqual([]);
		expect(await sheetsOf(saved.bytes)).toEqual(await sheetsOf(bytes));
	});
	it('takes them on another page', async () => {
		const bytes = await fixture({
			pages: [
				{ id: '0', contents: `<Shapes>${drawn}</Shapes>` },
				{ id: '1', contents: `<Shapes>${neighbour}${line}</Shapes>${connects}` },
			],
			masters,
		});
		for (const edit of edits) expect((await editVsdx(bytes, [edit])).changedParts).not.toEqual([]);
	});
	it('moves a drawn shape of the sample organization chart', async () => {
		const sample = new URL('../../../samples/visio/institute-org-chart.vsdx', import.meta.url);
		const saved = await editVsdx(new Uint8Array(readFileSync(sample)), [
			{ type: 'move-shape', pageId: '0', shapeId: '103', x: 3.1, y: 3.3 },
		]);
		expect(attribute((await savedCells(saved.bytes, '0')).get('103|PinX'), 'V')).toBe('3.1');
	});
});

describe('a formula that measures in the frame of a stencil shape no edit reaches', () => {
	const point = 'PNTX(LOCTOLOC(PNT(0 in,0 in),Sheet.2!Width,Width))';
	const follower = shape(
		'3',
		at(8, 2) +
			section('User', `<Row N="A">${cell('Value', 0, point).replace('/>', ' U="IN"/>')}</Row>`),
		'Type="Shape" Master="6"',
	);
	const group = shape(
		'7',
		at(7, 5) + size + `<Shapes>${neighbour.replace('V="7"', 'V="1"')}</Shapes>`,
		'Type="Group"',
	);
	const drawing = () =>
		fixture({
			pages: [{ id: '0', contents: `<Shapes>${drawn}${group}${follower}</Shapes>` }],
			masters,
		});
	it('lets another shape move', async () => {
		expect((await editVsdx(await drawing(), [edits[0]!])).changedParts).not.toEqual([]);
	});
	it('stops an edit of the group around that shape', async () => {
		const move: VisioEdit = { type: 'move-shape', pageId: '0', shapeId: '7', x: 8, y: 6 };
		await expect(editVsdx(await drawing(), [move])).rejects.toMatchObject({
			code: 'EDIT_UNSUPPORTED_DEPENDENCY',
		});
	});
});
