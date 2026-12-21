// Masters that are or hold pictures: the instance shows the master's picture from one part.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { parseVsdx } from './parser';
import { cell, fixture, rectangle, shape } from './test-fixtures';
import { visioMasterDropRefusal } from './ui/master-drop';

const PNG = Uint8Array.from(
	atob(
		'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
	),
	(char) => char.charCodeAt(0),
);
const IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const at = (x: number, y: number, width = 2, height = 1) =>
	cell('PinX', x) +
	cell('PinY', y) +
	cell('Width', width) +
	cell('Height', height) +
	cell('LocPinX', width / 2, 'Width*0.5') +
	cell('LocPinY', height / 2, 'Height*0.5');
const data = (type = 'Bitmap" CompressionType="PNG') =>
	`<ForeignData ForeignType="${type}"><Rel r:id="rId1"/></ForeignData>`;
const picture = (id: string, box = at(1, 0.5), foreign = data()) =>
	shape(id, box + foreign, 'Type="Foreign"');
const drawing = (shapes: string) =>
	fixture({
		masters: [{ id: '2', shapes, attributes: 'NameU="Logo"' }],
		pages: [{ id: '0', contents: '<Shapes/>' }],
		edit: (zip) => {
			zip.file(
				'visio/masters/_rels/master1.xml.rels',
				`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${IMAGE}" Target="../media/image1.png"/></Relationships>`,
			);
			zip.file('visio/media/image1.png', PNG);
			const types = '[Content_Types].xml';
			zip.file(
				types,
				'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="png" ContentType="image/png"/><Override PartName="/visio/document.xml" ContentType="application/vnd.ms-visio.drawing.main+xml"/></Types>',
			);
		},
	});
const drop = (shapeId: string, x: number): VisioEdit => ({
	type: 'insert-master-instance',
	pageId: '0',
	shapeId,
	masterId: '2',
	x,
	y: 5,
});
const page = async (bytes: Uint8Array) => (await parseVsdx(bytes)).pages[0]!;

describe('dropping a picture master', () => {
	it('shows the picture of the master, stored once for every instance', async () => {
		const source = await drawing(picture('5'));
		expect(visioMasterDropRefusal((await parseVsdx(source)).masters![0]!)).toBeUndefined();
		const { bytes } = await editVsdx(source, [drop('1', 3), drop('2', 6)]);
		const { shapes } = await page(bytes);
		expect(shapes.map((item) => [item.kind, item.masterId, item.width, item.height])).toEqual([
			['foreign', '2', 2, 1],
			['foreign', '2', 2, 1],
		]);
		expect(shapes.every((item) => item.image)).toBe(true);
		const zip = await JSZip.loadAsync(bytes);
		expect(zip.file(/^visio\/media\//)).toHaveLength(1);
	});

	it('shows pictures inside a group master', async () => {
		const pair = await drawing(shape('5', at(1, 2) + rectangle) + picture('6'));
		const { shapes } = await page((await editVsdx(pair, [drop('1', 3)])).bytes);
		expect(shapes[0]!.children!.map((child) => [child.kind, !!child.image])).toEqual([
			['shape', false],
			['foreign', true],
		]);
	});

	it('can be moved, resized, turned, restacked and deleted afterwards', async () => {
		let { bytes } = await editVsdx(await drawing(picture('5')), [drop('1', 3), drop('2', 6)]);
		const on = { pageId: '0', shapeId: '1' };
		for (const edit of [
			{ ...on, type: 'move-shape', x: 2, y: 2 },
			{ ...on, type: 'resize-shape', width: 3, height: 1.5 },
			{ ...on, type: 'rotate-shape', angle: 0.5 },
			{ ...on, type: 'reorder-shape', order: 'front' },
		] satisfies VisioEdit[])
			({ bytes } = await editVsdx(bytes, [edit]));
		const moved = (await page(bytes)).shapes.at(-1)!;
		expect([moved.id, moved.width, moved.height, !!moved.image]).toEqual(['1', 3, 1.5, true]);
		({ bytes } = await editVsdx(bytes, [{ ...on, type: 'delete-shape' }]));
		const left = (await page(bytes)).shapes;
		expect(left.map((item) => [item.id, !!item.image])).toEqual([['2', true]]);
	});

	it('refuses an embedded object, whose parts belong to one shape', async () => {
		const object = await drawing(picture('5', at(1, 0.5), data('Object')));
		await expect(editVsdx(object, [drop('1', 3)])).rejects.toMatchObject({
			code: 'UNSUPPORTED_MASTER_INSTANCE',
		});
	});
});
