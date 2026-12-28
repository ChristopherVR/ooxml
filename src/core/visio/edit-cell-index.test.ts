import { describe, expect, it } from 'vitest';
import { parseXml } from '../xml/index';
import { indexCells } from './edit-recalculate-index';
import { recalculateVisioCells } from './edit-recalculate';
import { inheritedInput } from './edit-recalculate-inherited';
import { registerStencilShapes } from './edit-stencil-connector';
import { VISIO_NS } from './sheet';
import { cell, row, section, shape } from './test-fixtures';

const page = (shapes: string) =>
	new Map([
		[
			'0',
			parseXml(`<PageContents xmlns="${VISIO_NS}"><Shapes>${shapes}</Shapes></PageContents>`)
				.documentElement,
		],
	]);
const names = (ids: Iterable<string>) => [...ids].map((id) => id.split('\0').slice(1).join('!'));

const id = (shape: string, cell: string) => `0\0${shape}\0${cell}`;

describe('index of ShapeSheet cells', () => {
	const roots = page(
		shape(
			'1',
			cell('Width', 2) +
				cell('LocPinX', 1, 'Width*0.5') +
				section(
					'Geometry',
					row(1, 'MoveTo', cell('X', 0) + cell('Y', 0)) +
						row(2, 'LineTo', cell('X', 2, 'Width*1') + cell('Y', 0)),
				) +
				section('Property', `<Row N="Cost">${cell('Value', 5)}</Row>`),
		) + shape('2', cell('Width', 2, 'Sheet.1!Width')),
	);

	it('keeps the cells with a formula and makes the others when they are asked for', () => {
		const index = indexCells(roots, {});
		expect(names(index.reading().keys())).toEqual(['1!locpinx', '1!geometry1.x2', '2!width']);
		expect(index.get(id('1', 'geometry1.y2'))).toMatchObject({
			cell: 'Geometry1.Y2',
			unit: 'length',
		});
		expect(index.get(id('1', 'prop.cost'))).toMatchObject({
			cell: 'Prop.Cost',
			dependencies: [],
		});
		// The sizing cells a shape leaves out follow its width and height.
		expect(index.get(id('2', 'locpinx'))).toMatchObject({
			cell: 'LocPinX',
			dependencies: [id('2', 'width')],
		});
		expect(index.get(id('2', 'txtwidth'))!.node).toBeUndefined();
		expect(index.has(id('2', 'angle'))).toBe(false);
		expect(index.has(id('3', 'width'))).toBe(false);
		// Asked for twice, it is the same entry.
		expect(index.get(id('1', 'width'))).toBe(index.get(id('1', 'width')));
	});

	it('goes through every cell in the order of the page and counts them all', () => {
		const index = indexCells(roots, {});
		const all = names([...index].map(([id]) => id));
		expect(index.size).toBe(all.length);
		expect(all.slice(0, 9)).toEqual([
			'1!width',
			'1!locpinx',
			'1!geometry1.x1',
			'1!geometry1.y1',
			'1!geometry1.x2',
			'1!geometry1.y2',
			'1!prop.cost',
			'1!locpiny',
			'1!txtwidth',
		]);
		expect(() => indexCells(roots, { maxCells: all.length })).not.toThrow();
		expect(() => indexCells(roots, { maxCells: all.length - 1 })).toThrow(/too large to edit/);
	});

	it('names the readers of a cell in the order of the page, default cells included', () => {
		const readers = indexCells(roots, {}).readers();
		expect(names(readers(id('1', 'width')))).toEqual([
			'1!locpinx',
			'1!geometry1.x2',
			'1!txtwidth',
			'1!txtpinx',
			'2!width',
		]);
		expect(readers(id('1', 'geometry1.y2'))).toEqual([]);
	});

	it('refuses a cell that is there twice, with a formula or without one', () => {
		for (const twice of [
			cell('PinX', 1) + cell('PinX', 2),
			cell('PinX', 1) + cell('pinx', 2, 'Width'),
			cell('PinX', 1, 'Width') + cell('PinX', 2),
		])
			expect(() => indexCells(page(shape('1', twice)), {})).toThrow(/Duplicate/);
	});
});

it('counts the cells of the page against what an instance may inherit', async () => {
	const roots = page('<Shape ID="1" Type="Shape" Master="2"><Cell N="PinX" V="1"/></Shape>');
	const master = page(shape('5', cell('Width', 2) + cell('Height', 1))).get('0')!;
	const template = master.getElementsByTagName('Shape')[0]!;
	await registerStencilShapes(
		roots,
		async () => template,
		() => undefined,
	);
	const read = (maxCells: number) =>
		inheritedInput(indexCells(roots, { follow: true, maxCells }), id('1', 'width'), undefined);
	expect(read(100)).toMatchObject({ cell: 'width' });
	expect(() => read(indexCells(roots, { follow: true }).size)).toThrow(/Inherited/);
});

it('recalculates the shapes of a large page that follow one size', () => {
	// 3,000 heights and what each shape derives from its own: over 10,000 cells, the limit before.
	const count = 3_000;
	const roots = page(
		shape('1', cell('Width', 1) + cell('Height', 2)) +
			Array.from({ length: count }, (_, i) =>
				shape(String(i + 2), cell('Width', 1) + cell('Height', 1, 'Sheet.1!Height*0.5')),
			).join(''),
	);
	const height = (id: number) =>
		Array.from(roots.get('0')!.getElementsByTagName('Shape'))[id - 1]!.getElementsByTagName(
			'Cell',
		)[1]!;
	height(1).setAttribute('V', '4');
	recalculateVisioCells(roots, [{ pageId: '0', shapeId: '1', cell: 'Height' }]);
	expect(height(2).getAttribute('V')).toBe('2');
	expect(height(count + 1).getAttribute('V')).toBe('2');
});
