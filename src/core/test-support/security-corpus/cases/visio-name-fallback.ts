import { editVsdx } from '../../../visio/edit';
import { loadVisio } from '../../../visio/load';
import { cell, fixture, rectangle, shape } from '../../../visio/test-fixtures';
import type { SecurityCase } from '../case';

export const cases: readonly SecurityCase[] = [
	{
		name: 'an unrecognized Visio master name does not prevent drawing edits',
		limits: { ms: 3_000, heapMb: 96 },
		async run() {
			const input = await fixture({
				pages: [
					{
						id: '0',
						contents: `<Shapes>${shape(
							'1',
							cell('PinX', 2) + cell('PinY', 3) + cell('Width', 1) + cell('Height', 1) + rectangle,
							'Name="Ordinary Shape"',
						)}</Shapes>`,
					},
				],
				masters: [{ id: '1', attributes: 'NameU="Custom Template"', shapes: shape('2') }],
			});
			const { bytes } = await editVsdx(input, [
				{ type: 'move-shape', pageId: '0', shapeId: '1', x: 4, y: 5 },
			]);
			const drawing = await loadVisio(bytes);
			return drawing.pages.flatMap(({ shapes }) =>
				shapes.map(({ name, kind, width, height, rotation }) => ({
					name,
					kind,
					width,
					height,
					pinX: rotation?.pinX,
					pinY: rotation?.pinY,
				})),
			);
		},
		expected: [{ name: 'Ordinary Shape', kind: 'shape', width: 1, height: 1, pinX: 4, pinY: 5 }],
	},
];
