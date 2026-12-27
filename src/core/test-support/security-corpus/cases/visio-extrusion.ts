// Depth of a shape in 3-D: an outline that crosses itself very often does not become a wall for each
// piece between two crossings.
import { createProjection, extrudePaths, parseVsdx } from '../../../visio';
import { cell, fixture, row, section, shape } from '../../../visio/test-fixtures';
import type { SecurityCase } from '../case';

export const cases: SecurityCase[] = [
	{
		name: 'an extruded star whose edges all cross each other has a wall for each edge',
		limits: { ms: 1_500, heapMb: 256 },
		async run() {
			const count = 999;
			const points = Array.from({ length: count + 1 }, (_, i) => {
				const angle = (2 * Math.PI * i * ((count - 1) / 2)) / count;
				return [Math.cos(angle), Math.sin(angle)].map((value) => (value / 3 + 0.5).toFixed(6));
			});
			const [x, y] = points[0]!;
			const text = `POLYLINE(1,1,${points.slice(1).join(',')})`;
			const outline = section(
				'Geometry',
				row(1, 'MoveTo', cell('X', x!) + cell('Y', y!)) +
					row(2, 'PolylineTo', cell('X', x!) + cell('Y', y!) + cell('A', text)),
			);
			const model = await parseVsdx(
				await fixture({
					pages: [{ id: '0', contents: `<Shapes>${shape('1', outline)}</Shapes>` }],
				}),
			);
			const { geometry } = model.pages[0]!.shapes[0]!;
			const turned = createProjection({ x: 0.5, y: 0.5, z: 0, perspective: 0 }, { x: 0.5, y: 0.5 });
			// Also those that face away, as behind a clear front.
			const solid = extrudePaths(
				geometry.map(({ path }) => path),
				turned,
				1,
				1,
			);
			return { walls: solid?.sides.length, outlines: solid?.back.length };
		},
		expected: { walls: 999, outlines: 1 },
	},
];
