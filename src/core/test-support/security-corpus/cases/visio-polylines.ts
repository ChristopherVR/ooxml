// Long polylines of a drawing: one in a master, used many times, neither stops the drawing from
// opening nor takes its memory.
import { parseVsdx } from '../../../visio';
import { cell, fixture, row, section, shape } from '../../../visio/test-fixtures';
import type { SecurityCase } from '../case';

export const cases: SecurityCase[] = [
	{
		name: 'a long polyline in a master that many shapes use leaves the drawing readable',
		limits: { ms: 3_000, heapMb: 256 },
		async run() {
			const points = Array.from({ length: 4000 }, (_, i) => `${i % 2},${i / 4000}`).join(',');
			const outline = section(
				'Geometry',
				row(1, 'MoveTo', cell('X', 0) + cell('Y', 0)) +
					row(2, 'PolylineTo', cell('X', 1) + cell('Y', 1) + cell('A', `POLYLINE(0,0,${points})`)),
			);
			const uses = Array.from(
				{ length: 1000 },
				(_, i) =>
					`<Shape ID="${i + 1}" Type="Shape" Master="2">${cell('PinX', 1)}${cell('PinY', 1)}</Shape>`,
			);
			const model = await parseVsdx(
				await fixture({
					pages: [{ id: '0', contents: `<Shapes>${uses.join('')}</Shapes>` }],
					masters: [{ id: '2', shapes: shape('5', outline) }],
				}),
			);
			const { shapes } = model.pages[0]!;
			return {
				shapes: shapes.length,
				drawn: shapes.filter((item) => item.geometry.length).length,
				notices: [...new Set(model.diagnostics.map(({ code }) => code))],
			};
		},
		expected: { shapes: 1000, drawn: 62, notices: ['geometry-limit', 'cached-values-only'] },
	},
];
