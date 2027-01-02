// Curves of a drawing: one in a master, used many times, neither stops the drawing from opening nor
// takes more time than all its curves may.
import { parseVsdx } from '../../../visio';
import { cell, fixture, row, section, shape } from '../../../visio/test-fixtures';
import type { SecurityCase } from '../case';

export const cases: SecurityCase[] = [
	{
		name: 'a long curve in a master that many shapes use leaves the drawing readable',
		limits: { ms: 8_000, heapMb: 512 },
		async run() {
			// About as long as the text of a curve may be, and with weights, so that it is sampled.
			const points = Array.from({ length: 498 }, (_, i) =>
				[(i + 1).toFixed(24), ((i + 1) % 2).toFixed(24), Math.max(0, i - 2), 1 + (i % 2)].join(','),
			).join(',');
			const outline = section(
				'Geometry',
				row(1, 'MoveTo', cell('X', 0) + cell('Y', 0)) +
					row(
						2,
						'NURBSTo',
						cell('X', 500) +
							cell('Y', 0) +
							cell('A', 496) +
							cell('B', 1) +
							cell('C', 0) +
							cell('D', 1) +
							cell('E', `NURBS(497,3,1,1,${points})`),
					),
			);
			const uses = Array.from(
				{ length: 20_000 },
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
				notices: model.diagnostics.some(({ code }) => code === 'geometry-limit'),
			};
		},
		expected: { shapes: 20_000, drawn: 136, notices: true },
	},
];
