import { loadVisio } from '../../../visio/load';
import { cell, fixture, rectangle } from '../../../visio/test-fixtures';
import type { SecurityCase } from '../case';

const MARKERS = 40_000;
const INSTANCES = 8_000;

// Every instance with a text of its own, but no markers in it, read all the markers of the master's
// text again and sorted them, so the work grew with the instances times the markers.
export const cases: readonly SecurityCase[] = [
	{
		name: 'the markers of a master text are read once for all of its instances',
		limits: { ms: 3_000, heapMb: 512 },
		run: async () => {
			const text = Array.from({ length: MARKERS }, (_, index) => `<cp IX='${index}'/>a`).join('');
			const size = `${cell('Width', 1)}${cell('Height', 1)}`;
			const instances = Array.from(
				{ length: INSTANCES },
				(_, index) => `<Shape ID='${index + 1}' Type='Shape' Master='2'><Text>b</Text></Shape>`,
			).join('');
			const model = await loadVisio(
				await fixture({
					masters: [
						{
							id: '2',
							shapes: `<Shape ID='1' Type='Shape'>${size}${rectangle}<Text>${text}</Text></Shape>`,
						},
					],
					pages: [{ id: '0', contents: `<Shapes>${instances}</Shapes>` }],
				}),
			);
			const { shapes } = model.pages[0]!;
			return { shapes: shapes.length, text: shapes.at(-1)!.text.plainText };
		},
		expected: { shapes: INSTANCES, text: 'b' },
	},
];
