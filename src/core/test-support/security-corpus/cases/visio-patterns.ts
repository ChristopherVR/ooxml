// Custom patterns of a drawing: what they cost grows with the file, never with repeats times pieces.
import { parseVsdx } from '../../../visio';
import {
	box,
	ink,
	manyArcs,
	manyPieces,
	patternMasters,
	patternNotices,
	use,
} from '../../../visio/pattern-test-fixtures';
import { cell, fixture, rectangle, shape } from '../../../visio/test-fixtures';
import type { SecurityCase } from '../case';

const read = async (contents: string, flags: number, width: number) => {
	const bytes = await fixture({
		pages: [{ id: '0', contents: `<Shapes>${contents}</Shapes>` }],
		masters: patternMasters([
			{ name: 'p', flags, shapes: shape('5', box(width, 0.2) + ink + rectangle) },
		]),
	});
	const model = await parseVsdx(bytes);
	const { pattern } = model.pages[0]!.shapes[0]!.geometry[0]!;
	return { drawn: !!pattern, notices: patternNotices(model).map(({ code }) => code) };
};

export const cases: SecurityCase[] = [
	{
		name: 'a pattern repeated along a line of many pieces takes time in line with its length',
		limits: { ms: 3_000, heapMb: 256 },
		run: () => read(manyPieces(20_000, 'p'), 1, 0.05),
		expected: { drawn: true, notices: [] },
	},
	{
		name: 'a pattern on an outline of many arcs keeps a bounded number of samples',
		limits: { ms: 3_000, heapMb: 256 },
		async run() {
			const fill = cell('FillPattern', 254, use('p')) + cell('LinePattern', 0);
			const line = cell('LineWeight', 0.1) + cell('LinePattern', 254, use('p'));
			return [
				await read(manyArcs(20_000, fill), 4, 0.2),
				await read(manyArcs(20_000, line), 33, 0.2),
			];
		},
		expected: [
			{ drawn: true, notices: [] },
			{ drawn: false, notices: ['unsupported-custom-line-pattern'] },
		],
	},
	{
		name: 'a pattern that only turns out too much late in a line is paid for by every shape',
		limits: { ms: 4_000, heapMb: 256 },
		async run() {
			const corner =
				'<Section N="Geometry" IX="0"><Cell N="NoFill" V="1"/>' +
				[
					['MoveTo', 0, 0],
					['LineTo', 90, 0],
					['LineTo', 90, 90],
				]
					.map(
						([type, x, y], index) =>
							`<Row IX="${index + 1}" T="${type}">${cell('X', x!)}${cell('Y', y!)}</Row>`,
					)
					.join('') +
				'</Section>';
			const pen = cell('LineWeight', 0.1) + cell('LinePattern', 254, use('p'));
			const contents = Array.from({ length: 2000 }, (_, index) =>
				shape(String(index + 1), box(90) + pen + corner),
			).join('');
			const { drawn, notices } = await read(contents, 1, 90 / 14_000);
			return { drawn, notices: [...new Set(notices)] };
		},
		expected: { drawn: false, notices: ['unsupported-custom-line-pattern'] },
	},
];
