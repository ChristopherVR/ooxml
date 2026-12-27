import type { VisioDocument, VisioShape } from './model';
import { parseVsdx } from './parser';
import { cell, fixture, rectangle, row, section, shape, straightLine } from './test-fixtures';

export const box = (width: number, height = width) =>
	cell('PinX', width / 2) +
	cell('PinY', height / 2) +
	cell('Width', width) +
	cell('Height', height);
export const use = (name: string) => `USE(&quot;${name}&quot;)`;
export const line = (length: number, cells: string) =>
	shape('1', box(length, 0) + cell('LineWeight', 0.1) + cells + straightLine(length));
/** A black box, which takes the colour of the shape that uses the pattern. */
export const ink = cell('FillForegnd', '#000000') + cell('FillPattern', 1) + cell('LinePattern', 0);

export interface PatternMaster {
	name: string;
	flags: number | string;
	shapes?: string;
	size?: number;
	sheet?: string;
}
/** Pattern masters of one box each, in the size and cells given. */
export const patternMasters = (masters: readonly PatternMaster[]) =>
	masters.map(({ name, flags, shapes, size = 0.2, sheet = '' }, index) => ({
		id: String(index + 1),
		attributes: `Name="${name}" NameU="${name}" MasterType="2" PatternFlags="${flags}" Hidden="1"`,
		sheet: cell('PageWidth', 2) + cell('PageHeight', 2) + sheet,
		shapes: shapes ?? shape('5', box(size) + ink + rectangle),
	}));
export const patternNotices = (model: VisioDocument) =>
	model.diagnostics
		.filter(({ message }) => /custom/i.test(message))
		.map(({ code, message, shapeId }) => ({ code, message, shapeId }));

/** Reads a drawing with one page and pattern masters. */
export async function draw(
	contents: string,
	masters: readonly PatternMaster[],
	pageCells = '',
	edit?: NonNullable<Parameters<typeof fixture>[0]>['edit'],
) {
	const bytes = await fixture({
		pages: [{ id: '0', contents: `<Shapes>${contents}</Shapes>`, pageCells }],
		masters: patternMasters(masters),
		...(edit ? { edit } : {}),
	});
	const model = await parseVsdx(bytes);
	const first = model.pages[0]!.shapes[0]! as VisioShape;
	const { pattern } = first.geometry[0]!;
	return { bytes, model, shape: first, pattern, notices: patternNotices(model) };
}

const rows = (count: number, each: (index: number) => string) =>
	Array.from({ length: count }, (_, index) => each(index)).join('');
/** A line of 100 inches in `count` pieces that are almost, but not quite, in one direction. */
export const manyPieces = (count: number, pattern: string | number) =>
	shape(
		'1',
		box(100, 0) +
			cell('LineWeight', 0.1) +
			(typeof pattern === 'number'
				? cell('LinePattern', pattern)
				: cell('LinePattern', 254, use(pattern))) +
			section(
				'Geometry',
				cell('NoFill', 1) +
					row(1, 'MoveTo', cell('X', 0) + cell('Y', 0)) +
					rows(count, (i) =>
						row(
							i + 2,
							'LineTo',
							cell('X', ((i + 1) * 100) / count) + cell('Y', i % 2 ? 0 : 0.01 / count),
						),
					),
			),
	);
/** `count` half circles drawn back and forth over each other. */
export const manyArcs = (count: number, cells: string) =>
	shape(
		'1',
		box(1) +
			cells +
			section(
				'Geometry',
				row(1, 'MoveTo', cell('X', 0) + cell('Y', 0)) +
					rows(count, (i) =>
						row(i + 2, 'ArcTo', cell('X', i % 2 ? 0 : 0.1) + cell('Y', 0) + cell('A', 0.05)),
					),
			),
	);
