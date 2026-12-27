// One shape with an outline far outside its box must not keep a whole drawing from opening.
import { parseVsdx } from '../../../visio';
import { cell, fixture, row, section, shape } from '../../../visio/test-fixtures';
import { assertViewableDocument } from '../../../visio/ui';
import type { SecurityCase } from '../case';

const WIDE = section(
	'Geometry',
	[
		[0, 0],
		[30_000, 0],
		[30_000, 1],
	]
		.map(([x, y], index) =>
			row(index + 1, index ? 'LineTo' : 'MoveTo', cell('X', x!) + cell('Y', y!)),
		)
		.join(''),
);
const saved = (direction: number) =>
	cell('FillPattern', 1) +
	cell('FillGradientEnabled', 1) +
	cell('FillGradientDir', direction) +
	cell('FillGradientAngle', 0) +
	cell('RotateGradientWithShape', 1) +
	cell('UseGroupGradient', 0) +
	section(
		'FillGradient',
		['#ff0000', '#0000ff']
			.map((color, index) =>
				row(
					index,
					'',
					cell('GradientStopPosition', index) +
						cell('GradientStopColor', color) +
						cell('GradientStopColorTrans', 0),
				),
			)
			.join(''),
	);

export const cases: readonly SecurityCase[] = [
	{
		name: 'a gradient over an outline far outside its shape is left out, not the drawing',
		limits: { ms: 3_000, heapMb: 256 },
		async run() {
			// Saved linear and radial gradients, then the classic ones.
			const classic = (pattern: number) =>
				cell('FillPattern', pattern) +
				cell('FillForegnd', '#ff0000') +
				cell('FillBkgnd', '#0000ff');
			const paints = [saved(0), saved(1), classic(25), classic(36)];
			const contents = paints
				.map((paint, index) =>
					shape(String(index + 1), cell('Width', 1) + cell('Height', 1) + paint + WIDE),
				)
				.join('');
			const model = await parseVsdx(
				await fixture({ pages: [{ id: '0', contents: `<Shapes>${contents}</Shapes>` }] }),
			);
			assertViewableDocument(model);
			return {
				gradients: model.pages[0]!.shapes.filter(({ style }) => style.fillGradient).length,
				notices: [...new Set(model.diagnostics.map(({ code }) => code))].filter((code) =>
					/gradient|fill-pattern/.test(code),
				),
			};
		},
		expected: { gradients: 0, notices: ['unsupported-gradient', 'unsupported-fill-pattern'] },
	},
];
