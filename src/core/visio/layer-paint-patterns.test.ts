import { describe, expect, it } from 'vitest';
import { box, draw, use, type PatternMaster } from './pattern-test-fixtures';
import { cell, rectangle, row, section, shape } from './test-fixtures';

/** A black and a white box in one group, each half as wide as the pattern. */
const parts = (width = 0.2): PatternMaster => ({
	name: 'parts',
	flags: 4,
	shapes: shape(
		'5',
		box(width) +
			`<Shapes>${['#000000', '#ffffff']
				.map((fill, i) =>
					shape(
						String(i + 6),
						cell('PinX', (width * (i + 0.5)) / 2) +
							cell('PinY', width / 2) +
							cell('Width', width / 2) +
							cell('Height', width) +
							cell('FillForegnd', fill) +
							cell('LinePattern', 0) +
							rectangle,
					),
				)
				.join('')}</Shapes>`,
		'Type="Group"',
	),
});
const many: PatternMaster = {
	name: 'many',
	flags: 4,
	shapes: Array.from({ length: 501 }, (_, i) => shape(String(i + 5), box(0.2) + rectangle)).join(
		'',
	),
};
const gradient =
	cell('FillGradientEnabled', 1) +
	cell('FillGradientAngle', 0) +
	cell('FillGradientDir', 0) +
	cell('RotateGradientWithShape', 1) +
	cell('UseGroupGradient', 0) +
	section(
		'FillGradient',
		['#00ff00', '#0000ff']
			.map((color, i) =>
				row(
					i,
					'',
					cell('GradientStopColor', color) +
						cell('GradientStopColorTrans', 0) +
						cell('GradientStopPosition', i),
				),
			)
			.join(''),
	);
const onLayer = (
	layer: string,
	masters: readonly PatternMaster[],
	formula = use('parts'),
	cells = '',
	size = 1,
) =>
	draw(
		shape(
			'1',
			box(size) +
				cell('LayerMember', 0) +
				cell('FillForegnd', '#00ff00') +
				cell('FillBkgnd', '#ffff00') +
				cell('FillPattern', 254, formula) +
				cells +
				rectangle,
		),
		masters,
		section('Layer', row(0, '', cell('Name', 'layer') + cell('Color', layer))),
	);

/** The color of the layer, and what is behind it. */
const LAYERS = [
	['#ff0000', '#ffffff'],
	['#ffffff', '#000000'],
] as const;

describe.each(LAYERS)('a fill pattern of the drawing on a layer of %s', (layer, background) => {
	it.each(['', gradient])('gives its black parts the color of the layer', async (cells) => {
		const { pattern, notices } = await onLayer(layer, [parts()], use('parts'), cells);
		expect(notices).toEqual([]);
		expect(pattern!.fill!.map(({ style }) => style.fill)).toEqual([layer, background]);
	});
	it.each<[string, readonly PatternMaster[], string, string, number]>([
		['its master is missing', [], use('parts'), '', 1],
		['its master is too large to repeat', [many], use('many'), '', 1],
		['its formula does not name one master', [parts()], `IF(1,${use('parts')},${use('b')})`, '', 1],
		['it repeats too often', [parts(0.0002)], use('parts'), '', 100],
		['3-D rotation', [parts()], use('parts'), cell('RotationXAngle', 0.5), 1],
	])('is all of that color where %s', async (reason, masters, formula, cells, size) => {
		const plain = await onLayer(layer, masters, formula, cells, size);
		expect(plain.pattern).toBeUndefined();
		expect(plain.notices[0]!.message).toContain(reason);
		expect(plain.shape.style).toMatchObject({ fill: layer, fillOpacity: 1 });
		// Visio paints the plain fill of a gradient there.
		const over = await onLayer(layer, masters, formula, cells + gradient, size);
		expect(over.pattern).toBeUndefined();
		expect(over.shape.style.fill).toBe(background);
		expect(over.shape.style.fillGradient).toBeUndefined();
	});
	it('is all of that color where patterns are taken off a page that would be too large', async () => {
		const filled = (id: number) =>
			shape(
				String(id),
				box(8) + cell('LayerMember', 0) + cell('FillPattern', 254, use('parts')) + rectangle,
			);
		const { model, notices } = await draw(
			Array.from({ length: 60 }, (_, i) => filled(i + 1)).join(''),
			[parts(0.04)],
			section('Layer', row(0, '', cell('Color', layer))),
		);
		const plain = model.pages[0]!.shapes.filter(({ geometry }) => !geometry[0]!.pattern);
		expect(notices.length).toBeGreaterThan(0);
		expect(plain.length).toBeGreaterThan(0);
		for (const { style } of plain) expect(style.fill).toBe(layer);
	});
});
