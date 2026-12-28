import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { channels, gradientColorAt } from '../test-support/visio-gradient';
import type { VisioShape } from './model';
import { visioStrokeGradient } from './native-gradient-stops';
import { parseVsdx } from './parser';
import native from './__fixtures__/gradient-kinds-native.json';

const file = new URL('./__fixtures__/gradient-kinds-native.vsdx', import.meta.url);
const { pages } = await parseVsdx(new Uint8Array(await readFile(file)));
const shapeOf = (name: string): VisioShape =>
	pages[0]!.shapes.find((shape) => shape.name === name)!;
it.each(native.cases.filter(({ name }) => / direction |triangle/.test(name)))(
	'$name is painted as Visio paints it',
	({ name, points, colors }) => {
		const { style } = shapeOf(name);
		const line = name.startsWith('line');
		const gradient = line
			? visioStrokeGradient(style.lineGradient, style.lineWidth)
			: style.fillGradient;
		let worst = 0;
		points.forEach((point, index) => {
			// Beside a fill the gradient ends in the corners, and a rectangular one all along the outline.
			const edges = [0, 1].filter((axis) => [0, axis ? 0.8 : 1].includes(point[axis]!));
			if (/beside a fill$/.test(name) && edges.length > (/10/.test(name) ? 0 : 1)) return;
			const drawn = gradientColorAt(gradient!, point);
			const expected = channels(colors[index]!);
			for (const channel of [0, 1, 2])
				worst = Math.max(worst, Math.abs(drawn[channel]! - expected[channel]!));
		});
		// Two pixels of 96 to an inch, where the blend is steepest.
		expect(worst).toBeLessThan(16);
	},
);

it('paints a gradient without enough stops as Visio does', () => {
	const paint = (name: string) => {
		const { fill, fillGradient, linePattern, lineColor, lineGradient, lineOpacity } =
			shapeOf(name).style;
		expect([fillGradient, lineGradient]).toEqual([undefined, undefined]);
		return [fill, linePattern ? lineColor : 'none', lineOpacity];
	};
	expect(paint('line without stops of its own')).toEqual(['#ffff00', '#ffffff', 1]);
	expect(paint('line with one stop').slice(0, 2)).toEqual(['none', 'none']);
	expect(paint('line with one stop, filled').slice(0, 2)).toEqual(['#ffff00', 'none']);
	expect(paint('line with no stop').slice(0, 2)).toEqual(['none', 'none']);
	expect(paint('fill with no stop').slice(0, 2)).toEqual(['none', 'none']);
});
