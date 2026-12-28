import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { channels, gradientColorAt } from '../test-support/visio-gradient';
import { visioArrowReach } from './filled-arrow';
import { visioStrokeGradient } from './native-gradient-stops';
import { parseVsdx } from './parser';
import native from './__fixtures__/line-gradient-arrows-native.json';

const file = new URL('./__fixtures__/line-gradient-arrows-native.vsdx', import.meta.url);
const { pages } = await parseVsdx(new Uint8Array(await readFile(file)));

it.each(native.cases)('$name: the gradient spans what it does in Visio', (recorded) => {
	const { name, points, colors, x, y } = recorded;
	const shape = pages[0]!.shapes.find((shape) => shape.name === name)!;
	const { style, transform } = shape;
	// The arrowheads beside a fill gradient have the area of the line without one.
	const { inside: _, ...source } = style.lineGradient!;
	const gradient = visioStrokeGradient(
		source as typeof style.lineGradient,
		style.lineWidth,
		undefined,
		style.lineCap,
		visioArrowReach(style),
	)!;
	const [a, b, , , e, f] = transform;
	points.forEach(([px, py], index) => {
		const [dx, dy] = [x + px! - e, y + py! - f];
		const drawn = gradientColorAt(gradient, [a * dx + b * dy, a * dy - b * dx]);
		const expected = channels(colors[index]!);
		drawn.forEach((value, channel) =>
			expect(Math.abs(value - expected[channel]!), `at ${px},${py}`).toBeLessThan(5),
		);
	});
});
