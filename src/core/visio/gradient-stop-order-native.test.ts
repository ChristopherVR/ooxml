import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { channels, gradientColorAt } from '../test-support/visio-gradient';
import { visioStrokeGradient } from './native-gradient-stops';
import { parseVsdx } from './parser';
import native from './__fixtures__/gradient-stop-order-native.json';

const file = new URL('./__fixtures__/gradient-stop-order-native.vsdx', import.meta.url);
const { pages } = await parseVsdx(readFileSync(file));
const styleOf = (name: string) => pages[0]!.shapes.find((shape) => shape.name === name)!.style;

it.each(native.cases)('$name ends where its stops go back', ({ name, points, colors }) => {
	const { fillGradient, lineGradient, lineWidth } = styleOf(name);
	const gradient = fillGradient ?? visioStrokeGradient(lineGradient, lineWidth);
	expect(gradient?.stops).toHaveLength(2);
	points.forEach((point, index) => {
		const drawn = gradientColorAt(gradient!, point);
		channels(colors[index]!).forEach((value, channel) =>
			expect(Math.abs(value - drawn[channel]!)).toBeLessThan(8),
		);
	});
});

it('paints nothing when only the first stop is left', () => {
	expect(styleOf('Fill 0.8 0.2')).toMatchObject({ fill: 'none' });
	expect(styleOf('Fill 0.8 0.2').fillGradient).toBeUndefined();
	expect(styleOf('Line 0.8 0.2')).toMatchObject({ linePattern: 0 });
	expect(styleOf('Line 0.8 0.2').lineGradient).toBeUndefined();
});
