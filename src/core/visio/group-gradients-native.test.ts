import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { channels, gradientColorAt } from '../test-support/visio-gradient';
import type { VisioShape } from './model';
import { visioStrokeGradient } from './native-gradient-stops';
import { spanGroupGradients } from './group-gradient';
import { parseVsdx } from './parser';
import native from './__fixtures__/group-gradients-native.json';

const file = new URL('./__fixtures__/group-gradients-native.vsdx', import.meta.url);
const { pages, diagnostics } = await parseVsdx(readFileSync(file));
const all = (shapes: readonly VisioShape[]): VisioShape[] =>
	shapes.flatMap((shape) => [shape, ...all(shape.children)]);

it.each(native.cases)('$name is painted as Visio paints it', ({ name, points, colors }) => {
	const { style } = all(pages[0]!.shapes).find((shape) => shape.name === name)!;
	const gradient = style.fillGradient ?? visioStrokeGradient(style.lineGradient, style.lineWidth);
	points.forEach((point, index) => {
		const drawn = gradientColorAt(gradient!, point);
		channels(colors[index]!).forEach((value, channel) =>
			expect(Math.abs(value - drawn[channel]!)).toBeLessThan(12),
		);
	});
});

it('stops measuring the members when the drawing takes too long', () => {
	const group = pages[0]!.shapes.find(({ children }) => children.length)!;
	const waiting = [{ toPage: group.transform, turns: true, paint: () => {} }];
	expect(() =>
		spanGroupGradients(group, group.transform, waiting, () => {
			throw new Error('too long');
		}),
	).toThrow('too long');
});

it('reports none of them', () => {
	expect(diagnostics.map(({ code }) => code)).not.toContain('unsupported-saved-fill-gradient');
});
