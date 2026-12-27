import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { linearGradientEndpoints } from './theme-gradient';
import { parseVsdx } from './parser';
import native from './__fixtures__/gradient-settings-themed-native.json';

const drawing = async () => {
	const url = new URL('./__fixtures__/gradient-settings-themed-native.vsdx', import.meta.url);
	const { pages } = await parseVsdx(new Uint8Array(readFileSync(url)));
	return (name: string) => pages[0]!.shapes.find((shape) => shape.nameU === name)!;
};

it('takes gradient settings left to the theme from its selected fill, as Visio does', async () => {
	const shape = await drawing();
	for (const [name, { direction, angle }] of Object.entries(native)) {
		const { style, width, height } = shape(name);
		const gradient = style.fillGradient!;
		expect(
			gradient.stops.map(({ color }) => color),
			name,
		).toEqual(['#ffff00', '#ff0000', '#0000ff']);
		expect(gradient.type, name).toBe(
			direction === 0 ? 'linear' : direction === 3 ? 'radial' : 'regions',
		);
		if (gradient.type !== 'linear') continue;
		const { start, end } = linearGradientEndpoints(width, height, (angle * 180 * 60_000) / Math.PI);
		gradient.start.forEach((value, axis) => expect(value, name).toBeCloseTo(start[axis]!, 3));
		gradient.end.forEach((value, axis) => expect(value, name).toBeCloseTo(end[axis]!, 3));
	}
});

it('keeps a gradient upright on the page when it does not turn with its shape', async () => {
	const shape = await drawing();
	const onPage = (name: string) => {
		const { style, width, height, transform } = shape(name);
		const gradient = style.fillGradient!;
		if (gradient.type !== 'linear') throw new Error('Expected a linear gradient');
		const place = ([x, y]: readonly [number, number]) => {
			const local = [x - width / 2, y - height / 2] as const;
			return [
				transform[0] * local[0] + transform[2] * local[1],
				transform[1] * local[0] + transform[3] * local[1],
			] as const;
		};
		return [place(gradient.start), place(gradient.end)] as const;
	};
	const slope = ([[x0, y0], [x1, y1]]: ReturnType<typeof onPage>) => Math.atan2(y1 - y0, x1 - x0);
	for (const name of ['upright', 'turned', 'quarter turn', 'mirrored'])
		expect(slope(onPage(name)), name).toBeCloseTo(-0.6, 6);
	expect(shape('turned round').style.fillGradient).toMatchObject({ type: 'radial' });
});
