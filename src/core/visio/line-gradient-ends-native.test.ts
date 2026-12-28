import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { channels, gradientColorAt } from '../test-support/visio-gradient';
import { visioStrokeGradient } from './native-gradient-stops';
import { parseVsdx } from './parser';
import native from './__fixtures__/line-gradient-ends-native.json';

const file = new URL('./__fixtures__/line-gradient-ends-native.vsdx', import.meta.url);
const { pages, diagnostics } = await parseVsdx(new Uint8Array(await readFile(file)));

it.each(native.cases)('$name spans what it does in Visio', ({ name, points, colors }) => {
	const { style } = pages[0]!.shapes.find((shape) => shape.name === name)!;
	const gradient = visioStrokeGradient(
		style.lineGradient,
		style.lineWidth,
		undefined,
		style.lineCap,
	)!;
	points.forEach(([x, y], index) => {
		// Samples beside the line, or on its edge.
		if (colors[index] === '#ffffff') return;
		if (name.includes('0.1 in') && (Math.abs(x!) === 0.05 || [0.75, 0.85].includes(y!))) return;
		if (name.endsWith('dashed') && x === 1.2 && y === 0.4) return;
		// The very middle of a round gradient is half a pixel.
		if (/level.*direction 3/.test(name) && x === 0.6 && y === 0) return;
		// Beside a fill gradient Visio blends back past the ends of the area.
		if (/box.*beside/.test(name) && (x! <= 0 || x! >= 1.2)) return;
		// A line runs along its own x axis, however it lies on the page.
		const own = name.startsWith('slope')
			? [Math.hypot(x!, y!), 0]
			: name.startsWith('upright')
				? [y!, -x!]
				: [x!, y!];
		const expected = channels(colors[index]!);
		gradientColorAt(gradient, own).forEach((value, channel) =>
			expect(Math.abs(value - expected[channel]!), `at ${x},${y}`).toBeLessThan(16),
		);
	});
});

it('reads a stop whose transparency is saved nowhere as opaque', () => {
	expect(diagnostics.map(({ code }) => code)).not.toContain('unsupported-saved-line-gradient');
	for (const { style } of pages[0]!.shapes)
		for (const stop of style.lineGradient?.stops ?? []) expect(stop.opacity).toBe(1);
});
