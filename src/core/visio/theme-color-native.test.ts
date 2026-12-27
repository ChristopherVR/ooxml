import { describe, expect, it } from 'vitest';
import type { DrawingColor } from '../drawingml/index';
import native from './__fixtures__/theme-color-native.json';
import { drawingPaint } from './theme-color';

// What Visio 16.0 (build 20625) computed for generated theme fills, read from each shape's
// FillForegnd cell: base colour to result, per transform list. Its PNG export paints the same
// values; its SVG export truncates channels, so colours there can be lower by a step or two.
const channels = (hex: string) => [0, 2, 4].map((at) => parseInt(hex.slice(at, at + 2), 16));

describe('theme colours measured in Visio', () => {
	let total = 0;
	let ties = 0;
	it.each(native)('matches Visio for $transforms', ({ transforms, colors }) => {
		const list = transforms.map(([name, value]) => ({ name: String(name), value: String(value) }));
		for (const [value, visio] of Object.entries(colors)) {
			const color: DrawingColor = { kind: 'srgb', value, transforms: list };
			const ours = drawingPaint(color, new Map())?.color.slice(1) ?? '';
			total++;
			if (ours === visio) continue;
			// Only a channel that lands on a half may round the other way.
			ties++;
			const steps = channels(ours).map((channel, at) => Math.abs(channel - channels(visio)[at]!));
			expect(Math.max(...steps), `${value}: ${ours}, Visio ${visio}`).toBe(1);
		}
	});
	it('differs only in rare rounding ties', () => {
		expect(total).toBeGreaterThan(1200);
		expect(ties / total).toBeLessThan(0.03);
	});
});
