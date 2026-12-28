import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import native from '../__fixtures__/thin-lines-native.json';
import { parseVsdx } from '../parser';
import { cssNumbers } from '../../test-support/css-calc';
import { visioOutlinePen } from './thin-line';

const url = new URL('../__fixtures__/thin-lines-native.vsdx', import.meta.url);
const { shapes } = (await parseVsdx(new Uint8Array(readFileSync(url)))).pages[0]!;
const styleOf = (name: string) => shapes.find((shape) => shape.nameU === name)!.style;

/** The black across a line in pixels: its width by the share of it that is drawn. */
function ink(width: number, dash: readonly number[], cap: string, dpi: number): number {
	const more = cap === 'butt' ? 0 : width;
	const period = dash.reduce((sum, length) => sum + length, 0);
	const drawn = dash.reduce((sum, length, index) => sum + (index % 2 ? 0 : length + more), 0);
	return width * dpi * (period ? drawn / period : 1);
}

describe('the ink of thin lines in Visio 16', () => {
	const cases = native.cases.flatMap(({ name, ink: measured }) =>
		([96, 192, 300] as const).map((dpi) => [name, dpi, measured[`${dpi}`]] as const),
	);
	it.each(cases)('%s at %i pixels an inch', (name, dpi, measured) => {
		const style = styleOf(name);
		// Visio places the ends of ordinary dashes, and the sides of a wide line, on parts of a pixel.
		const near = style.lineWidth * 72 > 0.135 ? 0.22 : 0.13;
		const picture = visioOutlinePen(style, { static: true, hairline: 1 / dpi }).attributes;
		const cap = picture['stroke-linecap'] ?? style.lineCap ?? 'round';
		const dashes = (picture['stroke-dasharray'] ?? '').split(' ').filter(Boolean).map(Number);
		const still = ink(Number(picture['stroke-width']), dashes, cap, dpi);
		expect(Math.abs(still - measured), `${still} for ${measured}`).toBeLessThan(near);
		// The same on a screen, where CSS works it out from the size of a pixel.
		const { attributes, style: css } = visioOutlinePen(style, { static: false, zoomed: true });
		const shown = (property: string) => {
			const text = new RegExp(`${property}: ([^;]+)`).exec(css)?.[1];
			return text
				? cssNumbers(text, { '--vv-hairline': 1 / dpi })
				: (attributes[property] ?? '').split(' ').filter(Boolean).map(Number);
		};
		const canvas = ink(shown('stroke-width')[0]!, shown('stroke-dasharray'), cap, dpi);
		expect(canvas).toBeCloseTo(still, 3);
	});
});
