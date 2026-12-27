import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { editVsdx } from './edit';
import type { VisioFillGradient } from './model';
import { parseVsdx } from './parser';
import recorded from './__fixtures__/theme-paint-native.json';

/*
 * What Visio 16 made of each themed paint cell of the fixture (see theme-paint-native.md), against
 * what the parsed drawing says.
 */
type Stop = [color: string, transparency: number, position: number];
interface Recorded {
	[name: string]: unknown;
	FillStops: Stop[];
	LineStops: Stop[];
}
const url = new URL('./__fixtures__/theme-paint-native.vsdx', import.meta.url);
const { pages, diagnostics } = await parseVsdx(new Uint8Array(readFileSync(url)));
// Two corner marks follow the cases of a page.
const shapes = pages.flatMap((page) => page.shapes.slice(0, -2));
const cases = recorded.cases.map((entry, index) => ({
	name: entry.name,
	shape: entry.name.startsWith('member') ? shapes[index]!.children[0]! : shapes[index]!,
	// A case lists only the cells that differ from the most common value.
	cells: { ...recorded.common, ...entry.cells } as unknown as Recorded,
	pixels: entry.pixels,
}));
type Case = (typeof cases)[number];

const CAPS = { round: 0, butt: 1, square: 2 };
const channels = (color: string) =>
	[1, 3, 5].map((at) => Number.parseInt(color.slice(at, at + 2), 16));
/** Visio and this library round a transformed colour at most one step apart. */
const near = (actual: string | undefined, expected: unknown) => {
	expect(actual).toMatch(/^#[0-9a-f]{6}$/);
	const [ours, visio] = [channels(actual!), channels(String(expected))];
	const apart = Math.max(...ours.map((value, index) => Math.abs(value - visio[index]!)));
	expect(apart, `${actual} against ${String(expected)}`).toBeLessThanOrEqual(1);
};
/** The rows Visio paints: those before the first one that lies ahead of the row before it. */
function painted(stops: readonly Stop[]): Stop[] {
	const end = stops.findIndex(([, , at], index) => index > 0 && at < stops[index - 1]![2]);
	return stops.slice(0, end < 0 ? stops.length : end);
}
function gradient(actual: VisioFillGradient | undefined, rows: readonly Stop[]) {
	const expected = painted(rows);
	expect(actual?.stops.slice(0, expected.length)).toHaveLength(expected.length);
	for (const [index, [color, transparency, position]] of expected.entries()) {
		const stop = actual!.stops[index]!;
		near(stop.color, color);
		expect(stop.opacity).toBeCloseTo(1 - transparency, 3);
		expect(stop.offset).toBeCloseTo(position, 3);
	}
}

it('covers every case, and understands each gradient', () => {
	expect(shapes).toHaveLength(cases.length);
	expect(diagnostics.filter((entry) => /theme|unresolved/.test(entry.code))).toEqual([]);
});

describe('the fill of a themed shape, as Visio 16 resolves it', () => {
	it.each(cases)('$name', ({ shape: { style, height }, cells, pixels }: Case) => {
		if (cells.FillGradientEnabled === 0) {
			expect(style.fillGradient).toBeUndefined();
			if (cells.FillPattern === 0) expect(style.fill).toBe('none');
			else near(style.fill, cells.FillForegnd);
			expect(!!style.fillPattern).toBe((cells.FillPattern as number) > 1);
			near(style.fillBackgroundColor, cells.FillBkgnd);
			expect(style.fillForegroundOpacity).toBeCloseTo(1 - (cells.FillForegndTrans as number), 3);
			return;
		}
		if (!height) return;
		const stops = painted(cells.FillStops);
		if (stops.length > 1 && stops.some(([, , at]) => at > 0)) gradient(style.fillGradient, stops);
		// Rows that all lie at the start, or a single row, show one colour or nothing: here white.
		else {
			expect(style.fillGradient).toBeUndefined();
			expect(style.fill === 'none' ? '#ffffff' : style.fill).toBe(pixels.middle);
		}
	});
});

describe('the line of a themed shape, as Visio 16 resolves it', () => {
	it.each(cases)('$name', ({ shape: { style }, cells }: Case) => {
		expect({
			pattern: style.linePattern,
			cap: CAPS[style.lineCap as keyof typeof CAPS],
			ends: [style.startArrow, style.startArrowSize, style.endArrow, style.endArrowSize],
		}).toEqual({
			pattern: cells.LinePattern,
			cap: cells.LineCap,
			ends: [cells.BeginArrow, cells.BeginArrowSize, cells.EndArrow, cells.EndArrowSize],
		});
		expect(style.lineWidth).toBeCloseTo(cells.LineWeight as number, 5);
		expect(style.rounding ?? 0).toBeCloseTo(cells.Rounding as number, 5);
		expect(style.lineOpacity).toBeCloseTo(1 - (cells.LineColorTrans as number), 3);
		if (cells.LineGradientEnabled === 0) near(style.lineColor, cells.LineColor);
		else if (cells.LineStops.some(([, , at]) => at > 0))
			gradient(style.lineGradient, cells.LineStops);
		else expect([style.lineGradient, style.lineColor]).toEqual([undefined, '#ffffff']);
	});
});

describe('the text of a themed shape, as Visio 16 resolves it', () => {
	it.each(cases.filter(({ shape }) => shape.text?.runs.length))(
		'$name',
		({ shape, cells }: Case) => {
			const run = shape.text!.runs[0]!;
			near(run.color, cells['Char.Color']);
			expect(+!!run.bold + 2 * +!!run.italic + 4 * +!!run.underline).toBe(cells['Char.Style']);
		},
	);
});

describe('the effects of a themed shape, as Visio 16 resolves them', () => {
	it.each(cases)('$name', ({ shape: { style }, cells }: Case) => {
		expect(style.glow?.size ?? 0).toBeCloseTo(cells.GlowSize as number, 4);
		if (style.glow) {
			near(style.glow.color, cells.GlowColor);
			expect(style.glow.opacity).toBeCloseTo(1 - (cells.GlowColorTrans as number), 3);
		}
		expect(style.softEdges ?? 0).toBeCloseTo(cells.SoftEdgesSize as number, 4);
		expect(style.reflection?.size ?? 0).toBeCloseTo(cells.ReflectionSize as number, 4);
		expect(style.bevel?.type ?? 0).toBe(cells.BevelTopType);
		expect(!!style.shadow).toBe(cells.ShdwPattern !== 0);
	});
	it('takes them from the fill style alone', () => {
		const found = (by: string) =>
			cases
				.filter(({ name }) => name.endsWith(by))
				.map(
					({ shape: { style } }) =>
						[style.glow, style.softEdges, style.reflection, style.bevel].filter(Boolean).length,
				);
		// The last of each is the style with Quick Style selectors, which has no effect of its own.
		expect(found('of the FillStyle')).toEqual([1, 1, 1, 1, 0]);
		expect(found('of the LineStyle')).toEqual([0, 0, 0, 0, 0]);
	});
});

describe('editing a themed drawing', () => {
	const part = async (bytes: Uint8Array, name: string) => {
		const xml = await (await JSZip.loadAsync(bytes)).file(name)!.async('string');
		return xml.slice(xml.indexOf('?>'));
	};
	it('overrides the theme with a colour of its own, and leaves the other cells to the theme', async () => {
		const index = cases.findIndex(({ name }) => name === 'type 2 matrix 2');
		const { id } = shapes[index]!;
		const original = new Uint8Array(readFileSync(url));
		const { bytes } = await editVsdx(original, [
			{ type: 'format-shape', pageId: pages[0]!.id, shapeId: id, lineColor: '#123456' },
		]);
		const edited = (await parseVsdx(bytes)).pages[0]!.shapes;
		// As in Visio, a colour is picked opaque.
		const own = { lineColor: '#123456', lineColorOpacity: 1, lineOpacity: 1 };
		expect(edited[index]!.style).toEqual({ ...shapes[index]!.style, ...own });
		// Nothing the theme gives is written down: only this shape's own markup changes.
		const rest = async (file: Uint8Array) =>
			(await part(file, 'visio/pages/page1.xml')).replace(
				new RegExp(`<Shape ID="${id}".*?</Shape>`, 's'),
				'',
			);
		expect(await rest(bytes)).toBe(await rest(original));
		const styles = 'visio/document.xml';
		expect(await part(bytes, styles)).toBe(await part(original, styles));
	});
});
