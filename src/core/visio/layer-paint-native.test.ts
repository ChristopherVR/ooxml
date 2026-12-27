import { readFileSync } from 'node:fs';
import { convertMetafileToSvgTree } from 'emf-converter';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { editVsdx } from './edit';
import type { VisioShape } from './model';
import { parseVsdx } from './parser';
import recorded from './__fixtures__/layer-paint-native.json';
import themed from './__fixtures__/theme-paint-native.json';

/*
 * What Visio 16 painted at named points of each case, read from its PNG export (see
 * layer-paint-native.md), against what the parsed drawing says is painted there.
 */
const read = (name: string) =>
	new Uint8Array(readFileSync(new URL(`./__fixtures__/${name}`, import.meta.url)));
const source = read('layer-paint-native.vsdx');
const document = await parseVsdx(source, { metafileConverter: convertMetafileToSvgTree });
const shapes = new Map(document.pages[0]!.shapes.map((shape) => [shape.id, shape]));
const BACKDROP = '#c8c8c8';

const channels = (color: string) =>
	[1, 3, 5].map((at) => Number.parseInt(color.slice(at, at + 2), 16));
type Paint = readonly [color: string, opacity: number];
/** The color of the page with these paints on it, lowest first. */
const over = (...paints: Paint[]) =>
	paints.reduce(
		(below, [color, opacity]) =>
			channels(color).map((value, index) => value * opacity + below[index]! * (1 - opacity)),
		channels(BACKDROP),
	);
const fillOf = ({ style }: VisioShape): Paint =>
	style.fill === 'none' ? [BACKDROP, 0] : [style.fill, style.fillOpacity];
const lineOf = ({ style }: VisioShape): Paint => [style.lineColor, style.lineOpacity];
const textOf = ({ text }: VisioShape): Paint => [text.runs[0]!.color, text.runs[0]!.opacity ?? 1];

/** The fills of a metafile, in the order they are painted. */
const bands = ({ vector }: NonNullable<VisioShape['foreignVector']>) => {
	const fills: string[] = [];
	JSON.stringify(vector, (key, value: unknown) => {
		if (key === 'fill' && typeof value === 'string' && value !== 'none') fills.push(value);
		return value;
	});
	return fills;
};
/** What is painted at each point that the model alone decides. */
const POINTS: Record<string, (shape: VisioShape) => number[]> = {
	line: (shape) => over(lineOf(shape)),
	start: (shape) => over(lineOf(shape)),
	end: (shape) => over(lineOf(shape)),
	fill: (shape) => over(fillOf(shape)),
	text: (shape) => over(fillOf(shape), textOf(shape)),
	background: ({ text }) => over([text.backgroundColor ?? BACKDROP, text.backgroundOpacity ?? 1]),
	member: ({ children }) => over(fillOf(children[0]!)),
	memberLine: ({ children }) => over(lineOf(children[0]!)),
	shadow: ({ style }) => over([style.shadow!.color, style.shadow!.opacity * style.fillOpacity]),
	contour: ({ style }) => over([style.contour!.color, 1]),
	// The glow and the picture are only as sure as their color and opacity: painting is not run here.
	glow: ({ style }) => over([style.glow!.color, style.glow!.opacity]),
	picture: ({ image }) => over(['#2850dc', image!.opacity ?? 1]),
	blue: ({ foreignVector }) => over([bands(foreignVector!)[0]!, foreignVector!.opacity]),
	black: ({ foreignVector }) => over([bands(foreignVector!)[1]!, foreignVector!.opacity]),
	hatchBackground: ({ style }) =>
		over([style.fillBackgroundColor!, style.fillBackgroundOpacity ?? 1]),
};
/** Points that take the renderer to paint, which the parsed drawing says too little about. */
const NOT_COMPARED: Record<string, string> = {
	side: 'the light on the side of an extruded shape is approximate',
	reflected: 'a reflection fades, and is drawn without the layer in mind',
	reflectedText: 'the reflection leaves the text out',
};
/** How far a point may be from ours; the glow is already a little paler where it is sampled. */
const TOLERANCE: Record<string, number> = { glow: 13 };
const cases = recorded.cases.map((entry) => ({
	name: entry.name,
	shape: shapes.get(entry.shapeId)!,
	colors: Object.entries(entry.colors as Record<string, string>),
}));

it.each(cases.filter(({ name }) => !name.startsWith('defined')))(
	'paints "$name" as Visio 16 does',
	({ name, shape, colors }) => {
		for (const [point, color] of colors) {
			if (NOT_COMPARED[point]) continue;
			// Not drawn as a color but as the gradient of the shape, which no layer paints.
			if (name === 'missing pattern under a gradient on ' && point === 'fill') continue;
			expect(Object.keys(POINTS)).toContain(point);
			const ours = POINTS[point]!(shape);
			const visio = channels(color);
			const apart = Math.max(...ours.map((value, index) => Math.abs(value - visio[index]!)));
			expect(apart, `${point}: ${ours.join()} against ${color}`).toBeLessThanOrEqual(
				TOLERANCE[point] ?? 2,
			);
		}
		if (shape.ownPaint) {
			expect(shape.style.fillGradient).toBeUndefined();
			expect(!!shape.style.fillPattern).toBe(name === 'white fill 8');
		}
	},
);

it.each(cases.filter(({ name }) => name.startsWith('defined')))(
	'gives the parts of a pattern of the drawing the colors of Visio in "$name"',
	({ shape, colors }) => {
		const paints = shape.geometry[0]!.pattern!.fill!.map(({ style }): Paint => [
			style.fill,
			style.fillOpacity,
		]);
		const [own, black, white] = paints;
		const seen = { own: over(own!), black: over(own!, black!), white: over(own!, white!) };
		for (const [point, color] of colors)
			for (const [index, value] of seen[point as keyof typeof seen].entries())
				expect(Math.abs(value - channels(color)[index]!), point).toBeLessThanOrEqual(2);
	},
);

it('previews a master in the color of its own layer', () => {
	const [shape] = document.masters!.find(({ name }) => name === 'layered')!.shapes;
	for (const [point, color] of Object.entries(recorded.layeredMaster))
		expect(POINTS[point]!(shape!), point).toEqual(channels(color));
	expect(shape!.ownPaint!.style).toMatchObject({ fill: '#00ff00', lineColor: '#0000ff' });
});

it('no longer reports groups, text backgrounds and pictures on a layer as unverified', () => {
	expect(document.diagnostics.filter(({ code }) => code.startsWith('unverified-layer'))).toEqual(
		[],
	);
});

it('paints every themed shape in the color of its layer', async () => {
	const zip = await JSZip.loadAsync(read('theme-paint-native.vsdx'));
	const change = async (path: string, edit: (xml: string) => string) =>
		zip.file(path, edit(await zip.file(path)!.async('string')));
	await change('visio/pages/pages.xml', (xml) =>
		xml.replaceAll(
			'</PageSheet>',
			'<Section N="Layer"><Row IX="0"><Cell N="Name" V="red"/><Cell N="Color" V="#ff0000"/></Row></Section></PageSheet>',
		),
	);
	for (const page of [1, 2])
		await change(`visio/pages/page${page}.xml`, (xml) =>
			xml.replace(/<Shape [^>]*[^/]>/g, '$&<Cell N="LayerMember" V="0"/>'),
		);
	const { pages } = await parseVsdx(await zip.generateAsync({ type: 'uint8array' }));
	const top = pages.flatMap((page) => page.shapes.slice(0, -2));
	const fills = recorded.themedFills as Record<string, string>;
	expect(top).toHaveLength(themed.cases.length);
	for (const [index, { name }] of themed.cases.entries()) {
		const { style, text } = name.startsWith('member') ? top[index]!.children[0]! : top[index]!;
		expect(style.lineColor, name).toBe('#ff0000');
		expect([style.lineOpacity, style.lineGradient, style.fillGradient], name).toEqual([
			1,
			undefined,
			undefined,
		]);
		for (const run of text.runs) expect(run.color, name).toBe('#ff0000');
		// Where Visio's fill is not plain white it is a hatch, red on white.
		if (fills[name] !== '#ffffff') expect(style.fillPattern, name).toBeDefined();
		if (style.fillPattern) expect(style.fillBackgroundColor, name).toBe('#ffffff');
		else if (style.fill !== 'none') expect(style.fill, name).toBe('#ffffff');
	}
});

it('leaves the cells of the shapes alone when the drawing is saved', async () => {
	const page = async (bytes: Uint8Array) =>
		(await JSZip.loadAsync(bytes)).file('visio/pages/page1.xml')!.async('string');
	const pageId = document.pages[0]!.id;
	const { shape } = cases.find(({ name }) => name === 'text background 0% on red')!;
	const saved = await editVsdx(source, [
		{ type: 'move-shape', pageId, shapeId: shape.id, x: 1, y: 1 },
	]);
	const paint = (xml: string) =>
		[...xml.matchAll(/<Cell N=["'](?:Fill|Line|Text|Color)[^>]*>/g)].map(([cell]) =>
			cell.replaceAll(/'|&quot;/g, '"'),
		);
	const before = paint(await page(source));
	expect(before.length).toBeGreaterThan(400);
	expect(paint(await page(saved.bytes))).toEqual(before);
});
