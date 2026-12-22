import { expect, it } from 'vitest';
import type { PptxElement } from '../core/types/elements';
import type { PptxData, PptxSlide } from '../core/types/presentation';
import { exportDeckSvg, type DeckSvgOptions } from './deck-svg';
import { SvgExporter } from './SvgExporter';

const box = { id: 'box', x: 10, y: 10, width: 200, height: 100 };
const SVG_PICTURE = 'data:image/svg+xml;base64,PHN2Zy8+';
const PIXEL = `data:image/png;base64,${'A'.repeat(2_000)}`;

async function draw(elements: object[], options?: DeckSvgOptions, more: Partial<PptxSlide> = {}) {
	const slide = { id: 's', rId: 'rId1', slideNumber: 1, elements, ...more } as PptxSlide;
	const result = await exportDeckSvg(
		{ slides: [slide], width: 320, height: 200 } as PptxData,
		options,
	);
	return { svg: result.svgs[0] ?? '', messages: result.warnings.map(({ message }) => message) };
}
const shape = (more: object) => ({ ...box, type: 'shape', shapeType: 'rect', ...more });

it.each([
	[
		'a scaled shadow',
		shape({ shapeStyle: { fillColor: '#FF0000', shadowColor: '#000000', shadowScaleX: 50000 } }),
		'Scaled and skewed shadows are not drawn.',
	],
	[
		'the shadow of a connector',
		{ ...box, type: 'connector', shapeStyle: { shadowColor: '#000000' } },
		'Shadows of lines are not drawn.',
	],
	[
		'the shadow of a flat shape',
		shape({ height: 0, shapeStyle: { strokeColor: '#FF0000', shadowColor: '#000000' } }),
		'Shadows of lines are not drawn.',
	],
	[
		'glow on a run in a table cell',
		{
			...box,
			type: 'table',
			tableData: {
				columnWidths: [1],
				rows: [
					{
						height: 40,
						cells: [{ text: 'A', textSegments: [{ text: 'A', style: { textGlowRadius: 4 } }] }],
					},
				],
			},
		},
		'Text glow is not drawn.',
	],
	[
		'glow on a text that is only a field',
		shape({
			text: '',
			textSegments: [{ text: '', fieldType: 'slidenum', style: { textGlowRadius: 4 } }],
		}),
		'Text glow is not drawn.',
	],
	[
		'columns of a text that is only a field',
		shape({
			text: '',
			textStyle: { columnCount: 2 },
			textSegments: [{ text: '', fieldType: 'slidenum', style: {} }],
		}),
		'Text in columns is drawn as one column.',
	],
	[
		'3-D SmartArt',
		{
			...box,
			type: 'smartArt',
			smartArtData: {
				nodes: [],
				drawingShapes: [
					{ id: 'a', shapeType: 'rect', x: 0, y: 0, width: 50, height: 50, shape3d: {} },
				],
			},
		},
		'3-D formatting is drawn flat.',
	],
])('reports %s', async (_, element, message) => {
	const { messages } = await draw([element]);
	expect(messages).toContain(message);
});

it('says nothing about the flat scene every SmartArt quick style names', async () => {
	const scene3d = {
		cameraPreset: 'orthographicFront',
		lightRigType: 'threePt',
		lightRigDirection: 't',
	};
	const drawingShapes = [{ id: 'a', shapeType: 'rect', x: 0, y: 0, width: 50, height: 50 }];
	const art = (scene: object) => ({
		...box,
		type: 'smartArt',
		smartArtData: { nodes: [], quickStyle: { scene3d: scene }, drawingShapes },
	});
	expect((await draw([art(scene3d)])).messages).toEqual([]);
	expect((await draw([art({ ...scene3d, cameraPreset: 'isometricTopUp' })])).messages).toEqual([
		'3-D formatting is drawn flat.',
	]);
});

it('keeps an object without height, whose shadow a browser cannot filter', async () => {
	const { svg } = await draw([
		shape({ height: 0, shapeStyle: { strokeColor: '#FF0000', shadowColor: '#000000' } }),
	]);
	expect(svg).toContain('stroke="#FF0000"');
	expect(svg).not.toContain('filter=');
});

it('draws the SVG of a picture whose bitmap copy is an EMF without a warning', async () => {
	const { svg, messages } = await draw([
		{ ...box, type: 'picture', svgData: SVG_PICTURE, imageData: 'data:image/x-emf;base64,AAAA' },
	]);
	expect(svg).toContain(`href="${SVG_PICTURE}"`);
	expect(messages).toEqual([]);
});

it('charges the slide background and says when it is left out', async () => {
	const { svg, messages } = await draw(
		[],
		{ limits: { characters: 1_000 } },
		{ backgroundImage: PIXEL },
	);
	expect(svg.length).toBeLessThan(1_000);
	expect(messages).toEqual(['The slide background was left out: it is too large.']);
});

it('leaves out groups nested deeper than the reader follows and keeps the rest', async () => {
	let nested: object = shape({ text: 'Deep' });
	for (let depth = 0; depth < 20_000; depth++)
		nested = { ...box, type: 'group', children: [nested] };
	const { svg, messages } = await draw([nested, shape({ text: 'Shallow' })]);
	expect(svg).toContain('Shallow');
	expect(svg).not.toContain('Deep');
	expect(messages).toEqual(['Objects nested too deep in groups were left out.']);
});

it('writes no attribute without a usable number', async () => {
	const { svg } = await draw([
		shape({
			shapeStyle: {
				fillColor: '#FF0000',
				strokeColor: '#00FF00',
				strokeWidth: Number.NaN,
				fillOpacity: Infinity,
			},
		}),
		{
			...box,
			type: 'contentPart',
			inkStrokes: [{ path: 'M0 0L1 1', color: '#0000FF', width: Number.NaN, opacity: Infinity }],
		},
		{
			...box,
			type: 'table',
			tableData: {
				columnWidths: [Number.NaN, 1],
				rows: [{ height: Number.NaN, cells: [{ text: 'A' }, { text: 'B' }] }],
			},
		},
	]);
	expect(svg).toContain('stroke="#0000FF"');
	expect(svg).not.toMatch(/NaN|Infinity/u);
});

it('puts the id prefix into every id and reference', async () => {
	const elements = [
		shape({
			shapeStyle: {
				fillMode: 'gradient',
				fillGradientStops: [
					{ color: '#FF0000', position: 0 },
					{ color: '#0000FF', position: 100 },
				],
				shadowColor: '#000000',
			},
		}),
		shape({
			shapeStyle: { fillMode: 'pattern', fillPatternPreset: 'pct50', fillColor: '#FF0000' },
		}),
		{
			...box,
			type: 'connector',
			shapeStyle: { strokeColor: '#FF0000', connectorEndArrow: 'triangle' },
		},
		{
			...box,
			type: 'chart',
			chartData: { chartType: 'bar', categories: ['a'], series: [{ name: 's', values: [1] }] },
		},
	];
	const { svg } = await draw(elements, { idPrefix: 'deckA' });
	const names = [...svg.matchAll(/(?: id="|url\(#)([^")]+)/gu)].map(([, name]) => name);
	expect(names.length).toBeGreaterThan(6);
	expect(names.filter((name) => !name?.includes('deckA'))).toEqual([]);
	await expect(draw(elements, { idPrefix: '"><x' })).rejects.toThrow(RangeError);
});

it('sets the bullet of a right-to-left paragraph at the right, before its text', async () => {
	const style = { rtl: true, align: 'right', paragraphMarginLeft: 40, paragraphIndent: -30 };
	const text = 'مرحبا';
	const at = async (rtl: boolean) => {
		const own = { ...style, rtl, align: rtl ? 'right' : 'left' };
		const { svg } = await draw([
			shape({
				text: `• ${text}`,
				textStyle: { bodyInsetLeft: 10, bodyInsetRight: 10 },
				textSegments: [
					{ text: '• ', style: own, paragraphProperties: own, bulletInfo: { char: '•' } },
					{ text, style: own },
				],
			}),
		]);
		return [...svg.matchAll(/<text x="([^"]+)"[^>]*?text-anchor="([^"]+)"/gu)].map(
			([, x, anchor]) => [Number(x), anchor],
		);
	};
	expect(await at(false)).toEqual([
		[20, 'start'],
		[50, 'start'],
	]);
	// The mirror image in the 200 px box. In right-to-left text `start` is the right end.
	expect(await at(true)).toEqual([
		[180, 'end'],
		[150, 'start'],
	]);
});

it('counts the elements it could not use against the deck', async () => {
	const table = {
		...box,
		type: 'table',
		tableData: {
			columnWidths: Array.from({ length: 10 }, () => 0.1),
			rows: Array.from({ length: 10 }, () => ({
				height: 10,
				cells: Array.from({ length: 10 }, () => ({ text: 'A' })),
			})),
		},
	} as unknown as PptxElement;
	const { svg, messages } = await draw([table, table, table, shape({ text: 'After' })], {
		limits: { elements: 150 },
	});
	expect(svg.length).toBeLessThan(1_000);
	expect(messages).toEqual(['An object was left out: the slide is too large to draw in full.']);
});

it('leaves text with a refused colour readable and gives a shape no fill', async () => {
	const address = 'url(http://pptx.test/a#b)';
	const { svg } = await draw([
		shape({
			shapeStyle: { fillColor: address },
			text: 'Words',
			textStyle: { color: address },
			textSegments: [{ text: 'Words', style: { color: 'var(--x)' } }],
		}),
	]);
	const text = /<text[^>]*>(?:<tspan[^>]*>)?Words/u.exec(svg)?.[0];
	expect(text).toBeDefined();
	expect(text).not.toContain('fill=');
	expect(svg).toContain('fill="none"');
	expect(svg).not.toContain('pptx.test');
});

it('does not take the widths of italic text as known', async () => {
	const below = async (italic: boolean) => {
		const cell = (text: string) => ({ text, style: { fontFamily: 'Arial', fontSize: 18, italic } });
		const { svg } = await draw([
			{
				...box,
				width: 80,
				type: 'table',
				tableData: {
					columnWidths: [1],
					rows: [
						{ height: 40, cells: [cell('mmm mmm')] },
						{ height: 40, cells: [cell('Below')] },
					],
				},
			},
		]);
		return Number(/translate\(0 ([\d.]+)\)"><text[^>]*>(?:<tspan[^>]*>)?Below/u.exec(svg)?.[1]);
	};
	expect(await below(true)).toBe(40);
	expect(await below(false)).toBeGreaterThan(60);
});

it('writes the stand-in text of an equation when the host cannot place its drawing', () => {
	const text = '[Equation]';
	const slide = {
		id: 's',
		rId: 'rId1',
		slideNumber: 1,
		elements: [
			{
				...box,
				type: 'text',
				text,
				textSegments: [{ text, style: {}, equationXml: { 'm:oMath': {} } }],
			},
		],
	} as unknown as PptxSlide;
	const drawing = { svg: '<path d="M0 0"/>', widthPx: 20, heightPx: 20, descentPx: 5 };
	const svg = SvgExporter.exportSlide(slide, 320, 200, {
		physicalTextSize: true,
		equation: () => drawing as never,
	});
	expect(svg).toContain(text);
});
