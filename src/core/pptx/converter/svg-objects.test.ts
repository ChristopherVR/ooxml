import { describe, expect, it } from 'vitest';
import { IDENTITY_AFFINE } from '../../geometry/affine';
import { openPdf } from '../../pdf';
import type { PptxData, PptxSlide } from '../core/types/presentation';
import { exportPptxPdf } from '../pdf-export';
import { exportDeckSvg } from './deck-svg';
import { boxThrough, placementMatrix } from './svg-effect-frame';
import { svgInkBounds } from './svg-ink-bounds';

const deck = (elements: object[]) =>
	({
		slides: [{ id: 's', rId: 'rId1', slideNumber: 1, elements } as PptxSlide],
		width: 320,
		height: 200,
	}) as PptxData;
async function draw(elements: object[], limits?: { elements: number; characters: number }) {
	const { svgs, warnings } = await exportDeckSvg(deck(elements), limits && { limits });
	return { svg: svgs[0] ?? '', messages: warnings.map(({ message }) => message) };
}
const count = (text: string, part: string) => text.split(part).length - 1;

const rect = (more: object = {}) => ({
	id: 'r',
	type: 'shape',
	shapeType: 'rect',
	x: 0,
	y: 0,
	width: 40,
	height: 30,
	shapeStyle: { fillMode: 'solid', fillColor: '#336699' },
	...more,
});
const group = (effects: object, children: object[]) => ({
	id: 'g',
	type: 'group',
	x: 20,
	y: 20,
	width: 100,
	height: 80,
	children,
	groupEffectStyle: effects,
});
const SHADOW = { shadowColor: '#112233', shadowOffsetX: 6, shadowOffsetY: 6, shadowBlur: 4 };
const REFLECTION = { reflectionStartOpacity: 0.5, reflectionScaleY: -100_000 };

describe('svgInkBounds', () => {
	it('counts lines, transforms and curves, and nothing that is not painted', () => {
		const bounds = (markup: string, definitions?: string[]) =>
			svgInkBounds(markup, IDENTITY_AFFINE, definitions);
		expect(
			bounds(
				'<g transform="translate(10 10)"><rect x="0" y="0" width="20" height="10" fill="#f00" stroke="#000" stroke-width="4"/></g>',
			),
		).toEqual({ x: 8, y: 8, width: 24, height: 14 });
		expect(
			bounds(
				'<rect x="0" y="0" width="20" height="10" fill="#f00" stroke="transparent" stroke-width="9"/>' +
					'<rect x="0" y="0" width="90" height="90" fill="none"/><defs><rect width="500" height="500"/></defs>' +
					'<g data-reflection=""><rect width="80" height="80" fill="#f00"/></g>',
			),
		).toEqual({ x: 0, y: 0, width: 20, height: 10 });
		// The curve only reaches three quarters of the way to its handles.
		expect(bounds('<path d="M0 0C0 40 40 40 40 0" fill="#f00"/>')).toEqual({
			x: 0,
			y: 0,
			width: 40,
			height: 30,
		});
		expect(
			bounds('<g clip-path="url(#c)"><rect width="80" height="80" fill="#f00"/></g>', [
				'<clipPath id="c"><rect x="5" y="5" width="10" height="10"/></clipPath>',
			]),
		).toEqual({ x: 5, y: 5, width: 10, height: 10 });
		expect(bounds('<rect width="80" height="80" fill="none"/>')).toBeUndefined();
		expect(bounds('<path d="broken" fill="#f00"/><g><g></g>')).toBeUndefined();
	});
});

describe('placementMatrix', () => {
	it('scales and skews about the named point and keeps broken numbers out', () => {
		const box = { x: 10, y: 10, width: 100, height: 50 };
		const place = { dx: 0, dy: 0 };
		expect(
			boxThrough(box, placementMatrix(box, { ...place, scaleX: 50_000, alignment: 'tl' })),
		).toEqual({ x: 10, y: 10, width: 50, height: 50 });
		expect(
			boxThrough(box, placementMatrix(box, { ...place, scaleX: 50_000, alignment: 'br' })),
		).toEqual({ x: 60, y: 10, width: 50, height: 50 });
		const skewed = boxThrough(
			box,
			placementMatrix(box, { ...place, skewX: 45 * 60_000, scaleY: 50_000, alignment: 'bl' }),
		);
		expect(skewed.x).toBeCloseTo(-40);
		expect(skewed.width).toBeCloseTo(150);
		expect(skewed.height).toBeCloseTo(25);
		const wild = placementMatrix(box, { ...place, scaleX: Number.NaN, skewX: 90 * 60_000 });
		expect(wild.every(Number.isFinite)).toBe(true);
	});
});

describe('effects of whole objects', () => {
	const pair = [rect(), rect({ id: 'b', x: 60, y: 50 })];

	it('gives a group one shadow and its reflection by reference', async () => {
		const { svg, messages } = await draw([group({ ...SHADOW, ...REFLECTION }, pair)]);
		expect(count(svg, 'fill="#336699"')).toBe(2);
		expect(count(svg, '<filter')).toBe(1);
		expect(count(svg, '<use ')).toBe(1);
		expect(messages).toEqual([]);
	});

	it('never writes a nested group again for each level', async () => {
		let nested: object = group({ ...SHADOW, shadowScaleY: 50_000, ...REFLECTION }, pair);
		for (let depth = 0; depth < 12; depth++)
			nested = group({ ...SHADOW, shadowScaleY: 50_000, ...REFLECTION }, [nested]);
		const { svg, messages } = await draw([nested]);
		expect(count(svg, 'fill="#336699"')).toBe(2);
		expect(svg.length).toBeLessThan(100_000);
		expect(messages).toEqual([
			'A shadow or a reflection was left out: the slide is too large to draw in full.',
		]);
	});

	it('keeps the children of a group whose effects do not fit the slide', async () => {
		const plain = (await draw([group({}, pair)])).svg;
		const { svg, messages } = await draw([group(SHADOW, pair)], {
			elements: count(plain, '<') - count(plain, '</') + 1,
			characters: 1_000_000,
		});
		expect(count(svg, 'fill="#336699"')).toBe(2);
		expect(messages).toEqual(['The effects of a group were left out.']);
	});

	it('leaves the text of a table out of its effects', async () => {
		const table = {
			id: 't',
			type: 'table',
			x: 10,
			y: 10,
			width: 200,
			height: 40,
			tableData: {
				columnWidths: [1],
				rows: [{ height: 40, cells: [{ text: 'Words', style: { backgroundColor: '#336699' } }] }],
				tableEffects: [
					{
						kind: 'outerShdw',
						xml: { '@_dist': '50800', 'a:srgbClr': { '@_val': '112233' } },
					},
				],
			},
		};
		const { svg } = await draw([table]);
		const [before = '', after = ''] = svg.split('Words');
		expect(before).toContain('<filter');
		expect(count(before, '<g filter=')).toBeGreaterThan(0);
		// The filtered group is closed again before the words are drawn.
		const filtered = before.slice(before.lastIndexOf('<g filter='));
		expect(count(filtered, '</g>')).toBeGreaterThan(0);
		expect(after).not.toContain('<g filter=');
	});

	it('stops copying before the pictures of nested effects take a PDF too long', async () => {
		const all = { ...SHADOW, shadowScaleY: 50_000, glowColor: '#ff0000', glowRadius: 4 };
		let nested: object = group({ ...all, ...REFLECTION }, pair);
		for (let depth = 0; depth < 29; depth++) nested = group({ ...all, ...REFLECTION }, [nested]);
		const { bytes, report } = await exportPptxPdf(deck([nested]));
		// Every level doubled them, up to 16,452 pictures.
		expect(count(new TextDecoder('latin1').decode(bytes), '/Subtype /Image')).toBeLessThan(1000);
		expect(report.omitted.map(({ reason }) => reason)).toEqual([
			'A shadow or a reflection was left out: the slide is too large to draw in full.',
		]);
	});

	it('gives the effects of a group to its shapes, not to a chart in it', async () => {
		const chart = {
			id: 'c',
			type: 'chart',
			x: 0,
			y: 0,
			width: 50,
			height: 50,
			chartData: { chartType: 'bar', categories: ['a'], series: [{ name: 's', values: [1] }] },
		};
		const { svg } = await draw([group({ ...SHADOW, ...REFLECTION }, [chart, rect()])]);
		expect(count(svg, 'role="img"')).toBe(1);
		// What is behind the reference holds the shape only.
		const copied = svg.slice(svg.indexOf('<g id="fx_'));
		expect(copied).toContain('fill="#336699"');
		expect(copied).not.toContain('role="img"');
		expect(count((await draw([group(SHADOW, [chart])])).svg, '<filter')).toBe(0);
	});

	// PowerPoint 16.0 build 20625 writes one annotation per line of the original,
	// including both lines of the narrow label, and none on the reflection.
	it.each([
		{ width: 40, lines: ['On', 'ce'] },
		{ width: 80, lines: ['Once'] },
	])(
		'links only the original lines of a reflected $width px shape in PDF',
		async ({ width, lines }) => {
			const style = { fontSize: 20, hyperlink: 'https://pptx.test/' };
			const render = async (reflected: boolean) => {
				const { bytes } = await exportPptxPdf(
					deck([
						rect({
							width,
							text: 'Once',
							textSegments: [{ text: 'Once', style }],
							shapeStyle: { fillMode: 'solid', fillColor: '#336699', ...(reflected && REFLECTION) },
						}),
					]),
				);
				const pdf = new TextDecoder('latin1').decode(bytes);
				expect(count(pdf, '/Subtype /Link')).toBe(lines.length);
				return (await openPdf(bytes)).page(0);
			};
			const plain = await render(false);
			const mirrored = await render(true);
			expect(plain.spans.map((span) => span.text)).toEqual(lines);
			expect(mirrored.links).toEqual(plain.links);
			expect(mirrored.links.map((link) => link.uri)).toEqual(lines.map(() => style.hyperlink));
			for (const [i, span] of plain.spans.entries()) {
				const link = mirrored.links[i]!;
				expect(link.x).toBeCloseTo(span.x, 2);
				expect(link.width).toBeCloseTo(span.width, 2);
				expect(link.y).toBeLessThan(span.y);
				expect(link.y + link.height).toBeGreaterThan(span.y);
			}
		},
	);

	it('hides every copy from screen readers', async () => {
		const { svg } = await draw([group({ ...SHADOW, shadowScaleY: 50_000, ...REFLECTION }, pair)]);
		expect(count(svg, '<use ')).toBe(2);
		expect(count(svg, '<g data-reflection="" aria-hidden="true"')).toBe(1);
		expect(count(svg, '<g aria-hidden="true" transform=')).toBe(1);
	});

	it('says what it leaves out of the effects of a chart and of SmartArt', async () => {
		const chart = (chartArea: object) => ({
			id: 'c',
			type: 'chart',
			x: 10,
			y: 10,
			width: 200,
			height: 100,
			chartData: {
				chartType: 'bar',
				categories: ['a'],
				series: [{ name: 's', values: [1] }],
				elementFormats: { chartArea },
			},
		});
		const art = (text: string) => ({
			id: 'a',
			type: 'smartArt',
			x: 10,
			y: 10,
			width: 200,
			height: 100,
			smartArtData: {
				nodes: [],
				drawingShapes: [
					{
						id: 'one',
						shapeType: 'rect',
						x: 0,
						y: 0,
						width: 80,
						height: 40,
						fillColor: '#336699',
						text,
						effects: { reflectionScaleY: -100_000 },
					},
				],
			},
		});
		for (const [element, expected] of [
			[
				chart({ moreEffects: true }),
				['The inner shadow or the reflection of a chart is not drawn.'],
			],
			[chart({ fill: { kind: 'solid', color: '#FFFFFF' } }), []],
			[art('Words'), ['The text of SmartArt shapes is left out of their reflections.']],
			[art(''), []],
		] as const) {
			expect((await draw([element])).messages).toEqual(expected);
			const { report } = await exportPptxPdf(deck([element]));
			expect(report.omitted.map(({ reason }) => reason)).toEqual(expected);
		}
	});

	it('gives a SmartArt shape its effects and reports nothing', async () => {
		const art = {
			id: 'a',
			type: 'smartArt',
			x: 10,
			y: 10,
			width: 200,
			height: 100,
			smartArtData: {
				nodes: [],
				drawingShapes: [
					{
						id: 'one',
						shapeType: 'rect',
						x: 0,
						y: 0,
						width: 80,
						height: 40,
						fillColor: '#336699',
						effects: { ...SHADOW, outerShadowXml: {} },
					},
				],
			},
		};
		const { svg, messages } = await draw([art]);
		expect(count(svg, '<g filter=')).toBe(1);
		expect(messages).toEqual([]);
	});

	it('keeps hostile colours and lengths out of the markup', async () => {
		const { svg } = await draw([
			group(
				{
					shadowColor: '"/><script>alert(1)</script>',
					shadowScaleX: Number.NaN,
					shadowSkewX: Number.POSITIVE_INFINITY,
					glowColor: 'url(https://pptx.test/x)',
					glowRadius: 1e300,
				},
				pair,
			),
		]);
		expect(svg).not.toMatch(/<script|pptx\.test|NaN|Infinity/u);
	});

	it('draws the shadow of a group in a PDF as a picture below it', async () => {
		const plain = await exportPptxPdf(deck([group({}, pair)]));
		const { bytes, report } = await exportPptxPdf(deck([group(SHADOW, pair)]));
		const images = (pdf: Uint8Array) =>
			count(new TextDecoder('latin1').decode(pdf), '/Subtype /Image');
		expect(images(bytes)).toBeGreaterThan(images(plain.bytes));
		expect(report.omitted).toEqual([]);
	});
});
