import { readFile } from 'node:fs/promises';
import { describe, expect, it } from 'vitest';
import { descendantElements, parseSvgMarkup } from '../../pdf/write';
import { PptxHandler, type PptxData, type PptxElement, type PptxSlide } from '../core';
import { exportDeckSvg } from './deck-svg';

const PNG =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const box = { id: 'box', x: 10, y: 10, width: 200, height: 100 };

function deck(elements: object[], more: Partial<PptxSlide> = {}): PptxData {
	const slide = { id: 's', rId: 'r', slideNumber: 1, elements: elements as PptxElement[], ...more };
	return { slides: [slide], width: 640, height: 360 } as PptxData;
}
const shape = (more: object) => ({ ...box, type: 'shape', shapeType: 'rect', ...more });
async function draw(...elements: object[]) {
	const { svgs, warnings } = await exportDeckSvg(deck(elements));
	const svg = svgs[0] ?? '';
	const root = await parseSvgMarkup(svg);
	if (!root) throw new Error('The slide is not a readable SVG document');
	const all = (name: string) => descendantElements(root).filter((node) => node.localName === name);
	return { svg, all, warnings: warnings.map(({ message }) => message) };
}

async function fixture(name: string) {
	const bytes = await readFile(new URL(`../__tests__/fixtures/${name}`, import.meta.url));
	return new PptxHandler().load(new Uint8Array(bytes).buffer, { eagerDecodeImages: true });
}

describe('exportDeckSvg', () => {
	it('draws a real deck with table styles, charts and well-formed, self-contained files', async () => {
		const data = await fixture('corpus/smartart-chart-table-mix.pptx');
		const result = await exportDeckSvg(data);
		expect(result.svgs).toHaveLength(data.slides.length);
		expect(result.slideIndices).toEqual(data.slides.map((_, index) => index));
		for (const svg of result.svgs) {
			expect(await parseSvgMarkup(svg)).toBeDefined();
			expect(svg).not.toMatch(/<script|<foreignObject|\son\w+="|href="(?!#|data:image\/)/iu);
		}
		// The header row of the native table style, and the chart's gridlines.
		expect(result.svgs[5]).toContain('#156082');
		expect(result.svgs.join('')).toContain('stroke="#D9D9D9"');
		// The same deck gives the same files, whatever was drawn before it.
		expect((await exportDeckSvg(data)).svgs).toEqual(result.svgs);
	});

	it('exports the chosen slides and reports slide numbers from the deck', async () => {
		const slide = (hidden: boolean): PptxSlide =>
			({
				id: 's',
				rId: 'r',
				slideNumber: 1,
				hidden,
				elements: [shape({ shapeStyle: { shape3d: {} } })],
			}) as unknown as PptxSlide;
		const data = { ...deck([]), slides: [slide(false), slide(true), slide(false)] } as PptxData;
		expect((await exportDeckSvg(data)).slideIndices).toEqual([0, 2]);
		expect(await exportDeckSvg(data, { slideIndices: [1] })).toMatchObject({ svgs: [] });
		const all = await exportDeckSvg(data, { includeHidden: true });
		expect(all.warnings).toEqual([
			{ message: '3-D formatting is drawn flat.', kind: 'approximated', slides: [1, 2, 3] },
		]);
	});

	it('fills a shape with its picture and leaves out one the file does not hold', async () => {
		const picture = (fillImageUrl: string) =>
			shape({ shapeType: 'ellipse', shapeStyle: { fillMode: 'image', fillImageUrl } });
		const own = await draw(picture(PNG));
		expect(own.svg).toContain(`href="${PNG}"`);
		expect(own.svg).toMatch(/<clipPath id="picture-fill-0-0"><path d="M/u);
		expect(own.warnings).toEqual([]);
		const linked = await draw(picture('https://pptx.test/a.png'));
		expect(linked.svg).not.toContain('pptx.test');
		expect(linked.warnings).toEqual([
			'A picture outside the presentation file was left out.',
			'A picture fill was left out.',
		]);
	});

	it('draws a picture border and an SVG picture that has no bitmap copy', async () => {
		const svgData = 'data:image/svg+xml;base64,PHN2Zy8+';
		const { svg, all, warnings } = await draw({
			...box,
			type: 'picture',
			svgData,
			shapeStyle: { strokeColor: '#FF0000', strokeWidth: 3 },
		});
		expect(svg).toContain(svgData);
		expect(all('rect').some((node) => node.getAttribute('stroke') === '#FF0000')).toBe(true);
		expect(warnings).toEqual([]);
	});

	it('sets an equation in its line, in its own size and colour', async () => {
		const run = (text: string) => ({
			'a:rPr': { '@_sz': '3600', 'a:solidFill': { 'a:srgbClr': { '@_val': 'FEFEFE' } } },
			'm:t': text,
		});
		const { svg, warnings } = await draw(
			shape({
				text: 'Given [Equation]',
				textSegments: [
					{ text: 'Given ', style: {} },
					{ text: '[Equation]', style: {}, equationXml: { 'm:oMath': { 'm:r': run('x') } } },
				],
			}),
		);
		expect(svg).not.toContain('[Equation]');
		expect(svg).toMatch(/<g transform="translate\([\d.]+ [\d.]+\)" color="#FEFEFE"><svg /u);
		expect(svg).toContain('font-size="48"');
		expect(warnings).toEqual([]);
	});

	it('keeps the stand-in text of an equation it cannot draw, and says so', async () => {
		const { svg, warnings } = await draw(
			shape({
				text: '[Equation]',
				textSegments: [{ text: '[Equation]', style: {}, equationXml: { 'm:oMath': {} } }],
			}),
		);
		expect(svg).toContain('[Equation]');
		expect(warnings).toEqual(['An equation could not be drawn.']);
	});

	it('raises superscripts, returns to the baseline and draws the line styles', async () => {
		const { all, svg } = await draw(
			shape({
				text: 'x2y',
				textSegments: [
					{ text: 'x', style: { fontSize: 20 } },
					{ text: '2', style: { fontSize: 20, baseline: 30_000 } },
					{
						text: 'y',
						style: {
							fontSize: 20,
							underline: true,
							underlineStyle: 'wavy',
							underlineColor: '#00FF00',
							highlightColor: '#FFFF00',
						},
					},
				],
			}),
		);
		const spans = all('tspan');
		expect(spans.map((span) => span.getAttribute('dy'))).toEqual([null, '-6', '6']);
		expect(spans[1]?.getAttribute('font-size')).toBe('13');
		expect(svg).toContain('text-decoration-style:wavy;text-decoration-color:#00FF00');
		expect(all('rect').some((node) => node.getAttribute('fill') === '#FFFF00')).toBe(true);
	});

	it('keeps a bullet beside centred text', async () => {
		const style = { align: 'center' as const };
		const { all } = await draw(
			shape({
				text: '• Yes',
				textStyle: style,
				paragraphIndents: [{ marginLeft: 20, indent: -20 }],
				textSegments: [
					{ text: '• ', style, bulletInfo: { char: '•' } },
					{ text: 'Yes', style },
				],
			}),
		);
		const x = all('text').map((node) => Number(node.getAttribute('x')));
		// Not at the left inset (9.6), but a little left of the middle.
		expect(x[0]).toBeGreaterThan(50);
		expect(x[0]).toBeLessThan(x[1] ?? 0);
	});

	it('gives right-to-left lines their direction', async () => {
		const rtl = { rtl: true, align: 'right' as const };
		const { all } = await draw(
			shape({ text: 'שלום.', textStyle: rtl, textSegments: [{ text: 'שלום.', style: rtl }] }),
		);
		const text = all('text')[0];
		expect(text?.getAttribute('direction')).toBe('rtl');
		// The start of a right-to-left line is its right end.
		expect([text?.getAttribute('text-anchor'), Number(text?.getAttribute('x')) > 100]).toEqual([
			'start',
			true,
		]);
	});

	it('wraps Chinese text at the box instead of running over it', async () => {
		const text = '一年的工作已悄然结束，公司人力资源部进一步开展了一系列工作。';
		const { all } = await draw(
			shape({
				text,
				textStyle: { fontSize: 20 },
				textSegments: [{ text, style: { fontSize: 20 } }],
			}),
		);
		const lines = all('text').map((node) => node.textContent ?? '');
		expect(lines.join('')).toBe(text);
		expect(lines.length).toBeGreaterThan(2);
		for (const line of lines) {
			expect(line.length).toBeLessThanOrEqual(9);
			expect(line).not.toMatch(/^[，。]/u);
		}
	});

	it('paints cell gradients, diagonals and a table background, without an invented grid', async () => {
		const { all, svg } = await draw({
			...box,
			type: 'table',
			tableData: {
				columnWidths: [0.5, 0.5],
				tableFill: { schemeColor: '', color: '#123456' },
				rows: [
					{
						height: 50,
						cells: [
							{
								text: 'A',
								style: {
									fillMode: 'gradient',
									gradientFillStops: [
										{ color: '#FF0000', position: 0 },
										{ color: '#0000FF', position: 100 },
									],
									borderDiagDownColor: '#00FF00',
									borderDiagDownWidth: 2,
								},
							},
							{ text: 'B' },
						],
					},
				],
			},
		});
		expect(svg).toMatch(/<rect width="200" height="50" fill="#123456"/u);
		expect(svg).toMatch(/<rect x="0" y="0" width="100" height="50" fill="url\(#grad_0_1\)"/u);
		expect(svg).not.toContain('#CCCCCC');
		expect(all('line').map((node) => node.getAttribute('stroke'))).toEqual(['#00FF00']);
	});

	it('leaves out an object it cannot draw and keeps the others', async () => {
		const broken = { ...box, type: 'ink', inkPaths: null };
		const { svg, warnings } = await draw(broken, shape({ text: 'Still here' }));
		expect(svg).toContain('Still here');
		expect(warnings).toEqual(['An object could not be drawn and was left out.']);
	});

	it('says when a chart falls back to the simple drawing', async () => {
		const { warnings } = await draw({ ...box, type: 'chart', chartData: { chartType: 'unknown' } });
		expect(warnings).toContain('A chart is drawn in a simplified form.');
	});
});
