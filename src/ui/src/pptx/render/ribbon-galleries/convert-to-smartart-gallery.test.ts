import type { PptxElement } from 'ooxml-core/pptx';
import { beforeAll, describe, expect, it } from 'vitest';

import { loadOnDemand } from '../../on-demand-loader';
import { preloadSmartArtBuiltinLayouts, smartArtBuiltinLayouts } from '../smartart-builtin-layouts';
import { canConvertToSmartArt, MAX_SMARTART_PARAGRAPHS } from './convert-to-smartart-gallery';
import { applyRibbonGalleryItem, buildRibbonGallery } from './gallery-registry';

const BLOCKS = 'urn:microsoft.com/office/officeart/2005/8/layout/default';

const box = (extra: object = {}): PptxElement =>
	({
		id: 't1',
		type: 'text',
		x: 20,
		y: 30,
		width: 400,
		height: 200,
		textSegments: [
			{ text: 'Plan', style: {} },
			{ text: '\n', style: {}, isParagraphBreak: true },
			{ text: 'Scope', style: {}, paragraphLevel: 1 },
			{ text: '\n', style: {}, isParagraphBreak: true },
			{ text: 'Build', style: {}, paragraphLevel: 0 },
		],
		...extra,
	}) as PptxElement;

beforeAll(async () => {
	await loadOnDemand();
	await preloadSmartArtBuiltinLayouts();
}, 120_000);

describe('Convert to SmartArt', () => {
	it('is available for unlocked text only', () => {
		expect(canConvertToSmartArt(box())).toBe(true);
		expect(canConvertToSmartArt(null)).toBe(false);
		expect(canConvertToSmartArt(box({ textSegments: [{ text: ' ', style: {} }] }))).toBe(false);
		expect(canConvertToSmartArt(box({ locks: { noChangeShapeType: true } }))).toBe(false);
		expect(canConvertToSmartArt({ ...box(), type: 'table' } as PptxElement)).toBe(false);
		expect(buildRibbonGallery('convertToSmartArt', { element: null }).disabled).toBe(true);
	});

	it('refuses equations and too many paragraphs', () => {
		const lines = (count: number) =>
			box({
				textSegments: Array.from({ length: count * 2 - 1 }, (_, index) =>
					index % 2 ? { text: '\n', style: {}, isParagraphBreak: true } : { text: 'x', style: {} },
				),
			});
		expect(MAX_SMARTART_PARAGRAPHS).toBe(smartArtBuiltinLayouts()!.MAX_TEXT_SMARTART_NODES);
		expect(canConvertToSmartArt(lines(300))).toBe(true);
		expect(canConvertToSmartArt(lines(301))).toBe(false);
		const equation = { text: '[Equation]', style: {}, equationXml: { 'm:oMathPara': {} } };
		const withEquation = box({ textSegments: [{ text: 'Plan', style: {} }, equation] });
		expect(canConvertToSmartArt(withEquation)).toBe(false);
		expect(
			applyRibbonGalleryItem('convertToSmartArt', BLOCKS, { element: withEquation }),
		).toBeNull();
	});

	it('draws in the deck first accent with a plain fill, as PowerPoint does', () => {
		const result = applyRibbonGalleryItem('convertToSmartArt', BLOCKS, {
			element: box(),
			themeColorMap: { accent1: '#aa3300', lt1: '#ffffff' },
		});
		if (result?.kind !== 'replaceElement') throw new Error('expected a replacement');
		const [diagram] = result.elements;
		if (diagram?.type !== 'smartArt') throw new Error('expected SmartArt');
		const data = diagram.smartArtData!;
		expect(data.builtinColorsXml).toContain('colors/accent1_2');
		expect(data.builtinQuickStyleXml).toContain('quickstyle/simple1');
		const fills = data.drawingShapes!.filter((shape) => shape.text).map((shape) => shape.fillColor);
		expect(fills.length).toBeGreaterThan(0);
		expect(new Set(fills.map((fill) => fill?.toLowerCase()))).toEqual(new Set(['#aa3300']));
	});

	it.each([
		['urn:microsoft.com/office/officeart/2005/8/layout/vList2', 200, 40],
		['urn:microsoft.com/office/officeart/2005/8/layout/hProcess10', 600, 73],
		['urn:microsoft.com/office/officeart/2005/8/layout/hList7', 600, 73],
	])('keeps %s inside a %d x %d text box', (layout, width, height) => {
		const result = applyRibbonGalleryItem('convertToSmartArt', layout, {
			element: box({ width, height }),
		});
		if (result?.kind !== 'replaceElement') throw new Error('expected a replacement');
		const [diagram] = result.elements;
		if (diagram?.type !== 'smartArt') throw new Error('expected SmartArt');
		for (const shape of diagram.smartArtData!.drawingShapes!) {
			expect(shape.x).toBeGreaterThanOrEqual(-3);
			expect(shape.y).toBeGreaterThanOrEqual(-3);
			expect(shape.x + shape.width).toBeLessThanOrEqual(width + 3);
			expect(shape.y + shape.height).toBeLessThanOrEqual(height + 3);
		}
	});

	it('keeps the links of the words in the diagram and its drawing', () => {
		const element = box({
			textSegments: [
				{ text: 'See ', style: {} },
				{ text: 'docs', style: { hyperlink: 'https://example.com/', hyperlinkRId: 'rId3' } },
			],
		});
		const result = applyRibbonGalleryItem('convertToSmartArt', BLOCKS, { element });
		if (result?.kind !== 'replaceElement') throw new Error('expected a replacement');
		const [diagram] = result.elements;
		if (diagram?.type !== 'smartArt') throw new Error('expected SmartArt');
		const drawn = diagram.smartArtData!.drawingShapes!.find((shape) => shape.text === 'See docs');
		expect(drawn?.textSegments?.at(-1)?.style).toMatchObject({
			hyperlink: 'https://example.com/',
		});
		expect(drawn?.textSegments?.at(-1)?.style.hyperlinkRId).toBeUndefined();
	});

	it('replaces the text box with a drawn diagram of its paragraphs, in place', () => {
		const result = applyRibbonGalleryItem('convertToSmartArt', BLOCKS, { element: box() });
		if (result?.kind !== 'replaceElement') throw new Error('expected a replacement');
		expect(result.elementId).toBe('t1');
		const [diagram] = result.elements;
		if (diagram?.type !== 'smartArt') throw new Error('expected SmartArt');
		expect(diagram).toMatchObject({ x: 20, y: 30, width: 400, height: 200 });
		const nodes = diagram.smartArtData!.nodes;
		expect(nodes.map((node) => node.text)).toEqual(['Plan', 'Scope', 'Build']);
		expect(nodes[1]!.parentId).toBe(nodes[0]!.id);
		expect(diagram.smartArtData!.builtinLayoutId).toBe(BLOCKS);
		expect(diagram.smartArtData!.drawingShapes?.length).toBeGreaterThan(0);
	});

	it('keeps the bold and coloured words, but not the colour of the whole box', () => {
		const element = box({
			textStyle: { color: '#000000' },
			textSegments: [
				{ text: 'Plan ', style: { color: '#000000' } },
				{ text: 'now', style: { color: '#c00000', bold: true } },
			],
		});
		const result = applyRibbonGalleryItem('convertToSmartArt', BLOCKS, { element });
		if (result?.kind !== 'replaceElement') throw new Error('expected a replacement');
		const [diagram] = result.elements;
		if (diagram?.type !== 'smartArt') throw new Error('expected SmartArt');
		const [node] = diagram.smartArtData!.nodes;
		expect(
			node!.paragraphs![0]!.items.map((item) => (item.kind === 'run' ? item.run.style : item)),
		).toEqual([{}, { bold: true, color: '#c00000' }]);
		const drawn = diagram.smartArtData!.drawingShapes!.find((shape) => shape.text === 'Plan now');
		expect(drawn?.textSegments?.at(-1)?.style).toMatchObject({ bold: true, color: '#c00000' });
	});

	it('does nothing for an unknown layout or a locked text box', () => {
		expect(applyRibbonGalleryItem('convertToSmartArt', 'urn:nope', { element: box() })).toBeNull();
		expect(
			applyRibbonGalleryItem('convertToSmartArt', BLOCKS, {
				element: box({ locks: { noChangeShapeType: true } }),
			}),
		).toBeNull();
	});
});
