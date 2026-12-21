import type { PptxElement } from 'ooxml-core/pptx';
import { beforeAll, describe, expect, it } from 'vitest';

import { preloadSmartArtBuiltinLayouts } from '../smartart-builtin-layouts';
import { canConvertToSmartArt } from './convert-to-smartart-gallery';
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
	await preloadSmartArtBuiltinLayouts();
});

describe('Convert to SmartArt', () => {
	it('is available for unlocked text only', () => {
		expect(canConvertToSmartArt(box())).toBe(true);
		expect(canConvertToSmartArt(null)).toBe(false);
		expect(canConvertToSmartArt(box({ textSegments: [{ text: ' ', style: {} }] }))).toBe(false);
		expect(canConvertToSmartArt(box({ locks: { noChangeShapeType: true } }))).toBe(false);
		expect(canConvertToSmartArt({ ...box(), type: 'table' } as PptxElement)).toBe(false);
		expect(buildRibbonGallery('convertToSmartArt', { element: null }).disabled).toBe(true);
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

	it('does nothing for an unknown layout or a locked text box', () => {
		expect(applyRibbonGalleryItem('convertToSmartArt', 'urn:nope', { element: box() })).toBeNull();
		expect(
			applyRibbonGalleryItem('convertToSmartArt', BLOCKS, {
				element: box({ locks: { noChangeShapeType: true } }),
			}),
		).toBeNull();
	});
});
