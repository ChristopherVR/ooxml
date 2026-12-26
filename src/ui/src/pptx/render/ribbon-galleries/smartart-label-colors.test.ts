/** The colours of SmartArt panels after a pick in the galleries, in a deck with a dark light colour. */
import type { PptxElement, PptxSmartArtData } from 'ooxml-core/pptx';
import { beforeAll, describe, expect, it } from 'vitest';

import { loadOnDemand } from '../../on-demand-loader';
import { preloadSmartArtBuiltinLayouts } from '../smartart-builtin-layouts';
import { applyRibbonGalleryItem, buildRibbonGallery } from './gallery-registry';
import { smartArtLayoutElementPatch, switchSmartArtLayoutData } from './smartart-gallery-patch';

const themeColorMap = { accent4: '#AA5500', lt1: '#1E1E1E', dk1: '#F0F0F0', tx1: '#F0F0F0' };
const frame = { x: 0, y: 0, width: 640, height: 360 };
const text = {
	id: 't1',
	type: 'text',
	...frame,
	textSegments: [
		{ text: 'Item', style: {} },
		{ text: '\n', style: {}, isParagraphBreak: true },
		{ text: 'Detail', style: {}, paragraphLevel: 1 },
	],
} as PptxElement;
/** A diagram as the insert dialogs make it, with nothing known of the theme. */
const inserted = {
	id: 'sa1',
	type: 'smartArt',
	...frame,
	smartArtData: {
		layout: 'basicBlockList',
		resolvedLayoutType: 'list',
		nodes: [
			{ id: 'n1', text: 'Item' },
			{ id: 'n2', text: 'Detail', parentId: 'n1' },
		],
		connections: [],
	},
} as unknown as PptxElement;

let boxList = '';
const panel = (data: PptxSmartArtData) =>
	data.drawingShapes?.find(({ styleLabel }) => styleLabel === 'conFgAcc1');

function pick(gallery: 'smartArtLayouts' | 'smartArtColors', id: string, element: PptxElement) {
	const applied = applyRibbonGalleryItem(gallery, id, { element, themeColorMap });
	const result =
		applied?.kind === 'smartArtLayout'
			? smartArtLayoutElementPatch(element, applied.layout, themeColorMap)
			: applied?.kind === 'element' && applied;
	if (!result) throw new Error('expected a patch');
	return (result.patch as { smartArtData: PptxSmartArtData }).smartArtData;
}

beforeAll(async () => {
	await loadOnDemand();
	await preloadSmartArtBuiltinLayouts();
	const sections = buildRibbonGallery('smartArtLayouts', { element: inserted }).sections;
	boxList = sections.flatMap(({ items }) => items).find((i) => i.label === 'Vertical Box List')!.id;
}, 120_000);

describe('SmartArt panels in a deck whose light colour is dark', () => {
	it('are in that colour after a layout pick', () => {
		expect(panel(pick('smartArtLayouts', boxList, inserted))?.fillColor).toBe('#1E1E1E');
	});

	it('know that colour after a layout switch in the Format pane, and keep one of their own', () => {
		const { smartArtData } = inserted as { smartArtData: PptxSmartArtData };
		const light = (data: PptxSmartArtData, theme?: Record<string, string>) =>
			switchSmartArtLayoutData(data, 'cycle', theme).themeLightColor;
		expect(light(smartArtData, themeColorMap)).toBe('#1E1E1E');
		expect(light({ ...smartArtData, themeLightColor: '#ABCDEF' }, themeColorMap)).toBe('#ABCDEF');
		expect(light(smartArtData)).toBeUndefined();
	});

	it('are in that colour after text is converted', () => {
		const result = applyRibbonGalleryItem('convertToSmartArt', boxList, {
			element: text,
			themeColorMap,
		});
		if (result?.kind !== 'replaceElement') throw new Error('expected a replacement');
		const [diagram] = result.elements;
		if (diagram?.type !== 'smartArt') throw new Error('expected SmartArt');
		expect(panel(diagram.smartArtData!)?.fillColor).toBe('#1E1E1E');
	});

	it('take the outline of a picked colour definition, not of the one before it', () => {
		const smartArtData: PptxSmartArtData = {
			...pick('smartArtLayouts', boxList, inserted),
			colorTransform: {
				fillColors: ['#123456'],
				lineColors: [],
				roleColors: {
					node1: { fill: ['#123456'], line: [] },
					conFgAcc1: { fill: ['#FFFFFF'], line: ['#123456'] },
				},
			},
		};
		const recoloured = pick('smartArtColors', 'accent4_2', { ...inserted, smartArtData });
		expect(recoloured.colorTransform?.roleColors?.conFgAcc1).toEqual({
			fill: ['#1E1E1E'],
			line: ['#AA5500'],
			textFill: ['#F0F0F0'],
		});
		// The next layout pick draws the panel anew.
		const redrawn = pick('smartArtLayouts', boxList, { ...inserted, smartArtData: recoloured });
		expect(panel(redrawn)).toMatchObject({ fillColor: '#1E1E1E', strokeColor: '#AA5500' });
	});
});
