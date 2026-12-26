import type { PptxElement, PptxSmartArtData } from 'ooxml-core/pptx';
import { beforeAll, describe, expect, it } from 'vitest';

import { preloadSmartArtBuiltinLayouts } from '../smartart-builtin-layouts';
import { resolvePalette } from '../smartart-drawing';
import { computeSmartArtElementLayout } from '../smartart-layout';
import { applyRibbonGalleryItem, buildRibbonGallery } from './gallery-registry';
import { smartArtLayoutElementPatch } from './smartart-gallery-patch';

/** A SmartArt whose cached drawing is present, so a layout change has shapes to rebuild. */
const smartArt = {
	id: 'sa1',
	type: 'smartArt',
	x: 0,
	y: 0,
	width: 867,
	height: 533,
	smartArtData: {
		layout: 'basicBlockList',
		resolvedLayoutType: 'list',
		nodes: [
			{ id: 'n1', text: 'Node One' },
			{ id: 'n2', text: 'Node Two', parentId: 'n1' },
			{ id: 'n3', text: 'Node Three', parentId: 'n1' },
		],
		connections: [],
		drawingShapes: [{ id: 'old', shapeType: 'rect', x: 0, y: 0, width: 10, height: 10 }],
	},
} as unknown as PptxElement;
const ctx = { element: smartArt };

type Patch = { smartArtData: Record<string, unknown> & { drawingShapes?: { id: string }[] } };

/** What picking `itemId` in the gallery writes, once the viewer's layout switch gets to it. */
function pick(itemId: string, element: PptxElement = smartArt) {
	const result = applyRibbonGalleryItem('smartArtLayouts', itemId, { element });
	expect(result).toEqual({ kind: 'smartArtLayout', elementId: element.id, layout: itemId });
	return smartArtLayoutElementPatch(element, itemId)?.patch as Patch | undefined;
}

describe('named SmartArt layouts in the Layouts gallery', () => {
	beforeAll(async () => {
		await preloadSmartArtBuiltinLayouts();
	});

	it("lists PowerPoint's built-in layouts under their categories once loaded", () => {
		const sections = buildRibbonGallery('smartArtLayouts', ctx).sections;
		const titles = sections.flatMap((section) => section.items.map((item) => item.label));
		expect(titles).toEqual(
			expect.arrayContaining(['Circle Relationship', 'Basic Timeline', 'Basic Bending Process']),
		);
		expect(sections.map((section) => section.id)).toEqual(
			expect.arrayContaining(['layouts', 'named-relationship', 'named-timeline']),
		);
	});

	it("applying one installs that layout's own definition and rebuilds the drawing", () => {
		const sections = buildRibbonGallery('smartArtLayouts', ctx).sections;
		const item = sections.flatMap((s) => s.items).find((i) => i.label === 'Circle Relationship');
		const data = pick(item!.id)!.smartArtData;
		expect(data.layoutDefinition).toMatchObject({ uniqueId: item!.id });
		expect(data.resolvedLayoutType).toBe('relationship');
		// the engine rebuilt the shapes: none of them is the stale placeholder
		expect(data.drawingShapes?.length).toBeGreaterThan(0);
		expect(data.drawingShapes?.some((shape) => shape.id === 'old')).toBe(false);
	});

	it('a category switch now applies that family’s real layout', () => {
		const data = pick('timeline')!.smartArtData;
		expect(data.resolvedLayoutType).toBe('timeline');
		expect(data.layoutDefinition).toBeDefined();
	});

	// The live interpreter places nothing for these three, so a new diagram went blank.
	it.each(['Vertical Box List', 'Vertical Bending Process', 'Text Cycle'])(
		'draws %s on a diagram that has no drawing yet',
		(label) => {
			const { drawingShapes: _, ...fresh } = (smartArt as unknown as Patch).smartArtData;
			const element = { ...smartArt, smartArtData: fresh } as unknown as PptxElement;
			const sections = buildRibbonGallery('smartArtLayouts', { element }).sections;
			const item = sections.flatMap(({ items }) => items).find((i) => i.label === label);
			const data = pick(item!.id, element)!.smartArtData;
			expect(data.drawingShapes?.length).toBeGreaterThan(0);
			// Without the cached shapes there is still something to see.
			const live = data as unknown as PptxSmartArtData;
			const box = { width: 867, height: 533 };
			expect(
				computeSmartArtElementLayout(live, live.nodes, box, resolvePalette(live), 'flat', 'sa1')
					.nodes,
			).not.toHaveLength(0);
		},
	);

	it('an unknown layout id applies nothing', () => {
		expect(pick('urn:nope')).toBeUndefined();
	});
});
