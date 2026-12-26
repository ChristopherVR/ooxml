/**
 * Regression: a structural SmartArt edit (Enter / Backspace in the text pane) clears the drawing
 * shapes, and the rebuild every binding runs must keep the picture fills of a picture layout
 * instead of falling back to the algorithmic engine, which drops every image.
 */
import { readFileSync } from 'node:fs';

import { PptxHandler, addSmartArtNode } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { withNativePictureLayout } from '../../../../core/diagram/test-support/picture-layout';
import { rebuildDrawingShapesIfCleared } from './smartart-reflow-to-shapes';
import { reflowSmartArtData } from './smartart-reflow-element';
import { applySmartArtTextPaneRequest } from './smartart-text-pane-model';
import type { SmartArtTextPaneRequest } from './smartart-text-pane-model';

/** The picture diagram of a gallery deck, as the viewer loads it. */
async function pictureDiagram(layout: string) {
	const original = readFileSync(
		new URL(
			`../../../../core/pptx/__tests__/fixtures/smartart-gallery/${layout}.pptx`,
			import.meta.url,
		),
	);
	const { slides } = await new PptxHandler().load(
		await withNativePictureLayout(original, 'ppt', layout),
	);
	const element = slides[0]!.elements.find((item) => item.type === 'smartArt');
	if (element?.type !== 'smartArt' || !element.smartArtData) {
		throw new Error('Missing SmartArt');
	}
	return { element, data: element.smartArtData };
}

describe('rebuildDrawingShapesIfCleared - picture layouts', () => {
	it.each(['picture-accent-list--flat3', 'picture-grid--flat3'])(
		'keeps the image fills of %s after a node is added',
		async (layout) => {
			const { element, data } = await pictureDiagram(layout);
			const edited = addSmartArtNode(data, 'Fourth', data.nodes[0]!.id);
			expect(edited.drawingShapes ?? []).toHaveLength(0);
			const rebuilt = rebuildDrawingShapesIfCleared(
				{ ...edited, drawingShapes: [] },
				edited.layout,
				[],
				'flat',
				element.id,
				{ width: element.width, height: element.height },
			);
			expect(rebuilt.drawingShapes?.filter((shape) => shape.fillImageUrl)).toHaveLength(3);
			const captions = (rebuilt.drawingShapes ?? []).map((shape) => shape.text).filter(Boolean);
			expect(captions).toEqual(expect.arrayContaining(['Alpha', 'Gamma', 'Fourth']));
		},
	);

	// The pane applies a request to its own last edit when the host has not rebuilt that one yet.
	const second: [string, (added: string, first: string) => SmartArtTextPaneRequest][] = [
		['remove', (id) => ({ kind: 'remove', id })],
		['add', (id) => ({ kind: 'add', id })],
		['addChild', (id) => ({ kind: 'addChild', id })],
		['demote', (id) => ({ kind: 'demote', id })],
		['move', (id) => ({ kind: 'move', id, direction: 1 })],
		['append', () => ({ kind: 'append' })],
		['text', (id) => ({ kind: 'text', id, text: 'Typed' })],
		['style', (_, first) => ({ kind: 'style', id: first, style: { bold: true } })],
	];
	it.each(second)('keeps the pictures when %s follows an add at once', async (_, request) => {
		const { element, data } = await pictureDiagram('picture-accent-list--flat3');
		const first = data.nodes[0]!.id;
		const added = applySmartArtTextPaneRequest(data, { kind: 'add', id: first }, 'Sub')!;
		const next = applySmartArtTextPaneRequest(
			added.data,
			request(added.focusNodeId!, first),
			'Sub',
		)!;
		const { drawingShapes } = reflowSmartArtData(next.data, element.id, {
			width: element.width,
			height: element.height,
		});
		expect(drawingShapes?.filter((shape) => shape.fillImageUrl)).toHaveLength(3);
	});
});
