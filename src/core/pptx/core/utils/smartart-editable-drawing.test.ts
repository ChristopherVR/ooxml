import { describe, expect, it } from 'vitest';
import { findDiagramShapeIndex } from '../../../diagram';
import { PptxHandler } from '../PptxHandler';
import type { PptxSmartArtData, SmartArtPptxElement } from '../types';
import { editableSmartArtShapes } from './smartart-editable-drawing';

const nodes = ['Alpha', 'Beta', 'Gamma'].map((text, index) => ({ id: `n${index}`, text }));
const data: PptxSmartArtData = { nodes, resolvedLayoutType: 'process' };

describe('editableSmartArtShapes', () => {
	it('lays out a diagram without a drawing, with a shape for every node', () => {
		const shapes = editableSmartArtShapes(data, 640, 360);
		expect(shapes).toBe(editableSmartArtShapes(data, 640, 360));
		const indexes = nodes.map(({ id }) => findDiagramShapeIndex(shapes, nodes, id));
		expect(indexes.every((index) => index >= 0)).toBe(true);
		expect(new Set(indexes).size).toBe(3);
	});

	it('keeps the drawing it has, and makes none that a save could not keep', () => {
		const drawingShapes = [{ id: 's', shapeType: 'rect', x: 0, y: 0, width: 1, height: 1 }];
		expect(editableSmartArtShapes({ ...data, drawingShapes }, 640, 360)).toBe(drawingShapes);
		expect(editableSmartArtShapes({ ...data, dataRelId: 'rId2' }, 640, 360)).toEqual([]);
	});

	it('has an edited shape saved with a diagram inserted here', async () => {
		const { handler, createSlide } = await PptxHandler.create();
		const slide = createSlide('Blank').build();
		const element: SmartArtPptxElement = {
			id: 'diagram',
			type: 'smartArt',
			x: 0,
			y: 0,
			width: 400,
			height: 200,
			smartArtData: data,
		};
		slide.elements.push(element);
		const shapes = editableSmartArtShapes(element.smartArtData!, element.width, element.height);
		element.smartArtData = {
			...element.smartArtData!,
			drawingShapes: shapes.map((shape, index) =>
				index ? shape : { ...shape, shapeType: 'ellipse' },
			),
			drawingDirty: true,
		};
		const bytes = await handler.save([slide]);
		const { slides } = await new PptxHandler().load(bytes.buffer as ArrayBuffer);
		const saved = slides[0]!.elements.find(
			(item): item is SmartArtPptxElement => item.type === 'smartArt',
		)!;
		expect(saved.smartArtData?.drawingShapes?.map((shape) => shape.shapeType)).toContain('ellipse');
	});
});
