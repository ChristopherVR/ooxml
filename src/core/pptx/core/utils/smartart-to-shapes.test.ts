import { describe, expect, it } from 'vitest';

import { manageSmartArt } from '../../automation/tools/smartart-tools';
import type { ToolContext } from '../../automation/types';
import { PptxHandler } from '../PptxHandler';
import type {
	PptxElement,
	PptxElementWithText,
	PptxSmartArtDrawingShape,
	SmartArtPptxElement,
} from '../types';
import { smartArtElementsToDrawingShapes } from '../core/runtime/smartart-fabrication-drawing';
import { decomposeSmartArt } from './smartart-decompose';
import { convertSmartArtToShapes } from './smartart-to-shapes';

const BOUNDS = { x: 100, y: 50, width: 600, height: 320 };

const drawn = (
	text: string,
	box: { x: number; y: number; width: number; height: number; rotation?: number },
	over: Partial<PptxSmartArtDrawingShape> = {},
): PptxSmartArtDrawingShape => ({
	id: text || 'arrow',
	shapeType: 'rect',
	fillColor: '#4472C4',
	strokeColor: '#FFFFFF',
	strokeWidth: 1,
	fontSize: 16,
	fontColor: '#FFFFFF',
	text,
	...box,
	...over,
});
const frame = (x: number, y: number, width: number, height: number, rotation?: number) => ({
	textFrameX: x,
	textFrameY: y,
	textFrameWidth: width,
	textFrameHeight: height,
	...(rotation && { textFrameRotation: rotation }),
});

/** Turned with its shape, beside its shape, turned back to upright, and inside its shape. */
const SHAPES = [
	drawn(
		'Side',
		{ x: -110, y: 140, width: 260, height: 40, rotation: 270 },
		frame(-110, 140, 260, 40, 270),
	),
	drawn('Beside', { x: 60, y: 20, width: 40, height: 40 }, frame(110, 20, 200, 40)),
	drawn(
		'Panel',
		{ x: 300, y: 0, width: 80, height: 240, rotation: 90 },
		{ ...frame(220, 80, 240, 80), textInsetLeft: 6, textInsetTop: 4, textVerticalAnchor: 't' },
	),
	drawn('Inside', { x: 60, y: 200, width: 300, height: 100 }, frame(100, 210, 200, 80)),
];
const smartArt = (drawingShapes = SHAPES): SmartArtPptxElement =>
	({
		type: 'smartArt',
		id: 'sa',
		name: 'SmartArt',
		...BOUNDS,
		smartArtData: {
			nodes: SHAPES.map(({ text }) => ({ id: text!, text: text! })),
			drawingShapes,
		},
	}) as SmartArtPptxElement;

const words = (elements: readonly PptxElement[], text: string): PptxElementWithText =>
	elements.find(
		(element) => (element as PptxElementWithText).text?.trim() === text,
	) as PptxElementWithText;

function expectLabels(elements: readonly PptxElement[]): void {
	const side = words(elements, 'Side');
	expect([side.type, side.x, side.y, side.width, side.height]).toEqual([
		'shape',
		-10,
		190,
		260,
		40,
	]);
	expect(side.rotation).toBeCloseTo(270, 3);
	expect(side.textStyle).toMatchObject({ bodyInsetLeft: 0, bodyInsetTop: 0 });

	const beside = words(elements, 'Beside');
	expect([beside.type, beside.x, beside.y, beside.width]).toEqual(['text', 210, 70, 200]);
	expect(beside.rotation ?? 0).toBe(0);

	const panel = words(elements, 'Panel');
	expect([panel.type, panel.x, panel.y, panel.width, panel.height]).toEqual([
		'text',
		320,
		130,
		240,
		80,
	]);
	expect(panel.rotation ?? 0).toBe(0);
	expect(panel.textStyle).toMatchObject({ bodyInsetLeft: 6, bodyInsetTop: 4, vAlign: 'top' });

	const inside = words(elements, 'Inside');
	expect(inside.type).toBe('shape');
	expect(inside.textStyle).toMatchObject({
		bodyInsetLeft: 40,
		bodyInsetTop: 10,
		bodyInsetRight: 60,
		bodyInsetBottom: 10,
	});

	// The shapes whose words moved out are still there, without words and right below them.
	const at = (text: string) => elements.indexOf(words(elements, text));
	for (const text of ['Beside', 'Panel']) {
		const shape = elements[at(text) - 1] as PptxElementWithText;
		expect(shape.type).toBe('shape');
		expect(shape.text?.trim() ?? '').toBe('');
	}
	expect(elements[at('Panel') - 1]!.rotation).toBeCloseTo(90, 3);
	expect(elements).toHaveLength(6);
}

async function reload(elements: PptxElement[]): Promise<PptxElement[]> {
	const { handler, createSlide } = await PptxHandler.create({ title: 'Shapes' });
	const slide = createSlide('Blank').build();
	slide.elements.push(...elements);
	const bytes = await handler.save([slide]);
	const loaded = await new PptxHandler().load(bytes.slice().buffer as ArrayBuffer);
	return loaded.slides[0]!.elements;
}

describe('SmartArt converted to shapes', () => {
	it('keeps the rectangle and the turn of every label, before and after a save', async () => {
		const elements = convertSmartArtToShapes(smartArt().smartArtData!, BOUNDS)!;
		expectLabels(elements);
		expectLabels(await reload(elements));
	});

	it('does the same through the automation tool', async () => {
		const { createSlide } = await PptxHandler.create({ title: 'Tool' });
		const slide = createSlide('Blank').build();
		slide.elements.push(smartArt());
		const context = { pptxData: { slides: [slide] } } as unknown as ToolContext;
		const { result } = manageSmartArt(context, {
			slideIndex: 0,
			elementId: 'sa',
			action: 'decompose',
		});
		expect(result.decomposedCount).toBe(6);
		expectLabels(slide.elements);
	});

	it('saves an unfilled label as a text box without a fill or an outline', async () => {
		const label = drawn(
			'Words',
			{ x: 10, y: 10, width: 40, height: 200 },
			frame(-40, 90, 140, 40, 90),
		);
		const elements = convertSmartArtToShapes(
			smartArt([{ ...label, fillNone: true, fillColor: undefined, strokeColor: undefined }])
				.smartArtData!,
			BOUNDS,
		)!;
		expect(elements).toHaveLength(1);
		const [saved] = await reload(elements);
		expect([saved!.type, saved!.x, saved!.y, saved!.width]).toEqual(['text', 60, 140, 140]);
		expect(saved!.rotation).toBeCloseTo(90, 3);
		const style = (saved as PptxElementWithText & { shapeStyle?: { fillMode?: string } })
			.shapeStyle;
		expect(style?.fillMode ?? 'none').toBe('none');
	});

	it('keeps words without a frame of their own upright in a turned shape', () => {
		const [shape] = convertSmartArtToShapes(
			smartArt([drawn('Tier', { x: 0, y: 0, width: 200, height: 60, rotation: 180 })])
				.smartArtData!,
			BOUNDS,
		)! as PptxElementWithText[];
		expect(shape).toMatchObject({ rotation: 180, textStyle: { upright: true } });
	});

	it('keeps the frame when a cached drawing is projected back to drawing shapes', () => {
		const shapes = smartArtElementsToDrawingShapes(
			decomposeSmartArt(smartArt().smartArtData!, { ...BOUNDS, x: 0, y: 0 }),
		);
		expect(shapes[0]).toMatchObject(frame(-110, 140, 260, 40, 270));
		expect(shapes[2]).toMatchObject({ ...frame(220, 80, 240, 80), textInsetLeft: 6 });
		expect(shapes[2]!.textFrameRotation).toBeUndefined();
	});
});
