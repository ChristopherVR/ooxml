import { describe, expect, it } from 'vitest';
import { drawingCopy, storyCopy } from './drawing-copy';
import { isDrawingObject } from './drawing-stories';
import type { InlineImage } from './inline-model';
import type { Block } from './model';
import type { ShapeSpec } from './shape-model';

const SHAPE: ShapeSpec = { preset: 'rect', editable: true };
const text = (...images: InlineImage[]): Block[] => [
	{
		type: 'paragraph',
		id: 'p',
		runs: [{ text: 'a' }, ...images.map((image) => ({ text: '', image }))],
	},
];
const image = (more: Partial<InlineImage> = {}): InlineImage => ({
	...{ relId: '', partName: '', contentType: '', widthPx: 1, heightPx: 1 },
	unsupported: 'Shape',
	shape: SHAPE,
	...more,
});
const boxed = (...images: InlineImage[]) => image({ textBoxContent: { blocks: text(...images) } });
const group = (...members: Partial<InlineImage>[]): InlineImage =>
	image({
		shape: {
			...SHAPE,
			groupChildren: members.map((member) => ({
				...{ xPx: 0, yPx: 0, widthPx: 1, heightPx: 1 },
				...member,
			})) as NonNullable<ShapeSpec['groupChildren']>,
		},
	});

describe('a drawing that Word takes in the text only', () => {
	it.each([
		['a shape', image()],
		['a group', group(image())],
		['a shape with text', boxed()],
		['ink', image({ shape: undefined, ink: { strokes: [], width: 1, height: 1 } } as never)],
		[
			'VML artwork with text',
			image({ shape: { ...SHAPE, legacyVml: true }, textBoxContent: { blocks: text() } }),
		],
		['a place of a chain', image({ textBoxContent: { blocks: [], link: { id: 1, seq: 1 } } })],
		[
			'a box without text',
			image({ textBoxContent: { blocks: [{ type: 'paragraph', id: '', runs: [] }] } }),
		],
		['a text box that this editor makes', image({ textBoxEditable: true })],
		['a new shape', image({ shape: { ...SHAPE, text: [''] } })],
		['a group in a group', group(group(boxed()))],
	])('is %s', (_name, drawing) => {
		expect(isDrawingObject(drawing)).toBe(true);
	});

	it.each([
		['a picture', image({ shape: undefined, partName: 'word/media/p.png' } as never)],
		['SmartArt', image({ shape: undefined, unsupported: 'SmartArt' } as never)],
		['VML artwork', image({ shape: { ...SHAPE, legacyVml: true } })],
		['a locked canvas', image({ shape: { ...SHAPE, lockedCanvas: true } })],
	])('is not %s', (_name, drawing) => {
		expect(isDrawingObject(drawing)).toBe(false);
	});

	const options = { picture: (held: InlineImage) => held };

	it('is not copied with one in its text', () => {
		expect(drawingCopy(boxed(), 'c-', options)).toBeDefined();
		expect(drawingCopy(boxed(image()), 'c-', options)).toBeUndefined();
		expect(drawingCopy(boxed(boxed()), 'c-', options)).toBeUndefined();
		expect(drawingCopy(group(boxed(group(boxed()))), 'c-', options)).toBeUndefined();
	});

	it('is left out of a copied note, whose other drawings stay', () => {
		const picture = image({ shape: undefined, partName: 'word/media/p.png' } as never);
		let lost = 0;
		const [copy] = storyCopy(text(picture, image(), boxed()), 'n-', options, () => (lost += 1));
		expect(copy?.type === 'paragraph' && copy.runs.filter(({ image: held }) => held)).toHaveLength(
			1,
		);
		expect(lost).toBe(2);
	});
});
