// @vitest-environment jsdom
import { expect, it } from 'vitest';
import type { LayoutParagraphBox } from 'ooxml-core/docx/layout';
import { renderStoryBlocks } from './print-layout';

const paragraph = (blockId: string, extra: Partial<LayoutParagraphBox> = {}) => ({
	kind: 'paragraph' as const,
	blockId,
	yPx: 0,
	heightPx: 20,
	lines: [],
	...extra,
});

it('turns the text of a cell in a nested table inside its clipped box', () => {
	const [cell] = renderStoryBlocks(
		[
			paragraph('first', {
				xPx: 10,
				widthPx: 40,
				heightPx: 100,
				nested: true,
				turnedText: {
					rotation: { degrees: 270, xPx: 3, yPx: 97, lengthPx: 94, cellHeightPx: 100 },
					boxes: [paragraph('first'), paragraph('second', { yPx: 20 })],
				},
			}),
		],
		{ pictureUrl: undefined, model: undefined },
		300,
	);
	expect(cell!.style).toMatchObject({ left: '10px', width: '40px', overflow: 'hidden' });
	const turned = cell!.firstElementChild as HTMLElement;
	expect(turned.style).toMatchObject({ left: '3px', top: '97px', width: '94px' });
	expect(turned.style.transform).toBe('rotate(270deg)');
	expect(turned.querySelectorAll('.dve-print-block')).toHaveLength(2);
});
