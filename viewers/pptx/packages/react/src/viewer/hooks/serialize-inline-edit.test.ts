import type { PptxElement, PptxSlide } from 'pptx-viewer-core';
import { expect, it } from 'vitest';

import { overlayPendingInlineEdit } from './serialize-inline-edit';

it('saves text still being typed with the indents of its paragraphs', () => {
	const levels = [{ marginLeft: 10 }, { marginLeft: 50 }];
	const element = {
		type: 'text',
		id: 't1',
		x: 0,
		y: 0,
		width: 100,
		height: 50,
		text: 'One\nTwo',
		textSegments: [
			{ text: 'One', style: {} },
			{ text: '\n', style: {}, isParagraphBreak: true },
			{ text: 'Two', style: {} },
		],
		paragraphIndents: levels,
	} as PptxElement;
	const slides = [{ id: 's1', rId: 'r1', slideNumber: 1, elements: [element] }] as PptxSlide[];
	const document = {
		slides,
		templateElementsBySlideId: {},
		activeSlideIndex: 0,
	} as unknown as Parameters<typeof overlayPendingInlineEdit>[0];
	const saved = overlayPendingInlineEdit(document, 't1', 'One\nNew\nTwo');
	expect(saved.slides[0]!.elements[0]).toMatchObject({
		paragraphIndents: [levels[0], levels[0], levels[1]],
	});
});
