import type { PptxElement } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { inlineEditorStyle } from './inline-editor-style';

describe('inlineEditorStyle', () => {
	it.each([false, true])('lies on the shape being edited (rich: %s)', (rich) => {
		const element = {
			id: 'title',
			type: 'text',
			x: 40,
			y: 60,
			width: 300,
			height: 80,
			text: 'Title',
			textStyle: { fontSize: 24 },
		} as PptxElement;
		// The style of the shape's text is `relative`, which would move the editor off the shape.
		expect(inlineEditorStyle(element, rich)).toMatchObject({
			position: 'absolute',
			left: '40px',
			top: '60px',
			width: '300px',
			height: '80px',
		});
	});
});
