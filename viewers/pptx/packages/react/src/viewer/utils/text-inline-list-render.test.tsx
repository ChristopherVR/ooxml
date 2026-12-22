// @vitest-environment jsdom
import { createInlineListSeed } from 'ooxml-ui/pptx';
import type { PptxElement } from 'pptx-viewer-core';
import { renderToStaticMarkup } from 'react-dom/server';
import { expect, it } from 'vitest';

import { renderTextSegments } from './text-paragraph-render';

it('gives an empty run a line only where its paragraph has none, as the other bindings do', () => {
	const element = {
		type: 'text',
		id: 't1',
		x: 0,
		y: 0,
		width: 100,
		height: 50,
		textSegments: [
			{ text: 'One', style: {}, bulletInfo: { char: '•' } },
			{ text: '', style: {} },
			{ text: '\n', style: {}, isParagraphBreak: true },
			{ text: 'Two', style: {} },
			{ text: '\n', style: {}, isLineBreak: true },
			{ text: '', style: {} },
		],
	} as PptxElement;
	const seed = createInlineListSeed(element);
	const none = undefined;
	const container = document.createElement('div');
	container.innerHTML = renderToStaticMarkup(
		renderTextSegments(element, '#000', none, none, none, none, none, none, none, none, seed),
	);
	const [first, second] = seed!.paragraphs.map(({ token }) =>
		container.querySelector(`[data-pptx-list-paragraph="${token}"]`)!,
	);
	expect(first!.querySelectorAll('br')).toHaveLength(0);
	expect(second!.querySelectorAll('br')).toHaveLength(2);
	expect(second!.querySelectorAll('[data-pptx-empty-run]')).toHaveLength(1);
});
