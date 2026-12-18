// @vitest-environment jsdom
/** Colour shades of the Format pane against the list editor the text is being typed in. */
import type { TextPptxElement } from 'ooxml-core/pptx';
import { expect, it, vi } from 'vitest';

import { attachInlineListController } from './inline-list-controller';
import { initializeInlineListDom } from './inline-list-dom';
import { createInlineListSeed } from './inline-list-seed';
import { createLiveColorInput } from './live-color-input';

const element: TextPptxElement = {
	id: 'list',
	type: 'text',
	x: 0,
	y: 0,
	width: 100,
	height: 100,
	text: 'Item',
	textSegments: [{ text: 'Item', style: {}, bulletInfo: { char: '•' } }],
};

it('leaves the text of an open list editor alone until the pick settles', () => {
	const surface = document.createElement('div');
	surface.dataset.inlineEditor = '';
	document.body.append(surface);
	const seed = createInlineListSeed(element)!;
	initializeInlineListDom(surface, seed);
	const controller = attachInlineListController(surface, seed);
	const preview = vi.fn();
	const commit = vi.fn();
	const input = (kind: 'textStyle' | 'shapeStyle') =>
		createLiveColorInput({
			read: () => ({ key: 'list', color: '#000000', value: element as object }),
			patch: (_value, hex) => ({ [kind]: { color: hex } }),
			lookup: () => element,
			preview,
			commit,
			remember: () => {},
		});

	const text = input('textStyle');
	text.input('#ff00ff');
	text.change('#ff00ff');
	expect(preview).not.toHaveBeenCalled();
	expect(commit).toHaveBeenCalledOnce();

	input('shapeStyle').input('#ff00ff');
	expect(preview).toHaveBeenCalledOnce();

	controller.dispose();
	surface.remove();
	input('textStyle').input('#ff00ff');
	expect(preview).toHaveBeenCalledTimes(2);
});
