// @vitest-environment jsdom
import type { PptxElement } from 'ooxml-core/pptx';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { deferWhileComposing, followComposition } from './inline-composition';
import { attachInlineListController } from './inline-list-controller';
import type { InlineListController } from './inline-list-controller';
import { initializeInlineListDom } from './inline-list-dom';
import { createInlineListSeed } from './inline-list-seed';

let controller: InlineListController | undefined;

/** A list editor whose editable root is the surface itself, or the element inside it. */
function openList(nested: boolean): HTMLElement {
	const surface = document.createElement('div');
	surface.dataset.inlineEditor = '';
	document.body.append(surface);
	const root = nested ? surface.appendChild(document.createElement('div')) : surface;
	const seed = createInlineListSeed({
		type: 'text',
		id: 'box',
		x: 0,
		y: 0,
		width: 200,
		height: 80,
		text: 'Item',
		textSegments: [{ text: 'Item', style: {}, bulletInfo: { char: '•' } }],
	} as PptxElement)!;
	initializeInlineListDom(root, seed);
	controller = attachInlineListController(root, seed);
	return root;
}

/** Composition events go to the editable element: the surface, not an element inside it. */
const compose = (root: HTMLElement, type: string) =>
	root
		.closest('[data-inline-editor]')!
		.dispatchEvent(new CompositionEvent(type, { bubbles: true }));

afterEach(() => {
	controller?.dispose();
	controller = undefined;
	document.body.replaceChildren();
});

describe('a composition in a list editor', () => {
	it.each([true, false])('holds a format back until it ends (nested root: %s)', async (nested) => {
		const root = openList(nested);
		const kinds: string[] = [];
		const run = vi.fn(() => {
			kinds.push(controller!.read().kind);
		});
		expect(deferWhileComposing(() => 'box', run)).toBe(false);
		compose(root, 'compositionstart');
		expect(controller!.read().kind).toBe('unsupported');
		expect(deferWhileComposing(() => 'box', run)).toBe(true);
		compose(root, 'compositionend');
		expect(run).not.toHaveBeenCalled();
		await vi.waitFor(() => expect(run).toHaveBeenCalledOnce());
		// The editor takes the format by then.
		expect(kinds).toEqual(['supported']);
		expect(deferWhileComposing(() => 'box', run)).toBe(false);
	});

	it('goes on holding when another composition starts right after the first', async () => {
		const root = openList(true);
		const run = vi.fn();
		compose(root, 'compositionstart');
		deferWhileComposing(() => 'box', run);
		compose(root, 'compositionend');
		compose(root, 'compositionstart');
		const passed = vi.fn();
		setTimeout(passed);
		await vi.waitFor(() => expect(passed).toHaveBeenCalledOnce());
		expect(run).not.toHaveBeenCalled();
		compose(root, 'compositionend');
		await vi.waitFor(() => expect(run).toHaveBeenCalledOnce());
	});

	it('follows an element once', () => {
		const root = openList(false);
		expect(followComposition(root)).toBe(followComposition(root));
	});
});
