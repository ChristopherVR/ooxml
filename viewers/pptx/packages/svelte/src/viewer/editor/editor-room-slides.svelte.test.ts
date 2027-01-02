/** What a slide of a shared session inherits, also when the room does not carry it. */
import type { PptxElement, PptxHandler, PptxSlide } from 'pptx-viewer-core';
import { expect, it, vi } from 'vitest';

import { EditorState } from './editor-state.svelte';

const shape = (id: string): PptxElement => ({ id, type: 'shape' }) as unknown as PptxElement;
const slide = (id: string, layoutPath: string, ...ids: string[]): PptxSlide =>
	({
		id,
		rId: id,
		slideNumber: 1,
		layoutPath,
		elements: ids.map(shape),
	}) as unknown as PptxSlide;
const idsIn = (slides: readonly PptxSlide[]): string[][] =>
	slides.map(({ elements }) => elements.map(({ id }) => id));

function open(...slides: PptxSlide[]) {
	const followSlideLayout = vi.fn(async (_id: string, path: string) => [shape(`layout-${path}`)]);
	const handler = { slideLayoutPath: () => undefined, followSlideLayout };
	const editor = new EditorState({
		getCurrent: () => 0,
		getHandler: () => handler as unknown as PptxHandler,
	});
	editor.setSlides(slides);
	return { editor, followSlideLayout };
}

it('keeps the pictures of a layout when a slide comes without them, and sends none back', () => {
	const { editor, followSlideLayout } = open(slide('s1', 'one', 'layout-pic', 'own'));
	expect(idsIn(editor.roomSlides.current)).toStrictEqual([['layout-pic', 'own']]);

	editor.applyRemoteSlides([slide('s1', 'one', 'own', 'theirs')]);

	expect(idsIn(editor.renderedSlides)).toStrictEqual([['layout-pic', 'own', 'theirs']]);
	expect(idsIn(editor.roomSlides.current)).toStrictEqual([['own', 'theirs']]);
	expect(followSlideLayout).not.toHaveBeenCalled();
});

it('reads the pictures of a layout that somebody gave a slide', async () => {
	const { editor, followSlideLayout } = open(slide('s1', 'one', 'own'));
	editor.applyRemoteSlides([slide('s1', 'one', 'own'), slide('s2', 'two', 'new')]);
	await vi.waitFor(() =>
		expect(idsIn(editor.renderedSlides)).toStrictEqual([['own'], ['layout-two', 'new']]),
	);
	// The layout came from the room: the slide has its path in this page's file from now on.
	editor.applyRemoteSlides([slide('s1', 'one', 'own'), slide('s2', 'here', 'new')]);
	await vi.waitFor(() =>
		expect(idsIn(editor.renderedSlides)).toStrictEqual([['own'], ['layout-here', 'new']]),
	);
	expect(followSlideLayout.mock.calls).toStrictEqual([
		['s2', 'two'],
		['s2', 'here'],
	]);
	expect(idsIn(editor.roomSlides.current)).toStrictEqual([['own'], ['new']]);
});

it('sends the pictures of a slide in another file that is opened after', () => {
	const { editor } = open(slide('s1', 'one', 'layout-pic', 'own'));
	editor.applyRemoteSlides([slide('s1', 'one', 'own')]);

	editor.setSlides([slide('s1', 'one', 'layout-pic', 'other')]);

	expect(idsIn(editor.roomSlides.current)).toStrictEqual([['layout-pic', 'other']]);
});

it('takes the pictures a slide brings along, and sends them back', () => {
	const { editor, followSlideLayout } = open(slide('s1', 'one', 'own'));
	const theirs = [slide('s1', 'two', 'layout-theirs', 'own')];

	editor.applyRemoteSlides(theirs);

	expect(editor.templateElementsBySlideId.s1?.map(({ id }) => id)).toStrictEqual(['layout-theirs']);
	expect(idsIn(editor.roomSlides.current)).toStrictEqual(idsIn(theirs));
	expect(followSlideLayout).not.toHaveBeenCalled();
});
