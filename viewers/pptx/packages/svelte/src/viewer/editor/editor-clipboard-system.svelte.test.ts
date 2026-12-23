import type { PptxElement, PptxHandler, PptxSlide } from 'pptx-viewer-core';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { EditorState } from './editor-state.svelte';

const box = (id: string, text: string) =>
	({ id, type: 'text', x: 0, y: 0, width: 10, height: 10, text }) as unknown as PptxElement;

/** An open file that names the elements it takes over. */
function file(name: string): PptxHandler {
	const source = {};
	return {
		copySource: () => source,
		ownsCopySource: (other: unknown) => other === source,
		adoptElements: vi.fn(async (elements: PptxElement[]) => ({
			elements: elements.map((element) => ({ ...element, name })),
			leftOut: ['part'],
		})),
	} as unknown as PptxHandler;
}

afterEach(() => {
	vi.unstubAllGlobals();
});

describe('Svelte copy writes the system clipboard', () => {
	it('keeps the internal payload and offers the selection text to other apps', async () => {
		const writeText = vi.fn(async () => undefined);
		vi.stubGlobal('ClipboardItem', undefined);
		vi.stubGlobal('navigator', { clipboard: { writeText } });
		const editor = new EditorState({ getCurrent: () => 0, getHandler: () => null });
		editor.setSlides([
			{ id: 's1', elements: [box('a', 'Alpha'), box('b', 'Beta')] } as unknown as PptxSlide,
		]);
		editor.selection.setAll(['a', 'b']);
		editor.clipboardOps.copySelected();
		expect(editor.clipboard).not.toBeNull();
		await vi.waitFor(() => expect(writeText).toHaveBeenCalledWith('Alpha\nBeta'));
	});
});

it('Svelte pastes a copy from another file as part of the open one, with a notice', async () => {
	vi.stubGlobal('ClipboardItem', undefined);
	vi.stubGlobal('navigator', {});
	const [first, second] = [file('first'), file('second')];
	let open = first;
	const onNotice = vi.fn();
	let current = 0;
	const editor = new EditorState({ getCurrent: () => current, getHandler: () => open, onNotice });
	editor.editable = true;
	editor.setSlides([
		{ id: 's1', elements: [box('a', 'Alpha')] } as unknown as PptxSlide,
		{ id: 's2', elements: [] } as unknown as PptxSlide,
	]);
	editor.selection.set('a');
	editor.clipboardOps.copySelected();
	open = second;
	const done = vi.fn();
	expect(editor.clipboardOps.pasteWithFormat('keep-source-formatting', done)).toBeNull();
	await vi.waitFor(() => expect(done).toHaveBeenCalledOnce());
	expect(editor.clipboardOps.pasteClipboard()).toBe(editor.selectedElementId);
	expect(editor.slides[0].elements.map(({ name }) => name)).toEqual([
		undefined,
		'second',
		'second',
	]);
	expect(second.adoptElements).toHaveBeenCalledOnce();
	expect(onNotice).toHaveBeenCalledOnce();

	// Another slide is shown when the paste ends: it still goes to its own, and selects nothing.
	open = file('third');
	const selected = editor.selectedElementId;
	editor.clipboardOps.pasteWithFormat('keep-source-formatting', done);
	current = 1;
	await vi.waitFor(() => expect(editor.slides[0].elements).toHaveLength(4));
	expect(editor.slides[1].elements).toEqual([]);
	expect(editor.selectedElementId).toBe(selected);
	expect(done).toHaveBeenCalledOnce();
});
