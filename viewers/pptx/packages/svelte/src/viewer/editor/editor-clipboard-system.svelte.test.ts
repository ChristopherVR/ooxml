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
			tableStyles: { [name]: { styleId: name } },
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

it('Svelte asks the browser for the clipboard when nothing was copied here', async () => {
	const read = vi.fn(async () => []);
	vi.stubGlobal('navigator', { clipboard: { read } });
	const onNotice = vi.fn();
	const editor = new EditorState({
		getCurrent: () => 0,
		getHandler: () => null,
		getPasteRoot: () => document.body,
		onNotice,
	});
	editor.setSlides([{ id: 's1', elements: [] } as unknown as PptxSlide]);
	editor.clipboardOps.pasteClipboard();
	expect(read).not.toHaveBeenCalled();
	editor.editable = true;
	expect(editor.clipboardOps.pasteClipboard()).toBeNull();
	expect(read).toHaveBeenCalledOnce();
	// No slide canvas listens to paste events here.
	await vi.waitFor(() => expect(onNotice).toHaveBeenCalledOnce());
});

it('Svelte copies, cuts, pastes and reformats the whole selection, one undo step each', () => {
	vi.stubGlobal('ClipboardItem', undefined);
	vi.stubGlobal('navigator', {});
	const line = {
		...box('line', ''),
		type: 'connector',
		shapeStyle: {
			connectorStartConnection: { shapeId: 'a', connectionSiteIndex: 3 },
			connectorEndConnection: { shapeId: 'b', connectionSiteIndex: 1 },
		},
	} as unknown as PptxElement;
	const editor = new EditorState({ getCurrent: () => 0, getHandler: () => null });
	editor.editable = true;
	const shapes = [box('a', 'Alpha'), box('b', 'Beta')].map(
		(element) => ({ ...element, type: 'shape' }) as PptxElement,
	);
	editor.setSlides([{ id: 's1', elements: [...shapes, line] } as unknown as PptxSlide]);
	editor.selection.setAll(['line', 'b', 'a']);
	editor.clipboardOps.cutSelected();
	expect(editor.slides[0].elements).toEqual([]);
	editor.undo();
	expect(editor.slides[0].elements).toHaveLength(3);
	editor.clipboardOps.pasteClipboard();
	const added = editor.slides[0].elements.slice(3);
	const ids = added.map(({ id }) => id);
	expect(added[2]).toMatchObject({
		type: 'connector',
		shapeStyle: {
			connectorStartConnection: { shapeId: ids[0] },
			connectorEndConnection: { shapeId: ids[1] },
		},
	});
	expect(editor.selection.ids).toEqual(ids);
	editor.clipboardOps.reformatPasted(editor.pasteOptionsToolbar!, 'keep-text-only');
	expect(editor.slides[0].elements.slice(3).map(({ type }) => type)).toEqual([
		'text',
		'text',
		'connector',
	]);
	editor.undo();
	editor.undo();
	expect(editor.slides[0].elements).toHaveLength(3);
});

it('Svelte pastes a copy from another file as part of the open one, with a notice', async () => {
	vi.stubGlobal('ClipboardItem', undefined);
	vi.stubGlobal('navigator', {});
	const [first, second] = [file('first'), file('second')];
	let open = first;
	const onNotice = vi.fn();
	let current = 0;
	const onTableStylesChange = vi.fn();
	const editor = new EditorState({
		getCurrent: () => current,
		getHandler: () => open,
		onNotice,
		onTableStylesChange,
	});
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
	expect(onTableStylesChange).toHaveBeenCalledExactlyOnceWith({ second: { styleId: 'second' } });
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

/** A clipboard that takes every format. */
function stubClipboardTypes(): string[][] {
	const written: string[][] = [];
	class Item {
		static supports = () => true;
		constructor(data: Record<string, unknown>) {
			written.push(Object.keys(data));
		}
	}
	vi.stubGlobal('ClipboardItem', Item);
	vi.stubGlobal('navigator', { clipboard: { write: async () => undefined } });
	return written;
}
const BETWEEN_WINDOWS = 'web application/x-pptx-viewer-elements+json';

it('Svelte copies to other windows and pastes from them only while the host allows it', () => {
	const written = stubClipboardTypes();
	const handler = file('first');
	let isAllowed = true;
	const editor = new EditorState({
		getCurrent: () => 0,
		getHandler: () => handler,
		isBetweenWindows: () => isAllowed,
	});
	editor.editable = true;
	editor.setSlides([{ id: 's1', elements: [box('a', 'Alpha')] } as unknown as PptxSlide]);
	editor.selection.setAll(['a']);
	editor.clipboardOps.copySelected();
	expect(written.at(-1)).toContain(BETWEEN_WINDOWS);
	const received = [box('b', 'Beta')];
	editor.clipboardOps.elementPaste()!(received);
	expect(editor.clipboard?.elements[0]).toBe(received[0]);
	expect(editor.slides[0]!.elements).toMatchObject([{ text: 'Alpha' }, { text: 'Beta' }]);

	isAllowed = false;
	editor.clipboardOps.copySelected();
	expect(written.at(-1)).not.toContain(BETWEEN_WINDOWS);
	expect(editor.clipboardOps.elementPaste()).toBeUndefined();
});
