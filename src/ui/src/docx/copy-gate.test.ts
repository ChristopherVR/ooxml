// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import { createDocument } from 'ooxml-core/docx';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { DocxEditorElement, registerDocxEditor, type WordCustomization } from './index';
import { DOCX_INTERNAL_DRAG, guardCopyBlockedDrag } from './copy-gate';

registerDocxEditor();

type Core = { view: EditorView; targetView(): EditorView | undefined };

function mount(customization?: WordCustomization, surfaceOnly = false) {
	const model = createDocument();
	model.blocks = [{ type: 'paragraph', id: 'p1', runs: [{ text: 'secret text' }] }];
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.documentModel = model;
	if (surfaceOnly) editor.surfaceOnly = true;
	if (customization) editor.customization = customization;
	document.body.append(editor);
	const core = (editor as unknown as { core: Core }).core;
	const view = core.view;
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 1, 7)));
	// jsdom has no layout: the drag starts on the selected text.
	vi.spyOn(view, 'posAtCoords').mockReturnValue({ pos: 3, inside: -1, affinity: 1 });
	return { editor, core, view };
}

/** A minimal DataTransfer: jsdom has none. */
class FakeTransfer {
	readonly data = new Map<string, string>();
	readonly items: { kind: string }[] = [];
	effectAllowed = 'uninitialized';
	setData(type: string, value: string) {
		this.data.set(type, value);
	}
	getData(type: string) {
		return this.data.get(type) ?? '';
	}
	clearData() {
		this.data.clear();
	}
	get files() {
		return [];
	}
}

const dragStart = (target: EventTarget, transfer: FakeTransfer) => {
	const event = new Event('dragstart', { bubbles: true, cancelable: true, composed: true });
	Object.defineProperty(event, 'dataTransfer', { value: transfer });
	target.dispatchEvent(event);
	return event;
};

afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
	vi.unstubAllGlobals();
	Reflect.deleteProperty(navigator, 'clipboard');
	Reflect.deleteProperty(document, 'execCommand');
});

describe('Word copy gate', () => {
	it('Copy and Cut from the ribbon never reach the async clipboard with copy off', async () => {
		const write = vi.fn(async () => undefined);
		const writeText = vi.fn(async () => undefined);
		Object.defineProperty(navigator, 'clipboard', {
			configurable: true,
			value: { write, writeText },
		});
		// The browser command is unavailable, so `copyOrCut` would fall back to the async API.
		Object.defineProperty(document, 'execCommand', { configurable: true, value: () => false });
		const { editor, view } = mount({ capabilities: { copy: false } });
		const ribbon = editor.shadowRoot!.querySelector('.dve-ribbon')!;
		for (const key of ['copy', 'cut'] as const)
			ribbon.dispatchEvent(
				new CustomEvent('ribbon-action', { bubbles: true, detail: { type: 'clipboard', key } }),
			);
		await Promise.resolve();
		expect(write).not.toHaveBeenCalled();
		expect(writeText).not.toHaveBeenCalled();
		expect(view.state.doc.textContent).toBe('secret text');

		editor.customization = null;
		ribbon.dispatchEvent(
			new CustomEvent('ribbon-action', {
				bubbles: true,
				detail: { type: 'clipboard', key: 'copy' },
			}),
		);
		await vi.waitFor(() => expect(writeText).toHaveBeenCalledWith('secret'));
	});

	it('drags the selection without its text with copy off, keeping the move', () => {
		const { editor, view } = mount({ capabilities: { copy: false } });
		const transfer = new FakeTransfer();
		const event = dragStart(view.dom, transfer);
		expect(event.defaultPrevented).toBe(false);
		expect(transfer.getData('text/plain')).toBe('');
		expect(transfer.getData('text/html')).toBe('');
		expect(transfer.getData(DOCX_INTERNAL_DRAG)).toBe('1');
		expect(transfer.effectAllowed).toBe('move');
		// ProseMirror still holds the slice it moves on an in-document drop.
		const moved = view.dragging?.slice.content;
		expect(moved?.textBetween(0, moved.size)).toBe('secret');

		editor.customization = null;
		const open = new FakeTransfer();
		dragStart(view.dom, open);
		expect(open.getData('text/plain')).toBe('secret');
	});

	it('also gates copy and drags in a surface-only editor', () => {
		const { view } = mount({ capabilities: { copy: false } }, true);
		const copy = new Event('copy', { bubbles: true, cancelable: true, composed: true });
		view.dom.dispatchEvent(copy);
		expect(copy.defaultPrevented).toBe(true);
		const transfer = new FakeTransfer();
		dragStart(view.dom, transfer);
		expect(transfer.getData('text/plain')).toBe('');
	});

	it('refuses a drag that would still carry a file, or that cannot move anything', () => {
		const { view } = mount();
		const withFile = new FakeTransfer();
		withFile.items.push({ kind: 'file' });
		view.dragging = { slice: view.state.selection.content(), move: true };
		const fileDrag = new Event('dragstart', { cancelable: true }) as DragEvent;
		Object.defineProperty(fileDrag, 'dataTransfer', { value: withFile });
		guardCopyBlockedDrag(fileDrag, view);
		expect(fileDrag.defaultPrevented).toBe(true);
		expect(view.dragging).toBeNull();

		const noView = new Event('dragstart', { cancelable: true }) as DragEvent;
		const text = new FakeTransfer();
		text.setData('text/plain', 'secret');
		Object.defineProperty(noView, 'dataTransfer', { value: text });
		guardCopyBlockedDrag(noView, undefined);
		expect(noView.defaultPrevented).toBe(true);
		expect(text.getData('text/plain')).toBe('');
	});
});
