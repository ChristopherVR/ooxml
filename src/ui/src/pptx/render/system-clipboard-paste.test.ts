// @vitest-environment jsdom
import type { ImagePptxElement, PptxElement } from 'ooxml-core/pptx';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { buildCanvasContextMenuEntries } from './canvas-context-menu-commands';
import { attachEditorImagePaste } from './editor-image-paste';
import type { EditorImagePasteTarget } from './editor-image-paste';
import { createImageElementFromFile } from './image-file-insertion';
import { attachInlineRichPaste } from './inline-rich-paste';
import { clipboardHomeControls } from './ribbon-home-state';
import { pasteFromSystemClipboard } from './system-clipboard-paste';

vi.mock(import('./image-file-insertion'), () => ({ createImageElementFromFile: vi.fn() }));

const picture = { id: 'picture', type: 'image' } as ImagePptxElement;
const disposers: (() => void)[] = [];
const notify = vi.fn();
const reason = () => (notify.mock.lastCall?.[0] as { messageKey: string } | undefined)?.messageKey;

/** The clipboard of the system: one item with `parts`, or a browser that refuses. */
function clipboard(parts: Record<string, string> | 'refused') {
	const read = vi.fn(async () => {
		if (parts === 'refused') throw new DOMException('no', 'NotAllowedError');
		return [
			{
				types: Object.keys(parts),
				getType: async (type: string) =>
					Object.assign(new Blob([parts[type]!], { type }), { text: async () => parts[type]! }),
			},
		];
	});
	vi.stubGlobal('navigator', { clipboard: { read } });
	return read;
}

function open() {
	const root = document.body.appendChild(document.createElement('div'));
	const canvas = root.appendChild(document.createElement('div'));
	const documentId = {};
	const slide = (slideId: string): EditorImagePasteTarget => ({
		documentId,
		slideId,
		canvasSize: { width: 960, height: 540 },
	});
	let target: EditorImagePasteTarget | null = slide('one');
	const insertElement = vi.fn();
	const insertTextBox = vi.fn();
	disposers.push(
		attachEditorImagePaste(root, {
			getCanvas: () => canvas,
			getTarget: () => target,
			insertElement,
			insertTextBox,
		}),
	);
	return {
		root,
		insertElement,
		insertTextBox,
		show: (slideId: string | null) => void (target = slideId === null ? null : slide(slideId)),
	};
}

beforeEach(() => vi.mocked(createImageElementFromFile).mockReset().mockResolvedValue(picture));
afterEach(() => {
	for (const dispose of disposers.splice(0)) dispose();
	document.body.replaceChildren();
	vi.unstubAllGlobals();
	notify.mockReset();
});

describe('pasteFromSystemClipboard onto the slide', () => {
	it('pastes formatted text as one text box', async () => {
		const editor = open();
		clipboard({ 'text/html': '<p><b>Bold</b> text</p>', 'text/plain': 'Bold text' });
		await pasteFromSystemClipboard(editor.root, notify);
		expect(editor.insertTextBox).toHaveBeenCalledOnce();
		expect(editor.insertTextBox.mock.lastCall?.[0]).toMatchObject({
			type: 'text',
			text: 'Bold text',
		});
		expect(notify).not.toHaveBeenCalled();
	});

	it('pastes a picture, also when its address came along as text', async () => {
		const editor = open();
		clipboard({
			'text/html': '<img src="https://example.com/a.png">',
			'text/plain': 'https://example.com/a.png',
			'image/png': 'bytes',
		});
		await pasteFromSystemClipboard(editor.root, notify);
		expect(editor.insertElement).toHaveBeenCalledExactlyOnceWith(picture);
		expect(editor.insertTextBox).not.toHaveBeenCalled();
	});

	it('says why when the browser refuses, and leaves the focus where Ctrl+V works', async () => {
		const editor = open();
		clipboard('refused');
		await pasteFromSystemClipboard(editor.root, notify);
		expect(reason()).toBe('pptx.paste.clipboardDenied');
		expect(document.activeElement).toBe(editor.root);
	});

	it('says so when there is nothing to paste or a picture cannot be read', async () => {
		const editor = open();
		clipboard({ 'text/plain': ' ' });
		await pasteFromSystemClipboard(editor.root, notify);
		expect(reason()).toBe('pptx.paste.clipboardEmpty');
		vi.mocked(createImageElementFromFile).mockResolvedValue(null);
		clipboard({ 'image/png': 'broken' });
		await pasteFromSystemClipboard(editor.root, notify);
		expect(reason()).toBe('pptx.paste.failed');
		expect(editor.insertElement).not.toHaveBeenCalled();
	});

	it('does not paste onto another slide than the one that was shown', async () => {
		const editor = open();
		clipboard({ 'image/png': 'bytes' });
		vi.mocked(createImageElementFromFile).mockImplementation(async () => {
			editor.show('two');
			return picture;
		});
		await pasteFromSystemClipboard(editor.root, notify);
		expect(editor.insertElement).not.toHaveBeenCalled();
		expect(reason()).toBe('pptx.paste.slideGone');
	});

	it('waits for the menu it came from, and says so where nothing can be pasted', async () => {
		const editor = open();
		const read = clipboard({ 'text/plain': 'Hello' });
		editor.show(null);
		const done = pasteFromSystemClipboard(editor.root, notify);
		// The browser is asked within the click.
		expect(read).toHaveBeenCalledOnce();
		editor.show('one');
		await done;
		expect(editor.insertTextBox).toHaveBeenCalledOnce();
		editor.show(null);
		await pasteFromSystemClipboard(editor.root, notify);
		expect(reason()).toBe('pptx.paste.clipboardNotHere');
	});
});

describe('pasteFromSystemClipboard into the open text editor', () => {
	function edit() {
		const editor = open();
		editor.show(null);
		const text = editor.root.appendChild(document.createElement('div'));
		text.dataset.inlineEditor = '';
		text.contentEditable = 'true';
		text.setAttribute('contenteditable', 'true');
		text.tabIndex = 0;
		text.textContent = 'Title';
		text.focus();
		document.getSelection()?.collapse(text.firstChild, 5);
		const element = { id: 'a', type: 'text', text: 'Title' } as PptxElement;
		disposers.push(
			attachInlineRichPaste(editor.root, {
				getEditingElement: () => element,
				cancelEdit: vi.fn(),
				updateElement: vi.fn(),
				enterEdit: vi.fn(),
			}),
		);
		return { ...editor, text };
	}

	it('types the text at the caret', async () => {
		const editor = edit();
		clipboard({ 'text/plain': ' page' });
		await pasteFromSystemClipboard(editor.root, notify);
		expect(editor.text.textContent).toBe('Title page');
		expect(editor.insertTextBox).not.toHaveBeenCalled();
		expect(notify).not.toHaveBeenCalled();
	});

	it('types nothing when the editor was closed or the browser refused', async () => {
		const editor = edit();
		clipboard('refused');
		await pasteFromSystemClipboard(editor.root, notify);
		expect(reason()).toBe('pptx.paste.clipboardDenied');
		clipboard({ 'text/plain': ' page' });
		const done = pasteFromSystemClipboard(editor.root, notify);
		editor.text.remove();
		await done;
		expect(editor.text.textContent).toBe('Title');
		expect(reason()).toBe('pptx.paste.textClosed');
	});
});

describe('offering Paste', () => {
	const disabled = (hasClipboard: boolean, editable = true) =>
		clipboardHomeControls({
			editable,
			hasSelection: false,
			hasClipboard,
			formatPainterActive: false,
			canFormatPaint: false,
			showFormatPainter: true,
		})['home.clipboard.paste']?.disabled;
	const menuDisabled = () =>
		buildCanvasContextMenuEntries({ hasClipboard: false }).find(({ id }) => id === 'paste')
			?.disabled ?? false;

	it('needs something copied here, or a browser that can read the clipboard', () => {
		vi.stubGlobal('navigator', {});
		expect([disabled(false), disabled(true), menuDisabled()]).toEqual([true, false, true]);
		clipboard({});
		expect([disabled(false), disabled(false, false), menuDisabled()]).toEqual([false, true, false]);
	});
});
