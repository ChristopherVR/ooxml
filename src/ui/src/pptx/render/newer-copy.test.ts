// @vitest-environment jsdom
import type { ImagePptxElement, PptxElement } from 'ooxml-core/pptx';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { attachEditorImagePaste } from './editor-image-paste';
import { dispatchEditorKey } from './editor-key-dispatch';
import { createImageElementFromFile } from './image-file-insertion';
import { noteOwnCopy, pasteNewerCopy } from './newer-copy';
import type { OwnCopy } from './newer-copy';
import { isSamePicture } from './same-picture';

vi.mock(import('./image-file-insertion'), () => ({ createImageElementFromFile: vi.fn() }));
vi.mock(import('./same-picture'), () => ({ isSamePicture: vi.fn() }));

const picture = { id: 'picture', type: 'image' } as ImagePptxElement;
const png = (name = 'image.png') => new File(['bytes'], name, { type: 'image/png' });
const disposers: (() => void)[] = [];
const notify = vi.fn();
const pasteOwn = vi.fn();

type Contents = Record<string, string | File>;
function stubClipboard(parts: Contents | 'refused') {
	const read = vi.fn(async () => {
		if (parts === 'refused') throw new DOMException('no', 'NotAllowedError');
		return [
			{
				types: Object.keys(parts),
				getType: async (type: string) =>
					Object.assign(new Blob([parts[type]!], { type }), {
						text: async () => String(parts[type]),
					}),
			},
		];
	});
	vi.stubGlobal('navigator', { clipboard: { read } });
	return read;
}

function open() {
	const root = document.body.appendChild(document.createElement('div'));
	const canvas = root.appendChild(document.createElement('div'));
	const target = { documentId: {}, slideId: 'one', canvasSize: { width: 960, height: 540 } };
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
	root.focus();
	return { root, insertElement, insertTextBox };
}

/** Copy one shape in the viewer, which wrote its `text` and a picture unless told otherwise. */
function copy(text = 'Title', more: Partial<OwnCopy> = {}) {
	const elements = [{ id: 'shape', type: 'shape' } as PptxElement];
	const own: OwnCopy = {
		mark: 'copy-1',
		text,
		picture: Promise.resolve(png()),
		written: 'image-and-text',
		...more,
	};
	noteOwnCopy(elements, own);
	return elements;
}
/** The person works in another window. */
const leave = () => window.dispatchEvent(new Event('blur'));

/** Ctrl+V as a browser does it: the key press, and unless that was claimed the paste event. */
function pressPaste(root: Element, contents: Contents) {
	const press = new KeyboardEvent('keydown', {
		key: 'v',
		ctrlKey: true,
		bubbles: true,
		cancelable: true,
	});
	Object.defineProperty(press, 'target', { value: root });
	dispatchEditorKey(press, { canEdit: true, canPaste: true }, { paste: pasteOwn });
	if (press.defaultPrevented) return undefined;
	const files = Object.values(contents).filter((part) => part instanceof File);
	const event = new Event('paste', { bubbles: true, cancelable: true });
	Object.defineProperty(event, 'clipboardData', {
		value: { files, items: [], getData: (type: string) => contents[type] ?? '' },
	});
	root.dispatchEvent(event);
	return event;
}
const settle = () => new Promise((resolve) => setTimeout(resolve, 5));

beforeEach(() => {
	vi.mocked(createImageElementFromFile).mockReset().mockResolvedValue(picture);
	vi.mocked(isSamePicture).mockReset().mockResolvedValue(true);
});
afterEach(() => {
	for (const dispose of disposers.splice(0)) dispose();
	document.body.replaceChildren();
	vi.unstubAllGlobals();
	vi.useRealTimers();
	notify.mockReset();
	pasteOwn.mockReset();
});

describe('Ctrl+V', () => {
	it('claims the press while nothing can be newer', () => {
		const { root } = open();
		copy();
		expect(pressPaste(root, { 'text/plain': 'Other' })).toBeUndefined();
		expect(pasteOwn).toHaveBeenCalledOnce();
	});

	it('pastes text that was copied elsewhere since', async () => {
		const { root, insertTextBox } = open();
		copy();
		leave();
		pressPaste(root, { 'text/plain': 'Other' });
		await settle();
		expect(insertTextBox).toHaveBeenCalledOnce();
		expect(insertTextBox.mock.lastCall?.[0]).toMatchObject({ text: 'Other' });
		expect(pasteOwn).not.toHaveBeenCalled();
	});

	it('pastes text that was copied in the page itself since', async () => {
		const { root, insertTextBox } = open();
		copy();
		root.dispatchEvent(new Event('copy', { bubbles: true }));
		// The same words, from inside the shape: no picture came along.
		pressPaste(root, { 'text/plain': 'Title', 'text/html': '<b>Title</b>' });
		await settle();
		expect(insertTextBox).toHaveBeenCalledOnce();
		expect(pasteOwn).not.toHaveBeenCalled();
	});

	it('pastes the shape when its copy is still there, and claims the next press again', async () => {
		const { root, insertTextBox, insertElement } = open();
		copy('One\nTwo');
		leave();
		const event = pressPaste(root, {
			'text/plain': 'One\r\nTwo',
			'text/html': '<div data-office-copy="copy-1">One<br>Two</div>',
			'image/png': png(),
		});
		await settle();
		expect(event?.defaultPrevented).toBe(true);
		expect(pasteOwn).toHaveBeenCalledOnce();
		expect(isSamePicture).not.toHaveBeenCalled();
		expect(pressPaste(root, {})).toBeUndefined();
		expect(pasteOwn).toHaveBeenCalledTimes(2);
		expect(insertTextBox).not.toHaveBeenCalled();
		expect(insertElement).not.toHaveBeenCalled();
	});

	it('looks at the picture when a shape without text was copied', async () => {
		const { root, insertElement } = open();
		copy('');
		leave();
		pressPaste(root, { 'image/png': png() });
		await settle();
		expect(pasteOwn).toHaveBeenCalledOnce();
		leave();
		vi.mocked(isSamePicture).mockResolvedValue(false);
		pressPaste(root, { 'image/png': png() });
		await vi.waitFor(() => expect(insertElement).toHaveBeenCalledExactlyOnceWith(picture));
		expect(pasteOwn).toHaveBeenCalledOnce();
	});

	it('pastes the shape when the clipboard was emptied or its copy never got there', async () => {
		const { root } = open();
		copy();
		leave();
		pressPaste(root, {});
		await settle();
		expect(pasteOwn).toHaveBeenCalledOnce();
		copy('Title', { written: 'none' });
		leave();
		expect(pressPaste(root, { 'text/plain': 'Older' })).toBeUndefined();
		expect(pasteOwn).toHaveBeenCalledTimes(2);
	});

	it('pastes once for each press, in their order', async () => {
		const { root } = open();
		copy();
		leave();
		vi.mocked(isSamePicture).mockImplementation(async () => {
			await settle();
			return true;
		});
		pressPaste(root, { 'text/plain': 'Title', 'image/png': png() });
		pressPaste(root, { 'text/plain': 'Title', 'image/png': png() });
		await vi.waitFor(() => expect(pasteOwn).toHaveBeenCalledTimes(2));
	});

	it('pastes the shape when the browser sends no paste event', () => {
		vi.useFakeTimers();
		const { root } = open();
		copy();
		leave();
		const press = new KeyboardEvent('keydown', { key: 'v', ctrlKey: true, cancelable: true });
		Object.defineProperty(press, 'target', { value: root });
		dispatchEditorKey(press, { canEdit: true, canPaste: true }, { paste: pasteOwn });
		expect(pasteOwn).not.toHaveBeenCalled();
		vi.runAllTimers();
		expect(pasteOwn).toHaveBeenCalledOnce();
	});
});

describe('the Paste button', () => {
	it('does not read the clipboard while nothing can be newer', () => {
		const { root } = open();
		const read = stubClipboard({ 'text/plain': 'Other' });
		expect(pasteNewerCopy(root, copy(), pasteOwn, notify)).toBe(false);
		expect(read).not.toHaveBeenCalled();
	});

	it('pastes what was copied elsewhere since, also with nothing copied here', async () => {
		const { root, insertTextBox } = open();
		stubClipboard({ 'text/plain': 'Other' });
		const elements = copy();
		leave();
		expect(pasteNewerCopy(root, elements, pasteOwn, notify)).toBe(true);
		await vi.waitFor(() => expect(insertTextBox).toHaveBeenCalledOnce());
		expect(pasteNewerCopy(root, undefined, pasteOwn, notify)).toBe(true);
		await vi.waitFor(() => expect(insertTextBox).toHaveBeenCalledTimes(2));
		expect(pasteOwn).not.toHaveBeenCalled();
	});

	it('pastes the shape when the browser refuses or its copy is still there', async () => {
		const { root } = open();
		stubClipboard('refused');
		const elements = copy();
		leave();
		pasteNewerCopy(root, elements, pasteOwn, notify);
		await vi.waitFor(() => expect(pasteOwn).toHaveBeenCalledOnce());
		stubClipboard({ 'text/plain': 'Title', 'image/png': 'bytes' });
		pasteNewerCopy(root, elements, pasteOwn, notify);
		await vi.waitFor(() => expect(pasteOwn).toHaveBeenCalledTimes(2));
		expect(pasteNewerCopy(root, elements, pasteOwn, notify)).toBe(false);
		expect(notify).not.toHaveBeenCalled();
	});

	it('knows an older copy of another viewer on the page', async () => {
		const { root, insertTextBox } = open();
		const elements = copy('First');
		copy('Second', { mark: 'copy-2' });
		stubClipboard({ 'text/plain': 'Second' });
		expect(pasteNewerCopy(root, elements, pasteOwn, notify)).toBe(true);
		await vi.waitFor(() => expect(insertTextBox).toHaveBeenCalledOnce());
	});
});
