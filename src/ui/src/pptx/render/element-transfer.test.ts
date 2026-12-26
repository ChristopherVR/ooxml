// @vitest-environment jsdom
import type { PptxElement } from 'ooxml-core/pptx';
import { readTransferredElements } from 'ooxml-core/pptx/editor/render/transferred-elements';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { attachEditorImagePaste } from './editor-image-paste';
import {
	noteCopySource,
	pasteCopiedElements,
	type CopiedElementsHost,
} from './element-copy-source';
import { ELEMENT_TRANSFER_FORMAT } from './element-transfer';
import { pasteNewerCopy } from './newer-copy';
import { copyElementsToSystemClipboard } from './system-clipboard-copy';

const shape = (fields: Record<string, unknown> = {}) =>
	({
		id: 'one',
		type: 'shape',
		shapeType: 'rect',
		x: 0,
		y: 0,
		width: 90,
		height: 40,
		text: 'Title',
		...fields,
	}) as unknown as PptxElement;

/** A file without parts. */
const { source } = readTransferredElements(JSON.stringify({ v: 1, elements: [shape()] }))!;
const copied = (fields?: Record<string, unknown>) => {
	const elements = [shape(fields)];
	noteCopySource(elements, { copySource: () => source });
	return elements;
};

/** A clipboard that has custom formats, as Chromium browsers do, or none. */
function stubClipboard({ custom = true, denied = false } = {}) {
	let items: { types: string[]; getType(type: string): Promise<Blob> }[] = [];
	const read = vi.fn(async () => {
		if (denied) throw new DOMException('no', 'NotAllowedError');
		return items;
	});
	const write = vi.fn(async (next: typeof items) => {
		for (const item of next) for (const type of item.types) await item.getType(type);
		items = next;
	});
	class Item {
		static supports = (type: string) =>
			!type.endsWith('rtf') && (custom || !type.startsWith('web '));
		types: string[];
		constructor(private readonly data: Record<string, Blob | Promise<Blob>>) {
			this.types = Object.keys(data);
		}
		async getType(type: string): Promise<Blob> {
			const blob = await this.data[type]!;
			return Object.assign(blob, { text: () => readText(blob) });
		}
	}
	vi.stubGlobal('ClipboardItem', Item);
	vi.stubGlobal('navigator', { clipboard: { read, write } });
	const put = (data: Record<string, string>) => {
		const blobs = Object.entries(data).map(([type, text]) => [type, new Blob([text])]);
		items = [new Item(Object.fromEntries(blobs))];
	};
	return { read, put, types: () => items.flatMap(({ types }) => types), get: () => items[0]! };
}
const readText = (blob: Blob) =>
	new Promise<string>((resolve) => {
		const reader = new FileReader();
		reader.addEventListener('load', () => resolve(String(reader.result)));
		reader.readAsText(blob);
	});

const disposers: (() => void)[] = [];
function open(isAllowed = true) {
	const root = document.body.appendChild(document.createElement('div'));
	const canvas = root.appendChild(document.createElement('div'));
	const target = { documentId: {}, slideId: 'one', canvasSize: { width: 960, height: 540 } };
	const received = vi.fn<(elements: readonly PptxElement[]) => void>();
	const insertTextBox = vi.fn();
	disposers.push(
		attachEditorImagePaste(root, {
			getCanvas: () => canvas,
			getTarget: () => target,
			insertElement: vi.fn(),
			insertTextBox,
			elementPaste: () => (isAllowed ? received : undefined),
		}),
	);
	root.focus();
	/** Ctrl+V: a browser lists no custom format in the event. */
	const pasteEvent = async () => {
		const html = await getText('text/html');
		const text = await getText('text/plain');
		const event = new Event('paste', { bubbles: true, cancelable: true });
		const data: Record<string, string> = { 'text/html': html, 'text/plain': text };
		Object.defineProperty(event, 'clipboardData', {
			value: { files: [], items: [], getData: (type: string) => data[type] ?? '' },
		});
		root.dispatchEvent(event);
	};
	return { root, received, insertTextBox, pasteEvent };
}
const getText = async (type: string) => {
	const [item] = await navigator.clipboard.read();
	return item?.types.includes(type) ? (await item.getType(type)).text() : '';
};

afterEach(() => {
	for (const dispose of disposers.splice(0)) dispose();
	document.body.replaceChildren();
	vi.unstubAllGlobals();
});

describe('copy', () => {
	it('offers the elements when the host allows it, without a path or a mark of the file', async () => {
		const clipboard = stubClipboard();
		await copyElementsToSystemClipboard({ elements: copied(), betweenWindows: true });
		expect(clipboard.types()).toContain(ELEMENT_TRANSFER_FORMAT);
		const text = await getText(ELEMENT_TRANSFER_FORMAT);
		expect(JSON.parse(text)).toMatchObject({ v: 1, elements: [{ text: 'Title' }] });
		expect(await getText('text/html')).toContain('data-office-elements');
	});

	it('does not offer them when the host does not, nor to a browser without custom formats', async () => {
		const clipboard = stubClipboard();
		await copyElementsToSystemClipboard({ elements: copied() });
		expect(clipboard.types()).toContain('text/html');
		expect(clipboard.types()).not.toContain(ELEMENT_TRANSFER_FORMAT);
		expect(await getText('text/html')).not.toContain('data-office-elements');
		const plain = stubClipboard({ custom: false });
		await copyElementsToSystemClipboard({ elements: copied(), betweenWindows: true });
		expect(plain.types()).not.toContain(ELEMENT_TRANSFER_FORMAT);
	});

	it('puts nothing in the format for elements that name a place on the device', async () => {
		stubClipboard();
		const elements = copied({ altText: 'C:\\Users\\ann\\logo.png' });
		const status = await copyElementsToSystemClipboard({ elements, betweenWindows: true });
		expect(status).toBe('text');
		expect(await getText(ELEMENT_TRANSFER_FORMAT)).toBe('');
	});
});

describe('paste', () => {
	it.each(['Ctrl+V', 'the button'])('takes the elements with %s', async (way) => {
		stubClipboard();
		await copyElementsToSystemClipboard({ elements: copied(), betweenWindows: true });
		const { root, received, insertTextBox, pasteEvent } = open();
		if (way === 'Ctrl+V') await pasteEvent();
		else pasteNewerCopy(root, null, vi.fn(), vi.fn());
		await vi.waitFor(() => expect(received).toHaveBeenCalledOnce());
		expect(received.mock.lastCall?.[0]).toMatchObject([{ type: 'shape', text: 'Title' }]);
		expect(insertTextBox).not.toHaveBeenCalled();
	});

	it('wins over an older copy of this window, and is then its own', async () => {
		stubClipboard();
		const { root, received } = open();
		const older = copied({ text: 'Older' });
		await copyElementsToSystemClipboard({ elements: older, betweenWindows: true });
		window.dispatchEvent(new Event('blur'));
		const mark = 'data-office-copy="from-another-window"';
		const transfer = JSON.stringify({ v: 1, elements: [shape()], leftOut: ['slideLink'] });
		const clipboard = stubClipboard();
		clipboard.put({
			'text/plain': 'Title',
			'text/html': `<div data-office-elements ${mark}>Title</div>`,
			[ELEMENT_TRANSFER_FORMAT]: transfer,
		});
		const pasteOwn = vi.fn();
		expect(pasteNewerCopy(root, older, pasteOwn, vi.fn())).toBe(true);
		await vi.waitFor(() => expect(received).toHaveBeenCalledOnce());
		const [elements] = received.mock.lastCall!;
		window.dispatchEvent(new Event('blur'));
		expect(pasteNewerCopy(root, elements, pasteOwn, vi.fn())).toBe(true);
		await vi.waitFor(() => expect(pasteOwn).toHaveBeenCalledOnce());
		expect(received).toHaveBeenCalledOnce();

		// They become part of the open file, and the notice tells what stayed in the other window.
		const notify = vi.fn();
		const paste = vi.fn();
		const adoptElements = vi.fn(async (own: readonly PptxElement[]) => ({
			elements: [...own],
			leftOut: [],
		}));
		const deck = { copySource: () => source, ownsCopySource: () => false, adoptElements };
		const host: CopiedElementsHost = {
			elements: () => elements,
			deck: () => deck,
			slides: () => [],
			target: () => ({ slideId: 'one' }),
			replace: vi.fn(),
			notify,
			paste,
		};
		await pasteCopiedElements(host);
		expect(paste).toHaveBeenCalledOnce();
		expect(notify.mock.lastCall?.[0]).toMatchObject({
			parts: [{ key: 'pptx.paste.leftOut.slideLink' }],
		});
	});

	it('takes the text when the host does not allow it, and does not look at the rest', async () => {
		stubClipboard();
		await copyElementsToSystemClipboard({ elements: copied(), betweenWindows: true });
		const { root, received, insertTextBox, pasteEvent } = open(false);
		await pasteEvent();
		await vi.waitFor(() => expect(insertTextBox).toHaveBeenCalledOnce());
		pasteNewerCopy(root, null, vi.fn(), vi.fn());
		await vi.waitFor(() => expect(insertTextBox).toHaveBeenCalledTimes(2));
		expect(received).not.toHaveBeenCalled();
	});

	it.each([
		['too much', () => Object.defineProperty(new Blob(['{}']), 'size', { value: 1e9 })],
		['an unknown kind', () => new Blob([JSON.stringify({ v: 1, elements: [{ type: 'ole' }] })])],
		['nothing', () => new Blob([])],
	])('takes the text when the format holds %s', async (_name, make) => {
		const blob = make() as Blob;
		const text = vi.fn(() => readText(blob));
		Object.assign(blob, { text });
		const clipboard = stubClipboard();
		clipboard.put({ 'text/plain': 'Title', 'text/html': '<p data-office-elements>Title</p>' });
		const item = clipboard.get();
		const { getType } = item;
		item.types.push(ELEMENT_TRANSFER_FORMAT);
		item.getType = (type) =>
			type === ELEMENT_TRANSFER_FORMAT ? Promise.resolve(blob) : getType.call(item, type);
		const { received, insertTextBox, pasteEvent } = open();
		await pasteEvent();
		await vi.waitFor(() => expect(insertTextBox).toHaveBeenCalledOnce());
		expect(received).not.toHaveBeenCalled();
		expect(text).toHaveBeenCalledTimes(_name === 'an unknown kind' ? 1 : 0);
	});

	it('takes the text when the person does not let the page read the clipboard', async () => {
		stubClipboard();
		await copyElementsToSystemClipboard({ elements: copied(), betweenWindows: true });
		const { root, received, insertTextBox } = open();
		stubClipboard({ denied: true });
		const event = new Event('paste', { bubbles: true, cancelable: true });
		const data: Record<string, string> = {
			'text/html': '<div data-office-elements>Title</div>',
			'text/plain': 'Title',
		};
		Object.defineProperty(event, 'clipboardData', {
			value: { files: [], items: [], getData: (type: string) => data[type] ?? '' },
		});
		root.dispatchEvent(event);
		await vi.waitFor(() => expect(insertTextBox).toHaveBeenCalledOnce());
		expect(received).not.toHaveBeenCalled();
	});
});
