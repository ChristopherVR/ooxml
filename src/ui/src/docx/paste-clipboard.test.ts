// @vitest-environment jsdom
// The Paste command asks the browser for the clipboard instead of receiving a paste event.
import { newChartImage, newDocxChart } from 'ooxml-core/docx';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { afterEach, expect, it, vi } from 'vitest';
import {
	blocksText,
	copyText,
	notesShown,
	placeOf,
	sourcePackage,
	targetPackage,
} from './__fixtures__/copied-text';
import { openPackage, setUpEditors } from './__fixtures__/picture-stories';
import { copyOrCut, pasteClipboard } from './context-menu-actions';
import { COPY_ATTRIBUTE, COPY_FORMAT, copiedParts, newToken } from './copied-parts';
import { packCopy } from './copied-transfer';
import { editorBindings } from './editor-commands';
import { pastedRange } from './paste-options';
import { stubTextLayout } from './text-layout.fixtures';

setUpEditors();
stubTextLayout();

const previous = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
const previousItem = Object.getOwnPropertyDescriptor(globalThis, 'ClipboardItem');
afterEach(() => {
	if (previous) Object.defineProperty(navigator, 'clipboard', previous);
	else Reflect.deleteProperty(navigator, 'clipboard');
	if (previousItem) Object.defineProperty(globalThis, 'ClipboardItem', previousItem);
	else Reflect.deleteProperty(globalThis, 'ClipboardItem');
});

const TARGET = ['target one', 'target two'];
const TEXT = 'First1 second';

function windowCopy(view: EditorView, first: string, last: string) {
	const local = copyText(view, first, last);
	const data = packCopy(copiedParts(local)!, view.state.selection.content())!;
	// A copy made in a different window has a token this page has never kept.
	const html = local.replace(
		new RegExp(`${COPY_ATTRIBUTE}="[^"]+"`),
		`${COPY_ATTRIBUTE}="${newToken()}"`,
	);
	return { local, html, data };
}

async function open() {
	const from = await openPackage(await sourcePackage());
	const target = await openPackage(await targetPackage());
	const { view } = target;
	const pos = placeOf(view, 'Target end') + 'Target end'.length;
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, pos)));
	return { ...target, from, ...windowCopy(from.view, 'First', ' second') };
}

function clipboard(read: () => Promise<unknown>) {
	Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { read } });
}

function item(formats: Record<string, string | Error | (() => Promise<string>)>) {
	const getType = vi.fn(async (format: string) => {
		const content = formats[format];
		if (content === undefined) throw new Error('Unknown format');
		if (content instanceof Error) throw content;
		return { text: typeof content === 'string' ? async () => content : content };
	});
	return { types: Object.keys(formats), getType };
}

it.each([COPY_FORMAT, `web ${COPY_FORMAT}`])(
	'uses %s to paste a footnote with a conflicting id, including through Undo, Redo and save',
	async (format) => {
		const { view, html, data, save, errors } = await open();
		const copy = item({ 'text/html': html, 'text/plain': TEXT, [format]: data });
		const read = vi.fn(async () => [copy]);
		clipboard(read);
		expect(await pasteClipboard(view)).toBe(true);
		const pasted = (await save()).model;
		expect(notesShown(pasted)).toEqual([...TARGET, 'source one']);
		expect(pasted.footnotes?.map(({ id }) => id)).toEqual(['1', '2', '3']);
		expect(view.state.doc.textContent).toContain('Target endFirst3 second');
		expect(pastedRange(view)?.payload).toMatchObject({ html, text: TEXT });
		expect(editorBindings['Mod-z']!(view.state, view.dispatch, view)).toBe(true);
		expect(notesShown((await save()).model)).toEqual(TARGET);
		expect(view.state.doc.textContent).not.toContain('First');
		expect(editorBindings['Mod-y']!(view.state, view.dispatch, view)).toBe(true);
		expect(notesShown((await save()).model)).toEqual([...TARGET, 'source one']);
		expect(read).toHaveBeenCalledTimes(1);
		expect(copy.getType).toHaveBeenCalledWith(format);
		expect(errors).toEqual([]);
	},
);

it('uses the local copy ahead of a custom format offered for the same token', async () => {
	const { view, local, save } = await open();
	const copy = item({ 'text/html': local, [COPY_FORMAT]: 'not the source' });
	clipboard(async () => [copy]);
	expect(await pasteClipboard(view)).toBe(true);
	expect(notesShown((await save()).model)).toEqual([...TARGET, 'source one']);
	expect(copy.getType).not.toHaveBeenCalledWith(COPY_FORMAT);
});

it.each(['disabled', 'text only', 'unmarked', 'invalid token', 'another item'])(
	'does not ask for the custom format when it is %s',
	async (reason) => {
		const { editor, view, html, data, save } = await open();
		if (reason === 'disabled') editor.customization = { copyBetweenWindows: false };
		const marked =
			reason === 'unmarked'
				? html.replace(COPY_ATTRIBUTE, 'data-changed')
				: reason === 'invalid token'
					? html.replace(/data-docx-copy="[^"]+"/, 'data-docx-copy="-"')
					: html;
		const formats = { 'text/html': marked, 'text/plain': TEXT };
		const custom = { [COPY_FORMAT]: data };
		const items =
			reason === 'another item' ? [item(formats), item(custom)] : [item({ ...formats, ...custom })];
		clipboard(async () => items);
		expect(await pasteClipboard(view, reason === 'text only')).toBe(true);
		for (const copy of items) expect(copy.getType).not.toHaveBeenCalledWith(COPY_FORMAT);
		const { model } = await save();
		expect(notesShown(model)).toEqual(TARGET);
		expect(blocksText(model.blocks)).toContain(TEXT);
	},
);

it('drops data still being checked when the host turns off copies between windows', async () => {
	const { editor, view, html, data, save } = await open();
	const custom = async () => {
		editor.customization = { copyBetweenWindows: false };
		return data;
	};
	clipboard(async () => [item({ 'text/html': html, [COPY_FORMAT]: custom })]);
	expect(await pasteClipboard(view)).toBe(true);
	expect(copiedParts(html)).toBeUndefined();
	const { model } = await save();
	expect(notesShown(model)).toEqual(TARGET);
	expect(blocksText(model.blocks)).toContain(TEXT);
});

it('honours the opt-out even after this page has received the copy', async () => {
	const { editor, view, html, data, save } = await open();
	const copy = item({ 'text/html': html, [COPY_FORMAT]: data });
	clipboard(async () => [copy]);
	expect(await pasteClipboard(view)).toBe(true);
	expect(notesShown((await save()).model)).toEqual([...TARGET, 'source one']);
	editor.customization = { copyBetweenWindows: false };
	copy.getType.mockClear();
	expect(await pasteClipboard(view)).toBe(true);
	expect(copy.getType).not.toHaveBeenCalledWith(COPY_FORMAT);
	const { model } = await save();
	expect(notesShown(model)).toEqual([...TARGET, 'source one']);
	expect(blocksText(model.blocks)).toContain(TEXT);
});

it.each([
	['another document', targetPackage],
	['a document with the same picture', sourcePackage],
] as const)('keeps cached pictures and charts out of %s after opt-out', async (_name, target) => {
	const from = await openPackage(await sourcePackage());
	const { editor, view, picturePositions, save } = await openPackage(await target());
	const { state } = from.view;
	const image = state.schema.nodes.image!;
	const { unsupported, widthPx, heightPx, chart } = newChartImage(newDocxChart());
	from.view.dispatch(
		state.tr.insert(placeOf(from.view, 'Source end') + 'Source'.length, [
			image.create({
				partName: 'word/media/note.png',
				contentType: 'image/png',
				widthPx: 16,
				heightPx: 8,
			}),
			image.create({ unsupported, widthPx, heightPx, chart: JSON.stringify(chart) }),
		]),
	);
	const { html, local, data } = windowCopy(from.view, 'Source', ' end');
	const foreign = item({ 'text/html': html, [COPY_FORMAT]: data });
	clipboard(async () => [foreign]);
	expect(await pasteClipboard(view)).toBe(true);
	expect(picturePositions()).toHaveLength(2);
	editor.customization = { copyBetweenWindows: false };
	foreign.getType.mockClear();
	expect(await pasteClipboard(view)).toBe(true);
	expect(foreign.getType).not.toHaveBeenCalledWith(COPY_FORMAT);
	expect(picturePositions()).toHaveLength(2);
	expect(view.state.doc.textContent).toContain('Source endSource end');
	// This page also has a local copy with the same picture stamp and drawing token.
	clipboard(async () => [item({ 'text/html': local })]);
	expect(await pasteClipboard(view)).toBe(true);
	expect(picturePositions()).toHaveLength(4);
	clipboard(async () => [foreign]);
	expect(await pasteClipboard(view)).toBe(true);
	expect(picturePositions()).toHaveLength(4);
	editor.customization = { copyBetweenWindows: true };
	expect(await pasteClipboard(view)).toBe(true);
	expect(picturePositions()).toHaveLength(6);
	const { model } = await save();
	expect(blocksText(model.blocks).match(/\[picture\]/g)).toHaveLength(6);
});

it('checks the size of the optional representation before decoding it', async () => {
	const { view, html, data, save } = await open();
	const text = vi.fn(async () => data);
	clipboard(async () => [
		{
			types: ['text/html', COPY_FORMAT],
			getType: async (format: string) =>
				format === COPY_FORMAT
					? { size: Number.MAX_SAFE_INTEGER, text }
					: { text: async () => html },
		},
	]);
	expect(await pasteClipboard(view)).toBe(true);
	expect(text).not.toHaveBeenCalled();
	expect(notesShown((await save()).model)).toEqual(TARGET);
});

it.each([
	['refused', new Error('denied')],
	['malformed', '{'],
	['unsupported', '{"version":8}'],
	[
		'unreadable',
		async () => {
			throw new Error('unreadable');
		},
	],
] as const)('falls back to HTML when the extra data is %s', async (_reason, bad) => {
	const { view, html, save } = await open();
	const copy = item({ 'text/html': html, 'text/plain': 'plain', [COPY_FORMAT]: bad });
	clipboard(async () => [copy]);
	expect(await pasteClipboard(view)).toBe(true);
	expect(copy.getType).toHaveBeenCalledWith(COPY_FORMAT);
	expect(copiedParts(html)).toBeUndefined();
	const { model } = await save();
	expect(notesShown(model)).toEqual(TARGET);
	expect(blocksText(model.blocks)).toContain(TEXT);
});

it('leaves the document alone when clipboard permission is denied', async () => {
	const { view } = await open();
	const { doc } = view.state;
	const denied = vi.fn(async () => {
		throw new DOMException('denied', 'NotAllowedError');
	});
	clipboard(denied);
	expect(await pasteClipboard(view)).toBe(false);
	expect(view.state.doc).toBe(doc);
	expect(denied).toHaveBeenCalledTimes(1);
});

it.each(['selection', 'document'])(
	'discards the pending paste when the %s changes while reading the extra data',
	async (change) => {
		const { view, html, data, save } = await open();
		const read = vi.fn(async () => {
			const { doc, tr } = view.state;
			view.dispatch(
				change === 'selection'
					? tr.setSelection(TextSelection.create(doc, 1))
					: tr.insertText('Q', 1, 2),
			);
			return data;
		});
		clipboard(async () => [item({ 'text/html': html, [COPY_FORMAT]: read })]);
		expect(await pasteClipboard(view)).toBe(false);
		expect(read).toHaveBeenCalledTimes(1);
		expect(view.state.doc.textContent).not.toContain('First');
		expect(copiedParts(html)).toBeUndefined();
		expect(notesShown((await save()).model)).toEqual(TARGET);
	},
);

it('includes the selected note in an async copy only when supported and enabled', async () => {
	const { from } = await open();
	const web = `web ${COPY_FORMAT}`;
	let supported = true;
	class Item {
		static supports = (format: string) => supported && format === web;
		constructor(readonly formats: Record<string, Blob>) {}
	}
	Object.defineProperty(globalThis, 'ClipboardItem', { configurable: true, value: Item });
	let written: Item[] = [];
	const write = async (items: Item[]) => {
		written = items;
	};
	Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { write } });
	expect(await copyOrCut(from.view, 'copy')).toBe(true);
	const { formats } = written[0]!;
	expect(formats[web]?.type).toBe(COPY_FORMAT);
	const text = await new Promise<string>((resolve, reject) => {
		const reader = new FileReader();
		reader.onload = () => resolve(String(reader.result));
		reader.onerror = () => reject(reader.error);
		reader.readAsText(formats[web]!);
	});
	expect(text).toContain('source one');
	expect(text).not.toContain('source two');
	supported = false;
	expect(await copyOrCut(from.view, 'copy')).toBe(true);
	expect(Object.keys(written[0]!.formats)).toEqual(['text/html', 'text/plain']);
	supported = true;
	from.editor.customization = { copyBetweenWindows: false };
	expect(await copyOrCut(from.view, 'copy')).toBe(true);
	expect(Object.keys(written[0]!.formats)).toEqual(['text/html', 'text/plain']);
});
