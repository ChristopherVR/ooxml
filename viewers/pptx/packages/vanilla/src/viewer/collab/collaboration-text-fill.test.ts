import type { TablePptxElement, TextPptxElement, TextStyle } from 'ooxml-core/pptx';
import {
	prepareSlidesForHostMedia,
	readSlidesForExport,
	writeSlidesToYDoc,
	YDOC_MEDIA_KEY,
	YDOC_SLIDES_KEY,
	type YTextLike,
} from 'ooxml-core/pptx/editor/render/collaboration-sync';
import {
	applyInlineListTabIndent,
	applyTextStyleUpdate,
	type ExternalCollaborationSession,
} from 'ooxml-ui/pptx';
import { PptxHandler } from 'pptx-viewer-core';
import { expect, it, vi } from 'vitest';
import * as Y from 'yjs';

import { createPptxViewer } from '../PptxViewer';

const factories = {
	createMap: () => new Y.Map(),
	createArray: () => new Y.Array(),
	createText: () => new Y.Text(),
};
const inline =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRz0AAAAASUVORK5CYII=';
const bytes = Uint8Array.from(Buffer.from(inline.split(',')[1]!, 'base64'));
const hostId = 'a'.repeat(32);
const roomId = '1'.repeat(32);
const hostEntry = { t: 'image/png', r: 'host-ref', n: bytes.length };
const roomEntry = { t: 'image/png', b: bytes };
const hostToken = `ooxml-media:${hostId}`;
const roomToken = `ooxml-media:${roomId}`;
const fills = [inline, hostToken, roomToken];
const textbox: TextPptxElement = {
	id: 'mixed-list',
	type: 'text',
	x: 10,
	y: 10,
	width: 350,
	height: 50,
	text: 'Inline Hosted Room',
	textSegments: [
		{ text: 'Inline ', style: { textFillBlipUrl: inline }, bulletInfo: { char: '•' } },
		{ text: 'Hosted ', style: { textFillBlipUrl: hostToken } },
		{ text: 'Room', style: { textFillBlipUrl: roomToken } },
	],
};

function wireRuns(doc: Y.Doc) {
	const slide = doc.getArray<Y.Map<unknown>>(YDOC_SLIDES_KEY).get(0);
	const box = (slide.get('elements') as Y.Array<Y.Map<unknown>>).get(0);
	return (box.get('textBody') as YTextLike).toDelta().map(({ insert, attributes }) => ({
		text: insert as string,
		style: JSON.parse(typeof attributes?.s === 'string' ? attributes.s : '{}') as TextStyle,
		level: attributes?.pl,
	}));
}

function externalSession(doc: Y.Doc): ExternalCollaborationSession {
	let local: Record<string, unknown> | null = {};
	return {
		doc,
		getSnapshot: () => ({ status: 'connected', synced: true }),
		subscribe: () => () => {},
		awareness: {
			clientID: doc.clientID,
			getLocalState: () => local,
			setLocalState: (state) => {
				local = state;
			},
			setLocalStateField: (key, value) => {
				local = { ...local, [key]: value };
			},
			getStates: () => new Map(),
			on: () => {},
			off: () => {},
		},
	};
}

it.each([
	['underline', false],
	['underline', true],
	['Tab', false],
	['Tab', true],
	['cloned indent', false],
	['cloned indent', true],
	['split run', false],
	['split run', true],
] as const)(
	'preserves same-byte inline, hosted and room text fills through %s (data URLs: %s)',
	async (operation, preferDataUrls) => {
		const doc = new Y.Doc();
		const peer = new Y.Doc();
		const container = document.body.appendChild(document.createElement('div'));
		const viewer = createPptxViewer(container, {
			editable: true,
			googleFonts: false,
			autosave: false,
		});
		const { handler, data } = await PptxHandler.create({ initialSlideCount: 1 });
		const storeMedia = vi.fn(async () => 'unexpected-upload');
		const onWriteError = vi.fn();
		try {
			await viewer.loadFile(await handler.save(data.slides));
			const media = doc.getMap(YDOC_MEDIA_KEY);
			media.set(hostId, hostEntry);
			media.set(roomId, roomEntry);
			writeSlidesToYDoc([{ ...data.slides[0]!, elements: [textbox] }], doc, factories);
			Y.applyUpdate(peer, Y.encodeStateAsUpdate(doc));
			const displayed = () =>
				(viewer.getSlides()[0]?.elements[0] as TextPptxElement | undefined)?.textSegments?.map(
					({ style }) => style.textFillBlipUrl,
				);
			await viewer.startCollaboration({
				roomId: 'mixed-text-fill',
				serverUrl: 'ws://unused.invalid',
				userName: 'Viewer',
				role: 'collaborator',
				hostMedia: { storeMedia, loadMedia: async () => bytes, onWriteError, preferDataUrls },
				externalSession: externalSession(doc),
			});
			const displayPrefix = preferDataUrls ? /^data:image\/png[;,]/u : /^blob:/u;
			await vi.waitFor(() =>
				expect(displayed()).toEqual([
					inline,
					expect.stringMatching(displayPrefix),
					expect.stringMatching(displayPrefix),
				]),
			);
			expect(wireRuns(doc).map(({ style }) => style.textFillBlipUrl)).toEqual(fills);

			const urls = displayed()!;
			const [slide] = viewer.getSlides();
			const element = slide.elements[0] as TextPptxElement;
			let expected = fills;
			if (operation === 'Tab') {
				container
					.querySelector('[data-pptx-viewport] [data-element-id="mixed-list"]')!
					.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
				const editor = container.querySelector<HTMLElement>('[data-inline-editor]')!;
				const walker = document.createTreeWalker(editor, NodeFilter.SHOW_TEXT);
				let start = walker.nextNode();
				while (start && start.textContent !== 'Inline ') start = walker.nextNode();
				expect(start).not.toBeNull();
				const range = document.createRange();
				range.setStart(start!, 0);
				range.collapse(true);
				window.getSelection()!.removeAllRanges();
				window.getSelection()!.addRange(range);
				editor.dispatchEvent(new KeyboardEvent('keydown', { key: 'Tab', bubbles: true }));
				editor.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
				await vi.waitFor(() => expect(wireRuns(doc)[0].level).toBe('1'));
			} else if (operation === 'cloned indent') {
				const indented = applyInlineListTabIndent(
					element.textSegments!,
					{ start: 0, end: 0 },
					'demote',
				);
				if (!indented.handled || !indented.changed)
					throw new Error('Expected Tab to indent the list');
				await viewer.updateElements([
					{
						slideId: slide.id,
						elementId: element.id,
						patch: {
							textSegments: indented.textSegments,
						},
					},
				]);
				await vi.waitFor(() => expect(wireRuns(doc)[0].level).toBe('1'));
			} else if (operation === 'underline') {
				const [first, ...rest] = structuredClone(element.textSegments!);
				await viewer.updateElements([
					{
						slideId: slide.id,
						elementId: element.id,
						patch: {
							textSegments: [{ ...first, style: { ...first.style, underline: true } }, ...rest],
						},
					},
				]);
				await vi.waitFor(() => expect(wireRuns(doc)[0].style.underline).toBe(true));
			} else {
				const { patch } = applyTextStyleUpdate(
					element,
					{ italic: true },
					{
						startSegIdx: 1,
						startOffset: 0,
						endSegIdx: 1,
						endOffset: 4,
					},
				);
				await viewer.updateElements([{ slideId: slide.id, elementId: element.id, patch }]);
				await vi.waitFor(() =>
					expect(wireRuns(doc)[1]).toMatchObject({ text: 'Host', style: { italic: true } }),
				);
				expected = [inline, hostToken, hostToken, roomToken];
			}

			Y.applyUpdate(peer, Y.encodeStateAsUpdate(doc));
			const runs = wireRuns(peer);
			expect(runs.map(({ text }) => text).join('')).toBe(textbox.text);
			expect(runs.map(({ style }) => style.textFillBlipUrl)).toEqual(expected);
			expect(peer.getMap(YDOC_MEDIA_KEY).toJSON()).toEqual({
				[hostId]: hostEntry,
				[roomId]: roomEntry,
			});
			expect(storeMedia).not.toHaveBeenCalled();
			expect(onWriteError).not.toHaveBeenCalled();
			const exported = readSlidesForExport(doc)[0].elements[0] as TextPptxElement;
			expect(exported.textSegments?.every(({ style }) => style.textFillBlipUrl === inline)).toBe(
				true,
			);
			if (preferDataUrls && operation === 'underline') {
				const hosted = urls[1]!;
				expect(new Set(urls).size).toBe(3);
				expect(hosted.split(',')[1]).toBe(inline.split(',')[1]);
				const foreign = new Y.Doc();
				try {
					const slide = {
						id: 'foreign',
						rId: 'rId1',
						slideNumber: 1,
						elements: [
							{
								...textbox,
								textSegments: [{ text: 'Copied', style: { textFillBlipUrl: hosted } }],
							},
						],
					};
					expect(() => writeSlidesToYDoc([slide], foreign, factories)).toThrow(
						'different or closed room',
					);
					expect(foreign.getMap(YDOC_MEDIA_KEY).size).toBe(0);
					await expect(prepareSlidesForHostMedia([slide], doc)).resolves.toBeUndefined();
					expect(storeMedia).not.toHaveBeenCalled();
				} finally {
					foreign.destroy();
				}
			}
		} finally {
			viewer.destroy();
			handler.dispose();
			peer.destroy();
			doc.destroy();
			container.remove();
		}
	},
);

it.each([false, true])('preserves a public table-cell run split (data URLs: %s)', async (mode) => {
	const doc = new Y.Doc();
	const peer = new Y.Doc();
	const options = { editable: true, googleFonts: false, autosave: false } as const;
	const writerRoot = document.body.appendChild(document.createElement('div'));
	const readerRoot = document.body.appendChild(document.createElement('div'));
	const writer = createPptxViewer(writerRoot, options);
	const reader = createPptxViewer(readerRoot, options);
	const { handler, data } = await PptxHandler.create({ initialSlideCount: 1 });
	const storeMedia = vi.fn(async () => 'unexpected-upload');
	const onWriteError = vi.fn();
	const cell = {
		text: textbox.text!,
		textSegments: textbox.textSegments!.map(({ text, style }) => ({ text, style })),
		style: { fillMode: 'image' as const, backgroundImageFillData: hostToken },
	};
	const table: TablePptxElement = {
		id: 'mixed-table',
		type: 'table',
		x: 10,
		y: 10,
		width: 350,
		height: 50,
		tableData: { columnWidths: [1], rows: [{ cells: [cell] }] },
	};
	const cellOf = (tableData: TablePptxElement['tableData']) => tableData!.rows[0]!.cells[0]!;
	const wireCell = (room: Y.Doc) => {
		const slide = room.getArray<Y.Map<unknown>>(YDOC_SLIDES_KEY).get(0);
		const element = (slide.get('elements') as Y.Array<Y.Map<unknown>>).get(0);
		return cellOf(JSON.parse(element.get('_td') as string));
	};
	const displayed = (viewer: typeof writer) =>
		cellOf((viewer.getSlides()[0]!.elements[0] as TablePptxElement).tableData);
	const sources = (value: ReturnType<typeof cellOf>) =>
		value.textSegments?.map(({ style }) => style.textFillBlipUrl);
	const replicate = () => Y.applyUpdate(peer, Y.encodeStateAsUpdate(doc));
	const displayPrefix = mode ? /^data:image\/png[;,]/u : /^blob:/u;
	const displayMedia = expect.stringMatching(displayPrefix);
	try {
		const file = await handler.save(data.slides);
		await writer.loadFile(file);
		await reader.loadFile(file);
		const entries = { [hostId]: hostEntry, [roomId]: roomEntry };
		for (const [id, entry] of Object.entries(entries)) doc.getMap(YDOC_MEDIA_KEY).set(id, entry);
		writeSlidesToYDoc([{ ...data.slides[0]!, elements: [table] }], doc, factories);
		replicate();
		const config = {
			roomId: 'mixed-table-fill',
			serverUrl: 'ws://unused.invalid',
			hostMedia: { storeMedia, loadMedia: async () => bytes, onWriteError, preferDataUrls: mode },
		};
		await writer.startCollaboration({
			...config,
			userName: 'Writer',
			role: 'collaborator',
			externalSession: externalSession(doc),
		});
		await reader.startCollaboration({
			...config,
			userName: 'Reader',
			role: 'viewer',
			externalSession: externalSession(peer),
		});
		await vi.waitFor(() => {
			for (const viewer of [writer, reader]) {
				expect(sources(displayed(viewer))).toEqual([inline, displayMedia, displayMedia]);
			}
		});
		expect(sources(wireCell(doc))).toEqual(fills);

		const slide = writer.getSlides()[0]!;
		const tableData = structuredClone((slide.elements[0] as TablePptxElement).tableData);
		const [a, b, c] = cellOf(tableData).textSegments!;
		cellOf(tableData).textSegments = [
			a!,
			{ ...b!, text: 'Host', style: { ...b!.style, italic: true } },
			{ ...b!, text: 'ed ' },
			c!,
		];
		await writer.updateElements([{ slideId: slide.id, elementId: table.id, patch: { tableData } }]);
		await vi.waitFor(() => expect(wireCell(doc).textSegments?.[1]?.style.italic).toBe(true));
		replicate();
		await vi.waitFor(() =>
			expect(displayed(reader).textSegments?.map(({ text }) => text)).toEqual([
				'Inline ',
				'Host',
				'ed ',
				'Room',
			]),
		);
		expect(sources(wireCell(peer))).toEqual([inline, hostToken, hostToken, roomToken]);
		expect(wireCell(peer).style?.backgroundImageFillData).toBe(hostToken);
		const urls = sources(displayed(reader))!;
		expect(new Set(urls).size).toBe(3);
		expect(urls[1]).toBe(urls[2]);
		const background = displayed(reader).style?.backgroundImageFillData;
		expect(background).toBe(urls[1]);
		const td = readerRoot.querySelector<HTMLElement>('[data-pptx-viewport] td');
		expect(td?.style.backgroundImage).toContain(background);
		expect(peer.getMap(YDOC_MEDIA_KEY).toJSON()).toEqual(entries);
		expect(doc.getMap(YDOC_MEDIA_KEY).toJSON()).toEqual(entries);
		expect(storeMedia).not.toHaveBeenCalled();
		expect(onWriteError).not.toHaveBeenCalled();
		const exported = readSlidesForExport(doc)[0]!.elements[0] as TablePptxElement;
		expect(sources(cellOf(exported.tableData))).toEqual([inline, inline, inline, inline]);
		expect(cellOf(exported.tableData).style?.backgroundImageFillData).toBe(inline);
	} finally {
		writer.destroy();
		reader.destroy();
		handler.dispose();
		doc.destroy();
		peer.destroy();
		writerRoot.remove();
		readerRoot.remove();
	}
});
