import {
	configureCollaborationMedia,
	prepareSlidesForHostMedia,
	readSlidesForExport,
	writeSlidesToYDoc,
	YDOC_MEDIA_KEY,
	YDOC_SLIDES_KEY,
} from 'ooxml-core/pptx/editor/render/collaboration-sync';
import type {
	CollaborationConfig,
	CollaborationLivePatcher,
	ExternalCollaborationSession,
} from 'ooxml-ui/pptx';
import { readSlidesFromYDoc, reconcileSlidesInYDoc } from 'ooxml-ui/pptx';
import { PptxHandler } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';

import { createPptxViewer, PptxViewer } from '../PptxViewer';

const factories = {
	createMap: () => new Y.Map(),
	createArray: () => new Y.Array(),
	createText: () => new Y.Text(),
};
const pixel =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRz0AAAAASUVORK5CYII=';
const pngBytes = Uint8Array.from(Buffer.from(pixel.split(',')[1]!, 'base64'));
const secondMedia = 'data:image/png;base64,AQID';
const importedPixel =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGMIYGAAAAD0AFHPAznNAAAAAElFTkSuQmCC';
const importedBytes = Uint8Array.from(Buffer.from(importedPixel.split(',')[1]!, 'base64'));
const picture = (id: string, imageData = pixel) => ({
	id,
	type: 'image' as const,
	imageData,
	x: 10,
	y: 10,
	width: 100,
	height: 100,
});

async function openRoom(...pictures: ReturnType<typeof picture>[]) {
	const { handler, data } = await PptxHandler.create({ initialSlideCount: 1 });
	const source = new Y.Doc();
	const doc = new Y.Doc();
	configureCollaborationMedia(source, {
		storage: 'host-only',
		storeMedia: async ({ bytes }) => (bytes.length === 3 ? 'slow' : 'pixel'),
	});
	try {
		const slides = [{ ...data.slides[0]!, elements: pictures }];
		await prepareSlidesForHostMedia(slides, source);
		writeSlidesToYDoc(slides, source, factories);
		Y.applyUpdate(doc, Y.encodeStateAsUpdate(source));
	} finally {
		source.destroy();
	}
	const container = document.body.appendChild(document.createElement('div'));
	const viewer = createPptxViewer(container, { editable: true, googleFonts: false }) as PptxViewer;
	await viewer.loadFile(await handler.save(data.slides));
	let local: Record<string, unknown> | null = {};
	const session: ExternalCollaborationSession = {
		doc,
		getSnapshot: () => ({ status: 'connected', synced: true }),
		subscribe: () => () => {},
		awareness: {
			clientID: doc.clientID,
			getLocalState: () => local,
			setLocalState: (next) => {
				local = next;
			},
			setLocalStateField: (key, value) => {
				local = { ...local, [key]: value };
			},
			getStates: () => new Map(local ? [[doc.clientID, local]] : []),
			on: () => {},
			off: () => {},
		},
	};
	return {
		doc,
		viewer,
		start: (hostMedia?: CollaborationConfig['hostMedia']) =>
			viewer.startCollaboration({
				roomId: 'host-storage',
				serverUrl: 'ws://unused.invalid',
				userName: 'Viewer',
				role: 'collaborator',
				externalSession: session,
				hostMedia,
			}),
		close() {
			viewer.destroy();
			handler.dispose();
			doc.destroy();
			container.remove();
		},
	};
}

const idsInRoom = (doc: Y.Doc) => readSlidesFromYDoc(doc)[0]!.elements.map((element) => element.id);
const wireSlides = (doc: Y.Doc) => doc.getArray(YDOC_SLIDES_KEY).toJSON();
const pause = () => new Promise<void>((resolve) => setTimeout(resolve, 0));
function deferred<T>() {
	let resolve!: (value: T) => void;
	const promise = new Promise<T>((done) => {
		resolve = done;
	});
	return { promise, resolve };
}

describe('host-only media in the Vanilla viewer', () => {
	it('preserves a pending insertion when an existing picture finishes hydrating', async () => {
		const room = await openRoom(picture('existing'));
		const stored = deferred<string>();
		const downloaded = deferred<Uint8Array>();
		const storeMedia = vi.fn(() => stored.promise);
		const onWriteError = vi.fn();
		try {
			await room.start({
				storeMedia,
				loadMedia: () => downloaded.promise,
				onWriteError,
				preferDataUrls: true,
			});
			room.viewer.editor.getEditActions().insertElement(picture('inserted', secondMedia));
			await vi.waitFor(() => expect(storeMedia).toHaveBeenCalledOnce());
			const before = Y.encodeStateAsUpdate(room.doc);
			downloaded.resolve(pngBytes);
			await vi.waitFor(() =>
				expect(readSlidesForExport(room.doc)[0]!.elements[0]).toMatchObject({ imageData: pixel }),
			);
			expect(Y.encodeStateAsUpdate(room.doc)).toEqual(before);
			await expect(room.viewer.getContent()).rejects.toThrow('not been shared');
			stored.resolve('inserted');
			await vi.waitFor(() => expect(idsInRoom(room.doc)).toEqual(['existing', 'inserted']));
			expect(onWriteError).not.toHaveBeenCalled();
		} finally {
			stored.resolve('unused');
			downloaded.resolve(pngBytes);
			room.close();
		}
	});

	it.each([undefined, true])('saves before repaint (data URLs: %s)', async (preferDataUrls) => {
		const room = await openRoom(picture('existing'), picture('removed', secondMedia));
		const ready = deferred<Uint8Array>();
		const removed = deferred<Uint8Array>();
		const loadMedia = vi.fn(
			(reference: string) => (reference === 'pixel' ? ready : removed).promise,
		);
		const reopened = new PptxHandler();
		try {
			await room.start({ loadMedia, onWriteError: vi.fn(), preferDataUrls });
			expect(loadMedia).toHaveBeenCalledTimes(2);
			const [slide] = readSlidesFromYDoc(room.doc);
			reconcileSlidesInYDoc(
				[{ ...slide!, elements: slide!.elements.filter(({ id }) => id !== 'removed') }],
				room.doc,
				factories,
				'host',
			);
			await expect(room.viewer.getContent()).rejects.toThrow('not ready for export');
			const observed = vi.fn();
			room.doc.getArray(YDOC_SLIDES_KEY).observeDeep(observed);
			ready.resolve(pngBytes);
			await ready.promise;
			expect(readSlidesFromYDoc(room.doc)[0]!.elements[0]).toMatchObject({
				imageData: preferDataUrls ? pixel : expect.stringMatching(/^blob:/u),
			});
			expect(observed).not.toHaveBeenCalled();
			const beforeSave = Y.encodeStateAsUpdate(room.doc);
			const saved = await room.viewer.getContent();
			expect(Y.encodeStateAsUpdate(room.doc)).toEqual(beforeSave);
			const loaded = await reopened.load(Uint8Array.from(saved).buffer, {
				eagerDecodeImages: true,
				preferDataUrls: true,
			});
			expect(loaded.slides[0]!.elements).toContainEqual(
				expect.objectContaining({ imageData: pixel }),
			);
		} finally {
			ready.resolve(pngBytes);
			removed.resolve(new Uint8Array([1, 2, 3]));
			reopened.dispose();
			room.close();
		}
	});

	it('keeps an insertion the host reconciles past, and saves both once it is shared', async () => {
		const room = await openRoom();
		const stored = deferred<string>();
		const storeMedia = vi.fn(() => stored.promise);
		const reopened = new PptxHandler();
		try {
			await room.start({ storeMedia, onWriteError: vi.fn() });
			room.viewer.editor.getEditActions().insertElement(picture('unshared'));
			await vi.waitFor(() => expect(storeMedia).toHaveBeenCalledOnce());
			await expect(room.viewer.getContent()).rejects.toThrow('not been shared');
			const [slide] = readSlidesFromYDoc(room.doc);
			reconcileSlidesInYDoc([{ ...slide!, notes: 'Host notes' }], room.doc, factories);
			expect(room.viewer.getElements(0)).toMatchObject([{ id: 'unshared' }]);
			await pause();
			// Not a file without the picture the user still sees.
			await expect(room.viewer.getContent()).rejects.toThrow('not been shared');
			stored.resolve('stored');
			await vi.waitFor(() => expect(idsInRoom(room.doc)).toEqual(['unshared']));
			expect(storeMedia).toHaveBeenCalledOnce();
			const saved = await room.viewer.getContent();
			const loaded = await reopened.load(Uint8Array.from(saved).buffer, {
				eagerDecodeImages: true,
			});
			expect(loaded.slides[0]!.notes).toBe('Host notes');
			expect(loaded.slides[0]!.elements).toHaveLength(1);
		} finally {
			stored.resolve('unused');
			reopened.dispose();
			room.close();
		}
	});

	it('shares a picture although a drag was given up while it uploaded', async () => {
		const room = await openRoom(picture('existing'));
		const stored = deferred<string>();
		const storeMedia = vi.fn(() => stored.promise);
		try {
			await room.start({ storeMedia, loadMedia: async () => pngBytes, onWriteError: vi.fn() });
			await vi.waitFor(() => expect(readSlidesForExport(room.doc)).toHaveLength(1));
			room.viewer.editor.getEditActions().insertElement(picture('inserted', secondMedia));
			await vi.waitFor(() => expect(storeMedia).toHaveBeenCalledOnce());
			const patcher = (
				room.viewer as unknown as {
					sessions: { getCollaborationLivePatcher(): CollaborationLivePatcher };
				}
			).sessions.getCollaborationLivePatcher();
			const slideId = room.viewer.getSlides()[0]!.id;
			patcher.patchGeometry(slideId, 'existing', { x: 90 });
			patcher.patchGeometry(slideId, 'existing', { x: 10 });
			patcher.flush();
			stored.resolve('stored');
			await vi.waitFor(() => expect(idsInRoom(room.doc)).toEqual(['existing', 'inserted']), 5000);
			expect(storeMedia).toHaveBeenCalledOnce();
			await expect(room.viewer.getContent()).resolves.toBeInstanceOf(Uint8Array);
		} finally {
			stored.resolve('unused');
			room.close();
		}
	});

	it.each([false, true])(
		'releases the viewer storage callback on detach (core policy: %s)',
		async (withCorePolicy) => {
			const room = await openRoom();
			const viewerStore = vi.fn(async () => 'old-viewer');
			const coreStore = vi.fn(async () => 'core');
			try {
				if (withCorePolicy)
					configureCollaborationMedia(room.doc, { storage: 'host-only', storeMedia: coreStore });
				await room.start({ storeMedia: viewerStore, onWriteError: vi.fn() });
				room.viewer.stopCollaboration();
				await room.start();
				room.viewer.editor.getEditActions().insertElement(picture('new-picture'));
				await vi.waitFor(() => expect(idsInRoom(room.doc)).toContain('new-picture'));
				expect(viewerStore).not.toHaveBeenCalled();
				expect(coreStore).toHaveBeenCalledTimes(withCorePolicy ? 1 : 0);
			} finally {
				room.close();
			}
		},
	);

	it.each([undefined, true])(
		'Reuse Slides waits for destination media but never uploads it, even after reorder (data: %s)',
		async (preferDataUrls) => {
			const room = await openRoom(picture('existing'));
			const incoming = deferred<Uint8Array>();
			const { handler, data } = await PptxHandler.create({ initialSlideCount: 1 });
			const reopened = new PptxHandler();
			const noLoader = new Y.Doc();
			const loadMedia = vi.fn(() => incoming.promise);
			const storeMedia = vi.fn(async () => undefined);
			const onWriteError = vi.fn();
			try {
				await room.start({ loadMedia, storeMedia, onWriteError, preferDataUrls });
				const before = Y.encodeStateAsUpdate(room.doc);
				const [destination] = wireSlides(room.doc);
				const file = Uint8Array.from(await handler.save(data.slides)).buffer;
				await expect(room.viewer.importSlides(file, [0])).rejects.toThrow('not ready for export');
				expect(Y.encodeStateAsUpdate(room.doc)).toEqual(before);
				incoming.resolve(pngBytes);
				await vi.waitFor(() =>
					expect(readSlidesFromYDoc(room.doc)[0]!.elements[0]).toMatchObject({
						imageData: preferDataUrls ? pixel : expect.stringMatching(/^blob:/u),
					}),
				);
				await room.viewer.importSlides(file, [0]);
				await vi.waitFor(() => expect(wireSlides(room.doc)).toHaveLength(2));
				const blankId = wireSlides(room.doc)[1].id;
				room.viewer.moveSlide(0, 1);
				await vi.waitFor(() =>
					expect(wireSlides(room.doc).map(({ id }) => id)).toEqual([blankId, destination.id]),
				);
				await room.viewer.importSlides(file, [0]);
				await vi.waitFor(() => expect(wireSlides(room.doc)).toHaveLength(3));
				const slides = wireSlides(room.doc);
				const index = slides.findIndex(({ id }) => id === destination.id);
				expect(index).toBeGreaterThanOrEqual(1);
				expect(slides[index].elements).toEqual(destination.elements);
				Y.applyUpdate(noLoader, Y.encodeStateAsUpdate(room.doc));
				expect(readSlidesFromYDoc(noLoader)[index]!.elements[0]).toMatchObject({
					imageData: destination.elements[0].imageData,
				});
				const saved = await room.viewer.getContent();
				const loaded = await reopened.load(Uint8Array.from(saved).buffer, {
					eagerDecodeImages: true,
					preferDataUrls: true,
				});
				expect(loaded.slides.map(({ elements }) => elements.length)).toEqual(
					slides.map(({ elements }) => elements.length),
				);
				expect(loaded.slides[index]!.elements[0]).toMatchObject({ imageData: pixel });
				expect(loadMedia).toHaveBeenCalledOnce();
				expect(storeMedia).not.toHaveBeenCalled();
				expect(onWriteError).not.toHaveBeenCalled();
			} finally {
				incoming.resolve(pngBytes);
				noLoader.destroy();
				reopened.dispose();
				handler.dispose();
				room.close();
			}
		},
	);

	it.each([false, true])(
		'Reuse Slides only uploads new source media and can retry (data: %s)',
		async (preferDataUrls) => {
			const room = await openRoom(picture('existing'));
			const { handler, data } = await PptxHandler.create({ initialSlideCount: 1 });
			const reopened = new PptxHandler();
			const onWriteError = vi.fn();
			const storeMedia = vi
				.fn()
				.mockRejectedValueOnce(new Error('Upload declined'))
				.mockResolvedValueOnce('imported-pixel');
			try {
				await room.start({
					storeMedia,
					onWriteError,
					preferDataUrls,
					loadMedia: async () => pngBytes,
				});
				await vi.waitFor(() =>
					expect(readSlidesForExport(room.doc)[0]!.elements[0]).toMatchObject({ imageData: pixel }),
				);
				const source = [{ ...data.slides[0]!, elements: [picture('new source', importedPixel)] }];
				const file = Uint8Array.from(await handler.save(source)).buffer;
				const before = Y.encodeStateAsUpdate(room.doc);
				const shownIds = room.viewer.getSlides().map(({ id }) => id);
				const [destination] = wireSlides(room.doc);
				await expect(room.viewer.importSlides(file, [0])).rejects.toThrow('Upload declined');
				expect(storeMedia.mock.calls).toEqual([[{ bytes: importedBytes, type: 'image/png' }]]);
				expect(Y.encodeStateAsUpdate(room.doc)).toEqual(before);
				expect(room.viewer.getSlides().map(({ id }) => id)).toEqual(shownIds);
				await room.viewer.importSlides(file, [0]);
				await vi.waitFor(() => expect(wireSlides(room.doc)).toHaveLength(2));
				expect(wireSlides(room.doc)[0]).toEqual(destination);
				const newToken = wireSlides(room.doc)[1].elements[0].imageData as string;
				expect(newToken).toMatch(/^ooxml-media:/u);
				expect(room.doc.getMap(YDOC_MEDIA_KEY).get(newToken.slice('ooxml-media:'.length))).toEqual({
					t: 'image/png',
					r: 'imported-pixel',
					n: importedBytes.length,
				});
				expect(storeMedia.mock.calls).toEqual(
					Array(2).fill([{ bytes: importedBytes, type: 'image/png' }]),
				);
				const saved = await room.viewer.getContent();
				const loaded = await reopened.load(Uint8Array.from(saved).buffer, {
					eagerDecodeImages: true,
					preferDataUrls: true,
				});
				expect(loaded.slides.map(({ elements }) => elements[0])).toEqual([
					expect.objectContaining({ imageData: pixel }),
					expect.objectContaining({ imageData: importedPixel }),
				]);
				expect(onWriteError).not.toHaveBeenCalled();
			} finally {
				reopened.dispose();
				handler.dispose();
				room.close();
			}
		},
	);
});
