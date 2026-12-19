import { describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';

import type { PptxElement, PptxSlide } from '../../index';
import { applyLivePatch } from './collaboration-live-patch-target';
import {
	collaborationMedia,
	configureCollaborationMedia,
	HOST_MEDIA_LOADED_ORIGIN,
	YDOC_MEDIA_KEY,
} from './collaboration-media';
import { MAX_CONCURRENT_MEDIA_LOADS } from './collaboration-media-host';
import { reconcileSlidesInYDoc } from './collaboration-reconcile';
import { REMOTE_MEDIA_UNREADABLE } from './collaboration-remote-values';
import type { YDocLike, YjsFactories } from './collaboration-sync';
import { observeYDocSlides, readSlidesFromYDoc } from './collaboration-sync';

const factories = {
	createMap: () => new Y.Map(),
	createArray: () => new Y.Array(),
	createText: () => new Y.Text(),
} as unknown as YjsFactories;
const asDoc = (doc: Y.Doc): YDocLike => doc as unknown as YDocLike;

const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 1, 2, 3, 4]);
const dataUrlOf = (text: string, type = 'image/png'): string => `data:${type};base64,${btoa(text)}`;
/** A media id no other test uses: `blob:` URLs are remembered per page, not per room. */
const idOf = (first: string): string => first + crypto.randomUUID().replaceAll('-', '').slice(1);

const picture = (id: string, imageData: string): PptxElement =>
	({ type: 'picture', id, x: 0, y: 0, width: 1, height: 1, imageData }) as unknown as PptxElement;
const slideOf = (...elements: PptxElement[]): PptxSlide =>
	({ id: 's1', slideNumber: 1, elements }) as unknown as PptxSlide;
const entriesOf = (doc: Y.Doc): Y.Map<unknown> => doc.getMap(YDOC_MEDIA_KEY);
const read = (doc: Y.Doc): PptxSlide[] => readSlidesFromYDoc(asDoc(doc));
const write = (doc: Y.Doc, slides: PptxSlide[]): void =>
	reconcileSlidesInYDoc(slides, asDoc(doc), factories);
const shown = (doc: Y.Doc): unknown[] =>
	read(doc)[0]!.elements.map((element) => (element as { imageData?: unknown }).imageData);
/** What the room itself holds for each picture. */
const stored = (doc: Y.Doc): unknown[] =>
	(
		doc.getArray('pptx:slides').toJSON() as { elements: { imageData: unknown }[] }[]
	)[0]!.elements.map((element) => element.imageData);
/** Uploads of bytes already at hand finish within a macrotask. */
const settle = (): Promise<void> => new Promise((resolve) => setTimeout(resolve, 10));

function room(): { peer: Y.Doc; reader: Y.Doc } {
	const peer = new Y.Doc();
	const reader = new Y.Doc();
	for (const [from, to] of [
		[peer, reader],
		[reader, peer],
	] as const) {
		from.on('update', (update: Uint8Array, origin: unknown) => {
			if (origin !== 'remote') Y.applyUpdate(to, update, 'remote');
		});
	}
	return { peer, reader };
}

describe('host-stored media are never shared again by a reader', () => {
	for (const preferDataUrls of [false, true]) {
		for (const hasStore of [false, true]) {
			it(`puts the reference back (data URLs ${preferDataUrls}, own store ${hasStore})`, async () => {
				const { peer, reader } = room();
				const id = idOf('a');
				const storeMedia = vi.fn(async () => 'copy');
				configureCollaborationMedia(asDoc(reader), {
					loadMedia: async () => PNG,
					preferDataUrls,
					...(hasStore ? { storeMedia } : {}),
				});
				entriesOf(peer).set(id, { t: 'image/png', r: 'private-file' });
				write(peer, [slideOf(picture('p', `ooxml-media:${id}`))]);
				await vi.waitFor(() => expect(shown(reader)[0]).toMatch(/^(?:blob|data):/u));

				const slides = read(reader);
				entriesOf(peer).delete(id);
				write(reader, slides);
				await vi.waitFor(() => expect(entriesOf(peer).size).toBe(1));
				expect(entriesOf(peer).toJSON()).toEqual({
					[id]: { t: 'image/png', r: 'private-file', n: PNG.length },
				});
				expect(storeMedia).not.toHaveBeenCalled();
			});
		}
	}

	it('stores a file once, even when an undo brings it back after its entry was removed', async () => {
		const doc = new Y.Doc();
		const storeMedia = vi.fn(async () => `file-${storeMedia.mock.calls.length}`);
		configureCollaborationMedia(asDoc(doc), { storeMedia });
		const first = [slideOf(picture('p', dataUrlOf('first')))];
		write(doc, first);
		await vi.waitFor(() => expect(entriesOf(doc).size).toBe(1));
		write(doc, [slideOf(picture('q', dataUrlOf('second')))]);
		await vi.waitFor(() => expect(storeMedia).toHaveBeenCalledTimes(2));
		await settle();
		write(doc, first);
		await settle();
		expect([...entriesOf(doc).values()]).toEqual([{ t: 'image/png', r: 'file-1', n: 5 }]);
		expect(storeMedia).toHaveBeenCalledTimes(2);
	});
});

describe('data URLs belong to one document', () => {
	it('writes equal files as the same media whatever order they were read in', async () => {
		const { peer, reader } = room();
		const [low, high] = [idOf('1'), idOf('f')];
		entriesOf(peer).set(low, { t: 'image/png', r: 'low' });
		entriesOf(peer).set(high, { t: 'image/png', r: 'high' });
		write(peer, [slideOf(picture('p', `ooxml-media:${low}`), picture('q', `ooxml-media:${high}`))]);
		for (const [doc, slow] of [
			[peer, 'low'],
			[reader, 'high'],
		] as const) {
			configureCollaborationMedia(asDoc(doc), {
				preferDataUrls: true,
				loadMedia: async (reference) => {
					if (reference === slow) await settle();
					return PNG;
				},
			});
			await vi.waitFor(() =>
				expect(shown(doc)).toEqual([
					expect.stringMatching(/^data:/u),
					expect.stringMatching(/^data:/u),
				]),
			);
		}
		for (const doc of [reader, peer, reader]) {
			write(doc, read(doc));
			expect(stored(peer)).toEqual([`ooxml-media:${low}`, `ooxml-media:${low}`]);
		}
	});

	for (const [type, preferDataUrls] of [
		['image/png', true],
		['image/svg+xml', false],
	] as const) {
		it(`keeps each room's own token for equal ${type} files, also once one room is gone`, async () => {
			const rooms = [idOf('a'), idOf('b')].map((id) => {
				const doc = new Y.Doc();
				configureCollaborationMedia(asDoc(doc), { preferDataUrls });
				entriesOf(doc).set(id, { t: type, b: PNG });
				write(doc, [slideOf(picture('p', `ooxml-media:${id}`))]);
				expect(shown(doc)[0]).toMatch(/^data:/u);
				return { id, doc };
			});
			for (const { id, doc } of rooms) {
				write(doc, read(doc));
				await settle();
				expect(stored(doc)).toEqual([`ooxml-media:${id}`]);
				expect([...entriesOf(doc).keys()]).toEqual([id]);
				doc.destroy();
			}
		});
	}

	it('keeps a minted data URL out of live text patches', () => {
		const doc = new Y.Doc();
		const id = idOf('c');
		configureCollaborationMedia(asDoc(doc), { preferDataUrls: true });
		entriesOf(doc).set(id, { t: 'image/png', b: PNG });
		const text = { type: 'shape', id: 't', x: 0, y: 0, width: 1, height: 1, text: 'a' };
		write(doc, [slideOf(picture('p', `ooxml-media:${id}`), text as unknown as PptxElement)]);
		const url = shown(doc)[0];
		const textSegments = [
			{ text: 'a', style: {}, paragraphProperties: { bullet: { imageDataUrl: url } } },
		] as never;
		const patch = {
			slideId: 's1',
			elementId: 't',
			text: { value: 'ab', source: { textSegments } },
		};
		applyLivePatch(asDoc(doc), factories, patch, 100);
		const body = JSON.stringify(
			(
				(doc.getArray('pptx:slides').get(0) as Y.Map<Y.Array<Y.Map<Y.Text>>>)
					.get('elements')!
					.get(1)
					.get('textBody') as Y.Text
			).toDelta(),
		);
		expect(body).toContain(`ooxml-media:${id}`);
		expect(body).not.toContain('data:image');
	});
});

describe('reading host-stored media', () => {
	const withReference = (count = 1): { doc: Y.Doc; origins: unknown[] } => {
		const doc = new Y.Doc();
		const ids = Array.from({ length: count }, () => idOf('d'));
		doc.transact(() => {
			for (const id of ids) entriesOf(doc).set(id, { t: 'image/png', r: id });
		});
		write(doc, [slideOf(...ids.map((id) => picture(id, `ooxml-media:${id}`)))]);
		const origins: unknown[] = [];
		observeYDocSlides(asDoc(doc), (_events, transaction) => origins.push(transaction?.origin));
		return { doc, origins };
	};
	const codes = (doc: Y.Doc): unknown => read(doc)[0]!.warnings?.map((warning) => warning.code);

	it('reports a file that could not be read, and tries again with a new loader', async () => {
		const { doc, origins } = withReference();
		configureCollaborationMedia(asDoc(doc), { loadMedia: () => Promise.reject(new Error('503')) });
		expect(codes(doc)).toBeUndefined();
		await vi.waitFor(() => expect(origins).toEqual([HOST_MEDIA_LOADED_ORIGIN]));
		expect(codes(doc)).toEqual([REMOTE_MEDIA_UNREADABLE]);
		expect(read(doc)[0]!.warnings![0]!.message).toContain('could not be read');

		// The report is this participant's own view, not part of the deck.
		write(doc, read(doc));
		expect(JSON.stringify(doc.toJSON())).not.toContain(REMOTE_MEDIA_UNREADABLE);

		// Unrelated settings change nothing; a new loader has observers read the slides again.
		collaborationMedia(asDoc(doc)).configure({ localMediaUrl: () => undefined });
		configureCollaborationMedia(asDoc(doc), { loadMedia: async () => PNG });
		await vi.waitFor(() => expect(origins).toHaveLength(2));
		read(doc);
		await vi.waitFor(() => expect(shown(doc)[0]).toMatch(/^blob:/u));
		expect(codes(doc)).toBeUndefined();
	});

	it('reports a file this participant has no way to read', () => {
		const { doc } = withReference();
		expect(codes(doc)).toEqual([REMOTE_MEDIA_UNREADABLE]);
	});

	it('reads a few files at a time and reports files that arrive together once', async () => {
		const count = 60;
		const { doc, origins } = withReference(count);
		let active = 0;
		let most = 0;
		const loadMedia = vi.fn(async () => {
			most = Math.max(most, ++active);
			await Promise.resolve();
			active--;
			return PNG;
		});
		configureCollaborationMedia(asDoc(doc), { loadMedia });
		read(doc);
		await vi.waitFor(() =>
			expect(shown(doc).every((url) => String(url).startsWith('blob:'))).toBe(true),
		);
		expect(loadMedia).toHaveBeenCalledTimes(count);
		expect(most).toBe(MAX_CONCURRENT_MEDIA_LOADS);
		await vi.waitFor(() => expect(origins.length).toBeGreaterThan(0));
		expect(origins.length).toBeLessThanOrEqual(3);
	});
});
