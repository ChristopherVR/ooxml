import type { PptxElement, PptxSlide } from '../../index';
import { PptxHandler, replacePicturePatch } from '../../index';
import { otherPixel, pictureDeck } from '../../__tests__/helpers/package-collaboration';
import { afterEach, describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';

import { assetKey, getAssetsMap } from './collaboration-assets';
import {
	attachCollaborationMedia,
	collaborationMedia,
	configureCollaborationMedia,
	HOST_MEDIA_LOADED_ORIGIN,
	type HostMedia,
	MAX_MEDIA_REFERENCE_LENGTH,
	MAX_SHARED_MEDIA_BYTES,
	YDOC_MEDIA_KEY,
} from './collaboration-media';
import { forgetMediaUrl, rememberMediaUrl } from './collaboration-media-token';
import { reconcileSlidesInYDoc } from './collaboration-reconcile';
import {
	REMOTE_MEDIA_UNSENT,
	REMOTE_MEDIA_WITHHELD,
	REMOTE_VALUE_REJECTED,
} from './collaboration-remote-values';
import type { YDocLike, YjsFactories } from './collaboration-sync';
import {
	notePublishing,
	observeYDocSlides,
	prepareSlidesForHostMedia,
	readSlidesForExport,
	readSlidesFromYDoc,
	roomSpace,
	writeSlidesToYDoc,
	YDOC_SLIDES_KEY,
} from './collaboration-sync';

const factories: YjsFactories = {
	createMap: () => new Y.Map() as unknown as ReturnType<YjsFactories['createMap']>,
	createArray: () => new Y.Array() as unknown as ReturnType<YjsFactories['createArray']>,
	createText: () => new Y.Text() as unknown as ReturnType<YjsFactories['createText']>,
};
const asDoc = (doc: Y.Doc): YDocLike => doc as unknown as YDocLike;

const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 1, 2, 3, 4]);
const MP4 = new Uint8Array([0, 0, 0, 0x20, 0x66, 0x74, 0x79, 0x70, 9, 9]);
const dataUrlOf = (bytes: Uint8Array, type: string): string =>
	`data:${type};base64,${btoa(String.fromCharCode(...bytes))}`;

const urls: string[] = [];
function objectUrl(bytes: Uint8Array, type: string): string {
	const url = URL.createObjectURL(new Blob([bytes.slice()], { type }));
	urls.push(url);
	return url;
}
afterEach(() => {
	for (const url of urls.splice(0)) {
		URL.revokeObjectURL(url);
	}
});

/** Two participants of one room: every update of either reaches the other at once. */
function room(): { sharer: Y.Doc; joiner: Y.Doc } {
	const sharer = new Y.Doc();
	const joiner = new Y.Doc();
	sharer.on('update', (update: Uint8Array, origin: unknown) => {
		if (origin !== 'remote') Y.applyUpdate(joiner, update, 'remote');
	});
	joiner.on('update', (update: Uint8Array, origin: unknown) => {
		if (origin !== 'remote') Y.applyUpdate(sharer, update, 'remote');
	});
	return { sharer, joiner };
}

const slideOf = (...elements: unknown[]): PptxSlide =>
	({ id: 's1', slideNumber: 1, elements }) as unknown as PptxSlide;
const picture = (imageData: string, extra: Record<string, unknown> = {}): PptxElement =>
	({
		type: 'picture',
		id: 'pic',
		x: 0,
		y: 0,
		width: 10,
		height: 10,
		imagePath: 'ppt/media/image1.png',
		imageData,
		...extra,
	}) as unknown as PptxElement;
const mediaEntries = (doc: Y.Doc): Y.Map<unknown> => doc.getMap(YDOC_MEDIA_KEY);

function deferredBytes() {
	let resolve!: (bytes: Uint8Array) => void;
	const promise = new Promise<Uint8Array>((done) => {
		resolve = done;
	});
	return { promise, resolve };
}

async function bytesOf(url: string | undefined): Promise<Uint8Array> {
	expect(url).toBeTypeOf('string');
	return new Uint8Array(await (await fetch(url!)).arrayBuffer());
}

function firstElement(doc: Y.Doc): Record<string, unknown> {
	return readSlidesFromYDoc(asDoc(doc))[0]!.elements[0] as unknown as Record<string, unknown>;
}

describe('collaboration media: host-only writes', () => {
	it('keeps the previous picture until storage succeeds and sends a large replacement as one small update', async () => {
		const { sharer, joiner } = room();
		const doc = asDoc(sharer);
		const old = 'https://linked.test/old.png';
		const bytes = new Uint8Array(5 * 1024 * 1024);
		const source = objectUrl(bytes, 'image/png');
		const replacement = [slideOf(picture(source, { imageDataEdited: true }))];
		const storeMedia = vi
			.fn<(media: HostMedia) => Promise<string | undefined>>()
			.mockRejectedValueOnce(new Error('offline'))
			.mockResolvedValue('artifact-file');
		configureCollaborationMedia(doc, { storage: 'host-only', storeMedia });
		configureCollaborationMedia(asDoc(joiner), { loadMedia: async () => bytes });
		writeSlidesToYDoc([slideOf(picture(old))], doc, factories);
		const before = Y.encodeStateAsUpdate(sharer);
		const updates = vi.fn();
		sharer.on('update', updates);

		expect(() => reconcileSlidesInYDoc(replacement, doc, factories)).toThrow('Prepare');
		await expect(prepareSlidesForHostMedia(replacement, doc)).rejects.toThrow('offline');
		expect(Y.encodeStateAsUpdate(sharer)).toEqual(before);
		expect(firstElement(joiner).imageData).toBe(old);
		expect(updates).not.toHaveBeenCalled();

		await prepareSlidesForHostMedia(replacement, doc);
		expect(updates).not.toHaveBeenCalled();
		reconcileSlidesInYDoc(replacement, doc, factories);
		expect(updates).toHaveBeenCalledTimes(1);
		expect(Y.encodeStateAsUpdate(sharer).byteLength).toBeLessThan(1024);
		expect([...mediaEntries(joiner).values()]).toEqual([
			{ t: 'image/png', r: 'artifact-file', n: bytes.length },
		]);
		firstElement(joiner);
		await vi.waitFor(() => expect(firstElement(joiner).imageData).toMatch(/^blob:/u));
		const loaded = await bytesOf(firstElement(joiner).imageData as string);
		expect(Buffer.from(loaded).equals(Buffer.from(bytes))).toBe(true);
		sharer.destroy();
		joiner.destroy();
	});

	it('exports local blob bytes after publishing without reading them back from the host', async () => {
		const sharer = new Y.Doc();
		const doc = asDoc(sharer);
		const source = objectUrl(PNG, 'image/png');
		try {
			configureCollaborationMedia(doc, { storage: 'host-only', storeMedia: async () => 'file' });
			const slides = [slideOf(picture(source))];
			await prepareSlidesForHostMedia(slides, doc);
			writeSlidesToYDoc(slides, doc, factories);
			expect(firstElement(sharer).imageData).toBe(source);
			const exported = readSlidesForExport(doc)[0].elements[0] as { imageData?: string };
			expect(exported.imageData).toMatch(/^data:image\/png;base64,/u);
			expect(await bytesOf(exported.imageData)).toEqual(PNG);
		} finally {
			sharer.destroy();
		}
	});

	it('refuses to export resolved room media that cannot fill its picture field', async () => {
		const { sharer, joiner } = room();
		const peer = asDoc(joiner);
		const id = '1'.repeat(32);
		const loadMedia = vi.fn(async () => MP4);
		try {
			configureCollaborationMedia(peer, { loadMedia });
			mediaEntries(sharer).set(id, { t: 'video/mp4', r: 'video' });
			writeSlidesToYDoc([slideOf(picture(`ooxml-media:${id}`))], asDoc(sharer), factories);
			const before = Y.encodeStateAsUpdate(joiner);
			expect(() => readSlidesForExport(peer)).toThrow('not ready for export');
			await vi.waitFor(() => expect(collaborationMedia(peer).resolve(id)).toHaveProperty('url'));
			expect(() => readSlidesForExport(peer)).toThrow('not ready for export');
			expect(loadMedia).toHaveBeenCalledOnce();
			expect(Y.encodeStateAsUpdate(joiner)).toEqual(before);
		} finally {
			joiner.destroy();
			sharer.destroy();
		}
	});

	it('saves a self-contained PPTX from a second client that reads a hosted replacement', async () => {
		const file = await pictureDeck();
		const { sharer, joiner } = room();
		const editor = new PptxHandler();
		const peer = new PptxHandler();
		const standalone = new PptxHandler();
		try {
			const { slides } = await editor.load(file.slice().buffer);
			await peer.load(file.slice().buffer);
			const slide = slides[0]!;
			const image = slide.elements[0]!;
			if (image.type !== 'picture' && image.type !== 'image') throw Error('Expected a picture');
			const replacement = [
				{ ...slide, isDirty: true, elements: [{ ...image, ...replacePicturePatch(otherPixel) }] },
			];
			let stored: Uint8Array | undefined;
			const doc = asDoc(sharer);
			configureCollaborationMedia(doc, {
				storage: 'host-only',
				storeMedia: async ({ bytes }) => {
					stored = bytes;
					return 'replacement';
				},
			});
			configureCollaborationMedia(asDoc(joiner), {
				preferDataUrls: true,
				loadMedia: async (id) => (id === 'replacement' ? stored : undefined),
			});
			await prepareSlidesForHostMedia(replacement, doc);
			writeSlidesToYDoc(replacement, doc, factories);
			expect(() => readSlidesForExport(asDoc(joiner))).toThrow('not ready for export');
			await vi.waitFor(() => expect(firstElement(joiner).imageData).toBe(otherPixel));
			const saved = await peer.save(readSlidesForExport(asDoc(joiner)));
			const reopened = await standalone.load(Uint8Array.from(saved).buffer, {
				eagerDecodeImages: true,
				preferDataUrls: true,
			});
			expect(reopened.slides[0]?.elements[0]).toMatchObject({ imageData: otherPixel });
		} finally {
			sharer.destroy();
			joiner.destroy();
			editor.dispose();
			peer.dispose();
			standalone.dispose();
		}
	});

	it.each(['in flight', 'cached'] as const)(
		'exports only the current host reference when the old read is %s',
		async (state) => {
			const { sharer, joiner } = room();
			const doc = asDoc(sharer);
			const peer = asDoc(joiner);
			const old = deferredBytes();
			const replacement = deferredBytes();
			const loadMedia = vi.fn(
				(reference: string) => (reference === 'old' ? old : replacement).promise,
			);
			const oldData = 'data:image/png;base64,AQID';
			const newData = 'data:image/png;base64,BAUG';
			try {
				configureCollaborationMedia(doc, { storage: 'host-only', storeMedia: async () => 'old' });
				configureCollaborationMedia(peer, { loadMedia, preferDataUrls: true });
				const slides = [slideOf(picture(oldData))];
				await prepareSlidesForHostMedia(slides, doc);
				writeSlidesToYDoc(slides, doc, factories);
				expect(() => readSlidesForExport(peer)).toThrow('not ready for export');
				expect(loadMedia).toHaveBeenCalledWith('old', 'image/png');
				if (state === 'cached') {
					old.resolve(new Uint8Array([1, 2, 3]));
					await vi.waitFor(() => expect(firstElement(joiner).imageData).toBe(oldData));
				}

				const [id] = mediaEntries(sharer).keys();
				mediaEntries(sharer).set(id!, { t: 'image/png', r: 'replacement', n: 3 });
				old.resolve(new Uint8Array([1, 2, 3]));
				await old.promise;
				expect(() => readSlidesForExport(peer)).toThrow('not ready for export');
				expect(() => readSlidesForExport(doc)).toThrow('not ready for export');
				expect(loadMedia.mock.calls).toEqual([
					['old', 'image/png'],
					['replacement', 'image/png'],
				]);
				replacement.resolve(new Uint8Array([4, 5, 6]));
				await vi.waitFor(() =>
					expect(readSlidesForExport(peer)[0].elements[0]).toMatchObject({ imageData: newData }),
				);
			} finally {
				old.resolve(new Uint8Array());
				replacement.resolve(new Uint8Array());
				sharer.destroy();
				joiner.destroy();
			}
		},
	);

	it('restores the core policy after overlapping viewer attachments without retaining a detached read', async () => {
		const { sharer, joiner } = room();
		const doc = asDoc(sharer);
		const peer = asDoc(joiner);
		const detached = deferredBytes();
		const oldLoad = vi.fn(async () => new Uint8Array([1, 2, 3]));
		const activeLoad = vi.fn(() => detached.promise);
		const coreLoad = vi.fn(async () => new Uint8Array([7, 8, 9]));
		try {
			configureCollaborationMedia(doc, {
				storage: 'host-only',
				storeMedia: async () => 'host-file',
			});
			configureCollaborationMedia(peer, {
				storage: 'host-only',
				loadMedia: coreLoad,
				preferDataUrls: true,
			});
			const slides = [slideOf(picture('data:image/png;base64,AQID'))];
			await prepareSlidesForHostMedia(slides, doc);
			writeSlidesToYDoc(slides, doc, factories);

			const releaseOld = attachCollaborationMedia(peer, {
				storage: 'host-only',
				loadMedia: oldLoad,
			});
			const sharedOptions = { storage: 'host-only' as const, loadMedia: activeLoad };
			const releaseActive = attachCollaborationMedia(peer, sharedOptions);
			const releaseOther = attachCollaborationMedia(peer, sharedOptions);
			releaseOld();
			releaseOld();
			releaseOther();
			expect(() => readSlidesForExport(peer)).toThrow('not ready for export');
			expect(activeLoad).toHaveBeenCalledOnce();
			expect(oldLoad).not.toHaveBeenCalled();
			expect(coreLoad).not.toHaveBeenCalled();
			releaseActive();
			expect(collaborationMedia(peer).requiresHostStorage()).toBe(true);
			expect(() => readSlidesForExport(peer)).toThrow('not ready for export');
			detached.resolve(new Uint8Array([4, 5, 6]));
			await vi.waitFor(() =>
				expect(readSlidesForExport(peer)[0].elements[0]).toMatchObject({
					imageData: 'data:image/png;base64,BwgJ',
				}),
			);
			expect(coreLoad).toHaveBeenCalledOnce();
		} finally {
			detached.resolve(new Uint8Array());
			sharer.destroy();
			joiner.destroy();
		}
	});

	it('keeps existing inline pictures readable without a loader when hosted bytes match', async () => {
		const { sharer, joiner } = room();
		const legacy = new Y.Doc();
		const source = otherPixel;
		const bytes = Uint8Array.from(Buffer.from(source.split(',')[1]!, 'base64'));
		const storeMedia = vi.fn(async () => 'hosted');
		const stored = () => joiner.getArray(YDOC_SLIDES_KEY).toJSON()[0];
		try {
			configureCollaborationMedia(asDoc(sharer), { storage: 'host-only', storeMedia });
			const fill = { fillMode: 'image', fillImageUrl: source };
			const slides = [slideOf(picture(source, { shapeStyle: fill, originalPictureData: source }))];
			await prepareSlidesForHostMedia(slides, asDoc(sharer));
			writeSlidesToYDoc(slides, asDoc(sharer), factories);
			// A legacy client can still write an inline picture into a mixed room.
			const elements = sharer
				.getArray<Y.Map<Y.Array<Y.Map<string>>>>(YDOC_SLIDES_KEY)
				.get(0)
				.get('elements')!;
			const inline = elements.get(0).clone();
			inline.set('id', 'legacy');
			inline.set('imageData', source);
			inline.set('_ss', JSON.stringify(fill));
			const inlineAsset = assetKey('legacy', 'originalPictureData', 's1');
			getAssetsMap(asDoc(sharer)).set(inlineAsset, source);
			inline.set('_opdRef', inlineAsset);
			elements.insert(0, [inline]);
			const [id] = mediaEntries(sharer).keys();
			expect(id).toBeDefined();
			const token = `ooxml-media:${id}`;
			expect(stored()).toMatchObject({ elements: [{ imageData: source }, { imageData: token }] });

			configureCollaborationMedia(asDoc(joiner), {
				storage: 'host-only',
				loadMedia: async () => bytes,
				preferDataUrls: true,
			});
			await vi.waitFor(() =>
				expect(readSlidesFromYDoc(asDoc(joiner))[0].elements).toMatchObject([
					{ imageData: source },
					{ imageData: source },
				]),
			);
			const [slide] = readSlidesFromYDoc(asDoc(joiner));
			const edit = [{ ...slide, notes: 'Unrelated notes edit' }];
			await prepareSlidesForHostMedia(edit, asDoc(joiner));
			reconcileSlidesInYDoc(edit, asDoc(joiner), factories);
			Y.applyUpdate(legacy, Y.encodeStateAsUpdate(joiner));
			expect.soft(stored()).toMatchObject({
				notes: 'Unrelated notes edit',
				elements: [{ imageData: source }, { imageData: token }],
			});
			expect(firstElement(legacy)).toMatchObject({
				id: 'legacy',
				imageData: source,
				shapeStyle: fill,
				originalPictureData: source,
			});
			expect(await bytesOf(firstElement(legacy).imageData as string)).toEqual(bytes);
			expect(storeMedia).toHaveBeenCalledOnce();
		} finally {
			legacy.destroy();
			joiner.destroy();
			sharer.destroy();
		}
	});

	it.each([
		['blob', 'slide move', true],
		['data', 'slide move', false],
		['data', 'element move', true],
		['data', 'replace array', false],
		['blob', 'replace array', true],
	] as const)(
		'preserves the source of equal %s media on %s (export: %s)',
		async (display, edit, exportFirst) => {
			const { sharer, joiner } = room();
			const oldPeer = new Y.Doc();
			const doc = asDoc(joiner);
			const source = otherPixel;
			const bytes = Uint8Array.from(Buffer.from(source.split(',')[1]!, 'base64'));
			const bytesId = '1'.repeat(32);
			const hostId = '2'.repeat(32);
			const byteToken = `ooxml-media:${bytesId}`;
			const hostToken = `ooxml-media:${hostId}`;
			const pictureWithFill = (id: string, url: string) =>
				picture(url, {
					id,
					shapeStyle: { fillMode: 'image', fillImageUrl: url },
					originalPictureData: url,
					textSegments: [{ text: 'filled', style: { textFillBlipUrl: url } }],
				});
			const slides = [
				{
					...slideOf(
						pictureWithFill('inline', source),
						pictureWithFill('host', hostToken),
						pictureWithFill('bytes', byteToken),
					),
					id: 'legacy',
				},
				{ ...slideOf(pictureWithFill('host', hostToken)), id: 'host' },
				...['a', 'b', 'c'].map((id) => ({ ...slideOf(), id })),
			];
			const storeMedia = vi.fn(async () => 'new-host');
			const loadMedia = vi.fn(async () => bytes);
			try {
				mediaEntries(sharer).set(bytesId, { t: 'image/png', b: bytes });
				mediaEntries(sharer).set(hostId, { t: 'image/png', r: 'hosted', n: bytes.length });
				writeSlidesToYDoc(slides, asDoc(sharer), factories);
				const before = Y.encodeStateAsUpdate(joiner);
				Y.applyUpdate(oldPeer, before);
				configureCollaborationMedia(doc, {
					storage: 'host-only',
					storeMedia,
					loadMedia,
					preferDataUrls: display === 'data',
				});
				await vi.waitFor(() => {
					expect(firstElement(joiner)).toHaveProperty('imageData', source);
					expect(readSlidesFromYDoc(doc)[1].elements[0]).toHaveProperty(
						'imageData',
						display === 'data' ? source : expect.stringMatching(/^blob:/u),
					);
				});
				const exported = exportFirst ? readSlidesForExport(doc) : undefined;
				if (exported) {
					expect(
						exported[0].elements.map((el) => (el as { imageData?: string }).imageData),
					).toEqual([source, source, source]);
					expect(Y.encodeStateAsUpdate(joiner)).toEqual(before);
				}
				const [legacy, host, ...rest] =
					(edit === 'replace array' && exported) || readSlidesFromYDoc(doc);
				const next =
					edit === 'slide move'
						? [...rest, legacy, host]
						: edit === 'element move'
							? [
									{
										...legacy,
										elements: [...legacy.elements.slice(1), { ...legacy.elements[0], x: 2 }],
									},
									host,
									...rest,
								]
							: [legacy, host, ...rest];
				await prepareSlidesForHostMedia(next, doc);
				expect(Y.encodeStateAsUpdate(joiner)).toEqual(before);
				if (edit === 'replace array') writeSlidesToYDoc(next, doc, factories);
				else reconcileSlidesInYDoc(next, doc, factories);

				const raw = joiner.getArray(YDOC_SLIDES_KEY).toJSON();
				expect(raw.map(({ id }) => id)).toEqual(next.map(({ id }) => id));
				const legacyElements = raw.find(({ id }) => id === 'legacy').elements;
				const legacyMap = joiner
					.getArray<Y.Map<unknown>>(YDOC_SLIDES_KEY)
					.toArray()
					.find((map) => map.get('id') === 'legacy')!;
				const elementMaps = (legacyMap.get('elements') as Y.Array<Y.Map<unknown>>).toArray();
				expect(legacyElements.map(({ id }) => id)).toEqual(
					next.find(({ id }) => id === 'legacy')!.elements.map(({ id }) => id),
				);
				for (const [id, url] of [
					['inline', source],
					['bytes', byteToken],
					['host', hostToken],
				]) {
					const element = legacyElements.find((item: { id: string }) => item.id === id);
					expect.soft(element.imageData).toBe(url);
					expect.soft(JSON.parse(element._ss).fillImageUrl).toBe(url);
					expect.soft(getAssetsMap(doc).get(element._opdRef)).toBe(url);
					const text = elementMaps.find((map) => map.get('id') === id)!.get('textBody') as Y.Text;
					expect.soft(JSON.parse(text.toDelta()[0].attributes.s).textFillBlipUrl).toBe(url);
				}
				expect(raw.find(({ id }) => id === 'host').elements[0].imageData).toBe(hostToken);
				Y.applyUpdate(oldPeer, Y.encodeStateAsUpdate(joiner));
				expect(
					readSlidesFromYDoc(asDoc(oldPeer))
						.find(({ id }) => id === 'legacy')
						?.elements.find(({ id }) => id === 'inline'),
				).toMatchObject({ imageData: source, originalPictureData: source });
				expect(storeMedia).not.toHaveBeenCalled();
				expect(loadMedia).toHaveBeenCalledOnce();
			} finally {
				oldPeer.destroy();
				joiner.destroy();
				sharer.destroy();
			}
		},
	);

	it('keeps export URLs out of subsequent host media selection', async () => {
		const doc = new Y.Doc();
		const room = asDoc(doc);
		const id = 'a'.repeat(32);
		const token = `ooxml-media:${id}`;
		const storeMedia = vi.fn(async () => 'new-host');
		try {
			mediaEntries(doc).set(id, { t: 'image/png', b: PNG });
			writeSlidesToYDoc([slideOf(picture(token))], room, factories);
			const before = Y.encodeStateAsUpdate(doc);
			const [exported] = readSlidesForExport(room);
			expect(exported.elements[0]).toHaveProperty('imageData', dataUrlOf(PNG, 'image/png'));
			expect(Y.encodeStateAsUpdate(doc)).toEqual(before);
			configureCollaborationMedia(room, { storage: 'host-only', storeMedia });
			const [slide] = readSlidesFromYDoc(room);
			const next = [
				{
					...slide,
					elements: [...slide.elements, picture(dataUrlOf(PNG, 'image/png'), { id: 'new' })],
				},
			];
			await prepareSlidesForHostMedia(next, room);
			expect(storeMedia).toHaveBeenCalledExactlyOnceWith({ bytes: PNG, type: 'image/png' });
			reconcileSlidesInYDoc(next, room, factories);
			const [oldPicture, newPicture] = doc.getArray(YDOC_SLIDES_KEY).toJSON()[0].elements;
			expect(oldPicture.imageData).toBe(token);
			expect(newPicture.imageData).not.toBe(token);
			expect(mediaEntries(doc).get(newPicture.imageData.slice('ooxml-media:'.length))).toEqual({
				t: 'image/png',
				r: 'new-host',
				n: PNG.length,
			});
		} finally {
			doc.destroy();
		}
	});

	it('uses the same host-only barrier for seeding and leaves ordinary text alone', async () => {
		const sharer = new Y.Doc();
		const doc = asDoc(sharer);
		const source = 'data:image/png;base64,AQID';
		const storeMedia = vi.fn(async () => 'artifact-file');
		configureCollaborationMedia(doc, { storage: 'host-only', storeMedia });
		const slides = [{ ...slideOf(picture(source)), notes: source, backgroundImage: source }];
		const original = Y.encodeStateAsUpdate(sharer);
		expect(() => writeSlidesToYDoc(slides, doc, factories)).toThrow('Prepare');
		expect(Y.encodeStateAsUpdate(sharer)).toEqual(original);
		await prepareSlidesForHostMedia(slides, doc);
		writeSlidesToYDoc(slides, doc, factories);
		expect(storeMedia).toHaveBeenCalledTimes(1);
		expect(sharer.getArray('pptx:slides').toJSON()[0]).toMatchObject({
			notes: source,
			backgroundImage: expect.stringMatching(/^ooxml-media:/u),
			elements: [{ id: 'pic', imageData: expect.stringMatching(/^ooxml-media:/u) }],
		});
		sharer.destroy();
	});

	it('ignores a pending upload if the host storage binding changes', async () => {
		const sharer = new Y.Doc();
		const doc = asDoc(sharer);
		const incoming = [slideOf(picture('data:image/png;base64,AQID'))];
		let finish!: (reference: string) => void;
		const previous = vi.fn(
			() =>
				new Promise<string>((resolve) => {
					finish = resolve;
				}),
		);
		configureCollaborationMedia(doc, { storage: 'host-only', storeMedia: previous });
		const first = prepareSlidesForHostMedia(incoming, doc);
		const second = prepareSlidesForHostMedia(incoming, doc);
		await vi.waitFor(() => expect(previous).toHaveBeenCalledTimes(1));
		const current = vi.fn(async () => 'current-file');
		configureCollaborationMedia(doc, { storeMedia: current });
		const failed = Promise.allSettled([first, second]);
		finish('previous-file');
		expect(await failed).toMatchObject([{ status: 'rejected' }, { status: 'rejected' }]);
		expect(mediaEntries(sharer).size).toBe(0);
		await prepareSlidesForHostMedia(incoming, doc);
		writeSlidesToYDoc(incoming, doc, factories);
		expect(current).toHaveBeenCalledTimes(1);
		expect([...mediaEntries(sharer).values()]).toEqual([
			{ t: 'image/png', r: 'current-file', n: 3 },
		]);
		sharer.destroy();
	});

	it('does not publish a token when a pending upload is aborted', async () => {
		const sharer = new Y.Doc();
		const doc = asDoc(sharer);
		const cancel = new AbortController();
		const incoming = [slideOf(picture('data:image/png;base64,AQID'))];
		let finish!: (reference: string) => void;
		const storeMedia = vi.fn(
			() =>
				new Promise<string>((resolve) => {
					finish = resolve;
				}),
		);
		configureCollaborationMedia(doc, { storage: 'host-only', storeMedia });
		const initial = Y.encodeStateAsUpdate(sharer);
		const preparation = prepareSlidesForHostMedia(incoming, doc, cancel.signal);
		await vi.waitFor(() => expect(storeMedia).toHaveBeenCalledTimes(1));
		cancel.abort();
		await expect(preparation).rejects.toMatchObject({ name: 'AbortError' });
		expect(Y.encodeStateAsUpdate(sharer)).toEqual(initial);
		sharer.destroy();
		finish('artifact-file');
		await Promise.resolve();
		expect(mediaEntries(sharer).size).toBe(0);
	});
});

describe('collaboration media: the room carries the bytes, never page-local URLs', () => {
	it('only reads blob URLs when uploading media to a room', async () => {
		const doc = new Y.Doc();
		const url = 'https://linked.test/image.png';
		const id = 'a'.repeat(32);
		const fetch = vi.spyOn(globalThis, 'fetch').mockResolvedValue(new Response(PNG.slice()));
		rememberMediaUrl(url, id);
		try {
			await collaborationMedia(asDoc(doc)).upload([id], 'local');
			expect(fetch).not.toHaveBeenCalled();
			expect(mediaEntries(doc).size).toBe(0);
		} finally {
			forgetMediaUrl(url);
			fetch.mockRestore();
			doc.destroy();
		}
	});

	it('gives a joiner its own URL for a loaded picture', async () => {
		const { sharer, joiner } = room();
		const source = objectUrl(PNG, 'image/png');
		reconcileSlidesInYDoc([slideOf(picture(source))], asDoc(sharer), factories);
		await vi.waitFor(() => expect(mediaEntries(joiner).size).toBe(1));

		expect(JSON.stringify(sharer.toJSON())).not.toContain('blob:');
		const seen = firstElement(joiner).imageData as string;
		expect(seen).not.toBe(source);
		expect(await bytesOf(seen)).toEqual(PNG);
		expect(readSlidesFromYDoc(asDoc(joiner))[0]!.warnings).toBeUndefined();
		// The sharer keeps reading its own URL back.
		expect(firstElement(sharer).imageData).toBe(source);
	});

	it('shares an embedded video that names only its part, through the URL this page plays', async () => {
		const { sharer, joiner } = room();
		const source = objectUrl(MP4, 'video/mp4');
		configureCollaborationMedia(asDoc(sharer), {
			localMediaUrl: (path) => (path === 'ppt/media/media1.mp4' ? source : undefined),
		});
		const video = {
			type: 'media',
			id: 'vid',
			x: 0,
			y: 0,
			width: 10,
			height: 10,
			mediaType: 'video',
			mediaPath: 'ppt/media/media1.mp4',
		};
		reconcileSlidesInYDoc([slideOf(video)], asDoc(sharer), factories);
		await vi.waitFor(() => expect(mediaEntries(joiner).size).toBe(1));

		const seen = firstElement(joiner);
		expect(seen.mediaPath).toBe('ppt/media/media1.mp4');
		expect(await bytesOf(seen.mediaData as string)).toEqual(MP4);
	});

	it('covers pictures inside fills and text runs', async () => {
		const { sharer, joiner } = room();
		const fill = objectUrl(PNG, 'image/png');
		const shape = {
			type: 'shape',
			id: 'shp',
			x: 0,
			y: 0,
			width: 10,
			height: 10,
			shapeStyle: { fillMode: 'image', fillImageUrl: fill },
			textSegments: [{ text: 'Run', style: { textFillBlipUrl: fill } }],
		};
		reconcileSlidesInYDoc([slideOf(shape)], asDoc(sharer), factories);
		await vi.waitFor(() => expect(mediaEntries(joiner).size).toBe(1));

		expect(JSON.stringify(sharer.toJSON())).not.toContain('blob:');
		const seen = firstElement(joiner) as {
			shapeStyle: { fillImageUrl: string };
			textSegments: { style: { textFillBlipUrl: string } }[];
		};
		expect(await bytesOf(seen.shapeStyle.fillImageUrl)).toEqual(PNG);
		expect(seen.textSegments[0]!.style.textFillBlipUrl).toBe(seen.shapeStyle.fillImageUrl);
	});

	it('writes nothing new when a joiner publishes the slides it read', async () => {
		const { sharer, joiner } = room();
		reconcileSlidesInYDoc(
			[slideOf(picture(objectUrl(PNG, 'image/png')))],
			asDoc(sharer),
			factories,
		);
		await vi.waitFor(() => expect(mediaEntries(joiner).size).toBe(1));
		const before = Y.encodeStateVector(sharer);

		reconcileSlidesInYDoc(readSlidesFromYDoc(asDoc(joiner)), asDoc(joiner), factories);
		await new Promise((resolve) => setTimeout(resolve, 10));
		expect(Y.encodeStateVector(sharer)).toEqual(before);
	});

	it('re-reads the slides when the bytes arrive after them', async () => {
		const { sharer, joiner } = room();
		const changes: unknown[] = [];
		const stop = observeYDocSlides(asDoc(joiner), (_events, transaction) =>
			changes.push(transaction?.origin),
		);
		reconcileSlidesInYDoc(
			[slideOf(picture(objectUrl(PNG, 'image/png')))],
			asDoc(sharer),
			factories,
		);
		// The slide arrives first, with only the token of its picture.
		expect(firstElement(joiner).imageData).toMatch(/^ooxml-media:/u);
		await vi.waitFor(() => expect(changes.length).toBeGreaterThanOrEqual(2));
		expect(await bytesOf(firstElement(joiner).imageData as string)).toEqual(PNG);
		stop();
	});

	it('keeps the bytes of a picture over the room budget out and tells the joiner why', async () => {
		const { sharer, joiner } = room();
		const large = new Uint8Array(MAX_SHARED_MEDIA_BYTES + 1);
		reconcileSlidesInYDoc(
			[slideOf(picture(objectUrl(large, 'image/png')))],
			asDoc(sharer),
			factories,
		);
		await vi.waitFor(() => expect(mediaEntries(joiner).size).toBe(1));

		const entry = [...mediaEntries(sharer).values()][0] as Record<string, unknown>;
		expect(entry.b).toBeUndefined();
		expect(entry.n).toBe(large.length);
		const [slide] = readSlidesFromYDoc(asDoc(joiner));
		// The token stays (it draws nothing), so the joiner's next write does not delete it.
		expect((slide!.elements[0] as { imageData?: string }).imageData).toMatch(/^ooxml-media:/u);
		expect(slide!.warnings?.map((warning) => warning.code)).toEqual([REMOTE_MEDIA_WITHHELD]);
	});

	it('keeps to the smaller budget a peer-to-peer transport sets', async () => {
		const { sharer, joiner } = room();
		configureCollaborationMedia(asDoc(sharer), { maxBytes: PNG.length - 1 });
		// A later call that does not name the budget keeps it.
		configureCollaborationMedia(asDoc(sharer), { localMediaUrl: () => undefined });
		reconcileSlidesInYDoc(
			[slideOf(picture(objectUrl(PNG, 'image/png')))],
			asDoc(sharer),
			factories,
		);
		await vi.waitFor(() => expect(mediaEntries(joiner).size).toBe(1));
		const entry = [...mediaEntries(joiner).values()][0] as Record<string, unknown>;
		expect(entry).toEqual({ t: 'image/png', n: PNG.length });
	});

	it('removes the bytes no slide uses before adding new ones', async () => {
		const { sharer, joiner } = room();
		reconcileSlidesInYDoc(
			[slideOf(picture(objectUrl(PNG, 'image/png')))],
			asDoc(sharer),
			factories,
		);
		await vi.waitFor(() => expect(mediaEntries(joiner).size).toBe(1));
		const [first] = [...mediaEntries(sharer).keys()];

		const replacement = picture(objectUrl(MP4, 'image/png'), { id: 'other' });
		reconcileSlidesInYDoc([slideOf(replacement)], asDoc(sharer), factories);
		await vi.waitFor(() => expect(mediaEntries(joiner).has(first!)).toBe(false));
		expect(mediaEntries(joiner).size).toBe(1);
	});

	it('gives an SVG picture a data URL, never a URL of the page origin', () => {
		const { joiner } = room();
		const id = 'a'.repeat(32);
		joiner.transact(() => {
			mediaEntries(joiner).set(id, { t: 'image/svg+xml', b: new TextEncoder().encode('<svg/>') });
		});
		reconcileSlidesInYDoc([slideOf(picture(`ooxml-media:${id}`))], asDoc(joiner), factories);
		expect(firstElement(joiner).imageData).toMatch(/^data:image\/svg\+xml;base64,/u);

		// Writing the slides back keeps the token, not the SVG text.
		reconcileSlidesInYDoc(readSlidesFromYDoc(asDoc(joiner)), asDoc(joiner), factories);
		const stored = joiner.getArray<Y.Map<unknown>>('pptx:slides').toJSON() as Array<{
			elements: Array<{ imageData?: string }>;
		}>;
		expect(stored[0]!.elements[0]!.imageData).toBe(`ooxml-media:${id}`);
	});

	it('leaves out a page-local URL or a malformed entry a peer wrote, with a warning', () => {
		const { joiner } = room();
		const id = 'b'.repeat(32);
		joiner.transact(() => mediaEntries(joiner).set(id, { t: 'not a type', b: PNG }));
		const slides = joiner.getArray('pptx:slides');
		joiner.transact(() => {
			const slide = new Y.Map<unknown>();
			const elements = new Y.Array<Y.Map<unknown>>();
			for (const [elementId, imageData] of [
				['raw', 'blob:http://elsewhere.test/1'],
				['bad', `ooxml-media:${id}`],
			]) {
				const element = new Y.Map<unknown>();
				element.set('id', elementId);
				element.set('type', 'picture');
				element.set('imageData', imageData);
				elements.push([element]);
			}
			slide.set('id', 's1');
			slide.set('elements', elements);
			slides.push([slide]);
		});
		const [slide] = readSlidesFromYDoc(asDoc(joiner));
		expect(slide!.elements.map((element) => (element as { imageData?: string }).imageData)).toEqual(
			[undefined, undefined],
		);
		expect(slide!.warnings?.map((warning) => [warning.code, warning.elementId])).toEqual([
			[REMOTE_VALUE_REJECTED, 'raw'],
			[REMOTE_VALUE_REJECTED, 'bad'],
		]);
	});
});

describe('collaboration media: files inserted at this page count against the budget', () => {
	const KB = 1024;
	const file = (size: number, type: string, fill = 'A'): string =>
		`data:${type};base64,${fill.repeat(size)}`;
	const codes = (doc: Y.Doc): string[] =>
		readSlidesFromYDoc(asDoc(doc)).flatMap(
			({ warnings }) => warnings?.map(({ code }) => code) ?? [],
		);
	const images = (doc: Y.Doc): (string | undefined)[] =>
		readSlidesFromYDoc(asDoc(doc))[0]!.elements.map(
			(element) => (element as { imageData?: string }).imageData,
		);
	const publish = (doc: Y.Doc, ...elements: PptxElement[]): void =>
		reconcileSlidesInYDoc([slideOf(...elements)], asDoc(doc), factories);

	it('shares pictures as text while they fit, and tells both sides about the one that does not', async () => {
		const { sharer, joiner } = room();
		configureCollaborationMedia(asDoc(sharer), { maxBytes: 100 * KB });
		const changed = vi.fn();
		const stop = observeYDocSlides(asDoc(sharer), changed);
		const [first, second] = [file(60 * KB, 'image/png'), file(60 * KB, 'image/png', 'B')];
		publish(sharer, picture(first), picture(second, { id: 'two' }));
		await vi.waitFor(() => expect(changed).toHaveBeenCalled());

		expect(images(joiner)).toEqual([first, expect.stringMatching(/^ooxml-media:/u)]);
		expect(codes(joiner)).toEqual([REMOTE_MEDIA_WITHHELD]);
		expect(images(sharer)).toEqual([first, second]);
		expect(codes(sharer)).toEqual([REMOTE_MEDIA_UNSENT]);
		expect([...mediaEntries(joiner).values()]).toEqual([{ t: 'image/png', n: second.length }]);
		expect(Y.encodeStateAsUpdate(joiner).length).toBeLessThan(100 * KB);

		// Writing back what it read changes nothing, on either side.
		const before = Y.encodeStateVector(joiner);
		publish(joiner, ...readSlidesFromYDoc(asDoc(joiner))[0]!.elements);
		publish(sharer, ...readSlidesFromYDoc(asDoc(sharer))[0]!.elements);
		expect(Y.encodeStateVector(joiner)).toEqual(before);
		stop();
	});

	it('sends a clip as bytes, never as text of the slide', async () => {
		const { sharer, joiner } = room();
		const clip = { type: 'media', mediaType: 'video', mediaData: file(40 * KB, 'video/mp4') };
		publish(sharer, picture('', { ...clip, imageData: undefined, imagePath: undefined }));
		await vi.waitFor(() => expect(mediaEntries(joiner).size).toBe(1));
		expect((await bytesOf(firstElement(joiner).mediaData as string)).length).toBe(30 * KB);
		expect(codes(joiner)).toEqual([]);
	});

	it('counts the parts of a pasted element, and leaves out those that do not fit', async () => {
		const { sharer, joiner } = room();
		configureCollaborationMedia(asDoc(sharer), { maxBytes: 100 * KB });
		const parts = (size: number): string => `{"v":1,"relations":[],"links":[]}${' '.repeat(size)}`;
		const pasted = (id: string, carriedParts: string): PptxElement =>
			picture(file(4, 'image/png'), { id, carriedParts });
		const [first, second] = [parts(70 * KB), parts(71 * KB)];
		publish(sharer, pasted('a', first), pasted('b', second));
		await vi.waitFor(() => expect(mediaEntries(joiner).size).toBe(1));
		const read = readSlidesFromYDoc(asDoc(joiner))[0]!.elements;
		expect(read.map(({ carriedParts }) => carriedParts)).toEqual([
			first,
			expect.stringMatching(/^ooxml-media:/u),
		]);
		expect(codes(joiner)).toEqual([REMOTE_MEDIA_WITHHELD]);
	});

	it('counts every copy of a file, and keeps the ones that are there when they move', () => {
		const { sharer, joiner } = room();
		configureCollaborationMedia(asDoc(sharer), { maxBytes: 100 * KB });
		const source = file(40 * KB, 'image/png');
		const copies = ['a', 'b', 'c'].map((id) => picture(source, { id }));
		publish(sharer, copies[0]!);
		publish(sharer, ...copies);
		const isText = (doc: Y.Doc): boolean[] => images(doc).map((url) => url === source);
		expect(isText(joiner)).toEqual([true, true, false]);

		publish(sharer, copies[1]!, copies[2]!, copies[0]!);
		expect(isText(joiner)).toEqual([true, false, true]);
		expect(images(sharer)).toEqual([source, source, source]);

		// The one that was left out is sent as soon as there is room for it.
		publish(sharer, copies[1]!, copies[2]!);
		expect(isText(joiner)).toEqual([true, true]);
	});

	it('does not count a file twice when an undo brings its element back', () => {
		const { sharer, joiner } = room();
		configureCollaborationMedia(asDoc(sharer), { maxBytes: 100 * KB });
		const oleEmbeddedData = file(60 * KB, 'application/pdf');
		const object = picture(file(4, 'image/png'), { id: 'object', oleEmbeddedData });
		publish(sharer, object);
		publish(sharer);
		publish(sharer, object);
		expect(readSlidesFromYDoc(asDoc(joiner))[0]!.elements).toMatchObject([{ oleEmbeddedData }]);
		expect(codes(joiner)).toEqual([]);
	});

	it('prunes deleted element assets from the room and frees their file budget', () => {
		const { sharer, joiner } = room();
		configureCollaborationMedia(asDoc(sharer), { maxBytes: 100 * KB });
		const firstData = file(60 * KB, 'application/pdf', 'A');
		const secondData = file(60 * KB, 'application/pdf', 'B');
		const first = picture(file(4, 'image/png'), { id: 'first', oleEmbeddedData: firstData });
		const second = picture(file(4, 'image/png'), { id: 'second', oleEmbeddedData: secondData });

		publish(sharer, first);
		const firstKey = assetKey('first', 'oleEmbeddedData', 's1');
		expect(getAssetsMap(asDoc(sharer)).get(firstKey)).toBe(firstData);
		expect(getAssetsMap(asDoc(joiner)).get(firstKey)).toBe(firstData);

		// Deleting the element removes its asset from pptx:assets on both sides.
		publish(sharer);
		expect(getAssetsMap(asDoc(sharer)).get(firstKey)).toBeUndefined();
		expect(getAssetsMap(asDoc(joiner)).get(firstKey)).toBeUndefined();

		// The freed budget now allows a new 60 KB asset to fit without being withheld.
		publish(sharer, second);
		expect(readSlidesFromYDoc(asDoc(joiner))[0]!.elements).toMatchObject([
			{ id: 'second', oleEmbeddedData: secondData },
		]);
		expect(codes(joiner)).toEqual([]);
		expect(codes(sharer)).toEqual([]);

		// Deleting the entire slide also removes its assets from pptx:assets.
		const secondKey = assetKey('second', 'oleEmbeddedData', 's1');
		expect(getAssetsMap(asDoc(sharer)).get(secondKey)).toBe(secondData);
		reconcileSlidesInYDoc([], asDoc(sharer), factories);
		expect(getAssetsMap(asDoc(sharer)).get(secondKey)).toBeUndefined();
		expect(getAssetsMap(asDoc(joiner)).get(secondKey)).toBeUndefined();
	});

	it('tells a paste what the room still takes, only while its slides are shown there', () => {
		const { sharer } = room();
		configureCollaborationMedia(asDoc(sharer), { maxBytes: 100 * KB });
		const slides = [slideOf(picture(file(60 * KB, 'image/png')))];
		expect(roomSpace(slides)).toBeUndefined();
		const stop = observeYDocSlides(asDoc(sharer), () => undefined);
		notePublishing(asDoc(sharer), slides);
		reconcileSlidesInYDoc(slides, asDoc(sharer), factories);
		const space = roomSpace(slides)!;
		expect(space.left).toBeGreaterThan(39 * KB);
		expect(space.left).toBeLessThan(40 * KB);
		expect(space.hostStoresFiles).toBe(false);
		stop();
		expect(roomSpace(slides)).toBeUndefined();
	});

	it('does not count what the host stores: the room has a reference', async () => {
		const { sharer, joiner } = room();
		const storeMedia = vi.fn(async () => 'stored');
		configureCollaborationMedia(asDoc(sharer), { maxBytes: 50 * KB, storeMedia });
		const stop = observeYDocSlides(asDoc(sharer), () => undefined);
		const slides = [slideOf(picture(file(60 * KB, 'image/png')))];
		notePublishing(asDoc(sharer), slides);
		reconcileSlidesInYDoc(slides, asDoc(sharer), factories);
		await vi.waitFor(() => expect(mediaEntries(joiner).size).toBe(1));
		expect([...mediaEntries(joiner).values()]).toEqual([
			{ t: 'image/png', r: 'stored', n: 45 * KB },
		]);
		expect(codes(sharer)).toEqual([]);
		expect(roomSpace(slides)).toEqual({ left: 50 * KB, hostStoresFiles: true });
		stop();
	});

	it('leaves carried parts that do not fit out of a host-only room, which goes on and saves', async () => {
		const { sharer, joiner } = room();
		const hosted = new Map<string, Uint8Array>();
		const options = {
			storage: 'host-only' as const,
			maxBytes: 50 * KB,
			storeMedia: vi.fn(async ({ bytes }: { bytes: Uint8Array }) => {
				hosted.set('stored', bytes);
				return 'stored';
			}),
			loadMedia: async (reference: string) => hosted.get(reference),
		};
		configureCollaborationMedia(asDoc(sharer), options);
		configureCollaborationMedia(asDoc(joiner), options);
		const carriedParts = `{"v":1,"relations":[],"links":[]}${' '.repeat(60 * KB)}`;
		const slides = [slideOf(picture(file(60 * KB, 'image/png'), { carriedParts }))];
		await prepareSlidesForHostMedia(slides, asDoc(sharer));
		expect(sharer.getArray(YDOC_SLIDES_KEY).length).toBe(0);
		expect(mediaEntries(sharer).size).toBe(0);

		reconcileSlidesInYDoc(slides, asDoc(sharer), factories);
		// The host was asked for the picture alone.
		expect(options.storeMedia).toHaveBeenCalledOnce();
		expect([...mediaEntries(joiner).values()]).toEqual(
			expect.arrayContaining([
				{ t: 'image/png', r: 'stored', n: 45 * KB },
				{ t: 'application/octet-stream', n: carriedParts.length },
			]),
		);
		expect(codes(sharer)).toEqual([REMOTE_MEDIA_UNSENT]);
		await vi.waitFor(() => expect(images(joiner)[0]).toMatch(/^blob:/u));
		expect(codes(joiner)).toEqual([REMOTE_MEDIA_WITHHELD]);
		const [own] = readSlidesForExport(asDoc(sharer))[0]!.elements;
		expect(own).toMatchObject({ carriedParts, imageData: file(60 * KB, 'image/png') });
		const [theirs] = readSlidesForExport(asDoc(joiner))[0]!.elements;
		expect(theirs!.carriedParts).toMatch(/^ooxml-media:/u);
	});
});

describe('collaboration media: what a joiner keeps while bytes are missing', () => {
	it('keeps a linked picture as its link, for the viewer to gate where it draws', () => {
		const { sharer, joiner } = room();
		const linked = picture('https://linked.test/picture.png', {
			shapeStyle: { fillImageUrl: 'https://linked.test/fill.png' },
		});
		reconcileSlidesInYDoc([slideOf(linked)], asDoc(sharer), factories);
		const seen = firstElement(joiner) as Record<string, Record<string, unknown> | string>;
		expect(seen.imageData).toBe('https://linked.test/picture.png');
		expect((seen.shapeStyle as Record<string, unknown>).fillImageUrl).toBe(
			'https://linked.test/fill.png',
		);
		expect(mediaEntries(sharer).size).toBe(0);
	});

	it('keeps a token whose bytes have not arrived, so writing the slides back keeps it', () => {
		const { joiner } = room();
		const token = `ooxml-media:${'c'.repeat(32)}`;
		reconcileSlidesInYDoc([slideOf(picture(token))], asDoc(joiner), factories);
		const [slide] = readSlidesFromYDoc(asDoc(joiner));
		expect((slide!.elements[0] as { imageData?: string }).imageData).toBe(token);
		expect(slide!.warnings).toBeUndefined();
		reconcileSlidesInYDoc(readSlidesFromYDoc(asDoc(joiner)), asDoc(joiner), factories);
		expect(firstElement(joiner).imageData).toBe(token);
	});
});

describe('collaboration media: a host that stores media outside the room', () => {
	/** A host store shared by both participants: `storeMedia` keeps bytes, `loadMedia` reads them. */
	function hostStore() {
		const files = new Map<string, Uint8Array>();
		const storeMedia = vi.fn(async ({ bytes }: HostMedia) => {
			const reference = `file-${files.size + 1}`;
			files.set(reference, bytes.slice());
			return reference;
		});
		const loadMedia = vi.fn(async (reference: string) => files.get(reference));
		return { files, storeMedia, loadMedia };
	}

	it('keeps only the reference in the room and lets a joiner read it back', async () => {
		const { sharer, joiner } = room();
		const host = hostStore();
		configureCollaborationMedia(asDoc(sharer), { storeMedia: host.storeMedia });
		configureCollaborationMedia(asDoc(joiner), { loadMedia: host.loadMedia });
		const origins: unknown[] = [];
		const stop = observeYDocSlides(asDoc(joiner), (_events, transaction) =>
			origins.push(transaction?.origin),
		);
		const source = dataUrlOf(PNG, 'image/png');
		reconcileSlidesInYDoc([slideOf(picture(source))], asDoc(sharer), factories);
		await vi.waitFor(() => expect(mediaEntries(joiner).size).toBe(1));

		// Neither the base64 text nor the bytes are in the room: only the reference.
		expect(JSON.stringify(sharer.toJSON())).not.toContain('data:');
		expect([...mediaEntries(joiner).values()]).toEqual([
			{ t: 'image/png', r: 'file-1', n: PNG.length },
		]);
		expect(host.storeMedia).toHaveBeenCalledTimes(1);
		expect(host.storeMedia.mock.calls[0]![0]).toEqual({ bytes: PNG, type: 'image/png' });
		// The sharer keeps reading its own URL back.
		expect(firstElement(sharer).imageData).toBe(source);

		// The joiner draws nothing until its host has read the file, then is told to re-read.
		expect(firstElement(joiner).imageData).toMatch(/^ooxml-media:/u);
		await vi.waitFor(() => expect(origins).toContain(HOST_MEDIA_LOADED_ORIGIN));
		expect(await bytesOf(firstElement(joiner).imageData as string)).toEqual(PNG);
		expect(host.loadMedia).toHaveBeenCalledTimes(1);
		expect(host.loadMedia).toHaveBeenCalledWith('file-1', 'image/png');
		expect(readSlidesFromYDoc(asDoc(joiner))[0]!.warnings).toBeUndefined();
		stop();
	});

	it('puts the bytes in the room when the host does not store them', async () => {
		const { sharer, joiner } = room();
		configureCollaborationMedia(asDoc(sharer), {
			storeMedia: () => Promise.reject(new Error('offline')),
		});
		reconcileSlidesInYDoc(
			[slideOf(picture(dataUrlOf(PNG, 'image/png')))],
			asDoc(sharer),
			factories,
		);
		await vi.waitFor(() => expect(mediaEntries(joiner).size).toBe(1));
		expect([...mediaEntries(joiner).values()]).toEqual([{ t: 'image/png', b: PNG }]);
		expect(await bytesOf(firstElement(joiner).imageData as string)).toEqual(PNG);
	});

	it('ignores a reference too long to keep', async () => {
		const { sharer, joiner } = room();
		configureCollaborationMedia(asDoc(sharer), {
			storeMedia: async () => 'x'.repeat(MAX_MEDIA_REFERENCE_LENGTH + 1),
		});
		reconcileSlidesInYDoc(
			[slideOf(picture(dataUrlOf(PNG, 'image/png')))],
			asDoc(sharer),
			factories,
		);
		await vi.waitFor(() => expect(mediaEntries(joiner).size).toBe(1));
		expect([...mediaEntries(joiner).values()]).toEqual([{ t: 'image/png', b: PNG }]);
	});

	it('leaves a data URL the room already holds as text alone', async () => {
		const { sharer, joiner } = room();
		const source = dataUrlOf(PNG, 'image/png');
		reconcileSlidesInYDoc([slideOf(picture(source))], asDoc(sharer), factories);
		const host = hostStore();
		configureCollaborationMedia(asDoc(joiner), { storeMedia: host.storeMedia });
		const before = Y.encodeStateVector(sharer);

		// A participant whose host stores media publishes the slides it read: nothing changes.
		reconcileSlidesInYDoc(readSlidesFromYDoc(asDoc(joiner)), asDoc(joiner), factories);
		await new Promise((resolve) => setTimeout(resolve, 10));
		expect(Y.encodeStateVector(sharer)).toEqual(before);
		expect(host.storeMedia).not.toHaveBeenCalled();

		// A picture new to the room still goes to the host.
		const other = dataUrlOf(MP4, 'image/png');
		const slides = readSlidesFromYDoc(asDoc(joiner));
		reconcileSlidesInYDoc(
			[{ ...slides[0]!, elements: [...slides[0]!.elements, picture(other, { id: 'new' })] }],
			asDoc(joiner),
			factories,
		);
		await vi.waitFor(() => expect(host.storeMedia).toHaveBeenCalledTimes(1));
		expect(firstElement(sharer).imageData).toBe(source);
	});

	it('leaves a data URL in the slide when no host store is set', () => {
		const { sharer, joiner } = room();
		const source = dataUrlOf(PNG, 'image/png');
		reconcileSlidesInYDoc([slideOf(picture(source))], asDoc(sharer), factories);
		expect(firstElement(joiner).imageData).toBe(source);
		expect(mediaEntries(sharer).size).toBe(0);
	});

	it('shows host media through a data URL, and writes it back as its token', async () => {
		const { sharer, joiner } = room();
		const host = hostStore();
		configureCollaborationMedia(asDoc(sharer), { storeMedia: host.storeMedia });
		configureCollaborationMedia(asDoc(joiner), { loadMedia: host.loadMedia, preferDataUrls: true });
		const stop = observeYDocSlides(asDoc(joiner), () => undefined);
		reconcileSlidesInYDoc(
			[slideOf(picture(dataUrlOf(PNG, 'image/png')))],
			asDoc(sharer),
			factories,
		);
		await vi.waitFor(() =>
			expect(firstElement(joiner).imageData).toMatch(/^data:image\/png;base64,/u),
		);
		expect(await bytesOf(firstElement(joiner).imageData as string)).toEqual(PNG);

		// The joiner has no store of its own: its write keeps the token, not the base64 text.
		const before = Y.encodeStateVector(sharer);
		reconcileSlidesInYDoc(readSlidesFromYDoc(asDoc(joiner)), asDoc(joiner), factories);
		await new Promise((resolve) => setTimeout(resolve, 10));
		expect(Y.encodeStateVector(sharer)).toEqual(before);
		expect(JSON.stringify(joiner.toJSON())).not.toContain('data:');
		stop();
	});

	it('rejects a reference a peer wrote that is empty or too long', () => {
		const { joiner } = room();
		const ids = ['d', 'e'].map((letter) => letter.repeat(32));
		joiner.transact(() => {
			mediaEntries(joiner).set(ids[0]!, { t: 'image/png', r: '' });
			mediaEntries(joiner).set(ids[1]!, {
				t: 'image/png',
				r: 'x'.repeat(MAX_MEDIA_REFERENCE_LENGTH + 1),
			});
		});
		const loadMedia = vi.fn(async () => PNG);
		configureCollaborationMedia(asDoc(joiner), { loadMedia });
		const pictures = ids.map((id, index) => picture(`ooxml-media:${id}`, { id: `p${index}` }));
		reconcileSlidesInYDoc([slideOf(...pictures)], asDoc(joiner), factories);
		const [slide] = readSlidesFromYDoc(asDoc(joiner));
		expect(slide!.warnings?.map((warning) => warning.code)).toEqual([
			REMOTE_VALUE_REJECTED,
			REMOTE_VALUE_REJECTED,
		]);
		expect(loadMedia).not.toHaveBeenCalled();
	});

	it('does not retry media its host could not read', async () => {
		const { joiner } = room();
		const id = 'a'.repeat(32);
		joiner.transact(() => mediaEntries(joiner).set(id, { t: 'image/png', r: 'gone' }));
		const loadMedia = vi.fn(() => Promise.reject(new Error('forbidden')));
		configureCollaborationMedia(asDoc(joiner), { loadMedia });
		reconcileSlidesInYDoc([slideOf(picture(`ooxml-media:${id}`))], asDoc(joiner), factories);
		readSlidesFromYDoc(asDoc(joiner));
		await new Promise((resolve) => setTimeout(resolve, 10));
		expect(firstElement(joiner).imageData).toBe(`ooxml-media:${id}`);
		expect(loadMedia).toHaveBeenCalledTimes(1);
	});

	it('reports nothing once the room is gone', async () => {
		const { joiner } = room();
		const id = 'a'.repeat(32);
		joiner.transact(() => mediaEntries(joiner).set(id, { t: 'image/png', r: 'file-1' }));
		let finish: (bytes: Uint8Array) => void = () => undefined;
		configureCollaborationMedia(asDoc(joiner), {
			loadMedia: () => new Promise((resolve) => (finish = resolve)),
		});
		const changes: unknown[] = [];
		observeYDocSlides(asDoc(joiner), (_events, transaction) => changes.push(transaction?.origin));
		reconcileSlidesInYDoc([slideOf(picture(`ooxml-media:${id}`))], asDoc(joiner), factories);
		changes.length = 0;
		joiner.destroy();
		finish(PNG);
		await new Promise((resolve) => setTimeout(resolve, 10));
		expect(changes).toEqual([]);
	});
});
