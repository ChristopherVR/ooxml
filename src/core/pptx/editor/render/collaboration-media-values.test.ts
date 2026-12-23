import { expect, it, vi } from 'vitest';
import * as Y from 'yjs';

import type { GroupPptxElement, ImagePptxElement, PptxSlide, TextSegment } from '../../index';
import { parseDataUrlHeader } from '../../../opc/safe-resource-url';
import { attachCollaborationMedia, configureCollaborationMedia } from './collaboration-media';
import { reconcileSlidesInYDoc } from './collaboration-reconcile';
import {
	prepareSlidesForHostMedia,
	readSlidesForExport,
	readSlidesFromYDoc,
	writeSlidesToYDoc,
	YDOC_MEDIA_KEY,
	YDOC_SLIDES_KEY,
} from './collaboration-sync';

const factories = {
	createMap: () => new Y.Map(),
	createArray: () => new Y.Array(),
	createText: () => new Y.Text(),
};
const inline = 'data:image/png;base64,AQID';
const bytes = new Uint8Array([1, 2, 3]);
const hostedId = 'f'.repeat(32);
const roomId = '0'.repeat(32);
const hosted = `ooxml-media:${hostedId}`;
const room = `ooxml-media:${roomId}`;
const sources = [inline, hosted, room];
const layout = { x: 0, y: 0, width: 10, height: 10 };
const slide: PptxSlide = {
	id: 'slide',
	slideNumber: 1,
	elements: [
		{
			...layout,
			type: 'group',
			id: 'group',
			children: sources.map((imageData, i) => ({
				...layout,
				type: 'image',
				id: `picture-${i}`,
				imageData,
			})),
		},
	],
	notesSegments: sources.map((textFillBlipUrl) => ({
		text: textFillBlipUrl,
		style: { textFillBlipUrl },
	})),
};

function seed(doc: Y.Doc) {
	const entries = {
		[hostedId]: { t: 'image/png', r: 'host-file', n: bytes.length },
		[roomId]: { t: 'image/png', b: bytes },
	};
	for (const [id, entry] of Object.entries(entries)) doc.getMap(YDOC_MEDIA_KEY).set(id, entry);
	writeSlidesToYDoc([slide], doc, factories);
	return entries;
}

const pictures = (slide: PptxSlide) =>
	(slide.elements[0] as GroupPptxElement).children as ImagePptxElement[];
const fills = (segments: TextSegment[]) => segments.map(({ style }) => style.textFillBlipUrl);
const wireSlide = (doc: Y.Doc) => doc.getArray<Y.Map<unknown>>(YDOC_SLIDES_KEY).get(0);
const wireGroup = (doc: Y.Doc) =>
	(wireSlide(doc).get('elements') as Y.Array<Y.Map<unknown>>).get(0);

it('keeps strict nested media source identity after JSON cloning and reordering', async () => {
	const doc = new Y.Doc();
	const foreign = new Y.Doc();
	const entries = seed(doc);
	const storeMedia = vi.fn(async () => 'new-host');
	const detach = attachCollaborationMedia(doc, {
		storage: 'host-only',
		preferDataUrls: true,
		loadMedia: async () => bytes,
		storeMedia,
	});
	try {
		const displayed = await vi.waitFor(() => {
			const [model] = readSlidesFromYDoc(doc);
			expect(pictures(model)[1]!.imageData).toMatch(/^data:/u);
			return model;
		});
		const [first, second, third] = JSON.parse(
			JSON.stringify(pictures(displayed)),
		) as ImagePptxElement[];
		const [a, b, c] = structuredClone(displayed.notesSegments!);
		const edited: PptxSlide = {
			...displayed,
			elements: [
				{ ...(displayed.elements[0] as GroupPptxElement), children: [third!, first!, second!] },
			],
			notesSegments: [c!, a!, b!],
		};
		await prepareSlidesForHostMedia([edited], doc);
		reconcileSlidesInYDoc([edited], doc, factories);
		const wirePictures = JSON.parse(wireGroup(doc).get('_ch') as string) as ImagePptxElement[];
		const wireNotes = JSON.parse(wireSlide(doc).get('_ns') as string) as TextSegment[];
		expect(wirePictures.map(({ imageData }) => imageData)).toEqual([room, inline, hosted]);
		expect(fills(wireNotes)).toEqual([room, inline, hosted]);
		expect(wireNotes.map(({ text }) => text)).toEqual([room, inline, hosted]);
		expect(doc.getMap(YDOC_MEDIA_KEY).toJSON()).toEqual(entries);
		expect(storeMedia).not.toHaveBeenCalled();

		const displayedUrls = [first!.imageData, second!.imageData, third!.imageData];
		expect(displayedUrls).toEqual(fills(displayed.notesSegments!));
		expect(new Set(displayedUrls).size).toBe(3);
		for (const url of displayedUrls) {
			expect(parseDataUrlHeader(url)).toEqual({ mime: 'image/png', base64: true });
			expect(url?.split(',')[1]).toBe('AQID');
		}
		const [exported] = readSlidesForExport(doc);
		expect(pictures(exported).map(({ imageData }) => imageData)).toEqual([inline, inline, inline]);
		expect(fills(exported.notesSegments!)).toEqual([inline, inline, inline]);

		// The alias is neither accepted from the wire nor usable as bytes in another room.
		const untouched = Y.encodeStateAsUpdate(foreign);
		expect(() => writeSlidesToYDoc([edited], foreign, factories)).toThrow(
			'different or closed room',
		);
		expect(Y.encodeStateAsUpdate(foreign)).toEqual(untouched);
		writeSlidesToYDoc([slide], foreign, factories);
		wireGroup(foreign).set('_ch', JSON.stringify([second]));
		const [rejected] = readSlidesFromYDoc(foreign);
		expect(pictures(rejected)[0]?.imageData).toBeUndefined();
		expect(rejected.warnings).toContainEqual(
			expect.objectContaining({ code: 'COLLABORATION_REMOTE_VALUE_REJECTED' }),
		);
	} finally {
		detach();
		foreign.destroy();
		doc.destroy();
	}
});

it('leaves nested data URLs unchanged outside a strict viewer attachment', async () => {
	const doc = new Y.Doc();
	try {
		seed(doc);
		configureCollaborationMedia(doc, { preferDataUrls: true, loadMedia: async () => bytes });
		await vi.waitFor(() => {
			const [displayed] = readSlidesFromYDoc(doc);
			expect(pictures(displayed).map(({ imageData }) => imageData)).toEqual([
				inline,
				inline,
				inline,
			]);
			expect(fills(displayed.notesSegments!)).toEqual([inline, inline, inline]);
		});
	} finally {
		doc.destroy();
	}
});
