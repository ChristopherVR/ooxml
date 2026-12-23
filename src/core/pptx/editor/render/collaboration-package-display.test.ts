import { readFile } from 'node:fs/promises';
import { PptxHandler, type PptxSlide } from 'ooxml-core/pptx';
import { describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';
import { openPdf } from '../../../pdf';
import { exportPptxPdf } from '../../pdf-export';
import {
	joinRoom,
	masterBackgroundDeck,
	otherPixel,
} from '../../__tests__/helpers/package-collaboration';
import {
	createPackageCollaboration,
	packagePictureView,
	preparePackageSlides,
} from './collaboration-package';
import { updateSlide } from './editor-mutations';

describe('package backed collaboration display', () => {
	it('projects grouped pictures without mutating the room or overwriting edits', () => {
		const original = {
			type: 'picture',
			id: 'p',
			imagePath: 'ppt/media/image1.png',
			x: 75,
			width: 100,
		};
		const pending = { ...original, id: 'token', imageData: `ooxml-media:${'a'.repeat(32)}` };
		const otherFolder = { ...original, id: 'folder', imagePath: 'ppt/Images/x.PNG' };
		const untouched = [
			{ ...pending, id: 'edit', imageDataEdited: true },
			{ ...original, id: 'replacement', imageData: 'blob:replacement' },
			{ ...original, id: 'new', imageData: 'data:image/png;base64,AQID' },
			...['https://example.org/a.png', 'ppt/media/x.svg', 'ppt/media/../x.png', 'image1.png'].map(
				(imagePath) => ({ ...original, id: imagePath, imagePath }),
			),
		];
		const group = { type: 'group', children: [original, pending, otherFolder, ...untouched] };
		const input = [{ id: 's', elements: [group] }] as unknown as PptxSlide[];

		const path = original.imagePath;
		expect([...packagePictureView(input).missing]).toEqual([path, otherFolder.imagePath]);
		const urls = new Map([
			[path, 'blob:local'],
			[otherFolder.imagePath, 'blob:folder'],
		]);
		const { display, missing } = packagePictureView(input, urls);
		expect(missing.size).toBe(0);
		expect(display[0]?.elements[0]).toStrictEqual({
			...group,
			children: [
				{ ...original, imageData: 'blob:local' },
				// A pending upload is the picture's own data, never the part of the same name.
				pending,
				{ ...otherFolder, imageData: 'blob:folder' },
				...untouched,
			],
		});
		expect(original).not.toHaveProperty('imageData');
		const unresolved = new Map([
			[path, undefined],
			[otherFolder.imagePath, undefined],
		]);
		expect(packagePictureView(input, unresolved).display[0]).toBe(input[0]);
	});

	it('projects a background named by path and leaves an edited one alone', () => {
		const path = 'ppt/media/image1.png';
		const input = [
			{ id: 'a', elements: [], backgroundImagePath: path },
			{ id: 'b', elements: [], backgroundImagePath: path, backgroundImage: 'blob:edited' },
			{ id: 'c', elements: [], backgroundImage: 'blob:other' },
		] as unknown as PptxSlide[];
		const first = packagePictureView(input);
		expect([...first.missing]).toEqual([path]);
		expect(first.display).toEqual(input);
		const { display } = packagePictureView(input, new Map([[path, 'blob:package']]));
		expect(display[0]).toEqual({ ...input[0], backgroundImage: 'blob:package' });
		expect(display.slice(1)).toEqual(input.slice(1));
		expect(display[1]).toBe(input[1]);
		expect(input[0]).not.toHaveProperty('backgroundImage');
	});

	it('never resolves an unsafe or unusual package path', () => {
		const paths = [
			'/ppt/media/a.png',
			'ppt\\media\\a.png',
			'ppt/media/%2e%2e/a.png',
			'ppt/%2E%2E/a.png',
			'ppt/media/%2Fa.png',
			'ppt/./media/a.png',
			'ppt//media/a.png',
			'C:/media/a.png',
			'ppt/media/a.png?x',
			'ppt/media/a.png#x',
			'../ppt/media/a.png',
			'ppt/media/..',
			'blob:ppt/media/a.png',
		];
		const slides = paths.map((path, i) => ({
			id: String(i),
			elements: [{ id: 'e', type: 'picture', imagePath: path }],
			backgroundImagePath: path,
		})) as unknown as PptxSlide[];
		expect([...packagePictureView(slides).missing]).toEqual([]);
	});

	it('seeds and displays a repeated master background without sharing its bytes', async () => {
		const file = await masterBackgroundDeck(30, otherPixel);
		const handler = new PptxHandler();
		const doc = new Y.Doc();
		const peer = new Y.Doc();
		try {
			const data = await handler.load(file.slice().buffer);
			const readPart = vi.fn((path: string) => handler.getImageData(path));
			const media = createPackageCollaboration(file, readPart);
			const seed = media.prepareSeed(data.slides, 0);
			if (typeof seed === 'string') throw Error(seed);
			const room = joinRoom(seed, doc, peer).slides;
			const before = Y.encodeStateAsUpdate(peer);
			const [active, strip] = await Promise.all([
				media.resolveDisplay(room.slice(0, 1)),
				media.resolveDisplay(room),
			]);
			expect(strip).toHaveLength(30);
			expect(readPart).toHaveBeenCalledTimes(1);
			expect(active[0]?.backgroundImage).toBeTruthy();
			expect(strip.every((slide) => slide.backgroundImage === active[0]?.backgroundImage)).toBe(
				true,
			);
			expect(room.every((slide) => !slide.backgroundImage && slide.backgroundImagePath)).toBe(true);
			expect(Y.encodeStateAsUpdate(peer)).toEqual(before);
		} finally {
			handler.dispose();
			doc.destroy();
			peer.destroy();
		}
	});

	it('prints a native notes picture with the package byte loader', async () => {
		const file = await readFile(
			new URL('../../pdf-export/fixtures/native-notes-picture.pptx', import.meta.url),
		);
		const handler = new PptxHandler();
		try {
			const data = await handler.load(Uint8Array.from(file).buffer, { eagerDecodeImages: true });
			const seed = preparePackageSlides(data.slides, file, 1024);
			if (typeof seed === 'string') throw Error(seed);
			const path = seed[0]!.notesShapes?.find((el) => el.type === 'picture')?.imagePath;
			if (!path) throw Error('Missing notes picture');
			expect(packagePictureView(seed).missing.has(path)).toBe(true);
			const url = await handler.getImageData(path);
			const { display } = packagePictureView(seed, new Map([[path, url]]));
			expect(display[0]!.notesShapes?.find((el) => el.type === 'picture')?.imageData).toBe(url);
			const { bytes, report } = await exportPptxPdf(
				{ ...data, slides: seed },
				{ layout: 'notes', loadImage: (part) => handler.getMediaArrayBuffer(part) },
			);
			expect(report.omitted).toEqual([]);
			const page = await (await openPdf(bytes)).page(0, { images: true });
			expect(page.images).toHaveLength(1);
		} finally {
			handler.dispose();
		}
	});

	it('prints a background a room names by path with the package byte loader', async () => {
		// A decodable RGB picture, so the PDF has an image to show for each slide.
		const file = await masterBackgroundDeck(2, otherPixel);
		const handler = new PptxHandler();
		const doc = new Y.Doc(),
			join = new Y.Doc();
		try {
			const data = await handler.load(file.slice().buffer);
			const seed = preparePackageSlides(data.slides, file, 0);
			if (typeof seed === 'string') throw Error(seed);
			const room = joinRoom(seed, doc, join).slides;
			expect(room[0]).not.toHaveProperty('backgroundImage');
			// An unrelated edit through the core updateSlide keeps the room's form.
			for (const slides of [room, updateSlide(room, 0, { notes: 'edited' })]) {
				const { bytes, report } = await exportPptxPdf(
					{ ...data, slides },
					{ loadImage: (part) => handler.getMediaArrayBuffer(part) },
				);
				expect(report.omitted).toEqual([]);
				const pdf = await openPdf(bytes);
				for (const index of [0, 1])
					expect((await pdf.page(index, { images: true })).images).toHaveLength(1);
			}
		} finally {
			handler.dispose();
			doc.destroy();
			join.destroy();
		}
	});
});
