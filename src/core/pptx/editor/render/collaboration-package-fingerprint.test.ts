import JSZip from 'jszip';
import { PptxHandler, type PptxSlide } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import {
	backgroundDeck,
	editableDeck,
	joinRoom,
	masterBackgroundDeck,
	otherPixel,
	pixel,
	svgPicture,
	tiffPicture,
} from '../../__tests__/helpers/package-collaboration';
import { packagePictureView, preparePackageSlides } from './collaboration-package';
import {
	cloneSlides,
	updateAllSlides,
	updateElement,
	updateSlide,
	updateSlideNotes,
} from './editor-mutations';
import { mergeSlidePatch } from './slide-background-patch';

const greenPixel =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGNgOMEAAAGUAMlBGJ3rAAAAAElFTkSuQmCC';

const pictureOf = (slide: PptxSlide) =>
	slide.elements.find((el) => el.type === 'picture' || el.type === 'image');

const LOADS = {
	blob: { eagerDecodeImages: true },
	data: { eagerDecodeImages: true, preferDataUrls: true },
	lazy: {},
} as const;

/** Every background and picture of `seed` is shared by its path, with no inline copy. */
function expectSharedByPath(seed: ReturnType<typeof preparePackageSlides>, background: string) {
	if (typeof seed === 'string') throw Error(seed);
	for (const slide of seed) {
		expect(slide).not.toHaveProperty('backgroundImage');
		expect(slide.backgroundImagePath).toBe(background);
		expect(pictureOf(slide)).not.toHaveProperty('imageData');
		expect(pictureOf(slide)).toHaveProperty('imagePath');
	}
	expect(JSON.stringify(seed)).not.toContain('base64');
}

describe('package backed collaboration trusts pictures by package fingerprint', () => {
	it.each([
		['TIFF', 'blob', tiffPicture(200, 200)],
		['TIFF', 'data', tiffPicture(200, 200)],
		['SVG', 'blob', svgPicture(40_000)],
		['SVG', 'data', svgPicture(40_000)],
	])(
		'shares an inherited %s master picture by path on 30 slides (%s URLs)',
		async (_, urls, image) => {
			const file = await masterBackgroundDeck(30, image);
			const handler = new PptxHandler(),
				reader = new PptxHandler();
			const doc = new Y.Doc(),
				join = new Y.Doc();
			try {
				const { slides } = await handler.load(file.slice().buffer, {
					preferDataUrls: urls === 'data',
				});
				const path = slides[0]!.backgroundImagePath!;
				expect(path).toMatch(/^ppt\/media\/image1\.(?:tiff|svg)$/u);
				// Shown from a converted data URL, but no inline copy is needed: a zero budget is enough.
				const seed = preparePackageSlides(slides, file, 0);
				if (typeof seed === 'string') throw Error(seed);
				for (const slide of seed) {
					expect(slide).not.toHaveProperty('backgroundImage');
					expect(slide.backgroundImagePath).toBe(path);
				}
				const room = joinRoom(seed, doc, join);
				expect(new TextDecoder().decode(room.update)).not.toContain('base64');
				expect([...packagePictureView(room.slides).missing]).toEqual([path]);
				const url = await handler.getImageData(path);
				const { display } = packagePictureView(room.slides, new Map([[path, url]]));
				expect(display.map((slide) => slide.backgroundImage)).toEqual(seed.map(() => url));
				const saved = await handler.save(room.slides.map((slide) => ({ ...slide, isDirty: true })));
				const reopened = await reader.load(Uint8Array.from(saved).buffer);
				expect(reopened.slides.map((slide) => slide.backgroundImagePath)).toEqual(
					seed.map(() => path),
				);
				const [before, after] = await Promise.all(
					[file, saved].map(async (bytes) =>
						(await JSZip.loadAsync(bytes)).file(path)!.async('base64'),
					),
				);
				expect(after).toBe(before);
			} finally {
				handler.dispose();
				reader.dispose();
				doc.destroy();
				join.destroy();
			}
		},
	);

	it.each(Object.keys(LOADS) as (keyof typeof LOADS)[])(
		'keeps sharing by path after edits, undo, clones and JSON (%s load)',
		async (load) => {
			const file = await editableDeck(4);
			const handler = new PptxHandler();
			try {
				const { slides: s } = await handler.load(file.slice().buffer, LOADS[load]);
				const path = s[0]!.backgroundImagePath!;
				const text = (i: number, n: number) =>
					s[i]!.elements.filter((el) => el.type !== 'picture')[n]!;
				const edits: Record<string, PptxSlide[]> = {
					'move a text box': updateElement(s, 0, text(0, 0).id, { x: text(0, 0).x + 10 }),
					'edit body text': updateElement(s, 1, text(1, 1).id, { text: 'Edited' } as never),
					'move a picture': updateElement(s, 2, pictureOf(s[2]!)!.id, { x: 500 }),
					'edit notes': updateSlideNotes(s, 3, 'Speaker notes'),
					'apply to all': updateAllSlides(s, { transition: { type: 'fade' } as never }),
					undo: cloneSlides(s),
					structuredClone: structuredClone(s),
					JSON: JSON.parse(JSON.stringify(s)) as PptxSlide[],
				};
				expectSharedByPath(preparePackageSlides(s, file, 0), path);
				for (const list of Object.values(edits)) {
					expectSharedByPath(preparePackageSlides(list, file, 0), path);
				}
			} finally {
				handler.dispose();
			}
		},
	);

	it('keeps sharing by path after a save, then an edit', async () => {
		const file = await editableDeck(3);
		const handler = new PptxHandler();
		try {
			const { slides } = await handler.load(file.slice().buffer, LOADS.blob);
			const path = slides[0]!.backgroundImagePath!;
			const saved = await handler.save(slides);
			const title = slides[0]!.elements.find((el) => el.type !== 'picture')!;
			const edited = updateElement(slides, 0, title.id, { x: title.x + 10 });
			// The save copied every picture part unchanged, so either file names the same pictures.
			expectSharedByPath(preparePackageSlides(edited, saved, 0), path);
			expectSharedByPath(preparePackageSlides(edited, file, 0), path);
			// A save that adds a picture part names another set of pictures.
			const inserted = { ...pictureOf(slides[0]!)!, id: 'inserted', imageData: greenPixel };
			delete inserted.imagePath;
			const added = updateSlide(edited, 0, { elements: [...edited[0]!.elements, inserted] });
			const next = await handler.save(added);
			expect(preparePackageSlides(added, next, 1 << 20)).toBe('unsupported-media');
			const own = preparePackageSlides(added, file, greenPixel.length);
			if (typeof own === 'string') throw Error(own);
			expect(own[0]!.elements.find((el) => el.id === 'inserted')).toMatchObject({
				imageData: greenPixel,
			});
		} finally {
			handler.dispose();
		}
	});

	it('keeps pictures pasted or replaced after load inline and charges them', async () => {
		const file = await editableDeck(1);
		// A background of its own: a picture that is in a deck twice is one part there.
		const other = await editableDeck(1, greenPixel);
		const handler = new PptxHandler(),
			source = new PptxHandler();
		try {
			const { slides } = await handler.load(file.slice().buffer, LOADS.data);
			const foreign = await source.load(other.slice().buffer, LOADS.data);
			const pasted = { ...structuredClone(pictureOf(foreign.slides[0]!)!), id: 'pasted' };
			// The same part name in both decks, but the other deck's fingerprint.
			expect(pasted.imagePath).toBe(pictureOf(slides[0]!)!.imagePath);
			const withPaste = updateSlide(slides, 0, { elements: [...slides[0]!.elements, pasted] });
			expect(preparePackageSlides(withPaste, file, 0)).toBe('size-limit');
			// Nothing but the fingerprint tells the two apart: with this deck's it is this deck's part.
			const claimed = { ...pasted, packageFingerprint: slides[0]!.packageFingerprint };
			const own = updateSlide(slides, 0, { elements: [...slides[0]!.elements, claimed] });
			expectSharedByPath(preparePackageSlides(own, file, 0), slides[0]!.backgroundImagePath!);
			const seed = preparePackageSlides(withPaste, file, 1 << 20);
			if (typeof seed === 'string') throw Error(seed);
			expect(seed[0]!.elements.find((el) => el.id === 'pasted')).toMatchObject({
				imageData: pasted.imageData,
			});
			// Edits drop the path or mark the picture as replaced, so the original never comes back.
			const picture = pictureOf(slides[0]!)!;
			const replaced = updateElement(
				[mergeSlidePatch(slides[0]!, { backgroundImage: otherPixel })],
				0,
				picture.id,
				{ imageData: otherPixel, imageDataEdited: true } as never,
			);
			expect(preparePackageSlides(replaced, file, 2 * otherPixel.length - 1)).toBe('size-limit');
			const kept = preparePackageSlides(replaced, file, 2 * otherPixel.length);
			if (typeof kept === 'string') throw Error(kept);
			expect(kept[0]).toMatchObject({ backgroundImage: otherPixel });
			expect(kept[0]).not.toHaveProperty('backgroundImagePath');
			expect(pictureOf(kept[0]!)).toMatchObject({ imageData: otherPixel });
		} finally {
			handler.dispose();
			source.dispose();
		}
	});

	it('never trusts slides loaded from another package with the same part names', async () => {
		const target = await (await backgroundDeck(1, pixel)).generateAsync({ type: 'uint8array' });
		const source = await (
			await backgroundDeck(1, otherPixel)
		).generateAsync({
			type: 'uint8array',
		});
		const a = new PptxHandler(),
			b = new PptxHandler();
		try {
			const own = await a.load(target.slice().buffer, { preferDataUrls: true });
			const foreign = await b.load(source.slice().buffer, { preferDataUrls: true });
			const path = own.slides[0]!.backgroundImagePath;
			expect(foreign.slides[0]!.backgroundImagePath).toBe(path);
			const both = [...own.slides, ...foreign.slides];
			expect(preparePackageSlides(both, target, otherPixel.length - 1)).toBe('size-limit');
			const seed = preparePackageSlides(both, target, otherPixel.length);
			if (typeof seed === 'string') throw Error(seed);
			expect(seed[0]).toMatchObject({ backgroundImagePath: path });
			expect(seed[0]).not.toHaveProperty('backgroundImage');
			expect(seed[1]).toMatchObject({ backgroundImage: otherPixel });
			expect(seed[1]).not.toHaveProperty('backgroundImagePath');
			// The package itself changed after the load, so its part no longer holds the loaded data.
			const zip = await JSZip.loadAsync(target);
			zip.file(path!, otherPixel.split(',')[1]!, { base64: true });
			const changed = await zip.generateAsync({ type: 'uint8array' });
			const stale = preparePackageSlides(own.slides, changed, pixel.length);
			if (typeof stale === 'string') throw Error(stale);
			expect(stale[0]).toMatchObject({ backgroundImage: pixel });
		} finally {
			a.dispose();
			b.dispose();
		}
	});
});
