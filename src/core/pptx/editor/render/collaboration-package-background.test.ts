import JSZip from 'jszip';
import { PptxHandler, type PptxSlide } from 'ooxml-core/pptx';
import { describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';
import { readSlidesFromYDoc } from './collaboration-sync';
import { reconcileSlidesInYDoc } from './collaboration-reconcile';
import { packagePictureView, preparePackageSlides } from './collaboration-package';
import { updateSlide } from './editor-mutations';
import {
	clearBackgroundPatch,
	mergeSlidePatch,
	solidBackgroundPatch,
} from './slide-background-patch';
import {
	asDoc,
	backgroundDeck,
	factories,
	joinRoom,
	masterBackgroundDeck,
	moveBackground,
	otherPixel as replacement,
	pixel,
} from '../../__tests__/helpers/package-collaboration';

const slide = 'ppt/slides/slide1.xml';

async function reopen(bytes: Uint8Array) {
	const reader = new PptxHandler();
	try {
		return (await reader.load(Uint8Array.from(bytes).buffer, { preferDataUrls: true })).slides;
	} finally {
		reader.dispose();
	}
}

describe('package backed collaboration backgrounds', () => {
	it.each(['slides/slide1', 'slideLayouts/slideLayout1', 'slideMasters/slideMaster1'])(
		'uses the actual background selected by the loader from %s',
		async (owner) => {
			const zip = await backgroundDeck();
			const target = owner === 'slides/slide1' ? slide : await moveBackground(zip, owner);
			if (target === slide) {
				zip.file(
					slide,
					(await zip.file(slide)!.async('string')).replace(
						'</a:blip>',
						'<a:alphaModFix amt="35000"/></a:blip>',
					),
				);
			}
			const file = await zip.generateAsync({ type: 'uint8array' });
			const peer = new PptxHandler();
			try {
				const { slides } = await peer.load(file.slice().buffer);
				expect(slides[0]?.backgroundImagePath).toMatch(/^ppt\/media\//u);
				const seed = preparePackageSlides(slides, file, 0);
				if (typeof seed === 'string') throw Error(seed);
				expect(seed[0]).not.toHaveProperty('backgroundImage');
				expect(seed[0]?.backgroundImagePath).toBe(slides[0]?.backgroundImagePath);
				const saved = await peer.save(seed);
				const xml = await (await JSZip.loadAsync(saved)).file(slide)!.async('string');
				if (target === slide) expect(xml).toContain('alphaModFix');
				else expect(xml).not.toContain('<p:bg>');
				expect((await reopen(saved))[0]?.backgroundImage).toBe(pixel);
				const edited = await peer.save([
					mergeSlidePatch(seed[0]!, { backgroundImage: replacement, isDirty: true }),
				]);
				expect((await reopen(edited))[0]?.backgroundImage).toBe(replacement);
				const undone = await peer.save([{ ...seed[0]!, isDirty: true }]);
				const restored = await reopen(undone);
				expect(restored[0]?.backgroundImage).toBe(pixel);
				if (target !== slide) {
					expect(await (await JSZip.loadAsync(undone)).file(slide)!.async('string')).not.toContain(
						'<p:bg>',
					);
				} else {
					expect(restored[0]?.backgroundImageProperties?.imageEffects?.alphaModFix).toBe(35);
					const baked = await JSZip.loadAsync(file);
					baked.file(slides[0]!.backgroundImagePath!, replacement.split(',')[1]!, { base64: true });
					baked.file(
						slide,
						(await baked.file(slide)!.async('string')).replace(
							'<a:alphaModFix amt="35000"/>',
							'<a:grayscl/>',
						),
					);
					const recolored = await baked.generateAsync({ type: 'uint8array' });
					const reader = new PptxHandler();
					const derived = await reader.load(recolored.slice().buffer);
					expect(derived.slides[0]?.backgroundImagePath).toBeUndefined();
					expect(preparePackageSlides(derived.slides, recolored, 1024)).toBe('unsupported-media');
					reader.dispose();
				}
			} finally {
				peer.dispose();
			}
		},
	);

	it('never brings back a background removed or replaced in the room', async () => {
		const file = await (await backgroundDeck(2)).generateAsync({ type: 'uint8array' });
		const peer = new PptxHandler();
		const doc = new Y.Doc(),
			join = new Y.Doc();
		try {
			const { slides } = await peer.load(file.slice().buffer);
			const seed = preparePackageSlides(slides, file, 0);
			if (typeof seed === 'string') throw Error(seed);
			let room = joinRoom(seed, doc, join).slides;
			expect(room[0]?.backgroundImagePath).toBeDefined();
			const edits: [string, (list: PptxSlide[]) => PptxSlide[]][] = [
				['remove', (list) => [mergeSlidePatch(list[0]!, { backgroundImage: undefined }), list[1]!]],
				['solid', (list) => updateSlide(list, 0, solidBackgroundPatch('#336699'))],
				['clear', (list) => updateSlide(list, 0, clearBackgroundPatch())],
				['replace', (list) => updateSlide(list, 0, { backgroundImage: replacement })],
			];
			for (const [name, edit] of edits) {
				const edited = edit(room).map((item) => ({ ...item, isDirty: true }));
				reconcileSlidesInYDoc(edited, asDoc(join), factories);
				const after = readSlidesFromYDoc(asDoc(join));
				expect(after[0], name).not.toHaveProperty('backgroundImagePath');
				expect(packagePictureView(after).missing.size, name).toBe(0);
				const image = (await reopen(await peer.save(after)))[0]?.backgroundImage;
				expect(image, name).toBe(name === 'replace' ? replacement : undefined);
				// Start the next edit from the original room again.
				reconcileSlidesInYDoc(room, asDoc(join), factories);
				room = readSlidesFromYDoc(asDoc(join));
				expect(room[0]?.backgroundImagePath).toBeDefined();
			}
		} finally {
			peer.dispose();
			doc.destroy();
			join.destroy();
		}
	});

	it.each(['own', 'master'])(
		'keeps a room slide %s background through an unrelated core updateSlide edit',
		async (kind) => {
			const file =
				kind === 'own'
					? await (await backgroundDeck(2)).generateAsync({ type: 'uint8array' })
					: await masterBackgroundDeck(2);
			const handler = new PptxHandler();
			try {
				const { slides } = await handler.load(file.slice().buffer);
				const seed = preparePackageSlides(slides, file, 0);
				if (typeof seed === 'string') throw Error(seed);
				const room = joinRoom(seed, new Y.Doc(), new Y.Doc()).slides;
				const edited = updateSlide(room, 0, { notes: 'edited' });
				expect(edited[0]?.backgroundImagePath).toBe(room[0]?.backgroundImagePath);
				const saved = await handler.save(edited.map((item) => ({ ...item, isDirty: true })));
				expect((await reopen(saved))[0]?.backgroundImage).toBe(pixel);
			} finally {
				handler.dispose();
			}
		},
	);

	it('removes a locally loaded background even when its path is left on the slide', async () => {
		const file = await (await backgroundDeck()).generateAsync({ type: 'uint8array' });
		const handler = new PptxHandler();
		try {
			const { slides } = await handler.load(file.slice().buffer);
			expect(slides[0]?.backgroundImagePath).toBeDefined();
			const saved = await handler.save([
				{ ...slides[0]!, backgroundImage: undefined, isDirty: true },
			]);
			expect((await reopen(saved))[0]?.backgroundImage).toBeUndefined();
		} finally {
			handler.dispose();
		}
	});

	it.each(['blob', 'data'])(
		'follows a new layout instead of keeping the old layout picture path (%s URLs)',
		async (urls) => {
			const zip = await backgroundDeck(2);
			const layout = await moveBackground(zip, 'slideLayouts/slideLayout1');
			const file = await zip.generateAsync({ type: 'uint8array' });
			const handler = new PptxHandler();
			try {
				const data = await handler.load(file.slice().buffer, { preferDataUrls: urls === 'data' });
				const path = data.slides[0]!.backgroundImagePath;
				expect(path).toBeDefined();
				const seed = preparePackageSlides(data.slides, file, 0);
				if (typeof seed === 'string') throw Error(seed);
				const plain = data.layoutOptions?.find((option) => option.path !== layout);
				if (!plain) throw Error('Missing a second layout');
				for (const slides of [data.slides, seed]) {
					const moved = await handler.applyLayoutToSlide(0, plain.path, slides);
					expect(moved).not.toHaveProperty('backgroundImagePath');
					expect(moved.backgroundImage).toBeUndefined();
					const back = await handler.applyLayoutToSlide(0, layout, [moved, slides[1]!]);
					expect(back.backgroundImagePath).toBe(path);
				}
			} finally {
				handler.dispose();
			}
		},
	);

	it.each(['blob', 'data'])(
		'shares a layout picture by path once a slide switches to that layout (%s URLs)',
		async (urls) => {
			const zip = await backgroundDeck(1);
			const layout = await moveBackground(zip, 'slideLayouts/slideLayout1');
			const rels = 'ppt/slides/_rels/slide1.xml.rels';
			const name = layout.slice(layout.lastIndexOf('/') + 1);
			const other = Object.keys(zip.files).find(
				(part) => /slideLayouts\/slideLayout\d+\.xml$/u.test(part) && part !== layout,
			)!;
			const xml = await zip.file(rels)!.async('string');
			zip.file(rels, xml.replace(name, other.slice(other.lastIndexOf('/') + 1)));
			const file = await zip.generateAsync({ type: 'uint8array' });
			const handler = new PptxHandler();
			try {
				const { slides } = await handler.load(file.slice().buffer, {
					preferDataUrls: urls === 'data',
				});
				expect(slides[0]).not.toHaveProperty('backgroundImagePath');
				const moved = await handler.applyLayoutToSlide(0, layout, slides);
				const seed = preparePackageSlides([moved], file, 0);
				if (typeof seed === 'string') throw Error(seed);
				expect(seed[0]!.backgroundImagePath).toMatch(/^ppt\/media\//u);
				expect(seed[0]).not.toHaveProperty('backgroundImage');
			} finally {
				handler.dispose();
			}
		},
	);

	// Another person's page applied the layout; this page has only its own file and the room.
	it.each([
		['a slide another person gave another layout', false],
		['a slide another person added', true],
	])('leaves the background of %s to the layout', async (_name, added) => {
		const zip = await backgroundDeck(2);
		const pictured = await moveBackground(zip, 'slideLayouts/slideLayout1');
		const file = await zip.generateAsync({ type: 'uint8array' });
		const author = new PptxHandler(),
			peer = new PptxHandler();
		const doc = new Y.Doc(),
			join = new Y.Doc();
		try {
			const data = await author.load(file.slice().buffer);
			await peer.load(file.slice().buffer);
			const plain = data.layoutOptions?.find((option) => option.path !== pictured);
			if (!plain) throw Error('Missing a second layout');
			const slides = added
				? [...data.slides, { id: 'slide-new', rId: '', slideNumber: 3, elements: [] } as PptxSlide]
				: [...data.slides];
			const index = added ? 2 : 0;
			await author.applyLayoutToSlide(index, added ? pictured : plain.path, slides);
			const seed = preparePackageSlides(slides, file, 0);
			if (typeof seed === 'string') throw Error(seed);
			const room = joinRoom(seed, doc, join).slides.map((item) => ({ ...item, isDirty: true }));

			const part = `ppt/slides/slide${index + 1}.xml`;
			const saved = await JSZip.loadAsync(await peer.save(room));
			expect(await saved.file(part)!.async('string')).not.toContain('<p:bg>');

			// A background somebody chose is written, and taking it back leaves nothing behind.
			const chosen = updateSlide(room, index, solidBackgroundPatch('#336699'));
			const edited = await JSZip.loadAsync(await peer.save(chosen));
			expect(await edited.file(part)!.async('string')).toContain('336699');
			const undone = await JSZip.loadAsync(await peer.save(room));
			expect(await undone.file(part)!.async('string')).not.toContain('<p:bg>');
		} finally {
			author.dispose();
			peer.dispose();
			doc.destroy();
			join.destroy();
		}
	});

	it('writes the colour of the old layout when somebody chose it under the new one', async () => {
		const file = await (await backgroundDeck(2)).generateAsync({ type: 'uint8array' });
		const peer = new PptxHandler();
		const doc = new Y.Doc(),
			join = new Y.Doc();
		try {
			const data = await peer.load(file.slice().buffer);
			const old = data.slides[1]!.backgroundColor!;
			const other = data.layoutOptions!.find(
				(option) => option.path !== peer.slideLayoutPath(data.slides[1]!.id),
			)!;
			// The other layout shows a colour of its own.
			type LayoutXml = { 'p:sldLayout': { 'p:cSld': Record<string, unknown> } };
			const { runtime } = peer as unknown as {
				runtime: { layoutXmlMap: Map<string, LayoutXml> };
			};
			runtime.layoutXmlMap.get(other.path)!['p:sldLayout']['p:cSld']['p:bg'] = {
				'p:bgPr': { 'a:solidFill': { 'a:srgbClr': { '@_val': '112233' } }, 'a:effectLst': {} },
			};
			const seed = preparePackageSlides(data.slides, file, 0);
			if (typeof seed === 'string') throw Error(seed);
			const room = joinRoom(seed, doc, join).slides;
			const moved = { ...room[1]!, layoutPath: other.path, isDirty: true };
			const save = async (slide: PptxSlide) => {
				const saved = await JSZip.loadAsync(await peer.save([room[0]!, slide]));
				return saved.file('ppt/slides/slide2.xml')!.async('string');
			};
			expect(await save({ ...moved, backgroundColor: old })).toContain('<p:bg>');
			expect(await save({ ...moved, backgroundColor: '#112233' })).not.toContain('<p:bg>');
		} finally {
			peer.dispose();
			doc.destroy();
			join.destroy();
		}
	});

	it('drops the picture path when a background style replaces the picture', async () => {
		const file = await (await backgroundDeck(2)).generateAsync({ type: 'uint8array' });
		const handler = new PptxHandler();
		try {
			const { slides } = await handler.load(file.slice().buffer);
			const seed = preparePackageSlides(slides, file, 0);
			if (typeof seed === 'string') throw Error(seed);
			expect(seed[0]?.backgroundImagePath).toBeDefined();
			const result = handler.applyBackgroundStyleToSlides(seed, {}, 2, {
				kind: 'slides',
				slideIds: [seed[0]!.id],
			});
			if (!result) throw Error('No background style');
			expect(result.slides[0]).not.toHaveProperty('backgroundImagePath');
			const saved = await handler.save(result.slides.map((item) => ({ ...item, isDirty: true })));
			expect((await reopen(saved))[0]?.backgroundImage).toBeUndefined();
		} finally {
			handler.dispose();
		}
	});

	it('encodes an original background once to compare inline room data', async () => {
		const file = await masterBackgroundDeck(6);
		const source = new PptxHandler(),
			peer = new PptxHandler();
		try {
			// One participant shares the inherited background inline, as it loaded it.
			const inline = (await source.load(file.slice().buffer, { preferDataUrls: true })).slides;
			expect(inline[0]?.backgroundImage).toBe(pixel);
			const { slides } = await peer.load(file.slice().buffer);
			const { zip } = (peer as unknown as { runtime: { zip: JSZip } }).runtime;
			const encode = vi.spyOn(zip.file(slides[0]!.backgroundImagePath!)!, 'async');
			const room = inline.map((item) => ({ ...item, isDirty: true }));
			const saved = await peer.save(room);
			await peer.save(room);
			expect(encode.mock.calls.filter(([type]) => type === 'base64')).toHaveLength(1);
			const result = await JSZip.loadAsync(saved);
			for (const index of [1, 2, 3, 4, 5, 6])
				expect(await result.file(`ppt/slides/slide${index}.xml`)!.async('string')).not.toContain(
					'<p:bg>',
				);
		} finally {
			source.dispose();
			peer.dispose();
		}
	});
});
