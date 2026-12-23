import JSZip from 'jszip';
import { PptxHandler, PresentationBuilder, type PptxSlide } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import { readSlidesFromYDoc, YDOC_SLIDES_KEY } from './collaboration-sync';
import { reconcileSlidesInYDoc } from './collaboration-reconcile';
import { preparePackageSlides } from './collaboration-package';
import {
	asDoc,
	backgroundDeck,
	factories,
	joinRoom,
	otherPixel as other,
	pixel,
} from '../../__tests__/helpers/package-collaboration';
import { renameFixtureParts } from '../../__tests__/helpers/rename-package-parts';
import { relationshipsPartFor } from '../../../opc/relationships';
import { parseXml, NS } from '../../../xml';

describe('package backed collaboration save and undo', () => {
	it.each(['seed', 'room'])(
		'keeps two distinct pictures when restoring a deleted slide from the %s',
		async (source) => {
			const { handler, createSlide } = await PresentationBuilder.create();
			const slide = createSlide('Blank');
			[pixel, other].forEach((data, i) =>
				slide.addImage(data, { x: i * 100, y: 10, width: 100, height: 100 }),
			);
			const bytes = await handler.save([slide.build(), createSlide('Blank').build()]);
			handler.dispose();
			const editor = new PptxHandler(),
				peer = new PptxHandler(),
				reopened = new PptxHandler();
			const doc = new Y.Doc(),
				join = new Y.Doc();
			try {
				const { slides } = await editor.load(Uint8Array.from(bytes).buffer, {
					eagerDecodeImages: true,
					preferDataUrls: source === 'seed',
				});
				const seed = preparePackageSlides(slides, new Uint8Array(bytes), 0);
				if (typeof seed === 'string') throw Error(seed);
				expect(JSON.stringify(seed)).not.toContain('data:image/png');
				// Reverse the order so allocating relationships in order would reuse the other picture's id.
				seed[0]!.elements.reverse();
				let restored = seed;
				if (source === 'room') {
					const room = joinRoom(seed, doc, join);
					expect(new TextDecoder().decode(room.update)).not.toContain('iVBOR');
					restored = room.slides;
				}
				// As every editor saves while it is in the room.
				const deleted = await editor.save(slides.slice(1), { sharedSession: true });
				await peer.load(Uint8Array.from(deleted).buffer);
				const saved = await peer.save(restored);
				const result = await reopened.load(Uint8Array.from(saved).buffer, {
					eagerDecodeImages: true,
					preferDataUrls: true,
				});
				expect(
					result.slides[0]!.elements.filter(
						(el) => el.type === 'picture' || el.type === 'image',
					).map((el) => el.imageData),
				).toEqual([other, pixel]);
			} finally {
				editor.dispose();
				peer.dispose();
				reopened.dispose();
				doc.destroy();
				join.destroy();
			}
		},
	);

	it('never binds a restored room background to a picture that reused its part name', async () => {
		const file = await (await backgroundDeck(2)).generateAsync({ type: 'uint8array' });
		const handler = new PptxHandler(),
			reader = new PptxHandler();
		try {
			const { slides } = await handler.load(file.slice().buffer);
			const seed = preparePackageSlides(slides, file, 0);
			if (typeof seed === 'string') throw Error(seed);
			const room = joinRoom(seed, new Y.Doc(), new Y.Doc()).slides;
			// Delete the slide with the picture, then let a new picture take the freed name.
			await handler.save([{ ...room[1]!, isDirty: true }]);
			const second = { ...room[1]!, backgroundImage: other, isDirty: true };
			await handler.save([second]);
			// Undo the deletion.
			const restored = await handler.save([{ ...room[0]!, isDirty: true }, second]);
			const reopened = await reader.load(Uint8Array.from(restored).buffer, {
				preferDataUrls: true,
			});
			expect(reopened.slides.map((slide) => slide.backgroundImage)).toEqual([pixel, other]);
		} finally {
			handler.dispose();
			reader.dispose();
		}
	});

	it.each([
		['local', 'images'],
		['room', 'images'],
		['local', 'Media'],
		['room', 'Media'],
	])(
		'embeds a restored %s background from ppt/%s/ that cannot be bound again',
		async (mode, folder) => {
			// Such an internal picture loads, but binding never reuses a target outside ppt/media/.
			const rels = 'ppt/slides/_rels/slide1.xml.rels';
			const deck = await (await backgroundDeck(2)).generateAsync({ type: 'uint8array' });
			const bytes = await renameFixtureParts(
				deck,
				new Map([['ppt/media/image1.png', `ppt/${folder}/image1.png`]]),
			);
			const source = new PptxHandler(),
				peer = new PptxHandler(),
				reader = new PptxHandler();
			const doc = new Y.Doc(),
				join = new Y.Doc();
			try {
				const loaded = await source.load(bytes.slice().buffer, { preferDataUrls: true });
				expect(loaded.slides[0]?.backgroundImage).toBe(pixel);
				const { slides } = await peer.load(bytes.slice().buffer);
				let model: PptxSlide[] = [
					{ ...slides[0]!, isDirty: true, backgroundImage: pixel },
					slides[1]!,
				];
				let deleted: Uint8Array;
				if (mode === 'room') {
					const seed = preparePackageSlides(slides, bytes, 0);
					if (typeof seed === 'string') throw Error(seed);
					const room = joinRoom(seed, doc, join).slides;
					const undo = new Y.UndoManager(join.getArray(YDOC_SLIDES_KEY), {
						trackedOrigins: new Set(['edit']),
					});
					reconcileSlidesInYDoc(room.slice(1), asDoc(join), factories, 'edit');
					deleted = await peer.save(readSlidesFromYDoc(asDoc(join)));
					undo.undo();
					undo.destroy();
					model = readSlidesFromYDoc(asDoc(join));
					expect(model[0]).not.toHaveProperty('backgroundImage');
					expect(model[0]?.backgroundImagePath).toBe(`ppt/${folder}/image1.png`);
				} else {
					deleted = await peer.save(model.slice(1));
				}
				expect((await JSZip.loadAsync(deleted)).file(rels)).toBeNull();
				const saved = await peer.save(model);
				const reopened = await reader.load(Uint8Array.from(saved).buffer, {
					eagerDecodeImages: true,
					preferDataUrls: true,
				});
				expect(reopened.slides[0]?.backgroundImage).toBe(pixel);
			} finally {
				source.dispose();
				peer.dispose();
				reader.dispose();
				doc.destroy();
				join.destroy();
			}
		},
	);

	it.each([
		[false, false],
		[true, false],
		[false, true],
		[true, true],
	])(
		'rebinds a background after restoring its slide (foreground: %s, linked: %s)',
		async (foreground, linked) => {
			const { handler, createSlide } = await PresentationBuilder.create();
			const first = createSlide('Blank');
			if (foreground) first.addImage(other, { x: 10, y: 10, width: 100, height: 100 });
			let bytes = await handler.save([
				{ ...first.build(), backgroundImage: pixel },
				createSlide('Blank').build(),
			]);
			handler.dispose();
			const path = 'ppt/slides/slide1.xml',
				rels = 'ppt/slides/_rels/slide1.xml.rels';
			if (linked) {
				const zip = await JSZip.loadAsync(bytes);
				// Reserve rId2 for the effect source so the new foreground can take it after deletion.
				const move = (xml: string) => xml.replaceAll('rId2', 'rIdOld');
				const layer =
					'<a:extLst><a:ext uri="{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}"><a14:imgProps xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><a14:imgLayer r:embed="rId2"><a14:imgEffect><a14:artisticBlur radius="9"/></a14:imgEffect></a14:imgLayer></a14:imgProps></a:ext></a:extLst>';
				zip.file('ppt/media/source.png', other.split(',')[1]!, { base64: true });
				zip.file(
					path,
					move(await zip.file(path)!.async('string'))
						.replace('r:embed=', 'r:link="rIdLinked" r:embed=')
						.replace('</a:blip>', layer + '</a:blip>'),
				);
				zip.file(
					rels,
					move(await zip.file(rels)!.async('string')).replace(
						'</Relationships>',
						'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/source.png"/><Relationship Id="rIdLinked" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="https://example.invalid/photo.png" TargetMode="External"/></Relationships>',
					),
				);
				bytes = await zip.generateAsync({ type: 'uint8array' });
			}
			const editor = new PptxHandler(),
				reader = new PptxHandler();
			try {
				const { slides } = await editor.load(Uint8Array.from(bytes).buffer);
				const seed = preparePackageSlides(slides, new Uint8Array(bytes), 0);
				if (typeof seed === 'string') throw Error(seed);
				expect(seed[0]).not.toHaveProperty('backgroundImage');
				if (linked) {
					const before = await JSZip.loadAsync(await editor.save(seed));
					expect(await before.file(path)!.async('string')).toContain('r:link="rIdLinked"');
				}
				await editor.save(seed.slice(1));
				const saved = await editor.save(seed);
				const restored = await JSZip.loadAsync(saved);
				const reopened = await reader.load(Uint8Array.from(saved).buffer, {
					eagerDecodeImages: true,
					preferDataUrls: true,
				});
				// A slide that comes back in a shared session gets a part with a name of its own.
				const part = reopened.slides[0]!.id;
				const xml = await restored.file(part)!.async('string');
				const relationships = await restored.file(relationshipsPartFor(part))!.async('string');
				for (const [, id] of xml.matchAll(/r:(?:embed|link)="([^"]+)"/gu))
					expect(relationships).toContain(`Id="${id}"`);
				if (linked) {
					const layer = parseXml(xml).getElementsByTagName('a14:imgLayer')[0]!;
					const sourceId = layer.getAttributeNS(NS.r, 'embed');
					const sourceRel = Array.from(
						parseXml(relationships).getElementsByTagNameNS(NS.rels, 'Relationship'),
					).find((rel) => rel.getAttribute('Id') === sourceId);
					expect(sourceRel?.getAttribute('Target')).toBe('../media/source.png');
					expect(await restored.file('ppt/media/source.png')!.async('base64')).toBe(
						other.split(',')[1],
					);
				}
				expect(reopened.slides[0]?.backgroundImage).toBe(pixel);
				if (foreground)
					expect(reopened.slides[0]?.elements).toContainEqual(
						expect.objectContaining({ imageData: other }),
					);
			} finally {
				editor.dispose();
				reader.dispose();
			}
		},
	);
});
