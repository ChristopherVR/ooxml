/**
 * A copy of a picture, a clip, a group with a picture in it or a slide with a picture behind it
 * shows what the original shows. Where the bytes are does not matter: in the model, in the package
 * that everybody in a room has, or in the store of the application.
 */
import { createHash } from 'node:crypto';
import { posix } from 'node:path';

import JSZip from 'jszip';
import { afterEach, describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';

import { duplicateElement, duplicateSlide, PptxHandler, PresentationBuilder } from '../../index';
import type { PptxElement, PptxSlide } from '../../index';
import { reconcileSlidesInYDoc } from '../../editor/render/collaboration-reconcile';
import {
	configureCollaborationMedia,
	preparePackageSlides,
	prepareSlidesForHostMedia,
	readSlidesForExport,
	readSlidesFromYDoc,
	writeSlidesToYDoc,
} from '../../editor/render/collaboration-sync';
import { must } from '../../test-support/access';
import { asDoc, factories, otherPixel, pixel } from '../helpers/package-collaboration';

const clip = `data:video/mp4;base64,${Buffer.from('....ftypisom....isomiso2').toString('base64')}`;
const digest = (bytes: Uint8Array) => createHash('sha1').update(bytes).digest('hex');
const NAMES = new Map(
	Object.entries({ pixel, otherPixel, clip }).map(([name, url]) => [
		digest(Buffer.from(must(url.split(',')[1]), 'base64')),
		name,
	]),
);

const cleanup: Array<() => void> = [];
afterEach(() => {
	for (const undo of cleanup.splice(0).reverse()) undo();
});
function handlerOf(): PptxHandler {
	const handler = new PptxHandler();
	cleanup.push(() => handler.dispose());
	return handler;
}

/** One slide with a picture, a clip and a group around a picture, on a picture background. */
async function mediaDeck(): Promise<Uint8Array<ArrayBuffer>> {
	const { handler, createSlide } = await PresentationBuilder.create();
	const slide = createSlide('Blank')
		.addImage(pixel, { x: 10, y: 10, width: 50, height: 50 })
		.addMedia('video', clip, { x: 100, y: 10, width: 60, height: 40 })
		.build();
	const member = createSlide('Blank').addImage(otherPixel, { width: 50, height: 50 }).build();
	const group = {
		type: 'group',
		id: 'group',
		x: 10,
		y: 200,
		width: 50,
		height: 50,
		children: member.elements.map((element) => ({ ...element, x: 0, y: 0 })),
	} as PptxElement;
	const elements = [...slide.elements, group];
	const saved = await handler.save([{ ...slide, elements, backgroundImage: otherPixel }]);
	handler.dispose();
	return Uint8Array.from(saved);
}

/** Copy every object on the slide, and the slide as it was. */
function copyAll(slides: PptxSlide[]): PptxSlide[] {
	const slide = must(slides[0]);
	const copies = slide.elements.map((element) => {
		const copy = duplicateElement(element);
		copy.x += 20;
		return copy;
	});
	return [
		{ ...slide, elements: [...slide.elements, ...copies], isDirty: true },
		{ ...duplicateSlide(slide, 2), id: 'slide-copy' },
	];
}

/** What the background and each picture of the slides name, and the media parts nothing uses. */
async function shownMedia(saved: Uint8Array) {
	const zip = await JSZip.loadAsync(saved);
	const used = new Set<string>();
	const slides: string[][] = [];
	const ids: string[][] = [];
	for (const number of [1, 2]) {
		const xml = await zip.file(`ppt/slides/slide${number}.xml`)!.async('string');
		const rels = await zip.file(`ppt/slides/_rels/slide${number}.xml.rels`)!.async('string');
		const targets = new Map(
			[...rels.matchAll(/<Relationship [^>]*>/gu)].map(([rel]) => [
				/ Id="([^"]*)"/u.exec(rel)?.[1],
				posix.join('ppt/slides', / Target="([^"]*)"/u.exec(rel)?.[1] ?? ''),
			]),
		);
		for (const target of targets.values()) used.add(target);
		const shown: string[] = [];
		for (const [owner] of xml.matchAll(/<p:bg>.*?<\/p:bg>|<p:pic>.*?<\/p:pic>/gsu)) {
			// A clip names its own bytes and the picture that stands for it.
			const id = /<p14:media [^>]*r:embed="([^"]+)"/u.exec(owner)?.[1];
			const picture = /<a:blip [^>]*r:embed="([^"]+)"/u.exec(owner)?.[1];
			const part = zip.file(targets.get(id ?? picture) ?? '');
			shown.push(part ? (NAMES.get(digest(await part.async('uint8array'))) ?? 'other') : 'missing');
			expect(zip.file(targets.get(picture) ?? '')).not.toBeNull();
		}
		slides.push(shown);
		ids.push([...xml.matchAll(/<p:cNvPr id="(\d+)"/gu)].map((match) => must(match[1])));
	}
	const media = Object.keys(zip.files).filter((path) => /^ppt\/media\/./u.test(path));
	return { slides, ids, unused: media.filter((path) => !used.has(path)) };
}

async function expectCopies(saved: Uint8Array) {
	const { slides, ids, unused } = await shownMedia(saved);
	const one = ['pixel', 'clip', 'otherPixel'];
	expect(slides).toStrictEqual([
		['otherPixel', ...one, ...one],
		['otherPixel', ...one],
	]);
	for (const slide of ids) expect(new Set(slide).size).toBe(slide.length);
	expect(unused).toStrictEqual([]);
}

/** Two people, each with the deck open, in one room. */
async function twoPeople() {
	const bytes = await mediaDeck();
	const people = [new Y.Doc(), new Y.Doc()].map((doc) => {
		cleanup.push(() => doc.destroy());
		return { doc, handler: handlerOf() };
	});
	const [mine, theirs] = [must(people[0]), must(people[1])];
	mine.doc.on('update', (update: Uint8Array) => Y.applyUpdate(theirs.doc, update));
	const { slides } = await mine.handler.load(bytes.slice().buffer);
	await theirs.handler.load(bytes.slice().buffer);
	return { bytes, slides, mine, theirs };
}

describe('the media of a copy', () => {
	it('are the same for somebody who works alone, also after another save', async () => {
		const handler = handlerOf();
		const { slides } = await handler.load((await mediaDeck()).buffer);
		const edited = copyAll(slides);
		await expectCopies(await handler.save(edited));
		await expectCopies(await handler.save(edited.map((slide) => ({ ...slide, isDirty: true }))));
	});

	it('are the same in a room whose media stay in the package', async () => {
		const { bytes, slides, mine, theirs } = await twoPeople();
		const seed = preparePackageSlides(slides, bytes, 1e6);
		if (typeof seed === 'string') throw new Error(seed);
		writeSlidesToYDoc(seed, asDoc(mine.doc), factories);
		reconcileSlidesInYDoc(copyAll(readSlidesFromYDoc(asDoc(mine.doc))), asDoc(mine.doc), factories);
		for (const { doc, handler } of [mine, theirs]) {
			const shared = readSlidesFromYDoc(asDoc(doc));
			await expectCopies(await handler.save(shared, { sharedSession: true }));
		}
	});

	it('are the same in a room whose media the application stores', async () => {
		const { slides, mine, theirs } = await twoPeople();
		const store = new Map<string, Uint8Array>();
		for (const { doc } of [mine, theirs]) {
			configureCollaborationMedia(asDoc(doc), {
				storage: 'host-only',
				storeMedia: async ({ bytes }) => {
					store.set(digest(bytes), bytes);
					return digest(bytes);
				},
				loadMedia: async (reference) => store.get(reference),
			});
		}
		await prepareSlidesForHostMedia(slides, asDoc(mine.doc));
		writeSlidesToYDoc(slides, asDoc(mine.doc), factories);
		const stored = store.size;
		const edited = copyAll(readSlidesFromYDoc(asDoc(mine.doc)));
		await prepareSlidesForHostMedia(edited, asDoc(mine.doc));
		reconcileSlidesInYDoc(edited, asDoc(mine.doc), factories);
		// A copy shows what is in the store already.
		expect(store.size).toBe(stored);
		for (const { doc, handler } of [mine, theirs]) {
			const shared = await vi.waitFor(() => readSlidesForExport(asDoc(doc)));
			await expectCopies(await handler.save(shared, { sharedSession: true }));
		}
	});
});
