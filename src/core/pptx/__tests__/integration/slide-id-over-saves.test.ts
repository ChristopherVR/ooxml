import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxSlide } from '../../core/types';
import { createSlidePaste, makeSlideId } from '../../editor/render/slide-operations';

/**
 * A slide made in the editor keeps its id over every save. The saver remembers its part, so the
 * second save writes the same one, whatever happened to the deck in between.
 */
const PNG =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

async function openDeck() {
	const made = await PresentationBuilder.create();
	made.data.slides.push(
		made.createSlide('Blank').addText('First').addImage(PNG).build(),
		made.createSlide('Blank').addText('Second').build(),
	);
	const bytes = await made.handler.save(made.data.slides);
	const handler = new PptxHandler();
	const { slides } = await handler.load(bytes.slice().buffer as ArrayBuffer);
	return { handler, slides };
}

const text = (slide: PptxSlide) =>
	slide.elements.map((element) => ('text' in element ? (element.text ?? '') : '')).join('');

/** A slide the way the editors add one: an id of its own and no relationship. */
function copyOf(slide: PptxSlide, label: string): PptxSlide {
	const copy = createSlidePaste([slide], 9).copies[0]!;
	return {
		...copy,
		elements: copy.elements.map((element) =>
			'text' in element && element.text
				? { ...element, text: label, textSegments: [{ text: label, style: {} }] }
				: element,
		),
	};
}

async function parts(bytes: Uint8Array) {
	const zip = await JSZip.loadAsync(bytes);
	const slides = Object.keys(zip.files).filter((name) => /^ppt\/slides\/[^/]+\.xml$/u.test(name));
	const presentation = await zip.file('ppt/presentation.xml')!.async('string');
	const ids = [...presentation.matchAll(/<p:sldId\b[^>]*\bid="(\d+)"/gu)].map(([, id]) => id!);
	return { zip, slides: slides.sort(), ids };
}

async function reload(bytes: Uint8Array): Promise<PptxSlide[]> {
	return (await new PptxHandler().load(bytes.slice().buffer as ArrayBuffer)).slides;
}

describe('slide ids over saves', () => {
	it('keeps the id of a new slide and writes the same part each time', async () => {
		const { handler, slides } = await openDeck();
		const added = copyOf(slides[0]!, 'Added');
		const { id } = added;
		slides.push(added);

		const first = await parts(await handler.save(slides));
		expect(added.id).toBe(id);
		expect(added.rId).toBeTruthy();
		added.elements = added.elements.map((element) => ({ ...element, x: element.x + 10 }));
		const second = await parts(await handler.save(slides));
		// Immutable editors pass another object with the same id.
		slides[2] = { ...added, notes: 'Typed', isDirty: true };
		const bytes = await handler.save(slides);
		const third = await parts(bytes);

		expect(first.slides).toHaveLength(3);
		expect(second.slides).toEqual(first.slides);
		expect(third.slides).toEqual(first.slides);
		expect(third.ids).toEqual(first.ids);
		const media = Object.keys(first.zip.files).filter((name) => name.startsWith('ppt/media/'));
		expect(Object.keys(third.zip.files).filter((name) => name.startsWith('ppt/media/'))).toEqual(
			media,
		);
		const loaded = await reload(bytes);
		expect(loaded.map(text)).toEqual(['First', 'Second', 'Added']);
		expect(loaded[2]!.notes).toBe('Typed');
		expect(
			loaded[2]!.elements.some((element) => element.type === 'image' || element.type === 'picture'),
		).toBe(true);
	});

	it('finds the part of a slide from before its first save', async () => {
		const { handler, slides } = await openDeck();
		const added = copyOf(slides[0]!, 'Added');
		const undo = { ...added, elements: [...added.elements] };
		const first = await parts(await handler.save([...slides, added]));
		const bytes = await handler.save([...slides, undo]);
		const second = await parts(bytes);
		expect(second.slides).toEqual(first.slides);
		expect(second.ids).toEqual(first.ids);
		expect((await reload(bytes)).map(text)).toEqual(['First', 'Second', 'Added']);
	});

	it('brings back a deleted slide with its part, relationships and slide id', async () => {
		const { handler, slides } = await openDeck();
		const added = copyOf(slides[0]!, 'Added');
		const deck = [...slides, added];
		const before = await parts(await handler.save(deck));
		// Both a loaded and a new slide go; a save in between uses no name of theirs.
		const other = copyOf(slides[1]!, 'Other');
		const without = await parts(await handler.save([slides[1]!, other]));
		expect(without.slides).toHaveLength(2);

		const bytes = await handler.save([...deck, other]);
		const after = await parts(bytes);
		expect(after.slides).toEqual(expect.arrayContaining(before.slides));
		expect(after.slides).toHaveLength(4);
		expect(after.ids.slice(0, 3)).toEqual(before.ids);
		expect(new Set(after.ids).size).toBe(4);
		const loaded = await reload(bytes);
		expect(loaded.map(text)).toEqual(['First', 'Second', 'Added', 'Other']);
		for (const index of [0, 2]) {
			const picture = loaded[index]!.elements.find((element) => 'imageData' in element);
			// A loaded picture names its part; the bytes are read when it is shown.
			const { imagePath } = picture as { imagePath?: string };
			expect(imagePath && after.zip.file(imagePath)).toBeTruthy();
		}
	});

	it('follows the slides when they move, and copies the part of the slide copied from', async () => {
		const { handler, slides } = await openDeck();
		const added = copyOf(slides[0]!, 'Added');
		await handler.save([...slides, added]);
		const copy = copyOf(added, 'Copy');
		const bytes = await handler.save([copy, added, slides[1]!, slides[0]!]);
		expect((await parts(bytes)).slides).toHaveLength(4);
		const again = await handler.save([copy, added, slides[1]!, slides[0]!]);
		expect((await parts(again)).slides).toEqual((await parts(bytes)).slides);
		const loaded = await reload(again);
		expect(loaded.map(text)).toEqual(['Copy', 'Added', 'Second', 'First']);
		expect(loaded[0]!.elements.some((element) => 'imageData' in element)).toBe(true);
	});

	it('writes a slide added during a running save once', async () => {
		const { handler, slides } = await openDeck();
		const added = copyOf(slides[0]!, 'Added');
		const running = handler.save([...slides, added]);
		const late = copyOf(slides[1]!, 'Late');
		const next = handler.save([...slides, { ...added }, late]);
		expect((await parts(await running)).slides).toHaveLength(3);
		expect((await parts(await next)).slides).toHaveLength(4);
		const bytes = await handler.save([...slides, added, late]);
		expect((await parts(bytes)).slides).toHaveLength(4);
		expect((await reload(bytes)).map(text)).toEqual(['First', 'Second', 'Added', 'Late']);
	});

	it('keeps an edit made while the save ran', async () => {
		const { handler, slides } = await openDeck();
		const added = copyOf(slides[0]!, 'Added');
		let done = false;
		const running = handler.save([...slides, added]).finally(() => (done = true));
		// The save takes the slides when its turn comes; what changes from then on is newer.
		await new Promise((resolve) => setTimeout(resolve));
		expect(done).toBe(false);
		added.notes = 'Typed during the save';
		const elements = [...added.elements];
		added.elements = elements;
		await running;
		expect(added.notes).toBe('Typed during the save');
		expect(added.elements).toBe(elements);
	});

	it('keeps comments, sections and custom shows on the new slide', async () => {
		const { handler, slides } = await openDeck();
		const added: PptxSlide = {
			...copyOf(slides[1]!, 'Added'),
			sectionId: '{11111111-1111-4111-8111-111111111111}',
			comments: [{ id: 'c1', text: 'Look', author: 'A', x: 0, y: 0 }],
		};
		const deck = [...slides, added];
		const options = () => ({
			sections: [{ id: added.sectionId!, name: 'New', slideIds: [added.id] }],
			customShows: [{ id: '1', name: 'Show', slideRIds: added.rId ? [added.rId] : [] }],
		});
		await handler.save(deck, options());
		await handler.save(deck, options());
		const bytes = await handler.save(deck, options());
		const { zip, ids } = await parts(bytes);
		const xml = await zip.file('ppt/presentation.xml')!.async('string');
		expect(xml).toMatch(new RegExp(`<p14:sldId\\b[^>]*id="${ids[2]}"`, 'u'));
		expect(xml).toContain(`<p:sld r:id="${added.rId}"`);
		expect(Object.keys(zip.files).filter((name) => /comments\/.*\.xml$/u.test(name))).toHaveLength(
			1,
		);
		expect((await reload(bytes))[2]!.comments).toMatchObject([{ text: 'Look' }]);
	});

	it('gives two slides that share an id a part each', async () => {
		const { handler, slides } = await openDeck();
		const id = makeSlideId();
		const deck = [
			...slides,
			{ ...copyOf(slides[0]!, 'A'), id },
			{ ...copyOf(slides[0]!, 'B'), id },
		];
		await handler.save(deck);
		const bytes = await handler.save(deck);
		expect((await parts(bytes)).slides).toHaveLength(4);
		expect((await reload(bytes)).map(text)).toEqual(['First', 'Second', 'A', 'B']);
	});

	it('reads the layout and template shapes of a saved new slide by its own id', async () => {
		const { handler, slides } = await openDeck();
		const added = copyOf(slides[0]!, 'Added');
		const deck = [...slides, added];
		await handler.save(deck);
		const layouts = await handler.getAvailableLayoutsForSlide(2, deck);
		const updated = await handler.applyLayoutToSlide(2, layouts.at(-1)!.path, deck);
		expect(updated.id).toBe(added.id);
		deck[2] = updated;
		const loaded = await reload(await handler.save(deck));
		expect(loaded).toHaveLength(3);
		expect(loaded[2]!.layoutPath).toBe(layouts.at(-1)!.path);
	});
});
