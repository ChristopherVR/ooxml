import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxElement, PptxSlide } from '../../core/types';
import { createSlidePaste } from '../../editor/render/slide-operations';

/** The objects on one slide's notes page, as View > Notes Page moves, adds and deletes them. */
const NOTES = 'ppt/notesSlides/notesSlide1.xml';
const added = (text: string) =>
	({
		id: 'notes-added-1',
		type: 'text',
		x: 100,
		y: 50,
		width: 240,
		height: 36,
		text,
	}) as PptxElement;

async function open(bytes: Uint8Array) {
	const handler = new PptxHandler();
	const { slides } = await handler.load(bytes.slice().buffer as ArrayBuffer);
	return { handler, slides, slide: slides[0]! };
}

/** A deck whose notes page has a shape next to the slide picture and the notes. */
async function deck(notes = 'Notes'): Promise<Uint8Array> {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	const slide = createSlide('Blank').build();
	if (notes) slide.notes = notes;
	data.slides.push(slide);
	const zip = await JSZip.loadAsync(await handler.save(data.slides));
	if (notes) {
		const xml = await zip.file(NOTES)!.async('string');
		const box =
			'<p:sp><p:nvSpPr><p:cNvPr id="40" name="Mine"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="952500" y="952500"/><a:ext cx="952500" cy="476250"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr b="1"/><a:t>Mine</a:t></a:r></a:p></p:txBody></p:sp>';
		zip.file(NOTES, xml.replace('</p:spTree>', `${box}</p:spTree>`));
	}
	return zip.generateAsync({ type: 'uint8array' });
}

const notesXml = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file(NOTES)!.async('string');
const withText = ({ notesShapes }: PptxSlide, text: string) =>
	(notesShapes ?? []).filter((item) => 'text' in item && item.text === text);
const mine = (slide: PptxSlide) => withText(slide, 'Mine')[0]!;

describe('objects of a notes page', () => {
	it('writes a new place and nothing else of the object', async () => {
		const { handler, slides, slide } = await open(await deck());
		const target = mine(slide);
		slide.notesShapes = slide.notesShapes!.map((item) =>
			item === target ? { ...item, x: 10, width: 200 } : item,
		);
		const bytes = await handler.save(slides);
		const xml = await notesXml(bytes);
		expect(xml).toMatch(/<a:off x="95250" y="952500"\/>\s*<a:ext cx="1905000" cy="476250"\/>/u);
		expect(xml).toContain('b="1"');
		const again = await open(bytes);
		expect(mine(again.slide)).toMatchObject({ x: 10, y: 100, width: 200, height: 50 });
		expect(again.slide.notes).toBe('Notes');
	});

	it('removes an object and brings it back when that is undone after a save', async () => {
		const { handler, slides, slide } = await open(await deck());
		const before = slide.notesShapes!;
		const target = mine(slide);
		slide.notesShapes = before.filter((item) => item !== target);
		expect(await notesXml(await handler.save(slides))).not.toContain('Mine');
		slide.notesShapes = before;
		const again = await open(await handler.save(slides));
		expect(mine(again.slide)).toMatchObject({ x: 100, y: 100 });
	});

	it('adds a text box once, also over several saves', async () => {
		const { handler, slides, slide } = await open(await deck());
		slide.notesShapes = [...slide.notesShapes!, added('Two\nlines')];
		await handler.save(slides);
		slide.notesShapes = slide.notesShapes.map((item) =>
			item.id === 'notes-added-1' ? added('Two\nchanged') : item,
		);
		const bytes = await handler.save(slides);
		const xml = await notesXml(bytes);
		expect(xml.match(/txBox="1"/gu)).toHaveLength(1);
		expect(xml).toContain('<a:t>changed</a:t>');
		expect((await open(bytes)).slide.notesShapes).toContainEqual(
			expect.objectContaining({ x: 100, y: 50, width: 240, height: 36 }),
		);
	});

	it('makes a notes page for a slide without one', async () => {
		const { handler, slides, slide } = await open(await deck(''));
		slide.notesShapes = [added('Alone')];
		const again = await open(await handler.save(slides));
		expect(withText(again.slide, 'Alone')).toHaveLength(1);
	});

	it('finds the objects of a copied slide', async () => {
		const { handler, slides, slide } = await open(await deck());
		slide.notesShapes = [...slide.notesShapes!, added('Added')];
		await handler.save(slides);
		const copy = createSlidePaste([slide], 1).copies[0]!;
		const target = mine(copy);
		copy.notesShapes = copy.notesShapes!.map((item) =>
			item === target ? { ...item, x: 30 } : item,
		);
		const again = await open(await handler.save([slide, copy]));
		expect(mine(again.slides[0]!).x).toBe(100);
		expect(mine(again.slides[1]!).x).toBe(30);
		expect(withText(again.slides[1]!, 'Added')).toHaveLength(1);
	});
});
