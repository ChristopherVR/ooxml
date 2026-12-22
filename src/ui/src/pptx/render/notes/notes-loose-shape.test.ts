import JSZip from 'jszip';
import { printPageElements, PptxHandler } from 'ooxml-core/pptx';
import type { PptxSlide } from 'ooxml-core/pptx';
import { expect, it } from 'vitest';

import { updateSlideNotes } from '../editor-mutations';
import { notesPageLayout } from './notes-page';
import {
	addNotesPageTextBox,
	notesPageObjects,
	placeNotesPageObject,
	setNotesPageText,
} from './notes-page-objects';

const NOTES = 'ppt/notesSlides/notesSlide1.xml';
const TEXT = 'Old speaker notes';
const FRAME = { x: 20, y: 30, width: 400, height: 225 };

/** A deck whose notes stand in a shape without a placeholder, as some older generators wrote. */
async function open(bytes?: Uint8Array) {
	const handler = new PptxHandler();
	if (!bytes) {
		const { handler: builder, createSlide } = await PptxHandler.createBlank();
		const made = updateSlideNotes([createSlide('Blank').build()], 0, TEXT);
		const zip = await JSZip.loadAsync(await builder.save(made));
		const xml = await zip.file(NOTES)!.async('string');
		const loose = xml.replace(/<p:ph\b[^>]*type="body"[^>]*(?:\/>|><\/p:ph>)/u, '');
		expect(loose).not.toBe(xml);
		zip.file(NOTES, loose);
		bytes = await zip.generateAsync({ type: 'uint8array' });
	}
	const { slides } = await handler.load(bytes.slice().buffer as ArrayBuffer);
	return { handler, slide: slides[0]! };
}

const layoutOf = (slide: PptxSlide) =>
	notesPageLayout({
		slides: [slide],
		slideIndex: 0,
		canvasSize: { width: 960, height: 540 },
		notesSize: { width: 720, height: 960 },
		canEdit: true,
	})!;
const objectsOf = (slide: PptxSlide) => notesPageObjects(slide, layoutOf(slide));

async function saved(handler: PptxHandler, slide: PptxSlide) {
	const bytes = await handler.save([slide]);
	const xml = await (await JSZip.loadAsync(bytes)).file(NOTES)!.async('string');
	return { xml, slide: (await open(bytes)).slide };
}

it('keeps notes that stand in a loose shape once when the slide picture moves', async () => {
	const { handler, slide } = await open();
	expect(slide.notes).toBe(TEXT);
	const picture = objectsOf(slide).find(({ kind }) => kind === 'slide')!;
	const moved = { ...slide, notesShapes: placeNotesPageObject(slide, picture.id, FRAME) };
	expect(objectsOf(moved).map(({ kind }) => kind)).toEqual(['slide']);
	expect(printPageElements({}, moved, true)).toEqual([]);
	const after = await saved(handler, moved);
	expect(after.xml.split(TEXT)).toHaveLength(2);
	expect(after.slide.notes).toBe(TEXT);
	expect(objectsOf(after.slide).map(({ kind }) => kind)).toEqual(['slide']);
	expect(layoutOf(after.slide).slideFrame).toMatchObject({ x: 20, y: 30 });
});

it('shows and saves a text box added beside such notes, and new notes in their shape', async () => {
	const { handler, slide } = await open();
	const { shapes, id } = addNotesPageTextBox(slide, { width: 720, height: 960 });
	const boxed = { ...slide, notesShapes: shapes };
	const typed = { ...boxed, notesShapes: setNotesPageText(boxed, id, 'Mine') };
	expect(objectsOf(typed).filter(({ kind }) => kind === 'object')).toMatchObject([{ id }]);
	const [edited] = updateSlideNotes([typed], 0, 'New notes');
	const after = await saved(handler, edited!);
	expect(after.xml).not.toContain(TEXT);
	expect(after.xml.split('New notes')).toHaveLength(2);
	expect(after.slide.notes).toBe('New notes');
	expect(objectsOf(after.slide).map(({ kind, label }) => [kind, label])).toEqual([
		['object', 'Mine'],
		['slide', ''],
	]);
});
