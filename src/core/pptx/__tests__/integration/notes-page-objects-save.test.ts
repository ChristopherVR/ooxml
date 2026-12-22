import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { reloadBytes } from '../../core/builders/sdk/master-layout-crud-xml';
import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../core/PptxHandler';
import {
	recoverNotesShapes,
	writeNotesPageShapes,
} from '../../core/core/builders/notes-page-shapes';
import type { PptxElement, PptxSlide, XmlObject } from '../../core/types';
import { createSlidePaste } from '../../editor/render/slide-operations';

/** The objects on one slide's notes page, as View > Notes Page moves, adds and deletes them. */
const NOTES = 'ppt/notesSlides/notesSlide1.xml';
const added = (text: string, id = 'notes-added-1') =>
	({
		id,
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
		expect(xml).toMatch(
			/<a:off x="95250" y="952500"><\/a:off>\s*<a:ext cx="1905000" cy="476250">/u,
		);
		expect(xml).toContain('b="1"');
		const again = await open(bytes);
		expect(mine(again.slide)).toMatchObject({ x: 10, y: 100, width: 200, height: 50 });
		expect(again.slide.notes).toBe('Notes');
	});

	it('moves and removes the first of two objects with one id, and leaves the second', async () => {
		const zip = await JSZip.loadAsync(await deck());
		const source = await zip.file(NOTES)!.async('string');
		const box = source.slice(source.lastIndexOf('<p:sp>'), source.indexOf('</p:spTree>'));
		const second = box.replace('name="Mine"', 'name="Other"').replace('<a:t>Mine', '<a:t>Other');
		zip.file(NOTES, source.replace('</p:spTree>', `${second}</p:spTree>`));
		const bytes = await zip.generateAsync({ type: 'uint8array' });
		const nodeOf = (xml: string, name: string) =>
			(xml.match(/<p:sp>.*?<\/p:sp>/gsu) ?? []).find((item) => item.includes(`name="${name}"`));

		const moved = await open(bytes);
		const target = mine(moved.slide);
		moved.slide.notesShapes = moved.slide.notesShapes!.map((item) =>
			item === target ? { ...item, x: 10 } : item,
		);
		const placed = await notesXml(await moved.handler.save(moved.slides));
		expect(nodeOf(placed, 'Mine')).toContain('x="95250"');
		expect(nodeOf(placed, 'Other')).toContain('x="952500"');

		const removed = await open(bytes);
		const first = mine(removed.slide);
		removed.slide.notesShapes = removed.slide.notesShapes!.filter((item) => item !== first);
		const left = await notesXml(await removed.handler.save(removed.slides));
		expect(nodeOf(left, 'Mine')).toBeUndefined();
		expect(nodeOf(left, 'Other')).toContain('x="952500"');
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

	it('does not take a new object for one that was removed before it', async () => {
		const { handler, slides, slide } = await open(await deck());
		const before = slide.notesShapes!;
		const target = mine(slide);
		// The object with the highest id goes first.
		slide.notesShapes = before.filter((item) => item !== target);
		await handler.save(slides);
		slide.notesShapes = [...slide.notesShapes, added('New')];
		await handler.save(slides);
		slide.notesShapes = slide.notesShapes.map((item) =>
			item.id === 'notes-added-1' ? { ...item, x: 5 } : item,
		);
		const moved = await open(await handler.save(slides));
		expect(withText(moved.slide, 'New')).toMatchObject([{ x: 5 }]);
		expect(mine(moved.slide)).toBeUndefined();
		// Undo of the first deletion, two saves later.
		slide.notesShapes = [...slide.notesShapes, target];
		const again = await open(await handler.save(slides));
		expect(mine(again.slide)).toMatchObject({ x: 100, y: 100 });
		expect(withText(again.slide, 'New')).toHaveLength(1);
	});

	it('keeps to the same objects when a master command reads the deck again', async () => {
		const { handler, slides, slide } = await open(await deck());
		const before = slide.notesShapes!;
		const target = mine(slide);
		slide.notesShapes = [
			...before.filter((item) => item !== target),
			added('First'),
			added('Second', 'notes-added-2'),
		];
		await handler.save(slides);
		slide.notesShapes = slide.notesShapes.filter(({ id }) => id !== 'notes-added-1');
		const bytes = await handler.save(slides);
		const next = await reloadBytes(handler, bytes.slice().buffer as ArrayBuffer);
		// The editor goes on with its own slides, and undoes what it did before the command.
		slide.notesShapes = slide.notesShapes.map((item) =>
			item.id === 'notes-added-2' ? { ...item, y: 9 } : item,
		);
		const moved = await open(await next.handler.save(slides));
		expect(withText(moved.slide, 'Second')).toMatchObject([{ y: 9 }]);
		expect(withText(moved.slide, 'First')).toHaveLength(0);
		slide.notesShapes = before;
		const undone = await open(await next.handler.save(slides));
		expect(mine(undone.slide)).toMatchObject({ x: 100, y: 100 });
		expect(withText(undone.slide, 'Second')).toHaveLength(0);
	});

	it('names an object by its id in the part, not by its place in the list', async () => {
		const { handler, slides, slide } = await open(await deck());
		slide.notesShapes = [...slide.notesShapes!, added('Last')];
		const first = await open(await handler.save(slides));
		const last = withText(first.slide, 'Last')[0]!;
		first.slide.notesShapes = first.slide.notesShapes!.filter((item) => item !== mine(first.slide));
		const second = await open(await first.handler.save(first.slides));
		expect(withText(second.slide, 'Last')[0]!.id).toBe(last.id);
	});

	it('moves, deletes and adds in a Strict deck over several saves', async () => {
		const { handler, slides, slide } = await open(await deck());
		const strict = { conformance: 'strict' } as const;
		const before = slide.notesShapes!;
		slide.notesShapes = [...before, added('Once')];
		await handler.save(slides, strict);
		slide.notesShapes = slide.notesShapes.map((item) =>
			item.id === 'notes-added-1' ? { ...item, x: 7 } : item,
		);
		const moved = await handler.save(slides, strict);
		expect(await notesXml(moved)).toContain('purl.oclc.org');
		expect(withText((await open(moved)).slide, 'Once')).toMatchObject([{ x: 7 }]);
		const target = mine(slide);
		slide.notesShapes = slide.notesShapes.filter((item) => item !== target);
		expect(mine((await open(await handler.save(slides, strict))).slide)).toBeUndefined();
		slide.notesShapes = before;
		const undone = await open(await handler.save(slides, strict));
		expect(mine(undone.slide)).toMatchObject({ x: 100, y: 100 });
		expect(withText(undone.slide, 'Once')).toHaveLength(0);
	});

	it('writes and undoes a first text box of a deck without a notes master', async () => {
		const { handler, slides, slide } = await open(await deck(''));
		slide.notesShapes = [added('Alone')];
		const zip = await JSZip.loadAsync(await handler.save(slides));
		expect(zip.file('ppt/notesMasters/notesMaster1.xml')).not.toBeNull();
		slide.notesShapes = undefined;
		const xml = await notesXml(await handler.save(slides));
		expect(xml).not.toContain('Alone');
		expect(xml).toContain('type="sldImg"');
		expect(xml).toContain('type="body"');
	});

	it('finds an object that a list of an older room names otherwise', async () => {
		const { handler, slides, slide } = await open(await deck());
		slide.notesShapes = slide.notesShapes!.map((item, index) => ({
			...item,
			id: `notes-shape-${index}`,
			...(item === mine(slide) && { x: 60 }),
		})) as PptxElement[];
		const again = await open(await handler.save(slides));
		expect(mine(again.slide).x).toBe(60);
	});
});

describe('recoverNotesShapes', () => {
	const node = (id: string, x: string, text?: string) => ({
		'p:nvSpPr': {
			'p:cNvPr': { '@_id': id, '@_name': id },
			'p:cNvSpPr': text === undefined ? {} : { '@_txBox': '1' },
			'p:nvPr': {},
		},
		'p:spPr': {
			'a:xfrm': {
				'a:off': { '@_x': x, '@_y': '476250' },
				'a:ext': { '@_cx': '2286000', '@_cy': '342900' },
			},
		},
		...(text !== undefined && { 'p:txBody': { 'a:p': { 'a:r': { 'a:t': text } } } }),
	});

	it('does not add a box again, keeps a move, and says when something is open', () => {
		const tree: XmlObject = { 'p:sp': [node('4', '952500', 'Box'), node('5', '0')] };
		const shape = { ...added(''), id: 'other', rawXml: node('5', '0') } as PptxElement;
		const list = [added('Box'), shape];
		const { known, complete } = recoverNotesShapes(tree, list);
		expect(complete).toBe(true);
		writeNotesPageShapes(tree, list, known);
		expect(tree['p:sp']).toHaveLength(2);
		expect(JSON.stringify((tree['p:sp'] as XmlObject[])[1])).toContain('"@_x":"952500"');
		expect(recoverNotesShapes(tree, [shape]).complete).toBe(false);
	});
});
