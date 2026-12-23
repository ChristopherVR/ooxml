import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../core/PptxHandler';
import {
	recoverNotesShapes,
	writeNotesPageShapes,
} from '../../core/core/builders/notes-page-shapes';
import type { PptxElement, PptxSlide, XmlObject } from '../../core/types';
import { isNotesTextBox, notesTextBoxText } from '../../core/utils/notes-text-box';

/** The text of a text box that came with the file, as View > Notes Page changes it. */
const NOTES = 'ppt/notesSlides/notesSlide1.xml';
const run = (text: string, more = '') =>
	`<a:r><a:rPr lang="en-US"${more}/><a:t>${text}</a:t></a:r>`;
const PLAIN = `<a:p><a:pPr algn="ctr"/>${run('Bold ', ' b="1"')}${run('and plain')}</a:p><a:p/><a:p>${run('Last', ' i="1"')}<a:endParaRPr lang="de-DE"/></a:p>`;

async function deck(paragraphs = PLAIN): Promise<Uint8Array> {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	const slide = createSlide('Blank').build();
	slide.notes = 'Notes';
	data.slides.push(slide);
	const zip = await JSZip.loadAsync(await handler.save(data.slides));
	const xml = await zip.file(NOTES)!.async('string');
	const box = `<p:sp><p:nvSpPr><p:cNvPr id="40" name="Mine"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="952500" y="952500"/><a:ext cx="952500" cy="476250"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr wrap="none"/><a:lstStyle/>${paragraphs}</p:txBody></p:sp>`;
	zip.file(NOTES, xml.replace('</p:spTree>', `${box}</p:spTree>`));
	return zip.generateAsync({ type: 'uint8array' });
}

async function open(bytes: Uint8Array) {
	const handler = new PptxHandler();
	const { slides } = await handler.load(bytes.slice().buffer as ArrayBuffer);
	return { handler, slides, slide: slides[0]! };
}
const notesXml = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file(NOTES)!.async('string');
const boxOf = (slide: PptxSlide) => slide.notesShapes!.find(isNotesTextBox)!;
const retype = (slide: PptxSlide, text: string) => {
	const target = boxOf(slide);
	slide.notesShapes = slide.notesShapes!.map((item) =>
		item === target ? ({ ...item, text, textSegments: undefined } as PptxElement) : item,
	);
};
/** The paragraphs of the box, without the white space between tags. */
const paragraphs = (xml: string) =>
	(xml.split('name="Mine"')[1]!.split('</p:txBody>')[0]!.split('<a:lstStyle')[1] ?? '')
		.replaceAll(/>\s+</gu, '><')
		.replace(/^[^>]*>(<\/a:lstStyle>)?/u, '');

describe('text of a text box on a notes page', () => {
	it('is written with the format it had, and read again', async () => {
		const { handler, slides, slide } = await open(await deck());
		expect(notesTextBoxText(boxOf(slide))).toBe('Bold and plain\n\nLast');
		retype(slide, 'Bolder and plain\n\nMiddle & new\nLast');
		const bytes = await handler.save(slides);
		const xml = await notesXml(bytes);
		expect(xml).toContain('wrap="none"');
		const saved = paragraphs(xml);
		expect(saved).toMatch(/algn="ctr".*b="1"[^>]*>(<\/a:rPr>)?<a:t>Bolder <\/a:t>/u);
		expect(saved).toContain('<a:t>and plain</a:t>');
		expect(saved).toContain('<a:t>Middle &amp; new</a:t>');
		expect(saved).toMatch(
			/i="1"[^>]*>(<\/a:rPr>)?<a:t>Last<\/a:t><\/a:r><a:endParaRPr lang="de-DE"/u,
		);
		const again = await open(bytes);
		expect(notesTextBoxText(boxOf(again.slide))).toBe('Bolder and plain\n\nMiddle & new\nLast');
		expect(again.slide.notes).toBe('Notes');
	});

	it('leaves the part byte for byte as it was without an edit', async () => {
		const bytes = await deck();
		const { handler, slides } = await open(bytes);
		expect(await notesXml(await handler.save(slides))).toBe(await notesXml(bytes));
	});

	it('returns to the first markup when an edit is undone after a save', async () => {
		const { handler, slides, slide } = await open(await deck());
		const before = slide.notesShapes;
		// The markup as this writer spells it.
		slide.notesShapes = before!.map((item) =>
			item.id === boxOf(slide).id ? { ...item, x: 1 } : item,
		);
		const first = paragraphs(await notesXml(await handler.save(slides)));
		retype(slide, 'Other');
		expect(paragraphs(await notesXml(await handler.save(slides)))).toContain('Other');
		slide.notesShapes = before;
		expect(paragraphs(await notesXml(await handler.save(slides)))).toBe(first);
	});

	it('brings a removed box back with the text it had', async () => {
		const { handler, slides, slide } = await open(await deck());
		retype(slide, 'Changed');
		const before = slide.notesShapes!;
		slide.notesShapes = before.filter((item) => !isNotesTextBox(item));
		await handler.save(slides);
		slide.notesShapes = before;
		const again = await open(await handler.save(slides));
		expect(notesTextBoxText(boxOf(again.slide))).toBe('Changed');
	});

	it('gives a new paragraph the format of what it stands after, or before', async () => {
		const { handler, slides, slide } = await open(await deck());
		retype(slide, 'New\nBold and plain\n\nLast\nEnd');
		const saved = paragraphs(await notesXml(await handler.save(slides)));
		// The first and the last text changed: between them the paragraphs are paired one by one.
		expect(notesTextBoxText(boxOf((await open(await handler.save(slides))).slide))).toBe(
			'New\nBold and plain\n\nLast\nEnd',
		);
		expect(saved).toMatch(/<a:rPr lang="en-US" i="1"[^>]*>(<\/a:rPr>)?<a:t>End/u);
		const first = await open(await deck());
		retype(first.slide, 'New\nBold and plain\n\nLast');
		const xml = paragraphs(await notesXml(await first.handler.save(first.slides)));
		expect(xml).toMatch(/^<a:p><a:pPr algn="ctr"[^>]*>(<\/a:pPr>)?<a:r><a:rPr lang="en-US" b="1"/u);
		expect(xml).toMatch(/b="1"[^>]*>(<\/a:rPr>)?<a:t>Bold <\/a:t>/u);
	});

	it('gives an emptied paragraph and an empty box the format to type in', async () => {
		const { handler, slides, slide } = await open(await deck());
		retype(slide, '\n\nLast');
		expect(paragraphs(await notesXml(await handler.save(slides)))).toMatch(
			/^<a:p><a:pPr algn="ctr"[^>]*>(<\/a:pPr>)?<a:endParaRPr lang="en-US" b="1"/u,
		);
		const empty = await open(await deck('<a:p><a:endParaRPr lang="en-US" sz="900"/></a:p>'));
		retype(empty.slide, 'Small');
		expect(paragraphs(await notesXml(await empty.handler.save(empty.slides)))).toMatch(
			/<a:rPr lang="en-US" sz="900"[^>]*>(<\/a:rPr>)?<a:t>Small/u,
		);
	});

	it.each([
		['a field', '<a:p><a:fld id="{0}" type="slidenum"><a:rPr/><a:t>1</a:t></a:fld></a:p>'],
		['a link', '<a:p><a:r><a:rPr><a:hlinkClick r:id="rId9"/></a:rPr><a:t>Link</a:t></a:r></a:p>'],
		['a line break', `<a:p>${run('a')}<a:br/>${run('b')}</a:p>`],
		['a bullet', `<a:p><a:pPr><a:buChar char="*"/></a:pPr>${run('a')}</a:p>`],
	])('does not offer the text of a box with %s, and keeps it', async (_name, markup) => {
		const { handler, slides, slide } = await open(await deck(markup));
		const box = boxOf(slide);
		expect(notesTextBoxText(box)).toBeUndefined();
		slide.notesShapes = slide.notesShapes!.map((item) => (item === box ? { ...item, x: 1 } : item));
		const before = paragraphs(await notesXml(await deck(markup)));
		const saved = paragraphs(await notesXml(await handler.save(slides)));
		const tags = (xml: string) => xml.match(/<a:\w+|<a:t>[^<]*/gu);
		expect(tags(saved)).toEqual(tags(before));
	});

	it('keeps the line breaks of a removed box that comes back', async () => {
		const { handler, slides, slide } = await open(
			await deck(`<a:p>${run('a')}<a:br/>${run('b')}</a:p>`),
		);
		const before = slide.notesShapes!;
		slide.notesShapes = before.filter((item) => !isNotesTextBox(item));
		await handler.save(slides);
		slide.notesShapes = before;
		expect(paragraphs(await notesXml(await handler.save(slides)))).toMatch(
			/<a:t>a<\/a:t><\/a:r><a:br\/?>(<\/a:br>)?<a:r>/u,
		);
	});

	it('writes an edit into a part whose state is not known', async () => {
		const { slide } = await open(await deck());
		const node = structuredClone(boxOf(slide).rawXml) as XmlObject;
		const tree: XmlObject = { 'p:sp': [node] };
		retype(slide, 'New');
		const list = [boxOf(slide)];
		writeNotesPageShapes(tree, list, recoverNotesShapes(tree, list).known);
		expect(JSON.stringify(tree)).toContain('"a:t":"New"');
		expect(JSON.stringify(tree)).not.toContain('Last');
	});
});
