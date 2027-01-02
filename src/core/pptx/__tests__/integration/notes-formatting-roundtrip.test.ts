import { describe, expect, it } from 'vitest';

import type { PptxSlide, TextSegment } from '../../core/types';
import { PptxHandler } from '../../core/PptxHandler';
import { notesDeck, RICH_NOTES_BODY, savedNotes } from '../helpers/notes-deck';

const textOf = (segments: readonly TextSegment[]) =>
	segments.map((segment) => (segment.isParagraphBreak ? '\n' : segment.text)).join('');

async function edit(change: (slide: PptxSlide) => TextSegment[], body?: string) {
	const handler = new PptxHandler();
	const deck = await handler.load(await notesDeck(body));
	const slide = deck.slides[0]!;
	const notesSegments = change(slide);
	const bytes = await handler.save([{ ...slide, notesSegments, notes: textOf(notesSegments) }]);
	return savedNotes(bytes);
}

describe('speaker notes formatting', () => {
	it('loads paragraphs, line breaks, fields and links as what they are', async () => {
		const deck = await new PptxHandler().load(await notesDeck());
		const { notesSegments = [], notes } = deck.slides[0]!;
		expect(textOf(notesSegments)).toBe(notes);
		expect(notesSegments.filter((segment) => segment.isParagraphBreak)).toHaveLength(3);
		expect(notesSegments.filter((segment) => segment.isLineBreak)).toHaveLength(1);
		expect(notesSegments.find(({ text }) => text === '1')?.fieldType).toBe('slidenum');
		expect(notesSegments.find(({ text }) => text === 'Link')?.style.hyperlink).toBe(
			'https://example.com/',
		);
	});

	it('writes every run and paragraph back when one run changes', async () => {
		const { body } = await edit((slide) =>
			slide.notesSegments!.map((segment) =>
				segment.text === ' plain' ? { ...segment, text: ' plain!' } : segment,
			),
		);
		expect(body).toBe(RICH_NOTES_BODY.replace(' plain', ' plain!'));
	});

	it('keeps formatting when a break carries no text', async () => {
		const { body } = await edit((slide) =>
			slide.notesSegments!.map((segment) =>
				segment.isParagraphBreak ? { ...segment, text: '' } : segment,
			),
		);
		expect(body).toBe(RICH_NOTES_BODY);
	});

	it('keeps formatting of notes that end in a space', async () => {
		const spaced = '<a:p><a:r><a:rPr lang="en-US" b="1"/><a:t>Bold </a:t></a:r></a:p>';
		const handler = new PptxHandler();
		const deck = await handler.load(await notesDeck(spaced));
		const { body } = await savedNotes(await handler.save(deck.slides));
		expect(body).toBe(spaced);
	});

	it('changes only the bullet of a paragraph whose bullet was turned off', async () => {
		const { body } = await edit((slide) =>
			slide.notesSegments!.map((segment) =>
				segment.text === 'Bold' ? { ...segment, bulletInfo: { none: true } } : segment,
			),
		);
		expect(body).toContain(
			'<a:pPr marL="171450" indent="-171450"><a:spcBef><a:spcPts val="600"/></a:spcBef><a:buNone/></a:pPr>',
		);
	});

	it('saves the bullet and indent given to a paragraph that had none', async () => {
		const { body } = await edit((slide) =>
			slide.notesSegments!.map((segment) =>
				segment.text === 'Red'
					? {
							...segment,
							bulletInfo: { autoNumType: 'arabicPeriod' },
							style: { ...segment.style, paragraphMarginLeft: 24 },
						}
					: segment,
			),
		);
		expect(body).toMatch(
			/^<a:p><a:pPr marL="228600"><a:buAutoNum type="arabicPeriod"[^>]*\/><\/a:pPr>/u,
		);
	});

	it('keeps an equation in its place when the text around it is edited', async () => {
		const math =
			'<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
			'<mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14"><a14:m>' +
			'<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x=1</m:t></m:r></m:oMath>' +
			'</a14:m></mc:Choice></mc:AlternateContent>';
		const run = (text: string) => `<a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r>`;
		const paragraph = (after: string) => `<a:p>${run('If ')}${math}${run(after)}</a:p>`;
		const { body } = await edit((slide) => {
			expect(slide.notes).toBe('If [Equation] then');
			expect(textOf(slide.notesSegments!)).toBe(slide.notes);
			return slide.notesSegments!.map((segment) =>
				segment.text === ' then' ? { ...segment, text: ' stop' } : segment,
			);
		}, paragraph(' then'));
		expect(body).toBe(paragraph(' stop'));
	});

	it('keeps an equation when a host sets the notes as plain text only', async () => {
		const math =
			'<a14:m xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x=1</m:t></m:r></m:oMath></a14:m>';
		const handler = new PptxHandler();
		const deck = await handler.load(await notesDeck(`<a:p>${math}</a:p>`));
		const slide = deck.slides[0]!;
		slide.notes = 'Now [Equation]\nand more';
		const { body } = await savedNotes(await handler.save(deck.slides));
		expect(body).toContain('<m:t>x=1</m:t>');
		expect(body).not.toContain('[Equation]');
		expect(body.match(/<a:p>/gu)).toHaveLength(2);
	});

	it('keeps it beside the same words typed as text, which stay text', async () => {
		const math =
			'<a14:m xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x=1</m:t></m:r></m:oMath></a14:m>';
		const handler = new PptxHandler();
		const deck = await handler.load(await notesDeck(`<a:p>${math}</a:p>`));
		deck.slides[0]!.notes = '[Equation] and [Equation]';
		const { body } = await savedNotes(await handler.save(deck.slides));
		expect(body.match(/<m:t>x=1<\/m:t>/gu)).toHaveLength(1);
		expect(body).toContain('<a:t> and [Equation]</a:t>');
	});

	it('keeps the equation whose text stands beside it, when a host leaves one out', async () => {
		const math = (name: string) =>
			`<a14:m xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>${name}</m:t></m:r></m:oMath></a14:m>`;
		const text = (words: string) => `<a:r><a:t>${words}</a:t></a:r>`;
		const handler = new PptxHandler();
		const deck = await handler.load(
			await notesDeck(`<a:p>${text('First ')}${math('x')}${text(' then ')}${math('y')}</a:p>`),
		);
		deck.slides[0]!.notes = 'Only then [Equation]';
		const { body } = await savedNotes(await handler.save(deck.slides));
		expect(body).toContain('<m:t>y</m:t>');
		expect(body).not.toContain('<m:t>x</m:t>');
	});

	it('gives a link typed in the notes its own relationship', async () => {
		const { body, rels } = await edit(() => [
			{ text: 'New', style: { hyperlink: 'https://example.org/new' } },
		]);
		const id = /hlinkClick r:id="(?<id>[^"]+)"/u.exec(body)?.groups?.id;
		expect(rels).toContain(`Id="${id}"`);
		expect(rels).toMatch(/Target="https:\/\/example\.org\/new" TargetMode="External"/u);
	});

	it.each([
		['rgb(255, 0, 0)', 'FF0000'],
		['#0f0', '00FF00'],
		['not a colour', undefined],
	])('never writes the colour %s as it is', async (color, hex) => {
		const { body } = await edit(() => [{ text: 'Typed', style: { color } }]);
		expect(/srgbClr val="(?<hex>[^"]*)"/u.exec(body)?.groups?.hex?.toUpperCase()).toBe(hex);
	});
});
