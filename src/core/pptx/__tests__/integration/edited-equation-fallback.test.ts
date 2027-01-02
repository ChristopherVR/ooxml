import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { convertLatexToOmml, convertOmmlToLatex } from '../../../math/index';
import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxSlide, TextPptxElement, TextSegment } from '../../core/types';

const SLIDE = 'ppt/slides/slide1.xml';
const NOTES = 'ppt/notesSlides/notesSlide1.xml';

/** `shape` as PowerPoint saves one with an equation: an older reader gets `old` in its place. */
const inEnvelope = (shape: string, math: string, old: string): string => {
	const withText = (content: string): string =>
		shape.replace(/<a:p>[^]*<\/a:p>/u, `<a:p><a:r><a:t>If </a:t></a:r>${content}</a:p>`);
	return `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">${withText(`<a14:m>${math}</a14:m>`)}</mc:Choice><mc:Fallback>${withText(`<a:r><a:t>${old}</a:t></a:r>`)}</mc:Fallback></mc:AlternateContent>`;
};
const MATH =
	'<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e><m:r><m:t>x</m:t></m:r></m:e></m:rad></m:oMath>';

/** A deck whose text box and notes are both in an envelope. */
async function opened(): Promise<{ handler: PptxHandler; slides: PptxSlide[] }> {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	const made = createSlide('Blank')
		.addText('text', { x: 10, y: 10, width: 200, height: 50 })
		.build();
	made.notes = 'notes';
	data.slides.push(made);
	const zip = await JSZip.loadAsync(await handler.save(data.slides));
	for (const part of [SLIDE, NOTES]) {
		const xml = await zip.file(part)!.async('string');
		const last = xml.lastIndexOf('<p:sp>');
		const end = xml.lastIndexOf('</p:sp>') + '</p:sp>'.length;
		const shape = inEnvelope(xml.slice(last, end), MATH, 'old picture');
		zip.file(part, xml.slice(0, last) + shape + xml.slice(end));
	}
	const reader = new PptxHandler();
	const { slides } = await reader.load(await zip.generateAsync({ type: 'arraybuffer' }));
	return { handler: reader, slides };
}

const box = (slide: PptxSlide) => slide.elements.at(-1) as TextPptxElement;
const changed = (segments: TextSegment[] | undefined): TextSegment[] =>
	segments!.map(({ equationSourceXml: _source, ...segment }) =>
		segment.equationXml
			? { ...segment, equationXml: convertLatexToOmml(String.raw`\frac{p}{q}`) }
			: segment,
	);
const saved = async (handler: PptxHandler, slides: PptxSlide[], part: string) =>
	(await JSZip.loadAsync(await handler.save(slides))).file(part)!.async('string');

describe('an equation in a shape with a picture for older readers', () => {
	it('is read from the notes as well', async () => {
		const { slides } = await opened();
		expect(slides[0]!.notes).toBe('If [Equation]');
		const math = slides[0]!.notesSegments!.find(({ equationXml }) => equationXml)!;
		expect(convertOmmlToLatex(math.equationXml!)).toBe(String.raw`\sqrt{x}`);
	});

	it.each([SLIDE, NOTES])('keeps the picture in %s while it is not changed', async (part) => {
		const { handler, slides } = await opened();
		const [slide] = slides;
		slide!.isDirty = true;
		slide!.notes = `So ${slide!.notes}`;
		slide!.notesSegments = [{ text: 'So ', style: {} }, ...slide!.notesSegments!];
		const xml = await saved(handler, slides, part);
		expect(xml.match(/<mc:Fallback>/gu)).toHaveLength(1);
		expect(xml).toContain('old picture');
		expect(xml.match(/<a14:m>/gu)).toHaveLength(1);
	});

	it.each([SLIDE, NOTES])('leaves no picture of the former one in %s', async (part) => {
		const { handler, slides } = await opened();
		const [slide] = slides;
		slide!.isDirty = true;
		box(slide!).textSegments = changed(box(slide!).textSegments);
		slide!.notesSegments = changed(slide!.notesSegments);
		for (let round = 0; round < 2; round++) {
			const xml = await saved(handler, slides, part);
			expect(xml).not.toContain('mc:AlternateContent');
			expect(xml).not.toContain('old picture');
			expect(xml).toContain('<m:num>');
			expect(xml).toMatch(/mc:Ignorable="(?:[^"]* )?a14"/u);
			expect(xml.match(/>If </gu)).toHaveLength(1);
			slide!.isDirty = true;
		}
	});
});
