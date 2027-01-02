import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../core/PptxHandler';
import type { TextPptxElement, TextSegment } from '../../core/types';

const equation = (text: string): TextSegment => ({
	text: '[Equation]',
	style: {},
	equationXml: { 'm:oMath': { 'm:r': { 'm:t': text } } },
});

/** A deck with a new equation in a text box and in the notes. */
async function savedDeck(): Promise<Uint8Array> {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	const slide = createSlide('Blank')
		.addText('text', { x: 10, y: 10, width: 200, height: 50 })
		.build();
	const box = slide.elements.at(-1) as TextPptxElement;
	box.textSegments = [{ text: 'If ', style: {} }, equation(' x ')];
	box.text = 'If [Equation]';
	slide.notes = 'So [Equation]';
	slide.notesSegments = [{ text: 'So ', style: {} }, equation('y')];
	data.slides.push(slide);
	return handler.save(data.slides);
}

const partOf = async (bytes: Uint8Array, name: string) =>
	(await JSZip.loadAsync(bytes)).file(name)!.async('string');

describe('a new equation in the file', () => {
	it.each(['ppt/slides/slide1.xml', 'ppt/notesSlides/notesSlide1.xml'])(
		'is an extension that %s allows, not maths right in the paragraph',
		async (name) => {
			const xml = await partOf(await savedDeck(), name);
			expect(xml).toMatch(/<a14:m[^>]*><m:oMath/u);
			expect(xml).not.toMatch(/<\/a:r><m:oMath/u);
			const root = /<p:(?:sld|notes)\b[^>]*>/u.exec(xml)![0];
			expect(root).toMatch(/mc:Ignorable="(?:[^"]* )?a14"/u);
			expect(root).toContain('xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"');
		},
	);

	it('comes back with its spaces, and is written the same again', async () => {
		const bytes = await savedDeck();
		const handler = new PptxHandler();
		const { slides } = await handler.load(new Uint8Array(bytes).buffer);
		const box = slides[0]!.elements.at(-1) as TextPptxElement;
		const math = box.textSegments!.find(({ equationXml }) => equationXml)!;
		expect(JSON.stringify(math.equationXml)).toContain('" x "');
		slides[0]!.isDirty = true;
		const again = await partOf(await handler.save(slides), 'ppt/slides/slide1.xml');
		const markup = /<a14:m[^]*?<\/a14:m>/u;
		expect(markup.exec(again)![0]).toBe(
			markup.exec(await partOf(bytes, 'ppt/slides/slide1.xml'))![0],
		);
		expect(again.match(/mc:Ignorable/gu)).toHaveLength(1);
	});
});
