import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { convertLatexToOmml } from '../../../math/index';
import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../core/PptxHandler';
import type { TextPptxElement, TextSegment } from '../../core/types';

const equation = (
	text: string,
	equationXml: TextSegment['equationXml'] = { 'm:oMath': { 'm:r': { 'm:t': text } } },
	style: TextSegment['style'] = {},
): TextSegment => ({ text: '[Equation]', style, equationXml });

/** A deck with a new equation in a text box and in the notes. */
async function savedDeck(inBox = equation(' x '), inNotes = equation('y')): Promise<Uint8Array> {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	const slide = createSlide('Blank')
		.addText('text', { x: 10, y: 10, width: 200, height: 50 })
		.build();
	const box = slide.elements.at(-1) as TextPptxElement;
	box.textSegments = [{ text: 'If ', style: {} }, inBox];
	box.text = 'If [Equation]';
	slide.notes = 'So [Equation]';
	slide.notesSegments = [{ text: 'So ', style: {} }, inNotes];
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

	// PowerPoint reads `val` of no prefix as no value at all, or refuses the whole file.
	it.each(['ppt/slides/slide1.xml', 'ppt/notesSlides/notesSlide1.xml'])(
		'has the prefix of Office Math on every attribute in %s, and its properties first',
		async (name) => {
			const latex = String.raw`\begin{pmatrix}a&b\\c&d\end{pmatrix}+\sum_{i=0}^{n}{i}+\binom{n}{k}+\hat{x}+\overbrace{a}+\left[x\right]`;
			const xml = await partOf(
				await savedDeck(
					equation('', convertLatexToOmml(latex)),
					equation('', convertLatexToOmml(latex)),
				),
				name,
			);
			expect(xml).not.toMatch(/<m:\w+ val=/u);
			expect(xml).toContain('<m:chr m:val="∑">');
			expect(xml).toContain('<m:begChr m:val="[">');
			expect(xml).toContain('<m:count m:val="2">');
			expect(xml).toMatch(/<m:type m:val="noBar"><\/m:type><m:ctrlPr>/u);
			expect(xml).toMatch(/<m:pos m:val="top"><\/m:pos><m:vertJc m:val="bot"><\/m:vertJc>/u);
		},
	);

	it('has the size and colour of its text, in the signs as well', async () => {
		const xml = await partOf(
			await savedDeck(
				equation('', convertLatexToOmml(String.raw`\frac{a}{b}`), {
					fontSize: 40,
					color: '#FF0000',
				}),
			),
			'ppt/slides/slide1.xml',
		);
		const math = /<a14:m>[^]*<\/a14:m>/u.exec(xml)![0];
		expect(math.match(/ sz="3000"/gu)).toHaveLength(3);
		expect(math.match(/<a:srgbClr val="FF0000">/gu)).toHaveLength(3);
		expect(math.match(/<a:latin typeface="Cambria Math">/gu)).toHaveLength(3);
		expect(math).toMatch(/<m:fPr><m:ctrlPr><a:rPr/u);
	});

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
