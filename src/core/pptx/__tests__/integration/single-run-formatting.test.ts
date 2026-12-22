import { describe, expect, it } from 'vitest';

import { updateElement } from '../../automation/tools/element-tools';
import type { ToolContext } from '../../automation/types';
import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxElementWithText, PptxSlide, TextPptxElement, TextStyle } from '../../core/types';

/**
 * Formatting every word of a box in the text editor changes its one run; the box's own style keeps
 * what it had. The run is what the slide shows, so it is what a save writes.
 */
const KINDS: Array<[string, Partial<TextStyle>]> = [
	['bold', { bold: true }],
	['italic', { italic: true }],
	['underline', { underline: true }],
	['strikethrough', { strikethrough: true }],
	['colour', { color: '#C00000' }],
	['size', { fontSize: 40 }],
	['font', { fontFamily: 'Georgia' }],
	['language', { language: 'fr-FR' }],
	['superscript', { baseline: 30000 }],
	['spacing', { characterSpacing: 300 }],
];
const BOX: TextStyle = { fontSize: 24, fontFamily: 'Arial', color: '#112233' };

const box = (
	textStyle: TextStyle | undefined,
	style: TextStyle,
	text = 'One word',
): TextPptxElement =>
	({
		id: 'typed',
		type: 'text',
		x: 40,
		y: 40,
		width: 300,
		height: 60,
		text,
		textStyle,
		textSegments: [{ text, style }],
	}) as TextPptxElement;

async function load(bytes: Uint8Array) {
	const handler = new PptxHandler();
	return { handler, data: await handler.load(bytes.slice().buffer as ArrayBuffer) };
}

const find = (slides: PptxSlide[]) =>
	slides[0]!.elements.find((el) => 'text' in el && el.text) as PptxElementWithText;

async function reopened(element: TextPptxElement) {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	const slide = createSlide('Blank').build();
	slide.elements.push(element);
	data.slides.push(slide);
	return load(await handler.save(data.slides));
}
const runStyle = (element: PptxElementWithText) => element.textSegments![0]!.style;

describe.each(KINDS)('%s of a text that is one run', (_kind, change) => {
	it('is saved in a new box', async () => {
		const plain = await reopened(box({}, change));
		expect(runStyle(find(plain.data.slides))).toMatchObject(change);
		const own = await reopened(box(BOX, { ...BOX, ...change }));
		expect(runStyle(find(own.data.slides))).toMatchObject({ ...BOX, ...change });
	});

	it('is saved in a box of an opened file', async () => {
		const { handler, data } = await reopened(box(BOX, BOX));
		const target = find(data.slides);
		target.textSegments = target.textSegments!.map((segment) => ({
			...segment,
			style: { ...segment.style, ...change },
		}));
		const again = await load(await handler.save(data.slides));
		expect(runStyle(find(again.data.slides))).toMatchObject({ ...BOX, ...change });
	});
});

it('keeps the newer format of the words over an older one of the box', async () => {
	const { handler, data } = await reopened(box(BOX, BOX));
	const target = find(data.slides);
	target.textStyle = { ...target.textStyle, color: '#00AA00' };
	target.textSegments = target.textSegments!.map((segment) => ({
		...segment,
		style: { ...segment.style, color: '#C00000' },
	}));
	const again = await load(await handler.save(data.slides));
	expect(runStyle(find(again.data.slides))).toMatchObject({ color: '#C00000' });
});

it('writes a format that only the box of an opened file got', async () => {
	const { handler, data } = await reopened(box(BOX, BOX));
	const target = find(data.slides);
	target.textStyle = { ...target.textStyle, color: '#00AA00', bold: true };
	const again = await load(await handler.save(data.slides));
	expect(runStyle(find(again.data.slides))).toMatchObject({ color: '#00AA00', bold: true });
});

it('still writes a format the box got when its runs say nothing about it', async () => {
	const { data } = await reopened(box({ ...BOX, bold: true }, {}));
	expect(runStyle(find(data.slides))).toMatchObject({ ...BOX, bold: true });
});

it('writes a text that was replaced without its runs', async () => {
	const stale = { ...box(BOX, { bold: true }, 'Old'), text: 'New' };
	const { data } = await reopened(stale);
	expect(find(data.slides).text).toBe('New');
});

it('saves a format that the automation tools give to a box they made', async () => {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	const slide = createSlide('Blank').build();
	slide.elements.push(box(BOX, BOX));
	data.slides.push(slide);
	const change = { fontColor: '#C00000', bold: true };
	updateElement({ pptxData: data } as ToolContext, {
		slideIndex: 0,
		elementId: 'typed',
		...change,
	});
	const again = await load(await handler.save(data.slides));
	expect(runStyle(find(again.data.slides))).toMatchObject({ color: '#C00000', bold: true });
});
