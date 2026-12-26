import { describe, expect, it } from 'vitest';

import type { PptxSlide, TextSegment } from '../../types';
import { PresentationBuilder } from '../../builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../PptxHandler';

async function open(bytes: Uint8Array) {
	const handler = new PptxHandler();
	return { handler, data: await handler.load(bytes.slice().buffer) };
}

/** The body's segments of a one-slide list after `edit`, a save and a reload. */
async function reloaded(edit: (segment: TextSegment, index: number) => TextSegment) {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	data.slides.push(
		createSlide('Title and Content').addPlaceholder('body', 'North\nSouth\nWest').build(),
	);
	const deck = await open(await handler.save(data.slides));
	const slides = deck.data.slides.map((slide): PptxSlide => ({
		...slide,
		elements: slide.elements.map((element) =>
			'textSegments' in element
				? { ...element, textSegments: element.textSegments?.map(edit) }
				: element,
		) as PptxSlide['elements'],
	}));
	const saved = await open(await deck.handler.save(slides));
	const [body] = saved.data.slides[0]!.elements;
	if (!body || !('textSegments' in body)) throw new Error('Expected text');
	return (body.textSegments ?? []).filter(({ text }) => text.trim());
}

describe('the colour of a bullet without its own', () => {
	it('is the colour of its text after saving and opening again', async () => {
		const segments = await reloaded((segment) =>
			segment.text === 'South'
				? { ...segment, style: { ...segment.style, color: '#FFFFFF', colorRef: { scheme: 'bg1' } } }
				: segment,
		);
		expect(segments.map(({ text, style }) => [text.trim(), style.color?.toUpperCase()])).toEqual([
			['•', '#000000'],
			['North', '#000000'],
			['•', '#FFFFFF'],
			['South', '#FFFFFF'],
			['•', '#000000'],
			['West', '#000000'],
		]);
		expect(segments[2]!.style.colorRef).toEqual({ scheme: 'bg1' });
		expect(segments[0]!.style.colorRef).toBeUndefined();
	});
});
