import { describe, expect, it } from 'vitest';

import { PresentationBuilder } from '../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../core/PptxHandler';
import type { PptxElement, PptxSlide } from '../core/types';
import { applyDesignIdea, DESIGN_DECORATION_NAME, suggestDesigns, type DesignInput } from './index';
import { paragraphsOf } from './text';

const PIXEL =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

async function open(bytes: Uint8Array) {
	const handler = new PptxHandler();
	return { handler, data: await handler.load(bytes.slice().buffer) };
}

/** A saved and reopened slide of the default template, with real placeholders. */
async function deck(withPicture: boolean) {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	const builder = createSlide('Title and Content')
		.addPlaceholder('title', 'Where we grew')
		.addPlaceholder('body', 'North\nSouth\nWest');
	if (withPicture) builder.addImage(PIXEL, { x: 700, y: 300, width: 480, height: 320 });
	data.slides.push(builder.build());
	return open(await handler.save(data.slides));
}

type Deck = Awaited<ReturnType<typeof deck>>;
const inputOf = ({ data }: Deck): DesignInput => ({
	slide: data.slides[0]!,
	width: data.width,
	height: data.height,
	themeColorMap: data.themeColorMap,
});

const round = (value: number | undefined) => Math.round((value ?? 0) * 1000) / 1000;
const summary = (elements: readonly PptxElement[]) =>
	elements.map((element) => ({
		name: element.name,
		placeholder: element.placeholderType,
		box: [element.x, element.y, element.width, element.height].map(Math.round),
		text: paragraphsOf(element).map(({ text, fontSize }) => [text, Math.round(fontSize)]),
		colors: ('textSegments' in element ? (element.textSegments ?? []) : [])
			// A drawn bullet has the inherited colour after loading; the renderers use its text's.
			.filter(({ text, bulletInfo }) => text.trim() && !bulletInfo)
			.map(({ style }) => [style.color?.toLowerCase(), style.colorRef?.scheme]),
		fill:
			element.type === 'shape'
				? [element.shapeStyle?.fillColor?.toLowerCase(), element.shapeStyle?.fillColorRef?.scheme]
				: undefined,
		isDecorative: 'isDecorative' in element && element.isDecorative,
		crop:
			element.type === 'image' || element.type === 'picture'
				? [element.cropLeft, element.cropTop, element.cropRight, element.cropBottom].map(round)
				: undefined,
	}));

describe('an applied idea', () => {
	it.each([false, true])('is saved and opens the same (picture: %s)', async (withPicture) => {
		const { ideas } = await suggestDesigns(inputOf(await deck(withPicture)), {
			timeLimitMs: Infinity,
		});
		const drawn = ideas.filter(({ smartArt }) => !smartArt);
		expect(new Set(drawn.map(({ family }) => family)).size).toBeGreaterThan(2);
		for (const idea of drawn) {
			const { handler, data } = await deck(withPicture);
			let next = 0;
			const elements = applyDesignIdea(idea, () => `designer-shape-${(next += 1)}`);
			const slide: PptxSlide = { ...data.slides[0]!, elements };
			const saved = await open(await handler.save([slide]));
			expect([idea.id, summary(saved.data.slides[0]!.elements)]).toEqual([
				idea.id,
				summary(elements),
			]);
			const names = saved.data.slides[0]!.elements.map(({ name }) => name);
			expect(names.filter((name) => name === DESIGN_DECORATION_NAME)).toHaveLength(
				idea.addedIds.length,
			);
		}
	});
});
