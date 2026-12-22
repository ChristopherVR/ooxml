/** What a converted text box is tied to survives the conversion, a save and a reopen. */
import { readFileSync } from 'node:fs';

import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
import { PptxHandler } from 'ooxml-core/pptx';
import JSZip from 'jszip';
import { beforeAll, expect, it } from 'vitest';

import { loadOnDemand } from '../../on-demand-loader';
import { preloadSmartArtBuiltinLayouts } from '../smartart-builtin-layouts';
import { canConvertToSmartArt } from './convert-to-smartart-gallery';
import { replaceElementInList } from './gallery-element-patch';
import { applyRibbonGalleryItem } from './gallery-registry';

const BLOCKS = 'urn:microsoft.com/office/officeart/2005/8/layout/default';
const DECK = new URL('../../../../../../e2e/pptx/fixtures/sample-deck.pptx', import.meta.url);
const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

beforeAll(async () => {
	await loadOnDemand();
	await preloadSmartArtBuiltinLayouts();
}, 120_000);

/** The first slide with an animated, linked and described text box, saved and reopened once. */
async function animatedDeck(edit: (xml: string) => string = (xml) => xml) {
	const first = new PptxHandler();
	const data = await first.load(buffer(readFileSync(DECK)));
	const slide = data.slides[0]!;
	const box = slide.elements.find((element) => element.name === 'TextBox 2')!;
	Object.assign(box, { altText: 'Alt words', actionClick: { url: 'https://example.com/' } });
	slide.animations = [
		{ elementId: box.id, entrance: 'fadeIn', trigger: 'onClick', sequence: 'byParagraph' },
	];
	slide.isDirty = true;
	const zip = await JSZip.loadAsync(await first.save(data.slides));
	zip.file(slide.id, edit(await zip.file(slide.id)!.async('string')));
	const handler = new PptxHandler();
	const { slides } = await handler.load(buffer(await zip.generateAsync({ type: 'uint8array' })));
	const text = slides[0]!.elements.find((element) => element.name === 'TextBox 2')!;
	return { handler, slides, slide: slides[0]!, text };
}

async function save(deck: Awaited<ReturnType<typeof animatedDeck>>, elements: PptxElement[]) {
	deck.slide.elements = elements;
	deck.slide.isDirty = true;
	const bytes = await deck.handler.save(deck.slides);
	const zip = await JSZip.loadAsync(bytes);
	const { slides } = await new PptxHandler().load(buffer(bytes));
	return { xml: await zip.file(deck.slide.id)!.async('string'), slide: slides[0]! };
}

function convert(slide: PptxSlide, element: PptxElement): PptxElement[] {
	const result = applyRibbonGalleryItem('convertToSmartArt', BLOCKS, {
		element,
		activeSlide: slide,
	});
	if (result?.kind !== 'replaceElement') throw new Error('expected a replacement');
	return replaceElementInList(slide.elements, result.elementId, result.elements)!;
}

it('keeps the animation, link, description, place in the order and content placeholder', async () => {
	const deck = await animatedDeck((xml) =>
		xml.replace(/(name="TextBox 2"[\s\S]*?)<p:nvPr>/u, '$1<p:nvPr><p:ph sz="half" idx="1"/>'),
	);
	const index = deck.slide.elements.indexOf(deck.text);
	const { xml, slide } = await save(deck, convert(deck.slide, deck.text));
	const diagram = slide.elements[index]!;
	expect(diagram).toMatchObject({
		type: 'smartArt',
		shapeId: deck.text.shapeId,
		altText: 'Alt words',
		actionClick: { url: 'https://example.com/' },
	});
	expect(/<p:nvGraphicFramePr>[\s\S]*?<\/p:nvGraphicFramePr>/u.exec(xml)?.[0]).toMatch(
		/<p:ph sz="half" idx="1">/u,
	);
	expect(slide.animations).toHaveLength(1);
	expect(slide.animations![0]).toMatchObject({ elementId: diagram.id, entrance: 'fadeIn' });
	const targets = [...xml.matchAll(/spid="([^"]*)"/gu)].map((match) => match[1]);
	expect(new Set(targets)).toEqual(new Set([deck.text.shapeId]));
	expect(xml).not.toContain('<p:bldP');
});

it('writes no effect for an animated element that was deleted', async () => {
	const deck = await animatedDeck();
	const { xml, slide } = await save(
		deck,
		deck.slide.elements.filter((element) => element !== deck.text),
	);
	expect(xml).not.toMatch(/spid=/u);
	expect(slide.animations ?? []).toEqual([]);
});

it('is not offered for text inside a group, which cannot hold a diagram', async () => {
	const { text, slide } = await animatedDeck();
	const group = { ...text, id: 'g', type: 'group', children: [text] } as PptxElement;
	expect(canConvertToSmartArt(text, slide)).toBe(true);
	expect(canConvertToSmartArt(text, { elements: [group] })).toBe(false);
});
