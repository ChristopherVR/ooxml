import JSZip from 'jszip';
import { cloneSlide, PptxHandler, type PptxSlide } from 'ooxml-core/pptx';
import { afterEach, describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import { backgroundDeck, joinRoom, otherPixel, pixel } from '../helpers/package-collaboration';

const handlers: PptxHandler[] = [];
afterEach(() => {
	for (const handler of handlers.splice(0)) handler.dispose();
});

/** Load a one-slide deck with a picture background that is cropped to its left half. */
async function open(image: string, preferDataUrls: boolean) {
	const zip = await backgroundDeck(1, image);
	const part = 'ppt/slides/slide1.xml';
	const xml = await zip.file(part)!.async('string');
	zip.file(part, xml.replace('<a:stretch>', '<a:srcRect r="50000"/><a:stretch>'));
	const handler = new PptxHandler();
	handlers.push(handler);
	const { slides } = await handler.load(await zip.generateAsync({ type: 'arraybuffer' }), {
		preferDataUrls,
	});
	return { handler, slide: slides[0]! };
}

/** The second slide's background as saved, with the bytes of the picture it names. */
async function savedBackground(handler: PptxHandler, slides: PptxSlide[]) {
	const zip = await JSZip.loadAsync(await handler.save(slides));
	const xml = await zip.file('ppt/slides/slide2.xml')!.async('string');
	const rels = await zip.file('ppt/slides/_rels/slide2.xml.rels')!.async('string');
	const background = /<p:bg>.*<\/p:bg>/su.exec(xml)?.[0] ?? '';
	const id = /r:embed="([^"]+)"/u.exec(background)?.[1];
	const rel = [...rels.matchAll(/<Relationship [^>]*>/gu)].find(([el]) => el.includes(`"${id}"`));
	const target = rel && /Target="\.\.\/([^"]+)"/u.exec(rel[0])?.[1];
	return { background, id, picture: target && (await zip.file(`ppt/${target}`)?.async('base64')) };
}

/** The slides as another person in the room has them. */
function shared(slides: PptxSlide[]): PptxSlide[] {
	const doc = new Y.Doc();
	const join = new Y.Doc();
	const room = joinRoom(slides, doc, join).slides;
	doc.destroy();
	join.destroy();
	return room;
}

const alone = (slides: PptxSlide[]) => slides;

describe.each([
	['blob URLs', false, alone],
	['data URLs', true, alone],
	['data URLs, in a room', true, shared],
])('the picture background of a slide new to the handler (%s)', (_, preferDataUrls, share) => {
	it.each([
		['another deck', otherPixel],
		['this deck', pixel],
	])('is saved with its picture when the slide comes from %s', async (from, image) => {
		const deck = await open(pixel, preferDataUrls);
		const source = from === 'this deck' ? deck : await open(image, preferDataUrls);
		const added = { ...cloneSlide(source.slide), id: 'added', rId: '' };
		// The second save must find the relationship that the first one wrote.
		for (let save = 0; save < 2; save++) {
			const { background, picture } = await savedBackground(
				deck.handler,
				share([deck.slide, added]),
			);
			expect(picture).toBe(image.slice(image.indexOf(',') + 1));
			expect(background).toMatch(/<a:srcRect r="50000"/u);
		}
	});

	it('leaves no reference to a picture that was removed', async () => {
		const deck = await open(pixel, preferDataUrls);
		const other = await open(otherPixel, preferDataUrls);
		const added: PptxSlide = {
			...cloneSlide(other.slide),
			id: 'added',
			rId: '',
			backgroundImage: undefined,
			backgroundColor: '#FF0000',
		};
		const { background, id } = await savedBackground(deck.handler, share([deck.slide, added]));
		expect(id).toBeUndefined();
		expect(background).toContain('FF0000');
	});
});
