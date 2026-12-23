import JSZip from 'jszip';
import * as Y from 'yjs';
import { Awareness } from 'y-protocols/awareness';
import { PptxHandler, PresentationBuilder, type PptxSlide } from 'ooxml-core/pptx';
import { buildXml, NS, parseXml } from '../../../xml';
import {
	preparePackageSlides,
	readSlidesFromYDoc,
	writeSlidesToYDoc,
	type YDocLike,
	type YjsFactories,
} from '../../editor/render/collaboration-sync';

export const pixel =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRz0AAAAASUVORK5CYII=';
export const otherPixel =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGMIYGAAAAD0AFHPAznNAAAAAElFTkSuQmCC';

export const factories = {
	createMap: () => new Y.Map(),
	createArray: () => new Y.Array(),
	createText: () => new Y.Text(),
} as unknown as YjsFactories;

export const asDoc = (doc: Y.Doc) => doc as unknown as YDocLike;

/** Seed `doc` with `slides`, apply its update to a second document and read the room back. */
export function joinRoom(slides: PptxSlide[], doc: Y.Doc, join: Y.Doc) {
	writeSlidesToYDoc(slides, asDoc(doc), factories);
	const update = Y.encodeStateAsUpdate(doc);
	Y.applyUpdate(join, update);
	return { update, slides: readSlidesFromYDoc(asDoc(join)) };
}

/** A deck of `count` slides whose first slide has a picture background. */
export async function backgroundDeck(count = 1, image = pixel): Promise<JSZip> {
	const { handler, createSlide } = await PresentationBuilder.create();
	const slides = Array.from({ length: count }, () => createSlide('Blank').build());
	slides[0] = { ...slides[0]!, backgroundImage: image };
	const zip = await JSZip.loadAsync(await handler.save(slides));
	handler.dispose();
	return zip;
}

/** A one-slide deck with one ordinary picture showing `image`. */
export async function pictureDeck(image = pixel): Promise<Uint8Array> {
	const { handler, createSlide } = await PresentationBuilder.create();
	const slide = createSlide('Blank').addImage(image, { x: 10, y: 10, width: 100, height: 100 });
	const bytes = await handler.save([slide.build()]);
	handler.dispose();
	return new Uint8Array(bytes);
}

/**
 * Move slide 1's picture background, with its relationship, to `owner` (`slideLayouts/...`
 * for its own layout, or `slideMasters/slideMaster1`). Returns the part that now owns it.
 */
export async function moveBackground(zip: JSZip, owner: string): Promise<string> {
	const slide = 'ppt/slides/slide1.xml';
	const slideRels = 'ppt/slides/_rels/slide1.xml.rels';
	const layout = (await zip.file(slideRels)!.async('string')).match(/slideLayout[0-9]+\.xml/u)![0];
	const target = owner.startsWith('slideLayouts')
		? 'ppt/slideLayouts/' + layout
		: `ppt/${owner}.xml`;
	const xml = async (path: string) => parseXml(await zip.file(path)!.async('string'));
	const original = await xml(slide),
		destination = await xml(target);
	const bg = original.getElementsByTagNameNS(NS.p, 'bg')[0]!;
	bg.parentNode!.removeChild(bg);
	const relsPath = target.replace(/([^/]+)$/u, '_rels/$1.rels');
	const rels = await xml(relsPath);
	const rel = (await xml(slideRels)).getElementsByTagNameNS(NS.rels, 'Relationship');
	const img = Array.from(rel).find((el) => el.getAttribute('Type')?.endsWith('/image'))!;
	img.setAttribute('Id', 'rIdPicture');
	bg.getElementsByTagNameNS(NS.a, 'blip')[0]!.setAttributeNS(NS.r, 'r:embed', 'rIdPicture');
	const tree = destination.getElementsByTagNameNS(NS.p, 'cSld')[0]!;
	const previous = destination.getElementsByTagNameNS(NS.p, 'bg')[0];
	if (previous) tree.removeChild(previous);
	tree.insertBefore(destination.importNode(bg, true), tree.firstChild);
	rels.documentElement.appendChild(rels.importNode(img, true));
	zip.file(slide, buildXml(original));
	zip.file(target, buildXml(destination));
	zip.file(relsPath, buildXml(rels));
	return target;
}

/** A deck whose `count` slides all show one picture background from the slide master. */
export async function masterBackgroundDeck(count: number, image = pixel): Promise<Uint8Array> {
	const zip = await backgroundDeck(count, image);
	await moveBackground(zip, 'slideMasters/slideMaster1');
	return zip.generateAsync({ type: 'uint8array' });
}

/** `count` slides with a title, a body and a picture each, all showing one master picture. */
export async function editableDeck(count: number, background = pixel): Promise<Uint8Array> {
	const { handler, createSlide } = await PresentationBuilder.create();
	const slides = Array.from({ length: count }, (_, i) =>
		createSlide('Blank')
			.addText(`Title ${i + 1}`, { x: 40, y: 20, width: 600, height: 60 })
			.addText(`Body ${i + 1}`, { x: 40, y: 100, width: 400, height: 200 })
			.addImage(otherPixel, { x: 480, y: 100, width: 200, height: 200 })
			.build(),
	);
	slides[0] = { ...slides[0]!, backgroundImage: background };
	const zip = await JSZip.loadAsync(await handler.save(slides));
	handler.dispose();
	await moveBackground(zip, 'slideMasters/slideMaster1');
	return zip.generateAsync({ type: 'uint8array' });
}

/** A reader restores only slide 2 of a two-slide backing package. */
export async function restorePackageRoom() {
	const content = await editableDeck(2);
	const handler = new PptxHandler();
	const doc = new Y.Doc();
	const awareness = new Awareness(doc);
	const dispose = () => {
		awareness.destroy();
		doc.destroy();
		handler.dispose();
	};
	try {
		const original = await handler.load(content.slice().buffer);
		const seed = preparePackageSlides(original.slides, content, 0);
		if (typeof seed === 'string') throw new Error(seed);
		writeSlidesToYDoc(seed.slice(1), asDoc(doc), factories);
		const [slide] = readSlidesFromYDoc(asDoc(doc));
		if (!slide?.backgroundImagePath || slide.backgroundImage) {
			throw new Error('Expected a restored slide with a path-only background');
		}
		return {
			content,
			slide,
			doc,
			dispose,
			config: {
				roomId: 'restored-package-test',
				serverUrl: '',
				userName: 'Reader',
				role: 'viewer' as const,
				packageBackedMedia: true,
				externalSession: {
					doc,
					awareness,
					getSnapshot: () => ({ status: 'connected' as const, synced: true }),
					subscribe: () => () => {},
				},
			},
		};
	} catch (error) {
		dispose();
		throw error;
	}
}

/** A `width` by `height` greyscale baseline TIFF of noise, as a data URL. */
export function tiffPicture(width: number, height: number): string {
	const tags: [number, number, number][] = [
		[256, 4, width],
		[257, 4, height],
		[258, 3, 8],
		[259, 3, 1],
		[262, 3, 1],
		[273, 4, 0],
		[278, 4, height],
		[279, 4, width * height],
	];
	const start = 8 + 2 + tags.length * 12 + 4;
	tags[5]![2] = start;
	const bytes = new Uint8Array(start + width * height);
	const view = new DataView(bytes.buffer);
	bytes.set([0x49, 0x49, 42, 0, 8]);
	view.setUint16(8, tags.length, true);
	for (const [i, [tag, type, value]] of tags.entries()) {
		const at = 10 + i * 12;
		view.setUint16(at, tag, true);
		view.setUint16(at + 2, type, true);
		view.setUint32(at + 4, 1, true);
		if (type === 3) view.setUint16(at + 8, value, true);
		else view.setUint32(at + 8, value, true);
	}
	let seed = 7;
	for (let i = start; i < bytes.length; i++)
		bytes[i] = (seed = (seed * 1103515245 + 12345) >>> 0) >>> 24;
	return 'data:image/tiff;base64,' + Buffer.from(bytes).toString('base64');
}

/** An SVG picture of `size` bytes or more, as a data URL. */
export function svgPicture(size: number): string {
	const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"><rect width="10" height="10" fill="red"/><!--${'x'.repeat(size)}--></svg>`;
	return 'data:image/svg+xml;base64,' + Buffer.from(svg).toString('base64');
}
