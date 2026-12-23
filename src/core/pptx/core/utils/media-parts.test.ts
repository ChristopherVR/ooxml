import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { MediaParts } from './media-parts';

const SLIDE = 'ppt/slides/slide1.xml';
const data = (text: string) => `data:image/png;base64,${btoa(text)}`;
const toBytes = (url: string) => ({
	bytes: Uint8Array.from(atob(url.slice(url.indexOf(',') + 1)), (char) => char.charCodeAt(0)),
});

const relationships = (...targets: [type: string, target: string][]) =>
	`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${targets
		.map(
			([type, target], index) =>
				`<Relationship Id="rId${index + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/>`,
		)
		.join('')}</Relationships>`;

/** `own.png` is the slide's alone; the layout has `shared.png` too. */
async function parts(...elements: object[]) {
	const zip = new JSZip();
	for (const name of ['own', 'shared']) zip.file(`ppt/media/${name}.png`, name);
	zip.file('ppt/pictures/own.png', 'elsewhere');
	zip.file('ppt/embeddings/book.xlsx', 'book');
	zip.file('ppt/presentation.xml', '<p:presentation/>');
	zip.file(
		'ppt/slides/_rels/slide1.xml.rels',
		relationships(
			['image', '../media/own.png'],
			['image', '../media/shared.png'],
			['image', '../pictures/own.png'],
			['video', '../embeddings/book.xlsx'],
		),
	);
	zip.file(
		'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
		relationships(['image', '../media/shared.png']),
	);
	const media = new MediaParts();
	media.capture(zip);
	await media.prepare(elements, SLIDE, toBytes);
	return { media, zip };
}

const picture = (imagePath: string, text: string) => ({ imagePath, imageData: data(text) });

describe('the media part a model value may write', () => {
	it.each([
		'ppt/presentation.xml',
		'ppt/embeddings/book.xlsx',
		'ppt/vbaProject.bin',
		'ppt/media/new.xml',
		'ppt/media/new.bin',
		'PPT/MEDIA/new.png',
		'ppt/media/OWN.png',
		'ppt/media/../presentation.png',
		'ppt\\media\\new.png',
	])('refuses %s', async (path) => {
		const { media } = await parts(picture(path, 'other'));
		expect(media.use(path, SLIDE, data('other'))).toBeUndefined();
	});

	it('writes a new part, and a part only this slide has, wherever the file keeps it', async () => {
		const paths = ['ppt/media/new 1.PNG', 'ppt/media/own.png', 'ppt/pictures/own.png'];
		const { media } = await parts(...paths.map((path) => picture(path, 'other')));
		for (const path of paths) expect(media.use(path, SLIDE, data('other'))).toBe('write');
	});

	it('keeps a shared part with its own bytes, and does not write others over it', async () => {
		const path = 'ppt/media/shared.png';
		const { media } = await parts({
			children: [picture(path, 'shared')],
			summaryTargets: [picture(path, 'other')],
		});
		expect(media.use(path, SLIDE, data('shared'))).toBe('keep');
		expect(media.use(path, SLIDE, data('other'))).toBeUndefined();
	});

	it('gives a part written in this save to the next object with the same bytes only', async () => {
		const { media, zip } = await parts();
		const path = 'ppt/media/new.png';
		expect(media.use(path, SLIDE, data('first'))).toBe('write');
		zip.file(path, 'first');
		expect(media.use(path, SLIDE, data('first'))).toBe('keep');
		expect(media.use(path, SLIDE, data('second'))).toBeUndefined();
	});

	it('writes a part of the slide once, so an equal third object gets its own bytes', async () => {
		const path = 'ppt/media/own.png';
		const { media } = await parts(picture(path, 'first'), picture(path, 'second'));
		expect(media.use(path, SLIDE, data('first'))).toBe('write');
		expect(media.use(path, SLIDE, data('second'))).toBeUndefined();
		expect(media.use(path, SLIDE, data('first'))).toBe('keep');
	});

	it('does not write other bytes over a part that something else of this save shows', async () => {
		const path = 'ppt/media/own.png';
		const { media } = await parts(picture(path, 'other'));
		media.hold(path);
		expect(media.use(path, SLIDE, data('other'))).toBeUndefined();
	});
});
