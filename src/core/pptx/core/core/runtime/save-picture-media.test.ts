import JSZip from 'jszip';
import { expect, it } from 'vitest';

import type { PptxSlide } from '../../types';
import { archiveWithEditedPictures, noteShownPictures } from './save-picture-media';

const TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const rels = (...targets: string[]) =>
	`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${targets
		.map(
			(target, index) => `<Relationship Id="rId${index + 1}" Type="${TYPE}" Target="${target}"/>`,
		)
		.join('')}</Relationships>`;

it.each(['gif', 'webp', 'bmp', 'emf', 'png'])(
	'leaves a replaced %s picture out of the file, and one that is still used in it',
	async (extension) => {
		const zip = new JSZip();
		const slide = 'ppt/slides/slide1.xml';
		zip.file(slide, '<p:sld xmlns:p="p" xmlns:r="r"><p:pic r:embed="rId2"/></p:sld>');
		zip.file(
			'ppt/slides/_rels/slide1.xml.rels',
			rels(`../media/old.${extension}`, '../media/new.png', `../media/shared.${extension}`),
		);
		zip.file('ppt/slides/_rels/slide2.xml.rels', rels(`../media/shared.${extension}`));
		for (const name of [`old.${extension}`, 'new.png', `shared.${extension}`])
			zip.file(`ppt/media/${name}`, 'x');
		const slides = [
			{ id: slide, elements: [{ type: 'picture', imageDataEdited: true }] },
		] as unknown as PptxSlide[];
		const output = await archiveWithEditedPictures(zip, slides);
		expect(output.file(`ppt/media/old.${extension}`)).toBeNull();
		expect(output.file(`ppt/media/shared.${extension}`)).not.toBeNull();
		expect(output.file('ppt/media/new.png')).not.toBeNull();
		// The open deck keeps it: undo can still need it.
		expect(zip.file(`ppt/media/old.${extension}`)).not.toBeNull();
	},
);

/** A slide that shows `rId1` of its three pictures; a layout shows the third. */
function deck(): JSZip {
	const zip = new JSZip();
	zip.file(
		'ppt/slides/slide1.xml',
		'<p:sld xmlns:p="p" xmlns:r="r"><p:pic r:embed="rId1"/></p:sld>',
	);
	zip.file(
		'ppt/slides/_rels/slide1.xml.rels',
		rels('../media/a.png', '../media/b.png', '../media/c.png'),
	);
	zip.file('ppt/slideLayouts/_rels/slideLayout1.xml.rels', rels('../media/c.png'));
	for (const name of ['a', 'b', 'c', 'd']) zip.file(`ppt/media/${name}.png`, 'x');
	return zip;
}

const media = (zip: JSZip) => Object.keys(zip.files).filter((name) => /media\/./u.test(name));

it('leaves out what a part showed before and shows no more, unless another part names it', async () => {
	const zip = deck();
	const shown = new Map([['ppt/slides/slide1.xml', new Set(['rId1', 'rId2', 'rId3'])]]);
	const output = await archiveWithEditedPictures(zip, [], { shown, removed: new Map() });
	// `d.png` has no use either, but it was never shown here: the file came with it.
	expect(media(output)).toEqual(['ppt/media/a.png', 'ppt/media/c.png', 'ppt/media/d.png']);
	const left = await output.file('ppt/slides/_rels/slide1.xml.rels')!.async('string');
	expect([...left.matchAll(/Id="(\w+)"/gu)].map(([, id]) => id)).toEqual(['rId1']);
	expect(media(zip)).toHaveLength(4);
});

it('keeps a picture that a part never showed in this session', async () => {
	const zip = deck();
	const shown = new Map([['ppt/slides/slide1.xml', new Set(['rId1'])]]);
	expect(await archiveWithEditedPictures(zip, [], { shown, removed: new Map() })).toBe(zip);
});

it('leaves out the pictures of a deleted slide that no other part names', async () => {
	const zip = deck();
	const removed = new Map([
		[
			'ppt/slides/slide2.xml',
			{ async: async () => rels('../media/a.png', '../media/d.png') } as unknown as Pick<
				JSZip.JSZipObject,
				'async'
			>,
		],
	]);
	const output = await archiveWithEditedPictures(zip, [], { shown: new Map(), removed });
	expect(media(output)).toEqual(['ppt/media/a.png', 'ppt/media/b.png', 'ppt/media/c.png']);
});

it('leaves out a clip with both of its relationships, unless one is still named', async () => {
	const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
	const slide = 'ppt/slides/slide1.xml';
	const build = (markup: string) => {
		const zip = new JSZip();
		zip.file(slide, `<p:sld xmlns:p="p" xmlns:r="r">${markup}</p:sld>`);
		zip.file(
			'ppt/slides/_rels/slide1.xml.rels',
			`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${office}/video" Target="../media/clip.xyz"/><Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2007/relationships/media" Target="../media/clip.xyz"/><Relationship Id="rId3" Type="${office}/video" TargetMode="External" Target="https://example.com/a.mp4"/></Relationships>`,
		);
		zip.file(
			'[Content_Types].xml',
			'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/ppt/media/clip.xyz" ContentType="video/mp4"/></Types>',
		);
		zip.file('ppt/media/clip.xyz', 'x');
		return zip;
	};
	const shown = new Map([[slide, new Set(['rId1', 'rId2', 'rId3'])]]);
	const gone = await archiveWithEditedPictures(build('<p:pic/>'), [], {
		shown,
		removed: new Map(),
	});
	expect(media(gone)).toEqual([]);
	expect(await gone.file('[Content_Types].xml')!.async('string')).not.toContain('clip.xyz');
	const left = await gone.file('ppt/slides/_rels/slide1.xml.rels')!.async('string');
	expect([...left.matchAll(/Id="(\w+)"/gu)].map(([, id]) => id)).toEqual(['rId3']);
	// Animation timing can play the clip by its id alone.
	const timed = await archiveWithEditedPictures(build('<p:sndTgt r:embed="rId2"/>'), [], {
		shown,
		removed: new Map(),
	});
	expect(media(timed)).toEqual(['ppt/media/clip.xyz']);
});

it('notes only the pictures and clips the markup names', () => {
	const shown = new Map<string, Set<string>>();
	const relationship = (id: string, type = TYPE) => ({ '@_Id': id, '@_Type': type });
	noteShownPictures(shown, 'a.xml', '<p:pic r:embed="rId1"/><p:x id="7"/><p:v r:embed="rId3"/>', [
		relationship('rId1'),
		relationship('rId2'),
		relationship('7'),
		relationship(
			'rId3',
			'http://schemas.openxmlformats.org/officeDocument/2006/relationships/video',
		),
	]);
	noteShownPictures(shown, 'b.xml', undefined, [relationship('rId1')]);
	expect([...shown]).toEqual([['a.xml', new Set(['rId1', 'rId3'])]]);
});
