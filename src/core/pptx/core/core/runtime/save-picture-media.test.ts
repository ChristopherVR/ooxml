import JSZip from 'jszip';
import { expect, it } from 'vitest';

import type { PptxSlide } from '../../types';
import { PresentationBuilder, PptxHandler } from '../../../index';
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

it('leaves out the strokes of deleted ink, but no other custom XML part', async () => {
	const type = TYPE.replace(/image$/u, 'customXml');
	const zip = new JSZip();
	const slide = 'ppt/slides/slide1.xml';
	const before =
		'<p:sld xmlns:p="p" xmlns:r="r"><p:contentPart r:id="rId1"/><p:contentPart r:id="rId2"/><p:custData r:id="rId3"/></p:sld>';
	const inkRels = rels('../ink/ink1.xml', '../ink/ink2.xml', '../../customXml/item1.xml');
	zip.file(slide, '<p:sld xmlns:p="p" xmlns:r="r"/>');
	zip.file('ppt/slides/_rels/slide1.xml.rels', inkRels.replaceAll(TYPE, type));
	// A copy of the slide still draws the second one.
	zip.file('ppt/slides/_rels/slide2.xml.rels', rels('../ink/ink2.xml').replaceAll(TYPE, type));
	for (const name of ['ppt/ink/ink1.xml', 'ppt/ink/ink2.xml', 'customXml/item1.xml'])
		zip.file(name, '<x/>');
	const shown = new Map<string, Set<string>>();
	noteShownPictures(
		shown,
		slide,
		before,
		['ink/ink1.xml', 'ink/ink2.xml', 'item1.xml'].map((target, index) => ({
			'@_Id': `rId${index + 1}`,
			'@_Type': type,
			'@_Target': `../${target}`,
		})),
	);
	const output = await archiveWithEditedPictures(zip, [], { shown, removed: new Map() });
	expect(output.file('ppt/ink/ink1.xml')).toBeNull();
	expect(output.file('ppt/ink/ink2.xml')).not.toBeNull();
	expect(output.file('customXml/item1.xml')).not.toBeNull();
	const left = await output.file('ppt/slides/_rels/slide1.xml.rels')!.async('string');
	expect(left).not.toContain('ink/');
	expect(left).toContain('customXml/item1.xml');
	// The open deck keeps them for an undo.
	expect(zip.file('ppt/ink/ink1.xml')).not.toBeNull();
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

it('leaves out caption tracks of a deleted video unless another slide still references them', async () => {
	const slide = 'ppt/slides/slide1.xml';
	const captionsRelType = 'http://schemas.microsoft.com/office/2017/10/relationships/mediaCaptions';
	const videoRelType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/video';
	const zip = new JSZip();
	zip.file(slide, '<p:sld xmlns:p="p" xmlns:r="r"><p:spTree/></p:sld>');
	zip.file(
		'ppt/slides/_rels/slide1.xml.rels',
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${videoRelType}" Target="../media/video1.mp4"/><Relationship Id="rId2" Type="${captionsRelType}" Target="../media/captions-en.vtt"/><Relationship Id="rId3" Type="${captionsRelType}" Target="../captions/shared.vtt"/></Relationships>`,
	);
	zip.file(
		'ppt/slides/_rels/slide2.xml.rels',
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${captionsRelType}" Target="../captions/shared.vtt"/></Relationships>`,
	);
	zip.file(
		'[Content_Types].xml',
		'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/ppt/media/captions-en.vtt" ContentType="text/vtt"/><Override PartName="/ppt/captions/shared.vtt" ContentType="text/vtt"/></Types>',
	);
	zip.file('ppt/media/video1.mp4', 'v');
	zip.file('ppt/media/captions-en.vtt', 'WEBVTT');
	zip.file('ppt/captions/shared.vtt', 'WEBVTT');

	const shown = new Map<string, Set<string>>();
	noteShownPictures(
		shown,
		slide,
		'<p:sld xmlns:p="p" xmlns:r="r"><p:pic><a:videoFile r:link="rId1"/><p1710:captionTrack r:embed="rId2"/><p1710:captionTrack r:embed="rId3"/></p:pic></p:sld>',
		[
			{ '@_Id': 'rId1', '@_Type': videoRelType },
			{ '@_Id': 'rId2', '@_Type': captionsRelType },
			{ '@_Id': 'rId3', '@_Type': captionsRelType },
		],
	);
	expect(shown.get(slide)).toEqual(new Set(['rId1', 'rId2', 'rId3']));

	const output = await archiveWithEditedPictures(zip, [], { shown, removed: new Map() });
	expect(output.file('ppt/media/video1.mp4')).toBeNull();
	expect(output.file('ppt/media/captions-en.vtt')).toBeNull();
	expect(output.file('ppt/captions/shared.vtt')).not.toBeNull();
	const ct = await output.file('[Content_Types].xml')!.async('string');
	expect(ct).not.toContain('captions-en.vtt');
	expect(ct).toContain('shared.vtt');
	// Live archive keeps the caption track so undo still works.
	expect(zip.file('ppt/media/captions-en.vtt')).not.toBeNull();
});

it('removes orphaned notes, charts and dangling slide links when a slide is deleted on save', async () => {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	data.slides.push(
		createSlide('Blank')
			.addText('Keep me', { x: 20, y: 20, width: 200, height: 40 })
			.setNotes('Surviving speaker notes')
			.build(),
		createSlide('Blank')
			.addText('Delete me', { x: 20, y: 20, width: 200, height: 40 })
			.addChart('bar', {
				categories: ['A', 'B'],
				series: [{ name: 'Secret', values: [1, 2] }],
			})
			.setNotes('Confidential deleted notes')
			.build(),
	);
	const initialBytes = await handler.save(data.slides);

	// Add a slide-jump hyperlink on slide 1 pointing to slide 2.
	const seededZip = await JSZip.loadAsync(initialBytes);
	const slide1Xml = await seededZip.file('ppt/slides/slide1.xml')!.async('string');
	seededZip.file(
		'ppt/slides/slide1.xml',
		slide1Xml.replace(
			'</a:rPr>',
			'<a:hlinkClick r:id="rIdJump2" action="ppaction://hlinksldjump"/></a:rPr>',
		),
	);
	const slide1Rels = await seededZip.file('ppt/slides/_rels/slide1.xml.rels')!.async('string');
	seededZip.file(
		'ppt/slides/_rels/slide1.xml.rels',
		slide1Rels.replace(
			'</Relationships>',
			'<Relationship Id="rIdJump2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slide2.xml"/></Relationships>',
		),
	);
	const withLink = await seededZip.generateAsync({ type: 'uint8array' });

	// Open, delete slide 2, and save.
	const reopened = new PptxHandler();
	const loaded = await reopened.load(Uint8Array.from(withLink).buffer);
	expect(loaded.slides).toHaveLength(2);
	const afterDelete = await reopened.save([loaded.slides[0]!]);
	const outZip = await JSZip.loadAsync(afterDelete);

	// Deleted slide's notes and chart parts are gone from the saved file.
	const partNames = Object.keys(outZip.files);
	expect(partNames.filter((n) => /^ppt\/charts\/chart\d+\.xml$/iu.test(n))).toEqual([]);
	expect(partNames.filter((n) => /^ppt\/embeddings\//iu.test(n))).toEqual([]);
	const notesFiles = partNames.filter((n) => /^ppt\/notesSlides\/notesSlide\d+\.xml$/iu.test(n));
	expect(notesFiles).toHaveLength(1);
	const remainingNotes = await outZip.file(notesFiles[0]!)!.async('string');
	expect(remainingNotes).toContain('Surviving speaker notes');
	expect(remainingNotes).not.toContain('Confidential deleted notes');

	// Dangling link on slide 1 to deleted slide 2 is stripped from both rels and XML.
	const outSlide1Rels = await outZip.file('ppt/slides/_rels/slide1.xml.rels')!.async('string');
	expect(outSlide1Rels).not.toContain('rIdJump2');
	expect(outSlide1Rels).not.toContain('slide2.xml');
	const outSlide1Xml = await outZip.file('ppt/slides/slide1.xml')!.async('string');
	expect(outSlide1Xml).not.toContain('rIdJump2');

	// Undo (re-saving with both slides) still works because the live handler archive stayed intact.
	const restored = await reopened.save(loaded.slides);
	const restoredZip = await JSZip.loadAsync(restored);
	expect(
		Object.keys(restoredZip.files).filter((n) => /^ppt\/charts\/chart\d+\.xml$/iu.test(n)),
	).toHaveLength(1);
});
