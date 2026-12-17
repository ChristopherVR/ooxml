import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from './parse';
import { createListDefinition, createPictureBulletList } from './numbering-editing';
import { computeListLabels } from './numbering-format';
import { pictureBulletSizePt } from './numbering-picture';
import type { Paragraph } from './model';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const PNG = Uint8Array.from([137, 80, 78, 71, 13, 10, 26, 10, 1, 2, 3]);

function jpegSample(unit: number, vertical: number) {
	const bytes = Uint8Array.from(
		atob(
			'/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAgGBgcGBQgHBwcJCQgKDBQNDAsLDBkSEw8UHRofHh0aHBwgJC4nICIsIxwcKDcpLDAxNDQ0Hyc5PTgyPC4zNDL/2wBDAQkJCQwLDBgNDRgyIRwhMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjL/wAARCAAYADADASIAAhEBAxEB/8QAFQABAQAAAAAAAAAAAAAAAAAAAAb/xAAUEAEAAAAAAAAAAAAAAAAAAAAA/8QAFgEBAQEAAAAAAAAAAAAAAAAAAAQH/8QAFBEBAAAAAAAAAAAAAAAAAAAAAP/aAAwDAQACEQMRAD8AnwFjUgAAAAAAAAAH/9k=',
		),
		(character) => character.charCodeAt(0),
	);
	const density = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	density.setUint8(13, unit);
	density.setUint16(14, vertical);
	density.setUint16(16, vertical);
	return bytes;
}

async function pictureBulletDocx(
	bytes = PNG,
	shapeSize = 'width:9pt;height:12pt',
	extension: 'png' | 'gif' | 'jpeg' = 'png',
): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<?xml version="1.0"?><w:document xmlns:w="${W}"><w:body><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
	);
	zip.file(
		'word/numbering.xml',
		`<?xml version="1.0"?><w:numbering xmlns:w="${W}" xmlns:r="${R}" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><w:numPicBullet w:numPicBulletId="0"><w:pict><v:shape id="_x0000_i1025" type="#_x0000_t75" style="${shapeSize}"><v:imagedata r:id="rId1" o:title="bullet"/></v:shape></w:pict></w:numPicBullet><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="&#xF0B7;"/><w:lvlPicBulletId w:val="0"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
	);
	zip.file(
		'word/_rels/numbering.xml.rels',
		`<?xml version="1.0"?><Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${R}/image" Target="media/image1.${extension}"/></Relationships>`,
	);
	zip.file(`word/media/image1.${extension}`, bytes);
	zip.file(
		'[Content_Types].xml',
		`<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="${extension}" ContentType="image/${extension}"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<?xml version="1.0"?><Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${R}/numbering" Target="numbering.xml"/></Relationships>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

describe('picture bullets', () => {
	it('resolves numPicBullet through the numbering relationships and draws it as the label', async () => {
		const loaded = await loadDocx(await pictureBulletDocx());
		const catalog = loaded.model.numberingCatalog!;
		expect(catalog.pictureBullets?.['0']).toEqual({
			id: '0',
			partName: 'word/media/image1.png',
			contentType: 'image/png',
			widthPt: 9,
			heightPt: 12,
			legacyVml: true,
		});
		expect(catalog.abstractNums['0']?.levels[0]?.pictureBulletId).toBe('0');
		expect(catalog.warnings.join()).not.toContain('picture bullet');
		expect(loaded.media?.get('word/media/image1.png')).toEqual(PNG);
		const paragraph = loaded.model.blocks[0] as Paragraph;
		const label = computeListLabels(loaded.model).get(paragraph.id);
		expect(label?.picture?.partName).toBe('word/media/image1.png');
	});

	it('draws 2 pt shorter than the font, at the authored aspect ratio, as Word 16 does', () => {
		// Word 16 PDF: a 24x12 pt bullet is 18x9 pt beside 11 pt text and 70x35 at 72 pt.
		expect(pictureBulletSizePt({}, 11)).toEqual({ widthPt: 9, heightPt: 9 });
		expect(pictureBulletSizePt({ widthPt: 24, heightPt: 12 }, 11)).toEqual({
			widthPt: 18,
			heightPt: 9,
		});
		expect(pictureBulletSizePt({ widthPt: 24, heightPt: 12 }, 72)).toEqual({
			widthPt: 140,
			heightPt: 70,
		});
	});

	// Word 16 PDF of a 24 x 12 pt VML shape: doubled physical PNG height halves both sides.
	it.each([
		[
			'without density',
			'iVBORw0KGgoAAAANSUhEUgAAADAAAAAYCAIAAAAzn+mLAAAAQ0lEQVR4nM3OQQEAIBCAMKSN4WxsGP9XQJZga59LicRIjMRIjMRIjMRIjMRIjMRIjMRIjMRIjMRIjMRIjMRIjL8D0wP3HQGiNjE5qwAAAABJRU5ErkJggg==',
			12,
		],
		[
			'at 192 dpi',
			'iVBORw0KGgoAAAANSUhEUgAAADAAAAAYCAIAAAAzn+mLAAAACXBIWXMAAB2HAAAdhwGP5fFlAAAAQ0lEQVR4nM3OQQEAIBCAMKSN4WxsGP9XQJZga59LicRIjMRIjMRIjMRIjMRIjMRIjMRIjMRIjMRIjMRIjMRIjL8D0wP3HQGiNjE5qwAAAABJRU5ErkJggg==',
			24,
		],
		[
			'at 48 dpi',
			'iVBORw0KGgoAAAANSUhEUgAAADAAAAAYCAIAAAAzn+mLAAAACXBIWXMAAAdiAAAHYgE4epnbAAAAQ0lEQVR4nM3OQQEAIBCAMKSN4WxsGP9XQJZga59LicRIjMRIjMRIjMRIjMRIjMRIjMRIjMRIjMRIjMRIjMRIjL8D0wP3HQGiNjE5qwAAAABJRU5ErkJggg==',
			6,
		],
	] as const)(
		'sizes a resized VML picture bullet against the PNG physical height %s',
		async (_description, data, nativeWidthPt) => {
			const png = Uint8Array.from(atob(data), (character) => character.charCodeAt(0));
			const input = await pictureBulletDocx(png, 'width:24pt;height:12pt');
			const loaded = await loadDocx(input);
			const marker = computeListLabels(loaded.model).get(loaded.model.blocks[0]!.id);
			expect(marker?.picture).toMatchObject({ widthPt: 24, heightPt: 12, legacyVml: true });
			const result = pictureBulletSizePt(marker!.picture!, 11);
			expect(result.widthPt).toBeCloseTo(nativeWidthPt, 2);
			expect(result.heightPt).toBeCloseTo(nativeWidthPt / 2, 2);
			expect(await loaded.save()).toEqual(input);
		},
	);

	// A native Word PDF keeps the 24 x 12 pt authored shape but scales to the GIF canvas.
	it.each([
		[
			'48 x 24',
			'R0lGODdhMAAYAIEAAOEZdwAAAAAAAAAAACwAAAAAMAAYAEAIOQABCBxIsKDBgwgTKlzIsKHDhxAjSpxIsaLFixgzatzIsaPHjyBDihxJsqTJkyhTqlzJsqXLlxgDAgA7',
			12,
		],
		[
			'24 x 12',
			'R0lGODdhGAAMAIEAAOEZdwAAAAAAAAAAACwAAAAAGAAMAAAIHgABCBxIsKDBgwgTKlzIsKHDhxAjSpxIsaLFiwwDAgA7',
			24,
		],
	])(
		'sizes a resized VML GIF picture bullet with a %s pixel canvas',
		async (_size, data, width) => {
			const gif = Uint8Array.from(atob(data), (character) => character.charCodeAt(0));
			const input = await pictureBulletDocx(gif, 'width:24pt;height:12pt', 'gif');
			const loaded = await loadDocx(input);
			const marker = computeListLabels(loaded.model).get(loaded.model.blocks[0]!.id);
			expect(marker?.picture).toBeDefined();
			expect(pictureBulletSizePt(marker!.picture!, 11)).toEqual({
				widthPt: width,
				heightPt: width / 2,
			});
			expect(await loaded.save()).toEqual(input);
		},
	);

	// Word 16 PDF for a 24 x 12 pt authored shape at 11 pt marker font.
	it.each([
		['no physical units', 0, 1, 12],
		['48 dpi', 1, 48, 6],
		['192 dpi', 1, 192, 24],
		['80 pixels per cm', 2, 80, 25.4],
	] as const)(
		'uses JFIF density %s for the VML picture bullet',
		async (_description, unit, vertical, width) => {
			const bytes = jpegSample(unit, vertical);
			const input = await pictureBulletDocx(bytes, 'width:24pt;height:12pt', 'jpeg');
			const loaded = await loadDocx(input);
			const label = computeListLabels(loaded.model).get(loaded.model.blocks[0]!.id);
			expect(label?.picture).toBeDefined();
			const size = pictureBulletSizePt(label!.picture!, 11);
			expect(size.widthPt).toBeCloseTo(width, 2);
			expect(size.heightPt).toBeCloseTo(width / 2, 2);
			expect(await loaded.save()).toEqual(input);
		},
	);

	// Word 16 PDF controls with identical 48 dpi JFIF: EXIF overrides it only when it
	// supplies physical resolution. The vertical density controls marker size.
	it.each([
		[
			'96 dpi',
			'/+EASkV4aWYAAE1NACoAAAAIAAMBGgAFAAAAAQAAADIBGwAFAAAAAQAAADoBKAADAAAAAQACAAAAAAAAAAAAYAAAAAEAAABgAAAAAQ==',
			96,
		],
		[
			'192 dpi',
			'/+EASkV4aWYAAE1NACoAAAAIAAMBGgAFAAAAAQAAADIBGwAFAAAAAQAAADoBKAADAAAAAQACAAAAAAAAAAAAwAAAAAEAAADAAAAAAQ==',
			192,
		],
		[
			'80 pixels per cm',
			'/+EASkV4aWYAAE1NACoAAAAIAAMBGgAFAAAAAQAAADIBGwAFAAAAAQAAADoBKAADAAAAAQADAAAAAAAAAAAAUAAAAAEAAABQAAAAAQ==',
			80 * 2.54,
		],
		[
			'96 horizontal and 192 vertical dpi',
			'/+EASkV4aWYAAE1NACoAAAAIAAMBGgAFAAAAAQAAADIBGwAFAAAAAQAAADoBKAADAAAAAQACAAAAAAAAAAAAYAAAAAEAAADAAAAAAQ==',
			192,
		],
		['orientation only', '/+EAIkV4aWYAAE1NACoAAAAIAAEBEgADAAAAAQABAAAAAAAA', 48],
	] as const)(
		'sizes and preserves a JPEG picture bullet with EXIF %s',
		async (_label, data, dpi) => {
			const jfif = jpegSample(1, 48);
			const exif = Uint8Array.from(atob(data), (character) => character.charCodeAt(0));
			const bytes = new Uint8Array(jfif.length + exif.length);
			bytes.set(jfif.subarray(0, 20));
			bytes.set(exif, 20);
			bytes.set(jfif.subarray(20), 20 + exif.length);
			const input = await pictureBulletDocx(bytes, 'width:24pt;height:12pt', 'jpeg');
			const loaded = await loadDocx(input);
			const saved = await loaded.save();
			expect(saved).toEqual(input);
			for (const doc of [loaded, await loadDocx(saved)]) {
				const label = computeListLabels(doc.model).get(doc.model.blocks[0]!.id);
				expect(label?.picture?.intrinsicHeightPt).toBeCloseTo((24 * 72) / dpi, 4);
				expect(pictureBulletSizePt(label!.picture!, 11)).toEqual({
					widthPt: expect.closeTo(dpi / 8, 3),
					heightPt: expect.closeTo(dpi / 16, 3),
				});
			}
		},
	);

	it('round-trips unchanged and writes lvlPicBulletId for a new list reusing the picture', async () => {
		const bytes = await pictureBulletDocx();
		const loaded = await loadDocx(bytes);
		expect(await loaded.save()).toEqual(bytes);
		const { catalog, numId } = createListDefinition(loaded.model.numberingCatalog, [
			{ level: 0, start: 1, numFmt: 'bullet', lvlText: '', pictureBulletId: '0' },
		]);
		const paragraph: Paragraph = {
			type: 'paragraph',
			id: 'extra',
			runs: [{ text: 'More' }],
			numbering: { numId, level: 0 },
		};
		const output = await JSZip.loadAsync(
			await loaded.save({
				...loaded.model,
				blocks: [...loaded.model.blocks, paragraph],
				numberingCatalog: catalog,
			}),
		);
		const xml = (await output.file('word/numbering.xml')?.async('string')) ?? '';
		expect(xml).toContain('<w:numPicBullet');
		expect(xml.match(/w:lvlPicBulletId/g)).toHaveLength(2);
		expect(await output.file('word/media/image1.png')?.async('uint8array')).toEqual(PNG);
		const reopened = await loadDocx(await output.generateAsync({ type: 'uint8array' }));
		const labels = computeListLabels(reopened.model);
		const reopenedExtra = reopened.model.blocks[1] as Paragraph;
		expect(labels.get(reopenedExtra.id)?.picture?.id).toBe('0');
	});

	it('rejects a new level that references an undefined picture bullet', async () => {
		const loaded = await loadDocx(await pictureBulletDocx());
		const { catalog, numId } = createListDefinition(loaded.model.numberingCatalog, [
			{ level: 0, start: 1, numFmt: 'bullet', lvlText: '*', pictureBulletId: '9' },
		]);
		const paragraph: Paragraph = {
			type: 'paragraph',
			id: 'bad',
			runs: [{ text: 'x' }],
			numbering: { numId, level: 0 },
		};
		await expect(
			loaded.save({ ...loaded.model, blocks: [paragraph], numberingCatalog: catalog }),
		).rejects.toThrow(/picture bullet "9"/);
	});

	it('adds a new picture bullet with its media and relationship, leaving the old one untouched', async () => {
		const bytes = await pictureBulletDocx();
		const loaded = await loadDocx(bytes);
		const newPng = Uint8Array.from([137, 80, 78, 71, 9, 9, 9]);
		const { catalog, numId, pictureBulletId } = createPictureBulletList(
			loaded.model.numberingCatalog,
			{
				partName: 'word/media/new-bullet.png',
				contentType: 'image/png',
				widthPt: 10,
				heightPt: 10,
			},
		);
		expect(pictureBulletId).toBe('1');
		const paragraph: Paragraph = {
			type: 'paragraph',
			id: 'added',
			runs: [{ text: 'Picture list' }],
			numbering: { numId, level: 0 },
		};
		const saved = await loaded.save(
			{ ...loaded.model, blocks: [...loaded.model.blocks, paragraph], numberingCatalog: catalog },
			new Map([['word/media/new-bullet.png', { bytes: newPng, contentType: 'image/png' }]]),
		);
		const output = await JSZip.loadAsync(saved);
		const xml = (await output.file('word/numbering.xml')?.async('string')) ?? '';
		// The original entry is preserved verbatim and the new one follows it, before any abstractNum.
		expect(xml).toContain('style="width:9pt;height:12pt"');
		expect(xml.indexOf('w:numPicBulletId="1"')).toBeGreaterThan(
			xml.indexOf('w:numPicBulletId="0"'),
		);
		expect(xml.indexOf('w:numPicBulletId="1"')).toBeLessThan(xml.indexOf('<w:abstractNum '));
		const rels = (await output.file('word/_rels/numbering.xml.rels')?.async('string')) ?? '';
		expect(rels).toContain('Target="media/image1.png"');
		expect(rels).toContain('Target="media/new-bullet.png"');
		expect(await output.file('word/media/new-bullet.png')?.async('uint8array')).toEqual(newPng);
		expect(await output.file('word/media/image1.png')?.async('uint8array')).toEqual(PNG);
		const reopened = await loadDocx(await output.generateAsync({ type: 'uint8array' }));
		const picture = reopened.model.numberingCatalog?.pictureBullets?.['1'];
		expect(picture).toMatchObject({ partName: 'word/media/new-bullet.png', widthPt: 10 });
		expect(reopened.media?.get('word/media/new-bullet.png')).toEqual(newPng);
		const label = computeListLabels(reopened.model).get((reopened.model.blocks[1] as Paragraph).id);
		expect(label?.picture?.id).toBe('1');
	});

	it('rejects a new picture bullet whose bytes were not supplied', async () => {
		const loaded = await loadDocx(await pictureBulletDocx());
		const { catalog, numId } = createPictureBulletList(loaded.model.numberingCatalog, {
			partName: 'word/media/missing.png',
			contentType: 'image/png',
		});
		const paragraph: Paragraph = {
			type: 'paragraph',
			id: 'm',
			runs: [{ text: 'x' }],
			numbering: { numId, level: 0 },
		};
		await expect(
			loaded.save({ ...loaded.model, blocks: [paragraph], numberingCatalog: catalog }),
		).rejects.toThrow(/Missing bytes for picture bullet/);
	});
});
