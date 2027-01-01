import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { documentBlockLists } from './document-paragraphs';
import { inspectDocument } from './inspect-document';
import type { DocumentModel } from './model';
import { loadDocx } from './parse';
import { removeDocumentInformation } from './remove-document-information';
import { storyPictures } from './story-pictures';
import { inspectVmlFixture, invisiblePng, vmlPictureRun } from './test-support/inspect-vml-fixture';
import { picturePackage, testPng } from './test-support/picture-package';
import {
	picturePart,
	pictureRun,
	relatedPackage,
	storyPart,
	unresolvedRelationships,
} from './test-support/related-package';

const inspect = (model: DocumentModel) => inspectDocument(model, ['invisibleContent'])[0]!.findings;
const pictures = (model: DocumentModel) => documentBlockLists(model).flatMap(storyPictures);
const finding = [{ kind: 'invisibleObjects', count: 1 }];

describe('Invisible Content in VML pictures', () => {
	it.each(['document', 'header', 'footer', 'footnotes', 'endnotes'] as const)(
		'removes only the hidden float and its media from %s',
		async (story) => {
			const bytes = await inspectVmlFixture(story);
			const loaded = await loadDocx(bytes);
			expect(inspect(loaded.model)).toEqual(finding);
			const all = pictures(loaded.model);
			expect(all).toHaveLength(4);
			expect(all.filter((image) => image.hidden)).toMatchObject([
				{ relId: 'rIdHidden', vmlPicture: true, vmlFloat: true },
			]);
			const cleaned = removeDocumentInformation(loaded.model, ['invisibleContent']);
			expect(inspect(cleaned)).toEqual([]);
			const saved = await loaded.save(cleaned);
			const reopened = await loadDocx(saved);
			expect(inspect(reopened.model)).toEqual([]);
			expect(pictures(reopened.model)).toEqual(all.filter((image) => !image.hidden));

			const before = await JSZip.loadAsync(bytes);
			const zip = await JSZip.loadAsync(saved);
			const xml = await zip.file(`word/${story}.xml`)!.async('string');
			expect(xml.match(/visibility:hidden/g)).toHaveLength(1);
			expect(xml).not.toContain('rIdHidden');
			expect(await zip.file(`word/_rels/${story}.xml.rels`)!.async('string')).not.toContain(
				'rIdHidden',
			);
			expect(await zip.file('[Content_Types].xml')!.async('string')).not.toContain('rIdHidden');
			expect(zip.file('word/media/rIdHidden.png')).toBeNull();
			expect(Buffer.from(bytes).includes(invisiblePng)).toBe(true);
			expect(Buffer.from(saved).includes(invisiblePng)).toBe(false);
			for (const image of pictures(reopened.model)) {
				const name = image.partName;
				expect(await zip.file(name)!.async('uint8array')).toEqual(
					await before.file(name)!.async('uint8array'),
				);
			}
			expect(await unresolvedRelationships(saved)).toEqual([]);
		},
	);

	it('keeps the original markup of visible pictures sharing the same relationship', async () => {
		const hidden = vmlPictureRun('rId1', 'POSITION: Absolute; Visibility : HIDDEN ');
		const inline = vmlPictureRun('rId1', 'visibility:hidden');
		const visible = vmlPictureRun('rId1', 'position:absolute;visibility:hidden;visibility:visible');
		const bytes = await picturePackage(
			`<w:p>${hidden}${inline}${visible}${pictureRun('rId1')}</w:p>`,
		);
		const loaded = await loadDocx(bytes);
		expect(inspect(loaded.model)).toEqual(finding);
		const saved = await loaded.save(removeDocumentInformation(loaded.model, ['invisibleContent']));
		const reopened = await loadDocx(saved);
		expect(inspect(reopened.model)).toEqual([]);
		expect(pictures(reopened.model)).toEqual(pictures(loaded.model).slice(1));
		expect(await unresolvedRelationships(saved)).toEqual([]);
		const zip = await JSZip.loadAsync(saved);
		const xml = await zip.file('word/document.xml')!.async('string');
		expect(xml).not.toContain('Visibility : HIDDEN');
		expect(xml).toContain('visibility:hidden;visibility:visible');
		expect(await zip.file('word/media/image1.png')!.async('uint8array')).toEqual(testPng());
	});

	it('drops a released relationship even when a visible header picture shares its target', async () => {
		const hidden = vmlPictureRun('rId1', 'position:absolute;visibility:hidden');
		const header = storyPart(
			'word/header.xml',
			'header',
			'hdr',
			`<w:p>${pictureRun('rId1')}</w:p>`,
			[['rId1', 'image', 'media/image1.png']],
		);
		const bytes = await relatedPackage(
			`<w:p>${hidden}</w:p>`,
			[picturePart(), header],
			'<w:sectPr><w:headerReference w:type="default" r:id="rIdheader"/></w:sectPr>',
			[['rId1', 'image', 'media/image1.png']],
		);
		const loaded = await loadDocx(bytes);
		expect(inspect(loaded.model)).toEqual(finding);
		const saved = await loaded.save(removeDocumentInformation(loaded.model, ['invisibleContent']));
		const zip = await JSZip.loadAsync(saved);
		expect(await zip.file('word/_rels/document.xml.rels')!.async('string')).not.toContain(
			'image1.png',
		);
		expect(await zip.file('word/_rels/header.xml.rels')!.async('string')).toContain('image1.png');
		expect(await zip.file('word/media/image1.png')!.async('uint8array')).toEqual(testPng());
		expect(pictures((await loadDocx(saved)).model)).toEqual(pictures(loaded.model).slice(1));
		expect(await unresolvedRelationships(saved)).toEqual([]);
	});
});
