// A floating picture of a footnote or endnote: Word lays it out in line with the note's text.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { DocumentModel, Paragraph } from './model';
import { loadDocx } from './parse';
import { setPictureCrop } from './picture-crop-edit';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="${R}"`;
const PNG =
	'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const rels = (content: string) =>
	`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${content}</Relationships>`;
const rel = (id: string, type: string, target: string) =>
	`<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"/>`;
const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const floating = `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="5" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>914400</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="1828800" cy="914400"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="2" name="Picture 2"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="2" name=""/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;

async function noteFile(): Promise<Uint8Array> {
	const zip = new JSZip();
	const note = (kind: 'footnote' | 'endnote') =>
		`<w:${kind}s ${NS}><w:${kind} w:id="1"><w:p><w:r><w:${kind}Ref/></w:r>${text(' Note ')}${floating}${text(' after')}</w:p></w:${kind}></w:${kind}s>`;
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:body><w:p>${text('Body')}<w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:endnoteReference w:id="1"/></w:r></w:p><w:sectPr/></w:body></w:document>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		rels(rel('rIdN', 'footnotes', 'footnotes.xml') + rel('rIdE', 'endnotes', 'endnotes.xml')),
	);
	for (const kind of ['footnote', 'endnote'] as const) {
		zip.file(`word/${kind}s.xml`, note(kind));
		zip.file(`word/_rels/${kind}s.xml.rels`, rels(rel('rId1', 'image', 'media/image1.png')));
	}
	zip.file('word/media/image1.png', PNG, { base64: true });
	return zip.generateAsync({ type: 'uint8array' });
}

const part = async (bytes: Uint8Array, name: string) =>
	(await JSZip.loadAsync(bytes)).file(name)!.async('string');
const runsOf = (model: DocumentModel, kind: 'footnotes' | 'endnotes') =>
	(model[kind]![0]!.blocks[0] as Paragraph).runs;

describe('a floating picture in a note', () => {
	it.each(['footnotes', 'endnotes'] as const)(
		'is in line with the text of the %s',
		async (kind) => {
			const { model } = await loadDocx(await noteFile());
			const image = runsOf(model, kind).find((run) => run.image)!.image!;
			expect(image.anchored).toBeFalsy();
			expect(image.placement).toBeUndefined();
			expect(image).toMatchObject({ widthPx: 192, heightPx: 96 });
		},
	);

	it('keeps its anchor in the file when only the text of the note is edited', async () => {
		const bytes = await noteFile();
		const { model, save } = await loadDocx(bytes);
		runsOf(model, 'footnotes').find((run) => run.text === ' after')!.text = ' changed';
		const saved = await part(await save(model), 'word/footnotes.xml');
		expect(saved).toBe((await part(bytes, 'word/footnotes.xml')).replace(' after', ' changed'));
	});

	it('is cropped without losing its anchor', async () => {
		const { model, save } = await loadDocx(await noteFile());
		const run = runsOf(model, 'footnotes').find(({ image }) => image)!;
		run.image = setPictureCrop(run.image!, {
			cropLeft: 0.25,
			cropTop: 0,
			cropRight: 0,
			cropBottom: 0,
		});
		const saved = await part(await save(model), 'word/footnotes.xml');
		expect(saved).toContain('<a:srcRect l="25000"/>');
		expect(saved).toContain('<wp:posOffset>914400</wp:posOffset>');
		expect(saved).toContain('<wp:wrapSquare wrapText="bothSides"/>');
	});
});
