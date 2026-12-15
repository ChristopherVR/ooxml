// @vitest-environment jsdom
import JSZip from 'jszip';
import { afterEach, describe, expect, it } from 'vitest';
import { compareDocuments, loadDocx } from 'ooxml-core/docx';
import { createFakeMeasurer, layoutDocumentModel } from 'ooxml-core/docx/layout';
import { renderPrintLayout } from './print-layout';

const NS =
	'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
	'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
	'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"';

const TEXT_BOX =
	'<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>4000000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>2000000</wp:posOffset></wp:positionV><wp:extent cx="1800000" cy="500000"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="1" name="Text Box 1"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1800000" cy="500000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="DDEEFF"/></a:solidFill></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>Floating label</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';

async function docx(paragraphs: string): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
	);
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:body>${paragraphs}<w:sectPr/></w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

const withBox = (box: boolean) =>
	docx(
		`<w:p>${box ? TEXT_BOX : ''}<w:r><w:t>The body text is the same in both documents.</w:t></w:r></w:p>`,
	);

type Mode = 'all' | 'final' | 'simple' | 'original';

async function render(bytes: Uint8Array, reviewDisplayMode: Mode = 'all'): Promise<HTMLElement> {
	const { model } = await loadDocx(bytes);
	const result = layoutDocumentModel(model, createFakeMeasurer(), { reviewDisplayMode });
	const handle = renderPrintLayout(result);
	document.body.append(handle.element);
	handle.renderAll();
	return handle.element;
}

afterEach(() => {
	document.body.replaceChildren();
});

describe('Print Layout revision marks (#1100)', () => {
	it('marks inserted, deleted and moved text with the Draft view classes', async () => {
		const pages = await render(
			await docx(
				'<w:p><w:r><w:t xml:space="preserve">Kept </w:t></w:r>' +
					'<w:ins w:id="1" w:author="Ann"><w:r><w:t xml:space="preserve">added </w:t></w:r></w:ins>' +
					'<w:del w:id="2" w:author="Ann"><w:r><w:delText xml:space="preserve">removed </w:delText></w:r></w:del>' +
					'<w:moveTo w:id="3" w:author="Ann"><w:r><w:t>moved</w:t></w:r></w:moveTo></w:p>',
			),
		);
		const span = (text: string) =>
			[...pages.querySelectorAll<HTMLElement>('.dve-print-line > span')].find(
				(element) => element.textContent === text,
			)!;
		expect(span('Kept').className).not.toMatch(/dve-revision/);
		expect(span('added').classList.contains('dve-revision-insert')).toBe(true);
		expect(span('added').classList.contains('dve-revision-delete')).toBe(false);
		expect(span('removed').classList.contains('dve-revision-delete')).toBe(true);
		expect(span('moved').classList.contains('dve-revision-insert')).toBe(true);
		expect(span('moved').classList.contains('dve-revision-move')).toBe(true);
		// The author's colour stays the default, and a host can replace it with a custom property.
		expect(span('added').style.color).toContain('var(--dve-revision-color');
		expect(span('added').style.textDecorationLine).toBe('underline');
		expect(span('removed').style.textDecorationLine).toBe('line-through');
	});

	it('puts the revision id on tracked text, as Draft view does (#1130)', async () => {
		const pages = await render(
			await docx(
				'<w:p w14:paraId="0A0B0C0D" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">' +
					'<w:r><w:t xml:space="preserve">Kept </w:t></w:r>' +
					'<w:ins w:id="7" w:author="Ann"><w:r><w:t xml:space="preserve">added </w:t></w:r></w:ins>' +
					`<w:ins w:id="8" w:author="Ann"><w:r><w:t>${'long '.repeat(60)}</w:t></w:r></w:ins>` +
					'<w:del w:id="9" w:author="Ann"><w:r><w:delText>removed</w:delText></w:r></w:del></w:p>',
			),
		);
		const fragments = [...pages.querySelectorAll<HTMLElement>('.dve-print-line > span')];
		const byText = (text: string) => fragments.find((element) => element.textContent === text)!;
		expect(byText('Kept').dataset.revisionId).toBeUndefined();
		expect(byText('added').dataset.revisionId).toBe('7');
		expect(byText('removed').dataset.revisionId).toBe('9');
		// A run split over several lines carries the same id on each of its fragments.
		const long = fragments.filter((element) => element.textContent?.includes('long'));
		expect(new Set(long.map((element) => element.closest('.dve-print-line'))).size).toBeGreaterThan(
			1,
		);
		expect(long.every((element) => element.dataset.revisionId === '8')).toBe(true);
		// Fragments name their paragraph and their offsets in its content, so a range can be rebuilt.
		const added = byText('added');
		expect(added.closest<HTMLElement>('.dve-print-line')!.dataset.blockId).toBeTruthy();
		expect([added.dataset.sourceStart, added.dataset.sourceEnd]).toEqual(['5', '10']);
	});

	it('leaves text unmarked outside All Markup', async () => {
		const pages = await render(
			await docx('<w:p><w:ins w:id="1" w:author="Ann"><w:r><w:t>added</w:t></w:r></w:ins></w:p>'),
			'final',
		);
		expect(pages.querySelector('.dve-revision-insert')).toBeNull();
	});
});

describe('Print Layout revised floating drawings (#1107)', () => {
	it('marks a deleted text box as deleted, with a change bar on its anchor line', async () => {
		const { bytes } = await compareDocuments(await withBox(true), await withBox(false), {
			author: 'Author',
		});
		const pages = await render(bytes);
		const floats = pages.querySelectorAll<HTMLElement>('.dve-print-float');
		expect(floats).toHaveLength(1);
		const float = floats[0]!;
		expect(float.classList.contains('dve-revision-delete')).toBe(true);
		expect(float.classList.contains('dve-print-revised-drawing')).toBe(true);
		expect(float.style.getPropertyValue('--dve-print-revision-author-color')).toMatch(/^#/);
		expect(pages.querySelector('.dve-print-line')!.classList).toContain('dve-print-line-revised');
	});

	it('marks an inserted text box as inserted', async () => {
		const { bytes } = await compareDocuments(await withBox(false), await withBox(true), {
			author: 'Author',
		});
		const float = (await render(bytes)).querySelector<HTMLElement>('.dve-print-float')!;
		expect(float.classList.contains('dve-revision-insert')).toBe(true);
		expect(float.classList.contains('dve-revision-delete')).toBe(false);
	});

	it('hides a deleted drawing in No Markup and draws it unmarked in Original', async () => {
		const { bytes } = await compareDocuments(await withBox(true), await withBox(false), {
			author: 'Author',
		});
		const final = await render(bytes, 'final');
		expect(final.querySelector('.dve-print-float')).toBeNull();
		expect(final.querySelector('.dve-print-line-revised')).toBeNull();
		const original = await render(bytes, 'original');
		const float = original.querySelector<HTMLElement>('.dve-print-float')!;
		expect(float).not.toBeNull();
		expect(float.className).not.toMatch(/dve-revision/);
		expect(original.querySelector('.dve-print-line-revised')).toBeNull();
	});

	it('leaves an unchanged drawing and its line unmarked', async () => {
		const pages = await render(await withBox(true));
		expect(pages.querySelector('.dve-print-float')!.className).not.toMatch(/dve-revision/);
		expect(pages.querySelector('.dve-print-line-revised')).toBeNull();
	});
});
