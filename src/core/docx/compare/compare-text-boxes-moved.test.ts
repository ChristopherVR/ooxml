import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { createDocument, type DocumentModel } from '../model';
import { saveDocx } from '../save';
import { loadDocx } from '../parse';
import { acceptAllRevisions, listRevisions, rejectAllRevisions } from '../revision-commands';
import { COMPARE_OPTIONS, texts } from '../test-support/compare-docs';
import { compareDocuments } from './compare';
import { MOVED_BOX_WARNING } from './text-boxes';

const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';

/** A paragraph anchoring a text box `posOffset` EMU below it, as Word writes one. */
async function fixture(
	text: string,
	posOffset: number,
	wrap = '<wp:wrapSquare wrapText="bothSides"/>',
) {
	const model = createDocument();
	model.blocks = [{ type: 'paragraph', id: 'outer', runs: [{ text: 'Label' }] }];
	const zip = await JSZip.loadAsync(await saveDocx(model));
	const doc = await zip.file('word/document.xml')!.async('string');
	const drawing =
		`<w:r><w:drawing><wp:anchor xmlns:wp="${WP}" distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">` +
		'<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>228600</wp:posOffset></wp:positionH>' +
		`<wp:positionV relativeFrom="paragraph"><wp:posOffset>${posOffset}</wp:posOffset></wp:positionV>` +
		`<wp:extent cx="1905000" cy="952500"/><wp:effectExtent l="0" t="0" r="0" b="0"/>${wrap}<wp:docPr id="1" name="Text Box 1"/>` +
		'<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="' +
		WPS +
		`"><wps:wsp xmlns:wps="${WPS}"><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>` +
		`<wps:txbx><w:txbxContent><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
	const at = doc.indexOf('</w:p>');
	zip.file('word/document.xml', doc.slice(0, at) + drawing + doc.slice(at));
	return zip.generateAsync({ type: 'uint8array' });
}

function box(model: DocumentModel) {
	const block = model.blocks[0];
	const image =
		block?.type === 'paragraph' ? block.runs.find((run) => run.image)?.image : undefined;
	return {
		text: texts(image?.textBoxContent?.blocks ?? []),
		offsetYPx: image?.placement?.offsetYPx,
	};
}

it('compares the text of a box whose position changed in place (#1089)', async () => {
	const original = await fixture('Signature of the parties', 6731000);
	const revised = await fixture('Signature and initials of the parties', 6540500);
	const before = await loadDocx(original);
	expect(box(before.model).offsetYPx).toBeGreaterThan(0);

	const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
	expect(result.notCompared).not.toContain('textBoxes');
	expect(result.warnings).toContain(MOVED_BOX_WARNING);
	const zip = await JSZip.loadAsync(result.bytes);
	const xml = await zip.file('word/document.xml')!.async('string');
	expect(xml.match(/<w:drawing[ >]/g)).toHaveLength(1);
	const story = xml.slice(xml.indexOf('<w:txbxContent'), xml.indexOf('</w:txbxContent>'));
	expect(story).toContain('<w:ins ');
	expect(story).not.toContain('<w:del ');
	expect(listRevisions(result.model)).toHaveLength(1);
	expect(box(result.model).offsetYPx).toBe(box((await loadDocx(revised)).model).offsetYPx);

	for (const [resolve, text] of [
		[acceptAllRevisions, 'Signature and initials of the parties'],
		[rejectAllRevisions, 'Signature of the parties'],
	] as const) {
		const loaded = await loadDocx(result.bytes);
		const reloaded = await loadDocx(await loaded.save(resolve(loaded.model)));
		expect(box(reloaded.model).text).toEqual([text]);
		expect(listRevisions(reloaded.model)).toEqual([]);
	}
});

it('gives no position warning for a box that stayed put', async () => {
	const result = await compareDocuments(
		await fixture('An old label', 6731000),
		await fixture('A new label', 6731000),
		COMPARE_OPTIONS,
	);
	expect(result.warnings).not.toContain(MOVED_BOX_WARNING);
	expect(listRevisions(result.model)).toHaveLength(2);
});

it('still shows a box whose wrapping changed deleted and inserted whole', async () => {
	const result = await compareDocuments(
		await fixture('An old label', 6731000),
		await fixture('A new label', 6731000, '<wp:wrapTopAndBottom/>'),
		COMPARE_OPTIONS,
	);
	const xml = await (
		await JSZip.loadAsync(result.bytes)
	)
		.file('word/document.xml')!
		.async('string');
	expect(xml.match(/<w:drawing[ >]/g)).toHaveLength(2);
	expect(result.notCompared).not.toContain('textBoxes');
	expect(result.warnings).not.toContain(MOVED_BOX_WARNING);
});
