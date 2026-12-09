import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const ns =
	`xmlns:w="${w}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ` +
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
	'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"';
const measurer = { widthOf: (text: string) => text.length * 5, lineHeightOf: () => 20 };
const pPr = (extra = '') => `<w:pPr><w:spacing w:after="0"/>${extra}</w:pPr>`;
const line = (text: string, extra = '') =>
	`<w:p>${pPr()}<w:r><w:t>${text}</w:t></w:r>${extra}</w:p>`;
const sect = (type = '') =>
	`<w:sectPr>${type}<w:pgSz w:w="4500" w:h="3000"/><w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0"/></w:sectPr>`;
const shape =
	'<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" ' +
	'locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column">' +
	'<wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset>' +
	'</wp:positionV><wp:extent cx="190500" cy="190500"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>' +
	'<wp:docPr id="1" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
	'<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="190500" cy="190500"/></a:xfrm>' +
	'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>' +
	'</wp:anchor></w:drawing></w:r>';

async function sectionEndNotes(mode: number) {
	const zip = new JSZip();
	// Section 1: a referencing line, then the section's last paragraph, which holds only a
	// non-wrapping shape; its endnotes follow (sectEnd), section 2 starts a new page.
	zip.file(
		'word/document.xml',
		`<w:document ${ns}><w:body>${line('Claim', '<w:r><w:endnoteReference w:id="2"/></w:r>')}` +
			`<w:p>${pPr(sect())}${shape}</w:p>${line('Next')}${sect('<w:type w:val="nextPage"/>')}</w:body></w:document>`,
	);
	zip.file(
		'word/endnotes.xml',
		`<w:endnotes xmlns:w="${w}"><w:endnote w:type="separator" w:id="-1"><w:p>${pPr()}<w:r><w:separator/></w:r></w:p></w:endnote>` +
			`<w:endnote w:id="2">${line('Source')}</w:endnote></w:endnotes>`,
	);
	zip.file(
		'word/settings.xml',
		`<w:settings xmlns:w="${w}"><w:endnotePr><w:pos w:val="sectEnd"/></w:endnotePr><w:compat>` +
			`<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/>` +
			'</w:compat></w:settings>',
	);
	return (await loadDocx(await zip.generateAsync({ type: 'uint8array' }))).model;
}

function firstPage(mode: number) {
	return sectionEndNotes(mode).then((model) => {
		const page = layoutDocumentModel(model, measurer).pages[0]!;
		const blocks = page.columns.flatMap((column) => column.blocks);
		const separator = blocks.find(
			(block) =>
				block.kind === 'paragraph' &&
				block.lines.some((l) => l.fragments.some((f) => f.object?.noteSeparator)),
		)!;
		return { separatorY: separator.yPx, floats: page.floats ?? [] };
	});
}

describe('float-only last paragraph of a section before its endnotes', () => {
	it('takes no line before mode 15; its shape stays where the endnotes start (R-note-fin3-11 F)', async () => {
		const { separatorY, floats } = await firstPage(11);
		expect(separatorY).toBe(20);
		expect(floats).toHaveLength(1);
		expect(floats[0]!.yPx).toBe(20);
	});
	it('keeps its line in mode 15 (R-note-fin3-15 F)', async () => {
		const { separatorY, floats } = await firstPage(15);
		expect(separatorY).toBe(40);
		expect(floats).toHaveLength(1);
		expect(floats[0]!.yPx).toBe(20);
	});
});
