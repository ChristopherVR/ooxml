import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createFakeMeasurer } from './measure';
import { layoutDocumentModel } from './layout';
import { createLayoutSession } from './layout-session';
import type { LayoutPageBox } from './result';
import { savedStoryPageCount } from './story-margins';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const measurer = createFakeMeasurer();

const field = (instr: string, result: string) =>
	`<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r>` +
	`<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>${result}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;

/** A narrow page of one-line paragraphs whose footer is "XXXX " followed by `fields`. */
async function load(fields: string) {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		`<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
	);
	const body = '<w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>'.repeat(
		120,
	);
	zip.file(
		'word/document.xml',
		`<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}` +
			'<w:sectPr><w:footerReference w:type="default" r:id="rId1"/><w:pgSz w:w="1425" w:h="3000"/>' +
			'<w:pgMar w:top="300" w:right="300" w:bottom="300" w:left="300" w:header="150" w:footer="150" w:gutter="0"/></w:sectPr></w:body></w:document>',
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/footer" Target="footer1.xml"/></Relationships>`,
	);
	zip.file(
		'word/footer1.xml',
		`<?xml version="1.0" encoding="UTF-8"?><w:ftr xmlns:w="${W}"><w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:t xml:space="preserve">XXXX </w:t></w:r>${fields}</w:p></w:ftr>`,
	);
	return (await loadDocx(await zip.generateAsync({ type: 'uint8array' }))).model;
}

const paragraphsOn = (pages: LayoutPageBox[]) => pages.map((p) => p.columns[0]?.blocks.length ?? 0);

it('remeasures a footer when its clock picture or result changes in one layout session', async () => {
	const model = await load(field('TIME', '1'));
	const session = createLayoutSession(measurer, { incremental: true });
	const pages = (time: string, hours = 8) =>
		session.layoutDocumentModel(model, {
			now: new Date(2026, 11, 20, hours, 5),
			clockDefaults: { time },
		}).pages;
	const short = pages('H');
	const wide = pages('HH:mm');
	expect(wide[0]!.marginBottomPx).toBeGreaterThan(short[0]!.marginBottomPx);
	expect(paragraphsOn(wide)[0]).toBeLessThan(paragraphsOn(short)[0]!);
	expect(pages('H', 14)[0]!.marginBottomPx).toBeGreaterThan(short[0]!.marginBottomPx);
	expect(paragraphsOn(pages('H'))).toEqual(paragraphsOn(short));
});

it('reserves the footer height that each page number gives, as Word does', async () => {
	// The saved result "1" fits beside the text; from page 10 on, the number wraps.
	const { pages } = layoutDocumentModel(await load(field('PAGE', '1')), measurer);
	expect(pages.length).toBeGreaterThan(10);
	expect(pages[9]!.marginBottomPx).toBeGreaterThan(pages[8]!.marginBottomPx);
	const counts = paragraphsOn(pages);
	expect(counts[9]).toBeLessThan(counts[8]!);
	expect(counts.slice(0, 9).every((count) => count === counts[0])).toBe(true);
});

it('measures NUMPAGES with the page count pagination gives', async () => {
	// The saved count, 1, would fit; the real count has two digits and wraps on every page.
	const model = await load(field('NUMPAGES', '1'));
	expect(savedStoryPageCount(model)).toBe(1);
	const { pages } = layoutDocumentModel(model, measurer);
	const paged = layoutDocumentModel(await load(field('PAGE', '1')), measurer).pages;
	expect(pages.length).toBeGreaterThan(9);
	expect(pages[0]!.marginBottomPx).toBe(paged[9]!.marginBottomPx);
});

it.each(['PAGEREF Target', 'PAGEREF Target \\p'])(
	'reserves room when a refreshed footer %s wraps',
	async (instr) => {
		const model = await load(field(instr, '1'));
		const last = model.blocks.at(-1);
		if (last?.type !== 'paragraph') throw new Error('Expected a final paragraph');
		last.bookmarks = ['Target'];
		const saved = layoutDocumentModel(model, measurer).pages;
		expect(saved.length).toBeGreaterThan(9);
		const refreshed = layoutDocumentModel(model, measurer, { refreshPageReferences: true }).pages;
		expect(refreshed[0]!.marginBottomPx).toBeGreaterThan(saved[0]!.marginBottomPx);
		expect(paragraphsOn(refreshed)[0]).toBeLessThan(paragraphsOn(saved)[0]!);
	},
);
