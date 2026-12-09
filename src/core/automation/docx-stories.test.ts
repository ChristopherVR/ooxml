// The Word run tools reach every story, not only the body: headers, footers, footnotes, endnotes,
// text boxes and nested tables, by the paragraph ids the model gives them.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { docxParagraphs, inspectDocx, setDocxRunText, suggestDocxRunText } from './docx';
import { loadDocx } from '../docx/parse';
import { wrapDocxContentControl } from './docx-controls';
import { setDocxRunFormat } from './docx-format';
import { insertDocxField, removeDocxField } from './docx-fields';
import {
	deleteDocxParagraph,
	deleteDocxParagraphs,
	insertDocxParagraph,
	splitDocxRun,
} from './docx-paragraphs';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (content: string) => `<w:p>${content}</w:p>`;
const table = (cell: string) =>
	`<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${cell}</w:tc></w:tr></w:tbl>`;
/** An inline text box (`wps:txbx`), named by its drawing id. */
const textBox = (id: number, text: string) =>
	`<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="1905000" cy="762000"/><wp:docPr id="${id}" name="Text Box ${id}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent>${p(run(text))}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const refs =
	'<w:headerReference w:type="default" r:id="rId1"/><w:footerReference w:type="default" r:id="rId2"/>';

/**
 * A body paragraph with a footnote, an endnote and a text box, a table with a nested table, and a
 * header and footer; with `sections: 2`, two sections share the header and footer parts.
 */
async function fixture({
	sections = 1,
	body = '',
}: { sections?: number; body?: string } = {}): Promise<Uint8Array> {
	const zip = new JSZip();
	const note = (kind: string, text: string) =>
		`<w:${kind} w:id="1"><w:p><w:r><w:${kind}Ref/></w:r>${run(text)}</w:p></w:${kind}>`;
	const breaks = `<w:p><w:pPr><w:sectPr>${refs}</w:sectPr></w:pPr></w:p>`.repeat(sections - 1);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>` +
			p(
				`${run('Body City')}<w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:endnoteReference w:id="1"/></w:r>${textBox(5, 'Box City')}`,
			) +
			table(table(p(run('Inner Status'))) + p(run('Outer Status'))) +
			body +
			breaks +
			`<w:sectPr>${refs}</w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
			`<Relationship Id="rId1" Type="${R}/header" Target="header1.xml"/>` +
			`<Relationship Id="rId2" Type="${R}/footer" Target="footer1.xml"/>` +
			`<Relationship Id="rId3" Type="${R}/footnotes" Target="footnotes.xml"/>` +
			`<Relationship Id="rId4" Type="${R}/endnotes" Target="endnotes.xml"/></Relationships>`,
	);
	zip.file('word/header1.xml', `<w:hdr xmlns:w="${W}">${p(run('Header City'))}</w:hdr>`);
	zip.file('word/footer1.xml', `<w:ftr xmlns:w="${W}">${p(run('Footer City'))}</w:ftr>`);
	zip.file(
		'word/footnotes.xml',
		`<w:footnotes xmlns:w="${W}">${note('footnote', ' Note City')}</w:footnotes>`,
	);
	zip.file(
		'word/endnotes.xml',
		`<w:endnotes xmlns:w="${W}">${note('endnote', ' End City')}</w:endnotes>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

const textOf = async (bytes: Uint8Array, id: string) => {
	const paragraph = docxParagraphs((await loadDocx(bytes)).model).find((item) => item.id === id);
	return paragraph?.runs.map((item) => item.text).join('');
};
const partXml = async (bytes: Uint8Array, part: string) =>
	(await (await JSZip.loadAsync(bytes)).file(part)!.async('string')) ?? '';

describe('Word run tools in every story', () => {
	it('lists headers, footers and notes, and edits a run in each story', async () => {
		const input = await fixture();
		const inspected = await inspectDocx(input);
		expect(inspected.headers).toMatchObject([
			{
				section: 0,
				type: 'default',
				part: 'word/header1.xml',
				blocks: [{ id: 'wordheader1xml-p0' }],
			},
		]);
		expect(inspected.footers).toMatchObject([
			{
				section: 0,
				type: 'default',
				part: 'word/footer1.xml',
				blocks: [{ id: 'wordfooter1xml-p0' }],
			},
		]);
		expect(inspected.footnotes).toMatchObject([{ id: '1', blocks: [{ id: 'fn1-p0' }] }]);
		expect(inspected.endnotes).toMatchObject([{ id: '1', blocks: [{ id: 'en1-p0' }] }]);
		const stories = [
			['wordheader1xml-p0', 0, 'Header City'],
			['wordfooter1xml-p0', 0, 'Footer City'],
			['fn1-p0', 1, ' Note City'],
			['en1-p0', 1, ' End City'],
			['txbx5-p0', 0, 'Box City'],
			['t1-r0c0-nested0-r0c0p0', 0, 'Inner Status'],
			['t1-r0c0p0', 0, 'Outer Status'],
		] as const;
		for (const [id, runIndex, text] of stories) {
			expect(await textOf(input, id)).toBe(text);
			const { bytes } = await setDocxRunText(input, id, runIndex, 'Section');
			expect(await textOf(bytes, id)).toBe('Section');
		}
		await expect(setDocxRunText(input, 'fn1-p0', 0, 'x')).rejects.toThrow('ordinary');
	});

	it('suggests run text in a header and a footnote as tracked changes there', async () => {
		const { bytes } = await suggestDocxRunText(await fixture(), [
			{ paragraphId: 'wordheader1xml-p0', runIndex: 0, text: 'Header Status' },
			{ paragraphId: 'fn1-p0', runIndex: 1, text: ' Note Status' },
		]);
		for (const part of ['word/header1.xml', 'word/footnotes.xml']) {
			const xml = await partXml(bytes, part);
			expect(xml).toMatch(/<w:del [^>]*w:author="Assistant"/u);
			expect(xml).toMatch(/<w:ins [^>]*w:author="Assistant"/u);
		}
	});

	it('edits every section copy of a shared header, and refuses an id two text boxes carry', async () => {
		const shared = await fixture({ sections: 2 });
		expect((await inspectDocx(shared)).headers).toHaveLength(2);
		const { bytes } = await setDocxRunText(shared, 'wordheader1xml-p0', 0, 'Header Status');
		expect(await partXml(bytes, 'word/header1.xml')).toContain('Header Status');

		const copied = await fixture({ body: p(textBox(5, 'Other City')) });
		await expect(setDocxRunText(copied, 'txbx5-p0', 0, 'x')).rejects.toThrow(
			'more than one paragraph',
		);
	});

	it('inserts and removes a field in a shared header, a note and a text box', async () => {
		const shared = await fixture({ sections: 2 });
		const fields = [
			['wordheader1xml-p0', 0, 'word/header1.xml'],
			['fn1-p0', 1, 'word/footnotes.xml'],
			['txbx5-p0', 0, 'word/document.xml'],
		] as const;
		for (const [id, runIndex, part] of fields) {
			const { bytes } = await insertDocxField(shared, {
				paragraphId: id,
				runIndex,
				offset: 0,
				instruction: 'MERGEFIELD City',
			});
			expect(await partXml(bytes, part)).toContain(
				'<w:fldSimple w:instr=" MERGEFIELD City "><w:r><w:t>«City»</w:t></w:r></w:fldSimple>',
			);
			expect(await textOf(bytes, id)).toMatch(/^ ?«City»/u);
			const removed = await removeDocxField(bytes, {
				paragraphId: id,
				runIndex,
				keepResult: false,
			});
			expect(await partXml(removed.bytes, part)).not.toContain('fldSimple');
			expect(await textOf(removed.bytes, id)).toMatch(/City$/u);
		}
	});

	it('keeps the paragraph, split, format and wrap tools to the body and its tables', async () => {
		// A shared header has a copy per section, which these one-paragraph edits would not keep alike.
		const bytes = await fixture({ sections: 2 });
		for (const id of ['wordheader1xml-p0', 'fn1-p0']) {
			expect(await textOf(bytes, id)).toMatch(/City/u);
			const refused = [
				insertDocxParagraph(bytes, { paragraphId: id, position: 'after', text: 'More' }),
				deleteDocxParagraph(bytes, id),
				deleteDocxParagraphs(bytes, { paragraphId: id }),
				splitDocxRun(bytes, { paragraphId: id, runIndex: 0, offset: 2 }),
				setDocxRunFormat(bytes, { paragraphId: id, runIndex: 0, set: { bold: true } }),
				wrapDocxContentControl(bytes, { level: 'inline', paragraphId: id, firstRunIndex: 0 }),
			];
			for (const result of refused)
				await expect(result).rejects.toThrow(/does not exist|do not exist/u);
		}
		expect(await textOf(bytes, 'wordheader1xml-p0')).toBe('Header City');
	});
});
