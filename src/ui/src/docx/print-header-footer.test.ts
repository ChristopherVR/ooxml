// @vitest-environment jsdom
import { signedTwips, twips } from 'ooxml-core/docx';
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { readFile } from 'node:fs/promises';
import { join } from 'node:path';
import {
	createDocument,
	loadDocx,
	type DocumentModel,
	type Paragraph,
	type SectionProperties,
} from 'ooxml-core/docx';
import type { LayoutPageBox } from 'ooxml-core/docx/layout';
import { decoratePages, headerFooterForPage, pageNumbers } from './print-header-footer';
import { at, must, paragraphAt } from './test-support';

const page = (index: number, sectionIndex: number, pageInSection: number): LayoutPageBox => ({
	index,
	sectionIndex,
	pageInSection,
	widthPx: 816,
	heightPx: 1056,
	marginTopPx: 96,
	marginRightPx: 96,
	marginBottomPx: 96,
	marginLeftPx: 96,
	columns: [],
});
const content = (text: string, field?: string) => ({
	blocks: [
		{
			type: 'paragraph' as const,
			id: `h-${text}`,
			runs: [{ text: 'Page ' }, { text, ...(field ? { field: { instr: field } } : {}) }],
		},
	],
});
function section(overrides: Partial<SectionProperties>): SectionProperties {
	return {
		endsAtBlockId: 'p1',
		type: 'nextPage',
		pageWidthTwips: twips(12240),
		pageHeightTwips: twips(15840),
		orientation: 'portrait',
		marginTopTwips: signedTwips(1440),
		marginRightTwips: twips(1440),
		marginBottomTwips: signedTwips(1440),
		marginLeftTwips: twips(1440),
		columns: { count: 1, equalWidth: true },
		...overrides,
	};
}

describe('Print Layout headers, footers and page fields', () => {
	it('hides tracked text and moves in headers and footers without changing the source stories', () => {
		const story: Paragraph = {
			type: 'paragraph',
			id: 'story',
			runs: [
				{ text: 'Keep' },
				{ text: 'Add', revision: { id: 'i', kind: 'insert', author: 'Ada' } },
				{ text: 'Delete', revision: { id: 'd', kind: 'delete', author: 'Ada' } },
				{
					text: 'From',
					revision: { id: 'f', kind: 'moveFrom', author: 'Ada', move: { name: 'move' } },
				},
				{
					text: 'To',
					revision: { id: 't', kind: 'moveTo', author: 'Ada', move: { name: 'move' } },
				},
			],
		};
		const model = {
			...createDocument(),
			sections: [
				section({
					headers: { default: { blocks: [story] } },
					footers: { default: { blocks: [story] } },
				}),
			],
		};
		const before = structuredClone(model);
		for (const [mode, expected] of [
			['all', 'KeepAddDeleteFromTo'],
			['original', 'KeepDeleteFrom'],
			['final', 'KeepAddTo'],
			['simple', 'KeepAddTo'],
		] as const) {
			const sheet = document.createElement('div');
			decoratePages(model, [page(0, 0, 0)], [sheet], new Date(), undefined, mode);
			expect(sheet.querySelector('.dve-print-header')!.textContent).toBe(expected);
			expect(sheet.querySelector('.dve-print-footer')!.textContent).toBe(expected);
		}
		expect(model).toEqual(before);
	});

	it('numbers pages across sections, honoring restarts and number formats', () => {
		const model: DocumentModel = {
			...createDocument(),
			sections: [
				section({ pageNumbering: { format: 'lowerRoman' } }),
				section({ pageNumbering: { start: 1 } }),
			],
		};
		const pages = [page(0, 0, 0), page(1, 0, 1), page(2, 1, 0), page(3, 1, 1)];
		expect(pageNumbers(model, pages)).toEqual(['i', 'ii', '1', '2']);
	});

	it('chooses first, even and default headers like Word, inheriting from earlier sections', () => {
		const model: DocumentModel = {
			...createDocument(),
			evenAndOddHeaders: true,
			sections: [
				section({
					titlePage: true,
					headers: { first: content('first'), even: content('even'), default: content('odd') },
				}),
				section({}),
			],
		};
		const text = (p: LayoutPageBox, n: number) =>
			at(paragraphAt(must(headerFooterForPage(model, p, n, 'headers')).blocks, 0).runs, 1).text;
		expect(text(page(0, 0, 0), 1)).toBe('first');
		expect(text(page(1, 0, 1), 2)).toBe('even');
		expect(text(page(2, 0, 2), 3)).toBe('odd');
		expect(text(page(3, 1, 0), 4)).toBe('even');
	});

	it('fills PAGE and NUMPAGES per page when decorating sheets', () => {
		const model: DocumentModel = {
			...createDocument(),
			sections: [section({ footers: { default: content('1', 'PAGE') } })],
		};
		const footerBlocks = must(at(must(model.sections), 0).footers?.default).blocks;
		footerBlocks[0] = {
			type: 'paragraph',
			id: 'f1',
			runs: [
				{ text: '1', field: { instr: 'PAGE' } },
				{ text: ' of ' },
				{ text: '1', field: { instr: 'NUMPAGES \\* MERGEFORMAT' } },
			],
		};
		const pages = [page(0, 0, 0), page(1, 0, 1), page(2, 0, 2)];
		const sheets = pages.map(() => document.createElement('div'));
		decoratePages(model, pages, sheets);
		expect(sheets.map((sheet) => sheet.querySelector('.dve-print-footer')?.textContent)).toEqual([
			'1 of 3',
			'2 of 3',
			'3 of 3',
		]);
		expect(at(sheets, 0).querySelector<HTMLElement>('.dve-print-footer')!.style.bottom).toBe(
			'48px',
		);
	});

	it('tags complex field results with their field code when parsing', async () => {
		const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${w}"><w:body><w:p><w:r><w:t xml:space="preserve">Page </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>7</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t xml:space="preserve"> end</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
		);
		const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const runs = (loaded.model.blocks[0] as Paragraph).runs.filter((run) => run.text);
		expect(runs).toEqual([
			{ text: 'Page ' },
			// The result also carries the field's model id, as every run of a complex field does.
			{ text: '7', field: { instr: 'PAGE' }, fieldInstanceId: 'p0:field-0' },
			{ text: ' end' },
		]);
	});

	it('draws header and footer tables with their table style borders (#321)', async () => {
		const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
		const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
		const rels = 'http://schemas.openxmlformats.org/package/2006/relationships';
		const line = 'w:val="single" w:sz="4" w:space="0" w:color="auto"';
		const table = (text: string) =>
			`<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p/>`;
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${w}" xmlns:r="${r}"><w:body><w:p><w:r><w:t>Body</w:t></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rIdH"/><w:footerReference w:type="default" r:id="rIdF"/></w:sectPr></w:body></w:document>`,
		);
		zip.file(
			'word/_rels/document.xml.rels',
			`<Relationships xmlns="${rels}"><Relationship Id="rIdH" Type="${r}/header" Target="header1.xml"/><Relationship Id="rIdF" Type="${r}/footer" Target="footer1.xml"/><Relationship Id="rIdS" Type="${r}/styles" Target="styles.xml"/></Relationships>`,
		);
		zip.file('word/header1.xml', `<w:hdr xmlns:w="${w}">${table('Ref')}</w:hdr>`);
		zip.file('word/footer1.xml', `<w:ftr xmlns:w="${w}">${table('Legal')}</w:ftr>`);
		zip.file(
			'word/styles.xml',
			`<w:styles xmlns:w="${w}"><w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:tblPr><w:tblBorders><w:top ${line}/><w:left ${line}/><w:bottom ${line}/><w:right ${line}/><w:insideH ${line}/><w:insideV ${line}/></w:tblBorders></w:tblPr></w:style></w:styles>`,
		);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const sheet = document.createElement('div');
		decoratePages(model, [page(0, 0, 0)], [sheet]);
		for (const kind of ['header', 'footer']) {
			const table = must(sheet.querySelector<HTMLElement>(`.dve-print-${kind} [role="table"]`));
			const cells = [...table.querySelectorAll<HTMLElement>('[role="cell"]')];
			expect(cells).toHaveLength(2);
			// Left edges and the last cell's right edge, drawn about their gridlines.
			const rules = [...table.querySelectorAll<HTMLElement>('.dve-print-cell-rule')];
			expect(rules).toHaveLength(3);
			for (const rule of rules) expect(rule.style.borderLeft).toMatch(/^0\.666667px solid/);
			for (const cell of cells) {
				expect(cell.style.borderTop).toMatch(/^0\.666667px solid/);
				expect(cell.style.borderBottom).toMatch(/^0\.666667px solid/);
			}
		}
	});

	it('draws the letterhead tables of the t10 report fixture with borders (#321)', async () => {
		const url = join(
			import.meta.dirname,
			'../../../core/docx/layout/fixtures/table-reports/t10-tableau-entete-pied.docx',
		);
		const { model } = await loadDocx(new Uint8Array(await readFile(url)));
		const sheet = document.createElement('div');
		decoratePages(model, [page(0, 0, 0)], [sheet]);
		for (const [kind, count] of [
			['header', 4],
			['footer', 6],
		] as const) {
			const cells = [...sheet.querySelectorAll<HTMLElement>(`.dve-print-${kind} [role="cell"]`)];
			expect(cells).toHaveLength(count);
			expect(at(cells, 0).style.borderTop).toMatch(/^0\.666667px solid/);
			const rules = [
				...sheet.querySelectorAll<HTMLElement>(`.dve-print-${kind} .dve-print-cell-rule`),
			];
			expect(rules.length).toBeGreaterThan(count / 2);
			for (const rule of rules) expect(rule.style.borderLeft).toMatch(/^0\.666667px solid/);
			expect(at(cells, count - 1).style.borderBottom).toMatch(/^0\.666667px solid/);
		}
	});

	it('updates DATE fields in headers and footers to the layout time', () => {
		const model: DocumentModel = {
			...createDocument(),
			sections: [
				section({
					headers: {
						default: {
							blocks: [
								{
									type: 'paragraph',
									id: 'h1',
									runs: [{ text: '1/1/2020', field: { instr: 'DATE \\@ "yyyy-MM-dd"' } }],
								},
							],
						},
					},
				}),
			],
		};
		const sheets = [document.createElement('div')];
		decoratePages(model, [page(0, 0, 0)], sheets, new Date(2026, 8, 7));
		expect(at(sheets, 0).querySelector('.dve-print-header')?.textContent).toBe('2026-09-07');
	});

	it('shows in each page header the STYLEREF text of that page, keeping the saved result', () => {
		const heading = (id: string, text: string): Paragraph => ({
			type: 'paragraph',
			id,
			style: 'Heading1',
			runs: [{ text }],
		});
		const field: Paragraph = {
			type: 'paragraph',
			id: 'h1',
			runs: [
				{ text: '', fieldChar: 'begin' },
				{ text: '', fieldCode: ' STYLEREF "Heading 1" ' },
				{ text: '', fieldChar: 'separate' },
				{ text: 'Saved', field: { instr: 'STYLEREF "Heading 1"' } },
				{ text: '', fieldChar: 'end' },
			],
		};
		const model: DocumentModel = {
			...createDocument(),
			blocks: [heading('p1', 'Alpha'), heading('p2', 'Beta')],
			paragraphStyles: {
				docDefaults: {},
				styles: { Heading1: { id: 'Heading1', name: 'heading 1', formatting: {} } },
				warnings: [],
			},
			sections: [section({ headers: { default: { blocks: [field] } } })],
		};
		const pages = [
			['p1', 'Alpha'],
			['p2', 'Beta'],
		].map(([blockId, text], index) => ({
			...page(index, 0, index),
			columns: [
				{
					xPx: 96,
					widthPx: 624,
					blocks: [
						{
							kind: 'paragraph' as const,
							blockId: blockId!,
							yPx: 0,
							heightPx: 20,
							lines: [
								{ yPx: 0, heightPx: 20, fragments: [], sourceStart: 0, sourceEnd: text!.length },
							],
						},
					],
				},
			],
		}));
		const sheets = pages.map(() => document.createElement('div'));
		decoratePages(model, pages, sheets);
		expect(sheets.map((sheet) => sheet.querySelector('.dve-print-header')?.textContent)).toEqual([
			'Alpha',
			'Beta',
		]);
		expect(field.runs[3]!.text).toBe('Saved');
	});
});

describe('Print Layout header and footer pictures', () => {
	const logo = {
		relId: 'rId1',
		partName: 'word/media/logo.png',
		contentType: 'image/png',
		widthPx: 80,
		heightPx: 40,
	};

	it('draws inline logos in the header and floating ones at their page position', () => {
		const model: DocumentModel = {
			...createDocument(),
			sections: [
				section({
					headers: {
						default: {
							blocks: [
								{
									type: 'paragraph',
									id: 'h1',
									runs: [
										{ text: '', image: logo },
										{ text: ' Company' },
										{
											text: '',
											image: {
												...logo,
												anchored: true,
												placement: {
													wrap: 'none',
													relativeFrom: 'page',
													align: 'right',
													relativeFromV: 'page',
													offsetYPx: 10,
												},
											},
										},
									],
								},
							],
						},
					},
				}),
			],
		};
		const sheets = [document.createElement('div')];
		decoratePages(model, [page(0, 0, 0)], sheets, new Date(), (partName) => `blob:${partName}`);
		const header = at(sheets, 0).querySelector('.dve-print-header')!;
		expect(header.textContent).toBe(' Company');
		const inline = header.querySelector('img')!;
		expect([inline.getAttribute('src'), inline.style.width]).toEqual([
			'blob:word/media/logo.png',
			'80px',
		]);
		const float = at(sheets, 0).querySelector<HTMLElement>(':scope > .dve-print-float')!;
		expect([float.style.left, float.style.top]).toEqual(['736px', '10px']);
	});
});
