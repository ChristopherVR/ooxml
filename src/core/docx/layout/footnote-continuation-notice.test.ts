import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import { footnoteTrailingPx } from './result';

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = { widthOf: (text: string) => text.length * 5, lineHeightOf: () => 20 };
const paragraph = (text: string) =>
	`<w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;

async function fixture(mode: number, notice: boolean) {
	const zip = new JSZip();
	const body = Array.from({ length: 6 }, (_, index) =>
		index === 0
			? `<w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:t>Claim</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r></w:p>`
			: paragraph('Line ' + index),
	).join('');
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${w}"><w:body>${body}<w:sectPr><w:pgSz w:w="4500" w:h="1800"/><w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0"/></w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/settings.xml',
		`<w:settings xmlns:w="${w}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/></w:compat></w:settings>`,
	);
	zip.file(
		'word/footnotes.xml',
		`<w:footnotes xmlns:w="${w}"><w:footnote w:type="separator" w:id="-1">${paragraph('Rule')}</w:footnote><w:footnote w:type="continuationSeparator" w:id="0">${paragraph('Rule')}</w:footnote>${notice ? `<w:footnote w:type="continuationNotice" w:id="1">${paragraph('')}</w:footnote>` : ''}<w:footnote w:id="2">${paragraph('Source')}</w:footnote></w:footnotes>`,
	);
	return (await loadDocx(await zip.generateAsync({ type: 'uint8array' }))).model;
}

const bodyLines = (page: ReturnType<typeof layoutDocumentModel>['pages'][number]) =>
	page.columns.reduce((sum, column) => sum + column.blocks.length, 0);

describe('footnote continuation notice', () => {
	it('keeps the notice height under the notes before mode 15 (R-note-pied2 a)', async () => {
		const model = await fixture(11, true);
		expect(model.footnotes).toHaveLength(1);
		const page = layoutDocumentModel(model, measurer).pages[0]!;
		expect(footnoteTrailingPx(page)).toBe(20);
		expect(bodyLines(page)).toBe(3);
	});
	it('keeps nothing without a notice (R-note-pied2 b) or in mode 15 (R-note-pied2 e)', async () => {
		for (const [mode, notice] of [
			[11, false],
			[15, true],
		] as const) {
			const page = layoutDocumentModel(await fixture(mode, notice), measurer).pages[0]!;
			expect(footnoteTrailingPx(page)).toBe(0);
			expect(bodyLines(page)).toBe(4);
		}
	});
	it('keeps the notice under each body column area in mode 14', async () => {
		const page = layoutDocumentModel(await fixture(14, true), measurer).pages[0]!;
		expect(footnoteTrailingPx(page)).toBe(20);
		expect(bodyLines(page)).toBe(3);
	});
});
