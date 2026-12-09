import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer: TextMeasurer = { widthOf: (text) => text.length * 6, lineHeightOf: () => 16 };
const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const page =
	'<w:pgSz w:w="11900" w:h="16840"/><w:pgMar w:top="851" w:right="843" w:bottom="1417" w:left="284" w:header="708" w:footer="213" w:gutter="0"/>';

/**
 * M-100 (Erasmus learning agreement, Word 16): settings put endnotes at the end of each section
 * (`w:endnotePr/w:pos` sectEnd) in lower Roman; the second of three sections references them and
 * numbers them in decimal. Word shows « 1 » and lays the endnotes after that section's text, under
 * its header, before the third section's page.
 */
async function lay(position: 'sectEnd' | 'docEnd') {
	const zip = new JSZip();
	const sect = (extra = '') => `<w:sectPr>${extra}${page}</w:sectPr>`;
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>` +
			`<w:p><w:pPr>${sect()}</w:pPr>${text('First section.')}</w:p>` +
			`<w:p>${text('Second section')}<w:r><w:endnoteReference w:id="1"/></w:r></w:p>` +
			`<w:p><w:pPr>${sect('<w:endnotePr><w:numFmt w:val="decimal"/></w:endnotePr>')}</w:pPr></w:p>` +
			`<w:p>${text('Third section.')}</w:p>${sect()}</w:body></w:document>`,
	);
	zip.file(
		'word/endnotes.xml',
		`<w:endnotes xmlns:w="${W}"><w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:endnote>` +
			`<w:endnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:endnote>` +
			`<w:endnote w:id="1"><w:p><w:r><w:endnoteRef/></w:r>${text(' Note text.')}</w:p></w:endnote></w:endnotes>`,
	);
	zip.file(
		'word/settings.xml',
		`<w:settings xmlns:w="${W}"><w:endnotePr><w:pos w:val="${position}"/></w:endnotePr></w:settings>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
			'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes" Target="endnotes.xml"/>' +
			'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>' +
			'</Relationships>',
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	return layoutDocumentModel(model, measurer).pages.map((sheet) =>
		sheet.columns.flatMap((column) =>
			column.blocks.flatMap((block) =>
				block.kind === 'paragraph'
					? [block.lines.map((line) => line.fragments.map((f) => f.text).join('')).join(' ')]
					: [],
			),
		),
	);
}

describe('endnotes at the end of each section (w:pos sectEnd)', () => {
	it('lays out a section’s endnotes after its text, in its number format', async () => {
		const pages = await lay('sectEnd');
		expect(pages).toHaveLength(3);
		expect(pages[1]!.join('|')).toMatch(/^Second section1\|(.*\|)?1 Note text\.$/);
		expect(pages[2]).toEqual(['Third section.']);
	});

	it('keeps them at the end of the document otherwise', async () => {
		const pages = await lay('docEnd');
		expect(pages).toHaveLength(3);
		// The endnote separator paragraph (an empty line holding the rule) comes before the note.
		expect(pages[2]!.join('|')).toMatch(/^Third section\.\|\|1 Note text\.$/);
	});
});
