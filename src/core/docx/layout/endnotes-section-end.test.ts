import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from '../index';
import { endnotesAtSectionEnds, noteLabels } from './adapt-notes';
import type { LayoutBlock } from './input';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer: TextMeasurer = { widthOf: (text) => text.length * 6, lineHeightOf: () => 16 };
const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const DECIMAL = '<w:endnotePr><w:numFmt w:val="decimal"/></w:endnotePr>';
const page =
	'<w:pgSz w:w="11900" w:h="16840"/><w:pgMar w:top="851" w:right="843" w:bottom="1417" w:left="284" w:header="708" w:footer="213" w:gutter="0"/>';

/**
 * M-100 (Erasmus learning agreement, Word 16): settings put endnotes at the end of each section
 * (`w:endnotePr/w:pos` sectEnd) in lower Roman; the second of three sections references them and
 * numbers them in decimal. Word shows « 1 » and lays the endnotes after that section's text, under
 * its header, before the third section's page.
 */
async function load(position: 'sectEnd' | 'docEnd', secondSection = DECIMAL) {
	const zip = new JSZip();
	const sect = (extra = '') => `<w:sectPr>${extra}${page}</w:sectPr>`;
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>` +
			`<w:p><w:pPr>${sect()}</w:pPr>${text('First section.')}</w:p>` +
			`<w:p>${text('Second section')}<w:r><w:endnoteReference w:id="1"/></w:r></w:p>` +
			`<w:p><w:pPr>${sect(secondSection)}</w:pPr></w:p>` +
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
	return (await loadDocx(await zip.generateAsync({ type: 'uint8array' }))).model;
}

async function lay(position: 'sectEnd' | 'docEnd', secondSection = DECIMAL) {
	const model = await load(position, secondSection);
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

	it('passes the endnotes of a w:noEndnote section on to the next section', async () => {
		const pages = await lay('sectEnd', `<w:noEndnote/>${DECIMAL}`);
		expect(pages).toHaveLength(3);
		expect(pages[1]).toEqual(['Second section1']);
		expect(pages[2]!.join('|')).toMatch(/^Third section\.\|(.*\|)?1 Note text\.$/);
	});

	it('numbers an endnote in the format of the section that references it', async () => {
		expect(noteLabels(await load('sectEnd'))('endnote', '1')).toBe('1');
		// Without a section format, the settings' default (lower Roman) applies.
		expect(noteLabels(await load('sectEnd', ''))('endnote', '1')).toBe('i');
	});

	it('lays an endnote whose section is unknown at the end of the last section', () => {
		const block = (id: string): LayoutBlock => ({ kind: 'paragraph', id, runs: [{ text: id }] });
		const groups = [
			{ id: '1', blocks: [block('a')] },
			{ id: '2', blocks: [block('b')] },
			{ id: '3', blocks: [block('c')] },
		];
		const where = new Map([
			['1', 0],
			['3', 1],
		]);
		const ids = (blocks: LayoutBlock[] | undefined) => blocks?.map((b) => b.id);
		const bySection = endnotesAtSectionEnds([{}, {}, {}], groups, where);
		expect(ids(bySection.get(0))).toEqual(['a']);
		expect(ids(bySection.get(1))).toEqual(['c']);
		expect(ids(bySection.get(2))).toEqual(['b']);
		// A w:noEndnote section carries its own on; the last section always shows what it holds.
		const carried = endnotesAtSectionEnds(
			[{ noEndnote: true }, {}, { noEndnote: true }],
			groups,
			where,
		);
		expect(carried.has(0)).toBe(false);
		expect(ids(carried.get(1))).toEqual(['a', 'c']);
		expect(ids(carried.get(2))).toEqual(['b']);
	});
});
