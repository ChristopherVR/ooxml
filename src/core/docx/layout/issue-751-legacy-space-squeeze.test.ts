// Issue #751: before mode 15, a document with `w:characterSpacingControl` compressing punctuation
// and a theme East Asian font in its document defaults squeezes the spaces of a line of any
// alignment to keep its last word, each space down to half its font's average character width
// (`OS/2` `xAvgCharWidth`). Measured in Word 16 through COM and Save as PDF: Times New Roman
// 12 pt keeps `magna` 2.48 and 6.48 pt past the margin (14 spaces may give 14 * (3 - 4.81 / 2) =
// 8.33 pt) and wraps it at 9.98 pt; sweeps of the right indent by 1 twip put the limit within a
// twip of that rule for Times New Roman (regular and bold), Arial, Arial Narrow, Georgia, Segoe UI,
// Verdana, Tahoma and Courier New, and Calibri and Cambria (average wider than two spaces) never
// squeeze.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createEstimatedMeasurer } from '../pdf-export/font-measurer';
import { layoutDocumentModel } from './index';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const TEXT =
	'Lorem ipsum dolor sit amet consectetur adipiscing elit sed do eiusmod tempor labore et magna aliqua ut enim ad minim veniam.';
const RUN =
	'<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="24"/></w:rPr>';
/** The issue's six paragraphs: alignment and right indent (twips). */
const TABLE: readonly (readonly [string, number])[] = [
	['left', 4],
	['left', 84],
	['left', 154],
	['center', 4],
	['both', 4],
	['both', 84],
];

interface Setup {
	mode?: number;
	spacing?: string;
	eastAsia?: string;
}

async function lineEnds({
	mode = 14,
	spacing = 'compressPunctuation',
	eastAsia = 'w:eastAsiaTheme="minorEastAsia"',
}: Setup = {}) {
	const zip = new JSZip();
	const paragraphs = TABLE.map(
		([jc, right]) =>
			`<w:p><w:pPr><w:jc w:val="${jc}"/><w:ind w:right="${right}"/></w:pPr><w:r>${RUN}<w:t xml:space="preserve">${TEXT}</w:t></w:r></w:p>`,
	).join('');
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${paragraphs}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/styles.xml',
		`<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" ${eastAsia} w:hAnsiTheme="minorHAnsi" w:cstheme="minorBidi"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`,
	);
	zip.file(
		'word/settings.xml',
		`<w:settings xmlns:w="${W}"><w:characterSpacingControl w:val="${spacing}"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/></w:compat></w:settings>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const { pages } = layoutDocumentModel(model, createEstimatedMeasurer());
	const blocks = pages.flatMap((page) =>
		page.columns.flatMap((column) =>
			column.blocks.flatMap((block) => (block.kind === 'paragraph' ? [block] : [])),
		),
	);
	return blocks.map((block) => {
		const line = block.lines[0]!;
		const words = line.fragments
			.map((fragment) => fragment.text)
			.join('')
			.trim()
			.split(/\s+/);
		const last = line.fragments.filter((fragment) => fragment.text.trim() !== '').at(-1)!;
		return { word: words.at(-1), endPx: last.xPx + last.widthPx, lines: block.lines.length };
	});
}

const words = async (setup?: Setup) => (await lineEnds(setup)).map((end) => end.word);

describe('legacy space squeeze with punctuation compression (issue #751)', () => {
	it('keeps `magna` on left, centred and justified lines in mode 14, as Word does', async () => {
		expect(await words()).toEqual(['magna', 'magna', 'et', 'magna', 'magna', 'magna']);
	});

	it('ends a squeezed left or centred line at the right margin', async () => {
		const ends = await lineEnds();
		// A4 less two 1417-twip margins and the 4-twip right indent: (11906 - 2834 - 4) / 15 px.
		const columnPx = (11906 - 2834 - 4) / 15;
		for (const index of [0, 3, 4]) expect(ends[index]!.endPx).toBeCloseTo(columnPx, 3);
		expect(ends.every((end) => end.lines === 2)).toBe(true);
	});

	it('squeezes in mode 12 with Japanese kana compression and a major East Asian theme font', async () => {
		expect(
			await words({
				mode: 12,
				spacing: 'compressPunctuationAndJapaneseKana',
				eastAsia: 'w:eastAsiaTheme="majorEastAsia"',
			}),
		).toEqual(['magna', 'magna', 'et', 'magna', 'magna', 'magna']);
	});

	it('does not squeeze with doNotCompress', async () => {
		expect(await words({ spacing: 'doNotCompress' })).toEqual(Array(6).fill('et'));
	});

	it('does not squeeze with an East Asian font named in the document defaults', async () => {
		expect(await words({ eastAsia: 'w:eastAsia="Times New Roman"' })).toEqual(Array(6).fill('et'));
	});

	it('does not squeeze with a theme slot of another script', async () => {
		expect(await words({ eastAsia: 'w:eastAsiaTheme="minorHAnsi"' })).toEqual(Array(6).fill('et'));
	});

	it('squeezes only the justified lines in mode 15', async () => {
		expect(await words({ mode: 15 })).toEqual(['et', 'et', 'et', 'et', 'magna', 'magna']);
	});
});
