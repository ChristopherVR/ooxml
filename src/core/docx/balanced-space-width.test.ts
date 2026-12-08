// w:balanceSingleByteDoubleByteWidth, measured in Word 16 on 10 pt Times New Roman text: with an
// East Asian font from the theme in the document defaults, "X  Y" puts Y 8.04 pt after X (two
// spaces of 0.40 em, Times New Roman's average character) instead of 5.0 pt; with MS Mincho named
// there, 9.95 pt (half an em each); a single space, or any other named font, changes nothing.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from './index';
import { adaptDocumentModel } from './layout/adapter';
import { memoizedMeasurer } from './layout/measure-memo';
import type { LayoutParagraph } from './layout/input';
import { layoutParagraph } from './layout/paragraph-layout';
import { createEstimatedMeasurer } from './pdf-export/estimated-measurer';
import { exportDocxPdf } from './pdf-export';
import { pdfLines } from './pdf-export/__fixtures__/word-reference/pdf-lines';
import { referenceFonts } from './pdf-export/__fixtures__/word-reference/reference';
import { at } from './test-support/access';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const RUN =
	'<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="20"/></w:rPr>';

async function gapsPt(runDefaults?: string, balance = true): Promise<number[]> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>` +
			['X Y', 'X  Y', 'X        Y']
				.map((text) => `<w:p><w:r>${RUN}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`)
				.join('') +
			'<w:sectPr/></w:body></w:document>',
	);
	if (runDefaults !== undefined) {
		zip.file(
			'word/styles.xml',
			`<w:styles xmlns:w="${W}"><w:docDefaults>${runDefaults}</w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`,
		);
	}
	zip.file(
		'word/settings.xml',
		`<w:settings xmlns:w="${W}">${balance ? '<w:compat><w:balanceSingleByteDoubleByteWidth/></w:compat>' : ''}</w:settings>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	// Memoized, as every layout session measures.
	const measurer = memoizedMeasurer(createEstimatedMeasurer());
	const blocks = at(adaptDocumentModel(model).sections, 0).blocks as LayoutParagraph[];
	return blocks.map((block) => {
		const fragments = at(layoutParagraph(block, 2000, measurer, () => {}).lines, 0).fragments;
		const x = fragments.find((fragment) => fragment.text === 'X')!;
		const y = fragments.find((fragment) => fragment.text === 'Y')!;
		// From the right edge of X to the left edge of Y, in points.
		return (y.xPx - x.xPx - x.widthPx) * 0.75;
	});
}

const runDefaults = (properties: string) =>
	`<w:rPrDefault><w:rPr>${properties}</w:rPr></w:rPrDefault>`;
const themeDefault = runDefaults('<w:rFonts w:eastAsiaTheme="minorEastAsia"/>');

describe('w:balanceSingleByteDoubleByteWidth', () => {
	it('inherits average space widths only when document run defaults are absent (#841)', async () => {
		expect((await gapsPt())[1]).toBeCloseTo(8.02, 1);
		expect((await gapsPt(''))[1]).toBeCloseTo(8.02, 1);
		expect((await gapsPt(runDefaults('<w:sz w:val="20"/>')))[1]).toBeCloseTo(5, 1);
		expect((await gapsPt(undefined, false))[1]).toBeCloseTo(5, 1);
	});

	it("widens each space of a run to the font's average character with a theme East Asian font", async () => {
		const [one, two, eight] = await gapsPt(themeDefault);
		expect(one).toBeCloseTo(2.5, 1);
		expect(two).toBeCloseTo(8.02, 1);
		expect(eight).toBeCloseTo(32.07, 1);
	});

	it('keeps widened spaces at their width on a stretched justified line', async () => {
		// Word 16 stretches only the single spaces: the pair stays as wide as on a left-aligned line.
		const zip = new JSZip();
		const text = `X  Y ${'word '.repeat(40)}`;
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${W}"><w:body><w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r>${RUN}<w:t xml:space="preserve">${text}</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
		);
		zip.file(
			'word/settings.xml',
			`<w:settings xmlns:w="${W}"><w:compat><w:balanceSingleByteDoubleByteWidth/></w:compat></w:settings>`,
		);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const block = at(adaptDocumentModel(model).sections, 0).blocks[0] as LayoutParagraph;
		const fragments = at(
			layoutParagraph(block, 300, memoizedMeasurer(createEstimatedMeasurer()), () => {}).lines,
			0,
		).fragments;
		const x = fragments.find((fragment) => fragment.text === 'X')!;
		const y = fragments.find((fragment) => fragment.text === 'Y')!;
		const single = fragments.find((fragment, i) => i > 3 && fragment.text === ' ')!;
		expect((y.xPx - x.xPx - x.widthPx) * 0.75).toBeCloseTo(8.02, 1);
		expect(single.widthPx * 0.75).toBeGreaterThan(2.6);
	});

	it('gives each space of a run half an em with a double-byte East Asian font named', async () => {
		const [one, two] = await gapsPt(runDefaults('<w:rFonts w:eastAsia="MS Mincho"/>'));
		expect(one).toBeCloseTo(2.5, 1);
		expect(two).toBeCloseTo(10, 1);
	});

	it('leaves spaces alone with another font named, or with the setting off', async () => {
		expect((await gapsPt(runDefaults('<w:rFonts w:eastAsia="Arial"/>')))[1]).toBeCloseTo(5, 1);
		expect((await gapsPt(themeDefault, false))[1]).toBeCloseTo(5, 1);
	});
});

const variants = [
	'neighbours.  Each gardener agreed to bring the books.',
	'neighbours. Each gardener agreed to bring the books..',
	'neigh bours. Each gardener agreed to bring the books.',
	'neighbours. Each gardener agreed  to bring the books.',
];

async function justifiedFirstLines(widthPt: number, balance: boolean): Promise<string[]> {
	const zip = new JSZip();
	const right = (474 - widthPt) * 20;
	const condensed = RUN.replace('</w:rPr>', '<w:spacing w:val="-2"/></w:rPr>');
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${variants
			.map(
				(text, index) =>
					`<w:p><w:r><w:t>CASE${index}</w:t></w:r></w:p><w:p><w:pPr><w:ind w:right="${right}"/><w:jc w:val="both"/></w:pPr><w:r>${condensed}<w:t xml:space="preserve">${text}  They arrived the next morning, wrapped in brown paper and tied with string.</w:t></w:r></w:p>`,
			)
			.join(
				'',
			)}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:left="1080" w:right="1680" w:top="1440" w:bottom="1440"/></w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/settings.xml',
		`<w:settings xmlns:w="${W}"><w:compat>
		${balance ? '<w:balanceSingleByteDoubleByteWidth/>' : ''}
		<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>
		</w:compat></w:settings>`,
	);
	const { model, media } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const font = referenceFonts().find(({ family }) => family === 'Liberation Serif')!;
	const { bytes } = await exportDocxPdf(model, {
		...(media && { media }),
		fonts: [{ ...font, family: 'Times New Roman' }],
	});
	const lines = (await pdfLines(bytes)).flat();
	return variants.map((_, i) => {
		const label = lines.indexOf(`CASE${i}`);
		expect(label).toBeGreaterThanOrEqual(0);
		return at(lines, label + 1);
	});
}

it('keeps balanced consecutive spaces out of the modern justified squeeze budget (#841)', async () => {
	// Word 16, Times New Roman 10 pt, 0.1 pt condensed: both positions of the double
	// space wrap at 210 pt, whereas the equally wide single-space controls do not.
	const keepsLastWord = (lines: string[]) => lines.map((line) => /books\.\.?$/.test(line));
	expect(keepsLastWord(await justifiedFirstLines(210, true))).toEqual([false, true, true, false]);
	expect(keepsLastWord(await justifiedFirstLines(210.5, true))).toEqual([true, true, true, true]);
	expect(keepsLastWord(await justifiedFirstLines(210, false))).toEqual([true, true, true, true]);
});
