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
import { at } from './test-support/access';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const RUN =
	'<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="20"/></w:rPr>';

async function gapsPt(eastAsia: string, balance = true): Promise<number[]> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>` +
			['X Y', 'X  Y', 'X        Y']
				.map((text) => `<w:p><w:r>${RUN}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`)
				.join('') +
			'<w:sectPr/></w:body></w:document>',
	);
	zip.file(
		'word/styles.xml',
		`<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" ${eastAsia} w:hAnsiTheme="minorHAnsi"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`,
	);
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

describe('w:balanceSingleByteDoubleByteWidth', () => {
	it("widens each space of a run to the font's average character with a theme East Asian font", async () => {
		const [one, two, eight] = await gapsPt('w:eastAsiaTheme="minorEastAsia"');
		expect(one).toBeCloseTo(2.5, 1);
		expect(two).toBeCloseTo(8.02, 1);
		expect(eight).toBeCloseTo(32.07, 1);
	});

	it('gives each space of a run half an em with a double-byte East Asian font named', async () => {
		const [one, two] = await gapsPt('w:eastAsia="MS Mincho"');
		expect(one).toBeCloseTo(2.5, 1);
		expect(two).toBeCloseTo(10, 1);
	});

	it('leaves spaces alone with another font named, or with the setting off', async () => {
		expect((await gapsPt('w:eastAsia="Arial"'))[1]).toBeCloseTo(5, 1);
		expect((await gapsPt('w:eastAsiaTheme="minorEastAsia"', false))[1]).toBeCloseTo(5, 1);
	});
});
