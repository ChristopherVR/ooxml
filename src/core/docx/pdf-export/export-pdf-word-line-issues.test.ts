import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { createDocument, loadDocx, saveDocx, twips, type DocumentModel } from '../index';
import { createFakeMeasurer, layoutDocumentModel, type TextMeasurer } from '../layout/index';
import { at } from '../layout/test-helpers';
import { openPdf } from '../../pdf/index';
import { syntheticTrueType } from '../../text/truetype/test-support/synthetic-truetype';
import { exportDocxPdf } from './index';
import { referenceFonts } from './__fixtures__/word-reference/reference';
import { createFontFileMeasurer } from './font-measurer';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const relationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

async function loadWordParts(body: string, settings: string, numbering = '') {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr><w:pgSz w:w="6000" w:h="12000"/><w:pgMar w:left="0" w:right="0" w:top="0" w:bottom="0"/></w:sectPr></w:body></w:document>`,
	);
	zip.file('word/settings.xml', `<w:settings xmlns:w="${W}">${settings}</w:settings>`);
	if (numbering)
		zip.file('word/numbering.xml', `<w:numbering xmlns:w="${W}">${numbering}</w:numbering>`);
	zip.file(
		'word/_rels/document.xml.rels',
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rS" Type="${relationships}/settings" Target="settings.xml"/>${numbering ? `<Relationship Id="rN" Type="${relationships}/numbering" Target="numbering.xml"/>` : ''}</Relationships>`,
	);
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
}

const fixed: TextMeasurer = { widthOf: (text) => 10 * text.length, lineHeightOf: () => 20 };
function paintedFirstLine(model: DocumentModel, blockIndex = 0, measurer = fixed) {
	const { pages } = layoutDocumentModel(model, measurer);
	const block = at(at(at(pages, 0).columns, 0).blocks, blockIndex);
	if (block.kind !== 'paragraph') throw new Error('Expected a paragraph');
	return at(block.lines, 0).fragments;
}
const textRun = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const tab = '<w:r><w:tab/></w:r>';

function alignedParagraph(align: string, stops: readonly [string, number][], runs: string) {
	const tabs = stops.map(([val, pos]) => `<w:tab w:val="${val}" w:pos="${pos}"/>`).join('');
	return `<w:p><w:pPr><w:tabs>${tabs}</w:tabs><w:jc w:val="${align}"/></w:pPr>${runs}</w:p>`;
}

describe('last tab alignment compatibility (#634)', () => {
	const single = textRun('2') + tab + textRun('End');
	const double = textRun('2') + tab + textRun('Mid') + tab + textRun('End');
	const centered = alignedParagraph('center', [['center', 2400]], single);
	const right = alignedParagraph('right', [['center', 2400]], single);
	const rightTab = alignedParagraph('center', [['right', 2400]], single);
	const multi = alignedParagraph(
		'center',
		[
			['center', 2400],
			['right', 4500],
		],
		double,
	);
	const full = alignedParagraph(
		'center',
		[
			['center', 2400],
			['right', 6000],
		],
		double,
	);
	const lastLeft = alignedParagraph(
		'center',
		[
			['center', 2400],
			['left', 4500],
		],
		double,
	);

	it.each([
		[11, '<w:forgetLastTabAlignment/>', [180, 360, 180, 97.5, 0, 35]],
		[12, '<w:forgetLastTabAlignment w:val="on"/>', [180, 360, 180, 97.5, 0, 35]],
		[14, '<w:forgetLastTabAlignment/>', [180, 360, 180, 97.5, 0, 35]],
		[15, '<w:forgetLastTabAlignment/>', [112.5, 225, 120, 50, 0, 35]],
		[11, '<w:forgetLastTabAlignment w:val="0"/>', [112.5, 225, 120, 50, 0, 35]],
	] as const)('aligns legacy mode %d with %s', async (mode, flag, expected) => {
		const { model } = await loadWordParts(
			centered + right + rightTab + multi + full + lastLeft,
			`<w:compat>${flag}<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/></w:compat>`,
		);
		expect(Array.from({ length: 6 }, (_, i) => at(paintedFirstLine(model, i), 0).xPx)).toEqual(
			expected,
		);
	});
});

it('applies explicit list-label bold and italic overrides after saving the numbering (#639)', async () => {
	const numbering =
		'<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%1)"/><w:rPr><w:b w:val="0"/><w:i w:val="off"/></w:rPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>';
	const body =
		'<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:rPr><w:b/><w:i/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:i/></w:rPr><w:t>Item</w:t></w:r></w:p>';
	const { model } = await loadWordParts(body, '', numbering);
	const verify = (document: DocumentModel) => {
		const fragments = paintedFirstLine(document);
		expect(at(fragments, 0)).toMatchObject({ text: 'a)', bold: false, italic: false });
		expect(at(fragments, 2)).toMatchObject({ text: 'Item', bold: true, italic: true });
	};
	verify(model);
	const authored = createDocument();
	if (!model.numberingCatalog) throw new Error('Expected numbering definitions');
	authored.numberingCatalog = model.numberingCatalog;
	authored.blocks = model.blocks;
	verify((await loadDocx(await saveDocx(authored))).model);
});

it('exports whitespace-only lines like an empty paragraph with the same mark (#648)', async () => {
	const opening = '<w:p><w:pPr><w:rPr><w:sz w:val="16"/></w:rPr></w:pPr>';
	const heading = `<w:p>${textRun('Before')}</w:p>`;
	const ending = `<w:p>${textRun('After')}</w:p>`;
	const exportAfterY = async (marker: string) => {
		const { model } = await loadWordParts(heading + opening + marker + '</w:p>' + ending, '');
		const { bytes } = await exportDocxPdf(model, { measurer: createFakeMeasurer() });
		const page = await (await openPdf(bytes)).page(0);
		const after = page.spans.find((span) => span.text === 'After');
		if (!after) throw new Error('Expected the final paragraph in the PDF');
		return after.y;
	};
	const empty = await exportAfterY('');
	for (const value of ['<w:t xml:space="preserve">  </w:t>', '<w:tab/>']) {
		const largeWhitespace = `<w:r><w:rPr><w:sz w:val="40"/></w:rPr>${value}</w:r>`;
		expect(await exportAfterY(largeWhitespace.repeat(3))).toBeCloseTo(empty, 3);
	}
});

describe('list labels at a default stop (#651)', () => {
	const fonts = [
		...referenceFonts(),
		{ family: 'Wingdings', data: syntheticTrueType([[0xf02a, 2]], 0) },
	];
	const metrics = createFontFileMeasurer(fonts);
	const measurer: TextMeasurer = {
		...metrics,
		// Wingdings U+F02A is 2319/2048 em. Reproduce that advance without shipping the font.
		widthOf: (text, font) =>
			text === '\uf02a' && font.family === 'Wingdings'
				? (2319 / 2048) * font.sizePx
				: metrics.widthOf(text, font),
	};
	it.each([
		['bullet-wide-hanging', undefined, undefined, 124.82],
		['bullet-wider-than-hanging', undefined, undefined, 106.82],
		['bullet-wider-than-hanging', 709, undefined, 141.74],
		['bullet-wider-than-hanging', undefined, 260, 142.82],
	] as const)(
		'exports %s with default interval %s and hanging indent %s',
		async (name, defaultTabStop, hangingIndent, startPt) => {
			const source = readFileSync(
				new URL(`./__fixtures__/word-issues/${name}.docx`, import.meta.url),
			);
			const { model } = await loadDocx(source);
			if (defaultTabStop !== undefined) model.defaultTabStopTwips = twips(defaultTabStop);
			if (hangingIndent !== undefined) {
				for (const block of model.blocks)
					if (block.type === 'paragraph' && block.hangingTwips === 271)
						block.hangingTwips = twips(hangingIndent);
			}
			const { bytes } = await exportDocxPdf(model, { fonts, measurer });
			const page = await (await openPdf(bytes)).page(0);
			const text = page.spans.find((span) => span.text === 'contact@example.com');
			if (!text) throw new Error('Expected the list entry in the PDF');
			// Word rounds PDF coordinates on a 0.12 pt grid.
			expect(Math.abs(text.x - startPt)).toBeLessThan(0.12);
		},
	);
});
