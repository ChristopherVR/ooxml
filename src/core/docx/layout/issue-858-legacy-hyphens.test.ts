import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createEstimatedMeasurer } from '../pdf-export/font-measurer';
import { layoutDocumentModel } from './index';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const RUN = '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="18"/></w:rPr>';

async function wrapHyphenatedWords(mode = 12, spacing = 'compressPunctuation', eastAsia = '宋体') {
	const zip = new JSZip();
	const paragraphs = [
		['Silicon-Manganese alloy'],
		['Pure Silicon-Manganese alloy'],
		['Silicon-Mn alloy and more'],
		['Silicon-', 'Manganese alloy'],
	]
		.map(
			(pieces) =>
				`<w:p>${pieces.map((piece) => `<w:r>${RUN}<w:t>${piece}</w:t></w:r>`).join('')}</w:p>`,
		)
		.join('');
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${paragraphs}<w:sectPr><w:pgSz w:w="4080" w:h="7200"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/styles.xml',
		`<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:eastAsia="${eastAsia}"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>`,
	);
	zip.file(
		'word/settings.xml',
		`<w:settings xmlns:w="${W}"><w:characterSpacingControl w:val="${spacing}"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/></w:compat></w:settings>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const { pages } = layoutDocumentModel(model, createEstimatedMeasurer());
	return pages.flatMap((page) =>
		page.columns.flatMap((column) =>
			column.blocks.flatMap((block) =>
				block.kind === 'paragraph'
					? [
							block.lines.map((line) =>
								line.fragments
									.map(({ text }) => text)
									.join('')
									.trim(),
							),
						]
					: [],
			),
		),
	);
}

describe('hyphenated words under legacy space squeeze (#858)', () => {
	it('fills the line before breaking an overlong word, even across a run boundary', async () => {
		// Word 16 measured with Arial 9 pt, a 60 pt line, mode 12 and SimSun.
		expect(await wrapHyphenatedWords()).toEqual([
			['Silicon-Manga', 'nese alloy'],
			['Pure', 'Silicon-Manga', 'nese alloy'],
			['Silicon-Mn', 'alloy and more'],
			['Silicon-Manga', 'nese alloy'],
		]);
	});

	it.each([
		[15, 'compressPunctuation', '宋体'],
		[12, 'doNotCompress', '宋体'],
		[12, 'compressPunctuation', 'Arial'],
	] as const)(
		'keeps ordinary hyphen breaks with mode %d, %s, and %s',
		async (mode, spacing, eastAsia) => {
			expect((await wrapHyphenatedWords(mode, spacing, eastAsia))[0]).toEqual([
				'Silicon-',
				'Manganese',
				'alloy',
			]);
		},
	);
});
