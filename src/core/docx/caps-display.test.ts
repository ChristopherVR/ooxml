import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import {
	SMALL_CAPS_SCALE,
	allCapsText,
	smallCapsSizePt,
	smallCapsText,
	smallCapsRuns,
} from './caps-display';
import { wordPdfPt } from './pdf-export/pdf-units';
import { createFakeMeasurer, layoutDocumentModel } from './layout/index';
import { loadDocx } from './index';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

describe('caps display (issue #367)', () => {
	it('drops the accents of letters All caps capitalises in French (France) only', () => {
		expect(allCapsText('Procédure élément', 'fr-FR')).toBe('PROCEDURE ELEMENT');
		expect(allCapsText('Procédure élément', 'fr-fr')).toBe('PROCEDURE ELEMENT');
		expect(allCapsText('Procédure élément', 'fr-CA')).toBe('PROCÉDURE ÉLÉMENT');
		expect(allCapsText('Procédure élément', 'en-US')).toBe('PROCÉDURE ÉLÉMENT');
		expect(allCapsText('Procédure élément', undefined)).toBe('PROCÉDURE ÉLÉMENT');
		// Capitals typed as such keep their accents; so does a decomposed one.
		expect(allCapsText('ÉLÉMENT é', 'fr-FR')).toBe('ÉLÉMENT E');
		expect(allCapsText('Éé', 'fr-FR')).toBe('ÉE');
	});

	it('drops the accents of the lowercase letters Small caps draws as capitals in fr-FR', () => {
		expect(smallCapsText('Procédure Élément', 'fr-FR')).toBe('Procedure Élement');
		expect(smallCapsText('Procédure Élément', 'fr-CA')).toBe('Procédure Élément');
		expect(smallCapsText('Procédure', 'en-US')).toBe('Procédure');
	});

	it('lays out a French (France) caps run without accents, as Word 16 prints it', async () => {
		const run = (props: string, text: string) =>
			`<w:p><w:r><w:rPr>${props}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${W}"><w:body>${[
				run('<w:caps/><w:lang w:val="fr-FR"/>', 'Procédure élément'),
				run('<w:caps/><w:lang w:val="fr-CA"/>', 'Procédure élément'),
				run('<w:smallCaps/><w:lang w:val="fr-FR"/>', 'Procédure élément'),
				run('<w:lang w:val="fr-FR"/>', 'PROCÉDURE ÉLÉMENT'),
			].join(
				'',
			)}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`,
		);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const { pages } = layoutDocumentModel(model, createFakeMeasurer());
		const lines = pages[0]!.columns[0]!.blocks.map((block) =>
			block.kind === 'paragraph'
				? block.lines.flatMap((line) => line.fragments.map((fragment) => fragment.text)).join('')
				: '',
		);
		expect(lines).toEqual([
			'PROCEDURE ELEMENT',
			'PROCÉDURE ÉLÉMENT',
			'Procedure element',
			'PROCÉDURE ÉLÉMENT',
		]);
	});
});

describe('small caps pieces (#450)', () => {
	it('splits lowercase letters and spaces from the rest, with source offsets', () => {
		expect(
			smallCapsRuns('Ab cD1 e', 12).map(({ text, small, from, to }) => [text, small, from, to]),
		).toEqual([
			['A', false, 0, 1],
			['B C', true, 1, 4],
			['D1', false, 4, 6],
			[' E', true, 6, 8],
		]);
	});

	it('gives the pieces as capitals, the lowercase ones at 0.8 of the size on a half point', () => {
		expect(smallCapsRuns('Ab', 40 / 3).map(({ text, sizePx }) => ({ text, sizePx }))).toEqual([
			{ text: 'A', sizePx: 40 / 3 },
			// 10 pt gives 8 pt.
			{ text: 'B', sizePx: (8 * 4) / 3 },
		]);
		expect(smallCapsRuns('ab', (11 * 4) / 3)[0]).toMatchObject({ text: 'AB', sizePx: 12 });
	});
});

describe('the size small caps are drawn at (#450)', () => {
	it("is 0.8 of the run's size on a half point, as Word 16's PDFs draw it", () => {
		// Word 16 ExportAsFixedFormat of "Alorem" in small caps, Arial, Times New Roman and Calibri
		// alike: the lowercase letters' font size (pt, on Word's 1/600 inch grid) per run size.
		const word: [number, number][] = [
			[8, 6.48],
			[8.5, 6.96],
			[9, 6.96],
			[9.5, 7.56],
			[10, 8.04],
			[10.5, 8.52],
			[11, 9],
			[11.5, 9],
			[12, 9.48],
			[13, 10.56],
			[14, 11.04],
			[15, 12],
			[16, 12.96],
			[24, 18.96],
			[36, 29.04],
			[72, 57.48],
		];
		for (const [run, drawn] of word) expect(wordPdfPt(smallCapsSizePt(run))).toBeCloseTo(drawn, 9);
	});
});
