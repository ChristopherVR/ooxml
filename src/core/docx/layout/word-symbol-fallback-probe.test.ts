// The line of a symbol the run's font lacks against desktop Word
// (`__fixtures__/word-symbol-fallback/line-probe.json`, written by
// `scripts/docx-word-symbol-fallback-probe.ps1`: Word 16.0.20625 on Windows build 26300, 11 and
// 36 pt, each case five lines of "Ab" and the symbol in one base font).
//
// Word's PDF of the same document shows the face of each symbol: Miscellaneous Symbols and
// Dingbats in Segoe UI Symbol for every base font, a monospaced one included (Courier New's line
// with "☒" is Segoe UI Symbol's ascent over Courier New's descent, 1.379 em); "⇒ ∄ ⌀ ① ◆ ⬆" in
// Cambria Math; "■ ►" in Arial; "⌫ ⬀" in Segoe UI Symbol. "⑴" and "━" go to MS Gothic beside
// Calibri and Arial, and to Yu Gothic and MS Mincho beside the other fonts: those are `unmodelled`.
import JSZip from 'jszip';
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { LayoutFontSpec, TextMeasurer } from './measure';
import {
	wordEastAsianLineMetrics,
	wordOfficeVerticalMetrics,
} from '../../text/font-metrics/vertical-metrics';
import { wordDefaultFamily } from '../word-default-faces';

interface ProbeCase {
	size: number;
	mode: 'ascii' | 'ea' | 'inherit';
	font: string;
	char: string;
	height: number;
}
const probe = JSON.parse(
	readFileSync(
		new URL('../__fixtures__/word-symbol-fallback/line-probe.json', import.meta.url),
		'utf8',
	).replace(/^\uFEFF/, ''),
) as { word: string; windows: string; cases: ProbeCase[] };

/**
 * Cases Word draws in a face whose line this layout does not model: "⑴" in Yu Gothic and "━" in
 * MS Mincho beside any font but Calibri and Arial (Consolas has "━").
 */
const unmodelled = (c: ProbeCase) =>
	!['Calibri', 'Arial'].includes(c.font) &&
	(c.char === '2474' || (c.char === '2501' && c.font !== 'Consolas'));

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

/** The Office font `font` is drawn in: itself, or Cambria for a font Word does not know. */
const face = (font: LayoutFontSpec) =>
	wordOfficeVerticalMetrics(font.family) ? font.family : (wordDefaultFamily(font.family) ?? '');
function metrics(font: LayoutFontSpec) {
	const family = face(font);
	const known = wordEastAsianLineMetrics(family) ?? wordOfficeVerticalMetrics(family);
	if (!known) throw new Error(`no metrics for ${family}`);
	return { ascent: known.ascent + (known.lineGap ?? 0), descent: known.descent };
}
/** Word's line of each Office font: its Windows ascent (and leading) and descent. */
const measurer: TextMeasurer = {
	widthOf: (text, font) => [...text].length * font.sizePx * 0.5,
	lineHeightOf: (font) => {
		const { ascent, descent } = metrics(font);
		return font.sizePx * (ascent + descent);
	},
	ascentOf: (font) => font.sizePx * metrics(font).ascent,
};

async function heights(cases: ProbeCase[]): Promise<number[]> {
	const body = cases
		.map((c) => {
			const fonts =
				c.mode === 'inherit'
					? ''
					: `<w:rFonts w:ascii="${c.font}" w:hAnsi="${c.font}" w:cs="${c.font}"${c.mode === 'ea' ? ` w:eastAsia="${c.font}"` : ''}/>`;
			const text = `Ab${c.char ? String.fromCodePoint(parseInt(c.char, 16)) : ''}`;
			return `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:rPr>${fonts}<w:sz w:val="${2 * c.size}"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
		})
		.join('');
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/styles.xml',
		`<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	return layoutDocumentModel(model, measurer).pages.flatMap((page) =>
		page.columns[0]!.blocks.map((block) => {
			const { lines } = block as unknown as { lines: { heightPx: number }[] };
			return lines[0]!.heightPx * 0.75;
		}),
	);
}

describe("a symbol's line against the Word probe", () => {
	it('was measured on the build the coverage table was read on', () => {
		expect(probe.windows).toBe('10.0.26300');
		expect(probe.cases).toHaveLength(570);
	});

	it('lays every modelled case out within a quarter point of Word', async () => {
		const cases = probe.cases.filter((c) => !unmodelled(c));
		const ours = await heights(cases);
		const off = cases
			.map((c, index) => ({ ...c, ours: +ours[index]!.toFixed(2) }))
			.filter((c) => Math.abs(c.ours - c.height) > 0.25);
		expect(off).toEqual([]);
	});

	it('keeps the run font for the cases Word draws in Yu Gothic or MS Mincho', async () => {
		const cases = probe.cases.filter(unmodelled);
		expect(cases.length).toBeGreaterThan(0);
		const plain = await heights(cases.map((c) => ({ ...c, char: '' })));
		expect(await heights(cases)).toEqual(plain);
	});
});
