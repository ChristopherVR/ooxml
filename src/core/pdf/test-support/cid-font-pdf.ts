import { buildPdf, stream } from './build';

/**
 * A one-page PDF that shows two bytes of text in a Type0 font whose descendant has the given
 * `/W` array text, so reading the page loads the font and its widths.
 */
export function cidFontPdf(widths: string): Uint8Array {
	return buildPdf([
		'<< /Type /Catalog /Pages 2 0 R >>',
		'<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
		'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>',
		stream('', 'BT /F1 12 Tf 72 700 Td <00010002> Tj ET'),
		'<< /Type /Font /Subtype /Type0 /BaseFont /Test /Encoding /Identity-H /DescendantFonts [6 0 R] /ToUnicode 7 0 R >>',
		`<< /Type /Font /Subtype /CIDFontType2 /BaseFont /Test /DW 1000 /W [${widths}] >>`,
		stream(
			'',
			'1 begincodespacerange <0000> <FFFF> endcodespacerange 1 beginbfrange <0001> <0002> <0041> endbfrange',
		),
	]);
}
