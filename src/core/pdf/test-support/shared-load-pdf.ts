import { buildPdf, stream } from './build';

/** `count` full 0x10000-CID /W ranges with distinct starts (so none overlaps another). */
export function distinctWidthRanges(count: number): string {
	let text = '';
	for (let k = 0; k < count; k++) text += `${k * 0x10000 + 1} ${(k + 1) * 0x10000} 500 `;
	return text;
}

/** `count` full bfrange entries with distinct starts. */
export function distinctCMapRanges(count: number): string {
	let text = `${count} beginbfrange\n`;
	for (let k = 0; k < count; k++)
		text += `<${(k * 0x10000).toString(16).padStart(6, '0')}> <${((k + 1) * 0x10000 - 1)
			.toString(16)
			.padStart(6, '0')}> <0041>\n`;
	return `1 begincodespacerange <000000> <FFFFFF> endcodespacerange ${text}endbfrange`;
}

/**
 * A one-page PDF with `fonts` distinct Type0 fonts that all point at one /W array and one
 * ToUnicode stream (object 5 and 6), each shown once. Reading the page loads every font.
 */
export function sharedFontsPdf(fonts: number, widths: string, toUnicode: string): Uint8Array {
	const objects: (string | Uint8Array)[] = [
		'<< /Type /Catalog /Pages 2 0 R >>',
		'<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
		`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << ${Array.from(
			{ length: fonts },
			(_, k) => `/F${k} ${7 + 2 * k} 0 R`,
		).join(' ')} >> >> >>`,
		stream(
			'',
			Array.from({ length: fonts }, (_, k) => `BT /F${k} 12 Tf <00010002> Tj ET`).join(' '),
		),
		`[${widths}]`,
		stream('', toUnicode),
	];
	for (let k = 0; k < fonts; k++) {
		objects.push(
			`<< /Type /Font /Subtype /Type0 /BaseFont /T${k} /Encoding /Identity-H /DescendantFonts [${8 + 2 * k} 0 R] /ToUnicode 6 0 R >>`,
			`<< /Type /Font /Subtype /CIDFontType2 /BaseFont /T${k} /DW 1000 /W 5 0 R >>`,
		);
	}
	return buildPdf(objects);
}

/**
 * A PDF of `pages` distinct page objects (objects 8 and up) that all draw with one content stream
 * (object 3), resources (object 4) and `fontObjects` (objects 5 to 7: the font, its descendant and
 * its ToUnicode stream, when given).
 */
function sharedPagesPdf(
	pages: number,
	content: Uint8Array,
	extra: (string | Uint8Array)[],
): Uint8Array {
	const kids = Array.from({ length: pages }, (_, k) => `${8 + k} 0 R`);
	return buildPdf([
		'<< /Type /Catalog /Pages 2 0 R >>',
		`<< /Type /Pages /Kids [${kids.join(' ')}] /Count ${pages} >>`,
		content,
		'<< /Font << /F1 5 0 R >> >>',
		...extra,
		...kids.map(
			() =>
				'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 3 0 R /Resources 4 0 R >>',
		),
	]);
}

/** A PDF of `pages` pages that all show text in one Type0 font and share its /W and ToUnicode. */
export function sharedFontPagesPdf(pages: number, widths: string, toUnicode: string): Uint8Array {
	return sharedPagesPdf(pages, stream('', 'BT /F1 12 Tf <00010002> Tj ET'), [
		'<< /Type /Font /Subtype /Type0 /BaseFont /T /Encoding /Identity-H /DescendantFonts [6 0 R] /ToUnicode 7 0 R >>',
		`<< /Type /Font /Subtype /CIDFontType2 /BaseFont /T /DW 1000 /W [${widths}] >>`,
		stream('', toUnicode),
	]);
}

/** A PDF of `pages` distinct pages that all read one content stream of `repeats` times `unit`. */
export function sharedContentPdf(pages: number, unit: string, repeats: number): Uint8Array {
	return sharedPagesPdf(pages, stream('', unit.repeat(repeats)), ['<< >>', '<< >>', '<< >>']);
}

/**
 * A page that draws form 6 `draws` times; the form is `padding` bytes of spaces and one rectangle.
 * Spaces cost bytes but no tokens.
 */
export function paddedFormPdf(draws: number, padding: number): Uint8Array {
	return buildPdf([
		'<< /Type /Catalog /Pages 2 0 R >>',
		'<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
		'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /XObject << /F0 6 0 R >> >> >>',
		stream('', '/F0 Do '.repeat(draws)),
		'<< >>',
		stream(
			'/Type /XObject /Subtype /Form /BBox [0 0 100 100]',
			`${' '.repeat(padding)}0 0 10 10 re f`,
		),
	]);
}
