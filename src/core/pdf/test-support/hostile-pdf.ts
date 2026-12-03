import { buildPdf, stream } from './build';

/** A one-page PDF drawing `content` with `resources` and the objects numbered from 5. */
export function onePagePdf(
	content: string | Uint8Array,
	resources: string,
	objects: (string | Uint8Array)[] = [],
): Uint8Array {
	return buildPdf([
		'<< /Type /Catalog /Pages 2 0 R >>',
		'<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
		`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << ${resources} >> >>`,
		typeof content === 'string' ? stream('', content) : content,
		...objects,
	]);
}

/** A page whose shading (object 5) has a stitching function (6) that lists itself twice. */
export function cyclicFunctionPdf(): Uint8Array {
	return onePagePdf('/S1 sh', '/Shading << /S1 5 0 R >>', [
		'<< /ShadingType 2 /ColorSpace /DeviceRGB /Coords [0 0 1 1] /Function 6 0 R >>',
		'<< /FunctionType 3 /Domain [0 1] /Bounds [0.5] /Encode [0 1 0 1] /Functions [6 0 R 6 0 R] >>',
	]);
}

/** A page whose axial shading has a stitching function of `pieces` pieces. */
export function manyStopsPdf(pieces: number): Uint8Array {
	const bounds = Array.from({ length: pieces - 1 }, (_, k) => (k + 1) / pieces).join(' ');
	const encode = '0 1 '.repeat(pieces);
	const functions = '7 0 R '.repeat(pieces);
	return onePagePdf('/S1 sh', '/Shading << /S1 5 0 R >>', [
		'<< /ShadingType 2 /ColorSpace /DeviceRGB /Coords [0 0 1 1] /Function 6 0 R >>',
		`<< /FunctionType 3 /Domain [0 1] /Bounds [${bounds}] /Encode [${encode}] /Functions [${functions}] >>`,
		'<< /FunctionType 2 /Domain [0 1] /C0 [0 0 0] /C1 [1 1 1] /N 1 >>',
	]);
}

/** A page that sets a tiling pattern of `padding` blank bytes `uses` times and fills with it. */
export function paddedPatternPdf(uses: number, padding: number): Uint8Array {
	return onePagePdf(
		`/Pattern cs ${'/P1 scn 0 0 10 10 re f '.repeat(uses)}`,
		'/Pattern << /P1 5 0 R >>',
		[
			stream(
				'/Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << >>',
				new Uint8Array(padding).fill(32),
			),
		],
	);
}

/** A page drawing one `side` by `side` 8-bit gray image (object 5) `draws` times. */
export function repeatedImagePdf(draws: number, side: number): Uint8Array {
	return onePagePdf('q 100 0 0 100 0 0 cm /I Do Q '.repeat(draws), '/XObject << /I 5 0 R >>', [
		stream(
			`/Type /XObject /Subtype /Image /Width ${side} /Height ${side} /ColorSpace /DeviceGray /BitsPerComponent 8`,
			new Uint8Array(side * side),
		),
	]);
}

/** A page drawing `count` distinct images of `side` by `side` pixels (objects 5 and up). */
export function distinctImagesPdf(count: number, side: number): Uint8Array {
	const data = new Uint8Array(side * side);
	const names = Array.from({ length: count }, (_, k) => `/I${k} ${5 + k} 0 R`).join(' ');
	return onePagePdf(
		Array.from({ length: count }, (_, k) => `q 100 0 0 100 0 0 cm /I${k} Do Q `).join(''),
		`/XObject << ${names} >>`,
		Array.from({ length: count }, () =>
			stream(
				`/Type /XObject /Subtype /Image /Width ${side} /Height ${side} /ColorSpace /DeviceGray /BitsPerComponent 8`,
				data,
			),
		),
	);
}

const latin1 = (text: string) => Uint8Array.from(text, (char) => char.charCodeAt(0) & 0xff);

/**
 * An LZW stream (12 bit codes once the table fills) of `codes` literal zero codes that never
 * clears its table: a decoder that keeps adding entries past 4096 builds one per code.
 */
export function lzwNoClearBytes(codes: number): Uint8Array {
	const out = new Uint8Array(Math.ceil((codes * 12) / 8) + 16);
	let bit = 0;
	let width = 9;
	let table = 258;
	const emit = (code: number, length: number) => {
		for (let i = length - 1; i >= 0; i--) {
			if ((code >> i) & 1) out[bit >> 3]! |= 0x80 >> (bit & 7);
			bit++;
		}
	};
	emit(256, 9);
	for (let k = 0; k < codes; k++) {
		emit(0, width);
		if (k > 0) table++;
		if (table + 1 >= 1 << width && width < 12) width++;
	}
	emit(257, width);
	return out.subarray(0, (bit + 7) >> 3);
}

/** A page whose content stream is LZW data `body`. */
export function lzwContentPdf(body: Uint8Array): Uint8Array {
	return onePagePdf(
		new Uint8Array([
			...latin1(`<< /Filter /LZWDecode /Length ${body.length} >>\nstream\n`),
			...body,
			...latin1('\nendstream'),
		]),
		'',
	);
}

/** A page that shows `count` one-letter strings in a standard font, one operator each. */
export function manyTinyTextPdf(count: number): Uint8Array {
	return onePagePdf(
		`BT /F1 1 Tf ${'(a) Tj '.repeat(count)}ET`,
		'/Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >>',
	);
}
