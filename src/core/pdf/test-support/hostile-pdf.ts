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
