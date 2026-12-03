import { zlibSync } from 'fflate';
import { buildPdf, stream } from './build';
import { onePagePdf } from './hostile-pdf';

/** A JPEG header (start of image, then a frame) for `side` by `side` pixels with 3 components. */
function jpegHeader(side: number): Uint8Array {
	const hi = side >> 8;
	const lo = side & 0xff;
	return Uint8Array.from([
		0xff,
		0xd8,
		0xff,
		0xc0,
		0,
		17,
		8,
		hi,
		lo,
		hi,
		lo,
		3,
		1,
		0x11,
		0,
		2,
		0x11,
		0,
		3,
		0x11,
		0,
	]);
}

/** The data of a JPEG that is `bytes` long once inflated: a valid header and then zeros. */
const jpegBomb = (side: number, bytes: number) => {
	const data = new Uint8Array(bytes);
	data.set(jpegHeader(side));
	return data;
};

const latin1 = (text: string) => Uint8Array.from(text, (char) => char.charCodeAt(0) & 0xff);

/** An image stream whose data is Flate coded and then DCT coded (the Flate layer is the bomb). */
function flateDctImage(data: Uint8Array): Uint8Array {
	const body = zlibSync(data);
	return Uint8Array.from([
		...latin1(
			`<< /Type /XObject /Subtype /Image /Width 64 /Height 64 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter [/FlateDecode /DCTDecode] /Length ${body.length} >>\nstream\n`,
		),
		...body,
		...latin1('\nendstream'),
	]);
}

/**
 * A page drawing `count` images (objects 5 and up) whose data is `/Filter [/FlateDecode
 * /DCTDecode]` and inflates to `bytes` each: a small file that holds tens of megabytes of JPEG.
 */
export function flateJpegBombsPdf(count: number, bytes: number): Uint8Array {
	const names = Array.from({ length: count }, (_, k) => `/I${k} ${5 + k} 0 R`).join(' ');
	const image = flateDctImage(jpegBomb(64, bytes));
	return onePagePdf(
		Array.from({ length: count }, (_, k) => `q 100 0 0 100 0 0 cm /I${k} Do Q `).join(''),
		`/XObject << ${names} >>`,
		Array.from({ length: count }, () => image),
	);
}

/** A PDF of `pages` pages that share one content stream drawing one `side` square gray image. */
export function sharedImagePagesPdf(pages: number, side: number): Uint8Array {
	const kids = Array.from({ length: pages }, (_, k) => `${6 + k} 0 R`);
	return buildPdf([
		'<< /Type /Catalog /Pages 2 0 R >>',
		`<< /Type /Pages /Kids [${kids.join(' ')}] /Count ${pages} >>`,
		stream('', 'q 100 0 0 100 0 0 cm /I Do Q'),
		'<< /XObject << /I 5 0 R >> >>',
		stream(
			`/Type /XObject /Subtype /Image /Width ${side} /Height ${side} /ColorSpace /DeviceGray /BitsPerComponent 8`,
			new Uint8Array(side * side),
		),
		...kids.map(
			() =>
				'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 3 0 R /Resources 4 0 R >>',
		),
	]);
}

/** `count` shadings (objects 7 and up) that all share the 256-piece function 6, which lists itself. */
export function sharedFunctionShadingsPdf(count: number): Uint8Array {
	const pieces = 256;
	const bounds = Array.from({ length: pieces - 1 }, (_, k) => (k + 1) / pieces).join(' ');
	const names = Array.from({ length: count }, (_, k) => `/S${k} ${7 + k} 0 R`).join(' ');
	return onePagePdf(
		Array.from({ length: count }, (_, k) => `/S${k} sh `).join(''),
		`/Shading << ${names} >>`,
		[
			'<< >>',
			`<< /FunctionType 3 /Domain [0 1] /Bounds [${bounds}] /Encode [${'0 1 '.repeat(pieces)}] /Functions [${'6 0 R '.repeat(pieces)}] >>`,
			...Array.from(
				{ length: count },
				() => '<< /ShadingType 2 /ColorSpace /DeviceRGB /Coords [0 0 1 1] /Function 6 0 R >>',
			),
		],
	);
}

/**
 * One shading whose 256-piece stitching function, and the leaf functions it names, all point their
 * Domain, C0 and C1 at one array (object 7) of `length` numbers.
 */
export function hugeArrayShadingPdf(length: number): Uint8Array {
	const pieces = 256;
	const bounds = Array.from({ length: pieces - 1 }, (_, k) => (k + 1) / pieces).join(' ');
	return onePagePdf('/S1 sh', '/Shading << /S1 5 0 R >>', [
		'<< /ShadingType 2 /ColorSpace /DeviceRGB /Coords [0 0 1 1] /Function 6 0 R >>',
		`<< /FunctionType 3 /Domain 7 0 R /Bounds [${bounds}] /Encode [${'0 1 '.repeat(pieces)}] /Functions [${'8 0 R '.repeat(pieces)}] >>`,
		`[${'0.5 '.repeat(length)}]`,
		'<< /FunctionType 2 /Domain 7 0 R /C0 7 0 R /C1 7 0 R /N 1 >>',
	]);
}
