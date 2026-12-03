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

/**
 * A PDF of `pages` pages. Each page draws `draws` times one image chosen by `imageFor(page)`
 * (an index into `images`, a list of complete image objects).
 */
function imagePagesPdf(
	pages: number,
	images: Uint8Array[],
	imageFor: (page: number) => number,
	draws: number,
): Uint8Array {
	const first = 5 + images.length;
	const kids = Array.from({ length: pages }, (_, k) => `${first + k} 0 R`);
	const content = stream('', 'q 100 0 0 100 0 0 cm /I Do Q '.repeat(draws));
	const objects: (string | Uint8Array)[] = [
		'<< /Type /Catalog /Pages 2 0 R >>',
		`<< /Type /Pages /Kids [${kids.join(' ')}] /Count ${pages} >>`,
		content,
		'<< >>',
		...images,
	];
	for (let k = 0; k < pages; k++) {
		objects.push(
			`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 3 0 R /Resources << /XObject << /I ${5 + imageFor(k)} 0 R >> >> >>`,
		);
	}
	return buildPdf(objects);
}

/** `pages` pages that each draw `draws` times one Flate coded JPEG that inflates to `bytes`. */
export function sharedFlateJpegPagesPdf(pages: number, bytes: number, draws = 1): Uint8Array {
	return imagePagesPdf(pages, [flateDctImage(jpegBomb(64, bytes))], () => 0, draws);
}

/** `pages` pages that each draw their own `side` square Flate coded gray image of zeros. */
export function distinctFlateImagePagesPdf(pages: number, side: number): Uint8Array {
	const body = zlibSync(new Uint8Array(side * side));
	const image = Uint8Array.from([
		...latin1(
			`<< /Type /XObject /Subtype /Image /Width ${side} /Height ${side} /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /FlateDecode /Length ${body.length} >>\nstream\n`,
		),
		...body,
		...latin1('\nendstream'),
	]);
	return imagePagesPdf(
		pages,
		Array.from({ length: pages }, () => image),
		(k) => k,
		1,
	);
}

/**
 * Page 0 draws `big` distinct `side` square gray images and then a 4 by 4 logo (the last image);
 * page 1 draws only the logo.
 */
export function logoAfterCrowdedPagePdf(big: number, side: number): Uint8Array {
	const gray = (w: number, h: number) =>
		stream(
			`/Type /XObject /Subtype /Image /Width ${w} /Height ${h} /ColorSpace /DeviceGray /BitsPerComponent 8`,
			new Uint8Array(w * h),
		);
	const images = [...Array.from({ length: big }, () => gray(side, side)), gray(4, 4)];
	const names = images.map((_, k) => `/I${k} ${7 + k} 0 R`).join(' ');
	const draw = (k: number) => `q 100 0 0 100 0 0 cm /I${k} Do Q `;
	const logo = images.length - 1;
	return buildPdf([
		'<< /Type /Catalog /Pages 2 0 R >>',
		'<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 >>',
		`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 5 0 R /Resources << /XObject << ${names} >> >> >>`,
		`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 6 0 R /Resources << /XObject << ${names} >> >> >>`,
		stream('', images.map((_, k) => draw(k)).join('')),
		stream('', draw(logo)),
		...images,
	]);
}

/** A JPEG image object of `bytes` bytes (a valid header, then zeros). */
function jpegImage(bytes: number): Uint8Array {
	const data = jpegBomb(64, bytes);
	return Uint8Array.from([
		...latin1(
			`<< /Type /XObject /Subtype /Image /Width 64 /Height 64 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${data.length} >>\nstream\n`,
		),
		...data,
		...latin1('\nendstream'),
	]);
}

/** `pages` pages that each draw once one letterhead JPEG of `bytes` bytes (not Flate coded). */
export function sharedLetterheadPdf(pages: number, bytes: number): Uint8Array {
	return imagePagesPdf(pages, [jpegImage(bytes)], () => 0, 1);
}

/**
 * `pages` pages sharing one content stream that draws one image whose data is `/Filter [/FlateDecode
 * /DCT]` (the abbreviation) and inflates to `bytes` of a 2 component JPEG, which is refused.
 */
export function sharedAbbreviatedJpegPagesPdf(pages: number, bytes: number): Uint8Array {
	const data = jpegBomb(64, bytes);
	data[11] = 2; // two components
	const body = zlibSync(data);
	const image = Uint8Array.from([
		...latin1(
			`<< /Type /XObject /Subtype /Image /Width 64 /Height 64 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter [/FlateDecode /DCT] /Length ${body.length} >>\nstream\n`,
		),
		...body,
		...latin1('\nendstream'),
	]);
	return imagePagesPdf(pages, [image], () => 0, 1);
}

/**
 * `pages` pages that share one content stream drawing a 4 by 4 `/FlateDecode` image whose data is
 * garbage (`inline` draws it as an inline image instead) and then the text "Hello".
 */
export function corruptImagePagesPdf(pages: number, inline = false): Uint8Array {
	const kids = Array.from({ length: pages }, (_, k) => `${7 + k} 0 R`);
	const garbage = '\x01\x02\x03\x04\x05\x06\x07\x08';
	const draw = inline
		? `q 100 0 0 100 0 0 cm BI /W 4 /H 4 /CS /G /BPC 8 /F /Fl ID ${garbage} EI Q `
		: 'q 100 0 0 100 0 0 cm /I Do Q ';
	return buildPdf([
		'<< /Type /Catalog /Pages 2 0 R >>',
		`<< /Type /Pages /Kids [${kids.join(' ')}] /Count ${pages} >>`,
		stream('', `${draw}BT /F1 12 Tf 10 700 Td (Hello) Tj ET`),
		'<< /XObject << /I 5 0 R >> /Font << /F1 6 0 R >> >>',
		Uint8Array.from([
			...latin1(
				'<< /Type /XObject /Subtype /Image /Width 4 /Height 4 /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /FlateDecode /Length 8 >>\nstream\n',
			),
			...latin1(garbage),
			...latin1('\nendstream'),
		]),
		'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
		...kids.map(
			() =>
				'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 3 0 R /Resources 4 0 R >>',
		),
	]);
}

/**
 * An image object that claims `side` by `side` pixels at a sample size no reader supports (3 bits),
 * with no data to speak of. The reader charges the picture work of the claimed size before it looks
 * at the samples, so a build that charges stops at the allowance and one that does not never does,
 * and the case does no decoding at all.
 */
function unreadableImage(side: number): string {
	return `<< /Type /XObject /Subtype /Image /Width ${side} /Height ${side} /ColorSpace /DeviceGray /BitsPerComponent 3 /Length 0 >>\nstream\n\nendstream`;
}

/** `pages` pages that each draw their own unreadable `side` square image (see `unreadableImage`). */
export function unreadableImagePagesPdf(pages: number, side: number): Uint8Array {
	return imagePagesPdf(
		pages,
		Array.from({ length: pages }, () => latin1(unreadableImage(side))),
		(k) => k,
		1,
	);
}

/** One page that draws `count` distinct unreadable `side` square images (see `unreadableImage`). */
export function unreadableImagesPagePdf(count: number, side: number): Uint8Array {
	const names = Array.from({ length: count }, (_, k) => `/I${k} ${5 + k} 0 R`).join(' ');
	return onePagePdf(
		Array.from({ length: count }, (_, k) => `q 100 0 0 100 0 0 cm /I${k} Do Q `).join(''),
		`/XObject << ${names} >>`,
		Array.from({ length: count }, () => unreadableImage(side)),
	);
}
