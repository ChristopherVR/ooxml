// A picture stored in an RTF body (`\pict`) as an `<img>` with a `data:` URL. PNG, JPEG, GIF, BMP, EMF and WMF
// are kept, and a metafile that is not drawn later is described by the note that stands for any
// other picture; none is dropped without one.

import { encodeBase64 } from '../digest/base64';
import { rtfPictureData } from '../docx/load/rtf-picture-data';
import { control, type RtfGroup } from '../docx/load/rtf-syntax';

/** Largest picture kept, and all kept in one body. */
const MAX_PICTURE = 8 * 1024 * 1024;
const MAX_PICTURES = 24 * 1024 * 1024;

/** `at` is where the bytes stand, the start by default. */
const SIGNATURES: readonly [type: string, bytes: readonly number[], at?: number][] = [
	['png', [0x89, 0x50, 0x4e, 0x47]],
	['jpeg', [0xff, 0xd8, 0xff]],
	['gif', [0x47, 0x49, 0x46, 0x38]],
	['bmp', [0x42, 0x4d]],
	['x-emf', [0x20, 0x45, 0x4d, 0x46], 40],
	['x-wmf', [0xd7, 0xcd, 0xc6, 0x9a]],
	['x-wmf', [1, 0, 9, 0]],
	['x-wmf', [2, 0, 9, 0]],
];

const NOTE = 'A picture that cannot be shown';

/** Base64 in pieces: one string grown by characters keeps many times its size in memory. */
export function encodeBase64Pieces(bytes: Uint8Array): string {
	const pieces: string[] = [];
	for (let at = 0; at < bytes.length; at += 49_152)
		pieces.push(encodeBase64(bytes.subarray(at, at + 49_152)));
	return pieces.join('');
}

export class RtfPictures {
	#total = 0;
	/** How many pictures only a note stands for. */
	omitted = 0;
	/** A supported file as an `<img>` described by `name`, or `undefined` for any other or one too large. */
	image(bytes: Uint8Array, name?: string, css = ''): string | undefined {
		const type = SIGNATURES.find(([, start, from = 0]) =>
			start.every((byte, at) => bytes[from + at] === byte),
		)?.[0];
		if (!type || bytes.length > MAX_PICTURE || this.#total + bytes.length > MAX_PICTURES)
			return undefined;
		this.#total += bytes.length;
		// Only the PDF export draws a metafile. Where it is not drawn, this text stands for it.
		const alt = name ?? (type.startsWith('x-') ? NOTE : 'Picture');
		return `<img src="data:image/${type};base64,${encodeBase64Pieces(bytes)}" alt="${alt}"${css && ` style="${css}"`}>`;
	}
	/** The picture of a `\pict` group at its size on the page. */
	read(group: RtfGroup): string {
		const size = (axis: 'w' | 'h') => {
			const goal = control(group, `pic${axis}goal`) ?? 0;
			const scale = control(group, `picscale${axis === 'w' ? 'x' : 'y'}`) ?? 100;
			const twips = goal * (scale > 0 ? scale / 100 : 1);
			return twips > 0 && twips <= 31_680
				? `${axis === 'w' ? 'width' : 'height'}:${Math.round(twips / 2) / 10}pt`
				: '';
		};
		let html: string | undefined;
		try {
			const bytes = rtfPictureData(group, MAX_PICTURE);
			html =
				bytes && this.image(bytes, undefined, [size('w'), size('h')].filter(Boolean).join(';'));
		} catch {
			// Too large.
		}
		if (html) return html;
		this.omitted++;
		return `<i>[${NOTE}]</i>`;
	}
}
