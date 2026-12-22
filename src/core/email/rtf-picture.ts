// A picture stored in an RTF body (`\pict`) as an `<img>` with a `data:` URL. PNG and JPEG are kept;
// a metafile or bitmap is replaced by a note in the text, never dropped without one.

import { encodeBase64 } from '../digest/base64';
import { control, rtfBinaryData, type RtfGroup } from '../docx/load/rtf-syntax';

/** Largest picture kept, and all kept in one body. */
const MAX_PICTURE = 8 * 1024 * 1024;
const MAX_PICTURES = 24 * 1024 * 1024;

const SIGNATURES: readonly [type: string, bytes: readonly number[]][] = [
	['png', [0x89, 0x50, 0x4e, 0x47]],
	['jpeg', [0xff, 0xd8, 0xff]],
	['gif', [0x47, 0x49, 0x46, 0x38]],
];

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
	/** A PNG, JPEG or GIF file as an `<img>` described by `alt` (as markup), or `undefined` for any other or one too large. */
	image(bytes: Uint8Array, alt: string, css = ''): string | undefined {
		const type = SIGNATURES.find(([, start]) => start.every((byte, at) => bytes[at] === byte))?.[0];
		if (!type || bytes.length > MAX_PICTURE || this.#total + bytes.length > MAX_PICTURES)
			return undefined;
		this.#total += bytes.length;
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
			const bytes = rtfBinaryData(group, MAX_PICTURE);
			html =
				bytes && this.image(bytes, 'Picture', [size('w'), size('h')].filter(Boolean).join(';'));
		} catch {
			// Too large.
		}
		if (html) return html;
		this.omitted++;
		return '<i>[A picture that cannot be shown]</i>';
	}
}
