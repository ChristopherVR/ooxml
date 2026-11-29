/**
 * The host's `fonts` for the edit worker, so the `TEXTWIDTH` and `TEXTHEIGHT` an edit computes
 * use the faces the page draws with. A worker has its own `FontFaceSet` and sees none of the
 * page's faces, so each edit request carries them (the worker lives for one edit, so a change of
 * the option reaches the next edit and nothing has to be removed):
 *
 * - byte and URL entries go as they are, and the worker registers them in its own set
 *   (`createHostFonts` over `self.fonts`), where its OffscreenCanvas measures with them;
 * - a `FontFace` cannot be posted (it is not cloneable) and its bytes cannot be read back, so the
 *   page measures it: each code point's unkerned advance in each style, and the width of each run
 *   of shaped letters (Arabic, Indic, ...), at the reference size the worker's measurer uses
 *   (`fonts/reference-measure`). The worker adds those advances up, which is what Visio's
 *   TEXTWIDTH does. The request carries printable ASCII, Latin-1, Latin
 *   Extended-A, common punctuation and every character the edit itself carries; for any other
 *   character the drawing's text needs (saved text, fields, formula results), the worker asks the
 *   page ({@link topUpAdvances}) and runs the edit again (`runMeasured` in `text-measurer.ts`).
 *
 * Loaded on first use, so an editor without host fonts never downloads it.
 *
 * @module visio/worker-fonts
 */
import type { VisioEdit } from 'ooxml-core/visio';
import type { PdfFontFile } from 'ooxml-core/pdf/write';
import { isFontFace, keyOf, type FontUrlSource, type HostFont } from '../fonts/host-font-keys';
import { createReferenceTextMeasurer } from '../fonts/reference-measure';
import { isShapedRun, MAX_TOP_UP, measureFont } from './text-measurer';

/** One family and style's advances, per px of font size, by character. */
export interface FaceAdvances {
	family: string;
	bold: boolean;
	italic: boolean;
	widths: Record<string, number>;
}

/** What an edit request carries for the host's fonts. */
export interface WorkerFonts {
	/** Byte and URL entries, registered in the worker's own set. */
	files: (PdfFontFile | FontUrlSource)[];
	/** The advances the page measured for its `FontFace` entries. */
	advances: FaceAdvances[];
}

/** At most this many characters are measured per family and style at once. */
const MAX_CHARACTERS = MAX_TOP_UP;
/** A run of shaped letters (`measuredUnits`) longer than this is not measured by the page. */
const MAX_RUN = 256;

const range = (from: number, to: number) =>
	Array.from({ length: to - from + 1 }, (_, index) => String.fromCodePoint(from + index));
/** The characters measured for every `FontFace` family. */
const REPERTOIRE = [
	...range(0x20, 0x7e),
	...range(0xa0, 0x17f),
	...range(0x2010, 0x2027),
	...range(0x2030, 0x203a),
	'\u20ac',
	'\u2122',
];

/** A family as `FontFace.family` may report it, without the quotes. */
const familyOf = (face: FontFace) =>
	face.family
		.trim()
		.replace(/^(["'])(.*)\1$/su, '$2')
		.trim();

/**
 * The advances of the loaded `faces` of `doc`'s set for `characters` (one code point each, or a
 * whole run of shaped letters, which Visio measures as one piece), in every style. Empty without
 * a canvas.
 */
export function measureFaceAdvances(
	faces: readonly FontFace[],
	characters: Iterable<string>,
	doc: Document,
): FaceAdvances[] {
	const families = [
		...new Set(
			faces
				.filter((face) => face.status === 'loaded' && (doc.fonts?.has(face) ?? false))
				.map(familyOf)
				.filter((family) => family && !/["\\]/u.test(family)),
		),
	];
	const context = families.length ? doc.createElement('canvas').getContext('2d') : null;
	if (!context) return [];
	const reference = createReferenceTextMeasurer(context);
	const measured = [...new Set(characters)]
		.filter(
			(char) =>
				char >= ' ' &&
				([...char].length === 1 || ([...char].length <= MAX_RUN && isShapedRun(char))),
		)
		.slice(0, MAX_CHARACTERS);
	const out: FaceAdvances[] = [];
	for (const family of families)
		for (const bold of [false, true])
			for (const italic of [false, true]) {
				const widths: Record<string, number> = {};
				for (const char of measured) {
					const width = reference.widthPerPx(
						char,
						(px) => measureFont(family, bold, italic, undefined, px),
						{ kerning: 'none' },
					);
					if (Number.isFinite(width)) widths[char] = width;
				}
				out.push({ family, bold, italic, widths });
			}
	return out;
}

/**
 * The advances of the host's `FontFace` entries for the characters the worker asked for (`needs`
 * is the worker's message, checked here), so it can run the edit again with them.
 */
export function topUpAdvances(
	fonts: readonly HostFont[],
	needs: unknown,
	doc: Document | undefined,
): FaceAdvances[] {
	if (!doc || !Array.isArray(needs) || needs.length > MAX_TOP_UP) return [];
	const characters = needs.filter((char): char is string => typeof char === 'string');
	return measureFaceAdvances(fonts.filter(isFontFace), characters, doc);
}

/** The request's fonts for `fonts`, or `undefined` when there is nothing to send. */
export function workerFonts(
	fonts: readonly HostFont[],
	edits: readonly VisioEdit[],
	doc: Document | undefined,
): WorkerFonts | undefined {
	const files: (PdfFontFile | FontUrlSource)[] = [];
	const faces: FontFace[] = [];
	for (const font of fonts) {
		if (!font) continue;
		if (isFontFace(font)) faces.push(font);
		else if (keyOf(font) !== null)
			// A right-sized copy, so only the file is cloned, never a larger buffer it is a view of.
			files.push('data' in font ? { ...font, data: font.data.slice() } : { ...font });
	}
	const advances =
		faces.length && doc
			? measureFaceAdvances(faces, [...REPERTOIRE, ...JSON.stringify(edits)], doc)
			: [];
	return files.length || advances.length ? { files, advances } : undefined;
}
