import { setVisioTextMeasurer, type VisioTextMeasurer } from 'ooxml-core/visio';
import { createReferenceTextMeasurer } from '../fonts/reference-measure';
import type { FaceAdvances } from './worker-fonts';

/** The part of a 2D canvas context that measuring needs; a worker's OffscreenCanvas has it too. */
export interface MeasureContext {
	font: string;
	fontKerning?: string;
	measureText(text: string): { width: number };
}

/** The size the availability probe compares families at. */
const PROBE_PX = 1000;
const PROBE = 'mmmmmmmmmmlliWW@#0123456789';
const GENERIC = ['monospace', 'serif'] as const;

/** The CSS font shorthand the measurer (and the page's advance tables) measure a style with. */
export const measureFont = (
	family: string,
	bold: boolean,
	italic: boolean,
	fallback?: string,
	px = PROBE_PX,
) =>
	`${italic ? 'italic ' : ''}${bold ? 'bold ' : ''}${px}px ${JSON.stringify(family)}${fallback ? `, ${fallback}` : ''}`;

const advanceKey = (family: string, bold: boolean, italic: boolean) =>
	`${family.toLowerCase()}|${bold ? 1 : 0}|${italic ? 1 : 0}`;

/**
 * The scripts whose letters change shape and advance with their neighbours: Arabic, Syriac and
 * Thaana (joining forms, the lam-alef ligature), the Indic scripts and Thai and Lao (conjuncts,
 * reordered vowels), Tibetan, Myanmar and Khmer. Visio shapes these (recorded with Visio 16 for
 * Arabic in four fonts and Devanagari: `TEXTWIDTH` equals the shaped width of the whole run, not
 * the sum of its code points' own advances), so a run of them is measured whole.
 */
const SHAPED = '\u0600-\u07ff\u0900-\u109f\u1780-\u17ff\ufb50-\ufdff\ufe70-\ufeff';
/** A run of shaped letters, with the spaces and joiners between them. */
const SHAPED_RUN = new RegExp(`[${SHAPED}](?:[${SHAPED}\u200c\u200d]|[ ]+(?=[${SHAPED}]))*`, 'gu');
const hasShaped = (text: string) => new RegExp(`[${SHAPED}]`, 'u').test(text);

/** Whether `unit` is one run of shaped letters ({@link measuredUnits} pieces of several code points). */
export const isShapedRun = (unit: string) =>
	new RegExp('^(?:' + SHAPED_RUN.source + ')' + String.fromCharCode(36), 'u').test(unit);

/** What is measured separately: each code point, but a run of shaped letters as one piece. */
function measuredUnits(text: string): string[] {
	if (!hasShaped(text)) return [...text];
	const units: string[] = [];
	let end = 0;
	for (const run of text.matchAll(SHAPED_RUN)) {
		units.push(...text.slice(end, run.index), run[0]);
		end = run.index + run[0].length;
	}
	units.push(...text.slice(end));
	return units;
}

/** An advance for a character the page has not measured yet, while the worker finds them all. */
const PROVISIONAL = 0.5;

/** The browser measurer, with the page's advances for host `FontFace` families. */
export interface BrowserTextMeasurer extends VisioTextMeasurer {
	/** Characters in a `FontFace` family that no advance covered, since this was last cleared. */
	readonly missing: Set<string>;
	/**
	 * While set, a character in {@link missing} measures {@link PROVISIONAL} em instead of making
	 * the text unmeasurable, so one pass of an edit finds every character it needs.
	 */
	provisional: boolean;
	/** More of the page's advances (`worker-fonts.ts`). */
	add(advances: readonly FaceAdvances[]): void;
}

/**
 * Measures text with the browser's fonts for what the core's own tables do not cover (other
 * families, italics, non-ASCII text). Visio's TEXTWIDTH adds up each code point's own advance
 * (recorded with Visio 16 through its COM automation: no kerning, no ligatures, a combining mark
 * adds its own advance, usually none, and a character outside the BMP one advance), so the text is
 * measured one code point at a time, except a run of shaped letters (Arabic, Indic, ...), which
 * Visio shapes and which is measured whole, at the shared reference size and scaled
 * (fonts/reference-measure), where hinting and the browser's size rounding no longer show.
 *
 * A canvas silently draws a missing font with a fallback, which would measure a wrong size: a
 * family counts as installed only when it measures differently from both generic fallbacks, and
 * anything else is reported as not measurable. The core maps `Char.Case`, small caps, superscript and
 * subscript to what is drawn before it asks.
 *
 * `advances` are per-character advances the page measured for a host `FontFace` the worker
 * cannot load itself (`worker-fonts.ts`). A family they cover is measured only with them, never
 * the canvas (which cannot see the page's face); a character they lack is noted in `missing`.
 */
export function createCanvasTextMeasurer(
	context: MeasureContext | null,
	advances: readonly FaceAdvances[] = [],
): BrowserTextMeasurer {
	const installed = new Map<string, boolean>();
	const tables = new Map<string, Map<string, number>>();
	const families = new Set<string>();
	const measured = new Map<string, Map<string, number>>();
	const reference = context ? createReferenceTextMeasurer(context) : undefined;
	const width = (font: string, text: string) => {
		context!.font = font;
		if ('fontKerning' in context!) context!.fontKerning = 'none';
		return context!.measureText(text).width;
	};
	const available = (family: string): boolean => {
		const key = family.toLowerCase();
		const known = installed.get(key);
		if (known !== undefined) return known;
		const result =
			!/["\\]/.test(family) &&
			GENERIC.some(
				(generic) =>
					width(measureFont(family, false, false, generic), PROBE) !==
					width(`${PROBE_PX}px ${generic}`, PROBE),
			) &&
			// Measuring the same in front of both fallbacks: the family itself drew the text.
			width(measureFont(family, false, false, 'monospace'), PROBE) ===
				width(measureFont(family, false, false, 'serif'), PROBE);
		installed.set(key, result);
		return result;
	};
	const measurer: BrowserTextMeasurer = {
		tolerance: 0.01,
		missing: new Set(),
		provisional: false,
		add(more) {
			for (const table of more) {
				const key = advanceKey(table.family, table.bold, table.italic);
				const widths = tables.get(key) ?? new Map<string, number>();
				for (const [char, advance] of Object.entries(table.widths))
					if (Number.isFinite(advance)) widths.set(char, advance);
				tables.set(key, widths);
				families.add(table.family.toLowerCase());
			}
		},
		width(text, style) {
			const { fontFamily: family, bold, italic } = style;
			const key = advanceKey(family, bold, italic);
			const hosted = families.has(family.toLowerCase());
			if (!hosted && (!reference || !available(family))) return undefined;
			// The page's advances for a host face; for another family, what the canvas measured.
			const store = hosted ? tables : measured;
			let widths = store.get(key);
			if (!widths) store.set(key, (widths = new Map()));
			let sum = 0;
			let complete = true;
			for (const char of measuredUnits(text)) {
				let advance = widths.get(char);
				if (advance === undefined && reference && !hosted) {
					advance = reference.widthPerPx(
						char,
						(px) => measureFont(family, bold, italic, undefined, px),
						{ kerning: 'none' },
					);
					widths.set(char, advance);
				}
				if (advance === undefined) {
					measurer.missing.add(char);
					complete = false;
					advance = PROVISIONAL;
				}
				sum += advance;
			}
			if ((!complete && !measurer.provisional) || !Number.isFinite(sum)) return undefined;
			return (
				sum * style.fontSize * (style.fontScale ?? 1) +
				(style.letterSpacing ?? 0) * Array.from(text).length
			);
		},
	};
	measurer.add(advances);
	return measurer;
}

/** At most this many characters are asked of the page at once. */
export const MAX_TOP_UP = 4096;
/** How many times an edit asks the page for more advances before it settles. */
const TOP_UPS = 2;

/**
 * Runs an edit (`run`) with `measurer`, asking the page (`ask`) for the advances of the
 * characters in host `FontFace` families that it lacked, and running the edit again with them.
 * The first passes measure unknown characters provisionally, so each finds every character it
 * needs; the last pass, and any pass that lacked nothing, is the result. A character the page
 * cannot measure is not asked again and leaves its text unmeasured (the saved size stays).
 */
export async function runMeasured<T>(
	run: () => Promise<T>,
	measurer: BrowserTextMeasurer | undefined,
	ask: (characters: string[]) => Promise<readonly FaceAdvances[]>,
): Promise<T> {
	if (!measurer) return run();
	const asked = new Set<string>();
	let final = false;
	for (let round = 1; ; round++) {
		measurer.missing.clear();
		measurer.provisional = !final;
		const result = await run();
		if (final || !measurer.missing.size) return result;
		const needs = [...measurer.missing].filter((char) => !asked.has(char)).slice(0, MAX_TOP_UP);
		for (const char of needs) asked.add(char);
		const found = needs.length ? await ask(needs) : [];
		measurer.add(found);
		// Nothing more to ask, or the page measured none of it: the next pass is the result.
		final = round >= TOP_UPS || !found.some((table) => Object.keys(table.widths).length);
	}
}

/**
 * Give the core a browser measurer where a canvas exists (the page, or a worker with
 * OffscreenCanvas), with the page's `advances` for host `FontFace`s (see
 * {@link createCanvasTextMeasurer}), which need no canvas. Without either the core measures only
 * what its own tables cover.
 */
export function installBrowserTextMeasurer(
	advances: readonly FaceAdvances[] = [],
): BrowserTextMeasurer | undefined {
	let context: MeasureContext | null = null;
	try {
		if (typeof OffscreenCanvas !== 'undefined')
			context = new OffscreenCanvas(1, 1).getContext('2d') as MeasureContext | null;
		else if (typeof document !== 'undefined')
			context = document.createElement('canvas').getContext('2d');
	} catch {
		context = null;
	}
	if (!context && !advances.length) return undefined;
	const measurer = createCanvasTextMeasurer(context, advances);
	setVisioTextMeasurer(measurer);
	return measurer;
}
