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
 * Measures text with the browser's fonts for what the core's own tables do not cover (other
 * families, italics, non-ASCII text). Visio's TEXTWIDTH adds up unkerned, unhinted advances, so
 * kerning is turned off and the text is measured at the shared reference size and scaled
 * (fonts/reference-measure), where hinting and the browser's size rounding no longer show.
 *
 * A canvas silently draws a missing font with a fallback, which would measure a wrong size: a
 * family counts as installed only when it measures differently from both generic fallbacks, and
 * anything else is reported as not measurable. Superscript, subscript and small caps are not
 * measured either.
 *
 * `advances` are per-character advances the page measured for a host `FontFace` the worker
 * cannot load itself (`worker-fonts.ts`): a family and style they cover is measured by adding
 * them up, when they cover every character, before the canvas is asked.
 */
export function createCanvasTextMeasurer(
	context: MeasureContext | null,
	advances: readonly FaceAdvances[] = [],
): VisioTextMeasurer {
	const installed = new Map<string, boolean>();
	const tables = new Map(
		advances.map((table) => [advanceKey(table.family, table.bold, table.italic), table.widths]),
	);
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
	const tabled = (text: string, family: string, bold: boolean, italic: boolean) => {
		const widths = tables.get(advanceKey(family, bold, italic));
		if (!widths) return undefined;
		let sum = 0;
		for (const char of text) {
			const advance = widths[char];
			if (advance === undefined) return undefined;
			sum += advance;
		}
		return sum;
	};
	return {
		tolerance: 0.01,
		width(text, style) {
			if (style.position || style.textCase) return undefined;
			const measured =
				tabled(text, style.fontFamily, style.bold, style.italic) ??
				(reference && available(style.fontFamily)
					? reference.widthPerPx(
							text,
							(px) => measureFont(style.fontFamily, style.bold, style.italic, undefined, px),
							{ kerning: 'none' },
						)
					: undefined);
			if (measured === undefined || !Number.isFinite(measured)) return undefined;
			return measured * style.fontSize + (style.letterSpacing ?? 0) * Array.from(text).length;
		},
	};
}

/**
 * Give the core a browser measurer where a canvas exists (the page, or a worker with
 * OffscreenCanvas), with the page's `advances` for host `FontFace`s (see
 * {@link createCanvasTextMeasurer}), which need no canvas. Without either the core measures only
 * what its own tables cover.
 */
export function installBrowserTextMeasurer(advances: readonly FaceAdvances[] = []): boolean {
	let context: MeasureContext | null = null;
	try {
		if (typeof OffscreenCanvas !== 'undefined')
			context = new OffscreenCanvas(1, 1).getContext('2d') as MeasureContext | null;
		else if (typeof document !== 'undefined')
			context = document.createElement('canvas').getContext('2d');
	} catch {
		context = null;
	}
	if (!context && !advances.length) return false;
	setVisioTextMeasurer(createCanvasTextMeasurer(context, advances));
	return true;
}
