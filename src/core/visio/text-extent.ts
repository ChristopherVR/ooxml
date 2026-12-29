import { designTextWidthEm } from '../text/font-metrics/advance-width';
import type { VisioText, VisioTextRun } from './model';
import { visioParagraphInsets } from './paragraph-insets';
import { layoutVisioText } from './text-block';
import { visioCasedPieces } from './text-case';

/** What a measurer is told about a run. Sizes are inches, as in the model. */
export type VisioTextMeasureStyle = Pick<
	VisioTextRun,
	| 'fontFamily'
	| 'fontSize'
	| 'bold'
	| 'italic'
	| 'letterSpacing'
	| 'fontScale'
	| 'position'
	| 'positionSize'
	| 'textCase'
>;

/**
 * Measures one piece of text in one style. `width` returns inches, or `undefined` when it cannot
 * measure that style or those characters reliably. `tolerance` is the relative error to expect:
 * a line that fits or overflows by less than that is not decided, and the caller keeps the size
 * the drawing was saved with instead of writing a doubtful one.
 */
export interface VisioTextMeasurer {
	width(text: string, style: VisioTextMeasureStyle): number | undefined;
	tolerance: number;
}

/**
 * The DOM-free default: the fonts' own advance widths, which is what Visio's TEXTWIDTH adds up
 * (no hinting, no kerning). It measures printable ASCII in the upright regular and bold faces of
 * the recorded families (Calibri, Calibri Light, Arial, Segoe UI, Times New Roman) and nothing else.
 */
export const designTextMeasurer: VisioTextMeasurer = {
	tolerance: 0.0005,
	width(text, style) {
		if (style.italic || style.position || style.textCase) return undefined;
		const em = designTextWidthEm(text, style.fontFamily, style.bold);
		return em === undefined
			? undefined
			: em * style.fontSize * (style.fontScale ?? 1) + (style.letterSpacing ?? 0) * text.length;
	},
};

let installed: VisioTextMeasurer | undefined;
/**
 * A measurer for what the default cannot measure (other fonts, italics, non-ASCII text): a UI
 * installs one that asks the browser. The default is always tried first because it is exact.
 */
export function setVisioTextMeasurer(measurer: VisioTextMeasurer | undefined): void {
	installed = measurer;
}

interface Measured {
	width: number;
	tolerance: number;
}
/**
 * Text in its `Char.Case` is measured as it is drawn, and so are superscript and subscript where
 * their size is known, which Visio takes from the font (0.65 in Arial, two thirds in Calibri).
 */
function measure(text: string, style: VisioTextMeasureStyle): Measured | undefined {
	if (style.position) {
		const { position: _, positionSize, ...plain } = style;
		return positionSize
			? measure(text, { ...plain, fontSize: style.fontSize * positionSize })
			: undefined;
	}
	if (style.textCase) {
		const { textCase: _, ...plain } = style;
		const total: Measured = { width: 0, tolerance: 0 };
		for (const piece of visioCasedPieces(text, style)) {
			const part = measure(piece.text, { ...plain, fontSize: style.fontSize * piece.scale });
			if (!part) return undefined;
			total.width += part.width;
			total.tolerance = Math.max(total.tolerance, part.tolerance);
		}
		return total;
	}
	for (const measurer of installed ? [designTextMeasurer, installed] : [designTextMeasurer]) {
		const width = measurer.width(text, style);
		if (width !== undefined && Number.isFinite(width) && width >= 0)
			return { width, tolerance: measurer.tolerance };
	}
	return undefined;
}

const MAX_CHARACTERS = 20_000;

/** Thrown out of a layout that cannot be decided: unmeasured text, or a break too close to call. */
class Undecided extends Error {}

export interface VisioTextExtents {
	/** `TEXTWIDTH(TheText)`, or the widest line when wrapped at `maximum`. */
	width(maximum?: number): number | undefined;
	/** `TEXTHEIGHT(TheText, width)`. */
	height(width: number): number | undefined;
}

/**
 * What Visio's TEXTWIDTH and TEXTHEIGHT return for a shape's text, in inches, as recorded from
 * Visio 16 (`scripts/office/visio/record-visio-text-extent.ps1`): the lines are those the drawing is painted with
 * (`layoutVisioText`), both results include the text block margins, and TEXTWIDTH adds the
 * advance of one space (the paragraph mark) to each line. A right-to-left paragraph
 * (`Para.Flags` 1) measures and wraps exactly as a left-to-right one with the same text
 * (`scripts/office/visio/record-visio-text-shaping.ps1`). Either result is `undefined` when the text has
 * something this layout does not reproduce (bullets, unmeasured fonts) or when a line
 * break is too close to call.
 */
export function visioTextExtents(text: VisioText): VisioTextExtents {
	const decided = <T>(compute: () => T): T | undefined => {
		if (text.plainText.length > MAX_CHARACTERS || text.paragraphs?.some(({ bullet }) => bullet))
			return undefined;
		try {
			return compute();
		} catch (error) {
			if (error instanceof Undecided) return undefined;
			throw error;
		}
	};
	const measured = (value: string, style: VisioTextMeasureStyle): Measured => {
		const result = measure(value, style);
		if (!result) throw new Undecided();
		return result;
	};
	const layout = (width: number) => {
		let tolerance = 0;
		return layoutVisioText(
			{ ...text, width },
			{
				measure(value, run) {
					const result = measured(value, run);
					tolerance = Math.max(tolerance, result.tolerance);
					return result.width;
				},
				fits(reach, room) {
					if (Number.isFinite(room) && Math.abs(reach - room) <= tolerance * room)
						throw new Undecided();
					return reach <= room;
				},
			},
		);
	};
	return {
		width: (maximum = Infinity) =>
			decided(() => {
				const { lines } = layout(maximum);
				let widest = -Infinity;
				for (const line of lines) {
					const { endInset } = visioParagraphInsets(text.margins, line.paragraph, maximum);
					const mark = measured(' ', line.mark).width;
					const reach = line.start + line.width + (line.last ? line.hanging : 0) + mark;
					widest = Math.max(widest, reach + endInset);
				}
				// Visio returns a length even when negative margins exceed the widest line.
				return lines.length ? Math.abs(widest) : 0;
			}),
		height: (width) =>
			Number.isFinite(width) && width > text.margins.left + text.margins.right
				? decided(() => text.margins.top + layout(width).height + text.margins.bottom)
				: undefined,
	};
}
