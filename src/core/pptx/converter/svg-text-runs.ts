import type { EquationDrawing } from '../../math/omml-svg';
import type { TextSegment } from '../core/types/text';

/** Draws an equation's OMML at a font size in pixels; `undefined` when it cannot be drawn. */
export type SvgEquationPainter = (
	equation: Record<string, unknown>,
	size: number,
	/** How far the text box shrinks its text; an equation's own size shrinks with it. */
	scale: number,
) => SvgEquationDrawing | undefined;

export interface SvgEquationDrawing extends EquationDrawing {
	/** The colour the equation's own runs give it. */
	color?: string | undefined;
}

/** A text segment with what the exporter worked out for it. The fields survive line wrapping. */
export interface SvgTextSegment extends TextSegment {
	/** The equation the segment stands for, set in the line like one wide character. */
	drawing?: SvgEquationDrawing;
	/** How far a superscript (up, negative) or subscript is moved from the baseline. */
	baselineShift?: number;
	/** Characters set one by one, each centred on its own `x`. */
	cells?: readonly { text: string; x: number; y: number }[];
	/** Takes its place in the line without being seen; another copy of the line shows it. */
	invisible?: boolean;
}

/** Text with upright characters, set by `svg-vertical-text.ts`; `vert` and `vert270` turn whole lines. */
export const usesSvgVerticalText = (direction: string | undefined): boolean =>
	/^(?:eaVert|mongolianVert|wordArtVert(?:Rtl)?)$/u.test(direction ?? '');

/** The character a drawn equation occupies while its line is laid out. */
const OBJECT_CHARACTER = '\uFFFC';

/** Super- and subscript glyphs are drawn at this share of the run's size, as in the editor. */
const BASELINE_FONT_SCALE = 0.65;

/** Replaces each equation's stand-in text with its drawing. */
export function svgEquationSegments(
	segments: readonly TextSegment[],
	bodySize: number,
	scale: number,
	paint: SvgEquationPainter | undefined,
): TextSegment[] {
	return segments.map((segment): SvgTextSegment => {
		if (!segment.equationXml || !paint) return segment;
		const drawing = paint(segment.equationXml, segment.style.fontSize ?? bodySize, scale);
		return drawing ? { ...segment, text: OBJECT_CHARACTER, drawing } : segment;
	});
}

/** Shrinks and moves the runs with `a:rPr/@baseline` (thousandths of a percent of their size). */
export function svgBaselineSegments(
	segments: readonly TextSegment[],
	bodySize: number,
): TextSegment[] {
	return segments.map((segment): SvgTextSegment => {
		const baseline = segment.style.baseline;
		if (!baseline || !Number.isFinite(baseline) || (segment as SvgTextSegment).drawing)
			return segment;
		const size = segment.style.fontSize ?? bodySize;
		const share = Math.max(-1, Math.min(1, baseline / 100_000));
		return {
			...segment,
			baselineShift: -share * size,
			style: { ...segment.style, fontSize: size * BASELINE_FONT_SCALE },
		};
	});
}
