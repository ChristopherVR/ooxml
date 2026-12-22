import type { EquationDrawing } from '../../math/omml-svg';
import type { TextSegment, TextStyle } from '../core/types/text';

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
}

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

const HEX_COLOR = /^#[0-9a-f]{3,8}$/iu;

/**
 * The run's underline and strike as a browser draws them (`text-decoration`), when it is more than
 * the plain line every SVG reader knows from the attribute.
 */
export function svgDecorationStyle(style: TextStyle, underline: boolean): string | undefined {
	const authored = underline ? (style.underlineStyle ?? 'sng') : 'none';
	const strike = style.strikethrough === true;
	const double = strike && style.strikeType === 'dblStrike';
	const line = authored.startsWith('wavy')
		? 'wavy'
		: authored === 'dbl'
			? 'double'
			: authored.startsWith('dotted')
				? 'dotted'
				: /dash/iu.test(authored)
					? 'dashed'
					: undefined;
	const heavy = /heavy/iu.test(authored);
	const color =
		underline && style.underlineColor && HEX_COLOR.test(style.underlineColor)
			? style.underlineColor
			: undefined;
	if (!line && !heavy && !color && !double) return undefined;
	const lines = [underline && 'underline', strike && 'line-through'].filter(Boolean).join(' ');
	// One run has one line style: an underline's own wins over a double strike.
	return [
		`text-decoration-line:${lines}`,
		(line ?? double) && `text-decoration-style:${line ?? 'double'}`,
		color && `text-decoration-color:${color}`,
		heavy && 'text-decoration-thickness:0.12em',
	]
		.filter(Boolean)
		.join(';');
}
