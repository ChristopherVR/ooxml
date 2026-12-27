import type { VisioForeignVectorCommand } from '../foreign-vector';
import type { VisioMatrix, VisioStyle } from '../model';
import { visioLineDashLengths } from './line-dash';
import { visioPenScale } from './pen-scale';
import { visioSvgStrokeStyle } from './svg-stroke';

/** What lines are drawn for. */
export interface VisioLineContext {
	/** An exported or printed page, which keeps the saved widths. */
	static: boolean;
	/**
	 * The drawing is on a canvas that keeps `--vv-hairline`, the width of a screen pixel in inches,
	 * at every zoom. Elsewhere the property is not set and lines keep their saved width.
	 */
	zoomed?: boolean | undefined;
	/** The width of a pixel in inches, for a page that becomes a picture. */
	hairline?: number | undefined;
}
export interface VisioThinLine {
	attributes: Record<string, string>;
	/** CSS that keeps the line a pixel wide on the screen at every zoom, or nothing. */
	style: string;
}

/** Visio's PDF draws an ordinary line at 0.14 points at least; a browser prints none of no width. */
const PRINTED_HAIRLINE = 0.0019;

/** The pen of an ordinary shape's outline, dashed as its style says. */
export function visioOutlinePen(style: VisioStyle, context: VisioLineContext): VisioThinLine {
	const { hairline } = context;
	const none = style.lineWidth === 0;
	const dashed = style.linePattern > 1 && !!style.lineDash;
	// Visio counts the dashes of a line without a width from a pixel, and those of any other from its
	// width. It widens to a pixel what is solid or has no width, and leaves other dashed lines thin.
	const widened = none || !dashed;
	const pen =
		none && hairline
			? { ...style, lineWidth: hairline }
			: context.static
				? visioSvgStrokeStyle(style)
				: style;
	const width = widened ? Math.max(pen.lineWidth, hairline ?? 0) : pen.lineWidth;
	const attributes: Record<string, string> = { 'stroke-width': String(width) };
	const dash = dashed && visioLineDashLengths(pen);
	if (dash) attributes['stroke-dasharray'] = dash.join(' ');
	if (context.static || !widened) return { attributes, style: '' };
	const pixel = `var(--vv-hairline, ${none ? PRINTED_HAIRLINE : 0})`;
	let css = `stroke-width: max(${width}, ${pixel})`;
	if (dash && none) {
		const units = visioLineDashLengths({ ...style, lineWidth: 1 })!;
		css += `; stroke-dasharray: ${units
			.map((length, index) => (dash[index] ? `${dash[index]}px` : `calc(${length}px * ${pixel})`))
			.join(' ')}`;
	}
	return { attributes, style: css };
}

const short = (value: number) => Number(value.toPrecision(6));

/** A line `width` units wide of a metafile picture that `matrix` places on the page, in inches. */
export function visioForeignPen(
	commands: readonly VisioForeignVectorCommand[],
	matrix: VisioMatrix,
	width: number,
	{ static: still, zoomed, hairline = 0 }: VisioLineContext,
): VisioThinLine {
	const pen = visioPenScale(commands, matrix);
	// Lines of one pen come to the same text, whatever way they run.
	const scale = short(pen.scale);
	const plain = { 'stroke-width': String(width) };
	if (!(scale > 0)) return { attributes: plain, style: '' };
	const inches = short(width * scale);
	// Only a line measured in the pixels it is shown in is a pixel wide all over in a picture that is
	// stretched unevenly. A wide pen stays an ellipse there; under a pixel that does not show.
	const measured = pen.kind === 'line' || (pen.kind === 'mixed' && inches < (hairline || 1 / 96));
	const unscaled = { 'vector-effect': 'non-scaling-stroke' };
	if (still) {
		if (!hairline) return { attributes: plain, style: '' };
		return measured
			? {
					attributes: { ...unscaled, 'stroke-width': String(Math.max(1, inches / hairline)) },
					style: '',
				}
			: { attributes: { 'stroke-width': String(Math.max(width, hairline / scale)) }, style: '' };
	}
	return measured && zoomed
		? {
				attributes: { ...plain, ...unscaled },
				style: `stroke-width: max(1px, ${inches}px / var(--vv-hairline, 1))`,
			}
		: { attributes: plain, style: `stroke-width: max(${width}, var(--vv-hairline, 0) / ${scale})` };
}
