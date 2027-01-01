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
	 * The drawing is on a canvas that keeps `--vv-hairline`, the width of a screen pixel in inches, at
	 * every zoom, and `--vv-pixel`, that pixel as a CSS length. Elsewhere the properties are not set
	 * and lines keep their saved width.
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

/**
 * Under this width, in inches, Visio draws a dashed line as wide as a pixel too, and counts its dashes
 * from a 600th of an inch.
 */
const LEAST_DASHED = 0.135 / 72;
const DASH_UNIT = 1 / 600;

/** Visio draws a line of less than one and a half pixels one pixel wide. */
const pixelWide = (width: number, pixel: number): number => (width < 1.5 * pixel ? pixel : width);
/** The same in CSS, for a pixel that is an expression: the second term is negative or huge. */
const pixelWideCss = (width: number | string, pixel: string): string =>
	`max(${pixel}, min(${width}, (${width} - 1.5 * ${pixel}) * 1000000))`;

/** The pen of an ordinary shape's outline, dashed as its style says. */
export function visioOutlinePen(style: VisioStyle, context: VisioLineContext): VisioThinLine {
	const { hairline } = context;
	const none = style.lineWidth === 0;
	const dashed = style.linePattern > 1 && !!style.lineDash;
	if (dashed && !none && style.lineWidth < LEAST_DASHED && (hairline || !context.static))
		return finelyDashedPen(style, context);
	// Visio counts the dashes of a line without a width from a pixel, and those of any other from its
	// width. It widens to a pixel what is solid or has no width, and leaves other dashed lines thin.
	const widened = none || !dashed;
	const pen =
		none && hairline
			? { ...style, lineWidth: hairline }
			: context.static
				? visioSvgStrokeStyle(style)
				: style;
	const width = widened ? pixelWide(pen.lineWidth, hairline ?? 0) : pen.lineWidth;
	const attributes: Record<string, string> = { 'stroke-width': String(width) };
	const dash = dashed && visioLineDashLengths(pen);
	if (dash) attributes['stroke-dasharray'] = dash.join(' ');
	if (context.static || !widened) return { attributes, style: '' };
	const pixel = `var(--vv-hairline, ${none ? PRINTED_HAIRLINE : 0})`;
	let css = `stroke-width: ${none ? pixel : pixelWideCss(width, pixel)}`;
	if (dash && none) {
		const units = visioLineDashLengths({ ...style, lineWidth: 1 })!;
		css += `; stroke-dasharray: ${units
			.map((length, index) => (dash[index] ? `${dash[index]}px` : `calc(${length}px * ${pixel})`))
			.join(' ')}`;
	}
	return { attributes, style: css };
}

/**
 * Dashes too fine for their line (`thin-lines-native.md`). They have flat ends, and while a dash of one
 * unit is under half a pixel, Visio draws those of a line with round ends longer.
 */
function finelyDashedPen(style: VisioStyle, { hairline }: VisioLineContext): VisioThinLine {
	const cap = style.lineCap === 'butt' ? 0 : 1;
	const units = style.lineDash!.map((length, index) => length + (index % 2 ? -cap : cap));
	const round = (style.lineCap ?? 'round') === 'round';
	const grown = (pixel: number, gap: number) =>
		round ? Math.max(0, Math.min(0.6 * gap * DASH_UNIT, 0.8 * (pixel / 2 - DASH_UNIT))) : 0;
	const attributes: Record<string, string> = {
		'stroke-width': String(hairline ?? style.lineWidth),
		'stroke-linecap': 'butt',
		'stroke-dasharray': units
			.map((unit, index) => {
				const more = grown(hairline ?? 0, index % 2 ? unit : units[index + 1]!);
				return short(unit * DASH_UNIT + (index % 2 ? -more : more));
			})
			.join(' '),
	};
	if (hairline) return { attributes, style: '' };
	const pixel = 'var(--vv-hairline, 0)';
	const dashes = units.map((unit, index) => {
		if (!round) return `${short(unit * DASH_UNIT)}px`;
		const gap = index % 2 ? unit : units[index + 1]!;
		const more = `max(0, min(${short(0.6 * gap * DASH_UNIT)}, 0.4 * ${pixel} - ${short(0.8 * DASH_UNIT)}))`;
		return `calc(1px * (${short(unit * DASH_UNIT)} ${index % 2 ? '-' : '+'} ${more}))`;
	});
	return {
		attributes,
		style: `stroke-width: ${pixelWideCss(style.lineWidth, pixel)}; stroke-dasharray: ${dashes.join(' ')}`,
	};
}

const short = (value: number) => Number(value.toPrecision(6));

/** A line `width` units wide of a metafile picture that `matrix` places on the page, in inches. */
export function visioForeignPen(
	commands: readonly VisioForeignVectorCommand[],
	matrix: VisioMatrix,
	width: number,
	{ static: still, zoomed, hairline = 0 }: VisioLineContext,
	zeroWidth = false,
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
	if (zeroWidth && !still && zoomed)
		return { attributes: { ...plain, ...unscaled }, style: 'stroke-width: var(--vv-pixel, 1px)' };
	if (still) {
		if (!hairline) return { attributes: plain, style: '' };
		if (zeroWidth)
			return pen.kind === 'even'
				? { attributes: { 'stroke-width': String(hairline / scale) }, style: '' }
				: { attributes: { ...unscaled, 'stroke-width': '1' }, style: '' };
		return measured
			? {
					attributes: { ...unscaled, 'stroke-width': String(pixelWide(inches / hairline, 1)) },
					style: '',
				}
			: { attributes: { 'stroke-width': String(pixelWide(width, hairline / scale)) }, style: '' };
	}
	return measured && zoomed
		? {
				attributes: { ...plain, ...unscaled },
				style: `stroke-width: calc(var(--vv-pixel, 1px) * ${pixelWideCss(`${inches} / var(--vv-hairline, 1)`, '1')})`,
			}
		: {
				attributes: plain,
				style: `stroke-width: ${pixelWideCss(width, `var(--vv-hairline, 0) / ${scale}`)}`,
			};
}
