import type { PptxTableCellStyle } from '../core/types/table';
import { svgAttributes as attrs } from './svg-xml';

export interface SvgCellBox {
	x: number;
	y: number;
	width: number;
	height: number;
}

type DashArray = (
	dash: string | undefined,
	width: number,
	custom?: PptxTableCellStyle['borderTopDashSegments'],
) => string | undefined;

/** Whether the cell says anything about its own lines, so no default grid is drawn for it. */
export function hasSvgCellBorders(style: PptxTableCellStyle | undefined): boolean {
	return (
		style !== undefined &&
		[
			style.borderTopColor,
			style.borderBottomColor,
			style.borderLeftColor,
			style.borderRightColor,
			style.borderTopWidth,
			style.borderBottomWidth,
			style.borderLeftWidth,
			style.borderRightWidth,
			style.borderDiagDownColor,
			style.borderDiagDownWidth,
			style.borderDiagUpColor,
			style.borderDiagUpWidth,
		].some((value) => value !== undefined)
	);
}

/** The four edges and two diagonals of a cell, each as one line. */
export function svgCellBorders(
	{ x, y, width, height }: SvgCellBox,
	style: PptxTableCellStyle,
	dashArray: DashArray,
): string {
	const right = x + width;
	const bottom = y + height;
	const line = (
		[x1, y1, x2, y2]: [number, number, number, number],
		color: string | undefined,
		authored: number | undefined,
		dash?: string,
		custom?: PptxTableCellStyle['borderTopDashSegments'],
	) => {
		const stroke = color ?? style.borderColor ?? '#CCCCCC';
		const size = authored ?? (color && color !== 'none' ? 1 : 0);
		if (!(size > 0) || stroke === 'none' || stroke === 'transparent') return '';
		return `<line${attrs({
			x1,
			y1,
			x2,
			y2,
			stroke,
			'stroke-width': size,
			'stroke-dasharray': dashArray(dash, size, dash === 'custom' ? custom : undefined),
		})} />`;
	};
	return [
		line(
			[x, y, right, y],
			style.borderTopColor,
			style.borderTopWidth,
			style.borderTopDash,
			style.borderTopDashSegments,
		),
		line(
			[x, bottom, right, bottom],
			style.borderBottomColor,
			style.borderBottomWidth,
			style.borderBottomDash,
			style.borderBottomDashSegments,
		),
		line(
			[x, y, x, bottom],
			style.borderLeftColor,
			style.borderLeftWidth,
			style.borderLeftDash,
			style.borderLeftDashSegments,
		),
		line(
			[right, y, right, bottom],
			style.borderRightColor,
			style.borderRightWidth,
			style.borderRightDash,
			style.borderRightDashSegments,
		),
		line([x, y, right, bottom], style.borderDiagDownColor, style.borderDiagDownWidth),
		line([x, bottom, right, y], style.borderDiagUpColor, style.borderDiagUpWidth),
	].join('');
}
