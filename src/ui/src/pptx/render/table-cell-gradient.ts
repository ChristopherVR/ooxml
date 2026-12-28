/**
 * The gradient of a table cell, for every place that edits one: the Inspector of each binding and
 * Table Design > Shading. The slide paints `gradientFillCss`, so an edit has to renew it with the
 * stops, type and direction it is made of.
 *
 * @module render/table-cell-gradient
 */
import type { PptxTableCellStyle, ShapeStyle } from 'ooxml-core/pptx';

import { buildGradientCss } from './fill-style';

/** The CSS of a cell's gradient; `undefined` for a cell without one. */
export function tableCellGradientCss(style: PptxTableCellStyle): string | undefined {
	if (style.fillMode !== 'gradient' || !style.gradientFillStops?.length) return undefined;
	return buildGradientCss({
		fillMode: 'gradient',
		fillGradientStops: style.gradientFillStops,
		fillGradientType: style.gradientFillType ?? 'linear',
		fillGradientAngle: style.gradientFillAngle ?? 90,
		fillGradientPathType: style.gradientFillPathType,
		fillGradientFocalPoint: style.gradientFillFocalPoint,
		fillGradientFillToRect: style.gradientFillFillToRect,
	} as ShapeStyle);
}

/**
 * `patch` for a cell with `style`, completed when it changes the fill: the gradient is painted as
 * edited, and a stop with another colour is no longer the theme colour it was.
 */
export function tableCellGradientPatch(
	style: PptxTableCellStyle,
	patch: Partial<PptxTableCellStyle>,
): Partial<PptxTableCellStyle> {
	if (!Object.keys(patch).some((key) => key === 'fillMode' || key.startsWith('gradientFill'))) {
		return patch;
	}
	const { gradientFillStops: stops } = patch;
	const next = !stops
		? patch
		: {
				...patch,
				gradientFillStops: stops.map((stop, index) => {
					const before = style.gradientFillStops?.[index];
					const edited =
						before !== undefined &&
						before.colorRef === stop.colorRef &&
						before.color.toLowerCase() !== stop.color.toLowerCase();
					const theme = stop.colorRef ?? stop.originalColorXml;
					return theme && edited
						? { ...stop, colorRef: undefined, originalColorXml: undefined }
						: stop;
				}),
			};
	return { ...next, gradientFillCss: tableCellGradientCss({ ...style, ...next }) };
}
