/**
 * Barrel export for the colour module.
 *
 * Re-exports all public colour primitives, transforms, and high-level
 * OOXML colour-parsing utilities from their respective sub-modules.
 *
 * @module color
 */
export {
	clampUnitInterval,
	normalizeHexColor,
	hexToRgbChannels,
	parseOoxmlPercent,
	parseDrawingPercent,
	parseDrawingFraction,
	parseDrawingHueDegrees,
	rgbToHsl,
	hslToRgb,
	toHex,
} from '../../../color/color-primitives';

export { colorWithOpacity } from '../../../color/color-with-opacity';

export type { HslColor } from '../../../color/color-primitives';

export { applyDrawingColorTransforms } from './color-transforms';

export {
	gradientStopBrightness,
	withGradientStopBrightness,
	type PptxGradientStop,
} from './gradient-stop-brightness';

export {
	isThemeColorSchemeName,
	themeColorRefToXml,
	themeColorRefToSolidFill,
	themeColorRefToSolidFillWithOpacity,
	themeColorRefFromSchemeClr,
	themeColorRefFromColorChoice,
	resolveThemeColorRef,
} from './theme-color-ref';

export {
	parseDrawingColorChoice,
	parseDrawingColor,
	parseDrawingColorOpacity,
} from './color-utils';
