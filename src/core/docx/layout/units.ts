// Framework-neutral pagination engine; conversions match the CSS-pixel-at-96dpi
// convention already used by @christophervr/docx-core's DocumentModel.page.
import { OFFICE_THEME_FONTS } from '../../drawingml/office-theme-fonts';
import { roundSignedTwips, twips, type SignedTwips } from '../index';

/** Twentieths of a point (Word's native unit for spacing/indents) to CSS pixels. */
export function twipsToPx(value: SignedTwips): number {
	return (value * 96) / 1440;
}
/** Zero twips, the default for absent spacing and indents. */
export const NO_TWIPS = twips(0);
/** CSS pixels to whole twips (rounded half away from zero; may be negative). */
export function pxToTwips(px: number): SignedTwips {
	return roundSignedTwips((px * 1440) / 96);
}
/**
 * How far a line or row may run past the bottom of the body and still fit, in px. Word lays a page
 * out in whole units: one twip too many sends the last line over (R-bas-tolerance, body and cell),
 * so a smaller excess is the rounding of font metrics summed down the page, not an overflow
 * (M-100 p. 1: the last cell line ends 0.0006 pt past the bottom with a browser's measured
 * metrics, exactly on it with the font files; Word keeps it). A tenth of a twip.
 */
export const PAGE_BOTTOM_TOLERANCE_PX = 0.1 * twipsToPx(twips(1));
/** Points (Word's native unit for font sizes). */
export function ptToPx(pt: number): number {
	return (pt * 96) / 72;
}
/** Default tab stop interval: every half inch when no custom `w:tabs` are modeled. */
export const DEFAULT_TAB_STOP_PX = twipsToPx(twips(720));
/** Word's default body font when a run specifies neither family nor size. */
export const DEFAULT_FONT_FAMILY = OFFICE_THEME_FONTS.minor;
export const DEFAULT_FONT_SIZE_PT = 10;
/** Word rounds the scaled size of a superscript or subscript to a half point. */
export function runFontSizePt(fontSizePt = DEFAULT_FONT_SIZE_PT, scripted = false): number {
	return scripted ? Math.max(0.5, Math.round(fontSizePt * 1.3) / 2) : fontSizePt;
}
/** Single line-spacing is expressed by Word as 240 twentieths-of-a-line. */
export const SINGLE_LINE_SPACING_UNITS = 240;
