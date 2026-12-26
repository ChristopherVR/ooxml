import {
	describeFontSizeStepPatch,
	elementAtLiveSelection,
	fontSizeOf,
	shapeFillChange,
	shapeStylePatch,
	stepFontSizePt,
	strokeColorPatch,
	textFontSizePatch,
	textFontSizePtToPx,
	textStyleFlagsOf,
	wholeTextStylePatch,
} from 'ooxml-ui/pptx';
import type { PptxElement, PptxThemeColorRef } from 'pptx-viewer-core';
import { hasShapeProperties, hasTextProperties } from 'pptx-viewer-core';

/**
 * Pure patch builders for the formatting toolbar / inspector.
 *
 * Each function reads the CURRENT element and returns a `Partial<PptxElement>`
 * that shallow-merges (via `updateElement`) onto it, preserving every other
 * `textStyle` / `shapeStyle` field. The common text/shape merges reuse the
 * shared `wholeTextStylePatch` / `shapeStylePatch` helpers (`inspector-helpers`);
 * `highlightColor` (text) and `strokeWidth` (shape) are merged locally because
 * the shared `TextStyleChanges` / `ShapeStyleChanges` types don't yet cover
 * them (extraction candidate: extend those shared change types).
 *
 * NOTE (rich runs): a text edit applies to the whole element, so it also goes
 * to every run: a run is painted from its own style. During an inline edit,
 * `patchSelected` makes the same change over the typed text and the selection.
 */

/** Smallest / largest font size (pt) the toolbar will set. */
const MIN_FONT = 1,
	MAX_FONT = 400;

function clampFont(size: number): number {
	return Math.min(MAX_FONT, Math.max(MIN_FONT, size));
}

/** Toggleable boolean text-style flags. */
export type TextFlag = 'bold' | 'italic' | 'underline';

/** Flip a boolean text flag (bold / italic / underline); one the selection is `mixed` on goes on. */
export function toggleTextFlagPatch(
	el: PptxElement,
	flag: TextFlag,
	mixed = false,
): Partial<PptxElement> {
	return wholeTextStylePatch(el, {
		[flag]: mixed || textStyleFlagsOf(elementAtLiveSelection(el))[flag] !== 'on',
	});
}

/** Set an absolute font size (clamped to a sane range). */
export function setFontSizePatch(el: PptxElement, size: number): Partial<PptxElement> {
	return textFontSizePatch(el, textFontSizePtToPx(clampFont(size)));
}

/** Nudge the font size by `delta` points (clamped). */
export function adjustFontSizePatch(el: PptxElement, delta: number): Partial<PptxElement> {
	const size = fontSizeOf(elementAtLiveSelection(el)) + delta;
	return describeFontSizeStepPatch(setFontSizePatch(el, size), (pt) => pt + delta);
}

/** Step the font size one rung along PowerPoint's size ladder. */
export function stepFontSizePatch(
	el: PptxElement,
	direction: 'increase' | 'decrease',
): Partial<PptxElement> {
	const step = (pt: number): number => stepFontSizePt(pt, direction);
	const size = step(fontSizeOf(elementAtLiveSelection(el)));
	return describeFontSizeStepPatch(setFontSizePatch(el, size), step);
}

/**
 * Set the text (foreground) colour. Pass `ref` for a theme-swatch pick (wins
 * on save, so the colour follows a later theme change); omit it to clear a
 * previously-stored ref for a plain/custom/recent pick.
 */
export function setTextColorPatch(
	el: PptxElement,
	color: string,
	ref?: PptxThemeColorRef,
): Partial<PptxElement> {
	return wholeTextStylePatch(el, { color, colorRef: ref });
}

/** Read the text highlight colour (empty string when unset). */
export function highlightColorOf(el: PptxElement): string {
	return hasTextProperties(el) ? (el.textStyle?.highlightColor ?? '') : '';
}

/** Set the text highlight colour, preserving other text-style fields. */
export function setHighlightColorPatch(el: PptxElement, color: string): Partial<PptxElement> {
	return wholeTextStylePatch(el, { highlightColor: color });
}

/** Set the shape fill colour. */
export function setFillColorPatch(el: PptxElement, color: string): Partial<PptxElement> {
	return shapeStylePatch(el, { fillColor: color });
}

/**
 * Set the shape fill colour AND force `fillMode` back to `'solid'`. Picking a
 * flat colour swatch implies solid fill, so it also clears any active
 * gradient (the renderer prefers `fillMode === 'gradient'` over `fillColor`
 * when both are present); the patch itself comes from the shared
 * `shapeFillChange` decision function (React/Vue/Angular/vanilla parity).
 */
export function setSolidFillPatch(
	el: PptxElement,
	color: string,
	ref?: PptxThemeColorRef,
): Partial<PptxElement> {
	return shapeStylePatch(el, shapeFillChange(color, ref));
}

/** Set the shape stroke (outline) colour, via the shared `strokeColorPatch`. Same `ref` contract as {@link setSolidFillPatch}. */
export function setStrokeColorPatch(
	el: PptxElement,
	color: string,
	ref?: PptxThemeColorRef,
): Partial<PptxElement> {
	return strokeColorPatch(el, color, ref);
}

/** Read the shape stroke width (defaults to 1 when unset). */
export function strokeWidthOf(el: PptxElement): number {
	return hasShapeProperties(el) ? (el.shapeStyle?.strokeWidth ?? 1) : 1;
}

/** Set the shape stroke width (px), preserving other shape-style fields. */
export function setStrokeWidthPatch(el: PptxElement, width: number): Partial<PptxElement> {
	const base = hasShapeProperties(el) ? (el.shapeStyle ?? {}) : {};
	return { shapeStyle: { ...base, strokeWidth: Math.max(0, width) } } as Partial<PptxElement>;
}

/** Read the shape fill opacity (0..1, defaults to fully opaque when unset). */
export function fillOpacityOf(el: PptxElement): number {
	return hasShapeProperties(el) ? (el.shapeStyle?.fillOpacity ?? 1) : 1;
}

/** Set the shape fill opacity (0..1), preserving other shape-style fields. */
export function setFillOpacityPatch(el: PptxElement, opacity: number): Partial<PptxElement> {
	const base = hasShapeProperties(el) ? (el.shapeStyle ?? {}) : {};
	return {
		shapeStyle: { ...base, fillOpacity: Math.min(1, Math.max(0, opacity)) },
	} as Partial<PptxElement>;
}
