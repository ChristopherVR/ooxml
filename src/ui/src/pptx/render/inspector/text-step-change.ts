/**
 * Text changes that start from what each element has: a size step moves a title and a caption by
 * one step each, it does not give both the title's new size. The change still travels as the
 * finished values for the element it was made on; how it goes on another one is remembered here.
 *
 * @module render/inspector/text-step-change
 */
import type { PptxElement, TextStyle } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';

import { indentStepOf, indentStepUpdate } from '../paragraph-indent-step';
import { tableCellsTextFormat } from '../table-cells-format';
import { textFontSizePtToPx, textFontSizePxToPt } from '../text-format-presets';
import { formatChangeOf } from './format-change';
import { tableTextStyleOf } from './table-text-style';

const DEFAULT_SIZE_PT = 18;
const MAX_SIZE_PT = 400;

/** The size step behind an update, in points. */
const sizeSteps = new WeakMap<object, (pt: number) => number>();

/** Remember that `updates`, a new font size, came from `step`, which takes and returns points. */
export function describeFontSizeStep<U extends object>(
	updates: U,
	step: (pt: number) => number,
): U {
	sizeSteps.set(updates, step);
	return updates;
}

/** {@link describeFontSizeStep} for the element patch of a new font size. */
export function describeFontSizeStepPatch(
	patch: Partial<PptxElement>,
	step: (pt: number) => number,
): Partial<PptxElement> {
	const updates = formatChangeOf(patch)?.textStyle;
	if (updates) {
		describeFontSizeStep(updates, step);
	}
	return patch;
}

/** `next`, a copy of `from` in other units, still the same step. */
export function keepFontSizeStep<U extends object>(from: object, next: U): U {
	const step = sizeSteps.get(from);
	return step ? describeFontSizeStep(next, step) : next;
}

function fontSizePtOf(element: PptxElement): number {
	if (element.type === 'table') {
		return tableCellsTextFormat(element).fontSize ?? DEFAULT_SIZE_PT;
	}
	if (!hasTextProperties(element)) {
		return DEFAULT_SIZE_PT;
	}
	const px =
		element.textStyle?.fontSize ??
		element.textSegments?.find((segment) => segment.text.trim())?.style?.fontSize;
	return px === undefined ? DEFAULT_SIZE_PT : textFontSizePxToPt(px);
}

/** `updates`, made on another element, as the same command makes it on `element`. */
export function textChangeForElement(
	updates: Partial<TextStyle>,
	element: PptxElement,
): Partial<TextStyle> {
	const step = sizeSteps.get(updates);
	if (step) {
		const pt = Math.min(MAX_SIZE_PT, Math.max(1, step(fontSizePtOf(element))));
		return { ...updates, fontSize: textFontSizePtToPx(pt) };
	}
	const indent = indentStepOf(updates);
	if (indent === undefined) {
		return updates;
	}
	const own = hasTextProperties(element) ? element.textStyle : tableTextStyleOf(element);
	return { ...updates, ...indentStepUpdate(own?.paragraphMarginLeft, indent) };
}
