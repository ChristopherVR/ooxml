/**
 * Text commands that rewrite the text body rather than set text-style fields: Bullets, Numbering,
 * their galleries and Change Case. The patch of the primary element says how the rest of a
 * selection follows with {@link describeTextRewrite}, which is evaluated on each element's own
 * text, so the shared planner ({@link planFormatFanOut}) carries it like any other change.
 *
 * @module render/inspector/text-rewrite
 */
import type { PptxElement, TextStyle } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';

import { transformInlineListCase } from '../inline-list-case';
import { inlineListBodyText } from '../inline-list-body';
import { tableCellsChangeCasePatch } from '../table-cells-format';
import { transformTextCase } from '../text-case-transform';
import type { ChangeCaseMode } from '../text-case-transform';
import { applyListStyleUpdate } from '../text-list-style-update';
import { describeFormatPatch } from './format-change';
import type { TextRewrite } from './format-change';

/** `patch`, a text rewrite of the primary element, which `rewrite` makes on any other one. */
export function describeTextRewrite<P extends object>(patch: P, rewrite: TextRewrite): P {
	return describeFormatPatch(patch, { rewrite });
}

/** `apply`, a list command, for elements that have paragraphs: boxes and shapes, not lines. */
export function paragraphRewrite(apply: TextRewrite): TextRewrite {
	return (element) =>
		hasTextProperties(element) && element.type !== 'connector' ? apply(element) : {};
}

/** Make every paragraph of an element a list as `updates.listType` says. */
export function listRewrite(updates: Partial<TextStyle>): TextRewrite {
	return paragraphRewrite((element) => applyListStyleUpdate(element, updates, null).patch);
}

/**
 * Change the case of all text of `element`: its runs, but not the "a." of a numbered paragraph, or
 * every cell of a table. Empty when that changes nothing.
 */
export function textCasePatch(element: PptxElement, mode: ChangeCaseMode): Partial<PptxElement> {
	if (element.type === 'table') {
		return tableCellsChangeCasePatch(element, undefined, mode);
	}
	if (!hasTextProperties(element)) {
		return {};
	}
	const { textSegments } = element;
	if (!textSegments?.length) {
		const text = transformTextCase(element.text ?? '', mode);
		return text === (element.text ?? '') ? {} : { text };
	}
	const draft = { elementId: element.id, text: inlineListBodyText(textSegments), textSegments };
	const next = transformInlineListCase(draft, null, mode);
	return next === draft ? {} : { text: next.text, textSegments: next.textSegments };
}

/** {@link textCasePatch} of `mode` as a {@link TextRewrite}. */
export function caseRewrite(mode: ChangeCaseMode): TextRewrite {
	return (element) => textCasePatch(element, mode);
}
