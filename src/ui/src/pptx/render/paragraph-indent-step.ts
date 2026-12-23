/**
 * Increase and Decrease Indent over several paragraphs: each moves by the step from where it is.
 *
 * The change travels as one indent, which is right where all paragraphs share one; the step itself
 * goes along under a symbol, and {@link withSteppedIndents} corrects the paragraphs that differ.
 *
 * @module render/paragraph-indent-step
 */
import type { PptxElement, TextStyle } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';

import { paragraphStyleEntries } from './paragraph-styles';
import type { ParagraphRange } from './text-style-scope';
import { paragraphPropertiesFromBody } from './text-style-scope';

const STEP = Symbol('paragraph-indent-step');

type SteppedUpdate = Partial<TextStyle> & { [STEP]?: number };

const stepped = (marginLeft: number | undefined, delta: number): number =>
	Math.max(0, (marginLeft ?? 0) + delta);

/** The change that moves the indent `delta` pixels from `marginLeft`. */
export function indentStepUpdate(
	marginLeft: number | undefined,
	delta: number,
): Partial<TextStyle> {
	const update: SteppedUpdate = { paragraphMarginLeft: stepped(marginLeft, delta), [STEP]: delta };
	return update;
}

/** How far `updates` moves the indent, when it is a step. */
export function indentStepOf(updates: Partial<TextStyle>): number | undefined {
	return (updates as SteppedUpdate)[STEP];
}

/**
 * `patch`, made for `updates` on the paragraphs of `element` that `range` touches (all without it),
 * with every paragraph's indent stepped from its own when `updates` is a step and they differ.
 */
export function withSteppedIndents(
	element: PptxElement,
	updates: Partial<TextStyle>,
	range: ParagraphRange | undefined,
	patch: Partial<PptxElement>,
): Partial<PptxElement> {
	const delta = indentStepOf(updates);
	if (delta === undefined) {
		return patch;
	}
	const { textStyle } = patch as { textStyle?: SteppedUpdate };
	if (textStyle && STEP in textStyle) {
		// The step belongs to the change, not to the document.
		patch = { ...patch, textStyle: { ...textStyle } } as Partial<PptxElement>;
		delete (patch as { textStyle: SteppedUpdate }).textStyle[STEP];
	}
	if (!hasTextProperties(element) || !element.textSegments) {
		return patch;
	}
	const touched = paragraphStyleEntries(element, range);
	if (new Set(touched.map(({ style }) => style.paragraphMarginLeft ?? 0)).size < 2) {
		return patch;
	}
	const starts = paragraphStyleEntries(element).map(({ first }) => first);
	const next = patch as {
		textSegments?: typeof element.textSegments;
		paragraphIndents?: typeof element.paragraphIndents;
	};
	const textSegments = [...(next.textSegments ?? element.textSegments)];
	const indents = next.paragraphIndents ?? element.paragraphIndents;
	const paragraphIndents = indents && [...indents];
	const { textStyle: body } = element;
	for (const { first, style } of touched) {
		const marginLeft = stepped(style.paragraphMarginLeft, delta);
		const segment = textSegments[first];
		const own =
			segment.paragraphProperties ??
			(segment.paragraphLevel ? undefined : paragraphPropertiesFromBody(body));
		textSegments[first] = {
			...segment,
			paragraphProperties: { ...own, paragraphMarginLeft: marginLeft },
		};
		const paragraph = starts.indexOf(first);
		if (paragraphIndents?.[paragraph]) {
			paragraphIndents[paragraph] = { ...paragraphIndents[paragraph], marginLeft };
		}
	}
	return {
		...patch,
		textSegments,
		...(paragraphIndents ? { paragraphIndents } : {}),
	} as Partial<PptxElement>;
}
