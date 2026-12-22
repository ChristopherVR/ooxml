/**
 * What else a control stands for beside the value it reads: the other selected elements, or the
 * other paragraphs. The field model compares them and shows no value where they disagree.
 *
 * @module render/inspector/mixed-target
 */
import type { PptxElement, ShapeStyle, TextStyle } from 'ooxml-core/pptx';
import { hasShapeProperties, hasTextProperties } from 'ooxml-core/pptx';

const OTHERS = Symbol('other-targets');

/** The values that go with `target`; none for one that stands for itself only. */
export function otherTargetsOf<T>(target: T): readonly T[] {
	return (target as { [OTHERS]?: readonly T[] } | null | undefined)?.[OTHERS] ?? [];
}

/**
 * `target` for a control that changes `others` as well; those that have no such value (undefined)
 * take no part. A copy, unless there is nothing to add; spreading it drops the others again.
 */
export function withOtherTargets<T>(target: T, others: readonly (T | undefined)[]): T {
	const present = others.filter((other): other is T & {} => other !== undefined && other !== null);
	if (!present.length || typeof (target ?? {}) !== 'object') {
		return target;
	}
	const all = [
		...otherTargetsOf(target),
		...present.flatMap((one) => [one, ...otherTargetsOf(one)]),
	];
	return Object.defineProperty({ ...target }, OTHERS, { value: all }) as T;
}

/**
 * `target`, what a Format pane field reads on the first element of `selection`, with what `read`
 * gives for the rest of it.
 */
export function selectionTarget<T>(
	target: T,
	selection: readonly PptxElement[],
	read: ((element: PptxElement) => T | undefined) | undefined,
): T {
	return read ? withOtherTargets(target, selection.slice(1).map(read)) : target;
}

/** The `read` of the shape fields: undefined for an element that has no shape style. */
export const shapeStyleTarget = (element: PptxElement): ShapeStyle | undefined =>
	hasShapeProperties(element) ? (element.shapeStyle ?? {}) : undefined;

/** The `read` of the text fields: undefined for an element that has no text of its own. */
export const textStyleTarget = (element: PptxElement): TextStyle | undefined =>
	hasTextProperties(element) ? (element.textStyle ?? {}) : undefined;
