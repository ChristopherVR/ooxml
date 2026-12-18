/**
 * Multi-selection edits in the Format pane: what an edit of the primary
 * element does to the other selected elements.
 *
 * The pane edits the primary element, so each binding hands the patch it built
 * for the primary here. Only the fields the edit changed on the primary reach
 * the others, so a Size and Position edit does not collapse the selection onto
 * the primary's other values, and a Fill edit leaves each element's outline
 * alone. A field an element does not support (a fill on a picture-less group, a
 * font on a chart) is skipped for it, and so is a locked element. The result is
 * a list of per-element patches that the binding writes in one undo step.
 *
 * Limit: a field is "changed" when its value differs from the primary's, so
 * typing the primary's own value into a field the others disagree on (a Mixed
 * field) does not change them.
 *
 * @module render/inspector/format-fan-out
 */
import type { PptxElement } from 'ooxml-core/pptx';
import { hasShapeProperties, hasTextProperties } from 'ooxml-core/pptx';

import { isElementLocked } from '../element-locks';
import { shapeStylePatch, textStylePatch } from '../inspector-helpers';

/** One element's share of a multi-selection edit. */
export interface FormatFanOutEntry {
	readonly id: string;
	readonly patch: Partial<PptxElement>;
}

/** Top-level fields every element type has, so the edit applies wherever it is selected. */
const SHARED_FIELDS = [
	'x',
	'y',
	'width',
	'height',
	'rotation',
	'flipHorizontal',
	'flipVertical',
	'opacity',
] as const;

type Bag = Record<string, unknown>;

function same(a: unknown, b: unknown): boolean {
	return a === b || JSON.stringify(a) === JSON.stringify(b);
}

/** The keys of `next` (and the dropped keys of `prev`) whose values differ. */
function changedKeys(prev: Bag | undefined, next: Bag | undefined): Bag {
	const changes: Bag = {};
	for (const key of new Set([...Object.keys(prev ?? {}), ...Object.keys(next ?? {})])) {
		if (!same(prev?.[key], next?.[key])) {
			changes[key] = next?.[key];
		}
	}
	return changes;
}

const isEmpty = (bag: Bag): boolean => Object.keys(bag).length === 0;

function targets(primary: PptxElement, selection: readonly PptxElement[]): PptxElement[] {
	return selection.filter((el) => el.id !== primary.id && !isElementLocked(el));
}

/**
 * Fan the edit `patch` of `primary` out to the rest of `selection`.
 * Returns an empty list for a single selection.
 */
export function planFormatFanOut(
	primary: PptxElement,
	patch: Partial<PptxElement>,
	selection: readonly PptxElement[],
): FormatFanOutEntry[] {
	const others = targets(primary, selection);
	if (others.length === 0 || !patch) {
		return [];
	}
	const source = primary as unknown as Bag;
	const edit = patch as unknown as Bag;
	const shared: Bag = {};
	for (const field of SHARED_FIELDS) {
		if (field in edit && !same(source[field], edit[field])) {
			shared[field] = edit[field];
		}
	}
	const shape =
		hasShapeProperties(primary) && 'shapeStyle' in edit
			? changedKeys(primary.shapeStyle as Bag | undefined, edit.shapeStyle as Bag | undefined)
			: {};
	const text =
		hasTextProperties(primary) && 'textStyle' in edit
			? changedKeys(primary.textStyle as Bag | undefined, edit.textStyle as Bag | undefined)
			: {};
	const entries: FormatFanOutEntry[] = [];
	for (const other of others) {
		const next: Partial<PptxElement> = { ...(shared as Partial<PptxElement>) };
		if (!isEmpty(shape) && hasShapeProperties(other)) {
			Object.assign(next, shapeStylePatch(other, shape));
		}
		if (!isEmpty(text) && hasTextProperties(other)) {
			Object.assign(next, textStylePatch(other, text));
		}
		if (!isEmpty(next as Bag)) {
			entries.push({ id: other.id, patch: next });
		}
	}
	return entries;
}

/**
 * Fan a style-only edit out: `changes` is the `shapeStyle` or `textStyle`
 * change the binding applied to the primary (for bindings that hand the pane's
 * style callbacks the changes alone, not a built patch).
 */
export function planStyleFanOut(
	kind: 'shapeStyle' | 'textStyle',
	changes: Bag,
	primary: PptxElement,
	selection: readonly PptxElement[],
): FormatFanOutEntry[] {
	const entries: FormatFanOutEntry[] = [];
	for (const other of targets(primary, selection)) {
		if (kind === 'shapeStyle' && hasShapeProperties(other)) {
			entries.push({ id: other.id, patch: shapeStylePatch(other, changes) });
		} else if (kind === 'textStyle' && hasTextProperties(other)) {
			entries.push({ id: other.id, patch: textStylePatch(other, changes) });
		}
	}
	return entries;
}
