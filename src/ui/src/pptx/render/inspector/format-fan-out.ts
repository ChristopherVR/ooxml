/**
 * Multi-selection edits in the Format pane: what an edit of the primary
 * element does to the other selected elements.
 *
 * One shared planner turns the intended change (the fields a control set,
 * explicit `undefined` included) into one patch per other element, evaluated
 * against that element's own current values: a solid fill replaces a gradient
 * or theme reference, an outline colour turns a line on where there is none,
 * a font change reaches the text runs. Bindings that only hold the primary's
 * finished patch pass it through {@link formatChangeFromPatch}, which keeps the
 * fields the patch changed on the primary. Every binding writes the result in
 * one operation, so the edit is one undo step.
 *
 * What fans out: position, size, rotation, flips and opacity; shape style
 * (fill, outline, effects); text style including the runs; picture crop and
 * effects (pictures only); shape adjustments (same preset only); shape type
 * (shapes only). A picture replacement, relationship id or media path never
 * does. A locked element is skipped; the primary is edited whatever its lock.
 *
 * Limit: through {@link formatChangeFromPatch} a field is "changed" when its
 * value differs from the primary's, so typing the primary's own value into a
 * field the others disagree on does not change them.
 *
 * @module render/inspector/format-fan-out
 */
import type { PptxElement, PptxThemeColorRef, TextStyle } from 'ooxml-core/pptx';
import {
	getShapeType,
	hasShapeProperties,
	hasTextProperties,
	isImageLikeElement,
} from 'ooxml-core/pptx';

import { isElementLocked } from '../element-locks';
import { shapeStylePatch, strokeColorChange, textStylePatch } from '../inspector-helpers';
import { applyTextStyleUpdate } from '../text-style-update';

/** One element's share of a multi-selection edit. */
export interface FormatFanOutEntry {
	readonly id: string;
	readonly patch: Partial<PptxElement>;
}

type Bag = Record<string, unknown>;

/** The intended change of a Format pane edit. */
export interface FormatChange {
	/** Shape-style fields as the control set them (a key present with `undefined` clears it). */
	readonly shapeStyle?: Bag;
	/** An outline colour pick, evaluated per element (a shape with no line gets one). */
	readonly stroke?: { readonly color: string; readonly ref?: PptxThemeColorRef | undefined };
	readonly textStyle?: Partial<TextStyle>;
	/** Whether the text change reaches the runs too (default true), not only the body style. */
	readonly runLevel?: boolean;
	/** Top-level fields every element has (`x`, `y`, `width`, `height`, `rotation`, flips, `opacity`). */
	readonly geometry?: Bag;
	/** Picture fields: `cropLeft`/`Top`/`Right`/`Bottom`. */
	readonly crop?: Bag;
	readonly imageEffects?: Bag;
	readonly shapeAdjustments?: Record<string, number> | undefined;
	readonly shapeType?: string;
}

const GEOMETRY_FIELDS = [
	'x',
	'y',
	'width',
	'height',
	'rotation',
	'flipHorizontal',
	'flipVertical',
	'opacity',
] as const;
const CROP_FIELDS = ['cropLeft', 'cropTop', 'cropRight', 'cropBottom'] as const;
/** The line fields {@link strokeColorChange} decides per element. */
const STROKE_FIELDS = ['strokeColor', 'strokeColorRef', 'strokeWidth', 'strokeFillMode'];

function same(a: unknown, b: unknown): boolean {
	return a === b || JSON.stringify(a) === JSON.stringify(b);
}

/** The keys of `next` (and the dropped keys of `prev`) whose values differ; a drop is `undefined`. */
function changedKeys(prev: Bag | undefined, next: Bag | undefined): Bag {
	const changes: Bag = {};
	for (const key of new Set([...Object.keys(prev ?? {}), ...Object.keys(next ?? {})])) {
		if (!same(prev?.[key], next?.[key])) {
			changes[key] = next?.[key];
		}
	}
	return changes;
}

const isEmpty = (bag: Bag | undefined): boolean => !bag || Object.keys(bag).length === 0;

/**
 * The change an edit made to the primary element: what `patch` changed compared with `primary`.
 * Returns null when it changed nothing that fans out.
 */
export function formatChangeFromPatch(
	primary: PptxElement,
	patch: Partial<PptxElement>,
): FormatChange | null {
	if (!patch) {
		return null;
	}
	const source = primary as unknown as Bag;
	const edit = patch as unknown as Bag;
	const pick = (fields: readonly string[]): Bag => {
		const out: Bag = {};
		for (const field of fields) {
			if (field in edit && !same(source[field], edit[field])) {
				out[field] = edit[field];
			}
		}
		return out;
	};
	const change: { -readonly [K in keyof FormatChange]: FormatChange[K] } = {};
	const geometry = pick(GEOMETRY_FIELDS);
	if (!isEmpty(geometry)) {
		change.geometry = geometry;
	}
	if (hasShapeProperties(primary) && 'shapeStyle' in edit) {
		const next = edit.shapeStyle as Bag | undefined;
		const shape = changedKeys(primary.shapeStyle as Bag | undefined, next);
		if ('strokeColor' in shape || 'strokeColorRef' in shape) {
			change.stroke = {
				color: String(next?.strokeColor ?? ''),
				ref: next?.strokeColorRef as PptxThemeColorRef | undefined,
			};
			for (const key of STROKE_FIELDS) {
				delete shape[key];
			}
		}
		// A fill edit carries the mode (and the colour reference) with it, whatever the primary had.
		if (Object.keys(shape).some((key) => key.startsWith('fill')) && next) {
			shape.fillMode = next.fillMode;
			if ('fillColor' in shape || 'fillColorRef' in shape) {
				shape.fillColorRef = next.fillColorRef;
			}
		}
		if (!isEmpty(shape)) {
			change.shapeStyle = shape;
		}
	}
	if (hasTextProperties(primary) && 'textStyle' in edit) {
		const text = changedKeys(
			primary.textStyle as Bag | undefined,
			edit.textStyle as Bag | undefined,
		);
		if (!isEmpty(text)) {
			change.textStyle = text as Partial<TextStyle>;
		}
	}
	if (isImageLikeElement(primary)) {
		const crop = pick(CROP_FIELDS);
		if (!isEmpty(crop)) {
			change.crop = crop;
		}
		if ('imageEffects' in edit) {
			const effects = changedKeys(
				primary.imageEffects as Bag | undefined,
				edit.imageEffects as Bag | undefined,
			);
			if (!isEmpty(effects)) {
				change.imageEffects = effects;
			}
		}
	}
	if ('shapeAdjustments' in edit && !same(source.shapeAdjustments, edit.shapeAdjustments)) {
		change.shapeAdjustments = edit.shapeAdjustments as Record<string, number> | undefined;
	}
	if (primary.type === 'shape' && 'shapeType' in edit && edit.shapeType !== source.shapeType) {
		change.shapeType = edit.shapeType as string;
	}
	return Object.keys(change).length === 0 ? null : change;
}

function planFor(
	change: FormatChange,
	primary: PptxElement,
	other: PptxElement,
): Partial<PptxElement> {
	const next: Bag = { ...change.geometry };
	if (hasShapeProperties(other) && (change.shapeStyle || change.stroke)) {
		const style: Bag = { ...change.shapeStyle };
		if (change.stroke) {
			Object.assign(style, strokeColorChange(other, change.stroke.color, change.stroke.ref));
		}
		Object.assign(next, shapeStylePatch(other, style));
	}
	if (hasTextProperties(other) && change.textStyle) {
		Object.assign(
			next,
			change.runLevel === false
				? textStylePatch(other, change.textStyle)
				: applyTextStyleUpdate(other, change.textStyle, null).patch,
		);
	}
	if (isImageLikeElement(other)) {
		Object.assign(next, change.crop);
		if (change.imageEffects) {
			next.imageEffects = { ...(other.imageEffects as Bag | undefined), ...change.imageEffects };
		}
	}
	const otherShape = other as unknown as Bag;
	const primaryShape = primary as unknown as Bag;
	if (
		'shapeAdjustments' in change &&
		hasShapeProperties(other) &&
		hasShapeProperties(primary) &&
		getShapeType(otherShape.shapeType as string | undefined) ===
			getShapeType(primaryShape.shapeType as string | undefined)
	) {
		next.shapeAdjustments = change.shapeAdjustments;
	}
	if (change.shapeType !== undefined && other.type === 'shape') {
		next.shapeType = change.shapeType;
	}
	return next as Partial<PptxElement>;
}

/** Plan `change` for the rest of `selection`; locked elements and the primary are left out. */
export function planFormatChange(
	change: FormatChange | null,
	primary: PptxElement,
	selection: readonly PptxElement[],
): FormatFanOutEntry[] {
	if (!change) {
		return [];
	}
	const entries: FormatFanOutEntry[] = [];
	for (const other of selection) {
		if (other.id === primary.id || isElementLocked(other)) {
			continue;
		}
		const patch = planFor(change, primary, other);
		if (!isEmpty(patch as Bag)) {
			entries.push({ id: other.id, patch });
		}
	}
	return entries;
}

/** Fan the finished `patch` of `primary` out to the rest of `selection`. */
export function planFormatFanOut(
	primary: PptxElement,
	patch: Partial<PptxElement>,
	selection: readonly PptxElement[],
): FormatFanOutEntry[] {
	return planFormatChange(formatChangeFromPatch(primary, patch), primary, selection);
}

/** Fan a style-only change out (bindings whose callbacks hold the changes alone). */
export function planStyleFanOut(
	kind: 'shapeStyle' | 'textStyle',
	changes: Bag,
	primary: PptxElement,
	selection: readonly PptxElement[],
): FormatFanOutEntry[] {
	return planFormatChange(
		kind === 'shapeStyle' ? { shapeStyle: changes } : { textStyle: changes as Partial<TextStyle> },
		primary,
		selection,
	);
}
