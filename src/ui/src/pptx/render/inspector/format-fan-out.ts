/**
 * Format pane edits: what one edit does to each selected element.
 *
 * A control that knows what the user changed builds its patch with
 * {@link formatEditPatch}: the shared planner evaluates the change against the
 * element's own values (an outline colour turns a line on where there is none,
 * a fill kind gets the defaults it needs, a font change reaches the runs) and
 * remembers the change behind the patch. {@link planFormatFanOut} then runs the
 * same planner over the rest of the selection, so the primary and the others
 * cannot drift. Every binding writes the result in one operation: one undo step.
 *
 * A patch no control described (an opaque one, or a copy of a described one) is
 * compared with the primary instead ({@link formatChangeFromPatch}). That is
 * conservative: only fields whose value the patch changed travel.
 *
 * What fans out: position, size, rotation, flips and opacity; shape style
 * (fill, outline, effects; the tile and stretch of a picture fill); text style
 * including the runs (in a table, of every cell); picture crop, tile or stretch
 * and effects (pictures only); shape adjustments (same preset only); shape type
 * (shapes only); arrowheads (lines only); lists and letter case, on each element's own text. Replacing a picture, a relationship
 * id or a media path never does; a picture that fills a shape does, to shapes. A size
 * takes the members of a group and the rows of a table along. A
 * locked element is skipped; the primary is edited whatever its lock.
 *
 * @module render/inspector/format-fan-out
 */
import type { PptxElement, ShapeStyle, TextStyle } from 'ooxml-core/pptx';
import {
	getShapeType,
	hasShapeProperties,
	hasTextProperties,
	isImageLikeElement,
} from 'ooxml-core/pptx';
import { elementSizePatch } from 'ooxml-core/pptx/editor/render/element-size';

import { canInteractWithElement, isElementLocked } from '../element-locks';
import { shapeStylePatch, strokeColorChange, wholeTextStylePatch } from '../inspector-helpers';
import { MIN_ELEMENT_SIZE } from './element-geometry-fields';
import { describeFormatPatch, formatChangeOf } from './format-change';
import type { FormatChange } from './format-change';
import { isLineFormatElement } from './format-sections';
import { objectFieldsForElement } from './object-field-change';
import { pictureLayoutChange, pictureLayoutPatch } from './picture-layout-fields';
import {
	isPictureFilledShape,
	pictureShapeFillPatch,
	shapeFillStyleOf,
} from './picture-shape-fill';
import { shapeFillModeChange, shapeFillModeOf } from './shape-fill-fields';
import { tableTextStylePatch } from './table-text-style';
import { textChangeForElement } from './text-step-change';

/** One element's share of a multi-selection edit. */
export interface FormatFanOutEntry {
	readonly id: string;
	readonly patch: Partial<PptxElement>;
}

type Bag = Record<string, unknown>;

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
const CROP_FIELDS = ['cropLeft', 'cropTop', 'cropRight', 'cropBottom', 'cropShape'] as const;

/** The patch `change` makes on `element`, described so the rest of a selection follows it. */
export function formatEditPatch(element: PptxElement, change: FormatChange): Partial<PptxElement> {
	return describeFormatPatch(planFor(change, element, element), change);
}

function same(a: unknown, b: unknown): boolean {
	return a === b || JSON.stringify(a) === JSON.stringify(b);
}

/** The keys of `next` (and the dropped keys of `prev`) whose values differ; a drop is `undefined`. */
function changedKeys(prev: object | undefined, next: object | undefined): Bag {
	const before = (prev ?? {}) as Bag;
	const after = (next ?? {}) as Bag;
	const changes: Bag = {};
	for (const key of new Set([...Object.keys(before), ...Object.keys(after)])) {
		if (!same(before[key], after[key])) {
			changes[key] = after[key];
		}
	}
	return changes;
}

const isEmpty = (bag: object | undefined): boolean => !bag || Object.keys(bag).length === 0;

/** The shape-style half of {@link formatChangeFromPatch}. */
function shapeChangeFromPatch(
	primary: PptxElement,
	before: ShapeStyle | undefined,
	next: ShapeStyle | undefined,
): Pick<FormatChange, 'shapeStyle' | 'stroke'> {
	const shape = changedKeys(before, next);
	let stroke: FormatChange['stroke'];
	if (next?.strokeColor && ('strokeColor' in shape || 'strokeColorRef' in shape)) {
		stroke = { color: next.strokeColor, ref: next.strokeColorRef };
		// What the pick itself did to the primary is decided again per element; a width or line
		// kind the edit set on its own (a Quick Style's) travels as set.
		const derived = strokeColorChange(primary, stroke.color, stroke.ref) as Bag;
		for (const key of Object.keys(shape)) {
			if (key in derived && same(shape[key], derived[key])) {
				delete shape[key];
			}
		}
	}
	// The kind goes along with what the fill is made of, not with its transparency.
	if (next && Object.keys(shape).some((key) => key.startsWith('fill') && key !== 'fillOpacity')) {
		shape.fillMode = next.fillMode;
		if ('fillColor' in shape || 'fillColorRef' in shape) {
			shape.fillColorRef = next.fillColorRef;
		}
	}
	return {
		...(isEmpty(shape) ? {} : { shapeStyle: shape as Partial<ShapeStyle> }),
		...(stroke ? { stroke } : {}),
	};
}

/**
 * The change an undescribed edit made to the primary element: what `patch` changed compared
 * with `primary`. Returns null when it changed nothing that fans out.
 */
export function formatChangeFromPatch(
	primary: PptxElement,
	patch: Partial<PptxElement>,
): FormatChange | null {
	const source = primary as unknown as Bag;
	const edit = patch as unknown as Bag;
	const pick = (fields: readonly string[]): Bag =>
		Object.fromEntries(
			fields
				.filter((field) => field in edit && !same(source[field], edit[field]))
				.map((field) => [field, edit[field]]),
		);
	const change: { -readonly [K in keyof FormatChange]: FormatChange[K] } = {};
	const geometry = pick(GEOMETRY_FIELDS);
	if (!isEmpty(geometry)) {
		change.geometry = geometry;
	}
	if (hasShapeProperties(primary) && 'shapeStyle' in edit) {
		Object.assign(
			change,
			shapeChangeFromPatch(primary, primary.shapeStyle, edit.shapeStyle as ShapeStyle | undefined),
		);
	}
	if (hasTextProperties(primary) && 'textStyle' in edit) {
		const text = changedKeys(primary.textStyle, edit.textStyle as TextStyle | undefined);
		if (!isEmpty(text)) {
			change.textStyle = text as Partial<TextStyle>;
		}
	}
	if (isImageLikeElement(primary)) {
		const pictureLayout = pictureLayoutChange(primary, patch);
		if (pictureLayout) {
			change.pictureLayout = pictureLayout;
		}
		const crop = pick(CROP_FIELDS);
		if (!isEmpty(crop)) {
			change.crop = crop;
		}
		if ('imageEffects' in edit) {
			const effects = changedKeys(primary.imageEffects, edit.imageEffects as object | undefined);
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
	return isEmpty(change) ? null : change;
}

/** Whether a picture can fill `element`: a shape or text box, also one that has a picture now. */
export const takesPictureFill = (element: PptxElement): boolean =>
	element.type === 'shape' || element.type === 'text' || isPictureFilledShape(element);

/** The shape-style fields `change` sets on `element`, given what the element has now. */
function shapeFieldsFor(change: FormatChange, element: PptxElement, isPrimary: boolean): Bag {
	// A picture-filled shape shows its own tile or stretch, which a new picture keeps.
	const style = shapeFillStyleOf(element);
	const set: Bag = { ...change.shapeStyle };
	if (change.shapeStyle?.fillMode !== undefined) {
		// Each fill kind needs its defaults, and leaves a slide background fill.
		Object.assign(
			set,
			shapeFillModeChange(style, shapeFillModeOf(change.shapeStyle)),
			change.shapeStyle,
		);
	}
	// A plain colour replaces a theme link, which would win when the deck is saved.
	if (style?.fillColorRef && set.fillColor && set.fillColor !== 'transparent') {
		set.fillColorRef ??= undefined;
	}
	if (style?.strokeColorRef && set.strokeColor) {
		set.strokeColorRef ??= undefined;
	}
	// A picture has a bitmap of its own; only a shape is filled with one.
	if (!isPrimary && set.fillMode === 'image' && !takesPictureFill(element)) {
		for (const key of Object.keys(set).filter((name) => name.startsWith('fill'))) {
			delete set[key];
		}
	}
	if (
		!isPrimary &&
		(!isLineFormatElement(element) || !canInteractWithElement(element, 'changeArrowheads'))
	) {
		for (const key of Object.keys(set).filter((name) => name.startsWith('connector'))) {
			delete set[key];
		}
	}
	return change.stroke
		? { ...strokeColorChange(element, change.stroke.color, change.stroke.ref), ...set }
		: set;
}

/** A connector glued to a shape ends where the shape is, so it takes no size from another element. */
export const isGluedConnector = (element: PptxElement): boolean =>
	element.type === 'connector' &&
	Boolean(
		element.shapeStyle?.connectorStartConnection || element.shapeStyle?.connectorEndConnection,
	);

/** The frame `change` gives `element`, with what goes along with a size. */
function geometryFor({ geometry }: FormatChange, element: PptxElement, isPrimary: boolean): Bag {
	const { width, height, ...rest } = geometry ?? {};
	if (!isPrimary && isGluedConnector(element)) {
		return rest;
	}
	// Only a line can be flat.
	const least = isPrimary || element.type === 'connector' ? 0 : MIN_ELEMENT_SIZE;
	const side = (value: unknown) => (typeof value === 'number' ? Math.max(least, value) : undefined);
	return { ...rest, ...elementSizePatch(element, { width: side(width), height: side(height) }) };
}

/** The patch `change`, made on `primary`, makes on `element` (which can be the primary itself). */
function planFor(
	change: FormatChange,
	primary: PptxElement,
	element: PptxElement,
): Partial<PptxElement> {
	const isPrimary = element === primary;
	const next: Bag = geometryFor(change, element, isPrimary);
	if (hasShapeProperties(element)) {
		const fields = shapeFieldsFor(change, element, isPrimary);
		const picture = pictureShapeFillPatch(element, fields);
		Object.assign(next, picture?.fields);
		const style = picture?.style ?? fields;
		if (!isEmpty(style)) {
			Object.assign(next, shapeStylePatch(element, style));
		}
	}
	if (hasTextProperties(element) && change.textStyle) {
		Object.assign(next, wholeTextStylePatch(element, change.textStyle));
	} else if (change.textStyle) {
		Object.assign(next, tableTextStylePatch(element, change.textStyle));
	}
	if (isImageLikeElement(element)) {
		if (change.pictureLayout) {
			Object.assign(next, pictureLayoutPatch(element, change.pictureLayout));
		}
		if (change.crop && (isPrimary || canInteractWithElement(element, 'crop'))) {
			Object.assign(next, change.crop);
		}
		if (change.imageEffects === null) {
			next.imageEffects = undefined;
		} else if (change.imageEffects) {
			next.imageEffects = { ...element.imageEffects, ...change.imageEffects };
		}
	}
	if (
		'shapeAdjustments' in change &&
		hasShapeProperties(element) &&
		hasShapeProperties(primary) &&
		getShapeType(element.shapeType) === getShapeType(primary.shapeType) &&
		(isPrimary || canInteractWithElement(element, 'adjustHandle'))
	) {
		next.shapeAdjustments = change.shapeAdjustments;
	}
	if (
		change.shapeType !== undefined &&
		element.type === 'shape' &&
		(isPrimary || canInteractWithElement(element, 'changeShapeType'))
	) {
		next.shapeType = change.shapeType;
	}
	return next as Partial<PptxElement>;
}

/**
 * Plan the edit that put `patch` on `primary` for the rest of `selection`: the change the patch
 * was described with, else what it changed. Locked elements and the primary are left out.
 */
export function planFormatFanOut(
	primary: PptxElement,
	patch: Partial<PptxElement>,
	selection: readonly PptxElement[],
): FormatFanOutEntry[] {
	if (selection.length < 2) {
		return [];
	}
	const change = formatChangeOf(patch) ?? formatChangeFromPatch(primary, patch);
	return selection.flatMap((element) => {
		if (!change || element.id === primary.id || isElementLocked(element)) {
			return [];
		}
		// A size or indent step starts from what this element has.
		const made = objectFieldsForElement(change, primary, element);
		const textStyle = made.textStyle && textChangeForElement(made.textStyle, element);
		const own = {
			...planFor(textStyle ? { ...made, textStyle } : made, primary, element),
			...change.rewrite?.(element),
		};
		return isEmpty(own) ? [] : [{ id: element.id, patch: own }];
	});
}
