/**
 * An edit of one part of a style field that holds an object or a list: the bevel of a shape's 3-D
 * format, the depth of its text, one gradient stop. The control writes the whole object of the
 * element it was made on; on another element only the edited part changes.
 *
 * @module render/inspector/object-field-change
 */
import type { PptxElement, ShapeStyle, TextStyle } from 'ooxml-core/pptx';
import { hasShapeProperties, hasTextProperties } from 'ooxml-core/pptx';

import { text3dFieldsPatch, text3dInheritsFromTemplate } from '../text-3d-fields';
import type { FormatChange } from './format-change';
import { shapeFillModeOf } from './shape-fill-fields';
import { gradientStopEditOf } from './shape-fill-stops';

type Bag = Record<string, unknown>;

const same = (a: unknown, b: unknown): boolean => JSON.stringify(a) === JSON.stringify(b);

/** `value` without the keys that hold nothing; undefined when none is left. */
function defined<T extends object>(value: T): T | undefined {
	const kept = Object.entries(value).filter(([, entry]) => entry !== undefined);
	return kept.length ? (Object.fromEntries(kept) as T) : undefined;
}

/** `own` with the keys that `next` changed in `before`. */
function withEditedKeys<T extends object>(
	own: T | undefined,
	before: T | undefined,
	next: T,
): T | undefined {
	const [from, to] = [(before ?? {}) as Bag, next as Bag];
	const edited = [...new Set([...Object.keys(from), ...Object.keys(to)])].filter(
		(key) => !same(from[key], to[key]),
	);
	return edited.length
		? ({ ...own, ...Object.fromEntries(edited.map((key) => [key, to[key]])) } as T)
		: own;
}

function shapeStyleFor(
	change: FormatChange,
	primary: PptxElement,
	element: PptxElement,
): Partial<ShapeStyle> | undefined {
	if (change.pictureFill) {
		return { fillMode: 'image', ...change.pictureFill };
	}
	const next = { ...change.shapeStyle };
	const own = hasShapeProperties(element) ? element.shapeStyle : undefined;
	if (change.bevel) {
		next.shape3d = defined({ ...own?.shape3d, ...change.bevel });
	} else if (next.shape3d) {
		const before = hasShapeProperties(primary) ? primary.shapeStyle?.shape3d : undefined;
		next.shape3d = withEditedKeys(own?.shape3d, before, next.shape3d);
	}
	const editStop = gradientStopEditOf(next.fillGradientStops);
	if (editStop && shapeFillModeOf(own) === 'gradient') {
		const stops = editStop(own);
		if (stops) {
			next.fillGradientStops = stops;
		} else {
			// It has no such stop, or could not spare it.
			delete next.fillGradientStops;
		}
	}
	return next;
}

function textStyleFor(
	textStyle: Partial<TextStyle>,
	primary: PptxElement,
	element: PptxElement,
): Partial<TextStyle> {
	const own = hasTextProperties(element) ? element.textStyle?.text3d : undefined;
	const before = hasTextProperties(primary) ? primary.textStyle?.text3d : undefined;
	const text3d = textStyle.text3d && withEditedKeys(own, before, textStyle.text3d);
	return textStyle.text3d && !text3d
		? textStyle
		: { ...textStyle, ...text3dFieldsPatch(text3d, text3dInheritsFromTemplate(element)) };
}

/** `change`, made on `primary`, with its objects as the same edit leaves them on `element`. */
export function objectFieldsForElement(
	change: FormatChange,
	primary: PptxElement,
	element: PptxElement,
): FormatChange {
	const { shapeStyle, textStyle, bevel, pictureFill } = change;
	const shape =
		bevel ||
		pictureFill ||
		shapeStyle?.shape3d ||
		gradientStopEditOf(shapeStyle?.fillGradientStops);
	const text = textStyle && 'text3d' in textStyle;
	return shape || text
		? {
				...change,
				...(shape ? { shapeStyle: shapeStyleFor(change, primary, element) } : {}),
				...(text ? { textStyle: textStyleFor(textStyle, primary, element) } : {}),
			}
		: change;
}
