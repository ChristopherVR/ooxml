import type { PptxElementWithText, TextStyle } from '../../../index';
import { pixelsToPoints, pointsToPixels } from '../../tools/point-units';
import { invalid } from '../errors';
import { findShape, shapeId, textElement, type ShapeModel } from '../model/shapes';
import { plainText } from '../model/text-pieces';
import { replaceSpan } from '../model/text-ranges';
import { queueCall, queueItem } from '../runtime/calls';
import { ClientObject } from '../runtime/client-object';
import type { ObjectMembers, PropertyMember } from '../runtime/object-types';
import { EnumMap, booleanValue, numberValue } from '../runtime/values';
import { Shape } from './shapes';
import { TextRange, type RangeModel } from './text';

export interface FrameModel {
	shape: ShapeModel;
	element: PptxElementWithText;
}

/** The frame of a shape that can hold text. */
export function textFrameOf(shape: ShapeModel): FrameModel | null {
	const element = textElement(shape.element);
	return element && { shape, element };
}

const styleOf = ({ element }: FrameModel): TextStyle => (element.textStyle ??= {});

/** A margin in points. The defaults are those of `a:bodyPr` (0.1 and 0.05 inch). */
const inset = (
	key: 'bodyInsetLeft' | 'bodyInsetTop' | 'bodyInsetRight' | 'bodyInsetBottom',
	fallback: number,
): PropertyMember<FrameModel> => ({
	get: ({ element }) => {
		const pixels = element.textStyle?.[key];
		return pixels === undefined ? fallback : pixelsToPoints(pixels);
	},
	set: (frame, value) => {
		styleOf(frame)[key] = pointsToPixels(numberValue(value, 0));
	},
});

const AUTO_SIZES = new EnumMap<NonNullable<TextStyle['autoFitMode']>>({
	AutoSizeNone: 'none',
	AutoSizeTextToFitShape: 'normal',
	AutoSizeShapeToFitText: 'shrink',
});

const ANCHORS = new EnumMap<'top' | 'middle' | 'bottom'>({
	Top: 'top',
	Middle: 'middle',
	Bottom: 'bottom',
});

/** The public name of an anchor: `Middle`, or `MiddleCentered` for a centred box. */
export function anchorName(anchor: string | undefined, centered: boolean | undefined) {
	const name = ANCHORS.name(anchor ?? 'top');
	return name && centered ? `${name}Centered` : name;
}

export function anchorValue(value: unknown) {
	const text = typeof value === 'string' ? value : '';
	const centered = text.endsWith('Centered');
	return {
		anchor: ANCHORS.stored(centered ? text.slice(0, -'Centered'.length) : value),
		centered,
	};
}

export class TextFrame extends ClientObject {
	/** A `ShapeAutoSize`. */
	declare autoSizeSetting: string | null;
	/** Points. */
	declare bottomMargin: number;
	declare leftMargin: number;
	declare rightMargin: number;
	declare topMargin: number;
	declare readonly hasText: boolean;
	/** A `TextVerticalAlignment`. */
	declare verticalAlignment: string | null;
	declare wordWrap: boolean;
	declare readonly textRange: TextRange;

	static readonly members: ObjectMembers<FrameModel> = {
		properties: {
			autoSizeSetting: {
				get: ({ element }) => AUTO_SIZES.name(element.textStyle?.autoFitMode ?? 'none'),
				set: (frame, value) => {
					const mode = AUTO_SIZES.stored(value);
					Object.assign(styleOf(frame), {
						autoFit: mode !== 'none',
						autoFitMode: mode,
						autoFitFontScale: undefined,
						autoFitLineSpacingReduction: undefined,
					});
				},
			},
			bottomMargin: inset('bodyInsetBottom', 3.6),
			leftMargin: inset('bodyInsetLeft', 7.2),
			rightMargin: inset('bodyInsetRight', 7.2),
			topMargin: inset('bodyInsetTop', 3.6),
			hasText: { get: ({ element }) => plainText(element).length > 0 },
			verticalAlignment: {
				get: ({ element }) =>
					anchorName(element.textStyle?.vAlign, element.textStyle?.anchorCenter),
				set: (frame, value) => {
					const { anchor, centered } = anchorValue(value);
					Object.assign(styleOf(frame), { vAlign: anchor, anchorCenter: centered });
				},
			},
			wordWrap: {
				get: ({ element }) => element.textStyle?.textWrap !== 'none',
				set: (frame, value) => {
					styleOf(frame).textWrap = booleanValue(value) ? 'square' : 'none';
				},
			},
		},
		navigation: {
			textRange: {
				type: () => TextRange,
				get: ({ shape, element }): RangeModel => ({
					shape,
					element,
					extent: undefined,
					move: (extent) => {
						const all = plainText(element).length;
						if (extent.start !== 0 || extent.end !== all)
							throw invalid('Use getSubstring for a part of the text');
					},
				}),
			},
		},
	};

	deleteText(): void {
		queueCall<FrameModel>(this, 'deleteText', [], ({ element }) =>
			replaceSpan(element, undefined, ''),
		);
	}

	getParentShape(): Shape {
		return queueItem<FrameModel, string, Shape>(this, Shape, 'getParentShape', [], {
			pick: ({ shape }) => shapeId(shape),
			find: ({ shape }, id) => findShape(shape.owner, id),
		});
	}
}
