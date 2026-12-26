/**
 * The fields a multi-selection disagrees on, one by one, and giving the
 * primary element's value to the others. A number box or drop-down is empty where
 * the selection disagrees (`mixed-target.ts`), and the other controls look mixed
 * (`mixed-control.ts`) and hold the primary's value; to give that value to all, each
 * section lists its mixed fields with an action that applies the shown value to
 * the whole selection as one edit (`<pptx-ui-format-section>`'s `mixedFields`).
 *
 * A field is listed without an action where the primary has no value of its own
 * to give (it inherits one), or where the value cannot travel (a picture at a web
 * address, a size where a glued connector or an ink drawing is selected).
 *
 * @module render/inspector/format-mixed-fields
 */
import type { PptxElement, ShapeStyle, TextStyle } from 'ooxml-core/pptx';
import {
	getShapeType,
	hasShapeProperties,
	hasTextProperties,
	isImageLikeElement,
} from 'ooxml-core/pptx';

import type { FormatChange } from './format-change';
import { formatEditPatch, isGluedConnector, takesPictureFill } from './format-fan-out';
import { formatMixedValue, isFormatSectionMixed } from './format-section-mixed';
import type { FormatSectionId } from './format-sections';
import { PICTURE_EFFECT_SECTIONS } from './picture-effect-fields';
import { PICTURE_ADJUSTMENT_SECTION, PICTURE_CROP_SECTION } from './picture-fields';
import { pictureFillOf } from './picture-shape-fill';
import { SHAPE_EFFECT_SECTIONS } from './shape-effect-sections';
import { shapeFillModeOf } from './shape-fill-fields';
import { tableTextStyleOf } from './table-text-style';

interface MixedField {
	readonly id: string;
	readonly labelKey: string;
	/** What is compared; `undefined` when the element has no such value. */
	read(element: PptxElement): unknown;
	/** The change that gives the primary's value to a selection, when it has one to give. */
	change(primary: PptxElement, selection: readonly PptxElement[]): FormatChange | undefined;
}

/** One mixed field as `<pptx-ui-format-section>` draws it. */
export interface FormatMixedFieldItem {
	id: string;
	label: string;
	/** The caption of the action; absent when the value cannot be given to the others. */
	action?: string;
}

const shapeOf = (element: PptxElement): ShapeStyle | undefined =>
	hasShapeProperties(element) ? element.shapeStyle : undefined;
const textOf = (element: PptxElement): Partial<TextStyle> | undefined =>
	hasTextProperties(element) ? element.textStyle : tableTextStyleOf(element);

function shapeField<K extends keyof ShapeStyle>(
	key: K,
	labelKey: string,
	fallback?: ShapeStyle[K],
): MixedField {
	const read = (element: PptxElement) => shapeOf(element)?.[key] ?? fallback;
	return {
		id: key,
		labelKey,
		read,
		change: (primary) => {
			const value = read(primary);
			return value === undefined ? undefined : { shapeStyle: { [key]: value } };
		},
	};
}

function textField<K extends keyof TextStyle>(
	key: K,
	labelKey: string,
	fallback?: TextStyle[K],
	/** Fields that go with it (a colour's theme link), cleared where the primary has none. */
	along: readonly (keyof TextStyle)[] = [],
): MixedField {
	const read = (element: PptxElement) => textOf(element)?.[key] ?? fallback;
	return {
		id: key,
		labelKey,
		read,
		change: (primary) => {
			const value = read(primary);
			if (value === undefined) {
				return undefined;
			}
			const own = textOf(primary);
			return {
				textStyle: {
					[key]: value,
					...Object.fromEntries(along.map((name) => [name, own?.[name]])),
				},
			};
		},
	};
}

function geometryField(
	key: 'rotation' | 'flipHorizontal' | 'flipVertical',
	labelKey: string,
	fallback: number | boolean,
): MixedField {
	const read = (element: PptxElement) => element[key] ?? fallback;
	return { id: key, labelKey, read, change: (primary) => ({ geometry: { [key]: read(primary) } }) };
}

/** Elements a size can be given to, with the members of a group and the rows of a table. */
const SIZED: ReadonlySet<PptxElement['type']> = new Set([
	'text',
	'shape',
	'image',
	'picture',
	'media',
	'chart',
	'ole',
	'group',
	'table',
	'smartArt',
	'connector',
]);

function sizeField(key: 'width' | 'height'): MixedField {
	return {
		id: key,
		labelKey: `pptx.arrange.${key}`,
		read: (element) => Math.round(element[key] * 100) / 100,
		change: (primary, selection) =>
			selection.every(
				(element) => SIZED.has(element.type) && (element === primary || !isGluedConnector(element)),
			)
				? { geometry: { [key]: primary[key] } }
				: undefined,
	};
}

/** The style keys of `selection` that `belongs` picks, with the primary's values. */
function styleGroup(
	primary: PptxElement,
	selection: readonly PptxElement[],
	belongs: (key: string) => boolean,
): FormatChange {
	const own = (shapeOf(primary) ?? {}) as Record<string, unknown>;
	const keys = new Set(selection.flatMap((element) => Object.keys(shapeOf(element) ?? {})));
	return {
		shapeStyle: Object.fromEntries([...keys].filter(belongs).map((key) => [key, own[key]])),
	};
}

/** The fill itself: not its transparency, picture, or the style matrix entry behind it. */
const isFillKey = (key: string): boolean =>
	/^fill(?:Mode|Color|Gradient|Pattern)/.test(key) || key === 'useBackgroundFill';

const FILL: MixedField = {
	id: 'fill',
	labelKey: 'pptx.inspector.fill',
	read: (element) => {
		const style = shapeOf(element);
		const picture = pictureFillOf(element);
		if (picture) {
			// What the shape had before the picture is not seen.
			return picture;
		}
		return [
			shapeFillModeOf(style),
			style?.fillColor,
			style?.fillGradientStops,
			style?.fillGradientAngle,
			style?.fillGradientType,
			style?.fillPatternPreset,
			style?.fillPatternBackgroundColor,
			style?.fillImageUrl,
		];
	},
	change: (primary, selection) => {
		const style = shapeOf(primary);
		// Without a kind of its own the shape takes the theme's fill, which is no value to give.
		const mode = style?.fillMode ?? (style?.fillColor ? 'solid' : undefined);
		if (!mode) {
			return undefined;
		}
		if (shapeFillModeOf(style) === 'image') {
			const pictureFill = pictureFillOf(primary);
			return pictureFill && selection.some((other) => other !== primary && takesPictureFill(other))
				? // The primary's own picture is left as it is.
					{ shapeStyle: { fillImageRotWithShape: style?.fillImageRotWithShape }, pictureFill }
				: undefined;
		}
		const { shapeStyle } = styleGroup(primary, selection, isFillKey);
		return { shapeStyle: { ...shapeStyle, fillMode: mode } };
	},
};

/** What a gradient or pattern line is made of, its colour included. */
const isLineFillKey = (key: string): boolean =>
	/^stroke(?:FillMode|Color|Gradient|Pattern)/.test(key);

const LINE_COLOR: MixedField = {
	id: 'strokeColor',
	labelKey: 'pptx.inspector.color',
	read: (element) => {
		const style = shapeOf(element);
		return [
			style?.strokeFillMode ?? 'solid',
			style?.strokeColor,
			style?.strokeGradientStops,
			style?.strokeGradientAngle,
			style?.strokeGradientType,
			style?.strokePatternPreset,
			style?.strokePatternBackgroundColor,
		];
	},
	change: (primary, selection) => {
		const style = shapeOf(primary);
		const mode = style?.strokeFillMode ?? 'solid';
		if (mode === 'gradient' || mode === 'pattern') {
			return styleGroup(primary, selection, isLineFillKey);
		}
		const solid = mode === 'solid';
		return solid && style?.strokeColor && style.strokeColor !== 'transparent'
			? { stroke: { color: style.strokeColor, ref: style.strokeColorRef } }
			: undefined;
	},
};

const EFFECT_KEYS: Readonly<Record<string, RegExp>> = {
	outerShadow: /^shadow/,
	innerShadow: /^innerShadow/,
	glow: /^glow/,
	softEdge: /^softEdge/,
	reflection: /^reflection/,
	blur: /^blur/,
};

/** The bevel shares its object with the depth of the shape, which each element keeps. */
function bevelChange(primary: PptxElement): FormatChange {
	const shape3d = shapeOf(primary)?.shape3d;
	return {
		shapeStyle: { shape3d },
		bevel: {
			bevelTopType: shape3d?.bevelTopType,
			bevelTopWidth: shape3d?.bevelTopWidth,
			bevelTopHeight: shape3d?.bevelTopHeight,
		},
	};
}

const EFFECTS: readonly MixedField[] = SHAPE_EFFECT_SECTIONS.map((section) => ({
	id: section.id,
	labelKey: section.labelKey ?? '',
	read: (element) => {
		const style = shapeOf(element);
		return section.toggle?.isOn(style) ? section.fields.map((field) => field.read(style)) : false;
	},
	change: (primary, selection) => {
		if (section.id === 'bevel') {
			return bevelChange(primary);
		}
		const keys = EFFECT_KEYS[section.id];
		return keys && styleGroup(primary, selection, (key) => keys.test(key));
	},
}));

/** Where a picture descriptor keeps its value in `imageEffects`, when not under its own id. */
const IMAGE_EFFECT_KEYS: Readonly<Record<string, string>> = {
	transparency: 'alphaModFix',
	pictureColorWash: 'colorWash',
	pictureRecolor: 'clrChange',
	pictureDuotone: 'duotone',
};

function imageEffectChange(primary: PptxElement, id: string): FormatChange | undefined {
	const key = IMAGE_EFFECT_KEYS[id] ?? id;
	const effects = isImageLikeElement(primary) ? primary.imageEffects : undefined;
	return { imageEffects: { [key]: (effects as Record<string, unknown> | undefined)?.[key] } };
}

const PICTURE: readonly MixedField[] = [
	...PICTURE_ADJUSTMENT_SECTION.fields.map((field): MixedField => ({
		id: field.id,
		labelKey: field.labelKey,
		read: (element) => field.read(element),
		change: (primary) => imageEffectChange(primary, field.id),
	})),
	...PICTURE_EFFECT_SECTIONS.map((section): MixedField => ({
		id: section.id,
		labelKey: section.labelKey ?? '',
		read: (element) =>
			section.toggle?.isOn(element) ? section.fields.map((field) => field.read(element)) : false,
		change: (primary) => imageEffectChange(primary, section.id),
	})),
	{
		id: 'artisticEffect',
		labelKey: 'pptx.image.artisticEffects',
		read: (element) =>
			(isImageLikeElement(element) ? element.imageEffects?.artisticEffect : undefined) ?? 'none',
		change: (primary) => {
			const effects = isImageLikeElement(primary) ? primary.imageEffects : undefined;
			return {
				imageEffects: {
					artisticEffect: effects?.artisticEffect,
					artisticRadius: effects?.artisticRadius,
					artisticParams: effects?.artisticParams,
				},
			};
		},
	},
	{
		id: 'crop',
		labelKey: 'pptx.image.crop',
		read: (element) => PICTURE_CROP_SECTION.fields.map((field) => field.read(element)),
		change: (primary) =>
			isImageLikeElement(primary)
				? {
						crop: {
							cropLeft: primary.cropLeft,
							cropTop: primary.cropTop,
							cropRight: primary.cropRight,
							cropBottom: primary.cropBottom,
						},
					}
				: undefined,
	},
];

const SHAPE_TYPE: MixedField = {
	id: 'shapeType',
	labelKey: 'pptx.insert.shapeType',
	read: (element) =>
		element.type === 'shape' ? getShapeType(element.shapeType) : { type: element.type },
	change: (primary) =>
		primary.type === 'shape' && primary.shapeType && !primary.pathData
			? { shapeType: primary.shapeType }
			: undefined,
};

const FIELDS: Partial<Record<FormatSectionId, readonly MixedField[]>> = {
	fill: [FILL, shapeField('fillOpacity', 'pptx.inspector.opacity', 1)],
	outline: [
		LINE_COLOR,
		shapeField('strokeWidth', 'pptx.strokeEffects.strokeWidth'),
		shapeField('strokeDash', 'pptx.stroke.dash', 'solid'),
		shapeField('strokeOpacity', 'pptx.strokeEffects.strokeOpacity', 1),
		shapeField('compoundLine', 'pptx.strokeEffects.compoundLine', 'sng'),
		shapeField('lineJoin', 'pptx.strokeEffects.lineJoin', 'round'),
		shapeField('lineCap', 'pptx.strokeEffects.lineCap', 'flat'),
	],
	effects: EFFECTS,
	picture: PICTURE,
	font: [
		textField('fontFamily', 'pptx.textPanel.font'),
		textField('fontSize', 'pptx.textPanel.size'),
		textField('color', 'pptx.textPanel.color', undefined, ['colorRef']),
		textField('bold', 'pptx.textPanel.bold', false),
		textField('italic', 'pptx.textPanel.italic', false),
		textField('underline', 'pptx.textPanel.underline', false),
		textField('characterSpacing', 'pptx.textAdvanced.characterSpacing', 0),
	],
	paragraph: [
		textField('align', 'pptx.textPanel.horizontalAlign', 'left'),
		textField('lineSpacing', 'pptx.paragraph.lineSpacing', undefined, ['lineSpacingExactPt']),
		textField('paragraphMarginLeft', 'pptx.textAdvanced.marginLeft', 0),
		textField('paragraphIndent', 'pptx.textAdvanced.indent', 0),
		textField('paragraphSpacingBefore', 'pptx.textAdvanced.spaceBefore', 0),
		textField('paragraphSpacingAfter', 'pptx.textAdvanced.spaceAfter', 0),
	],
	arrange: [
		SHAPE_TYPE,
		sizeField('width'),
		sizeField('height'),
		geometryField('rotation', 'pptx.arrange.rotation', 0),
		geometryField('flipHorizontal', 'pptx.arrange.flipHorizontally', false),
		geometryField('flipVertical', 'pptx.arrange.flipVertically', false),
	],
};

/** The fields of `section` the selection (primary first) disagrees on, labelled with `t`. */
export function formatMixedFields(
	selection: readonly PptxElement[],
	section: FormatSectionId,
	t: (key: string) => string,
): FormatMixedFieldItem[] {
	const primary = selection[0];
	if (!primary || selection.length < 2) {
		return [];
	}
	return (FIELDS[section] ?? [])
		.filter((field) => formatMixedValue(selection, (element) => field.read(element)).mixed)
		.map((field) => ({
			id: field.id,
			label: t(field.labelKey),
			...(field.change(primary, selection) ? { action: t('pptx.formatPane.applyToAll') } : {}),
		}));
}

/**
 * The described patch that writes the primary's value of a mixed field, for the binding's normal
 * Format pane edit: the primary keeps what it has and the rest of the selection follows.
 */
export function formatMixedFieldPatch(
	selection: readonly PptxElement[],
	section: FormatSectionId,
	fieldId: string,
): Partial<PptxElement> | undefined {
	const primary = selection[0];
	const field = FIELDS[section]?.find((candidate) => candidate.id === fieldId);
	const change = primary && field?.change(primary, selection);
	return change && formatEditPatch(primary, change);
}

/** A `<pptx-ui-format-section>`, as far as mixed values go. */
export interface FormatMixedHost {
	mixed: boolean;
	mixedLabel: string;
	mixedHint: string;
	mixedFields: readonly FormatMixedFieldItem[];
}

/** What a section shows of the values its selection disagrees on; assign it to the element. */
export function formatMixedProps(
	selection: readonly PptxElement[],
	section: FormatSectionId,
	t: (key: string) => string,
): FormatMixedHost {
	const mixedFields = formatMixedFields(selection, section, t);
	return {
		mixed: mixedFields.length > 0 || isFormatSectionMixed(selection, section),
		mixedLabel: t('pptx.formatPane.mixed'),
		mixedHint: t('pptx.formatPane.mixedHint'),
		mixedFields,
	};
}
