/**
 * The picture or texture fill fields of the Fill section: Tile picture as
 * texture (the Stretch / Tile select), the tile's Offset X/Y, Scale X/Y,
 * Alignment and Mirror type (`a:tile tx ty sx sy algn flip`), and the stretch
 * offsets (`a:stretch/a:fillRect`), read from and written to
 * `ShapeStyle.fillImageLayout`.
 *
 * Offsets show in points as PowerPoint's pane does (the model keeps px);
 * scales and stretch offsets in percent.
 *
 * @module render/inspector/shape-fill-picture-fields
 */
import type { PptxImageLayout, ShapeStyle } from 'ooxml-core/pptx';

import type { InspectorFieldDescriptor, InspectorFieldOption } from './inspector-field-model';
import type { ShapeFillTarget } from './shape-fill-fields';

type PictureField = InspectorFieldDescriptor<ShapeFillTarget, Partial<ShapeStyle>>;

const PT_PER_PX = 0.75;

const TILE_KEYS = [
	'tileOffsetX',
	'tileOffsetY',
	'tileScaleX',
	'tileScaleY',
	'tileFlip',
	'tileAlignment',
] as const;
const FILL_RECT_KEYS = ['fillRectLeft', 'fillRectTop', 'fillRectRight', 'fillRectBottom'] as const;

/** The tile a picture fill gets when it starts tiling (PowerPoint's defaults). */
export const DEFAULT_PICTURE_TILE: PptxImageLayout = {
	tileOffsetX: 0,
	tileOffsetY: 0,
	tileScaleX: 1,
	tileScaleY: 1,
	tileAlignment: 'tl',
	tileFlip: 'none',
};

const IMAGE_MODE_OPTIONS: readonly InspectorFieldOption[] = [
	{ value: 'stretch', labelKey: 'pptx.image.stretch' },
	{ value: 'tile', labelKey: 'pptx.image.tile' },
];

const ALIGNMENT_OPTIONS: readonly InspectorFieldOption[] = [
	{ value: 'tl', labelKey: 'pptx.pictureFill.alignTopLeft' },
	{ value: 't', labelKey: 'pptx.pictureFill.alignTop' },
	{ value: 'tr', labelKey: 'pptx.pictureFill.alignTopRight' },
	{ value: 'l', labelKey: 'pptx.pictureFill.alignLeft' },
	{ value: 'ctr', labelKey: 'pptx.pictureFill.alignCenter' },
	{ value: 'r', labelKey: 'pptx.pictureFill.alignRight' },
	{ value: 'bl', labelKey: 'pptx.pictureFill.alignBottomLeft' },
	{ value: 'b', labelKey: 'pptx.pictureFill.alignBottom' },
	{ value: 'br', labelKey: 'pptx.pictureFill.alignBottomRight' },
];

const MIRROR_OPTIONS: readonly InspectorFieldOption[] = [
	{ value: 'none', labelKey: 'pptx.pictureFill.mirrorNone' },
	{ value: 'x', labelKey: 'pptx.pictureFill.mirrorHorizontal' },
	{ value: 'y', labelKey: 'pptx.pictureFill.mirrorVertical' },
	{ value: 'xy', labelKey: 'pptx.pictureFill.mirrorBoth' },
];

const layoutOf = (style: ShapeFillTarget): PptxImageLayout => style?.fillImageLayout ?? {};

/** `layout` without the fields named by `keys`. */
function without(
	layout: PptxImageLayout,
	keys: readonly (keyof PptxImageLayout)[],
): PptxImageLayout {
	const out: PptxImageLayout = { ...layout };
	for (const key of keys) {
		delete out[key];
	}
	return out;
}

/**
 * The style change that makes the picture fill tile or stretch. Tiling starts
 * from PowerPoint's defaults (keeping tile fields already set) and drops the
 * stretch offsets; stretching drops the tile fields.
 */
export function pictureFillModeChange(
	style: ShapeFillTarget,
	mode: 'stretch' | 'tile',
): Partial<ShapeStyle> {
	const layout = layoutOf(style);
	if (mode === 'tile') {
		return {
			fillImageMode: 'tile',
			fillImageLayout: { ...DEFAULT_PICTURE_TILE, ...without(layout, FILL_RECT_KEYS) },
		};
	}
	return { fillImageMode: 'stretch', fillImageLayout: without(layout, TILE_KEYS) };
}

const isPicture = (style: ShapeFillTarget): boolean =>
	style?.fillMode === 'image' && !style.useBackgroundFill;
const isTiled = (style: ShapeFillTarget): boolean =>
	isPicture(style) && style?.fillImageMode === 'tile';
const isStretched = (style: ShapeFillTarget): boolean =>
	isPicture(style) && style?.fillImageMode !== 'tile';

/** A patch setting one layout field. */
const setLayout = (style: ShapeFillTarget, changes: PptxImageLayout): Partial<ShapeStyle> => ({
	fillImageLayout: { ...layoutOf(style), ...changes },
});

function offsetField(
	id: string,
	testId: string,
	key: 'tileOffsetX' | 'tileOffsetY',
	labelKey: string,
): PictureField {
	return {
		id,
		kind: 'number',
		labelKey,
		unit: 'pt',
		step: 1,
		decimals: 1,
		testId,
		visibleWhen: isTiled,
		read: (style) => (layoutOf(style)[key] ?? 0) * PT_PER_PX,
		write: (style, value) => setLayout(style, { [key]: Number(value) / PT_PER_PX }),
	};
}

function scaleField(
	id: string,
	testId: string,
	key: 'tileScaleX' | 'tileScaleY',
	labelKey: string,
): PictureField {
	return {
		id,
		kind: 'number',
		labelKey,
		unit: '%',
		min: 1,
		max: 1000,
		step: 1,
		decimals: 0,
		testId,
		visibleWhen: isTiled,
		read: (style) => (layoutOf(style)[key] ?? 1) * 100,
		write: (style, value) => setLayout(style, { [key]: Number(value) / 100 }),
	};
}

function stretchField(
	id: string,
	testId: string,
	key: (typeof FILL_RECT_KEYS)[number],
	labelKey: string,
): PictureField {
	return {
		id,
		kind: 'number',
		labelKey,
		unit: '%',
		min: -1000,
		max: 100,
		step: 1,
		decimals: 0,
		testId,
		visibleWhen: isStretched,
		read: (style) => (layoutOf(style)[key] ?? 0) * 100,
		write: (style, value) => setLayout(style, { [key]: Number(value) / 100 }),
	};
}

/** The picture fill's fields, in the pane's order. */
export const SHAPE_PICTURE_FILL_FIELDS: readonly PictureField[] = [
	{
		id: 'fillImageMode',
		kind: 'select',
		labelKey: 'pptx.fillAdvanced.imageMode',
		wide: true,
		testId: 'fill-image-mode',
		options: IMAGE_MODE_OPTIONS,
		visibleWhen: isPicture,
		read: (style) => style?.fillImageMode || 'stretch',
		write: (style, value) => pictureFillModeChange(style, value === 'tile' ? 'tile' : 'stretch'),
	},
	stretchField(
		'fillStretchLeft',
		'fill-stretch-left',
		'fillRectLeft',
		'pptx.pictureFill.offsetLeft',
	),
	stretchField(
		'fillStretchRight',
		'fill-stretch-right',
		'fillRectRight',
		'pptx.pictureFill.offsetRight',
	),
	stretchField('fillStretchTop', 'fill-stretch-top', 'fillRectTop', 'pptx.pictureFill.offsetTop'),
	stretchField(
		'fillStretchBottom',
		'fill-stretch-bottom',
		'fillRectBottom',
		'pptx.pictureFill.offsetBottom',
	),
	offsetField('fillTileOffsetX', 'fill-tile-offset-x', 'tileOffsetX', 'pptx.pictureFill.offsetX'),
	offsetField('fillTileOffsetY', 'fill-tile-offset-y', 'tileOffsetY', 'pptx.pictureFill.offsetY'),
	scaleField('fillTileScaleX', 'fill-tile-scale-x', 'tileScaleX', 'pptx.pictureFill.scaleX'),
	scaleField('fillTileScaleY', 'fill-tile-scale-y', 'tileScaleY', 'pptx.pictureFill.scaleY'),
	{
		id: 'fillTileAlignment',
		kind: 'select',
		labelKey: 'pptx.pictureFill.alignment',
		testId: 'fill-tile-alignment',
		options: ALIGNMENT_OPTIONS,
		visibleWhen: isTiled,
		read: (style) => layoutOf(style).tileAlignment ?? 'tl',
		write: (style, value) => setLayout(style, { tileAlignment: String(value) }),
	},
	{
		id: 'fillTileMirror',
		kind: 'select',
		labelKey: 'pptx.pictureFill.mirrorType',
		testId: 'fill-tile-mirror',
		options: MIRROR_OPTIONS,
		visibleWhen: isTiled,
		read: (style) => layoutOf(style).tileFlip ?? 'none',
		write: (style, value) => {
			const flip = MIRROR_OPTIONS.some((option) => option.value === value) ? String(value) : 'none';
			return setLayout(style, { tileFlip: flip as NonNullable<PptxImageLayout['tileFlip']> });
		},
	},
];
