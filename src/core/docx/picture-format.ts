import { PICTURE_STYLES } from '../drawingml/picture-styles-catalog';
import { galleryDrawingColor, pictureStyleFormat } from '../drawingml/picture-style-format';
import { patchPictureEffects, type DrawingPictureEffect } from '../drawingml/picture-effects';
import {
	defaultOuterShadow,
	glowEffect,
	reflectionEffect,
	softEdgeEffect,
	innerShadowEffect,
	SHADOW_INNER_PRESETS,
} from '../drawingml/shape-effects-catalog';
import type { DrawingEffect } from '../drawingml/effect-model';
import type { InlineImage } from './inline-model';
import { uncroppedPictureSize } from './picture-crop-edit';
import { EMU_PER_PIXEL } from './units';

export type PictureFormatEdit =
	| { key: 'width' | 'height' | 'weight' | 'transparency'; value: number }
	| { key: 'style' | 'border'; value: string }
	| { key: 'corrections'; brightness: number; contrast: number }
	| { key: 'color'; value: 'original' | 'grayscale' | 'blackWhite' | 'sepia' }
	| { key: 'effect'; value: 'none' | 'shadow' | 'inner' | 'glow' | 'softEdge' | 'reflection' }
	| { key: 'reset' };

function applyStyle(image: InlineImage, key: string): void {
	const spec = PICTURE_STYLES.find((style) => style.key === key);
	if (!spec) throw new RangeError('Unknown picture style.');
	const frame = pictureStyleFormat(spec);
	if (frame.geometry === 'rect') delete image.geometry;
	else
		image.geometry = {
			preset: frame.geometry,
			...(frame.adjustments && { adjustments: frame.adjustments }),
		};
	if (frame.fill) image.frameFill = frame.fill;
	else delete image.frameFill;
	if (frame.line.fill?.kind === 'none') delete image.outline;
	else image.outline = frame.line;
	image.effects = frame.effects;
	if (frame.scene3d || frame.shape3d)
		image.picture3d = {
			...(frame.scene3d && { scene: frame.scene3d }),
			...(frame.shape3d && { shape: frame.shape3d }),
		};
	else delete image.picture3d;
}

/** Replace a single effect slot, preserving the other effects and their source XML. */
function applyEffect(
	image: InlineImage,
	pick: Extract<PictureFormatEdit, { key: 'effect' }>['value'],
): void {
	const effects = image.effects?.effects ?? [];
	const added =
		pick === 'shadow'
			? defaultOuterShadow()
			: pick === 'inner'
				? innerShadowEffect(SHADOW_INNER_PRESETS[0]!.key)
				: pick === 'glow'
					? glowEffect(8, 'accent1')
					: pick === 'softEdge'
						? softEdgeEffect(5)
						: pick === 'reflection'
							? reflectionEffect('tightTouching')
							: undefined;
	const order = [
		'blur',
		'fillOverlay',
		'glow',
		'innerShadow',
		'outerShadow',
		'presetShadow',
		'reflection',
		'softEdge',
	];
	const rank = (effect: DrawingEffect) => order.indexOf(effect.kind);
	const kept = effects.filter((effect) =>
		added ? effect.kind !== added.kind : effect.kind === 'unsupported',
	);
	if (added) {
		const at = kept.findIndex((effect) => rank(effect) > rank(added));
		kept.splice(at === -1 ? kept.length : at, 0, added);
	}
	image.effects = { ...image.effects, effects: kept };
}

function recolor(
	source: DrawingPictureEffect[],
	pick: Extract<PictureFormatEdit, { key: 'color' }>['value'],
) {
	const effects = source.filter(
		(effect) =>
			effect.kind !== 'grayscale' &&
			!(effect.kind === 'standard' && ['duotone', 'biLevel'].includes(effect.name)),
	);
	if (pick === 'original') return effects;
	if (pick === 'grayscale') return patchPictureEffects(effects, { grayscale: true });
	return patchPictureEffects(effects, {
		standard:
			pick === 'blackWhite'
				? { name: 'biLevel', values: { threshold: 0.5 } }
				: { name: 'duotone', colors: ['#704214', '#FFFFE0'].map(galleryDrawingColor) },
	});
}

/** Picture borders lie outside the picture. Keep the existing room for rotation and other effects. */
function reserveBorder(image: InlineImage, before: InlineImage): void {
	const width = (picture: InlineImage) =>
		picture.outline ? (picture.outline.widthEmu ?? EMU_PER_PIXEL) / EMU_PER_PIXEL : 0;
	const delta = width(image) - width(before);
	if (!delta) return;
	const placement = image.anchored ? image.placement : undefined;
	const extent = placement ? placement.effectExtentPx : image.inlineEffectExtentPx;
	const side = (current = 0) => Math.max(width(image), current + delta);
	const insets = {
		left: side(extent?.left),
		right: side(extent?.right),
		top: side(extent?.top),
		bottom: side(extent?.bottom),
	};
	if (placement) image.placement = { ...placement, effectExtentPx: insets };
	else image.inlineEffectExtentPx = insets;
}

/** Word's contextual Picture Format commands. Sizes are inches, border weights points and
 * adjustments fractions. Cropping, wrapping and the image bytes survive a style change. */
export function formatPicture(before: InlineImage, edit: PictureFormatEdit): InlineImage {
	if (before.vmlPicture || before.vmlFloat || !before.pictureFill)
		throw new Error('Picture formatting requires a DrawingML picture.');
	const image = { ...before };
	const fill = before.pictureFill;
	const effects = fill.effects ?? [];
	switch (edit.key) {
		case 'width':
		case 'height': {
			if (!Number.isFinite(edit.value) || edit.value <= 0 || edit.value > 22)
				throw new RangeError('Invalid picture size.');
			const scale = (edit.value * 96) / (edit.key === 'height' ? image.heightPx : image.widthPx);
			if (!Number.isFinite(scale) || scale <= 0)
				throw new RangeError('Invalid picture dimensions.');
			image.widthPx *= scale;
			image.heightPx *= scale;
			break;
		}
		case 'style':
			applyStyle(image, edit.value);
			break;
		case 'effect':
			applyEffect(image, edit.value);
			break;
		case 'border':
			if (!edit.value) delete image.outline;
			else {
				if (!/^#[a-f\d]{6}$/iu.test(edit.value)) throw new RangeError('Invalid picture border.');
				image.outline = {
					widthEmu: 12700,
					...image.outline,
					fill: { kind: 'solid', color: galleryDrawingColor(edit.value) },
				};
			}
			break;
		case 'weight':
			if (!Number.isFinite(edit.value) || edit.value <= 0 || edit.value > 1584)
				throw new RangeError('Invalid border width.');
			image.outline = {
				fill: { kind: 'solid', color: galleryDrawingColor('#000000') },
				...image.outline,
				widthEmu: Math.round(edit.value * 12700),
			};
			break;
		case 'corrections':
			image.pictureFill = {
				...fill,
				effects: patchPictureEffects(effects, {
					brightness: edit.brightness,
					contrast: edit.contrast,
				}),
			};
			break;
		case 'color':
			image.pictureFill = { ...fill, effects: recolor(effects, edit.value) };
			break;
		case 'transparency':
			if (edit.value < 0 || edit.value > 1) throw new RangeError('Invalid picture transparency.');
			image.pictureFill = {
				...fill,
				effects: patchPictureEffects(effects, { alpha: 1 - edit.value }),
			};
			break;
		case 'reset':
			delete image.outline;
			delete image.frameFill;
			delete image.geometry;
			delete image.picture3d;
			delete image.effects;
			Object.assign(image, uncroppedPictureSize(before));
			image.pictureFill = {
				...fill,
				crop: {},
				effects: effects.filter(
					(effect) => effect.kind === 'unsupported' || effect.kind === 'artistic',
				),
			};
			break;
	}
	reserveBorder(image, before);
	return image;
}
