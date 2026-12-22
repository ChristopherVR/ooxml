// Picture Format > Picture Effects: the presets of each menu (the shared Shape Effects catalogue)
// on a Word picture, one menu at a time.
import type { DrawingEffect } from '../drawingml/effect-model';
import {
	BEVEL_PRESETS,
	DEFAULT_SCENE_LIGHT_RIG,
	GLOW_ACCENTS,
	GLOW_SIZES_PT,
	REFLECTION_PRESETS,
	ROTATION_GROUPS,
	SHADOW_INNER_PRESETS,
	SHADOW_OUTER_PRESETS,
	SHADOW_PERSPECTIVE_PRESETS,
	SOFT_EDGE_SIZES_PT,
	glowEffect,
	innerShadowEffect,
	reflectionEffect,
	softEdgeEffect,
} from '../drawingml/shape-effects-catalog';
import type { InlineImage } from './inline-model';
import { setPictureEffects } from './picture-format';

/** Shadow > Outer or Perspective: the preset, or undefined for another key. */
function outerShadowEffect(key: string): DrawingEffect | undefined {
	const spec = [...SHADOW_OUTER_PRESETS, ...SHADOW_PERSPECTIVE_PRESETS].find(
		(preset) => preset.key === key,
	);
	if (!spec) return undefined;
	const { distEmu, dir, blurEmu, alpha, sx, sy, kx, algn } = spec;
	return {
		kind: 'outerShadow',
		distanceEmu: distEmu,
		directionAngle: dir,
		blurRadiusEmu: blurEmu,
		...(sx === undefined ? {} : { scaleX: sx }),
		...(sy === undefined ? {} : { scaleY: sy }),
		...(kx === undefined ? {} : { skewXAngle: kx }),
		...(algn ? { alignment: algn } : {}),
		color: {
			kind: 'srgb',
			value: '000000',
			transforms: alpha === undefined ? [] : [{ name: 'alpha', value: String(alpha) }],
		},
	};
}

export type PictureEffectSlot =
	| 'shadow'
	| 'reflection'
	| 'glow'
	| 'softEdge'
	| 'bevel'
	| 'rotation';

/** The preset keys of each menu, in its order; `none` is one more choice of every menu. */
export const PICTURE_EFFECT_PRESETS: Readonly<Record<PictureEffectSlot, readonly string[]>> = {
	shadow: [...SHADOW_OUTER_PRESETS, ...SHADOW_INNER_PRESETS, ...SHADOW_PERSPECTIVE_PRESETS].map(
		({ key }) => key,
	),
	reflection: REFLECTION_PRESETS.map(({ key }) => key),
	glow: GLOW_SIZES_PT.flatMap((size) => GLOW_ACCENTS.map((accent) => `${size} ${accent}`)),
	softEdge: SOFT_EDGE_SIZES_PT.map(String),
	bevel: BEVEL_PRESETS.map(({ preset }) => preset),
	rotation: ROTATION_GROUPS.flatMap(({ cameras }) => cameras.map(({ preset }) => preset)),
};

const SLOT_KINDS: Readonly<Record<string, readonly DrawingEffect['kind'][]>> = {
	shadow: ['innerShadow', 'outerShadow', 'presetShadow'],
	reflection: ['reflection'],
	glow: ['glow'],
	softEdge: ['softEdge'],
};

/** The effect a preset key names: `offsetBottom`, `half4pt`, `8 accent2` or a size in points. */
function presetEffect(slot: PictureEffectSlot, value: string): DrawingEffect | undefined {
	if (slot === 'shadow') return outerShadowEffect(value) ?? innerShadowEffect(value);
	if (slot === 'reflection') return reflectionEffect(value);
	if (slot === 'softEdge')
		return SOFT_EDGE_SIZES_PT.includes(Number(value)) ? softEdgeEffect(Number(value)) : undefined;
	const [size, color] = value.split(' ');
	const accent = GLOW_ACCENTS.find((name) => name === color);
	return accent && GLOW_SIZES_PT.includes(Number(size))
		? glowEffect(Number(size), accent)
		: undefined;
}

/** The camera and bevel of a picture; the other 3-D settings (contour, material) stay. */
function apply3dPreset(image: InlineImage, slot: 'bevel' | 'rotation', value: string): void {
	const { scene, shape } = image.picture3d ?? {};
	let nextShape = shape;
	let camera = scene?.cameraPreset;
	if (slot === 'rotation') {
		const known = ROTATION_GROUPS.some(({ cameras }) =>
			cameras.some(({ preset }) => preset === value),
		);
		if (value !== 'none' && !known) throw new RangeError('Unknown picture rotation.');
		camera = value === 'none' ? undefined : value;
	} else {
		if (value !== 'none' && !BEVEL_PRESETS.some(({ preset }) => preset === value))
			throw new RangeError('Unknown picture bevel.');
		const {
			bevelTopType: _type,
			bevelTopWidth: _width,
			bevelTopHeight: _height,
			...rest
		} = shape ?? {};
		nextShape = value === 'none' ? rest : { ...rest, bevelTopType: value };
	}
	const shaped = nextShape && Object.keys(nextShape).some((key) => key !== 'sourceXml');
	const turned =
		camera &&
		(camera !== 'orthographicFront' || scene?.cameraRotX || scene?.cameraRotY || scene?.cameraRotZ);
	if (!turned && !shaped) {
		delete image.picture3d;
		return;
	}
	image.picture3d = {
		// A camera of its own turn (`cameraRotX`) belongs to the preset it was set on.
		scene:
			scene && scene.cameraPreset === camera
				? scene
				: {
						cameraPreset: camera ?? 'orthographicFront',
						lightRigType: scene?.lightRigType ?? DEFAULT_SCENE_LIGHT_RIG.lightRigType,
						lightRigDirection:
							scene?.lightRigDirection ?? DEFAULT_SCENE_LIGHT_RIG.lightRigDirection,
					},
		...(shaped && nextShape && { shape: nextShape }),
	};
}

/** Picks one preset, or `none`, of one Picture Effects menu; the other effects stay. */
export function applyPictureEffectPreset(
	image: InlineImage,
	slot: PictureEffectSlot,
	value: string,
): void {
	if (slot === 'bevel' || slot === 'rotation') return apply3dPreset(image, slot, value);
	const added = value === 'none' ? undefined : presetEffect(slot, value);
	if (value !== 'none' && !added) throw new RangeError('Unknown picture effect preset.');
	const kinds = SLOT_KINDS[slot] ?? [];
	const kept = (image.effects?.effects ?? []).filter((effect) => !kinds.includes(effect.kind));
	if (!added && kept.length === (image.effects?.effects.length ?? 0)) return;
	setPictureEffects(image, kept, added);
}

/** The preset a picture shows in a menu: a key, `none`, or undefined for a look of its own. */
export function pictureEffectPresetOf(
	image: Pick<InlineImage, 'effects' | 'picture3d'>,
	slot: PictureEffectSlot,
): string | undefined {
	if (slot === 'bevel') {
		const { bevelTopType, bevelTopWidth, bevelTopHeight } = image.picture3d?.shape ?? {};
		if (!bevelTopType) return bevelTopWidth || bevelTopHeight ? undefined : 'none';
		const plain = bevelTopWidth === undefined && bevelTopHeight === undefined;
		return plain && PICTURE_EFFECT_PRESETS.bevel.includes(bevelTopType) ? bevelTopType : undefined;
	}
	if (slot === 'rotation') {
		const { cameraPreset, cameraRotX, cameraRotY, cameraRotZ } = image.picture3d?.scene ?? {};
		if (cameraRotX || cameraRotY || cameraRotZ) return undefined;
		if (!cameraPreset || cameraPreset === 'orthographicFront') return 'none';
		return PICTURE_EFFECT_PRESETS.rotation.includes(cameraPreset) ? cameraPreset : undefined;
	}
	const present = (image.effects?.effects ?? []).filter((effect) =>
		SLOT_KINDS[slot]!.includes(effect.kind),
	);
	if (!present.length) return 'none';
	if (present.length > 1) return undefined;
	const shown = present[0] as unknown as Record<string, unknown>;
	const same = (a: unknown, b: unknown) => JSON.stringify(a ?? 0) === JSON.stringify(b ?? 0);
	return PICTURE_EFFECT_PRESETS[slot].find((key) => {
		const preset = presetEffect(slot, key) as unknown as Record<string, unknown>;
		return Object.keys(preset).every((name) => same(preset[name], shown[name]));
	});
}
