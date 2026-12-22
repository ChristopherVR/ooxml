// Picture Format > Color > Recolor as `a:blip` effects. A pick replaces the previous recolour and
// leaves the other effects (corrections, transparency, a transparent colour) in place.
import { RECOLOR_ACCENTS, RECOLOR_KEYS } from './picture-adjust-catalog';
import type { DrawingPictureEffect } from './picture-effects';
import { isWashout, replaceRecolor, SEPIA_DUOTONE, WASHOUT_LUM } from './picture-recolor-patch';
import { galleryDrawingColor } from './picture-style-format';

export type PictureRecolor = (typeof RECOLOR_KEYS)[number];

const THRESHOLDS: Readonly<Record<string, number>> = {
	blackWhite25: 0.25,
	blackWhite: 0.5,
	blackWhite75: 0.75,
};
/** The two colours of a duotone choice. An accent follows the theme, so it is written as one. */
function duotone(key: string): [string, string] | undefined {
	if (key === 'sepia') return [SEPIA_DUOTONE.color1, SEPIA_DUOTONE.color2];
	const accent = RECOLOR_ACCENTS.find((slot) => key.startsWith(slot.key))?.key;
	if (!accent) return undefined;
	// The scheme colour spelling of `accentDuotone`: black to accent, or a dark shade of it to white.
	return key.endsWith('Dark') ? ['#000000', accent] : [`${accent} lumMod:55000`, '#FFFFFF'];
}

export function recolorPictureEffects(
	source: readonly DrawingPictureEffect[],
	key: PictureRecolor,
): DrawingPictureEffect[] {
	if (!(RECOLOR_KEYS as readonly string[]).includes(key)) throw new RangeError('Unknown recolor.');
	if (key === 'washout')
		return replaceRecolor(source, {
			brightness: WASHOUT_LUM.bright / 100,
			contrast: WASHOUT_LUM.contrast / 100,
		});
	const threshold = THRESHOLDS[key];
	if (threshold !== undefined)
		return replaceRecolor(source, { standard: { name: 'biLevel', values: { threshold } } });
	const colors = duotone(key)?.map(galleryDrawingColor);
	if (colors) return replaceRecolor(source, { standard: { name: 'duotone', colors } });
	return replaceRecolor(source, key === 'grayscale' ? { grayscale: true } : {});
}

/** The recolour choice that `effects` amount to, or undefined for one that is not in the gallery. */
export function pictureRecolorOf(
	effects: readonly DrawingPictureEffect[],
): PictureRecolor | undefined {
	const looks = (list: readonly DrawingPictureEffect[]) =>
		JSON.stringify(
			list.flatMap((effect): string[] => {
				if (effect.kind === 'grayscale' || isWashout(effect)) return [effect.kind];
				if (effect.kind !== 'standard') return [];
				if (effect.name === 'biLevel') return [`biLevel ${effect.values?.threshold}`];
				if (effect.name !== 'duotone') return [];
				return [
					JSON.stringify(
						(effect.colors ?? []).map(({ kind, value, transforms }) => [
							kind,
							value,
							transforms.map(({ name, value: amount }) => [name, String(amount)]),
						]),
					),
				];
			}),
		);
	const present = looks(effects);
	return RECOLOR_KEYS.find((key) => looks(recolorPictureEffects([], key)) === present);
}
