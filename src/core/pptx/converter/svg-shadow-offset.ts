import type { EffectFrame } from './svg-effect-frame';

/** A shadow's offset in the element's own frame, which turns and flips with the element. */
export function svgShadowOffset(
	el: Pick<EffectFrame, 'rotation' | 'flipHorizontal' | 'flipVertical'>,
	dx: number,
	dy: number,
	rotatesWithShape: boolean | undefined,
): { dx: number; dy: number } {
	if (rotatesWithShape !== false) return { dx, dy };
	const angle = ((el.rotation ?? 0) * Math.PI) / 180;
	const x = Math.cos(angle) * dx + Math.sin(angle) * dy;
	const y = -Math.sin(angle) * dx + Math.cos(angle) * dy;
	return { dx: el.flipHorizontal ? -x : x, dy: el.flipVertical ? -y : y };
}
