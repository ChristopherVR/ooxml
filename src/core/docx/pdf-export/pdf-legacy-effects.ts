/**
 * Word's legacy text effects (`w:outline`, `w:shadow`, `w:emboss`, `w:imprint`) as layers of the
 * run's text, measured from Word 16's PDF output (Arial, 8 to 96 pt): the shadow is a #C0C0C0
 * copy offset right and down by about a 24th of the font size, on whole 1/600 inch steps; emboss
 * and engrave draw a black and a #999999 copy and the text itself, 1.92 and 0.96 pt apart at
 * every size; outlined text is stroked 0.14 pt wide in the text colour, filled white when it
 * also has a shadow. DOM-free.
 */
import type { LayoutTextEffects } from '../layout/index';

/** One copy of the text: its offset in px (y down), fill and how its glyphs are painted. */
export interface LegacyEffectLayer {
	dxPx: number;
	dyPx: number;
	/** `#rrggbb`, or undefined for the run's own colour. */
	fill?: string;
	/** Stroke the glyphs in the run's colour, filling them only when `fill` is set. */
	outlined?: true;
}

/** Whether a run has a toggle effect; the `w14` ones are not drawn in a PDF. */
export const hasLegacyEffects = (
	effects: LayoutTextEffects | undefined,
): effects is LayoutTextEffects =>
	!!effects && !!(effects.outline || effects.shadow || effects.emboss || effects.imprint);

/** Outline pen width in px (0.14 pt). */
export const LEGACY_OUTLINE_WIDTH_PX = (0.14 * 4) / 3;
const STEP_PT = 72 / 600;
const pt = (value: number) => (value * 4) / 3;

/** The layers to draw, back to front, for text of `sizePx`. */
export function legacyEffectLayers(
	effects: LayoutTextEffects,
	sizePx: number,
): LegacyEffectLayer[] {
	const layers: LegacyEffectLayer[] = [];
	const own: LegacyEffectLayer = { dxPx: 0, dyPx: 0 };
	if (effects.emboss || effects.imprint) {
		const sign = effects.emboss ? -1 : 1;
		const black = { dxPx: sign * pt(1.92), dyPx: sign * pt(1.92), fill: '#000000' };
		const grey = { dxPx: 0, dyPx: 0, fill: '#999999' };
		layers.push(...(effects.emboss ? [grey, black] : [black, grey]));
		own.dxPx = own.dyPx = sign * pt(0.96);
	} else if (effects.shadow) {
		const offset = pt(Math.round((sizePx * 0.75) / 24 / STEP_PT) * STEP_PT);
		layers.push({ dxPx: offset, dyPx: offset, fill: '#c0c0c0' });
	}
	if (effects.outline) {
		own.outlined = true;
		if (effects.shadow) own.fill = '#ffffff';
	}
	layers.push(own);
	return layers;
}
