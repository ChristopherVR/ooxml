import type { RunFormatting } from '../run-style-model';
import { wholeGradient } from '../../drawingml/word-art-gradient';
import { resolveWordArtTheme } from '../../drawingml/word-art-theme';
import { diagramColorTheme } from '../diagram-theme';
import { isEffectOff, resolveTextEffectColor } from '../text-effect-color';
import type { TextEffectColor } from '../text-effects';
import type { ThemeCatalog } from '../theme-model';
import type { LayoutTextEffects } from './input';

/** `effect` with its colour resolved, so a view needs no theme. */
function painted<T extends { color?: TextEffectColor }>(
	effect: T,
	theme: ThemeCatalog | undefined,
): T {
	const { color, ...rest } = effect;
	const resolved = resolveTextEffectColor(color, theme);
	return { ...rest, ...(resolved ? { color: resolved } : {}) } as T;
}

/** The text effects a run draws, or undefined for none. */
export function layoutTextEffects(
	formatting: Pick<
		RunFormatting,
		| 'outline'
		| 'shadow'
		| 'emboss'
		| 'imprint'
		| 'textShadow'
		| 'textGlow'
		| 'textFill'
		| 'textOutline'
		| 'textReflection'
	>,
	theme?: ThemeCatalog,
): LayoutTextEffects | undefined {
	const effects: LayoutTextEffects = {};
	if (formatting.outline) effects.outline = true;
	if (formatting.shadow) effects.shadow = true;
	// Word draws emboss over engrave when both are set.
	if (formatting.emboss) effects.emboss = true;
	else if (formatting.imprint) effects.imprint = true;
	const { textShadow, textGlow, textFill, textOutline } = formatting;
	if (textShadow && !isEffectOff(textShadow)) effects.textShadow = painted(textShadow, theme);
	if (textGlow && !isEffectOff(textGlow)) effects.textGlow = painted(textGlow, theme);
	if (textFill?.gradient) {
		const gradient = wholeGradient(
			resolveWordArtTheme(
				{ fill: textFill.gradient.end, gradient: textFill.gradient },
				diagramColorTheme(theme),
			),
		);
		if (gradient) effects.textFill = { gradient };
	} else if (textFill && !textFill.custom) effects.textFill = painted(textFill, theme);
	if (textOutline && !textOutline.custom && !textOutline.none)
		effects.textOutline = painted(textOutline, theme);
	const { textReflection } = formatting;
	if (textReflection && !isEffectOff(textReflection)) effects.reflection = true;
	return Object.keys(effects).length ? effects : undefined;
}
