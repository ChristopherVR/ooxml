import type { RunFormatting } from '../run-style-model';
import type { LayoutTextEffects } from './input';

/** The legacy text effects a run draws, or undefined for none. */
export function layoutTextEffects(
	formatting: Pick<RunFormatting, 'outline' | 'shadow' | 'emboss' | 'imprint'>,
): LayoutTextEffects | undefined {
	const effects: LayoutTextEffects = {};
	if (formatting.outline) effects.outline = true;
	if (formatting.shadow) effects.shadow = true;
	// Word draws emboss over engrave when both are set.
	if (formatting.emboss) effects.emboss = true;
	else if (formatting.imprint) effects.imprint = true;
	return Object.keys(effects).length ? effects : undefined;
}
