import { defaultWordTheme } from './default-theme';
import { resolveDiagramColor } from './diagram-theme';
import type { TextEffectColor } from './text-effects';
import type { ThemeCatalog } from './theme-model';

let officeTheme: ThemeCatalog | undefined;

/**
 * A text effect colour resolved to RGB against the document's theme (Office's default one without
 * a theme part), its modifiers applied; `alpha` stays, as `w14`'s transparency. Only a six-digit
 * hex colour comes out, so the result is safe in CSS whatever the file or a paste held.
 */
export function resolveTextEffectColor(
	color: TextEffectColor | undefined,
	theme?: ThemeCatalog,
): TextEffectColor | undefined {
	if (!color) return undefined;
	const { srgb, scheme, alpha, ...modifiers } = color;
	const value = srgb ?? scheme;
	if (typeof value !== 'string') return undefined;
	const resolved = resolveDiagramColor(
		{
			kind: srgb === undefined ? 'scheme' : 'srgb',
			value,
			transforms: Object.entries(modifiers).map(([name, amount]) => ({
				name,
				value: String(amount),
			})),
		},
		theme ?? (officeTheme ??= defaultWordTheme()),
	)?.hex.replace('#', '');
	if (!resolved || !/^[0-9a-f]{6}$/i.test(resolved)) return undefined;
	return { srgb: resolved, ...(typeof alpha === 'number' ? { alpha } : {}) };
}

/** Whether an effect is there but draws nothing. */
export const isEffectOff = (effect: { none?: true; rad?: number } | undefined): boolean =>
	!!effect && (!!effect.none || effect.rad === 0);
