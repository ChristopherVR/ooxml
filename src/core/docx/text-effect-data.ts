// What the `w14` text effects and typography of a run may hold. Pasted text and a document that
// others edit can put anything there (see ui/run-properties-data.ts).
import { flag, list, matching, object, when, within, type Reader } from './data-readers';
import { normalizeWordArtGradient } from '../drawingml/word-art-gradient';
import { isLigatures } from './ligatures';
import type { TextRun } from './model';
import { isNumberForm, isNumberSpacing } from './number-typography';
import { EFFECT_COLOR_MODIFIER, MAX_STYLISTIC_SET } from './text-effects';

const emu = within(0, 21_600_000);
const percent = within(0, 100_000);
const scale = within(-1_000_000, 1_000_000);

const srgb = matching(/^[0-9a-f]{6}$/i);
/** Any name a file can have: the writer adds only the ones that are theme colours. */
const scheme = matching(/^\w+$/);
/** Without a prototype: a name like `constructor` is no part of a colour. */
const parts: Record<string, Reader> = {
	__proto__: null as never,
	srgb,
	scheme,
};
/** A colour, its modifiers in the order they were copied in: they apply in it. */
const color: Reader = (value) => {
	const clean: Record<string, unknown> = {};
	for (const [name, item] of Object.entries(value ?? {})) {
		const read = parts[name] ?? (EFFECT_COLOR_MODIFIER.test(name) ? scale : undefined);
		const kept = read?.(item);
		if (kept !== undefined) clean[name] = kept;
	}
	return (clean.srgb === undefined) === (clean.scheme === undefined) ? undefined : clean;
};
const paint = { color, none: flag, custom: flag };

/** An effect: it has every one of `sizes`, and may have the others. */
const effect = (sizes: Record<string, Reader>, others?: Record<string, Reader>) =>
	object({ ...sizes, ...others }, Object.keys(sizes));

export const TEXT_EFFECT_FIELDS = {
	ligatures: when(isLigatures),
	numSpacing: when(isNumberSpacing),
	numForm: when(isNumberForm),
	textShadow: effect({ blurRad: emu, dist: emu, dir: emu }, paint),
	textGlow: effect({ rad: emu }, { color }),
	textReflection: effect({ blurRad: emu, dist: emu, endPos: percent, sy: scale }, { none: flag }),
	textOutline: effect({ widthEmu: emu }, paint),
	textFill: object({ ...paint, gradient: normalizeWordArtGradient as Reader }),
	stylisticSets: list(MAX_STYLISTIC_SET, effect({ id: within(1, MAX_STYLISTIC_SET), on: flag })),
	contextualAlternates: flag,
};

/** How much `value` says, to tell whether a reader left something of it out. */
export const lengthOf = (value: unknown) => (JSON.stringify(value) ?? '').length;

/**
 * A copy of `run` without what its text effects cannot hold. All that is read from a file passes,
 * an unknown theme colour too, so an edit of the text leaves the file's own effects as they are.
 */
export function checkedTextEffects<T extends Partial<TextRun>>(
	run: T,
	fields: Readonly<Record<string, Reader>> = TEXT_EFFECT_FIELDS,
): T {
	const kept = { ...run } as Record<string, unknown>;
	for (const [key, read] of Object.entries(fields)) {
		const value = read(kept[key]);
		const left = lengthOf(value);
		// Leaving something out makes the text shorter; the same text in another order is the same.
		if (left === lengthOf(kept[key])) continue;
		// Nothing is left of `{}` and `[]` either.
		if (left < 3) delete kept[key];
		else kept[key] = value;
	}
	return kept as T;
}
