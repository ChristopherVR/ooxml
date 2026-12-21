// What the `w14` text effects and typography of a run may hold. Pasted text and a document that
// others edit can put anything there (see ui/run-properties-data.ts).
import { each, flag, list, matching, object, on, when, within, type Reader } from './data-readers';
import { isLigatures } from './ligatures';
import type { TextRun } from './model';
import { isNumberForm, isNumberSpacing } from './number-typography';
import { EFFECT_COLOR_MODIFIER, MAX_STYLISTIC_SET, SCHEME_COLOR } from './text-effects';

const emu = within(0, 21_600_000);
const percent = within(0, 100_000);
const scale = within(-1_000_000, 1_000_000);

const srgb = matching(/^[0-9a-f]{6}$/i);
const scheme = matching(SCHEME_COLOR);
/** A colour, its modifiers in the order they were copied in: they apply in it. */
const color: Reader = (value) => {
	const clean: Record<string, unknown> = {};
	for (const [name, item] of Object.entries(value ?? {})) {
		const read = { srgb, scheme, alpha: percent }[name] ?? scale;
		const kept =
			/^s(?:rgb|cheme)$/.test(name) || EFFECT_COLOR_MODIFIER.test(name) ? read(item) : undefined;
		if (kept !== undefined) clean[name] = kept;
	}
	return (clean.srgb === undefined) === (clean.scheme === undefined) ? undefined : clean;
};
const paint = { color, none: on, custom: on };

/** `read`, where what is left says anything: an empty object or list is no value. */
const some =
	(read: Reader): Reader =>
	(value) => {
		const kept = read(value);
		return Object.keys(kept ?? {}).length ? kept : undefined;
	};

export const TEXT_EFFECT_FIELDS = {
	ligatures: when(isLigatures),
	numSpacing: when(isNumberSpacing),
	numForm: when(isNumberForm),
	textShadow: object({ ...each(['blurRad', 'dist', 'dir'], emu), ...paint }, [
		...['blurRad', 'dist', 'dir'],
	]),
	textGlow: object({ rad: emu, color }, ['rad']),
	textReflection: object(
		{ ...each(['blurRad', 'dist'], emu), endPos: percent, sy: scale, none: on },
		['blurRad', 'dist', 'endPos', 'sy'],
	),
	textOutline: object({ widthEmu: emu, ...paint }, ['widthEmu']),
	textFill: some(object(paint)),
	stylisticSets: some(
		list(MAX_STYLISTIC_SET, object({ id: within(1, MAX_STYLISTIC_SET), on: flag }, ['id', 'on'])),
	),
	contextualAlternates: flag,
};

type EffectKey = keyof typeof TEXT_EFFECT_FIELDS;
const KEYS = Object.keys(TEXT_EFFECT_FIELDS) as EffectKey[];
/** What each effect seen came out as: a document reads the same ones again and again. */
const checked = new WeakMap<object, unknown>();

function check(key: EffectKey, value: unknown): unknown {
	if (typeof value !== 'object' || value === null) return TEXT_EFFECT_FIELDS[key](value);
	if (!checked.has(value)) {
		const clean = TEXT_EFFECT_FIELDS[key](value);
		// Leaving something out makes the text shorter; the same text in another order is the same.
		const whole = JSON.stringify(clean)?.length === JSON.stringify(value).length;
		checked.set(value, whole ? value : clean);
	}
	return checked.get(value);
}

/** `run` without what its text effects cannot hold; the same object when there is nothing such. */
export function checkedTextEffects<T extends Partial<TextRun>>(run: T): T {
	let result: T | undefined;
	for (const key of KEYS) {
		if (run[key] === undefined) continue;
		const value = check(key, run[key]);
		if (value === run[key]) continue;
		result ??= { ...run };
		if (value === undefined) delete result[key];
		else Object.assign(result, { [key]: value });
	}
	return result ?? run;
}
