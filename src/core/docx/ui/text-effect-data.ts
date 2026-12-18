// What the `w14` text effects and typography of pasted text may hold (see run-properties-data.ts).
import { EFFECT_COLOR_MODIFIER, MAX_STYLISTIC_SET } from '../text-effects';
import { each, flag, list, matching, object, on, within, type Reader } from './data-readers';

const emu = within(0, 21_600_000);
const percent = within(0, 100_000);
const scale = within(-1_000_000, 1_000_000);

const srgb = matching(/^[0-9a-f]{6}$/i);
const scheme = matching(/^(?:(?:bg|tx|lt|dk)[12]|accent[1-6]|hlink|folHlink|phClr)$/);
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

export const TEXT_EFFECT_FIELDS = {
	textShadow: object({ ...each(['blurRad', 'dist', 'dir'], emu), ...paint }, [
		...['blurRad', 'dist', 'dir'],
	]),
	textGlow: object({ rad: emu, color }, ['rad']),
	textReflection: object(
		{ ...each(['blurRad', 'dist'], emu), endPos: percent, sy: scale, none: on },
		['blurRad', 'dist', 'endPos', 'sy'],
	),
	textOutline: object({ widthEmu: emu, ...paint }, ['widthEmu']),
	textFill: object(paint),
	stylisticSets: list(
		MAX_STYLISTIC_SET,
		object({ id: within(1, MAX_STYLISTIC_SET), on: flag }, ['id', 'on']),
	),
	contextualAlternates: flag,
};
