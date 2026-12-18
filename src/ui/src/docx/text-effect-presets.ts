// The text effects Home > Text Effects and Typography offers: the levels of each effect and the
// presets of its gallery. They are values of the run model (`textShadow` and the rest), so what the
// dialog writes is what any file with those properties reads back as. Colours are theme colours
// (accent 1), which Word resolves against the document's theme.
import type { TextEffectColor, TextRun } from 'ooxml-core/docx';
import { isEffectOff } from 'ooxml-core/docx/ui';

export type EffectKey = 'textOutline' | 'textFill' | 'textShadow' | 'textGlow' | 'textReflection';
export type TextEffectPatch = { [K in EffectKey]?: TextRun[K] | undefined };

const ACCENT_1: TextEffectColor = { scheme: 'accent1' };
const pt = (points: number) => Math.round(points * 12700);

/** The levels of each effect: line width, shadow distance and glow radius in points, reflection in percent. */
export const LEVELS = {
	outline: [0.75, 1.5, 3],
	shadow: [1.5, 3, 5],
	glow: [5, 8, 11, 18],
	reflection: [35, 55, 90],
} as const;
export type LevelField = keyof typeof LEVELS;
export const LEVEL_UNIT: Record<LevelField, string> = {
	outline: ' pt',
	shadow: ' pt',
	glow: ' pt',
	reflection: '%',
};
export const EFFECT_OF = {
	outline: 'textOutline',
	shadow: 'textShadow',
	glow: 'textGlow',
	reflection: 'textReflection',
} as const satisfies Record<LevelField, EffectKey>;

/** The new effect at a level. Alpha is Word's transparency: 60 %, as in its own gallery. */
const MAKE: { [F in LevelField]: (level: number) => NonNullable<TextRun[(typeof EFFECT_OF)[F]]> } =
	{
		outline: (level) => ({ widthEmu: pt(level), color: ACCENT_1 }),
		shadow: (level) => ({
			blurRad: pt(level * 2),
			dist: pt(level),
			dir: 2700000,
			color: { srgb: '000000', alpha: 60000 },
		}),
		glow: (level) => ({ rad: pt(level), color: { ...ACCENT_1, alpha: 60000 } }),
		reflection: (level) => ({ blurRad: 6350, dist: 0, endPos: level * 1000, sy: -100000 }),
	};
/** What a level is of each effect. */
const MEASURE = { outline: 'widthEmu', shadow: 'dist', glow: 'rad', reflection: 'endPos' } as const;

const isOff = (field: LevelField, value: unknown): boolean =>
	!value || isEffectOff(value as object);

/** `current` at another level, all else as it is; a new effect where there is none to change. */
export function levelValue<F extends LevelField>(
	field: F,
	level: number,
	current?: TextRun[(typeof EFFECT_OF)[F]],
): NonNullable<TextRun[(typeof EFFECT_OF)[F]]> {
	const made = MAKE[field](level);
	if (isOff(field, current)) return made;
	const measure = MEASURE[field];
	return { ...current!, [measure]: (made as unknown as Record<string, number>)[measure] };
}

const NONE: TextEffectPatch = {
	textOutline: undefined,
	textFill: undefined,
	textShadow: undefined,
	textGlow: undefined,
	textReflection: undefined,
};
/** The gallery: `label` is its English name, which the dialog translates. */
export const TEXT_EFFECT_PRESETS: readonly {
	id: string;
	label: string;
	effects: TextEffectPatch;
}[] = [
	{ id: 'clear', label: 'Clear text effects', effects: NONE },
	{ id: 'fill', label: 'Fill', effects: { ...NONE, textFill: { color: ACCENT_1 } } },
	{
		id: 'outline',
		label: 'Outline',
		effects: { ...NONE, textOutline: levelValue('outline', 0.75), textFill: { none: true } },
	},
	{ id: 'shadow', label: 'Shadow', effects: { ...NONE, textShadow: levelValue('shadow', 3) } },
	{ id: 'glow', label: 'Glow', effects: { ...NONE, textGlow: levelValue('glow', 8) } },
	{
		id: 'reflection',
		label: 'Reflection',
		effects: { ...NONE, textReflection: levelValue('reflection', 35) },
	},
];

/** The level `run` has of `field`: `none`, one of its levels, or `custom` (anything else). */
export function levelOf(field: LevelField, run: Pick<TextRun, EffectKey>): string {
	const value = run[EFFECT_OF[field]];
	if (!value || isOff(field, value)) return 'none';
	if ('custom' in value && value.custom) return 'custom';
	const measure = MEASURE[field];
	const at = (effect: unknown) => (effect as Record<string, number>)[measure];
	const level = LEVELS[field].find((item) => at(MAKE[field](item)) === at(value));
	return level === undefined ? 'custom' : String(level);
}

const NO_EFFECT = {
	textShadow: { blurRad: 0, dist: 0, dir: 0, none: true },
	textGlow: { rad: 0 },
	textReflection: { blurRad: 0, dist: 0, endPos: 0, sy: 0, none: true },
	textOutline: { widthEmu: 9525, none: true },
} as const satisfies Partial<TextRun>;

/**
 * The value that takes an effect off a run: nothing, or where a style has the effect, what Word
 * writes to turn it off. A style's fill is covered by the run's own colour.
 */
export function offValue(
	key: EffectKey,
	inherited: Pick<TextRun, EffectKey>,
	color: string | undefined,
): TextEffectPatch[EffectKey] {
	if (!inherited[key]) return undefined;
	if (key !== 'textFill') return isEffectOff(inherited[key]) ? undefined : NO_EFFECT[key];
	const srgb = /^#([0-9a-f]{6})$/i.exec(color ?? '')?.[1];
	return { color: srgb ? { srgb } : { scheme: 'tx1' } };
}
