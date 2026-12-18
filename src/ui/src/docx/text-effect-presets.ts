// The text effects Home > Text Effects and Typography offers: the levels of each effect and the
// presets of its gallery. They are values of the run model (`textShadow` and the rest), so what the
// dialog writes is what any file with those properties reads back as. Colours are theme colours
// (accent 1), which Word resolves against the document's theme.
import type { TextEffectColor, TextRun } from 'ooxml-core/docx';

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
export const EFFECT_OF: Record<LevelField, EffectKey> = {
	outline: 'textOutline',
	shadow: 'textShadow',
	glow: 'textGlow',
	reflection: 'textReflection',
};

/** The effect at a level; an outline keeps `color`. */
const MAKE = {
	outline: (level: number, color = ACCENT_1) => ({ widthEmu: pt(level), color }),
	shadow: (level: number) => ({
		blurRad: pt(level * 2),
		dist: pt(level),
		dir: 2700000,
		color: { srgb: '000000', alpha: 40000 },
	}),
	glow: (level: number) => ({ rad: pt(level), color: { scheme: 'accent1', alpha: 40000 } }),
	reflection: (level: number) => ({ blurRad: 6350, dist: 0, endPos: level * 1000, sy: -100000 }),
};
export function levelValue<F extends LevelField>(
	field: F,
	level: number,
	color?: TextEffectColor,
): ReturnType<(typeof MAKE)[F]> {
	return (MAKE[field] as (level: number, color?: TextEffectColor) => unknown)(
		level,
		color,
	) as ReturnType<(typeof MAKE)[F]>;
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

const same = (a: unknown, b: unknown) => JSON.stringify(a) === JSON.stringify(b);

/** The level `run` has of `field`: `none`, one of its levels, or `custom` (anything else). */
export function levelOf(field: LevelField, run: Pick<TextRun, EffectKey>): string {
	const value = run[EFFECT_OF[field]];
	if (!value || ('none' in value && value.none)) return 'none';
	if ('custom' in value && value.custom) return 'custom';
	const level = LEVELS[field].find((item) =>
		field === 'outline'
			? (value as { widthEmu: number }).widthEmu === pt(item)
			: same(value, levelValue(field, item)),
	);
	return level === undefined ? 'custom' : String(level);
}
