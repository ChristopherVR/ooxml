// Home > Text Effects and Typography: what the selection shows for each effect, and the one
// transaction that changes the ones the user picked. The effects are the run model's own
// properties (`w14` shadow, glow, reflection, outline, fill, ligatures, number style and form,
// stylistic sets, contextual alternates); this adds no second model.
import { isLigatures, type Ligatures, type RunFormatting } from 'ooxml-core/docx';
import {
	EFFECT_OF,
	LEVELS,
	TEXT_EFFECT_PRESETS,
	levelOf,
	levelValue,
	offValue,
	type EffectKey,
	type LevelField,
} from './text-effect-presets';
import type { RunFormattingPatch } from 'ooxml-core/docx/ui';
import type { EditorState } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { batchFontFormat } from './font-format-batch';
import { patchExtraProps, piecesOf, resolvedOf } from './font-format';

export interface EffectsFormat {
	/** The level of an effect: `none`, a number from `LEVELS`, or `custom`. */
	outline: string;
	shadow: string;
	glow: string;
	reflection: string;
	ligatures: Ligatures;
	numSpacing: 'default' | 'proportional' | 'tabular';
	numForm: 'default' | 'lining' | 'oldStyle';
	/** `0` for none, `1` to `20`, or `custom` for several. */
	stylistic: string;
	alternates: 'default' | 'on' | 'off';
}
/** A selection's state, `null` where its pieces differ. */
export type EffectsState = { [K in keyof EffectsFormat]: EffectsFormat[K] | null };

function formatOf(run: RunFormatting): EffectsFormat {
	const sets = run.stylisticSets?.filter((set) => set.on) ?? [];
	return {
		outline: levelOf('outline', run),
		shadow: levelOf('shadow', run),
		glow: levelOf('glow', run),
		reflection: levelOf('reflection', run),
		ligatures: run.ligatures ?? 'none',
		numSpacing: run.numSpacing ?? 'default',
		numForm: run.numForm ?? 'default',
		stylistic: sets.length === 0 ? '0' : sets.length === 1 ? String(sets[0]!.id) : 'custom',
		alternates:
			run.contextualAlternates === undefined ? 'default' : run.contextualAlternates ? 'on' : 'off',
	};
}

const EFFECT_KEYS = [
	'textOutline',
	'textFill',
	'textShadow',
	'textGlow',
	'textReflection',
] as const satisfies readonly EffectKey[];

const FIELDS = [
	'outline',
	'shadow',
	'glow',
	'reflection',
	'ligatures',
	'numSpacing',
	'numForm',
	'stylistic',
	'alternates',
] as const satisfies readonly (keyof EffectsFormat)[];

/** The selection's effects (or the caret's, with its stored marks), `null` where they differ. */
export function readEffects(state: EditorState): EffectsState {
	const formats = piecesOf(state).map(({ node, parent }) =>
		formatOf(resolvedOf(state, node, parent)),
	);
	const result: Record<string, unknown> = {};
	for (const field of FIELDS) {
		const first = formats[0]?.[field];
		result[field] = formats.every((format) => format[field] === first) ? first : null;
	}
	return result as EffectsState;
}

/** The fields the user changed; a `custom` choice means keep what the text has. */
export type EffectsChanges = Partial<EffectsFormat> & { preset?: string };

/** The text a change applies to: what it has, and what it would have without its own effects. */
export interface EffectsSource {
	current: RunFormatting;
	inherited: RunFormatting;
}

/** The run properties `changes` sets on `source`. */
export function effectsPatch(
	changes: EffectsChanges,
	{ current, inherited }: EffectsSource,
): RunFormattingPatch {
	const patch: RunFormattingPatch = {};
	const set = (key: EffectKey, value: RunFormatting[EffectKey]) =>
		Object.assign(patch, { [key]: value ?? offValue(key, inherited, current.color) });
	const preset = TEXT_EFFECT_PRESETS.find((item) => item.id === changes.preset);
	if (preset) for (const key of EFFECT_KEYS) set(key, preset.effects[key]);
	for (const field of Object.keys(LEVELS) as LevelField[]) {
		const level = changes[field];
		if (!level || level === 'custom') continue;
		const key = EFFECT_OF[field];
		// A level picked after a preset changes the preset's effect, not the one it replaced.
		const from = preset ? preset.effects[key] : current[key];
		set(key, level === 'none' ? undefined : levelValue(field, Number(level), from as never));
	}
	if (isLigatures(changes.ligatures)) patch.ligatures = changes.ligatures;
	if (changes.numSpacing) patch.numSpacing = changes.numSpacing;
	if (changes.numForm) patch.numForm = changes.numForm;
	if (changes.stylistic && changes.stylistic !== 'custom') {
		const id = Number(changes.stylistic);
		patch.stylisticSets = id > 0 ? [{ id, on: true }] : undefined;
	}
	if (changes.alternates)
		patch.contextualAlternates =
			changes.alternates === 'default' ? undefined : changes.alternates === 'on';
	return patch;
}

/** Applies `changes` to the selection in one transaction. Untouched effects keep their XML. */
export function applyEffects(view: EditorView, changes: EffectsChanges): void {
	if (!view.editable) return;
	batchFontFormat(view, (draft) =>
		patchExtraProps(draft, (state, node, parent) =>
			effectsPatch(changes, {
				current: resolvedOf(state, node, parent),
				inherited: resolvedOf(state, node, parent, EFFECT_KEYS),
			}),
		),
	);
}
