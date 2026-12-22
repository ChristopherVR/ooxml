import type { PptxNativeAnimation, XmlObject } from '../types';
import { nativeTimingTarget } from './native-animation-edit';
import { ensureArray, isXmlObject } from './native-animation-helpers';
import { PptxNativeAnimationService } from './PptxNativeAnimationService';

type Edit<T> = Exclude<T, undefined> | null;

/**
 * The common behaviour attributes to change on one effect. A property left out stays as the deck
 * has it, `null` removes the attribute, so its schema default applies.
 */
export interface NativeBehaviorAttributesEdit {
	additive?: Edit<PptxNativeAnimation['cBhvrAdditive']>;
	accumulate?: Edit<PptxNativeAnimation['cBhvrAccumulate']>;
	xfrmType?: Edit<PptxNativeAnimation['cBhvrXfrmType']>;
	override?: Edit<PptxNativeAnimation['cBhvrOverride']>;
	/** Written on the `p:anim` behaviours only, the one element that has it. */
	calcMode?: Edit<PptxNativeAnimation['calcMode']>;
}

/** The behaviours that change a value over time. A `p:set` is left alone: it only switches one. */
const VALUE_BEHAVIORS = [
	'p:animEffect',
	'p:anim',
	'p:animMotion',
	'p:animRot',
	'p:animScale',
	'p:animClr',
] as const;

const COMMON_VALUES = {
	additive: ['base', 'sum', 'repl', 'mult', 'none'],
	accumulate: ['none', 'always'],
	xfrmType: ['point', 'img'],
	override: ['normal', 'childStyle'],
} as const;
const CALC_MODES: readonly string[] = ['discrete', 'lin', 'fmla'];

/** Set or remove one attribute, and answer whether that changed the node. */
function writeAttribute(node: XmlObject, name: string, value: string | null): boolean {
	const key = `@_${name}`;
	const before = node[key];
	if (value === null) {
		if (before === undefined) return false;
		delete node[key];
		return true;
	}
	if (before === value) return false;
	node[key] = value;
	return true;
}

/**
 * Set `additive`, `accumulate`, `xfrmType` and `override` (ECMA-376 19.5.23, `p:cBhvr`) and the
 * `calcmode` of the `p:anim` behaviours on every value behaviour of one effect. Answers a new
 * timing tree and new records, or `undefined` when a value is not in the schema, the effect is
 * not found, or nothing changes. The slide show does not play `accumulate`, `xfrmType` or
 * `override`.
 */
export function editNativeBehaviorAttributes(
	rawTiming: XmlObject,
	animations: readonly PptxNativeAnimation[],
	nodeId: number,
	edit: NativeBehaviorAttributesEdit,
): { rawTiming: XmlObject; nativeAnimations: PptxNativeAnimation[] } | undefined {
	const common: [string, string | null][] = [];
	for (const name of Object.keys(COMMON_VALUES) as (keyof typeof COMMON_VALUES)[]) {
		const value = edit[name];
		if (value === undefined) continue;
		if (value !== null && !(COMMON_VALUES[name] as readonly string[]).includes(value))
			return undefined;
		common.push([name, value]);
	}
	const { calcMode } = edit;
	if (calcMode && !CALC_MODES.includes(calcMode)) return undefined;

	const timing = structuredClone(rawTiming);
	const target = nativeTimingTarget(timing, animations, nodeId);
	const children = target?.ref.cTn['p:childTnLst'];
	if (!target || !isXmlObject(children)) return undefined;
	let changed = false;
	for (const kind of VALUE_BEHAVIORS) {
		for (const node of ensureArray(children[kind])) {
			const behavior = node['p:cBhvr'];
			if (!isXmlObject(behavior)) continue;
			for (const [name, value] of common)
				changed = writeAttribute(behavior, name, value) || changed;
			if (kind === 'p:anim' && calcMode !== undefined)
				changed = writeAttribute(node, 'calcmode', calcMode) || changed;
		}
	}
	if (!changed) return undefined;

	const parsed = new PptxNativeAnimationService()
		.parseNativeAnimations({ 'p:sld': { 'p:timing': timing } })
		?.find((item) => item.nodeId === nodeId);
	if (!parsed) return undefined;
	const next: PptxNativeAnimation = {
		...target.animation,
		cBhvrAdditive: parsed.cBhvrAdditive,
		cBhvrAccumulate: parsed.cBhvrAccumulate,
		cBhvrXfrmType: parsed.cBhvrXfrmType,
		cBhvrOverride: parsed.cBhvrOverride,
		calcMode: parsed.calcMode,
		behaviors: parsed.behaviors,
		attributeAnimations: parsed.attributeAnimations,
	};
	return {
		rawTiming: timing,
		nativeAnimations: animations.map((item) => (item === target.animation ? next : item)),
	};
}
