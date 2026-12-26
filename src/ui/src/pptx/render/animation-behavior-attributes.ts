import {
	editNativeBehaviorAttributes,
	type NativeBehaviorAttributesEdit,
	type PptxNativeAnimation,
	type XmlObject,
} from 'ooxml-core/pptx';

import type { AnimationEditingSlide } from './ribbon-animation-editing';

export type NativeBehaviorAttributeField =
	| 'additive'
	| 'accumulate'
	| 'xfrmType'
	| 'override'
	| 'calcMode';

export const NATIVE_BEHAVIOR_DEFAULT_VALUE = 'default' as const;

export interface NativeBehaviorAttributeOption {
	readonly value: string;
	readonly labelKey: string;
	readonly fallbackLabel: string;
}

export interface NativeBehaviorAttributeFieldSpec {
	readonly field: NativeBehaviorAttributeField;
	readonly labelKey: string;
	readonly fallbackLabel: string;
	readonly options: readonly NativeBehaviorAttributeOption[];
}

export type NativeBehaviorAttributesState = Readonly<Record<NativeBehaviorAttributeField, string>>;

const DEFAULT_OPTION: NativeBehaviorAttributeOption = {
	value: NATIVE_BEHAVIOR_DEFAULT_VALUE,
	labelKey: 'pptx.animation.behavior.default',
	fallbackLabel: 'Default',
};

export const NATIVE_BEHAVIOR_ATTRIBUTE_FIELDS: readonly NativeBehaviorAttributeFieldSpec[] = [
	{
		field: 'additive',
		labelKey: 'pptx.animation.behavior.additive',
		fallbackLabel: 'Additive',
		options: [
			DEFAULT_OPTION,
			{ value: 'base', labelKey: 'pptx.animation.behavior.additive.base', fallbackLabel: 'Base' },
			{ value: 'sum', labelKey: 'pptx.animation.behavior.additive.sum', fallbackLabel: 'Sum' },
			{
				value: 'repl',
				labelKey: 'pptx.animation.behavior.additive.repl',
				fallbackLabel: 'Replace',
			},
			{
				value: 'mult',
				labelKey: 'pptx.animation.behavior.additive.mult',
				fallbackLabel: 'Multiply',
			},
			{ value: 'none', labelKey: 'pptx.animation.behavior.additive.none', fallbackLabel: 'None' },
		],
	},
	{
		field: 'accumulate',
		labelKey: 'pptx.animation.behavior.accumulate',
		fallbackLabel: 'Accumulate',
		options: [
			DEFAULT_OPTION,
			{
				value: 'none',
				labelKey: 'pptx.animation.behavior.accumulate.none',
				fallbackLabel: 'None',
			},
			{
				value: 'always',
				labelKey: 'pptx.animation.behavior.accumulate.always',
				fallbackLabel: 'Always',
			},
		],
	},
	{
		field: 'xfrmType',
		labelKey: 'pptx.animation.behavior.xfrmType',
		fallbackLabel: 'Transform type',
		options: [
			DEFAULT_OPTION,
			{ value: 'pt', labelKey: 'pptx.animation.behavior.xfrmType.pt', fallbackLabel: 'Point' },
			{ value: 'img', labelKey: 'pptx.animation.behavior.xfrmType.img', fallbackLabel: 'Image' },
		],
	},
	{
		field: 'override',
		labelKey: 'pptx.animation.behavior.override',
		fallbackLabel: 'Override',
		options: [
			DEFAULT_OPTION,
			{
				value: 'normal',
				labelKey: 'pptx.animation.behavior.override.normal',
				fallbackLabel: 'Normal',
			},
			{
				value: 'childStyle',
				labelKey: 'pptx.animation.behavior.override.childStyle',
				fallbackLabel: 'Child style',
			},
		],
	},
	{
		field: 'calcMode',
		labelKey: 'pptx.animation.behavior.calcMode',
		fallbackLabel: 'Calculation mode',
		options: [
			DEFAULT_OPTION,
			{
				value: 'discrete',
				labelKey: 'pptx.animation.behavior.calcMode.discrete',
				fallbackLabel: 'Discrete',
			},
			{
				value: 'lin',
				labelKey: 'pptx.animation.behavior.calcMode.lin',
				fallbackLabel: 'Linear',
			},
			{
				value: 'fmla',
				labelKey: 'pptx.animation.behavior.calcMode.fmla',
				fallbackLabel: 'Formula',
			},
		],
	},
];

const FIELD_BY_NAME = new Map<NativeBehaviorAttributeField, NativeBehaviorAttributeFieldSpec>(
	NATIVE_BEHAVIOR_ATTRIBUTE_FIELDS.map((spec) => [spec.field, spec]),
);

/** Read the five OOXML behaviour attributes of one native animation, defaulting unset fields to `'default'`. */
export function getNativeBehaviorAttributesState(
	animation: PptxNativeAnimation | undefined,
): NativeBehaviorAttributesState {
	return {
		additive: animation?.cBhvrAdditive ?? NATIVE_BEHAVIOR_DEFAULT_VALUE,
		accumulate: animation?.cBhvrAccumulate ?? NATIVE_BEHAVIOR_DEFAULT_VALUE,
		xfrmType: animation?.cBhvrXfrmType ?? NATIVE_BEHAVIOR_DEFAULT_VALUE,
		override: animation?.cBhvrOverride ?? NATIVE_BEHAVIOR_DEFAULT_VALUE,
		calcMode: animation?.calcMode ?? NATIVE_BEHAVIOR_DEFAULT_VALUE,
	};
}

/** Convert a UI select value (`'default'` or schema value) into a core `NativeBehaviorAttributesEdit`. */
export function buildNativeBehaviorAttributeEdit(
	field: NativeBehaviorAttributeField,
	rawValue: string,
): NativeBehaviorAttributesEdit | undefined {
	const spec = FIELD_BY_NAME.get(field);
	if (!spec || !spec.options.some((option) => option.value === rawValue)) {
		return undefined;
	}
	const value = rawValue === NATIVE_BEHAVIOR_DEFAULT_VALUE ? null : rawValue;
	return { [field]: value } as NativeBehaviorAttributesEdit;
}

/** Apply one behaviour-attribute change to a slide's native timing tree via `editNativeBehaviorAttributes`. */
export function applyNativeBehaviorAttributeEdit(
	slide: AnimationEditingSlide | undefined,
	nodeId: number | undefined,
	field: NativeBehaviorAttributeField,
	rawValue: string,
): { rawTiming: XmlObject; nativeAnimations: PptxNativeAnimation[] } | undefined {
	if (nodeId === undefined || !slide?.rawTiming || !slide.nativeAnimations) {
		return undefined;
	}
	const edit = buildNativeBehaviorAttributeEdit(field, rawValue);
	if (!edit) {
		return undefined;
	}
	return editNativeBehaviorAttributes(slide.rawTiming, slide.nativeAnimations, nodeId, edit);
}
