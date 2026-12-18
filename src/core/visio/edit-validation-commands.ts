import { fail } from './package-common';
import type { VisioRuleTarget } from './validation-check';
import type { VisioCheckedRule } from './validation-issues';

/**
 * Saves the outcome of a check (`checkVisioValidationRules`): the rules that were checked, with the
 * targets that break them. Issues found again keep their ID and Ignored flag.
 */
export interface VisioRecordValidationEdit {
	type: 'record-validation';
	rules: readonly VisioCheckedRule[];
	/** When every rule was checked (an xsd:dateTime in UTC): becomes LastValidated. */
	validated?: string;
}
/** Ignores, or stops ignoring, one saved issue or a whole rule. */
export interface VisioIgnoreValidationEdit {
	type: 'ignore-validation';
	target: { issueId: string } | { ruleSetId: string; ruleId: string };
	ignored: boolean;
}
/** Process > Rules to Check: switches one rule set of the drawing on or off. */
export interface VisioEnableRuleSetEdit {
	type: 'enable-rule-set';
	ruleSetId: string;
	enabled: boolean;
}
/**
 * Process > Import Rules From: copies every rule set of another .vsdx drawing. One with the same
 * name (in any case) replaces the drawing's own, whose issues go, as Visio's AddCopy does.
 */
export interface VisioImportRuleSetsEdit {
	type: 'import-rule-sets';
	source: Uint8Array;
}
export type VisioValidationEdit =
	| VisioRecordValidationEdit
	| VisioIgnoreValidationEdit
	| VisioEnableRuleSetEdit
	| VisioImportRuleSetsEdit;

const TYPES = /^(?:record-validation|ignore-validation|enable-rule-set|import-rule-sets)$/;
export const isVisioValidationEdit = (edit: { type: string }): edit is VisioValidationEdit =>
	TYPES.test(edit.type);

const MAX_ISSUES = 50_000;
const MAX_RULES = 20_000;
const invalid = (): never => fail('INVALID_EDIT', 'Invalid diagram validation command.');
const id = (value: unknown): string =>
	typeof value === 'string' && /^\d{1,10}$/.test(value) ? value : invalid();
const flag = (value: unknown): boolean => (typeof value === 'boolean' ? value : invalid());

/** Copy and validate a Check Diagram command. */
export function snapshotValidationEdit(edit: VisioValidationEdit): VisioValidationEdit {
	const { type } = edit;
	if (type === 'enable-rule-set')
		return { type, ruleSetId: id(edit.ruleSetId), enabled: flag(edit.enabled) };
	if (type === 'ignore-validation') {
		const target = edit.target ?? invalid();
		return {
			type,
			target:
				'issueId' in target
					? { issueId: id(target.issueId) }
					: { ruleSetId: id(target.ruleSetId), ruleId: id(target.ruleId) },
			ignored: flag(edit.ignored),
		};
	}
	if (type === 'import-rule-sets')
		return edit.source instanceof Uint8Array && edit.source.length
			? { type, source: Uint8Array.from(edit.source) }
			: invalid();
	const { rules, validated } = edit;
	if (!Array.isArray(rules) || rules.length > MAX_RULES) return invalid();
	if (validated !== undefined && !/^\d{4}(?:-\d\d){2}T\d\d(?::\d\d){2}$/.test(validated)) invalid();
	let count = 0;
	return {
		type,
		rules: rules.map((rule) => {
			count += Array.isArray(rule.issues) ? rule.issues.length : invalid();
			if (count > MAX_ISSUES) invalid();
			return {
				ruleSetId: id(rule.ruleSetId),
				ruleId: id(rule.ruleId),
				issues: rule.issues.map(({ pageId, shapeId }: VisioRuleTarget) => ({
					...(pageId === undefined ? {} : { pageId: id(pageId) }),
					...(shapeId === undefined ? {} : { shapeId: id(shapeId) }),
				})),
			};
		}),
		...(validated === undefined ? {} : { validated }),
	};
}
