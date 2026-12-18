import type { VisioRuleCheckOptions, VisioRuleResult } from './validation-check';

export type { VisioRuleCheckOptions, VisioRuleResult, VisioRuleTarget } from './validation-check';
export type { VisioRuleSkipReason } from './validation-values';

/**
 * Runs the enabled rule sets a drawing carries (its RuleFilter and RuleTest expressions), as
 * Visio's Check Diagram does, and reports every rule: `checked` with the targets that break it,
 * `ignored`, or `not-checked` when the rule has no expression, uses something this evaluator
 * cannot prove, or the check ran out of its shared work limit. The evaluator loads on first use.
 */
export async function checkVisioValidationRules(
	input: Uint8Array | ArrayBuffer,
	options?: VisioRuleCheckOptions,
): Promise<VisioRuleResult[]> {
	const check = await import('./validation-check');
	return check.checkVisioValidationRules(input, options);
}
