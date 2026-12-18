import type { VisioRuleResult, VisioValidation } from 'ooxml-core/visio';
import type { Translate } from './issues-text';

const LISTED = 200;

function reasonOf({ reason, detail }: VisioRuleResult, t: Translate): string {
	if (reason === 'code') return t('An add-in checks this rule with its own code.');
	if (reason === 'limit') return t('The rules need more work than one check does.');
	// A rule without a reason of its own was never reached.
	if (!reason) return t('The check failed: {reason}', { reason: detail ?? '' });
	return detail
		? t('It uses something this viewer cannot work out: {detail}', { detail })
		: t('It uses something this viewer cannot work out.');
}

/** "n rules were not checked", with each rule and why; hidden when every rule was checked. */
export function renderUncheckedRules(
	host: HTMLDetailsElement,
	validation: VisioValidation | undefined,
	results: readonly VisioRuleResult[],
	t: Translate,
): void {
	const doc = host.ownerDocument;
	const rules = new Map(
		validation?.ruleSets?.flatMap((set) =>
			set.rules.map((rule) => [`${set.id}/${rule.id}`, { set, rule }] as const),
		),
	);
	const unchecked = results.flatMap((result) => {
		const known = rules.get(`${result.ruleSetId}/${result.ruleId}`);
		return known && result.status === 'not-checked' ? [{ ...known, result }] : [];
	});
	host.hidden = !unchecked.length;
	const summary = doc.createElement('summary');
	summary.textContent =
		unchecked.length === 1
			? t('1 rule was not checked.')
			: t('{count} rules were not checked.', { count: unchecked.length });
	const list = doc.createElement('ul');
	for (const { set, rule, result } of unchecked.slice(0, LISTED)) {
		const item = doc.createElement('li');
		const name = doc.createElement('span');
		name.textContent = `${rule.description || rule.nameU || rule.id} · ${set.name ?? set.nameU ?? set.id}`;
		const reason = doc.createElement('span');
		reason.className = 'issue-where';
		reason.textContent = reasonOf(result, t);
		item.append(name, reason);
		list.append(item);
	}
	if (unchecked.length > LISTED) {
		const more = doc.createElement('li');
		more.textContent = t('And {count} more.', { count: unchecked.length - LISTED });
		list.append(more);
	}
	host.replaceChildren(summary, list);
}

/** The results of a check that failed as a whole: every rule it would have run is not checked. */
export const failedRules = (validation: VisioValidation | undefined, why: string) =>
	(validation?.ruleSets ?? [])
		.filter((set) => set.enabled !== false)
		.flatMap((set) =>
			set.rules.map(({ id: ruleId, ignored }): VisioRuleResult => ({
				ruleSetId: set.id,
				ruleId,
				...(ignored ? { status: 'ignored' } : { status: 'not-checked', detail: why }),
				issues: [],
			})),
		);
