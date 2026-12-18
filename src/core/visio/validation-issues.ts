import type { VisioRuleResult } from './validation-check';
import type { VisioValidation, VisioValidationIssue } from './validation';

/** What Visio writes for the page of a document issue, and for the shape of a page issue. */
export const NO_VALIDATION_TARGET = '4294967295';

/** The page and shape an issue names; undefined where it names none. */
export function visioIssueTarget(issue: VisioValidationIssue): {
	pageId?: string;
	shapeId?: string;
} {
	const named = (id: string | undefined) => (id === NO_VALIDATION_TARGET ? undefined : id);
	const pageId = named(issue.target?.pageId);
	const shapeId = named(issue.target?.shapeId);
	return {
		...(pageId === undefined ? {} : { pageId }),
		...(pageId === undefined || shapeId === undefined ? {} : { shapeId }),
	};
}

/** The checked rules of a check, with what each found. */
export type VisioCheckedRule = Pick<VisioRuleResult, 'ruleSetId' | 'ruleId' | 'issues'>;

/**
 * Gives IDs no entry has: after the highest one, and from 1 again past the 32-bit numbers Visio
 * reads (4294967295 stands for "none").
 */
export function freeValidationIds(taken: Iterable<string>): () => string {
	const used = new Set(Array.from(taken, Number));
	const limit = Number(NO_VALIDATION_TARGET) - 1;
	let last = 0;
	for (const id of used) if (id <= limit && id > last) last = id;
	return () => {
		do last = last >= limit ? 1 : last + 1;
		while (used.has(last));
		used.add(last);
		return String(last);
	};
}

const key = (...parts: (string | undefined)[]) => parts.map((part) => part ?? '').join('/');

/**
 * The issues a drawing keeps after a check, as Visio keeps them: an issue found again stays as it
 * was saved (its ID and Ignored flag), a new one gets the next free ID, and one no longer found
 * goes. Issues of rules that were not checked, of ignored rules and of unknown rules stay; those
 * of a rule set that is switched off go, and so do those whose page or shape is gone. Returns the
 * list it was given when nothing changes.
 */
export function mergeVisioRuleResults(
	validation: VisioValidation,
	checked: readonly VisioCheckedRule[],
	exists: (target: { pageId?: string; shapeId?: string }) => boolean = () => true,
): readonly VisioValidationIssue[] {
	const saved = validation.issues ?? [];
	const disabled = new Set(
		validation.ruleSets?.filter((set) => set.enabled === false).map((set) => set.id),
	);
	const found = new Map<string, Set<string>>();
	for (const rule of checked)
		found.set(
			key(rule.ruleSetId, rule.ruleId),
			new Set(rule.issues.map((issue) => key(issue.pageId, issue.shapeId))),
		);
	const nextId = freeValidationIds(saved.map((issue) => issue.id));
	const kept = saved.filter((issue) => {
		const target = visioIssueTarget(issue);
		if (issue.rule?.ruleSetId !== undefined && disabled.has(issue.rule.ruleSetId)) return false;
		const targets = found.get(key(issue.rule?.ruleSetId, issue.rule?.ruleId));
		// Deleting the target leaves only the issues found now that are not saved yet.
		return targets ? targets.delete(key(target.pageId, target.shapeId)) : exists(target);
	});
	const added: VisioValidationIssue[] = [];
	for (const { ruleSetId, ruleId, issues } of checked) {
		const targets = found.get(key(ruleSetId, ruleId))!;
		for (const { pageId, shapeId } of issues) {
			if (!targets.delete(key(pageId, shapeId))) continue;
			added.push({
				id: nextId(),
				target: {
					pageId: pageId ?? NO_VALIDATION_TARGET,
					shapeId: shapeId ?? NO_VALIDATION_TARGET,
				},
				rule: { ruleSetId, ruleId },
			});
		}
	}
	return added.length || kept.length !== saved.length ? [...kept, ...added] : saved;
}
