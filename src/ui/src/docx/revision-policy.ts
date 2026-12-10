/**
 * `customization.revisions` of `<docx-editor>`: who may accept and who may reject tracked
 * changes. A review workflow lets a reviewer take back their own suggestions while the decision
 * on everyone else's stays with the drafting author. The review controller applies it to every
 * Accept and Reject command, and the ribbon disables the controls it refuses.
 */
import type { RevisionFilter } from 'ooxml-core/docx';
import type { Node } from 'prosemirror-model';
import { otherChangeAuthorsInRow, type RevisionRange } from './review-commands';

/**
 * Who may resolve a tracked change: everyone (`any`, the default), only the change's author
 * (`own`, matched against `reviewAuthor`) or nobody (`none`).
 */
export type WordRevisionRule = 'any' | 'own' | 'none';

/**
 * `customization.revisions`: who may accept and who may reject tracked changes. A review policy,
 * not document protection: the `review` capability and `w:documentProtection` still decide
 * whether changes can be resolved at all.
 */
export interface WordRevisionPolicy {
	readonly accept?: WordRevisionRule | undefined;
	readonly reject?: WordRevisionRule | undefined;
}

/** `customization.revisions` with its defaults (`any`). */
export interface ResolvedWordRevisionPolicy {
	readonly accept: WordRevisionRule;
	readonly reject: WordRevisionRule;
}

/** Resolves `customization.revisions` (unset rules: `any`). */
export function resolveRevisionPolicy(
	policy: WordRevisionPolicy | null | undefined,
): ResolvedWordRevisionPolicy {
	return { accept: policy?.accept ?? 'any', reject: policy?.reject ?? 'any' };
}

/** Whether `rule` lets `currentAuthor` resolve a change made by `changeAuthor`. */
export function revisionRuleAllows(
	rule: WordRevisionRule,
	changeAuthor: string | undefined,
	currentAuthor: string,
): boolean {
	return rule === 'any' || (rule === 'own' && changeAuthor === currentAuthor);
}

/**
 * The filter a bulk Accept or Reject (all, all shown, all formatting) runs with under `rule`:
 * `any` keeps `filter`, `own` narrows its reviewers to `currentAuthor`, and `none` refuses
 * (undefined).
 */
export function revisionRuleFilter(
	rule: WordRevisionRule,
	filter: RevisionFilter,
	currentAuthor: string,
): RevisionFilter | undefined {
	if (rule === 'none') return undefined;
	if (rule === 'any') return filter;
	const authors = filter.authors
		? filter.authors.filter((author) => author === currentAuthor)
		: [currentAuthor];
	return { ...filter, authors };
}

/**
 * Whether `rule` lets `currentAuthor` accept or reject `range` in `doc`. A tracked row is kept or
 * removed whole, so under `own` a row holding another reviewer's change is refused: resolving it
 * would decide that change too.
 */
export function revisionPolicyAllows(
	rule: WordRevisionRule,
	range: RevisionRange | undefined,
	doc: Node,
	currentAuthor: string,
): boolean {
	if (!range || !revisionRuleAllows(rule, range.author, currentAuthor)) return false;
	return (
		rule !== 'own' ||
		otherChangeAuthorsInRow(doc, range).every((author) => author === currentAuthor)
	);
}
