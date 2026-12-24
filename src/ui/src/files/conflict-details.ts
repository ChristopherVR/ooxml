// The conflict dialog's Details: why combining stopped and which package parts each side changed.
import { html, nothing, type TemplateResult } from 'lit';
import type { ConflictText, ConflictTextKey } from './conflict-text';
import type { ConflictComparison, PartChange } from './conflict-versions';

/** The reasons a storage session gives itself; a merger's own diagnostics are shown as they are. */
const REASONS: Readonly<Record<string, ConflictTextKey>> = {
	'remote-keeps-changing': 'issueKeepsChanging',
	'merge-failed': 'issueFailed',
	'invalid-merge-result': 'issueFailed',
	'file-format-changed': 'issueFormat',
};
const CHANGES = {
	changed: 'partChanged',
	added: 'partAdded',
	removed: 'partRemoved',
} as const satisfies Record<PartChange['change'], ConflictTextKey>;

export function issueText(issue: string, { t }: ConflictText): string {
	if (issue.startsWith('unsupported-merge-kind:')) return t('issueNoMerger');
	const key = Object.hasOwn(REASONS, issue) ? REASONS[issue] : undefined;
	return key ? t(key) : issue;
}

/** `comparison` is undefined while the versions are compared. */
export function conflictDetails(
	issues: readonly string[],
	comparison: ConflictComparison | 'failed' | undefined,
	text: ConflictText,
): TemplateResult {
	const { t } = text;
	const list = (title: ConflictTextKey, items: readonly (string | TemplateResult)[]) =>
		items.length
			? html`<p>${t(title)}</p>
					<ul>
						${items.map((item) => html`<li>${item}</li>`)}
					</ul>`
			: nothing;
	const parts = (changes: readonly PartChange[]) =>
		changes.map(({ name, change }) => html`<code dir="ltr">${t(CHANGES[change], { name })}</code>`);
	const why = list(
		'why',
		issues.map((issue) => issueText(issue, text)),
	);
	if (!comparison) return html`${why}<p>${t('loading')}</p>`;
	if (comparison === 'failed') return html`${why}<p>${t('compareFailed')}</p>`;
	return html`${why}${
		comparison.remote.length
			? list('changedRemote', parts(comparison.remote))
			: html`<p>${t('sameContent')}</p>`
	}${list('changedLocal', parts(comparison.local))}${list('changedBoth', parts(comparison.both))}`;
}
