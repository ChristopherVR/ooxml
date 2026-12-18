import { VISIO_DIAGRAM_RULE_SETS, type VisioDiagramIssue } from 'ooxml-core/visio/ui';
import type { Translate } from './issues-text';

/** What the Issues window shows for one issue, apart from the issue itself. */
export interface IssueRow {
	issue: VisioDiagramIssue;
	page: string;
	ignored: boolean;
	/** Its rule was not run by the last check, so it is listed as it was saved. */
	saved: boolean;
}

/** The markup of the Issues window (Process > Check Diagram); `ViewerIssues` owns its state. */
export class IssuesPane {
	readonly host: HTMLElement;
	readonly list: HTMLUListElement;
	readonly summary: HTMLParagraphElement;
	readonly showIgnored: HTMLInputElement;
	readonly ignoreIssue: HTMLButtonElement;
	readonly ignoreRule: HTMLButtonElement;
	readonly unchecked: HTMLDetailsElement;
	readonly #title: HTMLSpanElement;
	readonly #close: HTMLButtonElement;
	readonly #ignoredText: Text;
	readonly #note: HTMLParagraphElement;
	constructor(private readonly root: ShadowRoot) {
		const doc = root.ownerDocument;
		const button = (className: string) => {
			const el = doc.createElement('button');
			el.type = 'button';
			el.className = className;
			return el;
		};
		this.host = doc.createElement('aside');
		this.host.className = 'review-pane issues-pane';
		this.host.hidden = true;
		const heading = doc.createElement('div');
		heading.className = 'pane-heading';
		this.#title = doc.createElement('span');
		this.#close = button('pane-close');
		this.#close.dataset.issuesClose = '';
		this.#close.textContent = '×';
		heading.append(this.#title, this.#close);
		this.summary = doc.createElement('p');
		this.summary.className = 'issues-summary';
		this.summary.setAttribute('role', 'status');
		this.list = doc.createElement('ul');
		this.list.className = 'issues-list';
		const actions = doc.createElement('div');
		actions.className = 'issues-actions';
		this.ignoreIssue = button('issues-ignore-issue');
		this.ignoreRule = button('issues-ignore-rule');
		actions.append(this.ignoreIssue, this.ignoreRule);
		const ignored = doc.createElement('label');
		ignored.className = 'issues-ignored';
		this.showIgnored = doc.createElement('input');
		this.showIgnored.type = 'checkbox';
		this.#ignoredText = doc.createTextNode('');
		ignored.append(this.showIgnored, this.#ignoredText);
		this.unchecked = doc.createElement('details');
		this.unchecked.className = 'issues-unchecked';
		this.unchecked.hidden = true;
		this.#note = doc.createElement('p');
		this.#note.className = 'issues-note';
		this.host.append(
			heading,
			this.summary,
			this.list,
			actions,
			ignored,
			this.unchecked,
			this.#note,
		);
		(root.querySelector('.workspace') ?? root).append(this.host);
	}
	/** The wording that does not depend on the issues. */
	label(t: Translate): void {
		this.host.setAttribute('aria-label', t('Issues'));
		this.#title.textContent = t('Issues');
		this.#close.setAttribute('aria-label', t('Close the Issues window'));
		this.list.setAttribute('aria-label', t('Diagram issues'));
		this.#ignoredText.data = ` ${t('Show ignored issues')}`;
		this.#note.textContent = t(
			"Generic checks first, then the drawing's own rules. What you ignore of the drawing's own rules is saved in an editable drawing; anything else is remembered until it is closed.",
		);
	}
	renderList(rows: readonly IssueRow[], selected: string | undefined, t: Translate): void {
		const doc = this.host.ownerDocument;
		const active = this.root.activeElement as HTMLElement | null;
		const focused = this.list.contains(active) ? active!.dataset.issueId : undefined;
		this.list.replaceChildren(
			...rows.map(({ issue, page, ignored, saved }) => {
				const item = doc.createElement('li');
				const button = doc.createElement('button');
				button.type = 'button';
				button.dataset.issueId = issue.id;
				button.setAttribute('aria-pressed', String(issue.id === selected));
				const message = doc.createElement('span');
				message.className = 'issue-message';
				message.textContent = issue.message;
				const where = doc.createElement('span');
				where.className = 'issue-where';
				const set = VISIO_DIAGRAM_RULE_SETS.find(({ id }) => id === issue.ruleSet);
				where.textContent = [
					page || t('Document'),
					issue.stored?.ruleSetName ?? (set ? t(set.name) : issue.ruleSet),
					...(saved ? [t('Saved earlier, not checked now')] : []),
					...(ignored ? [t('Ignored')] : []),
				].join(' · ');
				button.append(message, where);
				item.append(button);
				return item;
			}),
		);
		if (focused !== undefined) this.row(focused)?.focus();
	}
	row(id: string): HTMLButtonElement | undefined {
		return [...this.list.querySelectorAll<HTMLButtonElement>('[data-issue-id]')].find(
			(button) => button.dataset.issueId === id,
		);
	}
}
