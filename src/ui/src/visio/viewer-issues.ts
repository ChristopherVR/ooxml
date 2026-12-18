import {
	checkVisioDiagram,
	editErrorMessage,
	VISIO_DIAGRAM_RULE_SETS,
	type VisioDiagramIssue,
	type VisioRuleSetId,
} from 'ooxml-core/visio/ui';
import type { VisioDocument, VisioEdit, VisioShape } from 'ooxml-core/visio';
import { canEditDiagram, type ViewerController, type ViewerState } from './controller';
import { hasIssuesStrings, issuesText, loadIssuesStrings } from './issues-text';
import { ribbonLocale } from './ribbon-localize';
import type { VisioLocale } from './ribbon-locale';
import type { RibbonCommand } from './ribbon-parts';
import { IssuesPane } from './viewer-issues-pane';
import { OwnRules } from './viewer-own-rules';
import { OwnRuleSets } from './viewer-rule-sets';

type Box = HTMLElement & { checked: boolean; disabled: boolean };
type Run = (action: () => Promise<void>, success: string) => void;

/** What an issue is about, whatever number it has in the list: its rule and its target. */
function targetKey({ id, pageId, shapeId, stored }: VisioDiagramIssue): string {
	if (!stored) return id;
	const { rule, ruleSetName, ruleName } = stored;
	const names = rule ? [rule.ruleSetId, rule.ruleId] : [ruleSetName, ruleName];
	return JSON.stringify([...names, pageId, shapeId]);
}
const hasShape = (shapes: readonly VisioShape[], id: string): boolean =>
	shapes.some((shape) => shape.id === id || hasShape(shape.children, id));
function hasTarget(document: VisioDocument, { pageId, shapeId }: VisioDiagramIssue): boolean {
	const page = document.pages.find((item) => item.id === pageId);
	return !pageId || (!!page && (!shapeId || hasShape(page.shapes, shapeId)));
}

/**
 * Process > Check Diagram and the Issues window: the core's generic rules, then the rule sets the
 * drawing carries. An editable drawing keeps what its own rules found, and which of those issues
 * and rules are ignored, as Visio saves them; everything else lasts for this session.
 */
export class ViewerIssues {
	readonly pane: IssuesPane;
	readonly ruleSets: OwnRuleSets;
	readonly #own: OwnRules;
	#issues: VisioDiagramIssue[] = [];
	/** Ignored or not, for issues that cannot be marked in the drawing, by `targetKey`. */
	#session = new Map<string, { ignored: boolean; issue: VisioDiagramIssue }>();
	#enabled = new Set<VisioRuleSetId>(VISIO_DIAGRAM_RULE_SETS.map((set) => set.id));
	#selected: string | undefined;
	#checked = false;
	#source = -1;
	#document: unknown;
	#locale: VisioLocale = 'en';
	constructor(
		private readonly root: ShadowRoot,
		private readonly controller: ViewerController,
		private readonly announce: (message: string) => void,
		private readonly run: Run,
	) {
		this.pane = new IssuesPane(root);
		this.#own = new OwnRules(controller);
		const apply = (edit: VisioEdit, success: string) =>
			this.run(async () => {
				await this.controller.applyEdits([edit]);
				if (this.#checked) this.check();
			}, success);
		this.ruleSets = new OwnRuleSets(root, controller, apply, announce);
		this.pane.label(this.#t);
	}
	get host(): HTMLElement {
		return this.pane.host;
	}
	get open(): boolean {
		return !this.host.hidden;
	}
	get issues(): readonly VisioDiagramIssue[] {
		return this.#issues;
	}
	get ignored(): ReadonlySet<string> {
		return new Set(this.#issues.filter(this.#isIgnored).map((issue) => issue.id));
	}
	get #t() {
		return issuesText(this.#locale);
	}
	get #issue(): VisioDiagramIssue | undefined {
		return this.#issues.find((issue) => issue.id === this.#selected);
	}
	readonly #isIgnored = (issue: VisioDiagramIssue): boolean =>
		(this.#saves(issue) ? undefined : this.#session.get(targetKey(issue))?.ignored) ??
		issue.stored?.ignored === true;
	/** The drawing holds this issue's Ignored flag, so nothing else may say otherwise. */
	#saves(issue: VisioDiagramIssue): boolean {
		return !!issue.stored && this.#editable();
	}
	show(open = true): void {
		this.host.hidden = !open;
		this.render(this.controller.state);
	}
	toggleRuleSet(id: VisioRuleSetId): void {
		if (this.#enabled.has(id)) this.#enabled.delete(id);
		else this.#enabled.add(id);
		if (this.#checked) this.#run();
		this.render(this.controller.state);
	}
	/** Check Diagram: the enabled generic rule sets at once, then the drawing's own in a worker. */
	check(): void {
		const { document } = this.controller.state;
		if (!document || this.#own.running) return;
		this.#checked = true;
		const own = this.#own.has(document) ? this.#checkOwn() : undefined;
		if (!own) {
			this.#own.reset();
			this.#renderUnchecked();
		}
		this.#run();
		this.show(true);
		if (!own) this.#announceResult();
	}
	async #checkOwn(): Promise<void> {
		const outcome = await this.#own.check();
		if (outcome === 'stale' || this.controller.destroyed) return;
		this.#run();
		this.#renderUnchecked();
		this.render(this.controller.state);
		if (outcome === 'checked') this.#announceResult();
		else if (outcome === 'changed')
			this.announce(this.#t('The drawing changed during the check. Run Check Diagram again.'));
		else
			this.announce(
				this.#t("The drawing's own rules were not checked: {reason}", {
					reason: editErrorMessage(outcome),
				}),
			);
	}
	#announceResult(): void {
		const visible = this.#issues.filter((issue) => !this.#isIgnored(issue)).length;
		const unchecked = this.#own.unchecked;
		const found = !visible
			? this.#t('Check Diagram found no issues.')
			: visible === 1
				? this.#t('Check Diagram found 1 issue.')
				: this.#t('Check Diagram found {count} issues.', { count: visible });
		if (!unchecked) return this.announce(found);
		const rules =
			unchecked === 1
				? this.#t('1 rule was not checked.')
				: this.#t('{count} rules were not checked.', { count: unchecked });
		this.announce(`${found} ${rules}`);
	}
	/** Ignore This Issue, or stop ignoring it: the selected issue. */
	ignore(ignored = true): void {
		const issue = this.#issue;
		if (!issue || this.#isIgnored(issue) === ignored) return;
		const success = this.#t(ignored ? 'Ignored: {issue}' : 'No longer ignored: {issue}', {
			issue: issue.message,
		});
		const row = this.pane.row(issue.id)?.parentElement;
		const other = (row?.nextElementSibling ?? row?.previousElementSibling)?.firstElementChild;
		const next = (other as HTMLElement | null | undefined)?.dataset.issueId ?? issue.id;
		const saved = issue.stored?.issueId;
		if (saved !== undefined && this.#saves(issue)) {
			this.#session.delete(targetKey(issue));
			this.#edit({ type: 'ignore-validation', target: { issueId: saved }, ignored }, success);
		} else {
			this.#session.set(targetKey(issue), { ignored, issue });
			this.announce(success);
		}
		if (ignored && !this.pane.showIgnored.checked) this.#selected = undefined;
		this.#renderList();
		this.render(this.controller.state);
		this.#focus(next);
	}
	/** Ignore Rule, or stop ignoring it: the rule of the selected issue. */
	ignoreRule(): void {
		const { stored, id } = this.#issue ?? {};
		if (!stored?.rule || !id || !this.#editable()) return;
		const ignored = !stored.ruleIgnored;
		this.#edit(
			{ type: 'ignore-validation', target: stored.rule, ignored },
			this.#t(ignored ? 'Ignored the rule: {rule}' : 'The rule is used again: {rule}', {
				rule: stored.ruleName,
			}),
		);
		this.#focus(id);
	}
	/** Issues listed for a drawing that cannot be edited have nothing in it to change. */
	#editable(): boolean {
		return canEditDiagram(this.controller.state) && !this.#own.listedOnly;
	}
	#edit(edit: VisioEdit, success: string): void {
		this.run(() => this.controller.applyEdits([edit]), success);
	}
	/** Keeps the keyboard in the window when the pressed button went or was disabled. */
	#focus(id: string): void {
		if (this.open && this.host.contains(this.root.activeElement))
			(this.pane.row(id) ?? this.pane.showIgnored).focus();
	}
	#run(): void {
		const { document } = this.controller.state;
		const shown = document && this.#own.listed(document);
		const selected = this.#issue && targetKey(this.#issue);
		this.#issues = shown ? checkVisioDiagram(shown, { ruleSets: this.#enabled }) : [];
		// A check may number the issues it lists anew.
		this.#selected = this.#issues.find((issue) => targetKey(issue) === selected)?.id;
		// A shape that gets the ID of a deleted one starts without its ignored issues.
		for (const [key, { issue }] of this.#session)
			if (!document || !hasTarget(document, issue)) this.#session.delete(key);
		this.#document = document;
		this.#renderList();
	}
	#go(issue: VisioDiagramIssue): void {
		this.#selected = issue.id;
		const document = this.controller.state.document;
		const index = document?.pages.findIndex((page) => page.id === issue.pageId) ?? -1;
		if (index >= 0 && index !== this.controller.state.pageIndex) this.controller.setPage(index);
		// A page or document issue of the drawing's own rules has no shape to select.
		if (issue.shapeId) this.controller.selectShape({ id: issue.shapeId, name: issue.shapeName });
		this.#renderList();
		this.render(this.controller.state);
	}
	wire(): () => void {
		const Abort = this.root.ownerDocument.defaultView?.AbortController ?? AbortController;
		const events = new Abort();
		const options = { signal: events.signal };
		this.host.addEventListener(
			'click',
			(event) => {
				const target = event.target as Element;
				if (target.closest('[data-issues-close]')) return this.show(false);
				const row = target.closest<HTMLButtonElement>('[data-issue-id]');
				const issue = row && this.#issues.find((item) => item.id === row.dataset.issueId);
				if (issue) this.#go(issue);
			},
			options,
		);
		const { ignoreIssue, ignoreRule, showIgnored } = this.pane;
		ignoreIssue.addEventListener(
			'click',
			() => {
				const issue = this.#issue;
				if (issue) this.ignore(!this.#isIgnored(issue));
			},
			options,
		);
		ignoreRule.addEventListener('click', () => this.ignoreRule(), options);
		showIgnored.addEventListener('change', () => this.#renderList(), options);
		this.ruleSets.wire(events.signal);
		return () => events.abort();
	}
	#renderUnchecked(): void {
		this.#own.renderUnchecked(this.pane.unchecked, this.#t);
	}
	#renderList(): void {
		const pages = new Map(
			this.controller.state.document?.pages.map((page) => [page.id, page.name]),
		);
		const rows = this.#issues.map((issue) => ({
			issue,
			page: pages.get(issue.pageId) ?? issue.pageId,
			ignored: this.#isIgnored(issue),
			saved: !!issue.stored && !this.#own.ran(issue.stored.rule),
		}));
		const shown = rows.filter((row) => !row.ignored);
		this.pane.renderList(this.pane.showIgnored.checked ? rows : shown, this.#selected, this.#t);
		const count = shown.length;
		const ignored = rows.length - count;
		const issues = count === 1 ? '1 issue' : '{count} issues';
		this.pane.summary.textContent = !this.#checked
			? this.#t('Run Check Diagram to find issues.')
			: this.#own.running
				? this.#t("Checking the drawing's own rules…")
				: this.#t(ignored ? `${issues}, {ignored} ignored.` : `${issues}.`, { count, ignored });
	}
	#relabel(): void {
		this.pane.label(this.#t);
		this.#renderList();
		this.#renderUnchecked();
	}
	/** Follows the ribbon's language; the window's own wording loads when it is first open. */
	#localize(): void {
		const ribbon = this.root.querySelector('office-ui-ribbon');
		const locale = ribbon ? ribbonLocale(ribbon) : 'en';
		if (locale !== this.#locale) {
			this.#locale = locale;
			this.#relabel();
		}
		if (this.open && !hasIssuesStrings(locale))
			void loadIssuesStrings(locale).then(
				() => {
					if (this.controller.destroyed) return;
					this.#relabel();
					this.render(this.controller.state);
				},
				() => {}, // Offline: the window stays in English.
			);
	}
	render(state: ViewerState): void {
		let source: number;
		try {
			source = this.controller.sourceGeneration;
		} catch {
			return; // A destroyed controller renders nothing more.
		}
		this.#localize();
		if (source !== this.#source) {
			// Another drawing: its issues, ignores and selection start fresh.
			this.#source = source;
			this.#issues = [];
			this.#session.clear();
			this.#selected = undefined;
			this.#checked = false;
			this.#own.reset();
			this.#document = state.document;
			this.pane.showIgnored.checked = state.document?.validation?.properties?.showIgnored === true;
			this.#renderList();
			this.#renderUnchecked();
		} else if (this.#checked && state.document !== this.#document) this.#run();
		this.ruleSets.render(state, this.#t);
		this.#renderCommands(state);
	}
	#renderCommands(state: ViewerState): void {
		const t = this.#t;
		const button = (name: string) => this.root.querySelector<RibbonCommand>(`[command="${name}"]`);
		const menu = this.root.querySelector<RibbonCommand>('[data-menu="check-diagram"]');
		if (menu) menu.disabled = !state.document || state.loading;
		const now = button('check-diagram-now');
		if (now) now.disabled = !state.document || state.loading;
		for (const set of VISIO_DIAGRAM_RULE_SETS)
			button(`rule-set-${set.id}`)?.setAttribute('checked', String(this.#enabled.has(set.id)));
		const issue = this.#issue;
		const ignored = !!issue && this.#isIgnored(issue);
		const { busy } = state.edit;
		const { ignoreIssue, ignoreRule } = this.pane;
		ignoreIssue.textContent = t(ignored ? 'Stop Ignoring Issue' : 'Ignore This Issue');
		ignoreIssue.disabled = !issue || busy || !!issue.stored?.ruleIgnored;
		ignoreRule.textContent = t(issue?.stored?.ruleIgnored ? 'Stop Ignoring Rule' : 'Ignore Rule');
		ignoreRule.disabled = !issue?.stored?.rule || busy || !this.#editable();
		const ignore = button('ignore-issue');
		if (ignore) {
			ignore.disabled = !issue || ignored || busy;
			ignore.title = t(
				!issue
					? 'Ignore This Issue: select an issue in the Issues window first.'
					: issue.stored && this.#editable()
						? 'Ignore This Issue (saved in the drawing)'
						: 'Ignore This Issue (for this session; not saved in the file)',
			);
		}
		const box = this.root.querySelector<Box>('[data-check="issues-window"]');
		if (box) {
			box.checked = this.open;
			box.disabled = !state.document;
		}
	}
}
