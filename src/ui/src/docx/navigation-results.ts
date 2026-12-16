// The Navigation pane's search box and Results list: every match in every story (the body,
// headers and footers, notes, comments and text boxes, in Find's order), each with its story and
// the text around it. Choosing one selects it as Find Next would.
import type { EditorView } from 'prosemirror-view';
import { SearchController, type SearchResult, type SearchStoryHost } from './search-controller';
import { storyLabel } from './search-panel-options';
import { translate, translateTemplate, type EditorLocale } from './localization';

export const navigationResultsStyle = `.dve-nav-search{display:flex;flex-direction:column;gap:6px;padding:0 12px 8px}.dve-nav-search input{box-sizing:border-box;width:100%;height:29px;padding:4px 7px;border:1px solid var(--line,#ddd);border-radius:3px;background:var(--surface,#fff);color:var(--ink,#222);font:inherit}.dve-nav-results-status{color:var(--muted,#666);font-size:12px}.dve-nav-results{overflow:auto;flex:1;margin:0;padding:4px 8px;list-style:none}.dve-nav-results[hidden],.dve-nav-results-status[hidden]{display:none}.dve-nav-result{display:block;width:100%;margin:0 0 4px;padding:6px 8px;border:1px solid transparent;border-radius:3px;background:none;color:inherit;font:inherit;text-align:left;cursor:pointer}.dve-nav-result:hover{background:var(--hover,#f2f4f7)}.dve-nav-result[aria-current=true]{border-color:var(--blue,#1769aa);background:var(--blue-soft,#e5f0fc)}.dve-nav-result-story{display:block;color:var(--muted,#666);font-size:11px}.dve-nav-result strong{font-weight:700}@media (forced-colors:active){.dve-nav-result[aria-current=true],.dve-nav-result[aria-current=true] .dve-nav-result-story{forced-color-adjust:none;border-color:Highlight;background:Highlight;color:HighlightText}}`;

export class NavigationResults {
	readonly element = document.createElement('div');
	/** The list, placed by the pane where its headings tree goes. */
	readonly list = document.createElement('ul');
	private readonly input = document.createElement('input');
	private readonly status = document.createElement('p');
	private readonly controller: SearchController;
	private locale: EditorLocale = 'en';
	private signature = '';

	constructor(
		getView: () => EditorView | undefined,
		stories: SearchStoryHost,
		private readonly changed: () => void,
	) {
		this.controller = new SearchController(getView, stories);
		this.element.className = 'dve-nav-search';
		this.input.type = 'search';
		this.input.className = 'dve-nav-search-input';
		this.input.addEventListener('input', () => {
			this.refresh(this.locale);
			this.changed();
		});
		this.input.addEventListener('keydown', (event) => {
			if (event.key === 'Enter') {
				event.preventDefault();
				this.controller[event.shiftKey ? 'findPrevious' : 'findNext']();
				this.render();
			}
		});
		this.status.className = 'dve-nav-results-status';
		this.status.setAttribute('role', 'status');
		this.list.className = 'dve-nav-results';
		this.list.addEventListener('click', (event) => {
			const item =
				event.target instanceof Element
					? event.target.closest<HTMLElement>('.dve-nav-result')
					: null;
			if (!item) return;
			this.controller.selectResult(Number(item.dataset.index));
			this.render();
		});
		this.element.append(this.input, this.status);
		this.setLocale('en');
	}

	/** Whether the search box holds a query, so the list stands in for the headings. */
	get active(): boolean {
		return this.input.value !== '';
	}

	setLocale(locale: EditorLocale): void {
		this.locale = locale;
		const label = translate(locale, 'Search document');
		this.input.setAttribute('aria-label', label);
		this.input.placeholder = label;
		this.list.setAttribute('aria-label', translate(locale, 'Results'));
	}

	/** Searches again (the document or the query changed) and redraws the list. */
	refresh(locale: EditorLocale): void {
		if (locale !== this.locale) this.setLocale(locale);
		this.controller.search(this.input.value);
		this.render();
	}

	private render(): void {
		const active = this.active;
		this.status.hidden = this.list.hidden = !active;
		const { count, active: current } = this.controller.status;
		this.status.textContent = !count
			? translate(this.locale, 'No matches')
			: count === 1
				? translate(this.locale, '1 result')
				: translateTemplate(this.locale, '{count} results', { count });
		const results = active ? this.controller.results() : [];
		const signature = `${this.locale}|${JSON.stringify(results)}`;
		if (signature !== this.signature) {
			this.signature = signature;
			const focused = this.list.querySelector<HTMLElement>('.dve-nav-result:focus')?.dataset.index;
			this.list.replaceChildren(...results.map((result) => this.item(result)));
			if (focused !== undefined)
				this.list.querySelector<HTMLElement>(`.dve-nav-result[data-index="${focused}"]`)?.focus();
		}
		for (const button of this.list.querySelectorAll<HTMLElement>('.dve-nav-result'))
			button.setAttribute('aria-current', String(Number(button.dataset.index) === current - 1));
	}

	private item(result: SearchResult): HTMLLIElement {
		const item = document.createElement('li');
		const button = document.createElement('button');
		button.type = 'button';
		button.className = 'dve-nav-result';
		button.dataset.index = String(result.index);
		if (result.story.kind !== 'main') {
			const story = document.createElement('span');
			story.className = 'dve-nav-result-story';
			story.textContent = storyLabel(this.locale, result.story);
			button.append(story);
		}
		const match = document.createElement('strong');
		match.textContent = result.text;
		button.append(result.before, match, result.after);
		item.append(button);
		return item;
	}
}
