// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import { HeadingNavigator } from './heading-navigator';
import { createSearchPanel } from './search-panel';
import { fixture } from './__fixtures__/search-stories';

afterEach(() => document.body.replaceChildren());

describe('Find In and the Navigation pane results', () => {
	it("lists the document's stories in Find In and limits the count to the one chosen", () => {
		const { view, host } = fixture();
		const panel = createSearchPanel({ getView: () => view, stories: host });
		document.body.append(panel.element);
		panel.open();
		const scope = panel.element.querySelector<HTMLSelectElement>('[aria-label="Find in"]')!;
		expect(scope.closest('label')?.hidden).toBe(false);
		expect([...scope.options].map((option) => option.textContent)).toEqual([
			'Entire document',
			'Main Document',
			'Headers and Footers',
			'Comments',
			'Footnotes',
			'Endnotes',
			'Text Boxes',
		]);
		const query = panel.element.querySelector<HTMLInputElement>('[aria-label="Find text"]')!;
		query.value = 'zq';
		query.dispatchEvent(new Event('input'));
		const status = panel.element.querySelector('[role="status"]')!;
		expect(status.textContent).toBe('11 matches');
		scope.value = 'comments';
		scope.dispatchEvent(new Event('change'));
		expect(status.textContent).toBe('2 matches');
		panel.setLocale('de');
		expect(scope.selectedOptions[0]?.textContent).toBe('Kommentare');
		expect(scope.value).toBe('comments');
		view.destroy();
	});

	it('hides Find In when Find searches the body only', () => {
		const { view } = fixture();
		const panel = createSearchPanel({ getView: () => view });
		document.body.append(panel.element);
		panel.open();
		const scope = panel.element.querySelector<HTMLSelectElement>('[aria-label="Find in"]')!;
		expect(scope.closest('label')?.hidden).toBe(true);
		view.destroy();
	});

	it('shows every story in the Results list and selects the result chosen', () => {
		const { view, host, model } = fixture();
		const nav = new HeadingNavigator({
			model,
			view: () => view,
			goTo: vi.fn(),
			close: vi.fn(),
			stories: host,
		});
		document.body.append(nav.element);
		nav.setOpen(true);
		const tree = nav.element.querySelector<HTMLElement>('[role=tree]')!;
		const input = nav.element.querySelector<HTMLInputElement>('[aria-label="Search document"]')!;
		const list = nav.element.querySelector<HTMLElement>('[aria-label="Results"]')!;
		expect(list.hidden).toBe(true);
		input.value = 'zq';
		input.dispatchEvent(new Event('input'));
		expect(tree.hidden).toBe(true);
		expect(list.hidden).toBe(false);
		expect(nav.element.querySelector('.dve-nav-results-status')?.textContent).toBe('11 results');
		const results = [...list.querySelectorAll<HTMLButtonElement>('.dve-nav-result')];
		expect(
			results.map((result) => result.querySelector('.dve-nav-result-story')?.textContent ?? ''),
		).toEqual([
			'',
			'Header -Section 1-',
			'Header -Section 1-',
			'First page footer -Section 1-',
			'Footnotes',
			'Footnotes',
			'Endnotes',
			'Comments',
			'Comments',
			'Text Boxes',
			'Text Boxes',
		]);
		expect(results[0]?.querySelector('strong')?.textContent).toBe('zq');
		expect(results[0]?.textContent).toBe('zq body ');
		results[7]!.click();
		expect(host.showComment).toHaveBeenLastCalledWith('10', { start: 0, length: 2 });
		expect(results[7]?.getAttribute('aria-current')).toBe('true');
		input.value = '';
		input.dispatchEvent(new Event('input'));
		expect(tree.hidden).toBe(false);
		expect(list.hidden).toBe(true);
		view.destroy();
	});
});
