import { afterEach, beforeAll, describe, expect, it } from 'vitest';
import { demoProject } from '../__fixtures__/vba-fixtures';
import { defineVbaProjectTree, type OfficeUiVbaProjectTree } from './project-tree';

beforeAll(() => defineVbaProjectTree());
afterEach(() => document.body.replaceChildren());

const key = (el: Element, k: string) =>
	el.dispatchEvent(
		new KeyboardEvent('keydown', { key: k, bubbles: true, composed: true, cancelable: true }),
	);

function mount(project = demoProject()) {
	const tree = document.createElement('office-ui-vba-project-tree') as OfficeUiVbaProjectTree;
	tree.project = project;
	tree.selected = 'Module1';
	document.body.append(tree);
	const root = tree.shadowRoot!;
	const events: string[] = [];
	tree.addEventListener('office-vba-module-select', (e) =>
		events.push(`select:${(e as CustomEvent).detail.module}`),
	);
	tree.addEventListener('office-vba-module-open', (e) =>
		events.push(`open:${(e as CustomEvent).detail.module}`),
	);
	const focused = () => root.activeElement as HTMLElement | null;
	const name = (item: Element | null) => item?.querySelector('.label')?.textContent;
	return { tree, root, events, focused, name };
}

describe('office-ui-vba-project-tree', () => {
	it('shows the project, the host-named folders with modules and one Tab stop', () => {
		const { root, name } = mount();
		const items = [...root.querySelectorAll('[role="treeitem"]')];
		expect(items.map(name)).toEqual([
			'VBAProject (Book1.xlsm)',
			'Microsoft Excel Objects',
			'ThisWorkbook',
			'Sheet1',
			'Modules',
			'Module1',
			'Class Modules',
			'Counter',
		]);
		expect(root.querySelector('[role="tree"]')?.getAttribute('aria-label')).toBe(
			'Project Explorer',
		);
		expect(items.filter((item) => item.getAttribute('tabindex') === '0').map(name)).toEqual([
			'Module1',
		]);
		expect(root.querySelector('[aria-selected="true"]')?.getAttribute('aria-level')).toBe('3');
		expect(items[1]?.getAttribute('aria-expanded')).toBe('true');
		expect(root.querySelector('[data-row="group-form"]')).toBeNull();
	});

	it('walks, opens and closes with the arrow keys and selects as it goes', () => {
		const { root, events, focused, name } = mount();
		const tree = root.querySelector('[role="tree"]')!;
		(root.querySelector('[tabindex="0"]') as HTMLElement).focus();
		key(tree, 'ArrowDown');
		expect(name(focused())).toBe('Class Modules');
		key(tree, 'ArrowDown');
		expect(name(focused())).toBe('Counter');
		expect(events).toEqual(['select:Counter']);
		key(tree, 'ArrowLeft');
		expect(name(focused())).toBe('Class Modules');
		key(tree, 'ArrowLeft');
		expect(focused()?.getAttribute('aria-expanded')).toBe('false');
		expect(root.querySelector('[data-row="module-Counter"]')).toBeNull();
		key(tree, 'ArrowRight');
		expect(focused()?.getAttribute('aria-expanded')).toBe('true');
		key(tree, 'Home');
		expect(name(focused())).toBe('VBAProject (Book1.xlsm)');
		key(tree, 'End');
		key(tree, 'Enter');
		expect(events.at(-1)).toBe('open:Counter');
	});

	it('opens a module on double click', () => {
		const { root, events } = mount();
		root
			.querySelector('[data-row="module-Sheet1"]')!
			.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
		expect(events).toEqual(['open:Sheet1']);
	});

	it('lists nothing under a locked project', () => {
		const { root, name } = mount(demoProject({ locked: true }));
		const items = [...root.querySelectorAll('[role="treeitem"]')];
		expect(items.map(name)).toEqual(['VBAProject (Book1.xlsm)']);
		expect(items[0]?.hasAttribute('aria-expanded')).toBe(false);
		expect(root.querySelector('.locked')?.textContent).toBe('Project is unviewable');
	});
	it('selects on a click, and opens or toggles on a double click or the arrow', () => {
		const { root, events } = mount();
		const row = (id: string) => root.querySelector(`[data-row="${id}"]`) as HTMLElement;
		row('group-standard').click();
		expect(row('group-standard').getAttribute('aria-expanded')).toBe('true');
		row('module-Sheet1').click();
		expect(events).toEqual(['select:Sheet1']);
		row('group-standard').dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
		expect(row('group-standard').getAttribute('aria-expanded')).toBe('false');
		(row('group-class').querySelector('.twisty') as HTMLElement).click();
		expect(row('group-class').getAttribute('aria-expanded')).toBe('false');
	});

	it('walks modules whose ids need escaping', () => {
		const project = demoProject();
		const modules = project.modules.map((module) =>
			module.id === 'Counter' ? { ...module, id: 'a"b\\c' } : module,
		);
		const { root, events, focused, name } = mount({ ...project, modules });
		(root.querySelector('[tabindex="0"]') as HTMLElement).focus();
		const tree = root.querySelector('[role="tree"]')!;
		key(tree, 'ArrowDown');
		key(tree, 'ArrowDown');
		expect(name(focused())).toBe('Counter');
		expect(events.at(-1)).toBe('select:a"b\\c');
	});

	it('draws a window of a large project and keeps the Tab stop drawn', () => {
		const project = demoProject();
		const modules = Array.from({ length: 2000 }, (_, index) => ({
			id: `M${index}`,
			name: `Module${index}`,
			kind: 'standard' as const,
			source: '',
		}));
		const { tree, root, focused, name } = mount({ ...project, modules });
		tree.selected = 'M1500';
		const drawn = root.querySelectorAll('[role="treeitem"]');
		expect(drawn.length).toBeLessThan(200);
		const stop = root.querySelector('[tabindex="0"]') as HTMLElement;
		expect(name(stop)).toBe('Module1500');
		expect(stop.getAttribute('aria-posinset')).toBe('1501');
		expect(stop.getAttribute('aria-setsize')).toBe('2000');
		stop.focus();
		key(root.querySelector('[role="tree"]')!, 'End');
		expect(name(focused())).toBe('Module1999');
	});
});
