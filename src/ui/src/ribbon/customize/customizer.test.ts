// @vitest-environment jsdom
import { afterEach, beforeAll, describe, expect, it } from 'vitest';
import {
	defineRibbonCustomizer,
	type OfficeUiRibbonCustomizer,
	type RibbonLayoutChangeEvent,
} from './customizer';
import { customizeText } from './customize-strings';
import { EMPTY_RIBBON_LAYOUT, type RibbonLayout } from './layout';
import { exportRibbonLayout } from './layout-file';

beforeAll(() => defineRibbonCustomizer());
afterEach(() => document.body.replaceChildren());

const catalog = ['home', 'view'].map((key) => ({
	key,
	label: key.toUpperCase(),
	groups: [
		{
			key: `${key}:Main`,
			label: `${key} main`,
			commands: [{ id: `${key}-run`, label: `Run ${key}`, addable: true }],
		},
	],
}));

async function mount(props: Partial<OfficeUiRibbonCustomizer> = {}) {
	const element = document.createElement('office-ui-ribbon-customizer') as OfficeUiRibbonCustomizer;
	Object.assign(element, { catalog, ...props });
	const seen: { layout: RibbonLayout; reset: boolean }[] = [];
	element.addEventListener('office-ribbon-layout', (event) =>
		seen.push((event as RibbonLayoutChangeEvent).detail),
	);
	document.body.append(element);
	await element.updateComplete;
	const root = element.shadowRoot!;
	const press = async (label: string) => {
		[...root.querySelectorAll<HTMLButtonElement>('button')]
			.find(
				(button) => (button.getAttribute('aria-label') ?? button.textContent!.trim()) === label,
			)!
			.click();
		await element.updateComplete;
	};
	return { element, root, seen, press };
}

describe('office-ui-ribbon-customizer', () => {
	it('moves a tab and keeps the focus on its buttons', async () => {
		const { root, seen, press } = await mount();
		await press('Move HOME down');
		expect(seen.at(-1)).toMatchObject({ layout: { tabs: ['view', 'home'] }, reset: false });
		expect(root.activeElement?.getAttribute('aria-label')).toBe('Move HOME up');
	});

	it('lists the tabs, and opens a tab and a group to show what they hold', async () => {
		const { root, press } = await mount();
		expect(root.querySelectorAll('section')).toHaveLength(2);
		expect(root.querySelector('[data-group]')).toBeNull();
		await press('HOME');
		expect(root.querySelectorAll('[data-group]')).toHaveLength(1);
		expect(root.textContent).not.toContain('Run home');
		await press('home main');
		expect(root.textContent).toContain('Run home');
		const tab = root.querySelector('[data-tab="home"] [aria-expanded]')!;
		expect(tab.getAttribute('aria-expanded')).toBe('true');
		await press('HOME');
		expect(root.querySelector('[data-group]')).toBeNull();
	});

	it('opens the tab a group moves to, and keeps the focus on its tab list', async () => {
		const { element, root, seen, press } = await mount();
		await press('HOME');
		const select = root.querySelector<HTMLSelectElement>('[data-group="home:Main"] select')!;
		select.value = 'view';
		select.dispatchEvent(new Event('change'));
		await element.updateComplete;
		expect(seen.at(-1)!.layout.groups['view']).toEqual(['view:Main', 'home:Main']);
		expect(root.querySelector('[data-tab="view"] [data-group="home:Main"]')).not.toBeNull();
		expect(root.activeElement?.getAttribute('aria-label')).toBe('Tab of home main');
	});

	it('shows a new group open, ready for its commands', async () => {
		const { root, press } = await mount();
		await press('New Group in HOME');
		expect(root.activeElement).toBe(root.querySelector('input[type="text"]'));
		expect(root.querySelector('[data-focus^="add:"]')).not.toBeNull();
	});

	it('names a new tab at once, and Escape keeps the name it had', async () => {
		const { element, root, seen, press } = await mount();
		await press('New Tab');
		const field = () => root.querySelector<HTMLInputElement>('input[type="text"]');
		expect(root.activeElement).toBe(field());
		field()!.value = 'Mine';
		field()!.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
		await element.updateComplete;
		expect(Object.values(seen.at(-1)!.layout.names)).toEqual(['Mine']);
		const edits = seen.length;
		await press('Rename Mine');
		field()!.value = 'Other';
		field()!.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
		await element.updateComplete;
		expect(field()).toBeNull();
		expect(seen).toHaveLength(edits);
	});

	it('imports a layout file, and says why another file changes nothing', async () => {
		const { element, root, seen } = await mount({ product: 'excel' });
		const choose = async (text: string) => {
			const input = root.querySelector<HTMLInputElement>('input[type="file"]')!;
			const file = new File([text], 'ribbon.json');
			// jsdom has no Blob.text.
			Object.defineProperty(file, 'text', { value: () => Promise.resolve(text) });
			Object.defineProperty(input, 'files', { configurable: true, value: [file] });
			input.dispatchEvent(new Event('change'));
			await new Promise((resolve) => setTimeout(resolve, 0));
			await element.updateComplete;
			return root.querySelector('[role="status"]')!.textContent;
		};
		const layout = { ...EMPTY_RIBBON_LAYOUT, tabs: ['view', 'home'] };
		expect(await choose(exportRibbonLayout('word', layout))).toContain('another app');
		expect(await choose('<html>')).toContain('not a ribbon layout');
		expect(seen).toEqual([]);
		expect(await choose(exportRibbonLayout('excel', layout))).toContain('imported');
		expect(seen.at(-1)!.layout).toEqual(layout);
	});

	it('lists tabs alone with tabs-only, and marks Reset', async () => {
		const { root, seen, press } = await mount({ tabsOnly: true });
		expect(root.querySelector('[data-group], [aria-expanded]')).toBeNull();
		expect(root.textContent).not.toContain('New Tab');
		await press('Reset all customizations');
		expect(seen.at(-1)).toEqual({ layout: EMPTY_RIBBON_LAYOUT, reset: true });
	});

	it.each(['fr', 'de', 'es', 'zh-CN', 'ja', 'ko'])('speaks %s', (locale) => {
		expect(customizeText(locale)('Reset all customizations')).not.toBe('Reset all customizations');
		expect(customizeText(locale)('Move {name} up', 'X')).toContain('X');
	});
});
