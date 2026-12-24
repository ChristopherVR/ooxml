// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import { syncRibbonAddIns } from '../ribbon/add-in-tabs';
import { createRibbon, setRibbonLocale } from './ribbon';
import { tabKeyTips } from './ribbon-behavior';
import { collectKeyTips } from './ribbon-keytips';
import { panelOf } from './ribbon-tab-api';
import { applyRibbonOrder, EMPTY_RIBBON_LAYOUT } from './ribbon-layout';
import { ribbonFile, ribbonTab, ribbonTabs } from './test-support';

const mount = () => {
	const ribbon = createRibbon();
	document.body.append(ribbon);
	return ribbon;
};

afterEach(() => (document.body.innerHTML = ''));

describe('ribbon collapse', () => {
	it('uses the shared ribbon collapse, named in the display language', async () => {
		const ribbon = mount();
		await ribbonTab(ribbon, 'home');
		expect(ribbon.hasAttribute('collapsible')).toBe(true);
		const button = ribbon.shadowRoot!.querySelector<HTMLButtonElement>('.collapse')!;
		expect(button.getAttribute('aria-label')).toBe('Collapse the ribbon');
		button.click();
		expect(ribbon.hasAttribute('collapsed')).toBe(true);
		setRibbonLocale(ribbon, 'fr');
		await ribbonTab(ribbon, 'home');
		expect(button.getAttribute('aria-label')).toBe('Réduire le ruban');
	});
});

/** The badges the key tips put on the tab row, which lives in the shared ribbon's shadow root. */
const badges = async (ribbon: HTMLElement) =>
	[...(await ribbonTabs(ribbon))]
		.flatMap((tab) => [...tab.querySelectorAll('.dve-keytip')])
		.map((badge) => badge.textContent);

describe('tab KeyTips', () => {
	it('shows a badge per tab and opens the tab for its letter', async () => {
		const ribbon = mount();
		await ribbonTab(ribbon, 'home');
		ribbon.dispatchEvent(new CustomEvent('dve-keytips'));
		expect(await badges(ribbon)).toEqual(['H', 'N', 'D', 'G', 'P', 'S', 'M', 'R', 'W', 'Y']);
		expect((await ribbonFile(ribbon)).querySelector('.dve-keytip')?.textContent).toBe('F');
		ribbon.dispatchEvent(new KeyboardEvent('keydown', { key: 'n' }));
		expect((await ribbonTab(ribbon, 'insert')).getAttribute('aria-selected')).toBe('true');
		expect(await badges(ribbon)).toEqual([]);
	});

	it('gives the tabs the user made a letter of their name that no other tab uses', async () => {
		const ribbon = mount();
		applyRibbonOrder(ribbon, {
			...EMPTY_RIBBON_LAYOUT,
			tabs: ['custom-tab-1', 'home', 'custom-tab-2'],
			names: { 'custom-tab-1': 'Letters', 'custom-tab-2': 'Équipe' },
			groups: { 'custom-tab-1': ['custom-group-1'] },
			commands: { 'custom-group-1': ['bold'] },
		});
		await ribbonTab(ribbon, 'custom-tab-2');
		const panel = panelOf(ribbon, 'custom-tab-1')!;
		// jsdom has no layout: give the button a box so it counts as visible.
		for (const node of panel.querySelectorAll('button'))
			node.getClientRects = () => [{}] as unknown as DOMRectList;
		// The command keeps the KeyTip it has on Home.
		expect(collectKeyTips(panel).map(({ key }) => key)).toEqual(['1']);
		ribbon.dispatchEvent(new CustomEvent('dve-keytips'));
		const shown = await badges(ribbon);
		// L belongs to Table Layout, which is hidden outside a table.
		expect(shown.slice(0, 2)).toEqual(['E', 'H']);
		expect(shown).toContain('Q');
		expect(new Set(shown).size).toBe(shown.length);
		ribbon.dispatchEvent(new KeyboardEvent('keydown', { key: 'e' }));
		expect((await ribbonTab(ribbon, 'custom-tab-1')).getAttribute('aria-selected')).toBe('true');
	});

	it('finds a letter for a name without one, and none once every letter and digit is taken', () => {
		const tips = tabKeyTips([
			{ key: 'custom-tab-1', label: '新しいタブ' },
			{ key: 'custom-tab-2', label: 'Home' },
			{ key: 'custom-tab-3', label: 'Home' },
			{ key: 'home', label: 'Home' },
			{ key: 'constructor', label: 'Reports' },
			{ key: 'reports', label: 'Reports' },
		]);
		expect([...tips]).toEqual([
			['custom-tab-1', 'A'],
			['custom-tab-2', 'O'],
			['custom-tab-3', 'E'],
			['home', 'H'],
			['constructor', 'B'],
			['reports', 'C'],
		]);
		const many = tabKeyTips(
			Array.from({ length: 60 }, (_, index) => ({ key: `custom-tab-${index}`, label: 'New Tab' })),
		);
		expect(many.size).toBe(21);
		expect(new Set(many.values()).size).toBe(21);
	});

	it('gives host tabs the letter they ask for when it is free, and never Draw’s', () => {
		const tips = tabKeyTips([
			{ key: 'shape-format', label: 'Shape Format', contextual: true },
			{ key: 'data', label: 'Data' },
			{ key: 'pdf', label: 'PDF', keytip: 'b' },
			{ key: 'archive', label: 'Archive', keytip: 'H' },
			{ key: 'draw', label: 'Draw' },
		]);
		expect(Object.fromEntries(tips)).toEqual({
			data: 'A',
			pdf: 'B',
			archive: 'C',
			draw: 'D',
			'shape-format': 'E',
		});
	});

	it('opens a host tab by its letter and shows tips over its commands', async () => {
		const ribbon = mount();
		const run = vi.fn();
		syncRibbonAddIns(ribbon, [
			{
				id: 'pdf',
				label: 'PDF',
				groups: [{ label: 'Create', commands: [{ id: 'create', label: 'Create PDF', run }] }],
			},
		]);
		await ribbonTab(ribbon, 'pdf');
		const button = panelOf(ribbon, 'pdf')!.querySelector<HTMLElement>('office-ui-button')!;
		await (button as HTMLElement & { updateComplete: Promise<unknown> }).updateComplete;
		button.getClientRects = () => [{}] as unknown as DOMRectList;
		ribbon.dispatchEvent(new CustomEvent('dve-keytips'));
		const tip = (await ribbonTab(ribbon, 'pdf')).querySelector('.dve-keytip')!.textContent!;
		ribbon.dispatchEvent(new KeyboardEvent('keydown', { key: tip }));
		expect((await ribbonTab(ribbon, 'pdf')).getAttribute('aria-selected')).toBe('true');
		expect(ribbon.querySelector('.dve-keytip-command')?.textContent).toBe('CR');
		for (const key of ['c', 'r']) ribbon.dispatchEvent(new KeyboardEvent('keydown', { key }));
		expect(run).toHaveBeenCalledOnce();
	});

	it('waits for the commands of a tab that builds them when first selected', async () => {
		const ribbon = mount();
		await ribbonTab(ribbon, 'draw');
		const panel = panelOf(ribbon, 'draw')!;
		panel.replaceChildren();
		const fill = () => {
			const button = document.createElement('button');
			button.setAttribute('aria-label', 'Eraser');
			button.getClientRects = () => [{}] as unknown as DOMRectList;
			panel.replaceChildren(button);
		};
		const open = () => {
			ribbon.dispatchEvent(new CustomEvent('dve-keytips'));
			ribbon.dispatchEvent(new KeyboardEvent('keydown', { key: 'd' }));
		};
		open();
		fill();
		await vi.waitFor(() => expect(ribbon.querySelector('.dve-keytip-command')).not.toBeNull());
		ribbon.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape' }));
		panel.replaceChildren();
		open();
		// The user went on typing before the commands came.
		ribbon.dispatchEvent(new KeyboardEvent('keydown', { key: 'x' }));
		fill();
		await Promise.resolve();
		expect(ribbon.querySelector('.dve-keytip-command')).toBeNull();
	});

	it('hides the badges on an unmatched key or Escape without changing tabs', async () => {
		const ribbon = mount();
		await ribbonTab(ribbon, 'home');
		ribbon.dispatchEvent(new CustomEvent('dve-keytips'));
		ribbon.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape' }));
		expect(await badges(ribbon)).toEqual([]);
		expect((await ribbonTab(ribbon, 'home')).getAttribute('aria-selected')).toBe('true');
	});
});
