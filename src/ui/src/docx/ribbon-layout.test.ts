// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import { createRibbon } from './ribbon';
import {
	applyRibbonOrder,
	commandUnits,
	EMPTY_RIBBON_LAYOUT,
	groupsOf,
	groupKey,
	ribbonCatalog,
	normalizeRibbonLayout,
	readRibbonLayout,
	RIBBON_LAYOUT_KEY,
	writeRibbonLayout,
} from './ribbon-layout';
import { moveKey } from '../ribbon/customize/edit';
import type { RibbonLayout } from '../ribbon/customize/layout';
import { setRibbonLocale } from './ribbon';
import { panelOf } from './ribbon-tab-api';
import { applyHostRibbonTabs } from '../embedding/host-ribbon-tabs';
import { applyRibbonVisibility, ribbonControlId } from './ribbon-visibility';

afterEach(() => {
	document.body.replaceChildren();
	localStorage.removeItem(RIBBON_LAYOUT_KEY);
});

const home = (ribbon: HTMLElement) => panelOf(ribbon, 'home')!;
const groupNames = (ribbon: HTMLElement) => groupsOf(home(ribbon)).map((g) => g.dataset.label);
const fontIds = (ribbon: HTMLElement) =>
	commandUnits(groupsOf(home(ribbon)).find((g) => g.dataset.label === 'Font')!).map(({ id }) => id);

describe('Customize Ribbon layout', () => {
	it('reorders groups and commands and puts the default order back', () => {
		const ribbon = createRibbon();
		document.body.append(ribbon);
		const groups = groupNames(ribbon);
		const commands = fontIds(ribbon);
		expect(groups.slice(0, 2)).toEqual(['Clipboard', 'Font']);
		expect(commands).toContain('bold');
		const [first, second] = commands;
		applyRibbonOrder(ribbon, {
			...EMPTY_RIBBON_LAYOUT,
			groups: { home: ['home:Font', 'home:Clipboard'] },
			commands: { 'home:Font': moveKey(commands, second!, -1) },
		});
		expect(groupNames(ribbon).slice(0, 2)).toEqual(['Font', 'Clipboard']);
		expect(groupNames(ribbon).slice(2)).toEqual(groups.slice(2));
		expect(fontIds(ribbon).slice(0, 2)).toEqual([second, first]);
		applyRibbonOrder(ribbon, EMPTY_RIBBON_LAYOUT);
		expect(groupNames(ribbon)).toEqual(groups);
		expect(fontIds(ribbon)).toEqual(commands);
	});

	it('keeps a group added later beside its default neighbour', () => {
		const ribbon = createRibbon();
		document.body.append(ribbon);
		applyRibbonOrder(ribbon, EMPTY_RIBBON_LAYOUT);
		const panel = home(ribbon);
		const late = document.createElement('div');
		late.className = 'ribbon-group';
		late.dataset.label = 'Late';
		panel.insertBefore(late, groupsOf(panel)[1]!);
		applyRibbonOrder(ribbon, {
			...EMPTY_RIBBON_LAYOUT,
			groups: { home: ['home:Font', 'home:Clipboard'] },
		});
		applyRibbonOrder(ribbon, EMPTY_RIBBON_LAYOUT);
		expect(groupNames(ribbon).slice(0, 3)).toEqual(['Clipboard', 'Late', 'Font']);
	});

	it('hides the commands the saved layout hides and arranges the ribbon when visibility applies', () => {
		const ribbon = createRibbon();
		document.body.append(ribbon);
		writeRibbonLayout({
			...EMPTY_RIBBON_LAYOUT,
			hidden: ['bold'],
			groups: { home: ['home:Font', 'home:Clipboard'] },
		});
		applyRibbonVisibility(ribbon, true, []);
		expect(ribbon.querySelector('[aria-label="Bold"]')!.hasAttribute('data-dve-hidden')).toBe(true);
		expect(groupNames(ribbon)[0]).toBe('Font');
		expect(JSON.parse(localStorage.getItem(RIBBON_LAYOUT_KEY)!).hidden).toEqual(['bold']);
	});

	it('drops malformed stored layouts', () => {
		expect(normalizeRibbonLayout('x')).toEqual(EMPTY_RIBBON_LAYOUT);
		expect(
			normalizeRibbonLayout({ hidden: ['bold', 3, 'bold'], groups: { home: 'x' }, commands: [] }),
		).toEqual({ ...EMPTY_RIBBON_LAYOUT, hidden: ['bold'], groups: { home: [] } });
		localStorage.setItem(RIBBON_LAYOUT_KEY, '{oops');
		expect(readRibbonLayout()).toEqual(EMPTY_RIBBON_LAYOUT);
	});

	const custom: RibbonLayout = {
		...EMPTY_RIBBON_LAYOUT,
		tabs: ['custom-tab-1', 'home'],
		names: { 'custom-tab-1': 'Mine', 'custom-group-1': 'Tools', 'home:Font': 'Letters' },
		groups: { 'custom-tab-1': ['custom-group-1', 'home:Font'] },
		commands: { 'custom-group-1': ['bold', 'no-such-command'] },
	};
	const ribbonWith = (layout: RibbonLayout) => {
		const ribbon = createRibbon();
		document.body.append(ribbon);
		applyRibbonOrder(ribbon, layout);
		return ribbon;
	};

	it('puts a group of another tab and a group of its own on a tab the user made', () => {
		const ribbon = ribbonWith(custom);
		const tab = panelOf(ribbon, 'custom-tab-1')!;
		expect(tab.dataset.label).toBe('Mine');
		expect(groupsOf(tab).map(groupKey)).toEqual(['custom-group-1', 'home:Font']);
		expect(groupNames(ribbon)).not.toContain('Font');
		expect(groupsOf(tab)[1]!.dataset.caption).toBe('Letters');
		applyRibbonOrder(ribbon, EMPTY_RIBBON_LAYOUT);
		expect(panelOf(ribbon, 'custom-tab-1')).toBeFalsy();
		expect(ribbon.querySelector('[data-custom-group]')).toBeNull();
		expect(groupNames(ribbon).slice(0, 2)).toEqual(['Clipboard', 'Font']);
		expect(groupsOf(home(ribbon))[1]!.dataset.caption).not.toBe('Letters');
	});

	it('presses the one real button from the button of a custom group and mirrors its state', async () => {
		const ribbon = ribbonWith(custom);
		const bold = ribbon.querySelector<HTMLButtonElement>('[aria-label="Bold"]')!;
		const copies = ribbon.querySelectorAll<HTMLButtonElement>('.ribbon-custom-command');
		expect(copies).toHaveLength(1);
		expect(copies[0]!.textContent).toBe('Bold');
		let pressed = 0;
		bold.addEventListener('click', () => pressed++);
		copies[0]!.click();
		expect(pressed).toBe(1);
		bold.setAttribute('aria-pressed', 'true');
		await Promise.resolve();
		expect(copies[0]!.getAttribute('aria-pressed')).toBe('true');
		// The same layout again leaves the button, and the focus on it, alone.
		applyRibbonOrder(ribbon, custom);
		expect(ribbon.querySelector('.ribbon-custom-command')).toBe(copies[0]);
	});

	it("keeps the user's names when the language changes and lists Word's own", () => {
		writeRibbonLayout({ ...EMPTY_RIBBON_LAYOUT, names: { home: 'Start' } });
		const ribbon = createRibbon();
		document.body.append(ribbon);
		applyRibbonVisibility(ribbon, true, []);
		setRibbonLocale(ribbon, 'de');
		expect(home(ribbon).dataset.label).toBe('Start');
		const tab = ribbonCatalog(ribbon, new Set()).find(({ key }) => key === 'home')!;
		expect(tab.label).not.toBe('Start');
	});

	it('names a tab the user did not name in the new language', () => {
		writeRibbonLayout({ ...EMPTY_RIBBON_LAYOUT, tabs: ['custom-tab-1', 'custom-tab-2'] });
		const ribbon = createRibbon();
		document.body.append(ribbon);
		applyRibbonVisibility(ribbon, true, []);
		writeRibbonLayout({
			...EMPTY_RIBBON_LAYOUT,
			tabs: ['custom-tab-1', 'custom-tab-2'],
			names: { 'custom-tab-2': 'Mine' },
		});
		setRibbonLocale(ribbon, 'de');
		expect(panelOf(ribbon, 'custom-tab-1')!.dataset.label).toBe('Neue Registerkarte');
		expect(panelOf(ribbon, 'custom-tab-2')!.dataset.label).toBe('Mine');
	});

	it('names a tab and a group the layout has no name for', () => {
		const ribbon = createRibbon();
		document.body.append(ribbon);
		applyRibbonOrder(ribbon, {
			...EMPTY_RIBBON_LAYOUT,
			tabs: ['custom-tab-1'],
			groups: { 'custom-tab-1': ['custom-group-1'] },
			commands: { 'custom-group-1': ['bold'] },
		});
		const panel = panelOf(ribbon, 'custom-tab-1')!;
		expect(panel.dataset.label).toBe('New Tab');
		expect(groupsOf(panel)[0]!.dataset.label).toBe('New Group');
		expect(panelOf(ribbon, 'custom-tab-"]')).toBeNull();
	});

	it('lists Draw, by name alone, before its groups are loaded', () => {
		const ribbon = createRibbon();
		const catalog = ribbonCatalog(ribbon, new Set());
		expect(catalog.find(({ key }) => key === 'draw')).toMatchObject({ label: 'Draw', groups: [] });
		expect(catalog.map(({ key }) => key)).not.toContain('table-design');
	});

	it('keeps one of the tabs the host left', () => {
		const ribbon = createRibbon();
		document.body.append(ribbon);
		const keys = ribbonCatalog(ribbon, new Set()).map(({ key }) => key);
		applyHostRibbonTabs(ribbon, new Set(['home']));
		applyRibbonOrder(ribbon, {
			...EMPTY_RIBBON_LAYOUT,
			hiddenTabs: keys.filter((key) => key !== 'home'),
		});
		const shown = keys.filter((key) => !('tabHidden' in panelOf(ribbon, key)!.dataset));
		expect(shown).toHaveLength(1);
		expect(shown).not.toContain('home');
	});

	it('shows a tab the user hid while the host hides every command of the only other one', () => {
		const ribbon = createRibbon();
		document.body.append(ribbon);
		const keys = ribbonCatalog(ribbon, new Set())
			.filter(({ contextual }) => !contextual)
			.map(({ key }) => key);
		const last = 'view';
		const ids = [
			...panelOf(ribbon, last)!.querySelectorAll<HTMLElement>(
				'button[aria-label]:not(.ribbon-overflow-button), select[aria-label], input[aria-label]',
			),
		].flatMap((control) => {
			const id = ribbonControlId(control);
			// A host can only hide what has an id.
			if (!id) control.remove();
			return id ? [id] : [];
		});
		expect(ids).not.toEqual([]);
		writeRibbonLayout({
			...EMPTY_RIBBON_LAYOUT,
			hiddenTabs: keys.filter((key) => key !== last),
		});
		const shown = () => keys.filter((key) => !('tabHidden' in panelOf(ribbon, key)!.dataset));
		applyRibbonVisibility(ribbon, true, []);
		expect(shown()).toEqual([last]);
		applyRibbonVisibility(ribbon, true, ids);
		expect(shown()).toEqual([keys[0]]);
		applyRibbonVisibility(ribbon, true, []);
		expect(shown()).toEqual([last]);
	});
});
