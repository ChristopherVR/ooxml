// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import { createRibbon } from './ribbon';
import {
	applyRibbonOrder,
	commandUnits,
	EMPTY_RIBBON_LAYOUT,
	groupsOf,
	moveKey,
	normalizeRibbonLayout,
	readRibbonLayout,
	RIBBON_LAYOUT_KEY,
	writeRibbonLayout,
} from './ribbon-layout';
import { panelOf } from './ribbon-tab-api';
import { applyRibbonVisibility } from './ribbon-visibility';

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
			hidden: [],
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
			hidden: ['bold'],
			groups: { home: ['home:Font', 'home:Clipboard'] },
			commands: {},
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
		).toEqual({ hidden: ['bold'], groups: { home: [] }, commands: {} });
		localStorage.setItem(RIBBON_LAYOUT_KEY, '{oops');
		expect(readRibbonLayout()).toEqual(EMPTY_RIBBON_LAYOUT);
	});

	it('moves a key one place and stops at either end', () => {
		expect(moveKey(['a', 'b', 'c'], 'b', -1)).toEqual(['b', 'a', 'c']);
		expect(moveKey(['a', 'b', 'c'], 'c', 1)).toEqual(['a', 'b', 'c']);
		expect(moveKey(['a', 'b'], 'z', 1)).toEqual(['a', 'b']);
	});
});
