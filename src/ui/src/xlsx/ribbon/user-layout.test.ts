import { describe, expect, it } from 'vitest';
import type { RibbonTab } from 'ooxml-core/xlsx/ui';
import { EMPTY_RIBBON_LAYOUT, type RibbonLayout } from '../../ribbon/customize/layout';
import { arrangeUserRibbon } from './user-layout';

const tabs: readonly RibbonTab[] = [
	{
		id: 'home',
		label: 'Home',
		groups: [
			{
				id: 'font',
				label: 'Font',
				controls: [
					{ kind: 'stack', controls: [{ kind: 'toggle', command: 'bold' }] },
					{ kind: 'separator' },
					{ kind: 'toggle', command: 'italic' },
				],
			},
		],
	},
	{ id: 'view', label: 'View', groups: [] },
	{
		id: 'chart',
		label: 'Chart',
		contextual: () => false,
		groups: [{ id: 'type', label: 'Type', controls: [{ kind: 'button', command: 'type' }] }],
	},
];
const arrange = (part: Partial<RibbonLayout>, hostHidden: string[] = []) =>
	arrangeUserRibbon(tabs, { ...EMPTY_RIBBON_LAYOUT, ...part }, new Set(hostHidden));

describe('the Excel ribbon under a Customize Ribbon layout', () => {
	it('is the product ribbon itself without a layout', () => {
		expect(arrange({}).tabs).toBe(tabs);
	});

	it('orders commands inside the rows a group has', () => {
		const [home] = arrange({ commands: { 'home:font': ['italic', 'bold'] } }).tabs;
		expect(home!.groups[0]!.controls).toEqual([
			{ kind: 'stack', controls: [{ kind: 'toggle', command: 'italic' }] },
			{ kind: 'separator' },
			{ kind: 'toggle', command: 'bold' },
		]);
	});

	it('moves groups and fills a group of the user with plain commands it knows', () => {
		const { tabs: next } = arrange({
			tabs: ['custom-tab-1'],
			names: { 'custom-tab-1': 'Mine' },
			groups: { 'custom-tab-1': ['home:font', 'custom-group-1', 'chart:type'] },
			commands: { 'custom-group-1': ['bold', 'type', 'unknown'] },
		});
		expect(next[0]).toMatchObject({ id: 'custom-tab-1', caption: 'Mine' });
		expect(next[0]!.groups.map(({ id }) => id)).toEqual(['font', 'custom-group-1']);
		expect(next[0]!.groups[1]!.controls).toEqual([
			{ kind: 'toggle', command: 'bold', size: 'large' },
		]);
		expect(next.find(({ id }) => id === 'chart')!.groups).toHaveLength(1);
	});

	it('leaves the groups of a tab the host removed on that tab', () => {
		const { tabs: next } = arrange({ groups: { view: ['home:font'] } }, ['home']);
		expect(next.find(({ id }) => id === 'view')!.groups).toEqual([]);
	});

	it('names a tab and a group the layout has no name for', () => {
		const nameless = {
			...EMPTY_RIBBON_LAYOUT,
			tabs: ['custom-tab-1'],
			groups: { 'custom-tab-1': ['custom-group-1'] },
		};
		const [tab] = arrangeUserRibbon(tabs, nameless, new Set(), 'fr').tabs;
		expect(tab!.caption).toBe('Nouvel onglet');
		expect(tab!.groups[0]!.caption).toBe('Nouveau groupe');
	});

	it('keeps one of the tabs the host left', () => {
		expect(arrange({ hiddenTabs: ['home', 'view'] }).hiddenTabs).toEqual(new Set(['view']));
		expect(arrange({ hiddenTabs: ['home', 'view'] }, ['home']).hiddenTabs).toEqual(new Set());
	});
});
