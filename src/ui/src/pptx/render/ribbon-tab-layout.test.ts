import { describe, expect, it } from 'vitest';

import { EMPTY_RIBBON_LAYOUT } from '../../ribbon/customize/layout';
import { mergeViewerOptions } from './options/viewer-options';
import { buildRibbonCustomizerState, ribbonOptionsOf, userHiddenTabs } from './ribbon-tab-layout';
import { TOOLBAR_TABS } from './toolbar-actions';
import { buildRibbonTabRow } from './ribbon-tab-row';

const translate = (key: string) => key;
const layout = {
	...EMPTY_RIBBON_LAYOUT,
	tabs: ['view', 'home', 'custom-tab-1'],
	names: { home: 'Start', file: 'Mine' },
	hiddenTabs: ['draw', 'file'],
};
const row = (tabLayout: string) =>
	buildRibbonTabRow({ translate, active: 'home', tabLayout }).items;

describe('the PowerPoint tab layout', () => {
	it('keeps the order, names and hidden tabs it knows, and never touches File', () => {
		const options = ribbonOptionsOf(layout);
		expect(options.hiddenTabIds).toEqual(['draw']);
		expect(JSON.parse(options.tabLayout)).toEqual({
			tabs: ['view', 'home'],
			names: { home: 'Start' },
		});
		const items = row(options.tabLayout);
		expect(items.slice(0, 2).map(({ id }) => id)).toEqual(['file', 'view']);
		expect(items.find(({ id }) => id === 'home')!.label).toBe('Start');
		expect(buildRibbonCustomizerState(options, translate).layout).toMatchObject({
			hiddenTabs: ['draw'],
			names: { home: 'Start' },
		});
	});

	it.each(['', '{', '[]', '{"tabs":"x","names":{"home":7}}'])(
		'draws the default row for the stored layout %j',
		(stored) => {
			expect(row(stored)).toEqual(buildRibbonTabRow({ translate, active: 'home' }).items);
		},
	);

	it('stores nothing after a reset and drops a stored layout of the wrong type', () => {
		expect(ribbonOptionsOf(EMPTY_RIBBON_LAYOUT)).toEqual({ hiddenTabIds: [], tabLayout: '' });
		const stored = { ribbon: { tabLayout: 4 as unknown as string } };
		expect(mergeViewerOptions(stored).ribbon.tabLayout).toBe('');
	});

	it('keeps one of the tabs the host left, and lists only those', () => {
		const all = TOOLBAR_TABS.map(({ id }) => id).filter((id) => id !== 'file');
		const ribbon = {
			hiddenTabIds: all.filter((id) => id !== 'home'),
			tabLayout: JSON.stringify({ tabs: ['view', 'insert'] }),
		};
		expect(userHiddenTabs(ribbon)).toEqual(expect.arrayContaining(ribbon.hiddenTabIds));
		// The first in the user's order stays, as the pane shows it.
		expect(userHiddenTabs(ribbon, ['home'])).not.toContain('view');
		const row = buildRibbonTabRow({
			translate,
			active: 'home',
			hiddenActions: ['home'],
			...ribbon,
		});
		expect(row.items.map(({ id }) => id)).toEqual(['file', 'view']);
		const listed = buildRibbonCustomizerState(ribbon, translate, ['home', 'share']).catalog;
		expect(listed.map(({ key }) => key)).toEqual(all.filter((id) => id !== 'home'));
	});
});
