// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import { defineRibbon } from '../../controls-chrome';
import { hideUserTabs } from './tab-panels';

afterEach(() => document.body.replaceChildren());

type Ribbon = HTMLElement & { setTabHidden(tab: string, reason: string, hidden: boolean): void };

function ribbonOf(...tabs: string[]): Ribbon {
	defineRibbon();
	const ribbon = document.createElement('office-ui-ribbon') as Ribbon;
	for (const tab of tabs) {
		const panel = document.createElement('div');
		panel.dataset.ribbonTab = tab;
		ribbon.append(panel);
	}
	document.body.append(ribbon);
	return ribbon;
}

const shown = (ribbon: HTMLElement) =>
	[...ribbon.children]
		.filter((panel) => !panel.hasAttribute('data-tab-hidden'))
		.map((panel) => (panel as HTMLElement).dataset.ribbonTab);

describe('hideUserTabs', () => {
	it('keeps the first tab when the user hid them all', () => {
		const ribbon = ribbonOf('home', 'insert', 'view');
		hideUserTabs(ribbon, ['home', 'insert', 'view']);
		expect(shown(ribbon)).toEqual(['home']);
	});

	it('follows the other reasons, and hides the tab again when they end', () => {
		const ribbon = ribbonOf('home', 'insert', 'view');
		const hidden = ['insert', 'view'];
		hideUserTabs(ribbon, hidden);
		expect(shown(ribbon)).toEqual(['home']);
		ribbon.setTabHidden('home', 'custom', true);
		ribbon.setTabHidden('insert', 'host', true);
		hideUserTabs(ribbon, hidden);
		expect(shown(ribbon)).toEqual(['view']);
		ribbon.setTabHidden('home', 'custom', false);
		hideUserTabs(ribbon, hidden);
		expect(shown(ribbon)).toEqual(['home']);
	});

	it('does not count a tab of the selection, and shows none the host took away', () => {
		const ribbon = ribbonOf('home', 'table');
		(ribbon.lastElementChild as HTMLElement).dataset.contextual = '';
		hideUserTabs(ribbon, ['home']);
		expect(shown(ribbon)).toEqual(['home', 'table']);
		ribbon.setTabHidden('home', 'host', true);
		hideUserTabs(ribbon, ['home']);
		expect(shown(ribbon)).toEqual(['table']);
	});
});
