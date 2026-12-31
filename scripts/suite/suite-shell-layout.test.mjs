import assert from 'node:assert/strict';
import { test } from 'node:test';
import { shellLayout } from '../../viewers/office-suite/src/shell-layout.js';

const base = { width: 1366, height: 768, view: 'editor', documents: 1, teamsOpen: false };

test('desktop keeps every bar', () => {
	assert.deepEqual(shellLayout(base), {
		narrow: false,
		drawer: false,
		rail: true,
		railToggle: true,
		hideTabs: false,
		collapsible: false,
		collapsed: false,
	});
});

test('the sidebar is a rail beside a document, unless the profile keeps it open', () => {
	for (const view of ['home', 'chat', 'cloud', 'teams']) {
		const { rail, railToggle } = shellLayout({ ...base, view });
		assert.deepEqual([rail, railToggle], [false, false], view);
	}
	const open = shellLayout({ ...base, sidebarOpen: true });
	assert.deepEqual([open.rail, open.railToggle], [false, true]);
	// The full sidebar does not fit here: no choice to offer.
	const small = shellLayout({ ...base, width: 700, sidebarOpen: true });
	assert.deepEqual([small.rail, small.railToggle], [true, false]);
	for (const none of [{ width: 640 }, { standalone: true }]) {
		const { rail, railToggle } = shellLayout({ ...base, ...none });
		assert.deepEqual([rail, railToggle], [false, false]);
	}
});

test('a phone portrait editor folds the actions and hides a lone tab', () => {
	const layout = shellLayout({ ...base, width: 375, height: 812, libraryContext: false });
	assert.equal(layout.narrow, true);
	assert.equal(layout.hideTabs, true);
	assert.equal(layout.collapsed, false);
});

test('a lone phone editor keeps Home available for a collection or search', () => {
	assert.equal(shellLayout({ ...base, width: 375, libraryContext: true }).hideTabs, false);
});

test('two documents, Chat or Teams keep the tab strip', () => {
	assert.equal(shellLayout({ ...base, width: 375, documents: 2 }).hideTabs, false);
	assert.equal(shellLayout({ ...base, width: 375, teamsOpen: true }).hideTabs, false);
	assert.equal(shellLayout({ ...base, width: 375, chatOpen: true }).hideTabs, false);
});

test('the home view never hides tabs or collapses', () => {
	const layout = shellLayout({ ...base, width: 375, height: 375, view: 'home' });
	assert.equal(layout.hideTabs, false);
	assert.equal(layout.collapsible, false);
});

test('phone landscape collapses the chrome until it is expanded', () => {
	const landscape = { ...base, width: 812, height: 375 };
	assert.equal(shellLayout(landscape).collapsed, true);
	assert.equal(shellLayout({ ...landscape, expanded: true }).collapsed, false);
	assert.equal(shellLayout({ ...landscape, expanded: true }).collapsible, true);
});

test('the breakpoints are inclusive', () => {
	assert.equal(shellLayout({ ...base, width: 640 }).narrow, true);
	assert.equal(shellLayout({ ...base, width: 641 }).narrow, false);
	assert.equal(shellLayout({ ...base, height: 500 }).collapsible, true);
	assert.equal(shellLayout({ ...base, height: 501 }).collapsible, false);
});

test('the rail is a drawer on narrow screens except in a standalone product', () => {
	assert.equal(shellLayout({ ...base, width: 375 }).drawer, true);
	assert.equal(shellLayout({ ...base, width: 375, view: 'home' }).drawer, true);
	assert.equal(shellLayout({ ...base, width: 375, standalone: true }).drawer, false);
	assert.equal(shellLayout({ ...base, width: 768 }).drawer, false);
});
