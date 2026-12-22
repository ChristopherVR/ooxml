import { describe, expect, it } from 'vitest';
import { arrangeKeys, arrangeRibbonKeys, hiddenTabsOf, type RibbonCatalog } from './arrange';
import { RibbonLayoutEditor } from './edit';
import { EMPTY_RIBBON_LAYOUT, normalizeRibbonLayout, type RibbonLayout } from './layout';
import { RIBBON_LAYOUT_FILE_LIMIT, exportRibbonLayout, importRibbonLayout } from './layout-file';
import { viewRibbon } from './view';

const command = (id: string) => ({ id, label: id, addable: true });
const catalog: RibbonCatalog = [
	{
		key: 'home',
		label: 'Home',
		groups: [
			{ key: 'home:Font', label: 'Font', commands: [command('bold'), command('italic')] },
			{ key: 'home:Editing', label: 'Editing', commands: [command('find')] },
		],
	},
	{
		key: 'view',
		label: 'View',
		groups: [{ key: 'view:Zoom', label: 'Zoom', commands: [command('zoom')] }],
	},
	{
		key: 'table',
		label: 'Table',
		contextual: true,
		groups: [{ key: 'table:Rows', label: 'Rows', commands: [command('row')] }],
	},
];
const layout = (part: Partial<RibbonLayout>): RibbonLayout => ({ ...EMPTY_RIBBON_LAYOUT, ...part });
const groupsOf = (next: RibbonLayout, tab: string) =>
	viewRibbon(catalog, next)
		.find(({ key }) => key === tab)
		?.groups.map(({ key }) => key);

describe('arranging a ribbon', () => {
	it('keeps what a later release adds in its place and puts foreign keys after their neighbour', () => {
		expect(arrangeKeys(['a', 'new', 'b'], ['b', 'a'])).toEqual(['b', 'new', 'a']);
		expect(arrangeKeys(['a', 'b'], ['a', 'x', 'b'])).toEqual(['a', 'x', 'b']);
		expect(arrangeKeys(['a'], ['x', 'a'])).toEqual(['x', 'a']);
	});

	it('shows each group once when an imported layout names it on several tabs', () => {
		const native = catalog.map(({ key, groups, contextual }) => ({
			key,
			groups: groups.map((group) => group.key),
			...(contextual ? { contextual } : {}),
		}));
		const arranged = arrangeRibbonKeys(
			native,
			layout({
				groups: { view: ['home:Font'], home: ['view:Zoom', 'home:Font'], table: ['home:Editing'] },
			}),
		);
		expect(arranged).toEqual([
			{ key: 'home', groups: ['view:Zoom', 'home:Font', 'home:Editing'] },
			{ key: 'view', groups: [] },
			{ key: 'table', groups: ['table:Rows'] },
		]);
	});

	it('never hides the last tab', () => {
		expect(hiddenTabsOf(['a', 'b'], layout({ hiddenTabs: ['a', 'b'] }))).toEqual(new Set(['b']));
	});
});

describe('editing a layout', () => {
	const edit = (next: RibbonLayout = EMPTY_RIBBON_LAYOUT) => new RibbonLayoutEditor(catalog, next);

	it('moves a group to another tab and back', () => {
		const moved = edit().moveGroupTo('home', 'home:Font', 'view');
		expect(groupsOf(moved, 'view')).toEqual(['view:Zoom', 'home:Font']);
		expect(groupsOf(moved, 'home')).toEqual(['home:Editing']);
		expect(groupsOf(edit(moved).moveGroupTo('view', 'home:Font', 'home'), 'home')).toContain(
			'home:Font',
		);
	});

	it('makes a tab and a group, fills it, and sends the groups home when the tab goes', () => {
		const tab = edit().addTab('Mine')!;
		const group = edit(tab.layout).addGroup(tab.key, 'Tools')!;
		let next = edit(group.layout).addCommand(group.key, 'zoom');
		next = edit(next).moveGroupTo('home', 'home:Font', tab.key);
		const view = viewRibbon(catalog, next).find(({ key }) => key === tab.key)!;
		expect(view).toMatchObject({ label: 'Mine', custom: true });
		expect(view.groups.map(({ label }) => label)).toEqual(['Tools', 'Font']);
		expect(view.groups[0]!.commands.map(({ id }) => id)).toEqual(['zoom']);
		const removed = edit(next).removeTab(tab.key);
		expect(groupsOf(removed, 'home')).toEqual(['home:Font', 'home:Editing']);
		expect(removed.names).toEqual({});
		expect(removed.commands).toEqual({});
	});

	it("goes back to the product's name for an empty or equal one", () => {
		const named = edit().rename('home', '  Start\n here ');
		expect(named.names).toEqual({ home: 'Start here' });
		expect(edit(named).rename('home', ' ').names).toEqual({});
		expect(edit(named).rename('home', 'Home').names).toEqual({});
	});
});

describe('layout files', () => {
	const own = layout({ tabs: ['view', 'home'], names: { home: 'Start' }, hidden: ['bold'] });
	const file = (change: (value: Record<string, unknown>) => void) => {
		const value = JSON.parse(exportRibbonLayout('word', own)) as Record<string, unknown>;
		change(value);
		return JSON.stringify(value);
	};
	const part = (name: string, value: unknown) =>
		file((next) => Object.assign(next.layout as object, { [name]: value }));

	it('reads back what it wrote, for the same product only', () => {
		const text = exportRibbonLayout('word', own);
		expect(importRibbonLayout('word', text)).toEqual(own);
		expect(() => importRibbonLayout('excel', text)).toThrow(
			expect.objectContaining({ reason: 'product' }),
		);
	});

	it.each([
		['no JSON', '{'],
		['another file', '{"a":1}'],
		['a list', '[]'],
		['an unknown member', file((value) => (value.extra = 1))],
		['another version', file((value) => (value.version = 2))],
		['a missing part', file((value) => delete (value.layout as Record<string, unknown>).tabs)],
		['a number for a key', part('hidden', [1])],
		['a repeated key', part('hidden', ['a', 'a'])],
		['a long key', part('hidden', ['a'.repeat(500)])],
		[
			'too many keys',
			part(
				'hidden',
				Array.from({ length: 3000 }, (_, index) => `k${index}`),
			),
		],
		['a name with a line break', part('names', { home: 'a\nb' })],
		['a name with a direction override', part('names', { home: 'a\u202eb' })],
		['a long name', part('names', { home: 'a'.repeat(65) })],
		['a custom key with a quote', part('tabs', ['custom-tab-"]'])],
		['a custom key without a number', part('hiddenTabs', ['custom-group-x'])],
		['a key with a line break', part('hidden', ['a\nb'])],
		['a key with a direction override', part('groups', { 'home\u202e': [] })],
		['a prototype key', exportRibbonLayout('word', own).replace('"home"', '"__proto__"')],
		['a file over the limit', ' '.repeat(RIBBON_LAYOUT_FILE_LIMIT + 1)],
	])('refuses %s', (_, text) => {
		expect(() => importRibbonLayout('word', text)).toThrow(
			expect.objectContaining({ reason: 'invalid' }),
		);
	});

	it('drops what is malformed in a stored layout, which may be of an earlier version', () => {
		expect(
			normalizeRibbonLayout(
				JSON.parse('{"hidden":["a",3,"a"],"groups":{"__proto__":["x"],"home":["home:Font"]}}'),
			),
		).toEqual(layout({ hidden: ['a'], groups: { home: ['home:Font'] } }));
		expect(normalizeRibbonLayout(null)).toBe(EMPTY_RIBBON_LAYOUT);
	});

	it('drops the keys of a stored layout that a file may not have either', () => {
		expect(
			normalizeRibbonLayout({
				tabs: ['custom-tab-"]', 'custom-tab-1', 'home\u0000'],
				groups: { 'custom-tab-x': [], home: ['custom-group-"', 'custom-group-2'] },
			}),
		).toEqual(layout({ tabs: ['custom-tab-1'], groups: { home: ['custom-group-2'] } }));
	});

	it('calls a tab and a group without a name New Tab and New Group', () => {
		const nameless = layout({
			tabs: ['custom-tab-1'],
			groups: { 'custom-tab-1': ['custom-group-1'] },
		});
		const labels = (locale?: string) => {
			const tab = viewRibbon(catalog, nameless, locale).find(({ key }) => key === 'custom-tab-1')!;
			return [tab.label, tab.groups[0]!.label];
		};
		expect(labels()).toEqual(['New Tab', 'New Group']);
		expect(labels('de')).toEqual(['Neue Registerkarte', 'Neue Gruppe']);
	});
});
