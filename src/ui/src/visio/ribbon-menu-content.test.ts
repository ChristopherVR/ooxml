// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import { buildRibbonPanels, createRibbon } from './ribbon';
import { applyKeyTips } from './ribbon-keytips';
import {
	RIBBON_MENUS_BUILT,
	buildAllMenuContent,
	menuContentPending,
	type RibbonMenusBuiltEvent,
} from './ribbon-menu-content';
import { mountViewer } from './binding';
import { createVsdxFixture } from './__fixtures__/fixture.mjs';
import { openRibbonMenu } from './__fixtures__/full-ribbon';
import { emitRibbonAction } from './ribbon-action';

afterEach(() => document.body.replaceChildren());

const menus = (root: ParentNode) => [
	...root.querySelectorAll<HTMLElement>('office-ui-menu-button[data-menu]'),
];

const parentMenu = (menu: HTMLElement) =>
	menu.parentElement?.closest<HTMLElement>('office-ui-menu-button') ?? null;

/** Opens every menu that still waits, as a user would: a submenu only once its parent is open. */
function openEveryMenu(root: ParentNode): number {
	for (let opened = 0; ; opened++) {
		const next = menus(root).find((menu) => {
			const parent = parentMenu(menu);
			return menuContentPending(menu) && !(parent && menuContentPending(parent));
		});
		if (!next) return opened;
		next.dispatchEvent(new CustomEvent('office-menu-open', { bubbles: true, composed: true }));
	}
}

/** The ribbon's markup with every tab built: comments would be anchors still waiting. */
function fullMarkup(eagerMenus: boolean): { ribbon: HTMLElement; markup: string } {
	const ribbon = createRibbon(document);
	buildRibbonPanels(ribbon);
	if (eagerMenus) buildAllMenuContent(ribbon);
	else expect(openEveryMenu(ribbon)).toBeGreaterThan(50);
	return { ribbon, markup: ribbon.outerHTML };
}

describe('ribbon menus built on first open', () => {
	it('ends with the same items whether menus open one by one or are built at once', () => {
		const eager = fullMarkup(true);
		const lazy = fullMarkup(false);
		expect(lazy.markup).toBe(eager.markup);
		expect(lazy.markup).not.toContain('<!---->');
		expect(menus(lazy.ribbon).filter(menuContentPending)).toEqual([]);
	});

	it('leaves Effects and Line without items until they open', () => {
		const ribbon = createRibbon(document);
		const effects = ribbon.querySelector<HTMLElement>('#home-panel [data-menu="effects"]')!;
		const line = ribbon.querySelector<HTMLElement>('#home-panel [data-menu="line"]')!;
		// Effects keeps only its submenu triggers (Shadow, Glow and so on), Line nothing.
		expect(effects.querySelectorAll('office-ui-menu-item')).toHaveLength(0);
		expect(line.querySelectorAll('office-ui-menu-item, office-ui-color-grid')).toHaveLength(0);
		const before = effects.querySelectorAll('*').length + line.querySelectorAll('*').length;
		const built: HTMLElement[][] = [];
		ribbon.addEventListener(RIBBON_MENUS_BUILT, (event) =>
			built.push([...(event as RibbonMenusBuiltEvent).detail.menus]),
		);
		line.dispatchEvent(new CustomEvent('office-menu-open'));
		expect(built).toEqual([[line]]);
		expect(line.firstElementChild!.localName).toBe('office-ui-color-grid');
		expect(line.querySelectorAll('office-ui-menu-item').length).toBeGreaterThan(0);
		// A second opening builds nothing again.
		line.dispatchEvent(new CustomEvent('office-menu-open'));
		expect(built).toHaveLength(1);
		effects.dispatchEvent(new CustomEvent('office-menu-open'));
		// The submenus' items wait for their own opening.
		expect(effects.querySelectorAll('office-ui-menu-item')).toHaveLength(0);
		openEveryMenu(effects);
		const after = effects.querySelectorAll('*').length + line.querySelectorAll('*').length;
		expect(after).toBeGreaterThan(before * 5);
	});

	it('gives every control the same KeyTip as when menus were built with the ribbon', () => {
		const tips = (eager: boolean) => {
			const ribbon = createRibbon(document);
			buildRibbonPanels(ribbon);
			if (eager) buildAllMenuContent(ribbon);
			applyKeyTips(ribbon);
			buildAllMenuContent(ribbon);
			return [...ribbon.querySelectorAll<HTMLElement>('*')].map(
				(el) => `${el.localName}:${el.dataset.keytip ?? ''}:${el.dataset.triggerKeytip ?? ''}`,
			);
		};
		const eager = tips(true);
		expect(tips(false)).toEqual(eager);
		expect(eager.filter((tip) => !tip.endsWith('::')).length).toBeGreaterThan(100);
	});

	it('lets Tell me find every command, those of menus nobody opened included', () => {
		const listed = (upFront: boolean) => {
			const host = document.createElement('div');
			document.body.append(host);
			const viewer = mountViewer(host);
			const root = viewer.element.shadowRoot!;
			const toolbar = root.querySelector<HTMLElement>('.toolbar')!;
			if (upFront) {
				buildRibbonPanels(toolbar);
				buildAllMenuContent(toolbar);
			}
			const search = root.querySelector<HTMLElement & { commands: { id: string }[] }>('.tell-me')!;
			search.dispatchEvent(new FocusEvent('focusin', { bubbles: true }));
			expect(menus(toolbar).filter(menuContentPending)).toEqual([]);
			const ids = search.commands.map((command) => command.id);
			viewer.destroy();
			return ids;
		};
		const expected = listed(true);
		expect(expected).toEqual(expect.arrayContaining(['glow-none', 'bevel-none', 'zoom-400']));
		expect(listed(false)).toEqual(expected);
	});

	it('writes the viewer state into items built after it changed', async () => {
		const mount = () => {
			const host = document.createElement('div');
			document.body.append(host);
			const viewer = mountViewer(host);
			return { viewer, root: viewer.element.shadowRoot! };
		};
		const drive = async ({ viewer, root }: ReturnType<typeof mount>) => {
			await viewer.element.load(await createVsdxFixture('Formatted shape'));
			const page = viewer.element.document!.pages[0]!;
			const shape = page.shapes[0]!;
			viewer.controller.selectShape({ id: shape.id, name: shape.name, pageId: page.id });
			emitRibbonAction(root, { type: 'tool', tool: 'ellipse' });
			emitRibbonAction(root, { type: 'sizePosition' });
			emitRibbonAction(root, { type: 'pane', pane: 'inspector' });
			await new Promise((resolve) => setTimeout(resolve, 50));
		};
		// Every tab built in both; the reference builds its menus before anything happens too.
		const eager = mount();
		const toolbar = (root: ShadowRoot) => root.querySelector<HTMLElement>('.toolbar')!;
		buildRibbonPanels(toolbar(eager.root));
		buildAllMenuContent(toolbar(eager.root));
		await drive(eager);
		const lazy = mount();
		buildRibbonPanels(toolbar(lazy.root));
		await drive(lazy);
		expect(lazy.root.querySelector('[command="ellipse"]')).toBeNull();
		// The menus that show state open one by one; the rest are built together, as Tell me does.
		for (const menu of ['rectangle', 'task-panes', 'fill', 'line']) openRibbonMenu(lazy.root, menu);
		buildAllMenuContent(toolbar(lazy.root));
		const state = (root: ShadowRoot) =>
			[
				...toolbar(root).querySelectorAll<
					HTMLElement & { disabled?: boolean; value?: unknown; themeColors?: unknown }
				>('office-ui-menu-item, office-ui-color-grid'),
			].map((el) =>
				JSON.stringify([
					el.localName,
					[...el.attributes].map(({ name, value }) => `${name}=${value}`).sort(),
					el.disabled,
					el.value,
					el.themeColors,
				]),
			);
		const expected = state(eager.root);
		expect(state(lazy.root)).toEqual(expected);
		expect(expected.filter((item) => item.includes('"checked=true"')).length).toBeGreaterThan(2);
		expect(lazy.root.querySelector('[command="ellipse"]')!.getAttribute('checked')).toBe('true');
		eager.viewer.destroy();
		lazy.viewer.destroy();
	}, 60_000);
});
