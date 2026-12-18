import { expect, it } from 'vitest';
import { editVsdx, parseVsdx } from 'ooxml-core/visio';
import { ViewerController } from './controller';
import { createPageTabMenu, syncPageTabMenu, wirePageTabMenu } from './viewer-page-tab-menu';
import { createPageTabs } from './status-bar';
import { registerViewerControls } from './office-ui';
import { RIBBON_ACTION_EVENT, type VisioRibbonAction } from './ribbon-action';
import { fixture, shape } from '../../../core/visio/test-fixtures';

async function setup(ids = ['0', '1', '2']) {
	registerViewerControls();
	const controller = new ViewerController(
		parseVsdx,
		() => {},
		async (source, edits) => {
			const saved = await editVsdx(source, edits);
			return { ...saved, document: await parseVsdx(saved.bytes) };
		},
	);
	await controller.load(
		await fixture({
			pages: ids.map((id) => ({ id, contents: `<Shapes>${shape('1')}</Shapes>` })),
		}),
	);
	const host = document.createElement('div');
	document.body.append(host);
	const root = host.attachShadow({ mode: 'open' });
	const menu = createPageTabMenu(document);
	root.append(createPageTabs(document), menu);
	return { controller, root, menu, host };
}

const disabled = (menu: HTMLElement, id: string) =>
	menu.querySelector(`[command="${id}"]`)!.hasAttribute('disabled');

it('enables the page tab commands for the current page and its place', async () => {
	const { controller, menu, host } = await setup();
	syncPageTabMenu(menu, controller);
	expect(disabled(menu, 'tab-insert-page')).toBe(false);
	expect(disabled(menu, 'tab-delete-page')).toBe(false);
	expect(disabled(menu, 'tab-move-left')).toBe(true);
	expect(disabled(menu, 'tab-move-right')).toBe(false);
	// Duplicate copies the current page with its shapes whenever the drawing is editable.
	expect(disabled(menu, 'tab-duplicate-page')).toBe(false);
	controller.setPage(2);
	syncPageTabMenu(menu, controller);
	expect(disabled(menu, 'tab-move-left')).toBe(false);
	expect(disabled(menu, 'tab-move-right')).toBe(true);
	controller.destroy();
	host.remove();
});

it('offers Delete for a drawing with only one page, but not in read-only mode', async () => {
	const { controller, menu, host } = await setup(['0']);
	try {
		syncPageTabMenu(menu, controller);
		expect(disabled(menu, 'tab-delete-page')).toBe(false);
		expect(disabled(menu, 'tab-reorder-pages')).toBe(true);
		controller.readOnly = true;
		syncPageTabMenu(menu, controller);
		expect(disabled(menu, 'tab-delete-page')).toBe(true);
	} finally {
		controller.destroy();
		host.remove();
	}
});

it('selects the right-clicked page and raises the menu commands as ribbon actions', async () => {
	const { controller, root, menu, host } = await setup();
	const dispose = wirePageTabMenu(root, controller);
	const strip = root.querySelector<HTMLElement & { updateComplete?: Promise<unknown> }>(
		'.page-tabs',
	)!;
	(strip as unknown as { tabs: unknown }).tabs = ['A', 'B', 'C'].map((label, index) => ({
		id: String(index),
		label,
	}));
	await strip.updateComplete;
	let opened: [number, number] | undefined;
	(menu as unknown as { openAt(x: number, y: number): void }).openAt = (x, y) => (opened = [x, y]);
	const tab = strip.shadowRoot!.querySelector<HTMLElement>('[role="tab"][data-id="1"]')!;
	const event = new MouseEvent('contextmenu', {
		bubbles: true,
		composed: true,
		cancelable: true,
		clientX: 40,
		clientY: 50,
	});
	tab.dispatchEvent(event);
	expect(event.defaultPrevented).toBe(true);
	expect(controller.state.pageIndex).toBe(1);
	expect(opened).toEqual([40, 50]);
	const actions: VisioRibbonAction[] = [];
	root.addEventListener(RIBBON_ACTION_EVENT, (e) =>
		actions.push((e as CustomEvent<VisioRibbonAction>).detail),
	);
	menu.dispatchEvent(
		new CustomEvent('office-command', { detail: { command: 'tab-move-right' }, bubbles: true }),
	);
	expect(actions).toEqual([{ type: 'page-manage', command: 'move-right' }]);
	dispose();
	controller.destroy();
	host.remove();
});
