import { canEditDiagram, type ViewerController } from './controller';
import { contextMenu } from './ribbon-parts';

/**
 * Visio's page tab menu: Insert, Delete, Rename, Duplicate, the moves, Reorder Pages and Page
 * Setup, for the page whose tab was right-clicked (it becomes the current page first).
 */
export function createPageTabMenu(doc: Document): HTMLElement {
	return contextMenu(doc, 'page-tab', 'Page tab', [
		{ id: 'tab-insert-page', label: 'Insert', icon: 'plus', action: { type: 'page-insert' } },
		{
			id: 'tab-delete-page',
			label: 'Delete',
			icon: 'trash',
			action: { type: 'page-manage', command: 'delete' },
		},
		{
			id: 'tab-rename-page',
			label: 'Rename',
			icon: 'pencil',
			action: { type: 'page-manage', command: 'rename' },
		},
		{
			id: 'tab-duplicate-page',
			label: 'Duplicate',
			icon: 'copy',
			action: { type: 'page-manage', command: 'duplicate' },
		},
		'-',
		{
			id: 'tab-move-left',
			label: 'Move Left',
			icon: 'chevronLeft',
			action: { type: 'page-manage', command: 'move-left' },
		},
		{
			id: 'tab-move-right',
			label: 'Move Right',
			icon: 'chevronRight',
			action: { type: 'page-manage', command: 'move-right' },
		},
		{
			id: 'tab-reorder-pages',
			label: 'Reorder Pages...',
			action: { type: 'page-manage', command: 'reorder' },
		},
		'-',
		{
			id: 'tab-page-setup',
			label: 'Page Setup...',
			icon: 'visioPagesPane',
			action: { type: 'page-setup', command: { op: 'dialog' } },
		},
	]);
}

type Menu = HTMLElement & { openAt(x: number, y: number): void };
type Item = HTMLElement & { disabled?: boolean };

/** Enable the commands for the current page and edit state, as the All pages list does. */
export function syncPageTabMenu(
	menu: HTMLElement,
	controller: Pick<ViewerController, 'state'>,
): void {
	const state = controller.state;
	const pages = state.document?.pages ?? [];
	const page = pages[state.pageIndex];
	const editable = !!page && canEditDiagram(state) && !state.edit.busy && !state.loading;
	// Background pages stay after the foreground pages, so a page moves only among its own kind.
	const kind = pages.filter((candidate) => !!candidate.isBackground === !!page?.isBackground);
	const place = page ? kind.indexOf(page) : -1;
	const enabled: Record<string, boolean> = {
		'tab-insert-page': editable,
		// Deleting the last foreground page creates a blank replacement.
		'tab-delete-page': editable,
		'tab-rename-page': editable,
		'tab-duplicate-page': editable,
		'tab-move-left': editable && place > 0,
		'tab-move-right': editable && place >= 0 && place < kind.length - 1,
		'tab-reorder-pages': editable && pages.length > 1,
		'tab-page-setup': !!page,
	};
	for (const [id, on] of Object.entries(enabled))
		menu.querySelector<Item>(`[command="${id}"]`)?.toggleAttribute('disabled', !on);
}

/** The page index of the tab an event came from, read through the tab strip's shadow root. */
function tabIndex(event: Event): number | undefined {
	for (const node of event.composedPath()) {
		const id = (node as HTMLElement).dataset?.id;
		if ((node as Element).getAttribute?.('role') === 'tab' && id !== undefined) {
			const index = Number(id);
			return Number.isSafeInteger(index) ? index : undefined;
		}
	}
	return undefined;
}

/**
 * Right-click, Shift+F10 or the Menu key on a page tab: select that page, then open the page tab
 * menu at the pointer (or under the tab from the keyboard).
 */
export function wirePageTabMenu(root: ShadowRoot, controller: ViewerController): () => void {
	const strip = root.querySelector<HTMLElement>('.page-tabs');
	const menu = root.querySelector<Menu>('[data-context-menu="page-tab"]');
	if (!strip || !menu) return () => {};
	const Abort = root.ownerDocument.defaultView?.AbortController ?? AbortController;
	const events = new Abort();
	const open = (event: Event, at: (tab: Element) => [number, number]) => {
		const index = tabIndex(event);
		if (index === undefined || !controller.state.document?.pages[index]) return;
		event.preventDefault();
		if (index !== controller.state.pageIndex) controller.setPage(index);
		syncPageTabMenu(menu, controller);
		const tab = event
			.composedPath()
			.find((node) => (node as Element).getAttribute?.('role') === 'tab');
		const [x, y] = at(tab as Element);
		menu.openAt(x, y);
	};
	strip.addEventListener(
		'contextmenu',
		(event) => open(event, () => [(event as MouseEvent).clientX, (event as MouseEvent).clientY]),
		{ signal: events.signal },
	);
	strip.addEventListener(
		'keydown',
		(event) => {
			if (!(event.key === 'ContextMenu' || (event.key === 'F10' && event.shiftKey))) return;
			open(event, (tab) => {
				const box = tab.getBoundingClientRect();
				return [box.left + Math.min(16, box.width / 2), box.top];
			});
		},
		{ signal: events.signal },
	);
	return () => events.abort();
}
