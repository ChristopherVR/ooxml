import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { modalActiveElement } from '../dialog/focus';
import type { createConnectionsPane } from './connections-pane';

const panes = new WeakMap<
	EditorContext,
	{ element: HTMLElement; toggle(opener: Element | null): Promise<void> }
>();

export function connectionsPaneOpen(ctx: EditorContext): boolean {
	return panes.get(ctx)?.element.hidden === false;
}

export async function toggleConnectionsPane(ctx: EditorContext, opener?: Element): Promise<void> {
	await panes.get(ctx)?.toggle(opener ?? modalActiveElement(ctx.root));
}

/** The Queries & Connections pane's host element; its content loads on first use. */
export function createConnectionsPaneSlot(ctx: EditorContext) {
	const element = ctx.host.ownerDocument.createElement('aside');
	element.className = 'xve-connections-pane';
	element.dataset['pane'] = 'queries-connections';
	element.hidden = true;
	element.tabIndex = -1;
	let pane: ReturnType<typeof createConnectionsPane> | undefined;
	let pending = false;
	panes.set(ctx, {
		element,
		async toggle(opener) {
			if (pending) return;
			if (!pane) {
				pending = true;
				try {
					const { createConnectionsPane } = await import('./connections-pane');
					if (!element.isConnected) return;
					pane = createConnectionsPane(ctx, element);
				} finally {
					pending = false;
				}
			}
			pane?.toggle(opener);
		},
	});
	return { element, refresh: () => pane?.refresh() };
}
