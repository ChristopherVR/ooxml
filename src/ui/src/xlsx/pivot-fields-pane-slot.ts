import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { modalActiveElement } from '../dialog/focus';
import { selectedPivot } from './commands/pivot-availability';
import type { createPivotFieldsPane } from './pivot-fields-pane';

interface Slot {
	element: HTMLElement;
	toggle(opener: Element | null): Promise<void>;
}
const slots = new WeakMap<EditorContext, Slot>();

export function pivotFieldsPaneOpen(ctx: EditorContext): boolean {
	return slots.get(ctx)?.element.hidden === false;
}

export async function togglePivotFieldsPane(ctx: EditorContext, opener?: Element): Promise<void> {
	await slots.get(ctx)?.toggle(opener ?? modalActiveElement(ctx.root));
}

/**
 * The PivotTable Fields pane, loaded on first use. As in Excel it opens when the active cell
 * enters a PivotTable and closes when it leaves, until the user closes it (the X, or Field List
 * again); Field List brings the automatic behaviour back.
 */
export function createPivotFieldsPaneSlot(ctx: EditorContext) {
	const element = ctx.host.ownerDocument.createElement('aside');
	element.className = 'xve-pivot-pane';
	element.hidden = true;
	element.tabIndex = -1;
	let pane: ReturnType<typeof createPivotFieldsPane> | undefined;
	let loading: Promise<void> | undefined;
	let automatic = true;
	let shownFor = '';

	const load = () =>
		(loading ??= import('./pivot-fields-pane').then(({ createPivotFieldsPane }) => {
			if (!element.isConnected && !pane) return;
			pane ??= createPivotFieldsPane(ctx, element);
			pane.onDismiss(() => {
				automatic = false;
				hide(true);
			});
		}));
	const hide = (restoreFocus: boolean) => {
		const wasOpen = !element.hidden;
		element.hidden = true;
		shownFor = '';
		pane?.reset();
		if (!wasOpen) return;
		ctx.requestRender();
		if (restoreFocus) pane?.restoreFocus();
	};
	const show = async (opener: Element | null) => {
		await load();
		const selected = selectedPivot(ctx);
		if (!pane || !selected) return;
		element.hidden = false;
		shownFor = `${selected.t.sheet}:${selected.pivot.name}`;
		if (opener) pane.focus(opener);
		else pane.refresh();
		ctx.requestRender();
	};

	slots.set(ctx, {
		element,
		async toggle(opener) {
			if (!element.hidden) {
				automatic = false;
				return hide(true);
			}
			automatic = true;
			await show(opener);
		},
	});
	return {
		element,
		refresh() {
			const selected = selectedPivot(ctx);
			if (!selected) return hide(false);
			const key = `${selected.t.sheet}:${selected.pivot.name}`;
			if (element.hidden) {
				if (automatic) void show(null);
			} else if (key !== shownFor) {
				// Another report: its layout replaces the one deferred for the previous.
				shownFor = key;
				pane?.reset();
			} else pane?.refresh();
		},
	};
}
