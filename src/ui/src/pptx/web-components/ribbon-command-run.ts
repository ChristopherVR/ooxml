import { RIBBON_SEARCH_COMMAND_PREFIX } from '../render/command-search-ribbon';
import { RIBBON_MENU_ROWS, ribbonMenuArrowId } from '../render/ribbon-command-view';
import type { PptxUiRibbonSectionElement } from './ribbon-section';
import { ribbonTabButtons } from './ribbon-tabs';

/** Frames to wait for a binding to draw the tab a command lives on. */
const MAX_FRAMES = 30;

/** The pressable part of a ribbon control: its own button, or the one in its shadow root. */
function pressable(control: HTMLElement): HTMLElement {
	if (control.matches('button, [role="button"], [role="menuitem"]')) {
		return control;
	}
	return (
		control.shadowRoot?.querySelector<HTMLElement>('button:not(:disabled)') ??
		control.querySelector<HTMLElement>('button:not(:disabled)') ??
		control
	);
}

/** Open a collapsed group's popup first, so a drop-down the control opens has an anchor. */
function openCollapsedGroup(control: HTMLElement): void {
	const group = control.closest<HTMLElement>('[data-ribbon-group][data-collapsed]');
	if (!group || group.hasAttribute('data-open')) {
		return;
	}
	(
		group.shadowRoot?.querySelector<HTMLElement>('.face') ??
		group.querySelector<HTMLElement>(':scope > [data-pptx-chrome="ribbon-collapse"]')
	)?.click();
}

function findControl(root: ParentNode, id: string): HTMLElement | null {
	return root.querySelector<HTMLElement>(`[data-ribbon-control="${CSS.escape(id)}"]`);
}

/**
 * Run a `ribbon:<control id>` search command: select the control's tab through the tab row
 * (so each binding switches tabs its own way), wait for the tab to be drawn, then press the
 * control as a click would. Returns false for any other command, so the host routes it. With
 * `options.item` the gallery tile of that id is picked instead, without moving the focus.
 */
export function runRibbonControl(
	root: ParentNode,
	command: string,
	options: { item?: string | undefined; pressed?: ((found: boolean) => void) | undefined } = {},
): boolean {
	if (!command.startsWith(RIBBON_SEARCH_COMMAND_PREFIX)) {
		return false;
	}
	const row = command.slice(RIBBON_SEARCH_COMMAND_PREFIX.length);
	// A row of a split button's menu has no element of its own until the menu is open.
	const button = RIBBON_MENU_ROWS.get(row);
	const id = button ? ribbonMenuArrowId(button) : row;
	const tab = id.split('.')[0] ?? '';
	const view = (root as Node).ownerDocument?.defaultView ?? globalThis.window;
	const press = (control: HTMLElement): void => {
		openCollapsedGroup(control);
		if (button) {
			control.closest<PptxUiRibbonSectionElement>('pptx-ui-ribbon-section')?.runMenuRow(row);
			return;
		}
		if (options.item !== undefined) {
			const tile = `[data-gallery-item="${CSS.escape(options.item)}"]:not(:disabled)`;
			const found = control.querySelector<HTMLElement>(tile);
			found?.click();
			options.pressed?.(found !== null);
			return;
		}
		const target = pressable(control);
		target.focus({ preventScroll: true });
		target.click();
		options.pressed?.(true);
	};
	const existing = findControl(root, id);
	if (existing && existing.getClientRects().length > 0) {
		press(existing);
		return true;
	}
	ribbonTabButtons(root)
		.find((button) => button.dataset['tab'] === tab)
		?.click();
	let frames = 0;
	const wait = (): void => {
		const control = findControl(root, id);
		if (control) {
			press(control);
		} else if (frames++ < MAX_FRAMES && view) {
			view.requestAnimationFrame(wait);
		} else {
			options.pressed?.(false);
		}
	};
	if (view) {
		view.requestAnimationFrame(wait);
	} else {
		wait();
	}
	return true;
}
