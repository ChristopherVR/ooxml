import { RIBBON_SEARCH_COMMAND_PREFIX } from '../render/command-search-ribbon';
import { RIBBON_MENU_ROWS, ribbonMenuArrowId } from '../render/ribbon-command-view';
import type { PptxUiRibbonSectionElement } from './ribbon-section';
import { ribbonTabButtons } from './ribbon-tabs';

/** Frames to wait for a binding to draw the tab a command lives on, and at least this long. */
const MAX_FRAMES = 30;
const MIN_WAIT_MS = 1_000;
/** A hidden page gets no animation frames: then this many milliseconds count as one. */
const HIDDEN_FRAME_MS = 100;

function nextFrame(view: Window, run: () => void): void {
	let done = false;
	const once = (): void => {
		if (done) return;
		done = true;
		view.clearTimeout(timer);
		run();
	};
	const timer = view.setTimeout(once, HIDDEN_FRAME_MS);
	view.requestAnimationFrame(once);
}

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

/** The control, or every button of it, is disabled: pressing it does nothing. */
function isDisabled(control: HTMLElement): boolean {
	const disabled = ':disabled, [aria-disabled="true"]';
	return (
		control.matches(disabled) ||
		[control.shadowRoot, control].some((root) => root?.querySelector('button:disabled'))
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
 * `options.pressed` is called once, with whether there was something to press; not after
 * `options.signal` was aborted.
 */
export function runRibbonControl(
	root: ParentNode,
	command: string,
	options: {
		item?: string | undefined;
		pressed?: ((found: boolean) => void) | undefined;
		signal?: AbortSignal | undefined;
	} = {},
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
	const tile =
		options.item === undefined
			? undefined
			: `[data-gallery-item="${CSS.escape(options.item)}"]:not(:disabled)`;
	const press = (control: HTMLElement): void => {
		openCollapsedGroup(control);
		if (button) {
			control.closest<PptxUiRibbonSectionElement>('pptx-ui-ribbon-section')?.runMenuRow(row);
			return;
		}
		if (tile !== undefined) {
			const found = control.querySelector<HTMLElement>(tile);
			found?.click();
			options.pressed?.(found !== null);
			return;
		}
		const target = pressable(control);
		const enabled = target !== control || !isDisabled(control);
		target.focus({ preventScroll: true });
		target.click();
		options.pressed?.(enabled);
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
	const until = Date.now() + MIN_WAIT_MS;
	const wait = (): void => {
		if (options.signal?.aborted) return;
		const control = findControl(root, id);
		const last = !view || (frames++ >= MAX_FRAMES && Date.now() >= until);
		// A gallery can be drawn before its tiles.
		if (control && (last || tile === undefined || control.querySelector(tile))) {
			press(control);
		} else if (last) {
			options.pressed?.(false);
		} else {
			nextFrame(view, wait);
		}
	};
	if (view) {
		nextFrame(view, wait);
	} else {
		wait();
	}
	return true;
}
