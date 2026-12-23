// The windows of one workbook (View > Window). One window has the focus and is the live grid the
// ribbon, the formula bar and the sheet tabs act on; the others on screen are painted beside it
// (`preview.ts`). Each has its own sheet, scroll position, selection, zoom, mode, panes, gridlines
// and headings. The first window's are the workbook's, so they are what is saved and shared.
import {
	arrangeWindows,
	SheetWindowViews,
	sheetViewOf,
	shownSheetIndex,
	type WindowArrangement,
	type WindowPlace,
} from 'ooxml-core/xlsx/ui';
import { ensureStyle } from '../grid/dom';
import { dividerBetween, mountDivider } from './divider';
import type { WindowHost } from './host';
import { mountPreview, type WindowPreview } from './preview';
import { linkScrolling } from './scroll-link';
import css from './windows.css?raw';

/** More windows than this on one workbook are refused: every one paints a grid when arranged. */
export const MAX_WINDOWS = 16;

export interface OpenWindow {
	/** Undefined for the first window, whose views are in the workbook. */
	readonly views: SheetWindowViews | undefined;
	place: WindowPlace;
	hidden: boolean;
}

interface Layout {
	arrangement: WindowArrangement;
	/** The windows in the order they are placed. */
	order: OpenWindow[];
	/** View Side by Side: only these two are shown. */
	pair?: Comparison;
}

interface Comparison {
	/** Synchronous Scrolling: the two scroll together. */
	sync: boolean;
	/** How much of the screen the first of them has, in percent. */
	share: number;
}

export class WorkbookWindows {
	readonly #host: WindowHost;
	readonly #area: HTMLDivElement;
	#windows: OpenWindow[];
	#active: OpenWindow;
	#layout: Layout | undefined;
	#titles = new Map<OpenWindow, { box: HTMLElement; title: HTMLElement; close?: HTMLElement }>();
	#previews: WindowPreview[] = [];
	#unlink: (() => void) | undefined;
	#divider: HTMLElement | undefined;

	constructor(host: WindowHost) {
		this.#host = host;
		const doc = host.gridHost.ownerDocument;
		this.#area = doc.createElement('div');
		this.#area.className = 'xve-windows';
		this.#active = { views: undefined, place: this.#place(), hidden: false };
		this.#windows = [this.#active];
		host.core.host.addEventListener('editor-state-change', this.#label);
	}

	get list(): readonly OpenWindow[] {
		return this.#windows;
	}
	get active(): OpenWindow {
		return this.#active;
	}
	get visible(): OpenWindow[] {
		return this.#windows.filter((window) => !window.hidden);
	}
	get hidden(): OpenWindow[] {
		return this.#windows.filter((window) => window.hidden);
	}
	get sideBySide(): boolean {
		return this.#layout?.pair !== undefined;
	}
	/** Synchronous Scrolling, which View Side by Side turns on. */
	get scrollTogether(): boolean {
		return this.#layout?.pair?.sync === true;
	}
	set scrollTogether(sync: boolean) {
		const pair = this.#layout?.pair;
		if (!pair) return;
		pair.sync = sync;
		this.#link();
	}

	/** `Book1.xlsx:2`, as Excel numbers the windows of one workbook. */
	title(window: OpenWindow): string {
		const name = this.#host.core.fileName;
		return this.#windows.length > 1 ? `${name}:${this.#windows.indexOf(window) + 1}` : name;
	}

	/** New Window: another window that starts as the one in use looks, and takes the focus. */
	open(): boolean {
		const { core } = this.#host;
		const { workbook } = core;
		if (!workbook || this.#windows.length >= MAX_WINDOWS || !this.#leave()) return false;
		const views = new SheetWindowViews(
			(index) => core.workbook?.sheets[index],
			(sheet, label) =>
				core.notifyModel({ kind: 'view', label, sheet, structural: true, viewOnly: true }),
		);
		for (const sheet of workbook.sheets) views.copy(sheet, sheetViewOf(core.ctx, sheet));
		const window: OpenWindow = { views, place: { ...this.#active.place }, hidden: false };
		this.#windows.push(window);
		if (this.#layout?.pair) this.#layout = undefined;
		else this.#layout?.order.push(window);
		this.#focus(window);
		return true;
	}

	/** Gives a window the focus, showing it when it was hidden. */
	activate(window: OpenWindow): boolean {
		if (window === this.#active) {
			this.#host.core.ctx.grid()?.focus();
			return true;
		}
		if (!this.#windows.includes(window) || !this.#leave()) return false;
		window.hidden = false;
		const layout = this.#layout;
		if (layout && !layout.order.includes(window)) {
			if (layout.pair) this.#layout = undefined;
			else layout.order.push(window);
		}
		this.#focus(window);
		return true;
	}

	/** Hides the window in use; the last one on screen stays. */
	hide(): boolean {
		return this.#remove(this.#active, () => {
			this.#active.hidden = true;
		});
	}

	/** Closes a further window. The first one holds what is saved with the workbook and stays. */
	close(window: OpenWindow): boolean {
		if (!window.views || !this.#windows.includes(window)) return false;
		const drop = (): void => {
			this.#windows = this.#windows.filter((other) => other !== window);
			window.views?.release();
		};
		if (window.hidden) drop();
		else if (!this.#remove(window, drop))
			// The other windows are all hidden: the first of them comes back in its place.
			return this.activate(this.#windows.find((other) => other !== window)!) && this.close(window);
		return true;
	}

	/** Arrange All: every visible window at once, the one in use first. Two compared ones stay so. */
	arrange(arrangement: WindowArrangement): void {
		const order = this.#fromActive();
		const pair = order.length === 2 ? this.#layout?.pair : undefined;
		this.#show({ arrangement, order, ...(pair ? { pair: { ...pair, share: 50 } } : {}) });
	}

	/** View Side by Side with `other`, or back to one window when there is none. */
	compare(other: OpenWindow | undefined): void {
		this.#show(
			other && other !== this.#active
				? {
						arrangement: 'horizontal',
						order: [this.#active, other],
						pair: { sync: true, share: 50 },
					}
				: undefined,
		);
	}

	/** Reset Window Position: the compared windows share the screen equally, one above the other. */
	resetPositions(): void {
		const layout = this.#layout;
		if (layout?.pair)
			this.#show({ ...layout, arrangement: 'horizontal', pair: { ...layout.pair, share: 50 } });
	}

	/**
	 * A file opens on the sheet of its first window. An edit made in another one, such as a new
	 * sheet, or an undo, says otherwise.
	 */
	keepActiveSheet(): void {
		const { workbook } = this.#host.core;
		const [first] = this.#windows;
		if (workbook && first && first !== this.#active)
			workbook.activeSheet = shownSheetIndex(workbook.sheets, first.place.sheet);
	}

	/** Another workbook is shown: its first window is the only one. */
	destroy(): void {
		this.#host.core.host.removeEventListener('editor-state-change', this.#label);
		this.#clear();
		for (const { views } of this.#windows) views?.release();
		this.#area.replaceWith(this.#host.gridHost);
	}

	#fromActive(): OpenWindow[] {
		return [this.#active, ...this.visible.filter((window) => window !== this.#active)];
	}

	#scroller(): HTMLElement | null {
		return this.#host.gridHost.querySelector<HTMLElement>('.xg-scroller');
	}

	/** Where the live grid stands now. */
	#place(): WindowPlace {
		const { core } = this.#host;
		const scroller = this.#scroller();
		return {
			sheet: core.workbook?.sheets[core.activeSheet],
			scrollLeft: scroller?.scrollLeft ?? 0,
			scrollTop: scroller?.scrollTop ?? 0,
			selection: core.selection.get(),
		};
	}

	/** Ends the edit in progress and notes where the window stands; false when it cannot end. */
	#leave(): boolean {
		const { core, gridHost } = this.#host;
		const grid = core.ctx.grid();
		if (grid?.isEditing() && !grid.commitEdit()) return false;
		// Page Layout saves its cell and its header boxes when they lose the focus, which has to be
		// while this window is still the one in use.
		const field = (gridHost.getRootNode() as Document | ShadowRoot).activeElement;
		if (field?.closest('.xpl-root')) (field as HTMLElement).blur();
		grid?.closePopups?.();
		this.#active.place = this.#place();
		return true;
	}

	#show(layout: Layout | undefined): void {
		if (!this.#leave()) return;
		this.#layout = layout;
		this.#focus(this.#active);
	}

	/** Takes a visible window off the screen; false when it is the last one there. */
	#remove(window: OpenWindow, remove: () => void): boolean {
		const next = this.visible.find((other) => other !== window);
		if (!next || !this.#leave()) return false;
		remove();
		const layout = this.#layout;
		if (layout) {
			layout.order = layout.order.filter((other) => other !== window);
			if (layout.pair || layout.order.length < 2) this.#layout = undefined;
		}
		this.#focus(window === this.#active ? (this.#layout?.order[0] ?? next) : this.#active);
		return true;
	}

	/** Lays the windows out with the live grid in `window`, and moves the editor to it. */
	#focus(window: OpenWindow): void {
		const { core } = this.#host;
		this.#active = window;
		this.#render();
		core.enterWindow(window.views, window.place);
		this.#link();
		core.ctx.grid()?.focus();
	}

	#clear(): void {
		this.#unlink?.();
		this.#unlink = undefined;
		for (const preview of this.#previews) preview.destroy();
		this.#previews = [];
		this.#divider = undefined;
		this.#titles.clear();
	}

	#render(): void {
		const { gridHost } = this.#host;
		this.#clear();
		if (this.#windows.length === 1) {
			if (this.#area.isConnected) this.#area.replaceWith(gridHost);
			return;
		}
		ensureStyle(this.#host.core.ctx.root, 'xve-windows', css);
		if (!this.#area.isConnected) gridHost.replaceWith(this.#area);
		const shown = this.#layout?.order ?? [this.#active];
		const boxes = arrangeWindows(shown.length, this.#layout?.arrangement ?? 'tiled');
		const bodies = shown.map((window, index) => {
			const { box, body } = this.#frame(window);
			const at = boxes[index]!;
			box.style.left = `${at.left}%`;
			box.style.top = `${at.top}%`;
			box.style.width = `${at.width}%`;
			box.style.height = `${at.height}%`;
			// In a cascade the window in use is on top of the others.
			box.style.zIndex = window === this.#active ? '1' : '0';
			return { window, box, body };
		});
		const frames = bodies.map(({ box }) => box);
		this.#area.replaceChildren(...frames);
		const pair = this.#layout?.pair;
		const bar = pair && dividerBetween(boxes);
		if (bar)
			this.#divider = mountDivider(this.#area, frames, bar, pair.share, (share) => {
				pair.share = share;
			});
		for (const { window, body } of bodies)
			if (window === this.#active) body.append(gridHost);
			else this.#previews.push(mountPreview(this.#host.core.ctx, body, window.views, window.place));
		this.#label();
	}

	/** The frame of one window: its caption, and the body its grid is painted in. */
	#frame(window: OpenWindow): { box: HTMLElement; body: HTMLElement } {
		const doc = this.#area.ownerDocument;
		const active = window === this.#active;
		const box = doc.createElement('section');
		box.className = 'xve-window';
		box.toggleAttribute('data-active', active);
		const caption = doc.createElement('div');
		caption.className = 'xve-window-caption';
		const title = doc.createElement('button');
		title.type = 'button';
		title.className = 'xve-window-title';
		if (active) title.setAttribute('aria-current', 'true');
		title.addEventListener('click', () => this.activate(window));
		caption.append(title);
		let close: HTMLButtonElement | undefined;
		if (window.views) {
			close = doc.createElement('button');
			close.type = 'button';
			close.textContent = '\u00d7';
			close.addEventListener('click', (event) => {
				event.stopPropagation();
				this.close(window);
			});
			caption.append(close);
		}
		const body = doc.createElement('div');
		body.className = 'xve-window-body';
		box.append(caption, body);
		if (!active) {
			body.inert = true;
			box.addEventListener('pointerdown', (event) => {
				if (event.button !== 0 || caption.contains(event.target as Node)) return;
				event.preventDefault();
				this.activate(window);
			});
			box.addEventListener(
				'wheel',
				(event) => {
					const scroller = body.querySelector('.xg-scroller');
					if (!scroller || event.ctrlKey) return;
					event.preventDefault();
					const line = event.deltaMode === 1 ? 40 : 1;
					const swap = event.shiftKey && !event.deltaX;
					scroller.scrollLeft += (swap ? event.deltaY : event.deltaX) * line;
					scroller.scrollTop += (swap ? 0 : event.deltaY) * line;
				},
				{ passive: false },
			);
		}
		this.#titles.set(window, { box, title, ...(close ? { close } : {}) });
		return { box, body };
	}

	/** Synchronous Scrolling of the two compared windows while it is on, from where each stands. */
	#link(): void {
		this.#unlink?.();
		this.#unlink = undefined;
		const live = this.#scroller();
		const other = this.#previews[0]?.scroller;
		if (this.scrollTogether && live && other) this.#unlink = linkScrolling(live, other);
	}

	/** Names the frames; the file name and the language can change while they are open. */
	#label = (): void => {
		const { ctx } = this.#host.core;
		this.#divider?.setAttribute('aria-label', ctx.t('Resize the windows'));
		for (const [window, { box, title, close }] of this.#titles) {
			const text = this.title(window);
			if (title.textContent !== text) title.textContent = text;
			title.title = text;
			box.setAttribute('aria-label', text);
			const label = ctx.t('Close');
			close?.setAttribute('aria-label', `${label} ${text}`);
			if (close) close.title = label;
		}
	};
}
