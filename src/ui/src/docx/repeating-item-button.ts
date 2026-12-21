// The plus button Word shows at the end of the repeating section item that holds the caret: it adds
// an item after that one. The editing surface only: Print Layout and Read Mode have no buttons.
import { Plugin } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { EditorLocale } from './localization';
import { repeatingItemAt, type RepeatingItem } from './repeating-item-state';
import { repeatingItemLabel } from './repeating-item-labels';

export interface RepeatingItemButtonHost {
	/** Where the button is appended (inside the shadow root, for the theme). */
	container(): HTMLElement | undefined;
	locale(): EditorLocale;
	/** Whether the surface shows editing buttons. */
	visible(): boolean;
	/** Adds an item after the one at the caret. */
	add(): void;
}

/**
 * The left edge of the last line of `text`: `coordsAtPos` gives the right edge of a right-to-left
 * run it is asked about at its end.
 */
function leftOf(text: Element, line: { left: number; top: number; bottom: number }): number {
	const range = text.ownerDocument.createRange();
	range.selectNodeContents(text.closest('p') ?? text);
	const middle = (line.top + line.bottom) / 2;
	const lefts = Array.from(range.getClientRects())
		.filter((rect) => rect.top <= middle && rect.bottom >= middle)
		.map((rect) => rect.left);
	return Math.min(line.left, ...lefts);
}

class RepeatingItemButton {
	private button: HTMLButtonElement | undefined;
	private shown: RepeatingItem | undefined;
	private frame = 0;
	private readonly place = () => {
		cancelAnimationFrame(this.frame);
		this.frame = requestAnimationFrame(() => this.placeNow());
	};

	constructor(
		private readonly view: EditorView,
		private readonly host: RepeatingItemButtonHost,
	) {
		window.addEventListener('scroll', this.place, true);
		window.addEventListener('resize', this.place);
		this.update();
	}

	update(): void {
		const item = this.view.editable ? repeatingItemAt(this.view.state) : undefined;
		this.shown = item && !item.fixed && !item.lockedTable ? item : undefined;
		const container = this.shown && this.host.container();
		if (!this.shown || !container) {
			this.button?.remove();
			this.button = undefined;
			return;
		}
		if (!this.button) {
			const button = document.createElement('button');
			button.type = 'button';
			button.className = 'dve-repeating-add';
			button.hidden = true;
			button.append('+');
			// Clicking must not move the caret before the item is added.
			button.addEventListener('mousedown', (event) => event.preventDefault());
			button.addEventListener('click', () => this.host.add());
			this.button = button;
			container.append(button);
		}
		const label = repeatingItemLabel(this.host.locale(), 'after', this.shown.title);
		this.button.title = label;
		this.button.setAttribute('aria-label', label);
		this.place();
	}

	private placeNow(): void {
		const { button, shown } = this;
		if (!button || !shown || this.view.isDestroyed) return;
		button.hidden = !this.host.visible() || !this.view.editable;
		if (button.hidden) return;
		try {
			const at = Math.min(shown.end, this.view.state.doc.content.size);
			const end = this.view.coordsAtPos(at);
			const { node } = this.view.domAtPos(at);
			const text = node instanceof Element ? node : node.parentElement;
			// Text that runs from the right ends at its left.
			const left =
				text && getComputedStyle(text).direction === 'rtl' ? leftOf(text, end) - 24 : end.right + 6;
			const frame = this.view.dom.parentElement?.closest('.dve-canvas')?.getBoundingClientRect();
			// Scrolled out of the document area, it must not float over the ribbon or status bar.
			button.hidden = Boolean(
				frame?.height && (end.bottom < frame.top || end.bottom > frame.bottom - 8),
			);
			button.style.left = `${Math.round(Math.max(0, Math.min(left, window.innerWidth - 24)))}px`;
			button.style.top = `${Math.round((end.top + end.bottom) / 2 - 9)}px`;
		} catch {
			button.hidden = true;
		}
	}

	destroy(): void {
		cancelAnimationFrame(this.frame);
		this.button?.remove();
		window.removeEventListener('scroll', this.place, true);
		window.removeEventListener('resize', this.place);
	}
}

export const repeatingItemButtonPlugin = (host: RepeatingItemButtonHost): Plugin =>
	new Plugin({ view: (view) => new RepeatingItemButton(view, host) });
