import { placePopupAt } from '../../ribbon/popup-placement';

/** A fixed-position popover hanging below a Home trigger; all open/close behaviour lives here. */
export interface HomePopup {
	readonly el: HTMLElement;
	readonly isOpen: boolean;
	/** The last activation inside the popup came from the keyboard (so focus should return). */
	readonly viaKeyboard: boolean;
	open(): void;
	close(focusTrigger?: boolean): void;
	toggle(): void;
	/** Re-measure after the content changed. */
	reposition(): void;
}

const FOCUSABLE =
	'button:not(:disabled), [role="menuitem"]:not(button, [aria-disabled="true"]), input';

function menuTargets(menu: HTMLElement): HTMLElement[] {
	return [...menu.querySelectorAll<HTMLElement>(FOCUSABLE)].filter(
		(item) => item.ownerDocument.defaultView?.getComputedStyle(item).display !== 'none',
	);
}

/**
 * `slot` wraps the trigger and owns the popup (so the popup stays inside the
 * customization-id wrapper); a press outside it, Escape, scrolling or a resize
 * closes or re-places the popup.
 */
export function createHomePopup(
	doc: Document,
	slot: HTMLElement,
	trigger: HTMLButtonElement,
	role: 'menu' | 'dialog',
	label: () => string,
	onChange: (open: boolean) => void,
): HomePopup {
	// Not a div: the editor-chrome layout CSS styles the buttons of a control's child divs.
	const el = doc.createElement('section');
	el.className = 'popup';
	el.hidden = true;
	let opened = false;
	let keyboard = false;
	el.addEventListener('click', (event) => (keyboard = event.detail === 0), true);

	const reposition = () => {
		if (!opened) {
			return;
		}
		placePopupAt(el, slot.getBoundingClientRect());
	};
	const scroll = (event: Event) => {
		if (!event.composedPath().includes(el)) reposition();
	};
	const outside = (event: Event) => {
		if (!event.composedPath().includes(slot)) {
			close(false);
		}
	};
	const key = (event: KeyboardEvent) => {
		if (event.key === 'Escape') {
			event.preventDefault();
			event.stopPropagation();
			close(true);
		} else if (event.key === 'Tab') {
			close(false);
		}
	};
	const listen = (on: boolean) => {
		const view = doc.defaultView;
		const method = on ? 'addEventListener' : 'removeEventListener';
		doc[method]('pointerdown', outside, true);
		doc[method]('keydown', key as EventListener, true);
		view?.[method]('resize', reposition);
		doc[method]('scroll', scroll, true);
	};
	function close(focusTrigger = false): void {
		if (!opened) {
			return;
		}
		opened = false;
		// Hiding the popup with focus inside would drop focus on the body, out of reach of a
		// binding's viewer-scoped keyboard listener (Delete after Select > Select All). A mouse
		// pick gives it back to the trigger as quietly as the click that opened the popup took it.
		const holdsFocus = el.contains(doc.activeElement);
		el.hidden = true;
		// The role only exists while open, so a closed popup never matches dialog queries.
		el.removeAttribute('role');
		trigger.setAttribute('aria-expanded', 'false');
		listen(false);
		if (focusTrigger) {
			trigger.focus();
		} else if (holdsFocus) {
			trigger.focus({ preventScroll: true, focusVisible: false } as FocusOptions);
		}
		onChange(false);
	}
	function open(): void {
		if (opened) {
			return;
		}
		opened = true;
		el.hidden = false;
		el.setAttribute('role', role);
		el.setAttribute('aria-label', label());
		trigger.setAttribute('aria-expanded', 'true');
		listen(true);
		onChange(true);
		reposition();
		// Focus goes into the popup however it opened, as in PowerPoint: a mouse-opened gallery
		// left on the ribbon tab would let ArrowDown fall through to the slides behind it.
		if (!el.contains(doc.activeElement)) {
			menuTargets(el)[0]?.focus({ preventScroll: true });
		}
	}
	// Roving focus inside the popup for the keyboard.
	el.addEventListener('keydown', (event) => {
		const items = menuTargets(el);
		const index = items.indexOf(doc.activeElement as HTMLElement);
		const move = (next: number) => {
			event.preventDefault();
			items[(next + items.length) % items.length]?.focus();
		};
		if (event.key === 'ArrowDown') {
			move(index + 1);
		} else if (event.key === 'ArrowUp') {
			move(index < 0 ? -1 : index - 1);
		} else if (event.key === 'Home') {
			move(0);
		} else if (event.key === 'End') {
			move(-1);
		}
		if (event.key === ' ' || event.key === 'Enter') {
			event.stopPropagation();
		}
	});
	trigger.addEventListener('keydown', (event) => {
		if (event.key === 'ArrowDown') {
			event.preventDefault();
			event.stopPropagation();
			open();
			menuTargets(el)[0]?.focus();
		}
	});
	slot.append(el);
	return {
		el,
		get isOpen() {
			return opened;
		},
		get viaKeyboard() {
			return keyboard;
		},
		open,
		close,
		toggle: () => (opened ? close(false) : open()),
		reposition,
	};
}
