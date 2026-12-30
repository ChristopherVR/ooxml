import { reportSuiteError } from './errors.js';

/**
 * Small keyboard-accessible context menu, shared by tabs, library rows and the model menu. An item
 * with `checked` is a radio choice; `{ separator: true }` draws a rule.
 */
export function contextMenu(event, items) {
	event.preventDefault();
	document.querySelector('.workspace-context-menu')?.remove();
	const source =
		event.currentTarget instanceof HTMLElement ? event.currentTarget : document.activeElement;
	const show = () => showMenu(event, items, source);
	// Some engines dispatch contextmenu on the right-button press. Its matching
	// release would light-dismiss a popover opened outside the original target.
	if (event.type !== 'contextmenu' || !(event.buttons & 2)) return show();
	const pending = new AbortController();
	const cancel = () => pending.abort();
	const options = { signal: pending.signal, capture: true };
	window.addEventListener(
		'pointerup',
		(up) => {
			cancel();
			if (up.button === 2 && event.target.isConnected) show();
		},
		options,
	);
	for (const type of ['pointerdown', 'pointercancel', 'keydown'])
		window.addEventListener(type, cancel, options);
	window.addEventListener('blur', cancel, { signal: pending.signal });
}

function showMenu(event, items, source) {
	const menu = document.createElement('div');
	menu.className = 'workspace-context-menu';
	menu.setAttribute('popover', 'auto');
	menu.setAttribute('role', 'menu');
	for (const item of items) {
		if (item.separator) {
			menu.append(Object.assign(document.createElement('hr'), { role: 'separator' }));
			continue;
		}
		const button = document.createElement('button');
		button.type = 'button';
		button.setAttribute('role', item.checked === undefined ? 'menuitem' : 'menuitemradio');
		if (item.checked !== undefined) button.setAttribute('aria-checked', String(item.checked));
		button.textContent = item.label;
		button.disabled = !!item.disabled;
		button.onclick = () => {
			menu.hidePopover();
			Promise.resolve()
				.then(item.run)
				.catch(item.error ?? ((error) => reportSuiteError(error)));
		};
		menu.append(button);
	}
	const opener = event.target.closest('button') ?? document.activeElement;
	let tabbingOut = false;
	menu.addEventListener('toggle', (e) => {
		if (e.newState === 'closed') {
			menu.remove();
			// Light dismissal or the chosen command can already have focused another control.
			if (!tabbingOut && document.activeElement === document.body && source?.isConnected)
				source.focus({ preventScroll: true });
		}
	});
	menuArrowKeys(menu, () => {
		tabbingOut = true;
		menu.hidePopover();
		if (opener instanceof HTMLElement && opener.isConnected) opener.focus({ preventScroll: true });
	});
	document.body.append(menu);
	menu.showPopover();
	const anchor = event.target.getBoundingClientRect();
	const x = event.clientX || anchor.left,
		y = event.clientY || anchor.bottom;
	menu.style.left = `${Math.max(8, Math.min(x, innerWidth - menu.offsetWidth - 8))}px`;
	menu.style.top = `${Math.max(8, Math.min(y, innerHeight - menu.offsetHeight - 8))}px`;
	menu.querySelector('button:not(:disabled)')?.focus();
}

/** Arrows and initial letters move within the menu; Tab leaves using normal browser navigation. */
export function menuArrowKeys(menu, leaveByTab) {
	menu.addEventListener('keydown', (e) => {
		if (e.key === 'Tab' && !e.ctrlKey && !e.metaKey && !e.altKey) {
			leaveByTab();
			return;
		}
		const buttons = [...menu.querySelectorAll('button:not(:disabled)')];
		const index = buttons.indexOf(document.activeElement);
		if (['ArrowDown', 'ArrowUp', 'Home', 'End'].includes(e.key)) {
			e.preventDefault();
			buttons[
				e.key === 'Home'
					? 0
					: e.key === 'End'
						? buttons.length - 1
						: (index + (e.key === 'ArrowDown' ? 1 : -1) + buttons.length) % buttons.length
			]?.focus();
		} else if (!e.isComposing && !e.ctrlKey && !e.metaKey && !e.altKey && /^\p{L}$/u.test(e.key)) {
			const initial = e.key.toLowerCase();
			for (let offset = 1; offset <= buttons.length; offset++) {
				const button = buttons[(index + offset) % buttons.length];
				if (button.textContent.trimStart().toLowerCase().startsWith(initial)) {
					e.preventDefault();
					button.focus();
					break;
				}
			}
		}
	});
}
