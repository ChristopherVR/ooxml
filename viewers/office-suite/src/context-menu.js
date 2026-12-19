import { reportSuiteError } from './errors.js';

/**
 * Small keyboard-accessible context menu, shared by tabs, library rows and the model menu. An item
 * with `checked` is a radio choice; `{ separator: true }` draws a rule.
 */
export function contextMenu(event, items) {
	event.preventDefault();
	document.querySelector('.workspace-context-menu')?.remove();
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
	const source =
		event.currentTarget instanceof HTMLElement ? event.currentTarget : document.activeElement;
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

/** Arrows move inside the menu; Tab closes it without canceling normal browser focus movement. */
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
		}
	});
}
