import { $ } from './ui.js';
import { icon } from './icons.js';
import { shellLayout } from './shell-layout.js';
import { mountSidebar } from './sidebar.js';
import { menuArrowKeys } from './context-menu.js';
import { commandTrigger } from './command-trigger.js';

/**
 * Adapt the shell to phones: size it to the visible viewport (address bar, on-screen keyboard),
 * fold the chrome away in landscape and offer the document actions as one More menu.
 * `state()` supplies the current view, open tabs and library context. The returned
 * function re-applies the layout after the state changes.
 */
export function mountShell(state, commands) {
	let expanded = false;
	let drawerOpen = false;
	const launcher = $('launcher-toggle');
	const find = commandTrigger(launcher, commands);
	const rail = $('rail');
	const sidebar = rail.closest('.workspace-sidebar');
	const drawerPopovers = [$('workspace-menu'), $('storage-menu')];
	const launcherTarget = launcher.getAttribute('popovertarget');
	const toggle = $('chrome-toggle');
	toggle.innerHTML = icon('chevron');
	$('actions-more').innerHTML = icon('more');
	let lastHeight = -1;
	const measure = () => {
		const viewport = window.visualViewport;
		const height = Math.round(viewport?.height ?? window.innerHeight);
		if (height !== lastHeight) {
			lastHeight = height;
			document.documentElement.style.setProperty('--app-h', `${height}px`);
		}
		return { width: Math.round(viewport?.width ?? window.innerWidth), height };
	};
	const setData = (node, key, value) => {
		if (node.dataset[key] !== value) node.dataset[key] = value;
	};
	const sidebarView = mountSidebar(() => apply());
	const apply = () => {
		const layout = shellLayout({
			...measure(),
			...state(),
			expanded,
			sidebarOpen: sidebarView.open(),
			standalone: 'product' in document.body.dataset,
		});
		if (!layout.drawer) drawerOpen = false;
		const menu = layout.drawer ? rail : $('app-launcher');
		if (find.parentNode !== menu)
			menu.querySelector(layout.drawer ? '[data-home]' : '.launcher-heading').after(find);
		// The grid button opens the app launcher popover, or the rail drawer when the rail is one.
		if (layout.drawer) {
			if (launcher.hasAttribute('popovertarget')) {
				// A viewport change can leave the desktop popup open over the phone drawer.
				const popup = document.getElementById(launcherTarget);
				if (popup?.matches(':popover-open')) popup.hidePopover();
				launcher.removeAttribute('popovertarget');
			}
		} else if (launcherTarget && launcher.getAttribute('popovertarget') !== launcherTarget) {
			// The native popover invoker supplies expanded state again on desktop.
			launcher.removeAttribute('aria-expanded');
			launcher.setAttribute('popovertarget', launcherTarget);
		}
		const body = document.body;
		setData(body, 'narrow', String(layout.narrow));
		setData(body, 'drawer', String(layout.drawer));
		setData(body, 'drawerOpen', String(drawerOpen));
		sidebar.inert = layout.drawer && !drawerOpen;
		if (layout.drawer) launcher.setAttribute('aria-expanded', String(drawerOpen));
		sidebarView.apply(layout);
		setData(body, 'hideTabs', String(layout.hideTabs));
		setData(body, 'collapsible', String(layout.collapsible));
		setData(body, 'chrome', layout.collapsed ? 'collapsed' : 'full');
		const toggleExpanded = String(!layout.collapsed);
		if (toggle.getAttribute('aria-expanded') !== toggleExpanded)
			toggle.setAttribute('aria-expanded', toggleExpanded);
	};
	const setDrawer = (open, restoreFocus) => {
		drawerOpen = open;
		apply();
		if (drawerOpen) {
			const visible = [...rail.querySelectorAll('button:not(:disabled)')].filter(
				(button) =>
					button.getClientRects().length && getComputedStyle(button).visibility === 'visible',
			);
			const target = visible.find((button) => button.hasAttribute('data-home')) ?? visible[0];
			target?.focus({ preventScroll: true });
		} else if (restoreFocus) launcher.focus();
	};
	launcher.addEventListener('click', () => {
		if (document.body.dataset.drawer === 'true') setDrawer(!drawerOpen, true);
	});
	$('drawer-scrim').addEventListener('click', () => setDrawer(false, true));
	$('rail').addEventListener('click', (event) => {
		if (drawerOpen && event.target.closest('button')) setDrawer(false, true);
	});
	document.addEventListener('keydown', (event) => {
		if (event.key !== 'Escape' || !drawerOpen || event.defaultPrevented || event.isComposing)
			return;
		// Let the browser dismiss the topmost popover and restore its own invoker first.
		if (drawerPopovers.some((popup) => popup.matches(':popover-open'))) return;
		setDrawer(false, true);
	});
	document.addEventListener('focusin', ({ target }) => {
		if (!drawerOpen || sidebar.contains(target)) return;
		// Native popovers opened from sidebar controls are siblings, not descendants.
		if (drawerPopovers.some((popup) => popup.matches(':popover-open') && popup.contains(target)))
			return;
		setDrawer(false, false);
	});
	toggle.addEventListener('click', () => {
		expanded = !expanded;
		apply();
	});
	window.addEventListener('resize', apply);
	window.visualViewport?.addEventListener('resize', apply);
	mountMoreMenu();
	apply();
	requestAnimationFrame(() => requestAnimationFrame(() => (document.body.dataset.shellReady = '')));
	return apply;
}

function mountMoreMenu() {
	const menu = $('actions-menu');
	const more = $('actions-more');
	menuArrowKeys(menu, () => {
		menu.hidePopover();
		more.focus({ preventScroll: true });
	});
	// Escape or a choice hands focus back to the More button, as the other suite menus do.
	menu.addEventListener('toggle', (event) => {
		if (event.newState === 'closed' && menu.contains(document.activeElement))
			more.focus({ preventScroll: true });
	});
	menu.addEventListener('beforetoggle', (event) => {
		if (event.newState !== 'open') return;
		// Fold away individual commands, never commands from a hidden group.
		const items = [
			...document.querySelectorAll(
				'.document-commandbar [data-menu], [data-layout="simple"] .document-commandbar [data-fold]',
			),
			// The assistant's button is in the title bar, which focus mode hides.
			...document.querySelectorAll('[data-ai="on"] #assistant-toggle'),
		]
			.filter(
				(button) =>
					!button.hidden &&
					(button.id === 'assistant-toggle' || button.parentElement.getClientRects().length) &&
					!button.getClientRects().length,
			)
			.map((button) => {
				const item = document.createElement('button');
				item.type = 'button';
				item.setAttribute('role', 'menuitem');
				item.textContent =
					(button.ariaPressed === 'true' && button.title) || button.ariaLabel || button.textContent;
				item.disabled = button.disabled;
				item.addEventListener('click', () => {
					menu.hidePopover();
					button.click();
				});
				return item;
			});
		menu.replaceChildren(...items);
		const rect = more.getBoundingClientRect();
		const top = Math.round(rect.bottom + 4);
		menu.style.inset = `${top}px ${Math.max(8, Math.round(window.innerWidth - rect.right))}px auto auto`;
		menu.style.maxHeight = `calc(var(--app-h, 100dvh) - ${top + 8}px)`;
		const first = items.find((item) => !item.disabled);
		if (first) first.autofocus = true;
	});
}
