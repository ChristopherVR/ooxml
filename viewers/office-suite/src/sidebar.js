/**
 * The workspace sidebar beside an open document. It is a rail of icons there, so the document gets
 * the width; Home, Chat and the library views show it in full (`shell-layout.js` decides). A button
 * at its foot expands it for the profile, and each icon shows its name on hover and focus.
 */
import { $ } from './ui.js';
import { icon } from './icons.js';
import { currentProfile } from './profile-state.js';

const key = () => `ooxml-suite-sidebar-${currentProfile().id}`;
function saved() {
	try {
		return localStorage.getItem(key()) === 'full';
	} catch {
		return false;
	}
}

/** `changed()` lays the shell out again after the user expands or collapses the sidebar. */
export function mountSidebar(changed) {
	const sidebar = $('rail').closest('.workspace-sidebar');
	const toggle = $('sidebar-toggle');
	const switcher = sidebar.querySelector('.workspace-switch');
	const switchTitle = switcher.title;
	let open = saved();
	let rail;
	$('storage-toggle').insertAdjacentHTML('beforeend', icon('device'));
	const tip = mountTips(sidebar, (item) => {
		if (item === toggle) return rail ? 'Expand the sidebar' : 'Collapse the sidebar';
		if (!rail) return '';
		if (item === switcher) return `${switchTitle}: ${$('workspace-name').textContent}`;
		return (
			item.getAttribute('aria-label') ??
			[...item.querySelectorAll(':scope > :is(span:not([aria-hidden]), i)')]
				.map((label) => label.textContent)
				.join(' · ')
		);
	});
	toggle.onclick = () => {
		open = !open;
		try {
			localStorage.setItem(key(), open ? 'full' : 'rail');
		} catch {
			// A blocked or full store still lets this window expand the sidebar.
		}
		changed();
	};
	return {
		/** Whether this profile keeps the full sidebar beside a document. */
		open: () => open,
		apply(layout) {
			toggle.hidden = !layout.railToggle;
			if (rail === layout.rail) return;
			const first = rail === undefined;
			rail = layout.rail;
			tip.hide();
			document.body.dataset.sidebar = rail ? 'rail' : 'full';
			toggle.setAttribute('aria-expanded', String(!rail));
			toggle.innerHTML = icon(rail ? 'sidebarOpen' : 'sidebarClose');
			// The native tooltip would show beside the rail's own.
			switcher.title = rail ? '' : switchTitle;
			// Ribbons and grids watch their own size; the layers that only follow the window's
			// size (galleries, crop handles, page positions) are told once the width has changed.
			if (!first) requestAnimationFrame(() => window.dispatchEvent(new Event('resize')));
		},
	};
}

/**
 * One tooltip for the sidebar's icons: after a moment under a mouse, at once with keyboard focus.
 * Escape dismisses it, and the pointer can move onto it (WCAG 1.4.13). It repeats the button's
 * accessible name, so assistive technology skips it.
 */
function mountTips(sidebar, label) {
	const tip = document.createElement('div');
	tip.className = 'sidebar-tip';
	tip.setAttribute('aria-hidden', 'true');
	tip.hidden = true;
	sidebar.append(tip);
	let timer;
	const hide = () => {
		clearTimeout(timer);
		tip.hidden = true;
	};
	const show = (item) => {
		const text = label(item);
		if (!text || !item.isConnected) return hide();
		tip.textContent = text;
		tip.hidden = false;
		const box = item.getBoundingClientRect();
		tip.style.top = `${Math.round(box.top + box.height / 2)}px`;
		tip.style.left = `${Math.round(sidebar.getBoundingClientRect().right)}px`;
	};
	const itemOf = (target) => (target instanceof Element ? target.closest('button, a') : null);
	sidebar.addEventListener('pointerover', (event) => {
		if (event.pointerType === 'touch' || tip.contains(event.target)) return;
		const item = itemOf(event.target);
		clearTimeout(timer);
		if (!item) hide();
		else if (tip.hidden) timer = setTimeout(show, 350, item);
		else show(item);
	});
	sidebar.addEventListener('pointerleave', hide);
	sidebar.addEventListener('focusin', (event) => {
		const item = itemOf(event.target);
		if (item?.matches(':focus-visible')) show(item);
	});
	sidebar.addEventListener('focusout', hide);
	sidebar.addEventListener('click', hide);
	$('rail').addEventListener('scroll', hide, { passive: true });
	document.addEventListener('keydown', (event) => {
		if (event.key === 'Escape') hide();
	});
	return { hide };
}
