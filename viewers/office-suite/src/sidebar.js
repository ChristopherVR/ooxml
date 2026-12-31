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
	const label = (item) => {
		if (item === toggle) return rail ? 'Expand the sidebar' : 'Collapse the sidebar';
		if (!rail) return '';
		if (item === switcher) return `${switchTitle}: ${$('workspace-name').textContent}`;
		return (
			item.getAttribute('aria-label') ??
			[...item.querySelectorAll(':scope > :is(span:not([aria-hidden]), i)')]
				.map((label) => label.textContent)
				.join(' · ')
		);
	};
	let tip;
	/** Only a document has the rail and the toggle, so Home does not download their tooltips. */
	const loadTips = () =>
		(tip ??= import('./sidebar-tips.js').then(
			({ mountTips }) => mountTips(sidebar, label),
			// The names are in the full sidebar as well.
			() => undefined,
		));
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
			if (layout.rail || layout.railToggle) void loadTips();
			if (rail === layout.rail) return;
			const first = rail === undefined;
			rail = layout.rail;
			void tip?.then((shown) => shown?.hide());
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
