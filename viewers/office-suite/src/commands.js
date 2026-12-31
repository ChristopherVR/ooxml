import { $, apps, badge, choose, notify, task } from './ui.js';
import { icon } from './icons.js';
import { blankNames } from './template-gallery.js';
import { isLocked } from './session-lock.js';

export function matching(commands, input) {
	const query = input.trim().toLowerCase();
	if (!query) return commands;
	const words = query.split(/\s+/u);
	const rank = ({ label }) => (label.toLowerCase().startsWith(query) ? 0 : 1);
	return commands
		.filter(({ label, keywords }) => {
			const text = (label + ' ' + keywords).toLowerCase();
			return words.every((word) => text.includes(word));
		})
		.sort((a, b) => rank(a) - rank(b));
}

export function readyEditor(session) {
	return Boolean(
		session?.editor &&
		!session.node.hidden &&
		!session.loading &&
		!session.incomplete &&
		!session.preview &&
		!session.object &&
		!isLocked(session.node),
	);
}

export function sameContext(before, after) {
	return (
		before.view === after.view &&
		before.session === after.session &&
		before.project === after.project &&
		before.kind === after.kind
	);
}

function available(
	{ open, search, create },
	{ view, session, project, kind, chatOpen, chatEnabled, versions },
) {
	const items = [];
	const add = (id, label, symbol, run, keywords = '', hint = '') =>
		items.push({ id, label, symbol, run, keywords, hint });
	const enabled = (button) =>
		button && !button.matches(':disabled, [aria-disabled="true"], [hidden]');
	// File actions can live in More. Check their real controls, including disabled state.
	const action = (selector, label, symbol, keywords, hint) => {
		const button = document.querySelector(selector);
		if (!enabled(button)) return;
		add(selector, label, icon(symbol), () => button.click(), keywords, hint);
	};

	if (view === 'editor' && readyEditor(session)) {
		if (!session.cloudReadOnly) {
			action('#save', 'Save', 'device', 'file document', 'Ctrl+S');
			action('#save-as', 'Save as…', 'device', 'file disk');
			action('#rename', 'Rename', 'edit', 'file name');
		}
		action('#download', 'Download a copy', 'download', 'export file');
		if (versions) action('#versions', 'Version history', 'history', 'versions');
		action(
			'#layout-toggle',
			$('layout-toggle').getAttribute('aria-label'),
			'ribbon',
			'layout view',
		);
		if (document.body.dataset.layout === 'simple') {
			const focus = document.body.dataset.focus === 'true';
			action(
				'#focus-toggle',
				focus ? 'Leave focus mode' : 'Focus on the document',
				focus ? 'collapse' : 'expand',
				'view workspace',
			);
		}
	}
	const product = document.body.dataset.product;
	if (product !== 'teams') {
		if (enabled($(project ? 'project-create' : 'upload')) && !$('file-input').disabled)
			add(
				'open',
				project ? 'Import a file to project' : 'Open file',
				icon('open'),
				open,
				'upload import open',
			);
		action(
			project ? '#project-create' : '#rail [data-templates]',
			'Browse templates',
			'templates',
			'create starter',
		);
		for (const app of apps) {
			if (kind && kind !== app.id) continue;
			if (!enabled(document.querySelector(`#quick-create [data-create="${app.id}"]`))) continue;
			if (project && !enabled($('project-create'))) continue;
			const label = 'New ' + blankNames[app.id].toLowerCase() + (project ? ' in project' : '');
			add(
				app.id,
				label,
				badge(app.id),
				() => create(app.id),
				'create blank ' + app.name + ' ' + app.id,
			);
		}
	}
	if (
		enabled($('search')) &&
		($('search').getClientRects().length ||
			(enabled($('mobile-search-toggle')) && $('mobile-search-toggle').getClientRects().length))
	)
		add('search', 'Search files', icon('search'), search, 'find documents');
	action('#rail [data-home]', 'Home', 'home', 'workspace start');
	if (!product) {
		action('#rail [data-library="project"]', 'Projects', 'projects', 'browse manage');
		if (chatEnabled && view !== 'chat')
			action('#rail [data-chat]', chatOpen ? 'Open chat' : 'New chat', 'spark', 'assistant');
	}
	// Home and Chat have the assistant on the page already.
	if (chatEnabled && view !== 'home' && view !== 'chat')
		action(
			'#assistant-toggle',
			$('assistant').hidden ? 'Assistant' : 'Close the assistant',
			'spark',
			'ask ai help',
		);
	if ($('tab-switcher').getClientRects().length)
		action('#tab-switcher', 'Switch tabs', 'tiles', 'open documents');
	return items;
}

export function findCommand(deps) {
	let context = deps.context();
	let commands = available(deps, context);
	const panel = document.createElement('div');
	panel.className = 'command-search open-tabs';
	panel.innerHTML = `<input type="text" role="combobox" aria-label="Search commands" autocomplete="off"
		aria-controls="command-list" aria-autocomplete="list" aria-expanded="true"
		placeholder="Search by action or app" autofocus>
		<div id="command-list" class="open-tab-list" role="listbox" aria-label="Commands"></div>
		<p role="status" hidden>No matching commands</p>
		<div class="command-hint"><span></span><span>↑ ↓ to move · Enter to run</span></div>`;
	const input = panel.querySelector('input');
	const list = panel.querySelector('[role="listbox"]');
	const empty = panel.querySelector('[role="status"]');
	const current = panel.querySelector('.command-hint span');
	let filtered = commands;
	let selected = -1;
	let chosen;
	const dialog = choose('Find a command', panel);
	// Wait for the shared dialog to finish closing before another action reuses it.
	const visible = () => dialog.open && panel.isConnected;
	function closed() {
		if (visible()) return;
		dialog.removeEventListener('close', closed);
		panel.remove();
		if (!chosen || dialog.open) return;
		task(() => {
			const now = deps.context();
			const live =
				sameContext(context, now) &&
				available(deps, now).find((item) => item.id === chosen.id && item.label === chosen.label);
			if (!live) return notify('That command is no longer available.');
			return live.run();
		});
	}
	dialog.addEventListener('close', closed);

	function select(index) {
		list.children[selected]?.setAttribute('aria-selected', 'false');
		selected = index;
		const option = list.children[index];
		if (!option) return input.removeAttribute('aria-activedescendant');
		option.setAttribute('aria-selected', 'true');
		input.setAttribute('aria-activedescendant', option.id);
		option.scrollIntoView({ block: 'nearest' });
	}
	function run(item) {
		chosen = item;
		dialog.close();
	}
	function render(keep) {
		filtered = matching(commands, input.value);
		list.replaceChildren(
			...filtered.map((item, i) => {
				const button = document.createElement('button');
				button.type = 'button';
				button.id = 'command-' + i;
				button.tabIndex = -1;
				button.setAttribute('role', 'option');
				button.setAttribute('aria-selected', 'false');
				button.innerHTML = item.symbol;
				button.append(item.label);
				if (item.hint) {
					const hint = document.createElement('small');
					hint.setAttribute('aria-hidden', 'true');
					hint.textContent = item.hint;
					button.append(hint);
				}
				button.onclick = () => run(item);
				return button;
			}),
		);
		empty.hidden = !!filtered.length;
		list.hidden = !filtered.length;
		const destination =
			context.session?.doc.name ?? (context.project ? $('home-title').textContent : '');
		current.title = destination;
		current.textContent =
			destination ||
			(filtered.length ? filtered.length + (filtered.length === 1 ? ' command' : ' commands') : '');
		input.setAttribute('aria-expanded', String(!!filtered.length));
		list.scrollTop = 0;
		select(
			keep
				? filtered.findIndex((item) => item.id === keep)
				: input.value.trim() && filtered.length
					? 0
					: -1,
		);
	}
	input.oninput = () => render();
	input.onkeydown = (event) => {
		if (event.isComposing || event.altKey || event.ctrlKey || event.metaKey || !filtered.length)
			return;
		if (event.key === 'Enter') {
			event.preventDefault();
			if (selected >= 0) run(filtered[selected]);
		} else if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
			event.preventDefault();
			const delta = event.key === 'ArrowDown' ? 1 : -1;
			const index = selected < 0 && delta < 0 ? 0 : selected;
			select((index + delta + filtered.length) % filtered.length);
		}
	};
	render();
	input.focus();
	deps.afterOpen((session) => {
		if (!visible() || !session) return;
		const now = deps.context();
		if (!sameContext({ ...context, session: context.session ?? session }, now)) return;
		context = now;
		commands = available(deps, context);
		render(filtered[selected]?.id);
	});
}
