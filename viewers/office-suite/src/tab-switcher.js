import { choose, badge } from './ui.js';
import { icon } from './icons.js';

/** Link back to the real tab so a renamed, dirty or embedded document keeps its session. */
export function switchTabs(strip, sessions) {
	const panel = document.createElement('div');
	panel.className = 'open-tabs';
	panel.innerHTML = `<input type="search" autocomplete="off" aria-label="Search open tabs" placeholder="Search open tabs" autofocus />
		<div class="open-tab-list"></div><p role="status" hidden>No matching tabs</p>`;
	const search = panel.querySelector('input');
	const list = panel.querySelector('.open-tab-list');
	const empty = panel.querySelector('p');
	const dialog = choose('Switch tabs', panel);
	dialog.addEventListener('close', () => panel.remove(), { once: true });
	for (const tab of strip.querySelectorAll('[role="tab"]')) {
		const file = sessions.sessions.get(tab.dataset.open)?.doc;
		const button = document.createElement('button');
		button.type = 'button';
		const current = tab.getAttribute('aria-selected') === 'true';
		if (current) button.setAttribute('aria-current', 'true');
		button.innerHTML = file
			? badge(file.kind)
			: icon(
					tab.hasAttribute('data-home')
						? 'home'
						: tab.hasAttribute('data-chat')
							? 'spark'
							: 'people',
				);
		const label = document.createElement('span');
		label.className = 'open-tab-name';
		label.textContent = file?.name ?? tab.textContent;
		button.append(label);
		if (file && sessions.isDirty(file.id)) {
			const note = document.createElement('small');
			note.textContent = 'Unsaved';
			button.append(note);
		}
		button.onclick = () => {
			const target = document.getElementById(tab.id);
			dialog.close();
			if (!strip.contains(target)) return;
			target.focus({ preventScroll: true });
			target.click();
			(target.closest('.file-tab') ?? target).scrollIntoView({
				inline: 'nearest',
				block: 'nearest',
			});
		};
		list.append(button);
	}
	const choices = () => [...list.querySelectorAll('button:not([hidden])')];
	search.oninput = () => {
		const term = search.value.trim().toLowerCase();
		for (const option of list.children)
			option.hidden = !option
				.querySelector('.open-tab-name')
				.textContent.toLowerCase()
				.includes(term);
		empty.hidden = choices().length > 0;
	};
	panel.onkeydown = (event) => {
		if (event.isComposing || event.altKey || event.ctrlKey || event.metaKey) return;
		if (event.key === 'Enter' && event.target === search) {
			event.preventDefault();
			choices()[0]?.click();
		}
		if (event.key !== 'ArrowDown' && event.key !== 'ArrowUp') return;
		event.preventDefault();
		const items = [search, ...choices()];
		const next = items.indexOf(event.target) + (event.key === 'ArrowDown' ? 1 : -1);
		items[(next + items.length) % items.length].focus();
	};
	search.focus();
}
