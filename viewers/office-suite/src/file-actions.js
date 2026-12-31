import { showVersions } from './versions.js';
import { $, task, notify, download } from './ui.js';
import { contextMenu } from './context-menu.js';
export function mountFileActions({
	store,
	sessions,
	tabs,
	disk,
	nameFile,
	listedFile,
	fromList,
	preview,
	refresh,
	closeTeams,
	active,
	activate,
	home,
	focusAfterClose,
	locate,
}) {
	let closing = false;
	async function closeTabs(ids, keyboardTarget = null) {
		if (closing) return;
		closing = true;
		const ordered = tabs.ids;
		const unlock = sessions.lock(ids);
		try {
			// A tab whose document could not be opened is gone already.
			for (const id of ids) await sessions.sessions.get(id)?.ready.catch(() => {});
			const incomplete = ids.filter((id) => sessions.sessions.get(id)?.incomplete);
			if (incomplete.length) {
				const { confirmCloseIncomplete } = await import('./incomplete-deck.js').catch((cause) => {
					throw new Error('Office could not ask about unsaved changes. The tabs stay open.', {
						cause,
					});
				});
				const names = incomplete.map((id) => sessions.sessions.get(id).doc.name);
				if (!(await confirmCloseIncomplete(names))) return;
			}
			// Save all targets before closing any: a failed save leaves the tabs available.
			// Closing keeps edits in the library; only the Save command writes a file on disk.
			const saved = [];
			for (const id of ids)
				if (sessions.sessions.has(id) && !incomplete.includes(id))
					saved.push(await sessions.save(id));
			const behind = await disk.behind(saved);
			const restoreFocus =
				keyboardTarget && document.activeElement?.dataset.close === keyboardTarget;
			// While saving, the user may have switched to another tab, Home or Chat.
			const current = active();
			for (const id of ids) tabs.close(id);
			if (ids.includes(current)) {
				const index = ordered.indexOf(current);
				const remaining = ordered.filter((id) => !ids.includes(id));
				const next = remaining[Math.min(index, remaining.length - 1)];
				if (next) await activate(next);
				else home();
			}
			if (restoreFocus) focusAfterClose(keyboardTarget);
			if (behind) notify(behind);
			await refresh().catch((cause) => {
				notify(
					new Error(
						'The tabs closed, but the Home list did not refresh. Save any other edits before reloading Office.',
						{ cause },
					),
				);
			});
		} finally {
			unlock();
			closing = false;
		}
	}
	// The shell mounts this menu on every route; load the destructive action only on selection.
	async function remove(id) {
		const { removeWorkspaceFile } = await import('./remove-workspace-file.js').catch((cause) => {
			throw new Error('Office could not open file removal. Reload the workspace and try again.', {
				cause,
			});
		});
		return removeWorkspaceFile(id, { store, sessions, refresh, active, home, disk });
	}
	function fileMenu(event, id, tab = false) {
		const ids = tabs.ids,
			index = ids.indexOf(id);
		const item = (label, run, disabled = false) => ({ label, run, disabled, error: notify });
		contextMenu(event, [
			...(tab
				? [
						item('Close', () => closeTabs([id])),
						item('Close others', () => closeTabs(ids.filter((key) => key !== id)), ids.length < 2),
						item(
							'Close tabs to the right',
							() => closeTabs(ids.slice(index + 1)),
							index === ids.length - 1,
						),
						item('Close all documents', () => closeTabs(ids)),
					]
				: []),
			item('Download a copy', async () =>
				download(await fromList(() => sessions.export(id, tab ? undefined : listedFile(id)))),
			),
			...(tab ? [] : [item('Preview saved file…', () => preview(id))]),
			item('Make a copy…', () => nameFile(id, true, tab ? undefined : listedFile(id))),
			item('Rename…', () => nameFile(id)),
			item('Version history', () => showVersions({ id, store, sessions, refresh })),
			item('File location', () => locate(id)),
			item('Remove from workspace…', () => remove(id)),
		]);
	}
	$('tabs').addEventListener('mousedown', (event) => {
		if (event.button === 1 && event.target.closest('.file-tab')) event.preventDefault();
	});
	$('tabs').addEventListener('auxclick', (event) => {
		if (event.button === 1 && event.target.closest('[data-teams]')) {
			event.preventDefault();
			closeTeams();
			return;
		}
		const tab = event.target.closest('.file-tab');
		if (event.button !== 1 || !tab) return;
		event.preventDefault();
		task(() => closeTabs([tab.querySelector('[data-open]').dataset.open]));
	});
	$('tabs').addEventListener('contextmenu', (event) => {
		if (event.target.closest('[data-teams]')) {
			contextMenu(event, [{ label: 'Close', run: closeTeams, error: notify }]);
			return;
		}
		const tab = event.target.closest('.file-tab');
		if (tab) fileMenu(event, tab.querySelector('[data-open]').dataset.open, true);
	});
	$('files').addEventListener('contextmenu', (event) => {
		const row = event.target.closest('tr');
		if (row) fileMenu(event, row.querySelector('[data-open]').dataset.open);
	});
	document.addEventListener('click', (event) => {
		const b = event.target.closest('[data-file-menu]');
		if (b) fileMenu(event, b.dataset.fileMenu);
	});
	return { closeTabs };
}
