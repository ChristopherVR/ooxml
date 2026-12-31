import { $, task, notify, choose, escape } from './ui.js';
import { reportSuiteError } from './errors.js';

export async function removeCopy(confirmed, { store, sessions }, stillOpen) {
	const { id } = confirmed;
	const all = await store.listInfo();
	if (all.find((doc) => doc.id === id)?.revision !== confirmed.revision)
		throw new Error('This file changed in another session.');
	const ids = new Set([id]);
	let count = 0;
	while (count !== ids.size) {
		count = ids.size;
		for (const doc of all) if (doc.parent && ids.has(doc.parent.id)) ids.add(doc.id);
	}
	const unlock = sessions.lock([...ids]);
	try {
		// Dirty embedded documents save first, so their parent snapshots contain the edits.
		for (const child of [...ids].reverse()) {
			if (!stillOpen()) return;
			const open = sessions.sessions.get(child);
			if (!open) continue;
			const saved = open.saved;
			await sessions.save(child);
			// Each local save advances every ancestor once. A clean editor can instead reload
			// a newer version. Never authorize deleting that version by reading it back here.
			if (open.saved > saved) confirmed.revision++;
		}
		if (!stillOpen()) return;
		return { ids, removed: await store.remove(id, confirmed.revision) };
	} finally {
		unlock();
	}
}
export async function removeWorkspaceFile(id, { store, sessions, refresh, active, home, disk }) {
	let doc;
	try {
		doc = await store.get(id);
	} catch (cause) {
		throw new Error('Office could not open file removal. Try Remove from workspace again.', {
			cause,
		});
	}
	if ($('dialog').open) return;
	const confirmed = { id, revision: doc.revision };
	const content = document.createElement('div');
	content.innerHTML = `<p>Remove <strong>${escape(doc.name)}</strong> from this workspace? The original file on disk is kept. Workspace links to this copy will stop opening until you undo removal.</p><p role="alert"></p><button class="primary" data-confirm-remove>Remove from workspace</button><button data-cancel-remove>Cancel</button>`;
	const feedback = content.querySelector('[role="alert"]');
	const dialog = choose('Remove file', content);
	const stillOpen = () => dialog.open && content.isConnected;
	let removing = false;
	content.querySelector('[data-cancel-remove]').onclick = () => dialog.close();
	content.querySelector('[data-confirm-remove]').onclick = () =>
		task(async () => {
			if (removing) return;
			removing = true;
			feedback.textContent = '';
			try {
				let result;
				try {
					result = await removeCopy(confirmed, { store, sessions }, stillOpen);
					if (!result) return;
				} catch (cause) {
					const message = /changed in another session/u.test(cause?.message)
						? 'This file changed. Cancel and reopen Remove from workspace to review it again.'
						: 'Office could not remove the file from this workspace. Try Remove from workspace again.';
					// A failed storage transaction is not the user canceling this dialog.
					if (!stillOpen()) throw new Error(message, { cause });
					feedback.textContent = message;
					return;
				}
				const { ids, removed } = result;
				for (const child of ids) sessions.close(child);
				if (ids.has(active())) home();
				// A leftover link is harmless: it is only followed for a document in the library.
				const restoreLinks = await disk?.forget([...ids]).catch(() => undefined);
				if (stillOpen()) dialog.close();
				notify(`${doc.name} removed. Original disk file kept.`);
				document.querySelector('.file-undo')?.remove();
				const undo = document.createElement('button');
				undo.className = 'file-undo';
				undo.textContent = 'Undo removal';
				let restoring = false;
				undo.onclick = () =>
					task(async () => {
						if (restoring) return;
						restoring = true;
						try {
							await store.commit(removed.map((document) => ({ document, expected: 0 })));
						} catch {
							restoring = false;
							reportSuiteError(
								undefined,
								'Could not restore the file to this workspace. Try Undo removal again.',
							);
							return;
						}
						undo.remove();
						await restoreLinks?.().catch(() => {});
						await refresh().catch(() =>
							reportSuiteError(
								undefined,
								'The file was restored, but the Home list did not refresh. Save any open edits before reloading Office.',
							),
						);
						notify('File restored');
					});
				$('status').after(undo);
				await refresh().catch(() =>
					reportSuiteError(
						undefined,
						'The file was removed, but the Home list did not refresh. Undo is still available. Save open edits before reloading Office.',
					),
				);
			} finally {
				removing = false;
			}
		});
}
