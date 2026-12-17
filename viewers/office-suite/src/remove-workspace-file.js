import { $, task, notify, choose, escape } from './ui.js';
import { reportSuiteError } from './errors.js';

async function removeCopy(id, { store, sessions }) {
	const all = await store.listInfo();
	const ids = new Set([id]);
	let count = 0;
	while (count !== ids.size) {
		count = ids.size;
		for (const doc of all) if (doc.parent && ids.has(doc.parent.id)) ids.add(doc.id);
	}
	const unlock = sessions.lock([...ids]);
	try {
		// Dirty embedded documents save first, so their parent snapshots contain the edits.
		for (const child of [...ids].reverse()) await sessions.save(child);
		const current = await store.get(id);
		return { ids, removed: await store.remove(id, current.revision) };
	} finally {
		unlock();
	}
}
export async function removeWorkspaceFile(id, { store, sessions, refresh, active, home }) {
	let doc;
	try {
		doc = await store.get(id);
	} catch (cause) {
		throw new Error('Office could not open file removal. Try Remove from workspace again.', {
			cause,
		});
	}
	const content = document.createElement('div');
	content.innerHTML = `<p>Remove <strong>${escape(doc.name)}</strong> from this workspace? The original file on disk is kept. Workspace links to this copy will stop opening until you undo removal.</p><p role="alert"></p><button class="primary" data-confirm-remove>Remove from workspace</button><button data-cancel-remove>Cancel</button>`;
	const feedback = content.querySelector('[role="alert"]');
	const dialog = choose('Remove file', content);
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
					result = await removeCopy(id, { store, sessions });
				} catch (cause) {
					const message =
						'Office could not remove the file from this workspace. Try Remove from workspace again.';
					// A failed storage transaction is not the user canceling this dialog.
					if (!dialog.open || !content.isConnected) throw new Error(message, { cause });
					feedback.textContent = message;
					return;
				}
				const { ids, removed } = result;
				for (const child of ids) sessions.close(child);
				if (ids.has(active())) home();
				if (dialog.open && content.isConnected) dialog.close();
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
