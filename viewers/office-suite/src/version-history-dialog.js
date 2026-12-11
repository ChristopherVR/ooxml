import { $, choose, download, escape, notify, task } from './ui.js';

const when = (time) =>
	new Date(time).toLocaleString(undefined, { dateStyle: 'medium', timeStyle: 'short' });
const size = (bytes) => `${Math.max(1, Math.round(bytes.length / 1024))} KB`;

/** The version history dialog for one document, with restore and download. */
export async function openVersionHistory({ id, store, sessions, refresh, versions }) {
	const doc = await store.get(id);
	const list = await versions.list(id).catch((cause) => {
		throw new Error(
			'Office could not open version history on this device. Open Version history again to retry.',
			{ cause },
		);
	});
	const content = document.createElement('div');
	content.className = 'version-list';
	content.innerHTML =
		`<p>Earlier versions of <strong>${escape(doc.name)}</strong> kept on this device. Restoring keeps the current version too, so you can always go back.</p>` +
		(list.length
			? `<ol>${list
					.map(
						(v) =>
							`<li><span><strong>${escape(when(v.modified))}</strong><small>Replaced by: ${escape(v.reason)} · ${escape(when(v.created))} · ${size(v.bytes)}</small></span><button type="button" data-version-download="${v.id}">Download</button><button type="button" class="primary" data-version-restore="${v.id}">Restore</button></li>`,
					)
					.join('')}</ol>`
			: '<p class="version-empty">No earlier versions yet. One is kept each time this file is saved or changed by the assistant.</p>');
	const actionAlert = document.createElement('div');
	actionAlert.setAttribute('role', 'alert');
	content.prepend(actionAlert);
	const showing = () => $('dialog').open && content.isConnected;
	async function readVersion(id, action) {
		actionAlert.textContent = '';
		let selected;
		try {
			selected = await versions.get(id);
		} catch {
			if (showing())
				actionAlert.textContent = `Office could not read this version on this device. Try ${action} again.`;
			return;
		}
		if (!showing()) return;
		if (selected) return selected;
		// Another tab can prune the version while this history dialog is open.
		$('dialog').close();
		throw new Error(
			'This version is no longer available. Open Version history again to refresh the list.',
		);
	}
	let downloading = false;
	async function downloadVersion(id) {
		if (downloading) return;
		downloading = true;
		try {
			const v = await readVersion(id, 'Download');
			if (!v) return;
			try {
				download({
					name: v.name.replace(/(\.\w+)$/u, ` (${when(v.modified).replace(/[/:]/gu, '-')})$1`),
					bytes: v.bytes,
				});
			} catch (error) {
				if (error?.name !== 'AbortError' && showing())
					actionAlert.textContent =
						'The browser could not start downloading this version. Try Download again.';
			}
		} finally {
			downloading = false;
		}
	}
	let restoring = false;
	async function restoreVersion(versionId) {
		if (restoring) return;
		restoring = true;
		try {
			const v = await readVersion(versionId, 'Restore');
			if (!v) return;
			let next;
			try {
				const current = await sessions.save(id);
				next = {
					...current,
					bytes: v.bytes,
					revision: current.revision + 1,
					modified: Date.now(),
				};
				await store.commit(
					[{ document: next, expected: current.revision }],
					'Restored an earlier version',
				);
			} catch (cause) {
				if (cause?.name === 'AbortError') return;
				const message = 'Office could not restore this version. Try Restore again.';
				if (showing()) actionAlert.textContent = message;
				else throw new Error(message, { cause });
				return;
			}
			try {
				await sessions.reload(next);
				await refresh();
			} catch (cause) {
				throw new Error(
					'Office restored the version but could not refresh the workspace. Reopen the document.',
					{ cause },
				);
			} finally {
				if (showing()) $('dialog').close();
			}
			notify(`Restored the version from ${when(v.modified)}`);
		} finally {
			restoring = false;
		}
	}
	content.addEventListener('click', (event) => {
		const restore = event.target.closest('[data-version-restore]')?.dataset.versionRestore;
		const save = event.target.closest('[data-version-download]')?.dataset.versionDownload;
		if (save) task(() => downloadVersion(save));
		if (restore) task(() => restoreVersion(restore));
	});
	choose('Version history', content);
}
