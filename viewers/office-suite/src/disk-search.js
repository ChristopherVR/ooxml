import { $, escape, task, notify } from './ui.js';
import { product } from './product.js';
import { desktop, forgetSnapshot, chooseFolder, locationRecords } from './disk-access.js';
const officeKind = (name) => /\.(docx|xlsx|pptx|vsdx)$/i.exec(name)?.[1].toLowerCase();
export function mountDiskSearch({ store, open, refresh, links }) {
	let folders = [],
		controller,
		results = [],
		lastFilter = '',
		loadingFolders,
		loadedFolders = false;
	const panel = $('disk-search'),
		menu = $('storage-menu');
	const pendingLinks = new Map();
	const opening = new Set();
	function cancel() {
		controller?.abort();
		panel.removeAttribute('aria-busy');
	}
	function showFolderError(message = '') {
		const feedback = menu.querySelector('.storage-folder-error');
		if (feedback) feedback.textContent = menu.matches(':popover-open') ? message : '';
		if (message && (!feedback || !menu.matches(':popover-open'))) notify(new Error(message));
	}
	async function connect(replaceId) {
		showFolderError();
		let folder;
		try {
			folder = await chooseFolder();
		} catch (error) {
			if (error?.name !== 'AbortError')
				showFolderError('Could not connect the folder. Choose it again and allow access.');
			return;
		}
		if (!folder) return;
		const replacing = typeof replaceId === 'string' ? replaceId : undefined;
		let previous;
		try {
			const { replaceFolderConnection, savedFolderConnection } = await import('./disk-connect.js');
			folder = await savedFolderConnection(folder);
			previous = replacing !== folder.id ? replacing : undefined;
			if (previous) await replaceFolderConnection(previous, folder);
			else if (folder.type !== 'snapshot') await locationRecords('folders', 'put', folder);
		} catch {
			if (folder.type === 'snapshot') forgetSnapshot(folder.id);
			// The picker already returned: an aborted lookup or write is not a cancellation.
			showFolderError(
				replacing
					? 'Could not save the folder connection. Your previous connection is unchanged. Try reconnecting again.'
					: 'Could not save the folder connection. Try connecting again.',
			);
			return;
		}
		if (previous) forgetSnapshot(previous);
		folders = folders.filter((f) => f.id !== previous && f.id !== folder.id);
		folders.push(folder);
		renderStorage();
		search(lastFilter);
	}
	async function restoreFolders() {
		if (loadedFolders) return true;
		loadingFolders ??= locationRecords('folders', 'getAll')
			.then((saved) => {
				const known = new Set(folders.map((folder) => folder.id));
				folders = [...saved.filter((folder) => !known.has(folder.id)), ...folders];
				loadedFolders = true;
				const refreshFocused = document.activeElement?.matches('[data-refresh-folders]');
				renderStorage();
				if (refreshFocused) menu.querySelector('[data-refresh-folders]').focus();
				return true;
			})
			.catch(() => {
				showFolderError('Could not load saved folders. Refresh folder search to try again.');
				return false;
			})
			.finally(() => {
				loadingFolders = undefined;
			});
		return loadingFolders;
	}
	function refreshFolders() {
		showFolderError();
		return task(async () => {
			if (await restoreFolders()) await search(lastFilter);
		});
	}
	function renderStorage() {
		menu.innerHTML = `<div class="storage-menu-heading"><h2>Storage & folders</h2><p>Your app library stores editable copies. Connect folders to find files on disk by name.</p></div><button data-connect-folder>Connect folder…</button><button data-refresh-folders>Refresh folder search</button><p class="storage-folder-error" role="alert"></p><div class="connected-folders">${folders.map((f) => `<div><strong>${escape(f.name)}</strong><small>${f.type === 'native' ? 'Desktop folder' : f.type === 'snapshot' ? 'Selected files, this session only' : 'Connected folder'}</small><button data-reconnect="${escape(f.id)}">Reconnect</button><button data-disconnect="${escape(f.id)}">Disconnect</button></div>`).join('') || (loadedFolders ? '<p>No folders connected.</p>' : '<p>Saved folders have not loaded yet.</p>')}</div><p class="storage-note">${desktop ? 'Files are searched only inside folders you choose.' : window.showDirectoryPicker ? 'Your browser may ask to renew folder access after reopening.' : 'This browser can search a selected folder snapshot. Select it again to refresh; access ends when this page closes.'}</p>`;
		menu.querySelector('[data-connect-folder]').onclick = connect;
		menu.querySelector('[data-refresh-folders]').onclick = refreshFolders;
		menu.querySelectorAll('[data-disconnect]').forEach(
			(b) =>
				(b.onclick = () =>
					task(async () => {
						showFolderError();
						try {
							await locationRecords('folders', 'delete', b.dataset.disconnect);
						} catch {
							showFolderError(
								'Could not disconnect the folder. It is still connected. Try disconnecting again.',
							);
							return;
						}
						forgetSnapshot(b.dataset.disconnect);
						folders = folders.filter((f) => f.id !== b.dataset.disconnect);
						renderStorage();
						search(lastFilter);
					})),
		);
		menu.querySelectorAll('[data-reconnect]').forEach(
			(b) =>
				(b.onclick = async () => {
					const folder = folders.find((f) => f.id === b.dataset.reconnect);
					showFolderError();
					try {
						if (folder.handle) {
							if ((await folder.handle.requestPermission({ mode: 'read' })) !== 'granted') {
								showFolderError(
									'Folder access was not granted. Select Reconnect and allow read access.',
								);
								return;
							}
							search(lastFilter);
						} else await connect(folder.id);
					} catch (error) {
						if (error?.name !== 'AbortError')
							showFolderError('Could not reconnect the folder. Try reconnecting again.');
					}
				}),
		);
	}
	async function search(filter = '') {
		cancel();
		lastFilter = filter;
		// These collections contain only explicit references to files in this profile.
		if (filter === 'project' || filter === 'favourites') {
			panel.hidden = true;
			panel.replaceChildren();
			return;
		}
		const signal = (controller = new AbortController()).signal;
		const query = $('search').value.trim().toLowerCase();
		panel.hidden = !query && !folders.length;
		if (panel.hidden) return;
		panel.setAttribute('aria-busy', 'true');
		panel.innerHTML = '<p class="search-progress">Searching connected folders…</p>';
		const found = [],
			issues = [];
		try {
			for (const folder of folders) {
				delete folder.warning;
				try {
					const { entries } = await import('./disk-scan.js');
					for await (const entry of entries(folder, signal)) {
						signal.throwIfAborted();
						const kind = officeKind(entry.name);
						if (
							entry.path.toLowerCase().includes(query) &&
							(!product || product === 'teams' || kind === product) &&
							(!['docx', 'xlsx', 'pptx', 'vsdx'].includes(filter) || kind === filter)
						)
							found.push({ ...entry, folderName: folder.name });
					}
					if (folder.warning) issues.push(`${folder.name}: ${folder.warning}`);
				} catch (error) {
					if (signal.aborted) return;
					issues.push(
						`${folder.name}: ${error?.name === 'NotAllowedError' ? 'Reconnect this folder to renew access.' : 'Could not search this folder. Refresh the search or reconnect the folder.'}`,
					);
				}
			}
			signal.throwIfAborted();
			results = found.slice(0, 100);
			panel.innerHTML = `<div class="disk-results-heading"><h3>Connected folders</h3><span>${found.length} matches${found.length > 100 ? ' (first 100 shown)' : ''}</span><button data-connect-folder>Connect folder…</button></div>${issues.map((message) => `<p class="search-issue">${escape(message)} <button data-storage>Manage folders</button></p>`).join('')}${!folders.length ? '<p>Connect a folder to include files on disk in your search.</p>' : ''}<ul>${results.map((entry, i) => `<li><button data-disk-open="${i}"><strong>${escape(entry.name)}</strong><small>${escape(entry.folderName + '/' + entry.path)}</small></button><button data-disk-location="${i}" aria-label="File location: ${escape(entry.name)}">Location</button></li>`).join('')}</ul>`;
			panel.querySelector('[data-connect-folder]').onclick = connect;
		} catch (error) {
			if (!signal.aborted) notify(error);
		} finally {
			if (!signal.aborted) panel.removeAttribute('aria-busy');
		}
	}
	const openFrom = () => import('./disk-open.js');
	const folderOf = (entry) => folders.find((f) => f.id === entry.folderId);
	panel.addEventListener('click', (event) => {
		const button = event.target.closest('[data-disk-open], [data-disk-location]');
		if (!button) return;
		const entry = results[Number(button.dataset.diskOpen ?? button.dataset.diskLocation)];
		if (!entry) return;
		if (button.hasAttribute('data-disk-location'))
			return task(async () => (await openFrom()).showLocation(entry, folderOf(entry), links));
		const key = JSON.stringify([entry.folderId, entry.path]);
		if (opening.has(key)) return;
		opening.add(key);
		void task(async () =>
			(await openFrom()).openDiskEntry(entry, folderOf(entry), key, pendingLinks, {
				store,
				open,
				refresh,
				links,
			}),
		).finally(() => opening.delete(key));
	});
	document.addEventListener('click', (event) => {
		if (event.target.closest('[data-storage]')) menu.showPopover();
	});
	renderStorage();
	void refreshFolders();
	return {
		search,
		cancel,
		locate: async (id) => (await openFrom()).locate(id, folders, links),
	};
}
