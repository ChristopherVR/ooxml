import { $, escape, task, notify, choose, download } from './ui.js';
import { product } from './product.js';
import {
	desktop,
	native,
	forgetSnapshot,
	chooseFolder,
	savedFolderConnection,
	entries,
	readEntry,
	locationRecords,
	replaceFolderConnection,
} from './disk-access.js';
const officeKind = (name) => /\.(docx|xlsx|pptx|vsdx)$/i.exec(name)?.[1].toLowerCase();
export function mountDiskSearch({ store, open, refresh }) {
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
	async function location(source) {
		const folder = folders.find((f) => f.id === source.folderId);
		const content = document.createElement('div');
		content.innerHTML = `<p class="file-location">${escape(source.folderName + '/' + source.path)}</p><p>Editing saves the workspace copy. Use Download to export your changes.</p>`;
		if (folder?.type === 'native') {
			const button = document.createElement('button');
			button.textContent = navigator.userAgent.includes('Mac')
				? 'Show in Finder'
				: 'Show in Explorer';
			button.onclick = () =>
				task(() => native('disk_reveal', { root: folder.root, path: source.path }));
			content.append(button);
		} else
			content.insertAdjacentHTML(
				'beforeend',
				'<p>This browser does not expose an absolute disk path or a reveal-in-file-manager action.</p>',
			);
		choose('File location', content);
	}
	async function locate(id) {
		let source;
		try {
			source = await locationRecords('sources', 'get', id);
		} catch (cause) {
			throw new Error('Could not look up the file location. Choose File location to try again.', {
				cause,
			});
		}
		if (source) return location(source);
		const content = document.createElement('p');
		content.textContent =
			'This copy is in app storage for the current local workspace. Files imported with a file picker do not expose their original disk location. Connect the containing folder to search it, or download a copy.';
		choose('File location', content);
	}
	async function openDiskEntry(entry, key) {
		const folder = folders.find((f) => f.id === entry.folderId);
		const file = await readEntry(folder, entry);
		if (!officeKind(file.name)) {
			download(file);
			return;
		}
		// After selection, an aborted workspace operation isn't a cancelled folder picker.
		let linked, doc;
		try {
			const sources = await locationRecords('sources', 'getAll');
			const docs = await store.listInfo();
			const exists = (id) => docs.some((candidate) => candidate.id === id);
			linked = sources.find(
				(s) => s.folderId === entry.folderId && s.path === entry.path && exists(s.id),
			);
			const pending = pendingLinks.get(key);
			const previousId = linked?.id ?? (exists(pending) ? pending : undefined);
			if (previousId) doc = await store.get(previousId);
		} catch (cause) {
			throw new Error('Could not look up the workspace copy. Select the file again to retry.', {
				cause,
			});
		}
		if (!doc) {
			try {
				doc = await store.create(file.name, file.bytes);
			} catch (cause) {
				throw new Error('Could not save a workspace copy. Select the file again to retry.', {
					cause,
				});
			}
		}
		let linkFailed = false;
		if (!linked) {
			try {
				await locationRecords('sources', 'put', {
					id: doc.id,
					folderId: entry.folderId,
					folderName: folder.name,
					path: entry.path,
				});
			} catch {
				// The workspace copy is already committed. Reuse it if the source link is retried.
				pendingLinks.set(key, doc.id);
				linkFailed = true;
			}
		}
		if (!linkFailed) pendingLinks.delete(key);
		await open(doc.id, undefined, { focus: true });
		let homeStale = false;
		try {
			await refresh();
		} catch {
			homeStale = true;
		}
		if (linkFailed || homeStale) {
			const outcome = linkFailed
				? 'The workspace copy is open, but Office could not save its link to the original folder.'
				: 'The file is open, but the Home list did not refresh.';
			const recovery = homeStale
				? ' Save any open edits before reloading Office.'
				: ' You can open the copy from Home.';
			notify(new Error(outcome + recovery));
		}
	}
	panel.addEventListener('click', (event) => {
		const button = event.target.closest('[data-disk-open], [data-disk-location]');
		if (!button) return;
		const entry = results[Number(button.dataset.diskOpen ?? button.dataset.diskLocation)];
		if (!entry) return;
		if (button.hasAttribute('data-disk-location')) return task(() => location(entry));
		const key = JSON.stringify([entry.folderId, entry.path]);
		if (opening.has(key)) return;
		opening.add(key);
		void task(() => openDiskEntry(entry, key)).finally(() => opening.delete(key));
	});
	document.addEventListener('click', (event) => {
		if (event.target.closest('[data-storage]')) menu.showPopover();
	});
	renderStorage();
	void refreshFolders();
	return { search, cancel, locate };
}
