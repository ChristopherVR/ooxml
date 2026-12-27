import { SuiteDocumentStore, suiteFileKind } from 'ooxml-ui/suite';
import { SuiteSessions } from './session.js';
import { showVersions, withVersions } from './versions.js';
import { assistantEnabled, currentPolicy, lastKnownEnabled, loadPolicy } from './ai/policy.js';
import { forgetRememberedKeys } from './ai/keys.js';
import { mountTabOrder } from './tabs.js';
import { blankDocument, preloadEditor, previewRefusal } from './editors.js';
import { mountTeams, shareDocument, localDocumentId } from './teams.js';
import { $, apps, badge, escape, notify, task, download, choose, tag, teamsApp } from './ui.js';
import { mountThemes } from './themes.js';
import { settings } from './settings.js';
import { mountProfile } from './profile.js';
import { documentDatabase } from './profile-state.js';
import { renderLibrary, setFavourite } from './home.js';
import { product, mountProduct, suiteBase } from './product.js';
import { mountFileActions } from './file-actions.js';
import { mountDiskSearch } from './disk-search.js';
import { mountPwa } from './pwa.js';
import { mountResources, mountStart } from './start.js';
import { mountShell } from './shell.js';
import { mountDocumentBar } from './document-bar.js';
import { icon } from './icons.js';
import { localAttachmentId, showAttachment } from './attachments.js';
import { mountOneDrive } from './onedrive.js';
import { reportSuiteError, suiteErrorMessage } from './errors.js';
import { cloudSaveLabel, cloudProviderLabel } from './cloud-files.js';

// Every write keeps the bytes it replaces as a version, unless the AI policy turns history off.
const store = withVersions(
	new SuiteDocumentStore(documentDatabase()),
	() => currentPolicy().features.versions,
);
let files = [],
	active = null,
	view = 'home',
	filter = '',
	teams,
	teamsTabOpen = false,
	chatTabOpen = false,
	chatPage,
	assistant;
const origins = new Map();
let disk;
const sessions = new SuiteSessions(store, $('editors'), renderTabs, async (command, id, detail) => {
	try {
		if (command === 'save') {
			await saveDocument(id);
		} else if (command === 'open') chooseOpen();
		else if (command === 'share') await share(id);
		// The tab closes as from its own button: the edits are saved in the profile first.
		else if (command === 'close') await fileActions.closeTabs([id]);
		else if (command === 'openMergedDocument' || command === 'openEmbeddedDocument') {
			const doc =
				command === 'openEmbeddedDocument' && /^visio\/embeddings\/[^/]+$/u.test(detail.path)
					? await openAttachment(id, detail)
					: await store.create(detail.fileName, detail.bytes);
			await open(doc.id, undefined, { focus: true });
			void refresh().catch(() =>
				reportSuiteError(
					undefined,
					'The file is open, but the Home list did not refresh. Save any open edits before reloading Office.',
				),
			);
		} else await create((await store.get(id)).kind, detail?.templateId);
	} catch (error) {
		reportSuiteError(error);
		throw error;
	}
});
const cloud = mountOneDrive({
	store,
	sessions,
	open,
	refresh,
	isActive: (id) => id === active,
	showView: () => {
		view = 'cloud';
		renderTabs();
		history.replaceState(null, '', '#/onedrive');
	},
});
sessions.remote = cloud;
function openLocalFilePicker() {
	try {
		$('file-input').click();
	} catch {
		// A synchronous launch failure is not a user closing an open picker.
		reportSuiteError(
			undefined,
			'The browser could not open the file picker. Try opening a file again.',
		);
	}
}

function chooseOpen() {
	if (!cloud.configured()) {
		openLocalFilePicker();
		return;
	}
	const content = document.createElement('div');
	content.className = 'cloud-recovery-actions';
	for (const [label, action] of [
		[
			'From this device',
			() => {
				$('dialog').close();
				openLocalFilePicker();
			},
		],
		[
			`From ${cloud.label}`,
			() => {
				$('dialog').close();
				void task(cloud.showFiles);
			},
		],
	]) {
		const button = document.createElement('button');
		button.textContent = label;
		button.onclick = action;
		content.append(button);
	}
	choose('Open a file', content);
}

async function refresh() {
	files = await store.listInfo();
	renderFiles();
	renderTabs();
}

async function saveDocument(id) {
	const doc = await sessions.save(id);
	await refresh().catch(() =>
		reportSuiteError(undefined, 'The file was saved, but the Home list did not refresh.'),
	);
	notify(cloudSaveLabel(doc));
}
/** The app the home page is about (a rail filter or a standalone product page), if any. */
function createKind() {
	return apps.find((a) => a.id === filter || a.id === product)?.id;
}
function renderFiles() {
	renderLibrary(files, filter);
	disk?.search(filter);
	const kind = createKind();
	$('create-new').hidden = product === 'teams';
	$('create-new').innerHTML =
		`${icon('add')}<span>${kind ? `New ${blankNames[kind].toLowerCase()}` : 'Create'}</span>`;
}
function chooseBlank() {
	const content = document.createElement('div');
	content.className = 'create-row';
	content.innerHTML = $('create-row').innerHTML;
	// The dialog offers the blank documents only; Teams and the file picker stay on the page.
	for (const button of content.querySelectorAll('button:not([data-create])')) button.remove();
	content.addEventListener('click', (event) => {
		if (event.target.closest('[data-create]')) $('dialog').close();
	});
	choose('Create something new', content);
}
let applyShell = () => {};
let renderDocumentBar = () => {};
let lastTabsHtml = '';
let lastSelectedTabId = '';
const incompleteState = 'Not saved: closing or reloading loses these edits';
function renderTabs() {
	if (document.body.dataset.view !== view) document.body.dataset.view = view;
	$('tabs').hidden = !teamsTabOpen && !chatTabOpen && !sessions.sessions.size;
	const selectedTabId =
		view === 'chat'
			? 'tab-chat'
			: view === 'teams'
				? 'tab-teams'
				: view === 'editor' && active
					? `tab-${active}`
					: 'tab-home';
	const tabsHtml =
		(chatTabOpen
			? `<button role="tab" id="tab-chat" aria-selected="false" data-chat>${icon('spark')}Chat</button>`
			: '') +
		`<button role="tab" id="tab-home" aria-selected="false" data-home>Home</button>` +
		(teamsTabOpen
			? `<button role="tab" id="tab-teams" aria-selected="false" aria-haspopup="menu" data-teams>Teams</button>`
			: '') +
		[...sessions.sessions.values()]
			.map(
				(s) =>
					`<span class="file-tab" draggable="true" data-tab="${s.doc.id}" title="${s.incomplete ? incompleteState : 'Drag to reorder, or onto a chat to attach it'}"><button role="tab" id="tab-${s.doc.id}" aria-selected="false" aria-haspopup="menu" data-open="${s.doc.id}">${badge(s.doc.kind)}<span class="tab-name">${escape(s.doc.name)}</span>${sessions.isDirty(s.doc.id) ? ' •' : ''}</button><button data-close="${s.doc.id}" aria-label="Close ${escape(s.doc.name)}">×</button></span>`,
			)
			.join('');
	let focusedTabId;
	if (tabsHtml !== lastTabsHtml) {
		lastTabsHtml = tabsHtml;
		lastSelectedTabId = '';
		const focused = document.activeElement;
		const focusedCloseId = focused?.dataset.close;
		if ($('tabs').contains(focused) && focused?.getAttribute('role') === 'tab')
			focusedTabId = focused.id;
		$('tabs').innerHTML = tabsHtml;
		if (focusedCloseId) {
			[...$('tabs').querySelectorAll('[data-close]')]
				.find((button) => button.dataset.close === focusedCloseId)
				?.focus();
		}
		// The tabs sit beside their close buttons, which a tablist may not contain, so the list owns them.
		$('tabs-list').setAttribute(
			'aria-owns',
			[...$('tabs').querySelectorAll('[role=tab]')].map((tab) => tab.id).join(' '),
		);
	}
	if (selectedTabId !== lastSelectedTabId) {
		if (lastSelectedTabId) {
			document.getElementById(lastSelectedTabId)?.setAttribute('aria-selected', 'false');
		}
		document.getElementById(selectedTabId)?.setAttribute('aria-selected', 'true');
		lastSelectedTabId = selectedTabId;
	}
	// Refreshing a dirty marker or name can replace a tab without closing it.
	if (focusedTabId) document.getElementById(focusedTabId)?.focus({ preventScroll: true });
	const activeSession = sessions.sessions.get(active);
	const activeDoc = activeSession?.doc;
	$('save').disabled = !activeSession || activeSession.cloudReadOnly;
	$('save-state').textContent = activeSession?.cloudReadOnly
		? `${cloudProviderLabel(activeDoc)}: read-only`
		: activeSession?.incomplete
			? incompleteState
			: cloudSaveLabel(activeDoc, active && sessions.isEdited(active), activeSession?.liveLabel);
	$('share').textContent = activeDoc?.cloud
		? `Share in ${cloudProviderLabel(activeDoc)}`
		: 'Share in Teams';
	for (const s of sessions.sessions.values()) {
		const hide = view !== 'editor' || s.doc.id !== active;
		// A hidden editor must not keep a full-screen layer (a Visio presentation) over the next tab.
		if (hide && !s.node.hidden && s.node.contains(document.fullscreenElement))
			void document
				.exitFullscreen?.()
				.catch((error) =>
					reportSuiteError(error, 'The app could not close full-screen mode. Press Escape.'),
				);
		s.node.hidden = hide;
	}
	$('home').hidden = view !== 'home';
	$('chat').hidden = view !== 'chat';
	$('cloud-view').hidden = view !== 'cloud';
	$('teams-host').hidden = view !== 'teams';
	$('editor-area').hidden = view !== 'editor';
	$('back-teams').hidden = !origins.has(active);
	$('back-parent').hidden = !sessions.sessions.get(active)?.doc.parent;
	document.title =
		active && view === 'editor'
			? `${sessions.sessions.get(active)?.doc.name ?? 'Document'} - OOXML Office`
			: view === 'chat'
				? 'Chat - OOXML Office'
				: product
					? `OOXML ${apps.find((a) => a.id === product)?.name ?? 'Teams'}`
					: 'OOXML Office';
	for (const button of $('rail').querySelectorAll('button')) {
		const current = String(
			(button.dataset.view === view && (view !== 'home' || !filter)) ||
				(view === 'home' &&
					!!filter &&
					(button.dataset.app === filter || button.dataset.library === filter)) ||
				(view === 'editor' && button.dataset.app === sessions.sessions.get(active)?.doc.kind),
		);
		if (button.getAttribute('aria-current') !== current)
			button.setAttribute('aria-current', current);
	}
	renderDocumentBar();
	applyShell();
}
let pendingOpen;
/**
 * Opens a document in its tab. `focus` moves the keyboard into it when the user asked to open it
 * (new, upload, the file list, a connected folder's search, a Teams attachment), not on a restored
 * tab, a switch between tabs, a hash change or an assistant open. Phones
 * and tablets keep it: focusing the grid's text field would raise the on-screen keyboard over the
 * sheet before a cell is chosen, and tapping a cell already focuses it.
 */
async function open(id, origin, { focus = false } = {}) {
	if (origin) origins.set(id, origin);
	const existing = sessions.sessions.get(id);
	const previous =
		view === 'editor' && pendingOpen?.id === active
			? pendingOpen.previous
			: { active, view, hash: location.hash };
	const request = { id, previous };
	pendingOpen = request;
	active = id;
	view = 'editor';
	renderTabs();
	let doc;
	try {
		doc = existing?.doc ?? (await store.get(id));
		if (!existing) {
			if (pendingOpen === request && active === id && view === 'editor')
				notify(`Opening ${doc.name}...`);
			await sessions.open(doc);
		} else {
			await existing.ready;
		}
	} catch (error) {
		if (pendingOpen === request && active === id && view === 'editor') {
			const previousClosed = previous.view === 'editor' && !sessions.sessions.has(previous.active);
			active = previousClosed ? null : previous.active;
			view = previousClosed ? 'home' : previous.view;
			const hash =
				active && view === 'editor' ? `#/file/${active}` : view === 'home' ? '#/' : previous.hash;
			history.replaceState(null, '', hash);
		}
		renderTabs();
		// The local read does not involve a picker: aborting it is an interrupted operation.
		const readFailed = !existing && !doc;
		if (!readFailed && error?.name === 'AbortError') throw error;
		const message = readFailed
			? 'Office could not read the saved file. Try opening it again from Home.'
			: 'The editor could not open this document. Open it again from Home, or reload OOXML Office and retry.';
		if (pendingOpen === request) notify(message);
		throw new Error(message, { cause: error });
	} finally {
		if (pendingOpen === request) pendingOpen = undefined;
	}
	renderTabs();
	if (active !== id || view !== 'editor') return;
	notify(
		sessions.sessions.get(id)?.incomplete
			? `${doc.name} did not finish loading. Your edits are open but not saved.`
			: doc.cloud
				? doc.cloud.pending
					? `Local changes are waiting to save to ${cloudProviderLabel(doc)}.`
					: `Connected to ${cloudProviderLabel(doc)}. Save updates the original file.`
				: doc.parent
					? 'Embedded document: Save updates its parent package.'
					: origin?.remote
						? 'Local copy of a Teams attachment. Share in Teams uploads a new copy.'
						: 'Ready',
	);
	history.replaceState(null, '', `#/file/${id}`);
	if (focus && active === id && view === 'editor' && !matchMedia('(pointer: coarse)').matches)
		sessions.shown(id)?.editor?.focus?.();
}
/** What the chat page and the assistant pane need from the shell. */
const aiDeps = {
	store,
	sessions,
	refresh,
	open,
	getTeams: () => teams,
	openIds: () => [...sessions.sessions.keys()],
	showVersions: (id) => task(() => showVersions({ id, store, sessions, refresh })),
};
/** The chat page; `id` reopens a conversation from the history, `room` joins a shared chat. */
async function showChat(id, room) {
	await loadPolicy();
	if (!assistantEnabled()) return goHome();
	chatTabOpen = true;
	view = 'chat';
	renderTabs();
	if (!chatPage) {
		const { mountChatPage } = await import('./ai/chat-page.js');
		chatPage = mountChatPage({
			host: $('chat'),
			deps: aiDeps,
			onRoute: (conversation) => {
				if (view === 'chat')
					history.replaceState(null, '', conversation ? `#/chat/${conversation}` : '#/chat');
			},
		});
	}
	if (room) await chatPage.join(room);
	else await chatPage.show(id);
	history.replaceState(null, '', chatPage.id ? `#/chat/${chatPage.id}` : '#/chat');
}
const chatRoute = () => /^#\/chat(?:\/([\w-]{1,100}))?$/u.exec(location.hash);
const joinRoute = () => /^#\/chat\/join\/(aichat-[0-9a-f]{32})$/u.exec(location.hash)?.[1];
function goHome() {
	active = null;
	view = 'home';
	filter = '';
	renderTabs();
	renderFiles();
	history.replaceState(null, '', '#/');
}
let assistantLoading;
async function showAssistant(show = true) {
	await loadPolicy();
	if (!assistant) {
		assistantLoading ??= import('./assistant.js').then(({ mountAssistant }) => {
			assistant = mountAssistant({
				deps: aiDeps,
				getActive: () => (view === 'editor' ? active : null),
				openChat: (id) =>
					task(async () => {
						await showAssistant(false);
						await showChat(id ?? undefined);
					}),
			});
			return assistant;
		});
		await assistantLoading;
	}
	$('ai-close').onclick = () => task(() => showAssistant(false));
	$('assistant').hidden = !show;
	$('assistant-toggle').setAttribute('aria-expanded', String(show));
	if (show) await assistant.opened();
}
async function showTeams() {
	teamsTabOpen = true;
	view = 'teams';
	renderTabs();
	if (!teams) teams = await mountTeams($('teams-host'), store, open, refresh);
	renderTabs();
	history.replaceState(null, '', '#/teams');
}
const blankNames = {
	docx: 'Document',
	xlsx: 'Workbook',
	pptx: 'Presentation',
	vsdx: 'Drawing',
};
async function create(kind, templateId) {
	void preloadEditor(kind)?.catch(() => {});
	const name = `${blankNames[kind]} ${files.filter((d) => d.kind === kind).length + 1}.${kind}`;
	const bytes = await blankDocument(kind, templateId);
	let doc;
	try {
		doc = await store.create(name, bytes);
	} catch {
		reportSuiteError(undefined, 'Could not create the new file. Try creating it again.');
		return;
	}
	await open(doc.id, undefined, { focus: true });
	void refresh().catch(() =>
		reportSuiteError(
			undefined,
			'The new file is open, but the Home list did not refresh. Save any edits before reloading Office.',
		),
	);
}
async function openSample() {
	const fallback = () => {
		active = null;
		view = 'home';
		renderTabs();
	};
	try {
		const { openSampleLink } = await import('./samples.js');
		return await openSampleLink({
			base: suiteBase,
			list: () => files,
			store,
			sessions,
			notify,
			fallback,
			open,
			refresh,
			formatError: suiteErrorMessage,
		});
	} catch (error) {
		fallback();
		reportSuiteError(error, 'The sample could not be opened. Try again.');
		return false;
	}
}
function confirmExcelImport(name, target, warnings) {
	const content = document.createElement('div');
	const summary = document.createElement('p');
	summary.textContent = `Import ${name} as ${target}? Only the converted copy will be stored in this workspace. Keep the original file for features that may be lost.`;
	content.append(summary);
	for (const warning of warnings) {
		const paragraph = document.createElement('p');
		paragraph.textContent = warning;
		content.append(paragraph);
	}
	const cancel = document.createElement('button');
	cancel.textContent = 'Cancel';
	const accept = document.createElement('button');
	accept.textContent = 'Import converted copy';
	content.append(cancel, accept);
	const dialog = choose('Convert Excel file', content);
	return new Promise((resolve) => {
		let approved = false;
		cancel.onclick = () => dialog.close();
		accept.onclick = () => {
			approved = true;
			dialog.close();
		};
		dialog.addEventListener('close', () => resolve(approved), { once: true });
	});
}
async function importFiles(items) {
	for (const file of items) {
		try {
			const excelBinary = /\.xl(?:sb?|a)$/i.test(file.name);
			if (/\.doc$/i.test(file.name))
				throw new Error(
					'Office Home cannot open Word 97-2003 .doc files. Keep the original and save a separate .docx copy in Word, or .docm if you need to keep macros.',
				);
			// Reject unsupported types before a workspace write can mask the reason.
			if (!excelBinary) suiteFileKind(file.name);
			if (file.size > 32 * 1024 * 1024) throw new Error('Choose a file smaller than 32 MB.');
			let bytes;
			try {
				bytes = await file.arrayBuffer();
			} catch {
				reportSuiteError(
					undefined,
					'Could not read a selected file. Choose it again or try a local copy.',
				);
				continue;
			}
			let item = { name: file.name, bytes: new Uint8Array(bytes) };
			if (excelBinary) {
				const { convertXlsb } = await import('./xlsb-import.js');
				item = await convertXlsb(item.name, item.bytes, confirmExcelImport);
				if (!item) continue;
			}
			let doc;
			try {
				doc = await store.create(item.name, item.bytes);
			} catch {
				// The file was already selected; an aborted workspace write is not a picker cancellation.
				reportSuiteError(
					undefined,
					'Could not save a selected file to this workspace. Open that file again to retry.',
				);
				continue;
			}
			await open(doc.id, undefined, { focus: true });
			if (item.warnings?.length) notify(item.warnings.join(' '));
		} catch (error) {
			reportSuiteError(error, 'A selected file could not be opened. Try opening it again.');
		}
	}
	if (items.length)
		await refresh().catch(() =>
			reportSuiteError(
				undefined,
				'The Home list did not refresh after importing. Save any open edits before reloading Office.',
			),
		);
}
async function openAttachment(id, { path, bytes }) {
	const parent = await sessions.save(id, { cloud: false });
	const { readEmbeddedPackage, sameBytes } = await import('ooxml-core/opc');
	const item = await readEmbeddedPackage(parent.bytes, path);
	if (item.kind === 'unsupported' || !sameBytes(item.bytes, bytes) || sessions.isEdited(id))
		throw new Error('The drawing changed. Open the embedded document again.');
	return embeddedSession(parent, item);
}

const openingAttachments = new Map();
async function embeddedSession(doc, item) {
	const key = JSON.stringify([doc.id, doc.revision, item.path]);
	if (openingAttachments.has(key)) return openingAttachments.get(key);
	const pending = store.listInfo().then((all) => {
		const existing = all.find(
			(d) =>
				d.parent?.id === doc.id &&
				d.parent.path === item.path &&
				d.parent.revision === doc.revision,
		);
		return (
			existing ??
			store.create(item.name, item.bytes, {
				parent: { id: doc.id, path: item.path, revision: doc.revision },
			})
		);
	});
	openingAttachments.set(key, pending);
	try {
		return await pending;
	} finally {
		openingAttachments.delete(key);
	}
}

async function embeddings() {
	const doc = await sessions.save(active);
	const { listEmbeddedPackages } = await import('ooxml-core/opc');
	const embedded = await listEmbeddedPackages(doc.bytes);
	const content = document.createElement('div');
	content.innerHTML =
		'<p>Open an embedded document in its editor. Saving writes it back into this package. Linked chart previews may require refresh in the originating Office application.</p>';
	if (!embedded.length)
		content.insertAdjacentHTML('beforeend', '<p>No embedded Office packages in this file.</p>');
	const feedback = document.createElement('div');
	feedback.setAttribute('role', 'alert');
	content.prepend(feedback);
	for (const item of embedded) {
		const button = document.createElement('button');
		const downloadOnly = item.kind === 'unsupported';
		button.className = 'embedded-file';
		button.textContent = `${item.name}${downloadOnly ? ' (download only)' : ''}`;
		button.onclick = () =>
			task(async () => {
				feedback.textContent = '';
				let child;
				try {
					if (downloadOnly) {
						download(item);
						return;
					}
					child = await embeddedSession(doc, item);
				} catch {
					if (dialog.open && content.isConnected)
						feedback.textContent = downloadOnly
							? 'Could not download the embedded file. Try again.'
							: 'Could not prepare the embedded file. Try again.';
					return;
				}
				if (!dialog.open || !content.isConnected) return;
				dialog.close();
				await open(child.id, undefined, { focus: true });
			});
		content.append(button);
	}
	const dialog = choose('Embedded documents', content);
}
async function share(id = active) {
	// A connected file is shared where it lives: the link needs no save, and saving first turned
	// Share into a sync that could stop at a conflict dialog. The dialog says when local edits are
	// not in OneDrive yet.
	const stored = await store.get(id).catch((cause) => {
		throw new Error(
			'Office could not read the saved file for sharing. Select Share to try again.',
			{
				cause,
			},
		);
	});
	if (stored?.cloud) {
		cloud.showShare(stored, { unsaved: stored.cloud.pending || sessions.isDirty(id) });
		return;
	}
	const doc = await sessions.save(id);
	if (!teams) {
		teams = await mountTeams($('teams-host'), store, open, refresh);
	}
	const client = teams.client;
	if (!client) throw new Error('Teams is starting. Please try again.');
	const content = document.createElement('div');
	content.innerHTML =
		client.getState().mode === 'local'
			? '<p>Share a link to this file in a local Teams channel. Everyone using this browser workspace opens the same saved document.</p>'
			: '<p>Upload the edited document as a new copy in this server channel. The original attachment is preserved.</p>';
	for (const channel of client.getState().channels) {
		const b = document.createElement('button');
		b.className = 'embedded-file';
		b.textContent = channel.name;
		b.onclick = () =>
			task(async () => {
				await shareDocument(teams, doc, channel.id);
				$('dialog').close();
				client.select(channel.id);
				await showTeams();
				notify(`Shared ${doc.name} in ${channel.name}`);
			});
		content.append(b);
	}
	choose(`Share ${doc.name}`, content);
}

$('rail').innerHTML =
	`<span class="nav-caption">Workspace</span><button class="ai-only" data-chat data-view="chat">${icon('spark')}<span>Chat</span></button><button data-home data-view="home" aria-current="true">${icon('home')}<span>Home</span></button><button data-cloud data-view="cloud"${cloud.configured() ? '' : ' hidden'}>${icon('folder')}<span>${escape(cloud.label)}</span></button><button data-library="files">${icon('folder')}<span>My files</span></button><button data-library="favourites">${icon('star')}<span>Favourites</span></button><span class="nav-caption">Apps</span><button data-teams data-view="teams">${badge('teams')}<span>Teams</span>${tag(teamsApp.tag)}</button>` +
	apps
		.map(
			(a) =>
				`<button data-app="${a.id}">${badge(a.id)}<span>${a.name}</span>${tag(a.tag)}</button>`,
		)
		.join('');
const blankDescriptions = {
	docx: 'Write and format a document',
	xlsx: 'Calculate, chart and sort a workbook',
	pptx: 'Build and present a slide deck',
	vsdx: 'Draw a diagram or flowchart',
};
$('create-row').innerHTML =
	apps
		.map(
			(a) =>
				`<button data-create="${a.id}">${badge(a.id)}<span>${blankNames[a.id]}${tag(a.tag)}</span><small>${blankDescriptions[a.id]} in ${a.name}</small></button>`,
		)
		.join('') +
	`<button data-teams>${badge('teams')}<span>Teams${tag(teamsApp.tag)}</span><small>Chat, calls and shared files on your server</small></button><button data-import>${icon('upload')}<span>Open a file</span><small>Open a Word, Excel, PowerPoint or Visio document from this device</small></button>`;
// Each tile's place in the entrance stagger (styles.css).
for (const [i, button] of [...$('create-row').children].entries())
	button.style.setProperty('--i', i);
document.addEventListener('click', (event) => {
	const b = event.target.closest('button');
	if (!b) return;
	if (b.hasAttribute('data-home')) {
		view = 'home';
		filter = '';
		renderTabs();
		renderFiles();
		history.replaceState(null, '', '#/');
	}
	if (b.hasAttribute('data-chat')) task(() => showChat());
	if (b.hasAttribute('data-import')) openLocalFilePicker();
	if (b.hasAttribute('data-teams')) task(showTeams);
	if (b.hasAttribute('data-cloud')) task(cloud.showFiles);
	if (b.dataset.app) {
		view = 'home';
		filter = b.dataset.app;
		renderTabs();
		renderFiles();
	}
	if (b.hasAttribute('data-library') || b.hasAttribute('data-file-filter')) {
		view = 'home';
		filter = b.dataset.library ?? b.dataset.fileFilter;
		renderTabs();
		renderFiles();
	}
	if (b.dataset.favourite) {
		try {
			setFavourite(b.dataset.favourite, b.getAttribute('aria-pressed') !== 'true');
		} catch (cause) {
			reportSuiteError(
				new Error('Could not save the favourite change. Try selecting the star again.', {
					cause,
				}),
			);
			return;
		}
		// Repainting replaces the focused star. Stay on its row, or the nearest surviving
		// favourite if removing it filtered the row away. Don't take focus from other controls.
		const row = document.activeElement === b ? b.closest('tr')?.sectionRowIndex : undefined;
		renderFiles();
		if (row !== undefined) {
			const stars = $('files').querySelectorAll('[data-favourite]');
			(stars[Math.min(row, stars.length - 1)] ?? $('empty-title')).focus();
		}
	}
	if (b.dataset.create) task(() => create(b.dataset.create));
	// A tab keeps the focus (arrow keys move along the tab strip); a file in the list moves it in.
	if (b.dataset.open)
		task(() => open(b.dataset.open, undefined, { focus: b.getAttribute('role') !== 'tab' }));
	if (b.dataset.download) task(async () => download(await sessions.export(b.dataset.download)));
	if (b.dataset.close)
		task(() =>
			fileActions.closeTabs([b.dataset.close], event.detail === 0 ? b.dataset.close : null),
		);
});
$('upload').onclick = openLocalFilePicker;
$('create-new').onclick = () => task(() => (createKind() ? create(createKind()) : chooseBlank()));
$('file-input').onchange = () =>
	task(async () => {
		const items = [...$('file-input').files];
		$('file-input').value = '';
		await importFiles(items);
	});
let searchTimer;
$('search').oninput = () => {
	view = 'home';
	renderTabs();
	clearTimeout(searchTimer);
	disk.cancel();
	$('files').setAttribute('aria-busy', 'true');
	searchTimer = setTimeout(() => {
		renderFiles();
		$('files').removeAttribute('aria-busy');
	}, 180);
};
$('save').onclick = () => task(() => saveDocument(active));
$('download').onclick = () => task(async () => download(await sessions.export(active)));
$('embedded').onclick = () => task(embeddings);
$('versions').onclick = () => aiDeps.showVersions(active);
$('share').onclick = () => task(share);
$('back-teams').onclick = () =>
	task(async () => {
		const origin = origins.get(active);
		if (sessions.isDirty(active)) await sessions.save(active);
		await showTeams();
		if (origin?.channelId) teams.client?.select(origin.channelId);
	});
$('back-parent').onclick = () =>
	task(async () => {
		const doc = await sessions.save(active);
		await open(doc.parent.id);
	});
$('rename').onclick = () =>
	task(async () => {
		const doc = await sessions.save(active);
		const content = document.createElement('form');
		content.innerHTML = `<label>File name<input name="name" value="${escape(doc.name)}" required /></label><button class="primary">Rename</button><p role="alert"></p>`;
		const feedback = content.querySelector('[role="alert"]');
		const submit = content.querySelector('button');
		content.onsubmit = (event) => {
			event.preventDefault();
			if (submit.disabled) return;
			feedback.textContent = '';
			task(async () => {
				const name = new FormData(content).get('name').trim();
				const extension = doc.name.split('.').at(-1);
				if (!name.toLowerCase().endsWith(`.${extension.toLowerCase()}`)) {
					feedback.textContent = `Keep the .${extension} extension.`;
					return;
				}
				const next = { ...doc, name, revision: doc.revision + 1 };
				submit.disabled = true;
				try {
					await store.commit([{ document: next, expected: doc.revision }]);
				} catch {
					const message = 'Could not rename the file. Try again, or reopen the file and retry.';
					if (content.isConnected && $('dialog').open) feedback.textContent = message;
					else reportSuiteError(undefined, message);
					return;
				} finally {
					submit.disabled = false;
				}
				const session = sessions.sessions.get(doc.id);
				if (session) session.doc = next;
				if (content.isConnected) $('dialog').close();
				renderTabs();
				await refresh().catch(() =>
					reportSuiteError(
						undefined,
						'The file was renamed, but the Home list did not refresh. Reload Office to see the new name there.',
					),
				);
			});
		};
		choose('Rename file', content);
	});
$('dialog-close').onclick = () => $('dialog').close();
$('assistant-toggle').onclick = (event) => {
	event.stopPropagation();
	task(() => showAssistant($('assistant').hidden));
};
$('ask-ai').onclick = () => task(() => showAssistant(true));
$('home-ask').onsubmit = (event) => {
	event.preventDefault();
	const prompt = $('home-ask-input').value.trim();
	if (!prompt) return;
	$('home-ask-input').value = '';
	task(async () => {
		await showChat();
		chatPage.ask(prompt);
	});
};
window.addEventListener('beforeunload', (event) => {
	// Settings > General > "Warn me before leaving with unsaved changes". A presentation that did not
	// finish loading always asks: its edits are in no saved file.
	const { confirmClose } = settings();
	if (
		[...sessions.sessions].some(([id, s]) => s.incomplete || (confirmClose && sessions.isDirty(id)))
	) {
		event.preventDefault();
		event.returnValue = '';
	}
});
// Ctrl+P reaches the browser's own Print where an editor does not take it: while the document on
// screen shows the assistant's suggestions it is refused, before any editor sees the key.
window.addEventListener(
	'keydown',
	(event) => {
		const shown = sessions.sessions.get(active);
		if (!shown?.preview || !(event.ctrlKey || event.metaKey) || event.key.toLowerCase() !== 'p')
			return;
		event.preventDefault();
		event.stopPropagation();
		notify(previewRefusal(shown.doc.name));
	},
	true,
);
document.addEventListener('keydown', (event) => {
	// Editors can already route Save into this session through their file-command event.
	if (!event.defaultPrevented && (event.ctrlKey || event.metaKey) && event.key === 's' && active) {
		event.preventDefault();
		$('save').click();
	}
	// "/" focuses the search from anywhere in the shell, as the hint beside it says.
	if (
		event.key === '/' &&
		!event.defaultPrevented &&
		!event.isComposing &&
		settings().searchShortcut &&
		!event.ctrlKey &&
		!event.metaKey &&
		!event.altKey &&
		// Not behind an open dialog, wherever the focus is, nor in a field of a shared control.
		!document.querySelector('dialog:modal, office-ui-cloud-link, office-ui-options-dialog[open]') &&
		!event
			.composedPath()
			.some((node) =>
				node.matches?.(
					'input, textarea, [contenteditable], [aria-modal], docx-editor, xlsx-editor, visio-viewer, teams-app, .pptxv',
				),
			)
	) {
		event.preventDefault();
		if (mobileSearchVisible()) setMobileSearch(true);
		else $('search').focus();
	}
});
document.addEventListener('dragover', (event) => {
	if (event.dataTransfer?.types.includes('Files')) event.preventDefault();
});
document.addEventListener('drop', (event) => {
	if (view !== 'teams' && event.dataTransfer?.files.length) {
		event.preventDefault();
		task(() => importFiles([...event.dataTransfer.files]));
	}
});
mountThemes();
mountProfile({
	beforeSwitch: async () => {
		for (const id of sessions.sessions.keys()) await sessions.save(id);
		teams?.client?.flushStorage();
	},
	changed: () => renderFiles(),
});
$('app-launcher').innerHTML =
	`<div class="launcher-heading"><h2>Your apps</h2><span>OOXML Office</span></div><div class="launcher-grid"><button class="ai-only" data-chat><span class="app-badge chat-badge">${icon('spark')}</span><span>Chat</span></button>${apps.map((a) => `<button data-app="${a.id}">${badge(a.id)}<span>${a.name}</span></button>`).join('')}<button data-teams>${badge('teams')}<span>Teams</span></button></div>`;
$('app-launcher').addEventListener('click', (event) => {
	if (event.target.closest('button')) $('app-launcher').hidePopover();
});
$('launcher-toggle').innerHTML = icon('grid');
$('theme-picker').innerHTML = icon('settings');
$('assistant-toggle').innerHTML = `${icon('spark')}<span>Assistant</span>`;
$('ask-ai').innerHTML = `${icon('spark')}<span>Ask AI</span>`;
$('home-ask-symbol').innerHTML = icon('spark');
$('search-symbol').innerHTML = icon('search');
$('mobile-search-toggle').innerHTML = icon('search');
const mobileSearchToggle = $('mobile-search-toggle');
const mobileSearchVisible = () => mobileSearchToggle.getClientRects().length > 0;
function setMobileSearch(expanded) {
	document.body.classList.toggle('search-expanded', expanded);
	mobileSearchToggle.setAttribute('aria-expanded', String(expanded));
	(expanded ? $('search') : mobileSearchToggle).focus();
}
mobileSearchToggle.onclick = () =>
	setMobileSearch(!document.body.classList.contains('search-expanded'));
$('search').addEventListener('keydown', (event) => {
	if (
		event.key !== 'Escape' ||
		event.defaultPrevented ||
		event.isComposing ||
		!mobileSearchVisible() ||
		!document.body.classList.contains('search-expanded')
	)
		return;
	event.preventDefault();
	event.stopPropagation();
	setMobileSearch(false);
});
$('upload').innerHTML = `${icon('upload')}<span>Upload file</span>`;
window.addEventListener('hashchange', () =>
	task(async () => {
		const id = localDocumentId(location.href);
		if (chatRoute()) await loadPolicy();
		if (id) await open(id);
		else if (localAttachmentId(location.href))
			await showAttachment(localAttachmentId(location.href));
		else if (location.hash === '#/teams' || (product === 'teams' && !location.hash))
			await showTeams();
		else if (joinRoute()) await showChat(undefined, joinRoute());
		else if (assistantEnabled() && chatRoute()) await showChat(chatRoute()?.[1]);
		else goHome();
	}),
);
mountTabOrder({ strip: $('tabs'), sessions });
$('tabs').addEventListener('keydown', (event) => {
	if (!['ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(event.key)) return;
	if (event.ctrlKey || event.metaKey || event.altKey) return;
	const tabs = [...$('tabs').querySelectorAll('[role=tab]')];
	const index = tabs.indexOf(document.activeElement);
	if (index < 0) return;
	const next =
		event.key === 'Home'
			? 0
			: event.key === 'End'
				? tabs.length - 1
				: (index + (event.key === 'ArrowRight' ? 1 : -1) + tabs.length) % tabs.length;
	event.preventDefault();
	tabs[next].focus();
	tabs[next].click();
});
task(async () => {
	// Earlier versions could keep AI keys in local storage, which every page of a shared origin reads.
	forgetRememberedKeys();
	const hasSample = new URLSearchParams(location.search).has('sample');
	const id = localDocumentId(location.href);
	const attachmentId = localAttachmentId(location.href);
	const wantsTeams = location.hash === '#/teams' || (product === 'teams' && !location.hash);
	const joinId = joinRoute();
	const chatMatch = chatRoute();
	// The assistant's policy downloads while the library loads. The first paint shows its buttons
	// as the policy last loaded on this device left them, and follows the policy when it arrives; a
	// chat route waits for it, since the policy decides whether there is a chat.
	const showAi = (on) => (document.body.dataset.ai = on ? 'on' : 'off');
	showAi(lastKnownEnabled());
	const policy = loadPolicy().then(() => showAi(assistantEnabled()));
	// Start direct document opens in parallel with the hidden Home library refresh so
	// `#/file/<id>` and `?sample=...` links don't stall on IndexedDB listing.
	const libraryReady = refresh().catch(() =>
		reportSuiteError(
			undefined,
			'Office could not load the Home file list. Save any open edits before reloading Office.',
		),
	);
	try {
		if (hasSample || id) {
			view = 'editor';
			renderTabs();
		} else {
			await (joinId || chatMatch ? Promise.all([libraryReady, policy]) : libraryReady);
			if (wantsTeams) {
				teamsTabOpen = true;
				view = 'teams';
				renderTabs();
			} else if (assistantEnabled() && (joinId || chatMatch)) {
				chatTabOpen = true;
				view = 'chat';
				renderTabs();
			}
		}
	} finally {
		delete document.documentElement.dataset.boot;
		if (view === 'home') {
			// The home rises into place once; after that, switching back to it is instant (styles.css).
			document.body.classList.add('entering');
			setTimeout(() => document.body.classList.remove('entering'), 1200);
		}
	}
	// A sample link from the gallery wins over the route: it is what the visitor asked for. One
	// that cannot be opened falls through to the route, as if the link had not named a sample.
	if (hasSample && (await openSample())) {
		await libraryReady;
		return;
	}
	if (id) {
		await open(id);
		await libraryReady;
	} else if (attachmentId) await showAttachment(attachmentId);
	else if (wantsTeams) await showTeams();
	else if (joinId) await showChat(undefined, joinId);
	else if (assistantEnabled() && chatMatch) await showChat(chatMatch[1]);
	else if (chatMatch) goHome();
});

for (const eventName of ['pointerover', 'focusin'])
	document.addEventListener(eventName, (event) => {
		if (view === 'editor' && !$('dialog').open) return;
		const target =
			event.target instanceof Element
				? event.target.closest('[data-create], [data-app], [data-kind]')
				: null;
		if (target)
			void preloadEditor(target.dataset.create ?? target.dataset.app ?? target.dataset.kind)?.catch(
				() => {},
			);
	});

mountProduct();
applyShell = mountShell(() => ({
	view,
	documents: sessions.sessions.size,
	teamsOpen: teamsTabOpen,
}));
renderDocumentBar = mountDocumentBar({
	sessions,
	active: () => (view === 'editor' ? active : null),
});
mountPwa({ idle: () => sessions.sessions.size === 0 && view === 'home' });
mountStart();
mountResources();

disk = mountDiskSearch({ store, open, refresh });
const fileActions = mountFileActions({
	store,
	sessions,
	refresh,
	closeTeams: () => {
		teamsTabOpen = false;
		if (view === 'teams') {
			view = 'home';
			history.replaceState(null, '', '#/');
		}
		renderTabs();
	},
	active: () => active,
	activate: open,
	home: () => {
		active = null;
		view = 'home';
		history.replaceState(null, '', '#/');
		renderTabs();
	},
	focusAfterClose: (closedId) => {
		const focused = document.activeElement;
		if (focused !== document.body && focused?.dataset.close !== closedId) return;
		renderTabs();
		const target = $('tabs').hidden
			? $('rail').querySelector('[data-home]')
			: $('tabs').querySelector('[role="tab"][aria-selected="true"]');
		target?.focus();
	},
	locate: (id) => disk.locate(id),
});
