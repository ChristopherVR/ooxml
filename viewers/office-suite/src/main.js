import { SuiteDocumentStore, officeUserNameChanged, provideOfficeUserName } from 'ooxml-ui/suite';
import { SuiteSessions } from './session.js';
import { showVersions, withVersions } from './versions.js';
import {
	assistantEnabled,
	currentPolicy,
	feature,
	lastKnownEnabled,
	loadPolicy,
} from './ai/policy.js';
import { forgetRememberedKeys } from './ai/keys.js';
import { mountTabs } from './tabs.js';
import { createStarter } from './starters.js';
import { $, apps, badge, escape, notify, task, download, choose, tag, teamsApp } from './ui.js';
import { mountThemes } from './themes.js';
import { onSettings, settings } from './settings.js';
import { shareUserName } from './user-name.js';
import { mountProfile } from './profile.js';
import { currentProfile, documentDatabase } from './profile-state.js';
import { mountLibrary, setFavourites } from './home.js';
import { mountProjects, projectRoute } from './project-navigation.js';
import { mountTemplates, blankNames } from './template-gallery.js';
import { unusedName, revealMatch } from './library-model.js';
import { product, mountProduct, suiteBase, localDocumentId } from './product.js';
import { mountFileActions } from './file-actions.js';
import { mountDiskSearch } from './disk-search.js';
import { mountPwa } from './pwa.js';
import { mountResources, mountStart, workspaceStyles } from './start.js';
import { mountShell } from './shell.js';
import { mountDocumentBar, showSaveState } from './document-bar.js';
import { icon } from './icons.js';
import { localAttachmentId, showAttachment } from './attachments.js';
import { mountOneDrive } from './onedrive.js';
import {
	previewRefusal,
	reportSuiteError,
	suiteErrorMessage,
	WorkspaceCopyError,
} from './errors.js';
import { cloudSaveLabel, cloudProviderLabel } from './cloud-files.js';
import { canLinkFiles, droppedFiles, pickLocalFiles, takeStartFiles } from './local-files.js';
import { mountDiskLinks } from './disk-link.js';
import { OpenTabs, TabMemory } from './open-tabs.js';
import { TabRestore } from './restore-tabs.js';

// Every write keeps the bytes it replaces as a version, unless the AI policy turns history off.
const store = withVersions(
	new SuiteDocumentStore(documentDatabase()),
	() => currentPolicy().features.versions,
);
let files = [],
	libraryRead = 0,
	active = null,
	view = 'home',
	filter = '',
	teams,
	teamsTabOpen = false,
	chatTabOpen = false,
	chatPage,
	assistant;
const origins = new Map();
let disk, activeProject, searchTimer;
const templates = mountTemplates({
	create,
	currentKind: createKind,
	importToProject: openLocalFilePicker,
	sample: product ? undefined : (panel, trigger) => projects.sample(panel, trigger),
});
const currentProject = () => (filter === 'project' ? activeProject : undefined);
const homeRoute = () => (currentProject() ? '#/project/' + activeProject.id : '#/');
const projects = mountProjects({
	store,
	isEdited: (id) => sessions.isEdited(id),
	current: currentProject,
	refresh,
	visit(project, current) {
		if (current) {
			libraryRead++;
			files = current;
		}
		const isHome = view === 'home';
		view = 'home';
		$('search').value = '';
		showProject(project);
		// The dialog's list can be older than what another window saved while it was open.
		if (current || !isHome) refreshHome();
		$('home-title').focus();
	},
	sync: showProject,
});
function showProject(project) {
	activeProject = project;
	filter = project ? 'project' : 'files';
	if (!project) $('search').value = '';
	if (view === 'home') history.replaceState(null, '', homeRoute());
	renderTabs();
	renderFiles();
}
const library = mountLibrary({
	store,
	open,
	projects: projects.browse,
	archive,
	ask: askAboutFiles,
	favourite: changeFavourites,
	refresh: renderFiles,
	featured: templates.featured,
	searchDisk: (kind) => disk?.search(kind),
});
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
const tabs = new OpenTabs(sessions);
const tabMemory = new TabMemory({
	key: `ooxml-suite-tabs-${currentProfile().id}${product ? `-${product}` : ''}`,
	local: () => localStorage,
	session: () => sessionStorage,
	locks: navigator.locks,
	enabled: () => settings().restoreTabs,
});
onSettings((_next, keys) => {
	if (keys.includes('restoreTabs')) tabMemory.reset();
});
const diskLinks = mountDiskLinks({
	store,
	sessions,
	refresh,
	render: () => renderTabs(),
	active: () => (view === 'editor' ? active : null),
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
let pickerProject;
function openLocalFilePicker(projectId) {
	if (!canLinkFiles()) return openFileInput(projectId);
	return task(async () => {
		const items = await pickLocalFiles($('file-input').accept);
		if (items) await importFiles(items, projectId);
		else openFileInput(projectId);
	});
}
function openFileInput(projectId) {
	pickerProject = projectId;
	try {
		$('file-input').click();
	} catch {
		pickerProject = undefined;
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
	const request = ++libraryRead;
	const current = await store.listInfo();
	if (request !== libraryRead) return;
	files = current;
	tabs.sync(files);
	renderFiles();
	renderTabs();
}
function refreshHome() {
	void refresh().catch(() =>
		reportSuiteError(
			undefined,
			'Office could not refresh the file list. Open Home again to retry.',
		),
	);
}
document.addEventListener('visibilitychange', () => {
	if (view === 'home' && document.visibilityState === 'visible') refreshHome();
});

async function saveDocument(id) {
	const doc = await diskLinks.save(id, () => sessions.save(id));
	await refresh().catch(() =>
		reportSuiteError(undefined, 'The file was saved, but the Home list did not refresh.'),
	);
	const shown = view === 'editor' && active === id;
	const fileStatus = shown && !doc.cloud && !doc.parent;
	notify(
		fileStatus && sessions.isEdited(id) ? 'Ready' : (diskLinks.status(doc) ?? cloudSaveLabel(doc)),
		{ fileStatus, quiet: shown },
	);
}
/** The app the home page is about (a rail filter or a standalone product page), if any. */
function createKind() {
	return apps.find((a) => a.id === filter || a.id === product)?.id;
}
function renderFiles() {
	// An earlier library refresh already reads the latest query. Repainting it
	// again on the timer can detach a result midway through a click.
	clearTimeout(searchTimer);
	library.render(files, filter, currentProject());
	const kind = createKind();
	$('create-new').hidden = product === 'teams';
	$('create-new').innerHTML =
		`${icon('add')}<span>${kind ? `New ${blankNames[kind].toLowerCase()}` : 'Create'}</span>`;
}
function listedFile(id) {
	const file = files.find((entry) => entry.id === id && !entry.parent);
	if (!file)
		throw new Error('This file is no longer in the library. Return to Home and try again.');
	return file;
}
/** A copy refused because the list was out of date: read it again, so that a second try works. */
async function fromList(work) {
	try {
		return await work();
	} catch (error) {
		if (error instanceof WorkspaceCopyError && view === 'home') refreshHome();
		throw error;
	}
}
async function archive(ids, progress) {
	const name = currentProject()?.name;
	const selected = new Map(ids.map((id) => [id, listedFile(id)]));
	const { archiveFiles } = await import('./archive-files.js');
	download(await fromList(() => archiveFiles(ids, sessions, name, progress, selected)));
}
function changeFavourites(ids, selected) {
	try {
		setFavourites(ids, selected);
	} catch (cause) {
		reportSuiteError(
			new Error('Could not save the favourite change. Try selecting the star again.', { cause }),
		);
		return false;
	}
	renderFiles();
	return true;
}
let applyShell = () => {};
let renderDocumentBar = () => {};
let lastTabsHtml = '';
let lastSelectedTabId = '';
const incompleteState = 'Not saved: closing or reloading loses these edits';
function renderTabs() {
	if (document.body.dataset.view !== view) {
		if (view !== 'home') library.cancel();
		document.body.dataset.view = view;
	}
	$('tabs').hidden = !teamsTabOpen && !chatTabOpen && !tabs.ids.length;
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
		tabs.ids
			.map((id) => ({ doc: tabs.doc(id), incomplete: sessions.sessions.get(id)?.incomplete }))
			.map(
				(s) =>
					`<span class="file-tab" draggable="true" data-tab="${s.doc.id}" title="${escape(s.doc.name)}&#10;${s.incomplete ? incompleteState : 'Drag to reorder, or onto a chat to attach it'}"><button role="tab" id="tab-${s.doc.id}" aria-selected="false" aria-haspopup="menu" data-open="${s.doc.id}">${badge(s.doc.kind)}<span class="tab-name">${escape(s.doc.name)}</span>${sessions.isDirty(s.doc.id) ? ' •' : ''}</button><button data-close="${s.doc.id}" aria-label="Close ${escape(s.doc.name)}">×</button></span>`,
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
	const selectionChanged = selectedTabId !== lastSelectedTabId;
	if (selectionChanged) {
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
	const edited = active && sessions.isEdited(active);
	$('save').disabled = !activeSession || activeSession.cloudReadOnly;
	const saveLabel = activeSession?.cloudReadOnly
		? `${cloudProviderLabel(activeDoc)}: read-only`
		: activeSession?.incomplete
			? incompleteState
			: ((edited ? undefined : diskLinks.label(activeDoc)) ??
				cloudSaveLabel(activeDoc, edited, activeSession?.liveLabel));
	diskLinks.update(activeSession);
	const localName =
		view === 'editor' &&
		activeDoc &&
		!activeDoc.cloud &&
		!activeDoc.parent &&
		!activeSession.incomplete
			? activeDoc.name
			: '';
	showSaveState(saveLabel, localName, edited, activeSession?.incomplete);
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
	tabMemory.save({
		ids: tabs.ids,
		active: view === 'editor' ? active : null,
		view,
		chat: chatTabOpen,
		teams: teamsTabOpen,
	});
	if (selectionChanged && !focusedTabId) {
		const tab = document.getElementById(selectedTabId);
		(tab?.closest('.file-tab') ?? tab)?.scrollIntoView({ inline: 'nearest', block: 'nearest' });
	}
}
let pendingOpen;
/**
 * Opens a document in its tab. `focus` moves the keyboard into it when the user asked to open it
 * (new, upload, the file list, a connected folder's search, a Teams attachment), not on a restored
 * tab, a switch between tabs, a hash change or an assistant open. Phones
 * and tablets keep it: focusing the grid's text field would raise the on-screen keyboard over the
 * sheet before a cell is chosen, and tapping a cell already focuses it.
 */
async function open(id, origin, { focus = false, match } = {}) {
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
			void diskLinks.track(doc).catch((error) => reportSuiteError(error));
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
				active && view === 'editor'
					? `#/file/${active}`
					: view === 'home'
						? homeRoute()
						: previous.hash;
			history.replaceState(null, '', hash);
		}
		renderTabs();
		// The local read does not involve a picker: aborting it is an interrupted operation.
		const readFailed = !existing && !doc;
		if (!readFailed && error?.name === 'AbortError') throw error;
		const message = readFailed
			? 'Office could not read the saved file. Try opening it again from Home.'
			: 'The editor could not open this document. Open it again from Home, or reload OOXML Office and retry.';
		if (pendingOpen === request) notify(message, { quiet: true });
		throw new Error(message, { cause: error });
	} finally {
		if (pendingOpen === request) pendingOpen = undefined;
	}
	renderTabs();
	if (active !== id || view !== 'editor') return;
	// The command list can open while the document bytes or editor are still loading.
	// Only now do the file controls reflect the permissions for this specific open.
	request.refreshCommands?.(sessions.sessions.get(id));
	const notice = sessions.sessions.get(id)?.incomplete
		? `${doc.name} did not finish loading. Your edits are open but not saved.`
		: doc.cloud
			? doc.cloud.pending
				? `Local changes are waiting to save to ${cloudProviderLabel(doc)}.`
				: `Connected to ${cloudProviderLabel(doc)}. Save updates the original file.`
			: doc.parent
				? 'Embedded document: Save updates its parent package.'
				: origin?.remote
					? 'Local copy of a Teams attachment. Share in Teams uploads a new copy.'
					: undefined;
	notify(notice ?? 'Ready', { fileStatus: !notice });
	history.replaceState(null, '', `#/file/${id}`);
	if (focus && active === id && view === 'editor' && !matchMedia('(pointer: coarse)').matches)
		sessions.shown(id)?.editor?.focus?.();
	if (match) revealMatch(sessions, id, match);
}
/** What the chat page and the assistant pane need from the shell. */
const aiDeps = {
	store,
	sessions,
	refresh,
	open,
	getTeams: () => teams,
	projects: () => projects.list(),
	openIds: () => tabs.ids,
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
	if (pendingOpen && view === 'editor') notify('Ready');
	active = null;
	showLibrary('');
}
// Chat, embedded files and other windows can save edits while the library is hidden.
// Closing tabs and removing files have their own refresh with specific recovery messages.
function showLibrary(next) {
	view = 'home';
	filter = next;
	renderTabs();
	renderFiles();
	history.replaceState(null, '', homeRoute());
	refreshHome();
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
	$('ai-close').onclick = () => {
		// Safari leaves a clicked button without focus, and the pane hands on only the focus it has.
		$('ai-close').focus();
		return task(() => showAssistant(false));
	};
	await assistant.toggle(show);
}
let startingTeams;
async function ensureTeams() {
	if (teams) return;
	try {
		startingTeams ??= import('./teams.js').then(({ mountTeams }) =>
			mountTeams($('teams-host'), store, open, refresh),
		);
		teams = await startingTeams;
	} finally {
		startingTeams = undefined;
	}
}
async function showTeams() {
	teamsTabOpen = true;
	view = 'teams';
	renderTabs();
	await ensureTeams();
	renderTabs();
	history.replaceState(null, '', '#/teams');
}
const creating = new Set();
async function create(kind, templateId, starter, projectId) {
	// Double activation of the same tile is one request until the file reaches the library.
	const key = starter?.id ?? kind;
	if (creating.has(key)) return;
	const base = starter?.title ?? blankNames[kind];
	notify(`Creating ${base}…`);
	creating.add(key);
	let doc;
	try {
		const { blankDocument, preloadEditor } = await import('./editors.js');
		void preloadEditor(kind)?.catch(() => {});
		const bytes = starter ? await createStarter(starter.id) : await blankDocument(kind, templateId);
		const name = unusedName(await store.listInfo(), base, kind, !starter);
		doc = await store.create(name, bytes);
	} catch {
		notify('Ready');
		reportSuiteError(undefined, 'Could not create the new file. Try creating it again.');
		return;
	} finally {
		// The user can return to Home while an editor is still mounting.
		creating.delete(key);
	}
	projects.add(projectId, doc.id);
	try {
		await open(doc.id, undefined, { focus: true });
	} finally {
		await refresh().catch(() =>
			reportSuiteError(
				undefined,
				'The new file is open, but the Home list did not refresh. Save any edits before reloading Office.',
			),
		);
	}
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
// Batches share the confirmation dialog. A later drop must not replace a pending choice.
let importing = Promise.resolve();
function importFiles(items, projectId) {
	if (!items.length) return;
	importing = importing.then(() =>
		task(async () => {
			const { importFiles: load } = await import('./file-import.js');
			await load(items, {
				store,
				open,
				refresh,
				created: (id) => projects.add(projectId, id),
				disk: diskLinks,
			});
		}),
	);
	return importing;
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
		await cloud.showShare(stored, { unsaved: stored.cloud.pending || sessions.isDirty(id) });
		return;
	}
	const doc = await sessions.save(id);
	await ensureTeams();
	const { shareDocument } = await import('./teams.js');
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
	`<span class="nav-caption">Workspace</span><button data-home data-view="home" aria-current="true">${icon('home')}<span>Home</span></button><button class="ai-only" data-chat data-view="chat">${icon('spark')}<span>Chat</span></button><button data-cloud data-view="cloud"${cloud.configured() ? '' : ' hidden'}>${icon('folder')}<span>${escape(cloud.label)}</span></button><button data-library="files">${icon('folder')}<span>My files</span></button><button data-library="favourites">${icon('star')}<span>Favourites</span></button><button data-library="project">${icon('projects')}<span>Projects</span></button><button data-templates>${icon('templates')}<span>Templates</span></button><span class="nav-caption">Apps</span>` +
	apps
		.map(
			(a) =>
				`<button data-app="${a.id}">${badge(a.id)}<span>${a.name}</span>${tag(a.tag)}</button>`,
		)
		.join('') +
	`<button data-teams data-view="teams">${badge('teams')}<span>Teams</span>${tag(teamsApp.tag)}</button>`;
document.addEventListener('click', (event) => {
	const b = event.target.closest('button');
	if (!b) return;
	if (b.hasAttribute('data-home')) {
		// The tab returns to the user's collection. The Home link starts from all documents.
		showLibrary(b.id === 'tab-home' ? filter : '');
	}
	if (b.hasAttribute('data-chat')) task(() => showChat());
	if (b.hasAttribute('data-import')) openLocalFilePicker();
	if (b.hasAttribute('data-teams')) task(showTeams);
	if (b.hasAttribute('data-cloud')) task(cloud.showFiles);
	if (b.dataset.app) showLibrary(b.dataset.app);
	if (b.hasAttribute('data-library')) {
		if (b.dataset.library === 'project') return task(() => projects.browse());
		showLibrary(b.dataset.library);
	}
	if (b.dataset.favourite) {
		const index = document.activeElement === b ? b.closest('tr')?.sectionRowIndex : undefined;
		if (!changeFavourites([b.dataset.favourite], b.getAttribute('aria-pressed') !== 'true')) return;
		if (index !== undefined) {
			const stars = $('files').querySelectorAll('[data-favourite]');
			(stars[Math.min(index, stars.length - 1)] ?? $('empty-title')).focus();
		}
	}

	// A tab keeps the focus (arrow keys move along the tab strip); a file in the list moves it in.
	if (b.dataset.open) {
		const id = b.dataset.open;
		const match = $('files').contains(b) ? library.match(id) : undefined;
		task(() => open(id, undefined, { focus: b.getAttribute('role') !== 'tab', match }));
	}
	if (b.dataset.download)
		task(async () =>
			download(
				await fromList(() => sessions.export(b.dataset.download, listedFile(b.dataset.download))),
			),
		);
	if (b.dataset.close)
		task(() =>
			fileActions.closeTabs([b.dataset.close], event.detail === 0 ? b.dataset.close : null),
		);
});
$('project-switch').innerHTML = icon('back') + 'All projects';
$('project-switch').onclick = () => task(() => projects.browse());
$('project-manage').onclick = () => task(() => projects.browse([], activeProject.id));
$('project-ask').onclick = () => task(() => askAboutFiles([], activeProject.id));
$('project-create').onclick = () => templates.browse(currentProject());
$('create-new').onclick = () =>
	task(() => (createKind() ? create(createKind()) : templates.browse()));
// An initial selection on the start screen uses the same batch importer and confirmations.
const startupFiles = [...takeStartFiles(), ...$('file-input').files];
$('file-input').value = '';
$('file-input').oncancel = () => (pickerProject = undefined);
$('file-input').onchange = () =>
	task(async () => {
		const items = [...$('file-input').files];
		$('file-input').value = '';
		const id = pickerProject;
		pickerProject = undefined;
		await importFiles(items, id);
	});
$('search').oninput = () => {
	if (view !== 'home') refreshHome();
	view = 'home';
	history.replaceState(null, '', homeRoute());
	renderTabs();
	clearTimeout(searchTimer);
	disk.cancel();
	library.invalidate();
	$('files').setAttribute('aria-busy', 'true');
	searchTimer = setTimeout(renderFiles, 180);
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
async function nameFile(id, copy = false, entry) {
	const { nameFile: showNameDialog } = await import('./name-file.js');
	await fromList(() =>
		showNameDialog({
			id,
			copy,
			entry,
			store,
			sessions,
			refresh,
			renderTabs,
			open,
			diskName: diskLinks.name(id),
		}),
	);
}
$('rename').onclick = () => task(() => nameFile(active));
$('make-copy').onclick = () => task(() => nameFile(active, true));
$('dialog-close').onclick = () => $('dialog').close();
// A pointer click in WebKit can leave focus on the dialog's Close button. Give
// the chosen action focus before it runs, so Enter can retry a failed operation.
for (const id of ['dialog-content', 'storage-menu']) {
	$(id).addEventListener(
		'click',
		(event) => {
			if (event.detail) event.target.closest('button')?.focus({ preventScroll: true });
		},
		{ capture: true },
	);
}
$('assistant-toggle').onclick = (event) => {
	event.stopPropagation();
	task(() => showAssistant($('assistant').hidden));
};
async function askAboutFiles(ids, project) {
	await loadPolicy();
	if (!assistantEnabled() || !feature('attachFiles')) return;
	const prompt = $('home-ask-input').value.trim();
	await showChat();
	await chatPage.prepare(prompt, ids, project);
	$('home-ask-input').value = '';
}
$('home-attach').onclick = () => task(() => askAboutFiles([]));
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
		const shown = view === 'editor' && sessions.sessions.get(active);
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
	if (
		!event.defaultPrevented &&
		(event.ctrlKey || event.metaKey) &&
		event.key === 's' &&
		active &&
		view === 'editor' &&
		!document.querySelector('dialog:modal, office-ui-cloud-link, office-ui-options-dialog[open]')
	) {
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
		focusSearch();
	}
});
// The overlay is confined to Home. The editors, Teams and chat have their own drop targets.
const dropTarget = $('drop-target');
$('home').addEventListener('dragover', (e) => {
	if (e.dataTransfer?.types.includes('Files')) dropTarget.hidden = false;
});
$('home').addEventListener('dragleave', (e) => {
	if (!$('home').contains(e.relatedTarget)) dropTarget.hidden = true;
});
document.addEventListener('dragend', () => (dropTarget.hidden = true));
document.addEventListener('dragover', (event) => {
	if (event.dataTransfer?.types.includes('Files')) event.preventDefault();
});
document.addEventListener('drop', (event) => {
	dropTarget.hidden = true;
	if (view !== 'teams' && event.dataTransfer?.files.length) {
		event.preventDefault();
		void importFiles(
			droppedFiles(event.dataTransfer),
			view === 'home' ? currentProject()?.id : undefined,
		);
	}
});
mountThemes();
// After the cloud storage, whose account can give the name.
shareUserName({ provideOfficeUserName, officeUserNameChanged });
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
$('home-ask-symbol').innerHTML = icon('spark');
$('search-symbol').innerHTML = icon('search');
$('mobile-search-toggle').innerHTML = icon('search');
const mobileSearchToggle = $('mobile-search-toggle');
const mobileSearchVisible = () => mobileSearchToggle.getClientRects().length > 0;
function focusSearch() {
	if (mobileSearchVisible()) setMobileSearch(true);
	else $('search').focus();
}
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
$('upload').innerHTML = `${icon('open')}<span>Open file</span>`;
$('home-attach').innerHTML = `${icon('clip')}<span>Attach</span>`;
$('ask-selected').innerHTML = `${icon('spark')}Ask about files`;
// The URL still points at Home while an editor starts. Following the brand's identical
// hash then produces no hashchange, leaving a phone with a single tab no way back.
document.querySelector('.suite-header .brand').addEventListener('click', (event) => {
	if (
		location.hash !== '#/' ||
		event.defaultPrevented ||
		event.ctrlKey ||
		event.metaKey ||
		event.shiftKey ||
		event.altKey ||
		event.button !== 0
	)
		return;
	event.preventDefault();
	goHome();
});
window.addEventListener('hashchange', () =>
	task(async () => {
		const id = localDocumentId(location.href);
		if (chatRoute()) await loadPolicy();
		if (id) await open(id);
		else if (localAttachmentId(location.href))
			await showAttachment(localAttachmentId(location.href));
		else if (location.hash === '#/teams' || (product === 'teams' && !location.hash))
			await showTeams();
		else if (projectRoute()) projects.restore(projectRoute());
		else if (joinRoute()) await showChat(undefined, joinRoute());
		else if (assistantEnabled() && chatRoute()) await showChat(chatRoute()?.[1]);
		else goHome();
	}),
);
mountTabs({ strip: $('tabs'), sessions, tabs, rename: (id) => task(() => nameFile(id)) });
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
	const addressed = localDocumentId(location.href);
	const attachmentId = localAttachmentId(location.href);
	const wantsTeams = location.hash === '#/teams' || (product === 'teams' && !location.hash);
	const joinId = joinRoute();
	const chatMatch = chatRoute();
	// The assistant's policy downloads while the library loads. The first paint shows its buttons
	// as the policy last loaded on this device left them, and follows the policy when it arrives; a
	// chat route waits for it, since the policy decides whether there is a chat.
	const showAi = (on) => (document.body.dataset.ai = on ? 'on' : 'off');
	showAi(lastKnownEnabled());
	const policy = loadPolicy().then(() => {
		showAi(assistantEnabled());
		for (const id of ['ask-selected', 'home-attach', 'project-ask'])
			$(id).hidden = !feature('attachFiles');
	});
	// Start direct document opens in parallel with the hidden Home library refresh so
	// `#/file/<id>` and `?sample=...` links don't stall on IndexedDB listing.
	const libraryReady = refresh().catch(() =>
		reportSuiteError(
			undefined,
			'Office could not load the Home file list. Save any open edits before reloading Office.',
		),
	);
	const restore = new TabRestore({
		memory: tabMemory,
		tabs,
		list: () => (files.length ? files : store.listInfo()),
	});
	const [navigation] = performance.getEntriesByType('navigation');
	let id = await restore.begin(addressed, navigation?.type === 'reload');
	if (addressed && !id) history.replaceState(null, '', '#/');
	const isAsked =
		wantsTeams ||
		hasSample ||
		cloud.launched ||
		startupFiles.length > 0 ||
		!['', '#/'].includes(location.hash);
	const tabsReady = libraryReady
		.then(() => restore.park())
		.then(() => {
			teamsTabOpen ||= Boolean(restore.last?.teams);
			renderTabs();
		})
		// The library failure is reported above; the remembered tabs stay for the next start.
		.catch(() => {});
	void policy.then(() => {
		if (!restore.last?.chat || !assistantEnabled()) return;
		chatTabOpen = true;
		renderTabs();
	});
	let first;
	try {
		// The library and the stylesheet load concurrently. Reveal a styled workspace
		// before opening an editor that needs to measure the available space.
		await workspaceStyles();
		if (hasSample || id) {
			view = 'editor';
			renderTabs();
		} else {
			await (joinId || chatMatch ? Promise.all([tabsReady, policy]) : tabsReady);
			first = isAsked ? undefined : restore.first();
			if (first?.id) {
				({ id } = first);
				view = 'editor';
				renderTabs();
			} else if (wantsTeams) {
				teamsTabOpen = true;
				view = 'teams';
				renderTabs();
			} else if (projectRoute()) projects.restore(projectRoute());
			else if (assistantEnabled() && (joinId || chatMatch)) {
				chatTabOpen = true;
				view = 'chat';
				renderTabs();
			}
		}
	} finally {
		delete document.documentElement.dataset.boot;
	}
	// A sample link from the gallery wins over the route: it is what the visitor asked for. One
	// that cannot be opened falls through to the route, as if the link had not named a sample.
	if (startupFiles.length) {
		await libraryReady;
		await importFiles(startupFiles);
		return;
	}
	if (hasSample && (await openSample())) {
		await libraryReady;
		return;
	}
	if (id) {
		await restore.open(id, open);
		await tabsReady;
	} else if (first?.view === 'teams') await showTeams();
	else if (first?.view === 'chat') await showChat();
	else if (!isAsked && restore.failed())
		notify(
			`Office started on Home because ${restore.failed().name} did not finish opening last time.`,
		);
	else if (attachmentId) await showAttachment(attachmentId);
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
			void import('./editors.js')
				.then(({ preloadEditor }) =>
					preloadEditor(target.dataset.create ?? target.dataset.app ?? target.dataset.kind),
				)
				.catch(() => {});
	});

mountProduct();
applyShell = mountShell(
	() => ({
		view,
		documents: tabs.ids.length,
		teamsOpen: teamsTabOpen,
		chatOpen: chatTabOpen,
		libraryContext: Boolean(filter || $('search').value.trim()),
	}),
	{
		context: () => ({
			view,
			session: view === 'editor' ? sessions.sessions.get(active) : undefined,
			project: currentProject()?.id,
			kind: createKind(),
			chatOpen: chatTabOpen,
			chatEnabled: assistantEnabled(),
			versions: currentPolicy().features.versions,
		}),
		open: () => (currentProject() ? openLocalFilePicker(currentProject().id) : chooseOpen()),
		afterOpen: (refreshCommands) => {
			if (view === 'editor' && pendingOpen?.id === active)
				pendingOpen.refreshCommands = refreshCommands;
		},
		create: (kind) => create(kind, undefined, undefined, currentProject()?.id),
		search: focusSearch,
	},
);
renderDocumentBar = mountDocumentBar({
	sessions,
	active: () => (view === 'editor' ? active : null),
});
mountPwa({ idle: () => sessions.sessions.size === 0 && view === 'home' });
mountStart();
mountResources();

disk = mountDiskSearch({ store, open, refresh, links: diskLinks });
const fileActions = mountFileActions({
	nameFile,
	listedFile,
	fromList,
	preview: library.preview,
	store,
	sessions,
	tabs,
	disk: diskLinks,
	refresh,
	closeTeams: () => {
		teamsTabOpen = false;
		if (view === 'teams') showLibrary(filter);
		else renderTabs();
	},
	active: () => (view === 'editor' ? active : null),
	activate: open,
	home: () => {
		active = null;
		view = 'home';
		history.replaceState(null, '', homeRoute());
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
