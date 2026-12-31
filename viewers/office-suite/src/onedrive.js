import { SuiteOneDrive } from './cloud-files.js';
import { resolveCloudOptions } from './cloud-options.js';
import { takeLaunchLink } from './launch-link.js';
import { followAccount } from './identity.js';
import { $, escape, notify, task } from './ui.js';

/**
 * The shared save progress text (the same as in every product), loaded with the file browser.
 * `ooxml-ui/files` is the file browser's part of `ooxml-ui/controls` (src/ui/src/files.ts).
 */
const saveProgressText = async (step) => (await import('ooxml-ui/files')).saveProgressLabel(step);

/** Shared shell controls for Word, Excel, PowerPoint and Visio, including standalone apps. */
export function mountOneDrive({ store, sessions, open, refresh, showView, isActive }) {
	const options = resolveCloudOptions();
	const label = options.label;
	const message = (text) => text.replaceAll('OneDrive', () => label);
	const html = (text) => text.replaceAll('OneDrive', () => escape(label));
	const cloud = new SuiteOneDrive({
		...options,
		store,
		changed: () => {
			void refresh();
		},
		adopted: (doc) => sessions.reload(doc),
		dirty: (id) => sessions.isDirty(id),
		withLocalEdits: sessions.withLocalEdits?.bind(sessions),
		notice: (text) => notify(message(text)),
		// A save to OneDrive can take a while: show each step in the status bar of the open file.
		progress: (doc, step) => {
			if (!isActive?.(doc.id)) return;
			const state = $('save-state');
			if (!step) {
				state.removeAttribute('aria-busy');
				void refresh();
				return;
			}
			state.setAttribute('aria-busy', 'true');
			void saveProgressText(step).then((text) => {
				if (state.getAttribute('aria-busy')) state.textContent = message(text);
			});
		},
		// Reopening a file whose edits on this device never reached OneDrive, while OneDrive has a
		// newer version: the user chooses; nothing is replaced silently.
		stale: ({ doc }) =>
			import('./onedrive-stale.js').then(
				({ askStale }) => askStale(doc, message, html),
				() => 'keep',
			),
		conflict:
			options.resolveConflict ??
			((request) =>
				import('./onedrive-conflict.js').then(
					({ askConflict }) => askConflict(request, options),
					// The save then reports that the edits are kept here, pending, and can be repeated.
					() => 'cancel',
				)),
	});
	// Without its code (offline, or a new version of the app) the file opens as it does without it.
	if (options.live)
		cloud.liveStorage = (sessions, session) =>
			import('./cloud-live.js').then(
				({ liveStorage }) => liveStorage(cloud, sessions, session),
				() => ({}),
			);
	cloud.showOpen = ({ link = '' } = {}) =>
		task(async () => {
			const { showCloudLink } = await import('./cloud-open.js');
			showCloudLink({ cloud, options, link, open, refresh });
		});
	cloud.showShare = async (doc, { unsaved = false } = {}) => {
		const { showCloudShare } = await import('./cloud-share.js');
		if (!$('dialog').open) showCloudShare({ cloud, options, store, html, message, doc, unsaved });
	};
	cloud.hasBrowser = Boolean(options.fileProvider);
	/** The browsing view when the host can list files; otherwise the link dialog. */
	cloud.showFiles = async () => {
		if (!cloud.hasBrowser) return cloud.showOpen();
		await showView();
		const { mountCloudBrowser } = await import('./cloud-open.js');
		if (!$('cloud-files')) mountCloudBrowser({ cloud, options, open, refresh });
	};
	$('open-onedrive').hidden = !cloud.configured();
	$('open-onedrive').textContent = message(
		cloud.hasBrowser ? 'Browse OneDrive' : 'Open from OneDrive',
	);
	$('open-onedrive').onclick = () => void task(cloud.showFiles);
	cloud.launched = openLaunchLink(options, cloud, message);
	followAccount(options.fileProvider);
	mountConnectedServices(options.fileProvider);
	return cloud;
}

/**
 * Account > Connected services: the shared `<office-ui-connected-services>` list in the account
 * menu, so the user links (signs in to) or unlinks the host's storage there as well as from the
 * OneDrive view. It uses the provider's own signIn and signOut. The menu is re-rendered with the
 * profile, so the element is put back each time the menu opens.
 */
function mountConnectedServices(provider) {
	const menu = $('account-menu');
	if (!provider || !menu) return;
	let element;
	menu.addEventListener('beforetoggle', (event) => {
		if (event.newState !== 'open') return;
		void import('ooxml-ui/files').then(({ defineConnectedServices }) => {
			defineConnectedServices();
			if (!element) {
				element = document.createElement('office-ui-connected-services');
				element.className = 'account-services';
				element.setAttribute('heading-level', '3');
				element.providers = [provider];
			}
			if (!menu.contains(element)) menu.querySelector('.account-actions')?.after(element);
		});
	});
}

/**
 * A launch with `?open=<link>` (the installed app's share target or web+ooxml: handler): show the
 * Open dialog with the link filled in. The user confirms, which also gives sign-in its click.
 * Returns whether the address had a link.
 */
function openLaunchLink(options, cloud, message) {
	const taken = takeLaunchLink(options.launchLinks, location.href);
	if (!taken) return false;
	history.replaceState(history.state, '', taken.href);
	if (taken.link) cloud.showOpen({ link: taken.link });
	else notify(message('This link cannot be opened from OneDrive here.'));
	return true;
}
