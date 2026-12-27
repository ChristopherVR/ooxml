// The two ways to open a file from OneDrive: browsing it, and a link. This module, the shared
// elements and their Lit runtime load on first use, not with the shell.
import { CLOUD_MARK_PATH, defineCloudFiles, defineCloudLink } from 'ooxml-ui/files';
import { $, escape, task } from './ui.js';

/**
 * The "OneDrive" workspace view: the shared `<office-ui-cloud-files>` browser (Recent, My files with
 * folders, search, open from a link) for all four Office kinds. Choosing a file hands the download
 * to the suite's cloud flow, so it opens in its editor with the same identity, Save, conflict
 * recovery and Share as a file opened from a link. A file already in the library reuses its document.
 */
export function mountCloudBrowser({ cloud, options, open, refresh }) {
	defineCloudFiles();
	const host = $('cloud-view');
	host.innerHTML = `<div class="cloud-view-head"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="${CLOUD_MARK_PATH}"/></svg><h1>${escape(options.label)}</h1><p>Browse your ${escape(options.label)} files and open them in Word, Excel, PowerPoint or Visio. ${options.live ? 'Edits save as you work.' : 'Save updates the same file.'}</p></div>`;
	const element = document.createElement('office-ui-cloud-files');
	element.id = 'cloud-files';
	element.providers = [options.fileProvider];
	element.locale = document.documentElement.lang || undefined;
	element.addEventListener('office-cloud-file-open', (event) =>
		task(async () => {
			const source = options.sourceOf(event.detail.file);
			if (!source) throw new Error(`${options.label} could not open this file.`);
			const doc = await cloud.adopt(source);
			await open(doc.id, undefined, { focus: true });
			await refresh();
		}),
	);
	host.append(element);
}

/**
 * The "Open from OneDrive" dialog: the shared `<office-ui-cloud-link>` over the suite's cloud flow.
 * The file opens in its editor once the dialog has closed, so the editor keeps the focus. Closing
 * it during the download ends the open; after that the file still opens, also when the user has a
 * question about it to answer first.
 */
export function showCloudLink({ cloud, options, link, open, refresh }) {
	defineCloudLink();
	// A second click while this code loaded: its dialog is already there.
	if (document.querySelector('office-ui-cloud-link')) return;
	const element = document.createElement('office-ui-cloud-link');
	let opening;
	Object.assign(element, {
		provider: options.label,
		link,
		reference: options.id !== 'onedrive',
		live: Boolean(options.live),
		opener: async (value, transfer) => {
			opening = cloud.open(value, transfer);
			try {
				await opening;
			} catch (error) {
				if (element.isConnected) opening = undefined;
				// A sign-in the user closed is no failure. Any other reason can hold parts of the link.
				if (error?.name === 'AbortError') throw error;
				throw new Error('', { cause: error });
			}
		},
	});
	element.addEventListener('office-cloud-link-closed', () => {
		element.remove();
		void task(async () => {
			const doc = await opening?.catch((error) => {
				if (error?.name !== 'AbortError') throw error;
			});
			if (!doc) return;
			await open(doc.id, undefined, { focus: true });
			await refresh();
		});
	});
	document.body.append(element);
}
