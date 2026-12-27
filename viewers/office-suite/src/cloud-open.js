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
 * The file opens in its editor once the dialog has closed, so the editor keeps the focus.
 */
export function showCloudLink({ cloud, options, link, open, refresh, openLocal }) {
	defineCloudLink();
	const element = document.createElement('office-ui-cloud-link');
	let doc;
	Object.assign(element, {
		provider: options.label,
		link,
		reference: options.id !== 'onedrive',
		live: Boolean(options.live),
		disconnected: !cloud.configured(),
		opener: async (value, transfer) => {
			try {
				doc = await cloud.open(value, transfer);
			} catch (error) {
				// A sign-in the user closed is no failure. Any other reason can hold parts of the link.
				if (error?.name === 'AbortError') throw error;
				throw new Error('', { cause: error });
			}
		},
	});
	element.addEventListener('office-cloud-link-device', openLocal);
	element.addEventListener('office-cloud-link-closed', () => {
		element.remove();
		if (doc)
			void task(async () => {
				await open(doc.id, undefined, { focus: true });
				await refresh();
			});
	});
	document.body.append(element);
}
