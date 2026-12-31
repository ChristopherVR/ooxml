/** The questions about a document's file on disk. Closing a dialog changes nothing on disk. */
import { $, choose, escape } from './ui.js';

/** Resolves with the chosen action's value, or undefined when the dialog is closed. */
async function askChoice(title, html, actions) {
	// A slow save can finish while another form owns the shared dialog.
	const shared = $('dialog');
	while (shared.open)
		await new Promise((resolve) => shared.addEventListener('close', resolve, { once: true }));
	return new Promise((resolve) => {
		const content = document.createElement('div');
		content.className = 'disk-question';
		content.innerHTML = `${html}<div class="cloud-recovery-actions">${actions
			.map(
				([value, label], index) =>
					`<button type="button" data-disk-choice="${value}"${index ? '' : ' class="primary" autofocus'}>${escape(label)}</button>`,
			)
			.join('')}</div>`;
		const dialog = choose(title, content);
		let choice;
		content.addEventListener('click', (event) => {
			const button = event.target.closest('[data-disk-choice]');
			if (!button) return;
			choice = button.dataset.diskChoice;
			// Answer within the click: the browser's file picker opens only from one.
			resolve(choice);
			dialog.close();
		});
		const closed = () => {
			// close() queues its event: an earlier dialog may have closed just before this one.
			if (dialog.open && content.isConnected) return;
			dialog.removeEventListener('close', closed);
			content.remove();
			resolve(choice);
		};
		dialog.addEventListener('close', closed);
	});
}

const file = (name) => `<strong>${escape(name)}</strong>`;

export const diskQuestions = {
	/** Save found a version it has not seen: 'both', 'overwrite', 'disk' or undefined. */
	changed: (name) =>
		askChoice(
			'The file changed on disk',
			`<p>${file(name)} was changed by another app since Office last read or saved it. Your version is saved in the library on this device; nothing was written to the file.</p>
			<p>Keep both to save your version as a new file. Opening the version on disk keeps your changes as a separate file in the library.</p>`,
			[
				['both', 'Keep both…'],
				['disk', 'Open the version on disk'],
				['overwrite', 'Replace the file on disk'],
			],
		),
	/** The file was opened again and both it and the library copy changed: 'disk' or 'keep'. */
	reopened: (name) =>
		askChoice(
			'Two versions of this file',
			`<p>${file(name)} changed on disk, and the copy in your library has changes that are not in it.</p>
			<p>Keep your version to go on where you left off; Save asks before it replaces the file. Opening the version on disk keeps your changes as a separate file in the library.</p>`,
			[
				['keep', 'Keep my version'],
				['disk', 'Open the version on disk'],
			],
		),
	/** The document no longer fits the file's type: 'save-as' or undefined. */
	format: (name, extension) =>
		askChoice(
			'Save as a different file type',
			`<p>Your changes are saved in the library, but ${file(name)} cannot hold them: the document is now a .${escape(extension)} file. The file on disk was not changed.</p>`,
			[
				['save-as', 'Save as…'],
				['later', 'Not now'],
			],
		),
	/** The browser opens its picker only from a recent click, which a long save can outlast. */
	pick: async (pick) => {
		const choice = await askChoice(
			'Choose where to save',
			'<p>The document is ready. Choose the file to save it in.</p>',
			[['pick', 'Choose a file…']],
		);
		return choice && pick();
	},
};
