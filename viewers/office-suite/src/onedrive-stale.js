// Loaded when a file with edits on this device is opened again and the cloud has a newer version.
import { choose, escape } from './ui.js';

/** Resolves with 'keep' (also when the dialog is closed) or 'latest'. */
export function askStale(doc, message, html) {
	return new Promise((resolve) => {
		const content = document.createElement('div');
		content.id = 'onedrive-stale';
		content.innerHTML =
			html(`<p><strong>${escape(doc.name)}</strong> has edits on this device that were never saved to OneDrive, and OneDrive now has a newer version.</p>
				<p>Keep your edits to go on where you left off (Save combines them with the newer version where possible), or open the OneDrive version; your edits are then kept as a separate file in your library.</p>
				<div class="cloud-recovery-actions"><button data-stale="keep" class="primary">Keep my edits</button><button data-stale="latest">Open the OneDrive version</button></div>`);
		const dialog = choose(message('Edits on this device'), content);
		let done = false;
		const finish = (choice) => {
			if (done) return;
			done = true;
			dialog.removeEventListener('close', closed);
			dialog.close();
			resolve(choice);
		};
		const closed = () => finish('keep');
		dialog.addEventListener('close', closed);
		content.addEventListener('click', (event) => {
			const choice = event.target.closest('[data-stale]')?.dataset.stale;
			if (choice) finish(choice);
		});
	});
}
